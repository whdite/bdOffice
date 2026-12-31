use bigdog_office_core::{
    inspect::{Format, Inspection, Issue, Unsupported, inspect},
    opc::{canonical_entry_name, resolve_relationship_target},
};
use std::io::{Cursor, Write};
use zip::{ZipWriter, write::SimpleFileOptions};

const CT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const MAIN: &str = "application/vnd.openxmlformats-officedocument.";
const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
const DOCUMENT: &str = "presentationml.presentation.main+xml";

fn package(data: &[(&str, &[u8])]) -> Vec<u8> {
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, part) in data {
        zip.start_file(*name, SimpleFileOptions::default()).unwrap();
        zip.write_all(part).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

fn metadata(main: &str, mime: &str) -> String {
    format!(
        r#"<Types xmlns="{CT}">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/{main}" ContentType="{MAIN}{mime}"/>
    </Types>"#
    )
}
fn root_rels(target: &str) -> String {
    format!(
        r#"<Relationships xmlns="{REL}"><Relationship Id="main" Type="{R}/officeDocument" Target="{target}"/></Relationships>"#
    )
}
fn sample(body: &str, rels: &str) -> Vec<u8> {
    // Deliberately keep the manifest last. ZIP order cannot determine validation results.
    package(&[
        ("ppt/presentation.xml", body.as_bytes()),
        ("ppt/slides/slide 1.xml", b"<s/>"),
        (
            "ppt/_rels/presentation.xml.rels",
            format!(r#"<Relationships xmlns="{REL}">{rels}</Relationships>"#).as_bytes(),
        ),
        ("_rels/.rels", root_rels("/ppt/presentation.xml").as_bytes()),
        (
            "[Content_Types].xml",
            metadata("ppt/presentation.xml", DOCUMENT).as_bytes(),
        ),
    ])
}
fn valid(bytes: &[u8], format: Format) {
    let result = inspect(bytes, format);
    assert!(matches!(result, Inspection::Checked { .. }), "{result:?}");
}
fn finding(bytes: &[u8], format: Format, issue: Issue) {
    let result = inspect(bytes, format);
    assert!(
        matches!(&result,Inspection::Invalid{issues,..} if issues.iter().any(|i|i.code==issue)),
        "{result:?}"
    );
}

#[test]
fn handles_all_formats_nonstandard_main_locations_and_templates() {
    for (format, ns, local, mime) in [
        (
            Format::Pptx,
            P,
            "presentation",
            "presentationml.template.main+xml",
        ),
        (
            Format::Docx,
            "http://purl.oclc.org/ooxml/wordprocessingml/main",
            "document",
            "wordprocessingml.document.main+xml",
        ),
        (
            Format::Xlsx,
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "workbook",
            "spreadsheetml.sheet.main+xml",
        ),
    ] {
        let doc = format!("<root:{local} xmlns:root=\"{ns}\"/>");
        let data = package(&[
            ("_rels/.rels", root_rels("alternative/path.xml").as_bytes()),
            ("alternative/path.xml", doc.as_bytes()),
            (
                "[Content_Types].xml",
                metadata("alternative/path.xml", mime).as_bytes(),
            ),
        ]);
        valid(&data, format);
    }
}

#[test]
fn supports_utf16_and_rejects_wrong_family_or_missing_root() {
    let doc = format!(r#"<p:presentation xmlns:p="{P}"/>"#);
    let buf: Vec<u8> = std::iter::once(0xfeff)
        .chain(doc.encode_utf16())
        .flat_map(|c| c.to_le_bytes())
        .collect();
    let data = package(&[
        (
            "[Content_Types].xml",
            metadata("main.xml", DOCUMENT).as_bytes(),
        ),
        ("_rels/.rels", root_rels("main.xml").as_bytes()),
        ("main.xml", &buf),
    ]);
    valid(&data, Format::Pptx);
    finding(&data, Format::Xlsx, Issue::WrongMainType);
    finding(&data, Format::Docx, Issue::WrongRoot);
    let bytes = package(&[("main.xml", b"<root/>")]);
    finding(&bytes, Format::Pptx, Issue::MissingContentTypes);
    finding(&bytes, Format::Pptx, Issue::MissingRootRelationship);
    finding(b"not a zip", Format::Docx, Issue::InvalidZip);
}

#[test]
fn local_namespace_bindings_do_not_leak_to_siblings() {
    let good = format!(
        r#"<p:presentation xmlns:p="{P}"><p:sldMasterId xmlns:r="{R}" r:id="rId1"/><p:sldId xmlns:rel="{R}" rel:id="rId1"/></p:presentation>"#
    );
    let rels =
        r#"<Relationship Id="rId1" Type="urn:slide" Target="slides/slide%201.xml#section"/>"#;
    valid(&sample(&good, rels), Format::Pptx);
    let bad = good.replace(&format!(r#"xmlns:rel="{R}" rel:id"#), "r:id");
    finding(&sample(&bad, rels), Format::Pptx, Issue::UnboundPrefix);
    let bad = good.replace("</p:presentation>", "<p:sp><a:p/></p:sp></p:presentation>");
    finding(&sample(&bad, rels), Format::Pptx, Issue::UnboundPrefix);
    finding(
        &sample("<wrong></mismatched>", ""),
        Format::Pptx,
        Issue::InvalidXml,
    );
}

#[test]
fn checks_internal_targets_and_ids_but_never_opens_external_links() {
    let body = format!(
        r#"<p:presentation xmlns:p="{P}" xmlns:r="{R}"><p:sldId r:id="id"/></p:presentation>"#
    );
    let ext = r#"<Relationship Id="id" Type="urn:link" TargetMode="External" Target="https://example.invalid/does-not-resolve"/>"#;
    valid(&sample(&body, ext), Format::Pptx);
    finding(&sample(&body, ""), Format::Pptx, Issue::MissingReference);
    finding(
        &sample(&body, &ext.repeat(2)),
        Format::Pptx,
        Issue::DuplicateRelationship,
    );
    for (target, code) in [
        ("outside.xml", Issue::MissingTarget),
        ("../../outside.xml", Issue::InvalidTarget),
        ("https://example.invalid", Issue::InvalidTarget),
        ("%2e%2e/%2e%2e/o", Issue::InvalidTarget),
    ] {
        let rels = format!(r#"<Relationship Id="id" Type="urn:slide" Target="{target}"/>"#);
        finding(&sample(&body, &rels), Format::Pptx, code);
    }
}

#[test]
fn duplicate_part_aliases_and_diagnostic_privacy() {
    let bad = package(&[
        ("ppt/secret-customer.xml", b"<q>PRIVATE BODY</q>"),
        ("/ppt/./secret-customer.xml", b"<q/>"),
    ]);
    finding(&bad, Format::Pptx, Issue::DuplicatePart);
    let reply = serde_json::to_string(&inspect(&bad, Format::Pptx)).unwrap();
    assert!(!reply.contains("secret-customer") && !reply.contains("PRIVATE BODY"));
}

#[test]
fn a_limit_or_unsupported_file_is_inconclusive_not_a_verified_file() {
    let encrypted = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
    assert!(matches!(
        inspect(&encrypted, Format::Xlsx),
        Inspection::Inconclusive {
            reason: Unsupported::Encrypted
        }
    ));
    let body = sample(r#"<!DOCTYPE p [<!ENTITY x "hello">]><p>&x;</p>"#, "");
    assert!(matches!(
        inspect(&body, Format::Pptx),
        Inspection::Inconclusive {
            reason: Unsupported::Dtd
        }
    ));
    let bytes = package(&[("too-big.xml", &vec![b'A'; 16 * 1024 * 1024 + 1])]);
    assert!(matches!(
        inspect(&bytes, Format::Pptx),
        Inspection::Inconclusive {
            reason: Unsupported::SizeLimit
        }
    ));
}

#[test]
fn shared_sheet_path_helpers_preserve_existing_producer_quirks() {
    assert_eq!(
        canonical_entry_name(r"/xl\..\word/./document.xml").as_deref(),
        Some("word/document.xml")
    );
    assert_eq!(
        resolve_relationship_target("xl/worksheets/sheet1.xml", "../drawings/a%20b.xml#id")
            .as_deref(),
        Ok("xl/drawings/a b.xml")
    );
    assert_eq!(
        resolve_relationship_target("ppt/presentation.xml", "/ppt/slides/s.xml").as_deref(),
        Ok("ppt/slides/s.xml")
    );
    for target in [
        "../outside",
        "//example.invalid/test",
        "file:///sample",
        "%ZZ",
        "%00",
    ] {
        assert!(resolve_relationship_target("", target).is_err());
    }
}

#[test]
fn relationship_mime_and_diagnostics_are_stable_across_runs() {
    let body = format!(r#"<p:presentation xmlns:p="{P}"/>"#);
    let manifest = metadata("main.xml", DOCUMENT).replace(
        "application/vnd.openxmlformats-package.relationships+xml",
        "application/xml",
    );
    let bytes = package(&[
        ("main.xml", body.as_bytes()),
        ("_rels/.rels", root_rels("main.xml").as_bytes()),
        ("[Content_Types].xml", manifest.as_bytes()),
        ("media/data.bin", b"sample"),
        ("media/icon.bin", b"sample"),
    ]);
    for _ in 0..5 {
        let Inspection::Invalid { issues, .. } = inspect(&bytes, Format::Pptx) else {
            panic!("expected invalid content types");
        };
        assert!(issues.iter().all(|i| i.code == Issue::InvalidContentTypes));
        assert_eq!(
            issues.iter().map(|i| i.entry).collect::<Vec<_>>(),
            vec![Some(1), Some(3), Some(4)]
        );
    }
}

#[test]
fn invalid_relationship_owner_and_external_main_are_not_deliverable() {
    let body = format!(r#"<p:presentation xmlns:p="{P}"/>"#);
    let rel = root_rels("main.xml").replace("Id=\"main\"", "Id=\"main\" TargetMode=\"External\"");
    let rels = format!(r#"<Relationships xmlns="{REL}"/>"#);
    let bytes = package(&[
        ("main.xml", body.as_bytes()),
        ("_rels/.rels", rel.as_bytes()),
        (
            "[Content_Types].xml",
            metadata("main.xml", DOCUMENT).as_bytes(),
        ),
        ("_rels/absent.xml.rels", rels.as_bytes()),
    ]);
    for issue in [
        Issue::InvalidTarget,
        Issue::MissingMainPart,
        Issue::InvalidRelationships,
    ] {
        finding(&bytes, Format::Pptx, issue);
    }
}
