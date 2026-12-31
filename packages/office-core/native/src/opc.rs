//! Shared OPC part names. Targets are resolved inside the archive, never on disk.

pub fn decode_uri_path(value: &str) -> Result<String, &'static str> {
    let bytes = value.as_bytes();
    let mut decoded = Vec::with_capacity(bytes.len());
    let mut index = 0;
    while index < bytes.len() {
        if bytes[index] != b'%' {
            decoded.push(bytes[index]);
            index += 1;
            continue;
        }
        if index + 2 >= bytes.len() {
            return Err("OOXML relationship target is malformed.");
        }
        let high = hex_value(bytes[index + 1]).ok_or("OOXML relationship target is malformed.")?;
        let low = hex_value(bytes[index + 2]).ok_or("OOXML relationship target is malformed.")?;
        decoded.push(high << 4 | low);
        index += 3;
    }
    String::from_utf8(decoded).map_err(|_| "OOXML relationship target is not valid UTF-8.")
}

fn hex_value(value: u8) -> Option<u8> {
    match value {
        b'0'..=b'9' => Some(value - b'0'),
        b'a'..=b'f' => Some(value - b'a' + 10),
        b'A'..=b'F' => Some(value - b'A' + 10),
        _ => None,
    }
}

pub fn resolve_relationship_target(
    source_path: &str,
    target: &str,
) -> Result<String, &'static str> {
    let target = target.trim();
    let target = target
        .split_once('#')
        .map(|(path, _)| path)
        .unwrap_or(target);
    let decoded = decode_uri_path(target)?;
    if decoded.is_empty()
        || decoded.contains('\0')
        || decoded.starts_with("//")
        || decoded.starts_with('\\')
        || has_uri_scheme(&decoded)
    {
        return Err("OOXML relationship target is malformed or unsafe.");
    }
    let source = source_path.replace('\\', "/");
    let mut parts: Vec<String> = if decoded.starts_with('/') {
        Vec::new()
    } else {
        let mut source_parts: Vec<&str> = source
            .split('/')
            .filter(|segment| !segment.is_empty() && *segment != ".")
            .collect();
        source_parts.pop();
        source_parts.into_iter().map(str::to_owned).collect()
    };
    for segment in decoded.replace('\\', "/").split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                if parts.pop().is_none() {
                    return Err("OOXML relationship escapes the package.");
                }
            }
            value => parts.push(value.to_owned()),
        }
    }
    if parts.is_empty() {
        return Err("OOXML relationship target is malformed or unsafe.");
    }
    Ok(parts.join("/"))
}

fn has_uri_scheme(value: &str) -> bool {
    let mut characters = value.chars();
    let Some(first) = characters.next() else {
        return false;
    };
    if !first.is_ascii_alphabetic() {
        return false;
    }
    for character in characters {
        if character == ':' {
            return true;
        }
        if !(character.is_ascii_alphanumeric() || matches!(character, '+' | '-' | '.')) {
            return false;
        }
    }
    false
}

/// The package-relative form of a ZIP entry name: '\' separators, a leading
/// '/', `./` and empty segments are producer quirks Excel tolerates
/// (genoffice#196 shipped `/xl/workbook.xml`). None only when the name
/// escapes the package root, which is the one case worth rejecting since
/// entries are never extracted onto the filesystem.
pub fn canonical_entry_name(raw: &str) -> Option<String> {
    if raw.contains('\0') {
        return None;
    }
    let mut segments: Vec<&str> = Vec::new();
    for segment in raw.split(['/', '\\']) {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop()?;
            }
            segment => segments.push(segment),
        }
    }
    let mut name = segments.join("/");
    if raw.ends_with(['/', '\\']) && !name.is_empty() {
        name.push('/');
    }
    Some(name)
}
