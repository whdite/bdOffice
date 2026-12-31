//! Local read-only Office process mode, shared by all desktop and CLI hosts.
//! One JSON header per request followed by exactly length bytes for inspect.
//! A framing error terminates this stream. Never parse trailing document bytes
//! as requests. The parent can discard and replace the stateless worker.
pub mod inspect;
pub mod opc;
pub mod policy;
pub mod window;

use crate::inspect::{Format, MAX_INPUT};
use crate::policy::Probe;
use serde::Deserialize;
use serde_json::json;
use std::io::{self, BufRead, Read, Write};

const VERSION: u8 = 1;
const HEADER_MAX: u64 = 32 * 1024;
const BATCH_MAX: usize = 64;

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Request {
    version: u8,
    id: u32,
    body: Command,
}

#[derive(Deserialize)]
#[serde(tag = "op", rename_all = "snake_case", deny_unknown_fields)]
enum Command {
    Hello {},
    Inspect {
        format: Format,
        length: usize,
    },
    Decide {
        items: Vec<Probe>,
    },
    Lines {
        length: usize,
        first: usize,
        last: usize,
        limit: usize,
    },
}

fn reject(out: &mut impl Write, id: u32, reason: &str) -> io::Result<()> {
    serde_json::to_writer(
        &mut *out,
        &json!({"version":VERSION,"id":id,"ok":false,"error":reason}),
    )?;
    out.write_all(b"\n")?;
    out.flush()
}

/// An invocation owns only its pipes. It cannot read or overwrite an original.
pub fn serve(mut input: impl BufRead, mut out: impl Write) -> io::Result<()> {
    let mut header = Vec::new();
    let mut ready = false;
    loop {
        header.clear();
        let size = input
            .by_ref()
            .take(HEADER_MAX + 1)
            .read_until(b'\n', &mut header)?;
        if size == 0 {
            return Ok(());
        }
        if size as u64 > HEADER_MAX || header.last() != Some(&b'\n') {
            return reject(&mut out, 0, "invalid_frame");
        }
        let Ok(Request { version, id, body }) = serde_json::from_slice::<Request>(&header) else {
            return reject(&mut out, 0, "invalid_request");
        };
        if version != VERSION || id == 0 {
            return reject(&mut out, id, "incompatible_protocol");
        }
        if !ready && !matches!(&body, Command::Hello {}) {
            return reject(&mut out, id, "hello_required");
        }
        let reply = match body {
            Command::Hello {} => {
                ready = true;
                json!({"service":"bigdog-office-core","maxBytes":MAX_INPUT,"maxBatch":BATCH_MAX,"capabilities":["inspect","decide","lines"]})
            }
            Command::Decide { items } => {
                if items.is_empty() || items.len() > BATCH_MAX {
                    reject(&mut out, id, "batch_limit")?;
                    continue;
                }
                json!(items.into_iter().map(Probe::evaluate).collect::<Vec<_>>())
            }
            Command::Inspect { length, .. } | Command::Lines { length, .. } => {
                if length > MAX_INPUT {
                    return reject(&mut out, id, "size_limit");
                }
                let mut bytes = vec![0; length];
                input.read_exact(&mut bytes)?;
                match body {
                    Command::Inspect { format, .. } => json!(inspect::inspect(&bytes, format)),
                    Command::Lines {
                        first, last, limit, ..
                    } => json!(window::lines(&bytes, first, last, limit)),
                    _ => unreachable!(),
                }
            }
        };
        serde_json::to_writer(
            &mut out,
            &json!({"version":VERSION,"id":id,"ok":true,"data":reply}),
        )?;
        out.write_all(b"\n")?;
        out.flush()?;
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::Value;
    use std::io::Cursor;
    const HELLO: &str = r#"{"version":1,"id":1,"body":{"op":"hello"}}"#;
    fn evaluate(raw: &[u8]) -> Vec<Value> {
        let mut out = Vec::new();
        serve(Cursor::new(raw), &mut out).unwrap();
        String::from_utf8(out)
            .unwrap()
            .lines()
            .map(|line| serde_json::from_str(line).unwrap())
            .collect()
    }
    #[test]
    fn malformed_input_cannot_desynchronize_the_stream() {
        for bad in [
            r#"{"version":2,"id":1,"body":{"op":"hello"}}"#,
            r#"{"version":1,"id":0,"body":{"op":"hello"}}"#,
            r#"{"version":1,"id":1,"body":{"op":"inspect","format":"docx","length":1}}"#,
            r#"{"version":1,"id":2,"body":{"op":"hello","path":"private"}}"#,
            r#"{"version":1,"id":2,"body":{"op":"open","filename":"private"}}"#,
            "not valid json",
            &"X".repeat(HEADER_MAX as usize),
        ] {
            let got = evaluate(format!("{bad}\n{HELLO}\n").as_bytes());
            assert_eq!(got.len(), 1, "{bad}");
            assert_eq!(got[0]["ok"], false);
            assert!(!got[0].to_string().contains("private"));
        }
    }

    #[test]
    fn bytes_are_consumed_once_and_are_never_interpreted_as_json() {
        let data = format!("{{}}\n{HELLO}\n");
        let request =
            json!({"version":1,"id":2,"body":{"op":"inspect","format":"docx","length":data.len()}});
        let next = json!({"version":1,"id":3,"body":{"op":"decide","items":[{"kind":"recovery","input":"edit"}]}});
        let rows = evaluate(format!("{HELLO}\n{request}\n{data}{next}\n").as_bytes());
        assert_eq!(rows.len(), 3);
        assert_eq!(rows[1]["data"]["issues"][0]["code"], "invalid_zip");
        assert_eq!(rows[2]["data"][0]["value"], "verify_effect");
        assert_eq!(rows[2]["id"], 3);
    }

    #[test]
    fn unsupported_and_partial_frames_never_claim_success() {
        let req = |n: usize| json!({"version":1,"id":2,"body":{"op":"inspect","format":"pptx","length":n}});
        let rows = evaluate(format!("{HELLO}\n{}\n{HELLO}\n", req(MAX_INPUT + 1)).as_bytes());
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[1]["error"], "size_limit");
        let data = format!("{HELLO}\n{}\nab", req(5));
        let error = serve(Cursor::new(data), Vec::new()).unwrap_err();
        assert_eq!(error.kind(), io::ErrorKind::UnexpectedEof);
    }

    #[test]
    fn batch_limit_and_data_minimization() {
        let call = |items: Value| json!({"version":1,"id":2,"body":{"op":"decide","items":items}});
        let oversize = call(json!(vec![
            json!({"kind":"recovery","input":"edit"});
            BATCH_MAX + 1
        ]));
        let extra = call(
            json!([{"kind":"effect","input":{"recovery":"verify_effect","isError":true,"denied":false,"changed":false,"complete":false,"output":"private"}}]),
        );
        let rows = evaluate(format!("{HELLO}\n{oversize}\n{extra}\n").as_bytes());
        assert_eq!(rows[1]["error"], "batch_limit");
        assert_eq!(rows[2]["error"], "invalid_request");
        assert!(!rows[2].to_string().contains("private"));
    }
}
