//! Read windows use UTF-8 byte offsets over a borrowed buffer. They never
//! return document text. Callers normalize CRLF only inside selected ranges.
use serde::Serialize;

#[derive(Clone, Copy, Debug, Serialize, Eq, PartialEq)]
#[serde(tag = "status", rename_all = "snake_case")]
pub enum LineWindow {
    Range {
        lines: usize,
        from: usize,
        to: usize,
        truncated: bool,
    },
    Outside {
        lines: usize,
    },
    Unsupported,
}

/// Inclusive, one-based lines. The caller's budget is in UTF-16 code units.
/// Advance through a complete scalar or CRLF at a time, even at the limit.
pub fn lines(bytes: &[u8], first: usize, last: usize, limit: usize) -> LineWindow {
    let Ok(text) = std::str::from_utf8(bytes) else {
        return LineWindow::Unsupported;
    };
    let mut count = 1;
    let mut begin = 0;
    let mut end = bytes.len();
    for (off, _) in text.match_indices('\n') {
        if count == last {
            end = if off > 0 && bytes[off - 1] == b'\r' {
                off - 1
            } else {
                off
            };
        }
        count += 1;
        if count == first {
            begin = off + 1;
        }
    }
    if first == 0 || last < first || last > count {
        return LineWindow::Outside { lines: count };
    }
    let mut to = end;
    if end - begin > limit {
        let mut units = 0;
        let mut chars = text[begin..end].char_indices().peekable();
        while let Some((pos, c)) = chars.next() {
            if c == '\r' && matches!(chars.peek(), Some((_, '\n'))) {
                chars.next();
            }
            units += c.len_utf16();
            if units > limit {
                to = begin + pos;
                break;
            }
        }
    }
    LineWindow::Range {
        lines: count,
        from: begin,
        to,
        truncated: to != end,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn expect_window(
        s: &str,
        start: usize,
        end: usize,
        budget: usize,
        total: usize,
        result: &str,
        partial: bool,
    ) {
        let LineWindow::Range {
            lines: count,
            from,
            to,
            truncated,
        } = lines(s.as_bytes(), start, end, budget)
        else {
            panic!("expected a range")
        };
        assert_eq!((count, truncated), (total, partial));
        assert_eq!(&s[from..to], result);
    }
    #[test]
    fn handles_bom_mixed_endings_and_final_empty_line() {
        let s = "\u{feff}甲\r\n乙\n🐶\r\n";
        expect_window(s, 1, 1, 2, 4, "\u{feff}甲", false);
        expect_window(s, 2, 3, 4, 4, "乙\n🐶", false);
        expect_window(s, 4, 4, 100, 4, "", false);
        expect_window("", 1, 1, 100, 1, "", false);
    }
    #[test]
    fn never_cuts_inside_a_surrogate_pair_or_a_crlf() {
        let text = "甲\r\n🐶\nB";
        expect_window(text, 1, 3, 1, 3, "甲", true);
        expect_window(text, 1, 3, 2, 3, "甲\r\n", true);
        expect_window(text, 1, 3, 3, 3, "甲\r\n", true);
        expect_window(text, 1, 3, 4, 3, "甲\r\n🐶", true);
        expect_window(text, 2, 2, 1, 3, "", true);
    }
    #[test]
    fn rejects_outside_ranges_and_non_utf8() {
        for (start, end) in [(0, 1), (2, 1), (1, 3)] {
            assert_eq!(
                lines(b"A\nB", start, end, 4),
                LineWindow::Outside { lines: 2 }
            );
        }
        assert_eq!(lines(&[255, 254, 0], 1, 1, 4), LineWindow::Unsupported);
    }
}
