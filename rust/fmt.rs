//! Number and JSON formatting that matches JavaScript exactly, so every edition prints the same text.

use serde_json::Value;

/// `Number.prototype.toString()` of JavaScript: shortest round-trip digits, JS exponent rules.
pub fn js_number(x: f64) -> String {
    if x.is_nan() {
        return "NaN".into();
    }
    if x.is_infinite() {
        return if x > 0.0 { "Infinity".into() } else { "-Infinity".into() };
    }
    if x == 0.0 {
        return "0".into();
    }
    let sign = if x < 0.0 { "-" } else { "" };
    let e = format!("{:e}", x.abs()); // e.g. "1.626581261757361e-1"
    let (mant, exp) = e.split_once('e').unwrap();
    let exp: i32 = exp.parse().unwrap();
    let mut digits: String = mant.chars().filter(|c| *c != '.').collect();
    while digits.len() > 1 && digits.ends_with('0') {
        digits.pop();
    }
    let k = digits.len() as i32;
    let n = exp + 1;
    let s = if k <= n && n <= 21 {
        format!("{}{}", digits, "0".repeat((n - k) as usize))
    } else if 0 < n && n <= 21 {
        format!("{}.{}", &digits[..n as usize], &digits[n as usize..])
    } else if -6 < n && n <= 0 {
        format!("0.{}{}", "0".repeat((-n) as usize), digits)
    } else {
        let e = n - 1;
        let m = if k > 1 { format!("{}.{}", &digits[..1], &digits[1..]) } else { digits.clone() };
        format!("{}e{}{}", m, if e >= 0 { "+" } else { "-" }, e.abs())
    };
    format!("{sign}{s}")
}

/// `Number(x.toPrecision(10)).toString()`
pub fn sig(x: f64) -> String {
    if !x.is_finite() {
        return js_number(x);
    }
    let y: f64 = format!("{:.9e}", x).parse().unwrap();
    js_number(y)
}

/// `x.toExponential(d)` of JavaScript, e.g. `1.23456789e-5`.
pub fn expo(x: f64, d: usize) -> String {
    let x = if x == 0.0 { 0.0 } else { x };
    let s = format!("{:.*e}", d, x);
    let (mant, exp) = s.split_once('e').unwrap();
    let exp: i32 = exp.parse().unwrap();
    format!("{}e{}{}", mant, if exp >= 0 { "+" } else { "-" }, exp.abs())
}

/// `x.toFixed(d)`
pub fn fixed(x: f64, d: usize) -> String {
    let s = format!("{:.*}", d, x);
    if s.starts_with('-') && s[1..].chars().all(|c| c == '0' || c == '.') {
        s[1..].to_string()
    } else {
        s
    }
}

pub fn pad_end(s: &str, width: usize) -> String {
    let len = s.chars().count();
    if len >= width {
        s.to_string()
    } else {
        format!("{}{}", s, " ".repeat(width - len))
    }
}

fn number(n: &serde_json::Number) -> String {
    if let Some(i) = n.as_i64() {
        return i.to_string();
    }
    if let Some(u) = n.as_u64() {
        return u.to_string();
    }
    let f = n.as_f64().unwrap_or(0.0);
    if !f.is_finite() {
        return "null".into();
    }
    if f.fract() == 0.0 && f.abs() < 1e21 {
        return format!("{}", f as i128);
    }
    js_number(f)
}

/// `JSON.stringify(v, null, indent)`; `indent = None` gives the compact form.
pub fn to_json(v: &Value, indent: Option<usize>) -> String {
    write(v, indent, 0)
}

fn write(v: &Value, indent: Option<usize>, level: usize) -> String {
    match v {
        Value::Null => "null".into(),
        Value::Bool(b) => b.to_string(),
        Value::Number(n) => number(n),
        Value::String(s) => serde_json::to_string(s).unwrap(),
        Value::Array(a) => {
            if a.is_empty() {
                return "[]".into();
            }
            match indent {
                None => format!("[{}]", a.iter().map(|x| write(x, None, 0)).collect::<Vec<_>>().join(",")),
                Some(w) => {
                    let pad = " ".repeat(w * (level + 1));
                    let end = " ".repeat(w * level);
                    let items: Vec<String> = a.iter().map(|x| format!("{pad}{}", write(x, indent, level + 1))).collect();
                    format!("[\n{}\n{end}]", items.join(",\n"))
                }
            }
        }
        Value::Object(o) => {
            if o.is_empty() {
                return "{}".into();
            }
            match indent {
                None => format!(
                    "{{{}}}",
                    o.iter()
                        .map(|(k, x)| format!("{}:{}", serde_json::to_string(k).unwrap(), write(x, None, 0)))
                        .collect::<Vec<_>>()
                        .join(",")
                ),
                Some(w) => {
                    let pad = " ".repeat(w * (level + 1));
                    let end = " ".repeat(w * level);
                    let items: Vec<String> = o
                        .iter()
                        .map(|(k, x)| format!("{pad}{}: {}", serde_json::to_string(k).unwrap(), write(x, indent, level + 1)))
                        .collect();
                    format!("{{\n{}\n{end}}}", items.join(",\n"))
                }
            }
        }
    }
}

/// Aligned columns with two-space gutters, as in the Node edition.
pub fn table_lines(headers: &[&str], rows: &[Vec<String>]) -> Vec<String> {
    let widths: Vec<usize> = headers
        .iter()
        .enumerate()
        .map(|(j, h)| rows.iter().map(|r| r[j].chars().count()).chain([h.chars().count()]).max().unwrap())
        .collect();
    let fmt = |cells: Vec<String>| -> String {
        let joined: Vec<String> = cells.iter().enumerate().map(|(j, c)| pad_end(c, widths[j])).collect();
        format!("  {}", joined.join("  ")).trim_end().to_string()
    };
    let mut out = vec![fmt(headers.iter().map(|h| h.to_string()).collect())];
    out.extend(rows.iter().map(|r| fmt(r.clone())));
    out
}

/// Standard base64 with padding (no extra crate needed).
pub fn base64(data: &[u8]) -> String {
    const T: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity((data.len() + 2) / 3 * 4);
    for chunk in data.chunks(3) {
        let b = [chunk[0], *chunk.get(1).unwrap_or(&0), *chunk.get(2).unwrap_or(&0)];
        let n = ((b[0] as u32) << 16) | ((b[1] as u32) << 8) | b[2] as u32;
        out.push(T[(n >> 18) as usize & 63] as char);
        out.push(T[(n >> 12) as usize & 63] as char);
        out.push(if chunk.len() > 1 { T[(n >> 6) as usize & 63] as char } else { '=' });
        out.push(if chunk.len() > 2 { T[n as usize & 63] as char } else { '=' });
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn numbers_like_javascript() {
        assert_eq!(js_number(0.1626581262), "0.1626581262");
        assert_eq!(js_number(100.0), "100");
        assert_eq!(js_number(1e-5), "0.00001");
        assert_eq!(js_number(1.5e-7), "1.5e-7");
        assert_eq!(js_number(1e21), "1e+21");
        assert_eq!(expo(1.23456789e-5, 8), "1.23456789e-5");
        assert_eq!(expo(0.0, 8), "0.00000000e+0");
        assert_eq!(sig(4.230114413313121), "4.230114413");
        assert_eq!(base64(b"ab"), "YWI=");
    }
}
