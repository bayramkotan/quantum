//! qwell command line (Rust edition) — a line-by-line port of js/commands.js.
//!
//! `tools/cli_parity.mjs` runs the Node, Python and Rust editions on the same
//! commands and compares their output, so all three print the same thing.

use crate::fmt::{base64, expo, fixed, js_number, pad_end, sig, table_lines, to_json};
use crate::{
    analytic_level, eigenstate, fixed_energy, max_resolvable_level, packet_coefficients, precision, scatter_sweep, search_from,
    spectrum, transmission, Block, Delta, Direction, Problem, Scatter, Search, State,
};
use serde_json::{json, Map, Value};
use std::collections::HashMap;
use std::f64::consts::PI;
use std::fs;

pub const VERSION: &str = env!("CARGO_PKG_VERSION");
const LIVE_URL: &str = "https://bayramkotan.github.io/quantum/";
const REPO_URL: &str = "https://github.com/bayramkotan/quantum";

pub const COMMANDS: [(&str, &str, &str); 23] = [
    ("levels", "the first energy levels", "qwell levels [--count N]"),
    ("search", "eigenstate found from --energy, up or down (\"Find the function\")", "qwell search [-E X] [--direction increase|decrease]"),
    ("state", "eigenstate number N with all its observables", "qwell state N [--csv FILE]"),
    ("fixed", "shoot ψ at a fixed energy and report ψ(Ls) (\"Vary: Phi(1)\")", "qwell fixed [-E X] [--csv FILE]"),
    ("plot", "draw ψ and |ψ|² in the terminal", "qwell plot [N] [--width W] [--height H] [--only psi|prob]"),
    ("potential", "the potential V(x): blocks and profile", "qwell potential [--width W]"),
    ("table", "ψ value table (0–9999 and 10000–10199)", "qwell table [N] [--range main|ext] [--from I] [--to J] [--step K]"),
    ("bands", "energy bands and gaps of a periodic potential", "qwell bands [--count N]"),
    ("tunnel", "probability in the classically forbidden region, level by level", "qwell tunnel [--count N]"),
    ("scatter", "transmission T(E) and reflection R(E) with the walls taken away", "qwell scatter [--from E1] [--to E2] [--count N] [--out FILE]"),
    ("analytic", "numerical levels against the empty-well formula", "qwell analytic [--count N]"),
    ("evolve", "time evolution of a superposition of levels", "qwell evolve 1,2[,3…] | --packet X0:SIGMA:K0 [--count M] [--t-end T] [--frames F] [--out FILE] [--step K]"),
    ("export", "levels or states as CSV or JSON", "qwell export [--what levels|states] [--format csv|json] [--count N] [--step K] [--out FILE]"),
    ("config", "settings files: new, show, check", "qwell config new [FILE] | config show | config check FILE"),
    ("share", "link that opens these settings in the web app", "qwell share [--open]"),
    ("presets", "built-in examples; \"presets show NAME\" prints one", "qwell presets [show NAME]"),
    ("web", "open the interactive app in the browser", "qwell web"),
    ("gui", "open the desktop app with its menu bar (Python edition; also qwell-gui)", "qwell gui [FILE.json]"),
    ("update", "update qwell to the latest release", "qwell update [--check]"),
    ("info", "version and installation details", "qwell info"),
    ("completion", "shell completion script: bash, zsh, fish, powershell", "qwell completion bash|zsh|fish|powershell"),
    ("version", "print the version", "qwell version"),
    ("help", "help for a command", "qwell help [COMMAND]"),
];

const OPTIONS: [(&str, &str); 30] = [
    ("--preset NAME", "start from a built-in example (see: qwell presets)"),
    ("--config FILE", "settings saved by the web app (quantum-config.json)"),
    ("-E, --energy X", "energy E (default 4)"),
    ("--lo X, --ls X", "walls of the infinite well (default 0 and 20)"),
    ("--mass N", "mass exponent, m = 10^N (default 0)"),
    ("--block V:X0:XS[:V2]", "potential block, flat or a ramp from V to V2; repeat for several"),
    ("--delta S:X", "delta spike of strength S at X; repeat for several"),
    ("--periodic", "repeat the block pattern across the well"),
    ("--precision 1|2|3", "bisection tolerance 1e-6, 1e-9, 1e-12 (default 2)"),
    ("--direction D", "increase | decrease (default increase)"),
    ("--level N", "level number (same as the N after state, plot, table)"),
    ("--count N", "number of levels"),
    ("--levels LIST", "levels for evolve, e.g. 1,2"),
    ("--packet X0:SIGMA:K0", "evolve: start from a Gaussian wave packet"),
    ("--t-end T", "evolve: end time (default one slowest beat period)"),
    ("--frames F", "evolve: number of time steps (default 40)"),
    ("--width W, --height H", "plot size in characters (default 72 × 21)"),
    ("--only psi|prob", "plot: draw only ψ or only |ψ|²"),
    ("--range main|ext", "table: the well (0–9999) or past the wall (10000–10199)"),
    ("--from I, --to J, --step K", "table / export / evolve: grid indices and stride"),
    ("--from E1, --to E2", "scatter: energy range"),
    ("--what levels|states", "export: what to write (default levels)"),
    ("--format csv|json", "export: file format (default csv)"),
    ("--out FILE", "write to a file instead of the terminal"),
    ("--csv FILE", "state, search, fixed: write x, V, ψ, |ψ|² for every grid point"),
    ("--open", "share: open the link in the browser"),
    ("--check", "update: only check for a newer release"),
    ("--json", "machine-readable output"),
    ("-h, --help", "help"),
    ("-v, --version", "version"),
];

const PRESET_NOTES: [(&str, &str); 10] = [
    ("default", "step and barrier (the start-up set-up)"),
    ("empty", "empty infinite well"),
    ("barrier", "single barrier, tunnelling"),
    ("doubleWell", "double well, symmetric splitting"),
    ("step", "potential step"),
    ("finiteWell", "finite square well"),
    ("harmonic", "stepped harmonic approximation"),
    ("kronig", "Kronig–Penney lattice, energy bands"),
    ("ramp", "linear ramp across the well"),
    ("delta", "one delta spike in the middle"),
];

enum Fail {
    Usage(String),
    Run(String),
}
type R<T> = Result<T, Fail>;

fn usage<T>(msg: impl Into<String>) -> R<T> {
    Err(Fail::Usage(msg.into()))
}
fn runerr<T>(msg: impl Into<String>) -> R<T> {
    Err(Fail::Run(msg.into()))
}

fn js_round(x: f64) -> f64 {
    (x + 0.5).floor()
}

/// A JSON number the way JavaScript would hold it: integral values as integers.
fn num(x: f64) -> Value {
    if x.is_finite() && x.fract() == 0.0 && x.abs() < 1e15 {
        json!(x as i64)
    } else {
        json!(x)
    }
}

fn number_of(v: &Value) -> Option<f64> {
    let x = match v {
        Value::Number(n) => n.as_f64()?,
        Value::String(s) => {
            let t = s.trim();
            if t.is_empty() {
                return None;
            }
            t.parse::<f64>().ok()?
        }
        Value::Bool(b) => {
            if *b {
                1.0
            } else {
                0.0
            }
        }
        _ => return None,
    };
    if x.is_finite() {
        Some(x)
    } else {
        None
    }
}

// ───────────────────────────── settings ─────────────────────────────

fn block_json(v: f64, x0: f64, xs: f64) -> Value {
    json!({"v": num(v), "x0": num(x0), "xs": num(xs)})
}

pub fn default_config() -> Map<String, Value> {
    let v = json!({
        "E": 4, "Lo": 0, "Ls": 20, "massExponent": 0, "variable": "energy", "direction": "increase",
        "precision": 2, "drawMode": "line", "periodic": false, "levelCount": 16, "view": "diagram",
        "showPsi": true, "showProb": true, "showForbidden": true, "showAll": false,
        "blocks": [block_json(2.0, 8.0, 15.0), block_json(5.0, 5.0, 8.0)],
        "deltas": []
    });
    v.as_object().unwrap().clone()
}

pub fn presets() -> Vec<(&'static str, Map<String, Value>)> {
    let with = |pairs: Vec<(&str, Value)>| {
        let mut c = default_config();
        for (k, v) in pairs {
            c.insert(k.to_string(), v);
        }
        c
    };
    let harmonic: Vec<Value> = (0..20)
        .map(|x| {
            let c = x as f64 + 0.5 - 10.0;
            let v: f64 = format!("{:.4}", 0.03 * c * c).parse().unwrap();
            block_json(v, x as f64, x as f64 + 1.0)
        })
        .collect();
    vec![
        ("default", default_config()),
        ("empty", with(vec![("E", num(0.1)), ("blocks", json!([])), ("levelCount", json!(10))])),
        ("barrier", with(vec![("E", json!(1)), ("blocks", json!([block_json(1.5, 9.0, 11.0)])), ("levelCount", json!(14))])),
        (
            "doubleWell",
            with(vec![
                ("E", num(0.2)),
                ("blocks", json!([block_json(3.0, 0.0, 4.0), block_json(3.0, 9.0, 11.0), block_json(3.0, 16.0, 20.0)])),
                ("levelCount", json!(10)),
            ]),
        ),
        ("step", with(vec![("E", json!(1)), ("blocks", json!([block_json(1.0, 10.0, 20.0)])), ("levelCount", json!(14))])),
        (
            "finiteWell",
            with(vec![("E", num(0.3)), ("blocks", json!([block_json(2.0, 0.0, 7.0), block_json(2.0, 13.0, 20.0)])), ("levelCount", json!(12))]),
        ),
        ("harmonic", with(vec![("E", num(0.5)), ("blocks", Value::Array(harmonic)), ("levelCount", json!(12))])),
        (
            "kronig",
            with(vec![
                ("E", num(0.3)),
                ("periodic", json!(true)),
                ("blocks", json!([block_json(3.0, 0.0, 0.5), block_json(0.0, 0.5, 2.5)])),
                ("Ls", json!(20)),
                ("levelCount", json!(24)),
            ]),
        ),
        (
            "ramp",
            with(vec![("E", num(0.5)), ("blocks", json!([{"v": 0, "x0": 0, "xs": 20, "v2": 2}])), ("levelCount", json!(12))]),
        ),
        (
            "delta",
            with(vec![("E", num(0.1)), ("blocks", json!([])), ("deltas", json!([{"s": 1, "x": 10}])), ("levelCount", json!(12))]),
        ),
    ]
}

fn preset(name: &str) -> Option<Map<String, Value>> {
    presets().into_iter().find(|(n, _)| *n == name).map(|(_, c)| c)
}

/// Keeps only known keys with the right types (src/lib/io.js sanitiseConfig).
pub fn sanitise(raw: &Map<String, Value>) -> Map<String, Value> {
    let mut out = default_config();
    for k in ["E", "Lo", "Ls", "massExponent", "levelCount"] {
        if let Some(x) = raw.get(k).and_then(number_of) {
            out.insert(k.into(), num(x));
        }
    }
    if let Some(p) = raw.get("precision").and_then(number_of) {
        if p == 1.0 || p == 2.0 || p == 3.0 {
            out.insert("precision".into(), num(p));
        }
    }
    for (k, allowed) in [
        ("variable", ["energy", "phi1"]),
        ("direction", ["increase", "decrease"]),
        ("drawMode", ["line", "points"]),
        ("view", ["diagram", "raw"]),
    ] {
        if let Some(Value::String(s)) = raw.get(k) {
            if allowed.contains(&s.as_str()) {
                out.insert(k.into(), json!(s));
            }
        }
    }
    for k in ["periodic", "showPsi", "showProb", "showForbidden", "showAll"] {
        if let Some(Value::Bool(b)) = raw.get(k) {
            out.insert(k.into(), json!(*b));
        }
    }
    if let Some(Value::Array(arr)) = raw.get("blocks") {
        let blocks: Vec<Value> = arr
            .iter()
            .filter_map(|b| {
                if !b.is_object() {
                    return None;
                }
                let g = |k: &str| b.get(k).and_then(number_of);
                let mut o = block_json(g("v")?.abs(), g("x0")?, g("xs")?);
                if let Some(v2) = g("v2") {
                    o.as_object_mut().unwrap().insert("v2".into(), num(v2.abs()));
                }
                Some(o)
            })
            .take(256)
            .collect();
        out.insert("blocks".into(), Value::Array(blocks));
    }
    if let Some(Value::Array(arr)) = raw.get("deltas") {
        let deltas: Vec<Value> = arr
            .iter()
            .filter_map(|d| {
                if !d.is_object() {
                    return None;
                }
                let g = |k: &str| d.get(k).and_then(number_of);
                Some(json!({"s": num(g("s")?.abs()), "x": num(g("x")?)}))
            })
            .take(64)
            .collect();
        out.insert("deltas".into(), Value::Array(deltas));
    }
    let f = |m: &Map<String, Value>, k: &str| m[k].as_f64().unwrap();
    out.insert("E".into(), num(f(&out, "E").abs()));
    out.insert("massExponent".into(), num(js_round(f(&out, "massExponent")).clamp(-10.0, 10.0)));
    out.insert("levelCount".into(), num(js_round(f(&out, "levelCount")).clamp(4.0, 40.0)));
    out
}

struct Args {
    command: Option<String>,
    positionals: Vec<String>,
    blocks: Vec<Value>,
    deltas: Vec<Value>,
    flags: HashMap<&'static str, Value>,
}

const VALUE_FLAGS: [(&str, &str); 26] = [
    ("--preset", "preset"), ("--config", "config"), ("-E", "E"), ("--energy", "E"), ("--lo", "Lo"), ("--ls", "Ls"),
    ("--mass", "massExponent"), ("--precision", "precision"), ("--direction", "direction"), ("--level", "level"),
    ("--count", "count"), ("--csv", "csv"), ("--levels", "levels"), ("--t-end", "tEnd"), ("--frames", "frames"),
    ("--width", "width"), ("--height", "height"), ("--only", "only"), ("--range", "range"), ("--from", "from"),
    ("--to", "to"), ("--step", "step"), ("--what", "what"), ("--format", "format"), ("--out", "out"),
    ("--packet", "packet"),
];
const NUMERIC: [&str; 14] = ["E", "Lo", "Ls", "massExponent", "precision", "level", "count", "tEnd", "frames", "width", "height", "from", "to", "step"];
const BOOL_FLAGS: [(&str, &str); 6] = [("--json", "json"), ("--periodic", "periodic"), ("--open", "open"), ("--check", "check"), ("-h", "help"), ("--help", "help")];
const VERSION_FLAGS: [&str; 4] = ["-v", "-V", "--version", "--Version"];

fn to_number(v: &str, name: &str) -> R<f64> {
    let t = v.replace(',', ".");
    let t = t.trim();
    match t.parse::<f64>() {
        Ok(x) if x.is_finite() && !t.is_empty() && !t.to_ascii_lowercase().contains("inf") && !t.to_ascii_lowercase().contains("nan") => Ok(x),
        _ => usage(format!("{name}: not a number: {v}")),
    }
}

fn is_negative_number(a: &str) -> bool {
    let b = a.as_bytes();
    b.len() > 1 && b[0] == b'-' && b[1].is_ascii_digit()
}

fn parse_args(argv: &[String]) -> R<Args> {
    let mut a = Args { command: None, positionals: vec![], blocks: vec![], deltas: vec![], flags: HashMap::new() };
    let mut i = 0;
    while i < argv.len() {
        let arg = argv[i].as_str();
        if VERSION_FLAGS.contains(&arg) {
            a.flags.insert("version", json!(true));
        } else if let Some((_, k)) = BOOL_FLAGS.iter().find(|(f, _)| *f == arg) {
            a.flags.insert(k, json!(true));
        } else if let Some((_, k)) = VALUE_FLAGS.iter().find(|(f, _)| *f == arg) {
            let Some(val) = argv.get(i + 1) else { return usage(format!("{arg} needs a value")) };
            let v = if NUMERIC.contains(k) { num(to_number(val, arg)?) } else { json!(val) };
            a.flags.insert(k, v);
            i += 1;
        } else if arg == "--block" {
            let Some(val) = argv.get(i + 1) else { return usage("--block needs a value") };
            let parts: Vec<&str> = val.split(':').collect();
            if parts.len() != 3 && parts.len() != 4 {
                return usage(format!("--block wants V:X0:XS or V:X0:XS:V2, got {val}"));
            }
            let mut n = [0.0; 4];
            for (j, p) in parts.iter().enumerate() {
                n[j] = to_number(p, "--block")?;
            }
            if parts.len() == 4 {
                a.blocks.push(json!({"v": num(n[0]), "x0": num(n[1]), "xs": num(n[2]), "v2": num(n[3])}));
            } else {
                a.blocks.push(json!({"v": num(n[0]), "x0": num(n[1]), "xs": num(n[2])}));
            }
            i += 1;
        } else if arg == "--delta" {
            let Some(val) = argv.get(i + 1) else { return usage("--delta needs a value") };
            let parts: Vec<&str> = val.split(':').collect();
            if parts.len() != 2 {
                return usage(format!("--delta wants S:X, got {val}"));
            }
            let sv = to_number(parts[0], "--delta")?;
            let x = to_number(parts[1], "--delta")?;
            a.deltas.push(json!({"s": num(sv), "x": num(x)}));
            i += 1;
        } else if arg.starts_with('-') && !is_negative_number(arg) {
            return usage(format!("unknown option {arg}"));
        } else if a.command.is_none() {
            a.command = Some(arg.to_string());
        } else {
            a.positionals.push(arg.to_string());
        }
        i += 1;
    }
    Ok(a)
}

fn flag_f(a: &Args, k: &str) -> Option<f64> {
    a.flags.get(k).and_then(|v| v.as_f64())
}
fn flag_s(a: &Args, k: &str) -> Option<String> {
    a.flags.get(k).and_then(|v| v.as_str()).map(|s| s.to_string())
}
fn flag_b(a: &Args, k: &str) -> bool {
    a.flags.get(k).and_then(|v| v.as_bool()).unwrap_or(false)
}

fn read_json(path: &str) -> R<Value> {
    let text = match fs::read_to_string(path) {
        Ok(t) => t,
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => return usage(format!("{path}: no such file")),
        Err(_) => return usage(format!("{path}: not valid JSON")),
    };
    serde_json::from_str(&text).or_else(|_| usage(format!("{path}: not valid JSON")))
}

/// defaults ← preset ← config file ← explicit options
fn build_config(a: &Args) -> R<Map<String, Value>> {
    let mut cfg = default_config();
    if let Some(p) = flag_s(a, "preset") {
        let Some(pc) = preset(&p) else { return usage(format!("unknown preset {p} (see: qwell presets)")) };
        for (k, v) in pc {
            cfg.insert(k, v);
        }
    }
    if let Some(path) = flag_s(a, "config") {
        let raw = read_json(&path)?;
        let Value::Object(raw) = raw else { return usage(format!("{path}: not valid JSON")) };
        if let Some(f) = raw.get("format") {
            if f != "quantum-config" {
                return usage(format!("{path}: not a quantum-config file"));
            }
        }
        for (k, v) in raw {
            cfg.insert(k, v);
        }
    }
    for k in ["E", "Lo", "Ls", "massExponent", "precision", "direction"] {
        if let Some(v) = a.flags.get(k) {
            cfg.insert(k.into(), v.clone());
        }
    }
    if flag_b(a, "periodic") {
        cfg.insert("periodic".into(), json!(true));
    }
    if !a.blocks.is_empty() {
        cfg.insert("blocks".into(), Value::Array(a.blocks.clone()));
    }
    if !a.deltas.is_empty() {
        cfg.insert("deltas".into(), Value::Array(a.deltas.clone()));
    }
    match cfg.get("direction").and_then(|v| v.as_str()) {
        Some("increase") | Some("decrease") => {}
        _ => return usage("--direction must be increase or decrease"),
    }
    match cfg.get("precision").and_then(|v| v.as_f64()) {
        Some(p) if p == 1.0 || p == 2.0 || p == 3.0 => {}
        _ => return usage("--precision must be 1, 2 or 3"),
    }
    let clean = sanitise(&cfg);
    if !(cf(&clean, "Ls") > cf(&clean, "Lo")) {
        return usage("Ls must be greater than Lo");
    }
    Ok(clean)
}

fn cf(c: &Map<String, Value>, k: &str) -> f64 {
    c[k].as_f64().unwrap_or(0.0)
}

fn blocks_of(c: &Map<String, Value>) -> Vec<Block> {
    c["blocks"]
        .as_array()
        .map(|arr| {
            arr.iter()
                .map(|b| {
                    let (v, x0, xs) = (b["v"].as_f64().unwrap(), b["x0"].as_f64().unwrap(), b["xs"].as_f64().unwrap());
                    match b.get("v2").and_then(|x| x.as_f64()) {
                        Some(v2) => Block::ramp(v, x0, xs, v2),
                        None => Block::new(v, x0, xs),
                    }
                })
                .collect()
        })
        .unwrap_or_default()
}

fn deltas_of(c: &Map<String, Value>) -> Vec<Delta> {
    c.get("deltas")
        .and_then(|d| d.as_array())
        .map(|arr| arr.iter().map(|d| Delta { s: d["s"].as_f64().unwrap(), x: d["x"].as_f64().unwrap() }).collect())
        .unwrap_or_default()
}

fn problem_of(c: &Map<String, Value>) -> Problem {
    Problem::with_deltas(
        cf(c, "Lo"),
        cf(c, "Ls"),
        &blocks_of(c),
        &deltas_of(c),
        cf(c, "massExponent"),
        c["periodic"].as_bool().unwrap_or(false),
    )
    .unwrap()
}

fn physics(c: &Map<String, Value>) -> Value {
    let mut m = Map::new();
    for k in ["E", "Lo", "Ls", "massExponent", "precision", "direction", "periodic", "blocks", "deltas"] {
        m.insert(k.into(), c[k].clone());
    }
    Value::Object(m)
}

fn int_flag(a: &Args, key: &str, fallback: f64, lo: f64, hi: f64) -> R<usize> {
    let v = flag_f(a, key).map(js_round).unwrap_or(fallback);
    if v < lo || v > hi {
        let name = if key == "tEnd" { "t-end" } else { key };
        return usage(format!("--{name} must be between {} and {}", js_number(lo), js_number(hi)));
    }
    Ok(v as usize)
}

fn level_arg(a: &Args) -> R<Option<usize>> {
    let raw = if let Some(p) = a.positionals.first() {
        Some(to_number(p, "level")?)
    } else {
        flag_f(a, "level")
    };
    match raw {
        None => Ok(None),
        Some(r) => {
            let n = js_round(r);
            if n < 1.0 {
                return usage("the level must be 1 or more");
            }
            Ok(Some(n as usize))
        }
    }
}

// ───────────────────────────── shared output pieces ─────────────────────────────

fn pretty(v: &Value) -> Vec<String> {
    to_json(v, Some(2)).split('\n').map(String::from).collect()
}

fn header(c: &Map<String, Value>, p: &Problem) -> String {
    let n = p.blocks.len();
    let d = p.deltas.len();
    format!(
        "qwell {VERSION} · Lo = {}, Ls = {}, m = 10^{}, {n} block{}{}{}",
        sig(cf(c, "Lo")),
        sig(cf(c, "Ls")),
        js_number(cf(c, "massExponent")),
        if n == 1 { "" } else { "s" },
        if d > 0 { format!(", {d} delta{}", if d == 1 { "" } else { "s" }) } else { String::new() },
        if c["periodic"].as_bool().unwrap_or(false) { ", periodic" } else { "" }
    )
}

fn state_report(p: &Problem, st: &State) -> Map<String, Value> {
    let mut m = Map::new();
    m.insert("n".into(), st.n.map_or(Value::Null, |n| json!(n)));
    m.insert("E".into(), num(st.energy));
    m.insert("nodes".into(), json!(st.nodes));
    m.insert("meanX".into(), num(st.obs.mean_x));
    m.insert("deltaX".into(), num(st.obs.delta_x));
    m.insert("meanT".into(), num(st.obs.mean_t));
    m.insert("meanV".into(), num(st.obs.mean_v));
    m.insert("forbidden".into(), num(st.obs.forbidden));
    m.insert("psiMax".into(), num(st.obs.max));
    m.insert("psiMin".into(), num(st.obs.min));
    if let Some(r) = st.residual {
        m.insert("residual".into(), num(r));
    }
    if let (Some(n), true) = (st.n, p.is_empty_well()) {
        m.insert("analytic".into(), num(analytic_level(p, n)));
    }
    m
}

fn state_lines(r: &Map<String, Value>) -> Vec<String> {
    let f = |k: &str| r[k].as_f64().unwrap();
    let mut rows: Vec<(&str, String)> = vec![
        ("level n", r["n"].as_u64().map_or("—".into(), |n| n.to_string())),
        ("energy E", sig(f("E"))),
        ("nodes", r["nodes"].to_string()),
        ("<x>", sig(f("meanX"))),
        ("Δx", sig(f("deltaX"))),
        ("<T>", sig(f("meanT"))),
        ("<V>", sig(f("meanV"))),
        ("P(V > E)", format!("{} %", sig(f("forbidden") * 100.0))),
        ("ψ max", sig(f("psiMax"))),
        ("ψ min", sig(f("psiMin"))),
    ];
    if r.contains_key("residual") {
        rows.push(("ψ(Ls)/ψ max", sig(f("residual"))));
    }
    if r.contains_key("analytic") {
        rows.push(("analytic E", sig(f("analytic"))));
    }
    rows.into_iter().map(|(k, v)| format!("  {}{}", pad_end(k, 13), v)).collect()
}

fn grid_csv(p: &Problem, st: &State) -> String {
    let mut s = String::with_capacity(60 * (p.total + 2));
    s.push_str("i,x,V,psi,psi2\n");
    for i in 0..=p.total {
        let v = st.psi[i];
        s.push_str(&format!("{i},{},{},{},{}\n", sig(p.lo + i as f64 * p.dx), js_number(p.v[i]), expo(v, 10), expo(v * v, 10)));
    }
    s
}

fn write_file(path: &str, text: &str) -> R<()> {
    fs::write(path, text).or_else(|e| runerr(format!("{path}: {e}")))
}

fn resolve_state(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<State> {
    if let Some(n) = level_arg(a)? {
        return Ok(eigenstate(p, n, tol));
    }
    let dir = if c["direction"] == "decrease" { Direction::Decrease } else { Direction::Increase };
    match search_from(p, cf(c, "E"), dir, tol) {
        Search::Found(s) => Ok(s),
        Search::NoLevelBelow => runerr("there is no level below this energy; use --direction increase or a higher --energy"),
        Search::BeyondResolution(n) => runerr(format!("level n = {n} is beyond the grid resolution; lower --mass or --energy")),
    }
}

fn share_url(c: &Map<String, Value>) -> String {
    format!("{LIVE_URL}#s={}", base64(to_json(&Value::Object(c.clone()), None).as_bytes()))
}

fn config_file(c: &Map<String, Value>) -> String {
    let mut m = Map::new();
    m.insert("format".into(), json!("quantum-config"));
    m.insert("version".into(), json!(VERSION));
    for (k, v) in c {
        m.insert(k.clone(), v.clone());
    }
    to_json(&Value::Object(m), Some(2)) + "\n"
}

fn emit(out: &mut Vec<String>, path: Option<String>, text: &str) -> R<()> {
    match path {
        Some(p) => {
            write_file(&p, text)?;
            out.push(format!("written {p}"));
        }
        None => out.extend(text.strip_suffix('\n').unwrap_or(text).split('\n').map(String::from)),
    }
    Ok(())
}

// ───────────────────────────── terminal pictures ─────────────────────────────

fn plot_lines(p: &Problem, st: &State, w: usize, h: usize, only: Option<&str>) -> Vec<String> {
    let n = p.n;
    let idx = |c: usize| ((c as f64 * n as f64) / (w as f64 - 1.0) + 0.5).floor() as usize;
    let row_of = |a: f64| -> usize {
        let r = ((1.0 - a) * (h as f64 - 1.0) / 2.0 + 0.5).floor();
        r.max(0.0).min(h as f64 - 1.0) as usize
    };
    let mut grid = vec![vec![' '; w]; h];
    let mut peak = 0.0f64;
    let mut peak_p = 0.0f64;
    for i in 0..=n {
        peak = peak.max(st.psi[i].abs());
        peak_p = peak_p.max(st.psi[i] * st.psi[i]);
    }
    let z = row_of(0.0);
    for c in 0..w {
        grid[z][c] = '-';
    }
    if p.v_max > 0.0 {
        for c in 0..w {
            let f = p.v[idx(c)] / p.v_max;
            if f > 0.0 {
                for r in row_of(0.85 * f)..z {
                    grid[r][c] = ':';
                }
            }
        }
    }
    if only != Some("psi") && peak_p > 0.0 {
        for c in 0..w {
            let v = st.psi[idx(c)];
            grid[row_of(0.95 * v * v / peak_p)][c] = '.';
        }
    }
    if only != Some("prob") && peak > 0.0 {
        for c in 0..w {
            grid[row_of(st.psi[idx(c)] / peak)][c] = '*';
        }
    }
    let title = match st.n {
        Some(k) => format!("n = {k}   E = {}   nodes = {}", sig(st.energy), st.nodes),
        None => format!("E = {}   (fixed-energy shot, not an eigenstate unless ψ(Ls) = 0)", sig(st.energy)),
    };
    let (left, right, mid) = (sig(p.lo), sig(p.ls), sig((p.lo + p.ls) / 2.0));
    let mut axis = vec![' '; w + 2];
    let mut put = |s: &str, at: i64| {
        for (k, ch) in s.chars().enumerate() {
            let pos = at + k as i64;
            if pos >= 0 && (pos as usize) < axis.len() {
                axis[pos as usize] = ch;
            }
        }
    };
    put(&left, 0);
    put(&mid, ((w + 2) as i64 - mid.chars().count() as i64).div_euclid(2));
    put(&right, (w + 2) as i64 - right.chars().count() as i64);
    let mut out = vec![title];
    out.extend(grid.iter().map(|row| format!("|{}|", row.iter().collect::<String>())));
    out.push(axis.iter().collect::<String>().trim_end().to_string());
    out.push("  * ψ    . |ψ|²    : V(x), scaled    - zero    | infinite walls".into());
    out
}

fn potential_lines(c: &Map<String, Value>, p: &Problem, w: usize) -> Vec<String> {
    let h = 8usize;
    let mut lines = vec![header(c, p)];
    if p.blocks.is_empty() && p.deltas.is_empty() {
        lines.push("  no blocks: V = 0 everywhere inside the walls".into());
    } else if !p.blocks.is_empty() {
        let ramps = p.blocks.iter().any(|b| b.v2.is_some());
        if ramps {
            let rows: Vec<Vec<String>> = p
                .blocks
                .iter()
                .enumerate()
                .map(|(k, b)| vec![(k + 1).to_string(), sig(b.v), b.v2.map(sig).unwrap_or_else(|| "—".into()), sig(b.x0), sig(b.xs)])
                .collect();
            lines.extend(table_lines(&["block", "V", "V2", "x0", "xs"], &rows));
        } else {
            let rows: Vec<Vec<String>> =
                p.blocks.iter().enumerate().map(|(k, b)| vec![(k + 1).to_string(), sig(b.v), sig(b.x0), sig(b.xs)]).collect();
            lines.extend(table_lines(&["block", "V", "x0", "xs"], &rows));
        }
    }
    if !p.deltas.is_empty() {
        let rows: Vec<Vec<String>> = p.deltas.iter().enumerate().map(|(k, d)| vec![(k + 1).to_string(), sig(d.s), sig(d.x)]).collect();
        lines.extend(table_lines(&["delta", "S", "x"], &rows));
    }
    if p.period > 0.0 {
        lines.push(format!("  periodic: the pattern repeats every {} ({} cells)", sig(p.period), js_number(js_round(p.l / p.period))));
    }
    lines.push(format!("  V min = {}, V max = {}", sig(p.v_min), sig(p.v_max)));
    if p.v_max > 0.0 {
        let idx = |col: usize| ((col as f64 * p.n as f64) / (w as f64 - 1.0) + 0.5).floor() as usize;
        let levels: Vec<f64> = (0..w).map(|col| js_round(p.v[idx(col)] / p.v_max * h as f64)).collect();
        for r in 0..h {
            let row: String = levels.iter().map(|l| if ((h - r) as f64) <= *l { '#' } else { ' ' }).collect();
            lines.push(format!("|{row}|"));
        }
        lines.push(format!("+{}+", "-".repeat(w)));
        let (lo, ls) = (sig(p.lo), sig(p.ls));
        let gap = ((w + 2) as i64 - lo.chars().count() as i64 - ls.chars().count() as i64).max(1) as usize;
        lines.push(format!("{lo}{}{ls}", " ".repeat(gap)).trim_end().to_string());
    }
    lines
}

// ───────────────────────────── commands ─────────────────────────────

fn levels_json(p: &Problem, levels: &[(usize, f64)]) -> Vec<Value> {
    let empty = p.is_empty_well();
    levels
        .iter()
        .map(|&(n, e)| {
            let mut m = Map::new();
            m.insert("n".into(), json!(n));
            m.insert("E".into(), num(e));
            if empty {
                m.insert("analytic".into(), num(analytic_level(p, n)));
            }
            Value::Object(m)
        })
        .collect()
}

fn cmd_levels(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    let count = int_flag(a, "count", 10.0, 1.0, 60.0)?;
    let levels = spectrum(p, count, tol, 0);
    let empty = p.is_empty_well();
    if flag_b(a, "json") {
        return Ok(pretty(&json!({"version": VERSION, "config": physics(c), "levels": levels_json(p, &levels)})));
    }
    let rows: Vec<Vec<String>> = levels
        .iter()
        .map(|&(n, e)| if empty { vec![n.to_string(), sig(e), sig(analytic_level(p, n))] } else { vec![n.to_string(), sig(e)] })
        .collect();
    let mut out = vec![header(c, p)];
    out.extend(table_lines(if empty { &["n", "E", "analytic"] } else { &["n", "E"] }, &rows));
    Ok(out)
}

fn cmd_state(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64, kind: &str) -> R<Vec<String>> {
    let st = match kind {
        "state" => eigenstate(p, level_arg(a)?.unwrap_or(1), tol),
        "search" => {
            let plain = Args { command: None, positionals: vec![], blocks: vec![], deltas: vec![], flags: HashMap::new() };
            resolve_state(&plain, c, p, tol)?
        }
        _ => fixed_energy(p, cf(c, "E"), 10f64.powf(-(precision(cf(c, "precision") as u8).unwrap().0 as f64))),
    };
    let mut out = vec![];
    if let Some(path) = flag_s(a, "csv") {
        write_file(&path, &grid_csv(p, &st))?;
    }
    let report = state_report(p, &st);
    if flag_b(a, "json") {
        out.extend(pretty(&json!({"version": VERSION, "config": physics(c), "state": Value::Object(report)})));
    } else {
        out.push(header(c, p));
        out.extend(state_lines(&report));
        if let Some(path) = flag_s(a, "csv") {
            out.push(format!("  {}{}", pad_end("written", 13), path));
        }
    }
    Ok(out)
}

fn cmd_plot(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    let w = int_flag(a, "width", 72.0, 20.0, 400.0)?;
    let h = int_flag(a, "height", 21.0, 7.0, 200.0)?;
    let only = flag_s(a, "only");
    if let Some(o) = &only {
        if o != "psi" && o != "prob" {
            return usage("--only must be psi or prob");
        }
    }
    let st = resolve_state(a, c, p, tol)?;
    let mut out = vec![header(c, p)];
    out.extend(plot_lines(p, &st, w, h, only.as_deref()));
    Ok(out)
}

fn cmd_potential(a: &Args, c: &Map<String, Value>, p: &Problem) -> R<Vec<String>> {
    let w = int_flag(a, "width", 72.0, 20.0, 400.0)?;
    if flag_b(a, "json") {
        let blocks: Vec<Value> = p
            .blocks
            .iter()
            .map(|b| {
                let mut o = block_json(b.v, b.x0, b.xs);
                if let Some(v2) = b.v2 {
                    o.as_object_mut().unwrap().insert("v2".into(), num(v2));
                }
                o
            })
            .collect();
        let deltas: Vec<Value> = p.deltas.iter().map(|d| json!({"s": num(d.s), "x": num(d.x)})).collect();
        return Ok(pretty(
            &json!({"version": VERSION, "config": physics(c), "blocks": blocks, "deltas": deltas, "period": num(p.period), "vMin": num(p.v_min), "vMax": num(p.v_max)}),
        ));
    }
    Ok(potential_lines(c, p, w))
}

fn cmd_table(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    let range = flag_s(a, "range").unwrap_or_else(|| "main".into());
    if range != "main" && range != "ext" {
        return usage("--range must be main or ext");
    }
    let (lo, hi) = if range == "main" { (0, p.n - 1) } else { (p.n, p.total - 1) };
    let from = int_flag(a, "from", lo as f64, lo as f64, hi as f64)?;
    let to = int_flag(a, "to", hi as f64, from as f64, hi as f64)?;
    let step = int_flag(a, "step", if range == "main" { 100.0 } else { 10.0 }, 1.0, 100000.0)?;
    let st = resolve_state(a, c, p, tol)?;
    let idx: Vec<usize> = (from..=to).step_by(step).collect();
    if flag_b(a, "json") {
        let rows: Vec<Value> = idx.iter().map(|&i| json!({"i": i, "x": num(p.lo + i as f64 * p.dx), "psi": num(st.psi[i])})).collect();
        return Ok(pretty(&json!({"n": st.n, "E": num(st.energy), "range": range, "rows": rows})));
    }
    let rows: Vec<Vec<String>> = idx.iter().map(|&i| vec![i.to_string(), fixed(p.lo + i as f64 * p.dx, 4), expo(st.psi[i], 8)]).collect();
    let title = match st.n {
        Some(k) => format!("ψ of level n = {k}, E = {}", sig(st.energy)),
        None => format!("ψ at E = {}", sig(st.energy)),
    };
    let mut out = vec![header(c, p), format!("{title} · indices {from}–{to}, step {step}")];
    out.extend(table_lines(&["i", "x", "ψ"], &rows));
    Ok(out)
}

fn cmd_bands(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    if !(p.period > 0.0) {
        return runerr("bands need a periodic potential: add --periodic or use --preset kronig");
    }
    let cells = js_round(p.l / p.period);
    if cells < 2.0 {
        return runerr("the pattern fits only once in the well; make the period shorter or the well wider");
    }
    let count = int_flag(a, "count", (3.0 * cells).min(60.0), cells, 60.0)?;
    let levels = spectrum(p, count, tol, 0);
    let cells_u = cells as usize;
    let mut bands: Vec<(usize, usize, usize, f64, f64)> = vec![];
    let mut k = 0;
    while k + cells_u <= levels.len() {
        let sl = &levels[k..k + cells_u];
        bands.push((bands.len() + 1, sl[0].0, sl[sl.len() - 1].0, sl[0].1, sl[sl.len() - 1].1));
        k += cells_u;
    }
    let gap = |j: usize| if j + 1 < bands.len() { Some(bands[j + 1].3 - bands[j].4) } else { None };
    if flag_b(a, "json") {
        let arr: Vec<Value> = bands
            .iter()
            .enumerate()
            .map(|(j, b)| {
                json!({"band": b.0, "from": b.1, "to": b.2, "Emin": num(b.3), "Emax": num(b.4), "width": num(b.4 - b.3), "gap": gap(j).map_or(Value::Null, num)})
            })
            .collect();
        return Ok(pretty(&json!({"version": VERSION, "config": physics(c), "cells": cells_u, "bands": arr})));
    }
    let rows: Vec<Vec<String>> = bands
        .iter()
        .enumerate()
        .map(|(j, b)| vec![b.0.to_string(), format!("{}–{}", b.1, b.2), sig(b.3), sig(b.4), sig(b.4 - b.3), gap(j).map_or("—".into(), sig)])
        .collect();
    let mut out = vec![header(c, p), format!("  {cells_u} cells, so each band holds {cells_u} levels")];
    out.extend(table_lines(&["band", "levels", "E min", "E max", "width", "gap above"], &rows));
    Ok(out)
}

fn cmd_tunnel(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    let count = int_flag(a, "count", 10.0, 1.0, 60.0)?;
    let top = count.min(max_resolvable_level(p));
    let rows: Vec<(usize, State)> = (1..=top).map(|n| (n, eigenstate(p, n, tol))).collect();
    if flag_b(a, "json") {
        let arr: Vec<Value> = rows
            .iter()
            .map(|(n, s)| json!({"n": n, "E": num(s.energy), "forbidden": num(s.obs.forbidden), "meanX": num(s.obs.mean_x), "deltaX": num(s.obs.delta_x)}))
            .collect();
        return Ok(pretty(&json!({"version": VERSION, "config": physics(c), "levels": arr})));
    }
    let t: Vec<Vec<String>> = rows
        .iter()
        .map(|(n, s)| vec![n.to_string(), sig(s.energy), format!("{} %", sig(s.obs.forbidden * 100.0)), sig(s.obs.mean_x), sig(s.obs.delta_x)])
        .collect();
    let mut out = vec![header(c, p)];
    out.extend(table_lines(&["n", "E", "P(V > E)", "<x>", "Δx"], &t));
    Ok(out)
}

fn scatter_json(s: &Scatter) -> Value {
    json!({"E": num(s.e), "T": num(s.t), "R": num(s.r)})
}

fn cmd_scatter(a: &Args, c: &Map<String, Value>, p: &Problem) -> R<Vec<String>> {
    let count = int_flag(a, "count", 40.0, 2.0, 2000.0)?;
    let e = cf(c, "E");
    let top = p.v_max.max(e);
    let to = flag_f(a, "to").unwrap_or(if top > 0.0 { 2.0 * top } else { 1.0 });
    let from = flag_f(a, "from").unwrap_or(to / count as f64);
    if !(from > 0.0) || !(to > from) {
        return usage("scatter wants energies 0 < --from < --to");
    }
    let k_max = PI / (12.0 * p.dx);
    let e_max = (k_max * k_max) / (2.0 * p.mass);
    if to > e_max {
        return usage(format!("--to is beyond the grid resolution (at most {})", sig(e_max)));
    }
    let points = scatter_sweep(p, from, to, count);
    let at = if e > 0.0 { Some(transmission(p, e)) } else { None };
    let out_path = flag_s(a, "out");
    if let Some(path) = &out_path {
        let mut text = String::from("E,T,R\n");
        for s in &points {
            text.push_str(&format!("{},{},{}\n", expo(s.e, 15), expo(s.t, 15), expo(s.r, 15)));
        }
        write_file(path, &text)?;
    }
    let mut out = vec![];
    if flag_b(a, "json") {
        let pts: Vec<Value> = points.iter().map(scatter_json).collect();
        let at_v = at.as_ref().map(scatter_json).unwrap_or(Value::Null);
        out.extend(pretty(&json!({"version": VERSION, "config": physics(c), "at": at_v, "from": num(from), "to": num(to), "points": pts})));
    } else {
        out.push(header(c, p));
        out.push("  scattering: walls taken away, V = 0 outside [Lo, Ls], wave coming in from the left".into());
        if let Some(s) = &at {
            out.push(format!("  at E = {}: T = {}, R = {}", sig(s.e), sig(s.t), sig(s.r)));
        }
        let t: Vec<Vec<String>> =
            points.iter().map(|s| vec![sig(s.e), sig(s.t), sig(s.r), "#".repeat(js_round(s.t * 20.0) as usize)]).collect();
        out.extend(table_lines(&["E", "T", "R", "T  0 ─────────── 1"], &t));
    }
    if let Some(path) = out_path {
        out.push(format!("written {path}"));
    }
    Ok(out)
}

fn cmd_analytic(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    let count = int_flag(a, "count", 10.0, 1.0, 60.0)?;
    let rows: Vec<(usize, f64, f64, f64)> = spectrum(p, count, tol, 0)
        .into_iter()
        .map(|(n, e)| {
            let an = analytic_level(p, n);
            (n, e, an, (e - an).abs() / an)
        })
        .collect();
    if flag_b(a, "json") {
        let arr: Vec<Value> = rows.iter().map(|r| json!({"n": r.0, "E": num(r.1), "analytic": num(r.2), "error": num(r.3)})).collect();
        return Ok(pretty(&json!({"version": VERSION, "config": physics(c), "levels": arr})));
    }
    let mut out = vec![header(c, p), "  analytic: E_n = n²π² / (2 m L²)".to_string()];
    if !p.is_empty_well() {
        out.push("  note: the formula is for the empty well; the numerical column includes your blocks".into());
    }
    let t: Vec<Vec<String>> = rows.iter().map(|r| vec![r.0.to_string(), sig(r.1), sig(r.2), expo(r.3, 2)]).collect();
    out.extend(table_lines(&["n", "numerical", "analytic", "rel. error"], &t));
    Ok(out)
}

fn parse_level_list(s: &str) -> R<Vec<usize>> {
    let mut ns: Vec<usize> = vec![];
    for part in s.split(',').map(|p| p.trim()).filter(|p| !p.is_empty()) {
        let n = js_round(to_number(part, "levels")?);
        if n < 1.0 {
            return usage("levels must be a list like 1,2");
        }
        ns.push(n as usize);
    }
    if ns.is_empty() {
        return usage("levels must be a list like 1,2");
    }
    ns.sort_unstable();
    ns.dedup();
    Ok(ns)
}

fn parse_packet(s: &str) -> R<(f64, f64, f64)> {
    let parts: Vec<&str> = s.split(':').collect();
    if parts.len() != 3 {
        return usage(format!("--packet wants X0:SIGMA:K0, got {s}"));
    }
    let x0 = to_number(parts[0], "--packet")?;
    let sigma = to_number(parts[1], "--packet")?;
    let k0 = to_number(parts[2], "--packet")?;
    if !(sigma > 0.0) {
        return usage("--packet: SIGMA must be positive");
    }
    Ok((x0, sigma, k0))
}

fn cmd_evolve(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    let list = a.positionals.first().cloned().or_else(|| flag_s(a, "levels"));
    let ns: Vec<usize>;
    let states: Vec<State>;
    let c_a: Vec<f64>;
    let c_b: Vec<f64>;
    let mut packet: Option<(f64, f64, f64, f64)> = None;
    if let Some(spec) = flag_s(a, "packet") {
        if list.is_some() {
            return usage("evolve takes either levels or --packet, not both");
        }
        let (x0, sigma, k0) = parse_packet(&spec)?;
        let basis = int_flag(a, "count", 40.0, 1.0, 60.0)?;
        let r = packet_coefficients(p, x0, sigma, k0, basis, tol);
        ns = r.states.iter().map(|s| s.n.unwrap()).collect();
        states = r.states;
        c_a = r.c_re;
        c_b = r.c_im;
        packet = Some((x0, sigma, k0, r.captured));
    } else {
        let Some(list) = list else { return usage("evolve needs levels, e.g. qwell evolve 1,2, or --packet X0:SIGMA:K0") };
        ns = parse_level_list(&list)?;
        states = ns.iter().map(|&n| eigenstate(p, n, tol)).collect();
        c_a = vec![1.0 / (states.len() as f64).sqrt(); states.len()];
        c_b = vec![0.0; states.len()];
    }
    let es: Vec<f64> = states.iter().map(|s| s.energy).collect();
    let spread = es.iter().cloned().fold(f64::NEG_INFINITY, f64::max) - es.iter().cloned().fold(f64::INFINITY, f64::min);
    let default_end = if packet.is_some() { (2.0 * PI) / es[0] } else { (2.0 * PI) / if spread > 0.0 { spread } else { es[0] } };
    let t_end = flag_f(a, "tEnd").unwrap_or(default_end);
    if !(t_end > 0.0) {
        return usage("--t-end must be positive");
    }
    let frames = int_flag(a, "frames", 40.0, 1.0, 10000.0)?;
    let step = int_flag(a, "step", 10.0, 1.0, 100000.0)?;
    let out_path = flag_s(a, "out");
    let (n, dx, lo) = (p.n, p.dx, p.lo);
    let mid = (p.lo + p.ls) / 2.0;
    let mut summary: Vec<(usize, f64, f64, f64, f64)> = vec![];
    let mut csv = String::from("frame,t,i,x,prob,re\n");
    let mut re = vec![0.0; n + 1];
    let mut im = vec![0.0; n + 1];
    for f in 0..=frames {
        let t = (t_end * f as f64) / frames as f64;
        re.iter_mut().for_each(|x| *x = 0.0);
        im.iter_mut().for_each(|x| *x = 0.0);
        for (k, st) in states.iter().enumerate() {
            let co = (-st.energy * t).cos();
            let si = (-st.energy * t).sin();
            let cr = c_a[k] * co - c_b[k] * si;
            let ci = c_a[k] * si + c_b[k] * co;
            for i in 0..=n {
                re[i] += cr * st.psi[i];
                im[i] += ci * st.psi[i];
            }
        }
        let (mut px, mut px2, mut left) = (0.0, 0.0, 0.0);
        for i in 0..=n {
            let w = (if i == 0 || i == n { 0.5 } else { 1.0 }) * dx;
            let pr = re[i] * re[i] + im[i] * im[i];
            let x = lo + i as f64 * dx;
            px += w * pr * x;
            px2 += w * pr * x * x;
            if x < mid {
                left += w * pr;
            }
            if out_path.is_some() && i % step == 0 {
                csv.push_str(&format!("{f},{},{i},{},{},{}\n", sig(t), sig(x), expo(pr, 8), expo(re[i], 8)));
            }
        }
        summary.push((f, t, px, (px2 - px * px).max(0.0).sqrt(), left));
    }
    let mut out = vec![];
    if let Some(path) = &out_path {
        write_file(path, &csv)?;
    }
    if flag_b(a, "json") {
        let fr: Vec<Value> = summary
            .iter()
            .map(|s| json!({"frame": s.0, "t": num(s.1), "meanX": num(s.2), "deltaX": num(s.3), "left": num(s.4)}))
            .collect();
        let energies: Vec<Value> = es.iter().map(|e| num(*e)).collect();
        let mut doc = Map::new();
        doc.insert("version".into(), json!(VERSION));
        doc.insert("config".into(), physics(c));
        if let Some((x0, sigma, k0, captured)) = packet {
            doc.insert("packet".into(), json!({"x0": num(x0), "sigma": num(sigma), "k0": num(k0), "captured": num(captured)}));
        }
        doc.insert("levels".into(), json!(ns));
        doc.insert("energies".into(), Value::Array(energies));
        doc.insert("tEnd".into(), num(t_end));
        doc.insert("frames".into(), Value::Array(fr));
        out.extend(pretty(&Value::Object(doc)));
    } else {
        let names: Vec<String> = ns.iter().map(|k| k.to_string()).collect();
        out.push(header(c, p));
        if let Some((x0, sigma, k0, captured)) = packet {
            out.push(format!(
                "  Ψ(0) = Gaussian packet x0 = {}, σ = {}, k0 = {} in {} levels ({} % of it kept),  t from 0 to {} in {frames} steps",
                sig(x0),
                sig(sigma),
                sig(k0),
                ns.len(),
                sig(captured * 100.0),
                sig(t_end)
            ));
        } else {
            out.push(format!("  Ψ = (ψ{}) / √{},  t from 0 to {} in {frames} steps", names.join(" + ψ"), ns.len(), sig(t_end)));
        }
        let t: Vec<Vec<String>> = summary
            .iter()
            .map(|s| vec![s.0.to_string(), sig(s.1), sig(s.2), sig(s.3), format!("{} %", sig(s.4 * 100.0))])
            .collect();
        out.extend(table_lines(&["frame", "t", "<x>", "Δx", "P(x < mid)"], &t));
    }
    if let Some(path) = out_path {
        out.push(format!("written {path}"));
    }
    Ok(out)
}

fn cmd_export(a: &Args, c: &Map<String, Value>, p: &Problem, tol: f64) -> R<Vec<String>> {
    let what = flag_s(a, "what").unwrap_or_else(|| "levels".into());
    let format = flag_s(a, "format").unwrap_or_else(|| "csv".into());
    if what != "levels" && what != "states" {
        return usage("--what must be levels or states");
    }
    if format != "csv" && format != "json" {
        return usage("--format must be csv or json");
    }
    let empty = p.is_empty_well();
    let text = if what == "levels" {
        let levels = spectrum(p, int_flag(a, "count", 10.0, 1.0, 60.0)?, tol, 0);
        if format == "json" {
            to_json(&json!({"version": VERSION, "config": physics(c), "levels": levels_json(p, &levels)}), Some(2)) + "\n"
        } else {
            let mut lines = vec![if empty { "n,E,analytic".to_string() } else { "n,E".to_string() }];
            for (n, e) in &levels {
                lines.push(if empty { format!("{n},{},{}", expo(*e, 15), expo(analytic_level(p, *n), 15)) } else { format!("{n},{}", expo(*e, 15)) });
            }
            lines.join("\n") + "\n"
        }
    } else {
        let count = int_flag(a, "count", 4.0, 1.0, 60.0)?;
        let step = int_flag(a, "step", 10.0, 1.0, 100000.0)?;
        let states: Vec<State> = (1..=count.min(max_resolvable_level(p))).map(|n| eigenstate(p, n, tol)).collect();
        let idx: Vec<usize> = (0..=p.n).step_by(step).collect();
        if format == "json" {
            let xs: Vec<Value> = idx.iter().map(|&i| num(p.lo + i as f64 * p.dx)).collect();
            let vs: Vec<Value> = idx.iter().map(|&i| num(p.v[i])).collect();
            let st: Vec<Value> = states
                .iter()
                .map(|s| json!({"n": s.n, "E": num(s.energy), "nodes": s.nodes, "psi": idx.iter().map(|&i| num(s.psi[i])).collect::<Vec<_>>()}))
                .collect();
            to_json(&json!({"version": VERSION, "config": physics(c), "step": step, "x": xs, "V": vs, "states": st}), None) + "\n"
        } else {
            let names: Vec<String> = states.iter().map(|s| format!("psi{}", s.n.unwrap())).collect();
            let mut lines = vec![format!("i,x,V,{}", names.join(","))];
            for &i in &idx {
                let vals: Vec<String> = states.iter().map(|s| expo(s.psi[i], 10)).collect();
                lines.push(format!("{i},{},{},{}", sig(p.lo + i as f64 * p.dx), js_number(p.v[i]), vals.join(",")));
            }
            lines.join("\n") + "\n"
        }
    };
    let mut out = vec![];
    emit(&mut out, flag_s(a, "out"), &text)?;
    Ok(out)
}

fn finite(v: Option<&Value>) -> bool {
    match v {
        Some(Value::Number(n)) => n.as_f64().map_or(false, f64::is_finite),
        Some(Value::String(s)) => s.trim().parse::<f64>().map_or(false, f64::is_finite) && !s.trim().is_empty(),
        _ => false,
    }
}

fn check_config(path: &str) -> (Vec<String>, Vec<String>) {
    let text = match fs::read_to_string(path) {
        Ok(t) => t,
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => return (vec!["no such file".into()], vec![]),
        Err(_) => return (vec!["not valid JSON".into()], vec![]),
    };
    let raw: Value = match serde_json::from_str(&text) {
        Ok(v) => v,
        Err(_) => return (vec!["not valid JSON".into()], vec![]),
    };
    let mut errors = vec![];
    let mut warnings = vec![];
    let Value::Object(raw) = raw else { return (vec!["the file must hold a JSON object".into()], warnings) };
    if let Some(f) = raw.get("format") {
        if f != "quantum-config" {
            let shown = f.as_str().map(String::from).unwrap_or_else(|| to_json(f, None));
            errors.push(format!("format is \"{shown}\", expected \"quantum-config\""));
        }
    }
    let defaults = default_config();
    for k in raw.keys() {
        if k != "format" && k != "version" && !defaults.contains_key(k) {
            warnings.push(format!("unknown key \"{k}\" is ignored"));
        }
    }
    for k in ["E", "Lo", "Ls", "massExponent", "levelCount"] {
        if raw.contains_key(k) && !finite(raw.get(k)) {
            errors.push(format!("{k} is not a number"));
        }
    }
    let c = sanitise(&raw);
    if finite(raw.get("E")) && number_of(&raw["E"]).unwrap() < 0.0 {
        warnings.push("E is negative; its absolute value is used".into());
    }
    if !(cf(&c, "Ls") > cf(&c, "Lo")) {
        errors.push("Ls must be greater than Lo".into());
    }
    if raw.contains_key("precision") {
        let ok = finite(raw.get("precision")) && [1.0, 2.0, 3.0].contains(&number_of(&raw["precision"]).unwrap());
        if !ok {
            errors.push("precision must be 1, 2 or 3".into());
        }
    }
    if let Some(d) = raw.get("direction") {
        if d != "increase" && d != "decrease" {
            errors.push("direction must be increase or decrease".into());
        }
    }
    if let Some(b) = raw.get("blocks") {
        if !b.is_array() {
            errors.push("blocks must be a list".into());
        }
    }
    if let Some(Value::Array(blocks)) = raw.get("blocks") {
        for (k, b) in blocks.iter().enumerate() {
            let vals: Vec<Option<&Value>> = ["v", "x0", "xs"].iter().map(|key| b.get(key)).collect();
            if !vals.iter().all(|v| finite(*v)) {
                errors.push(format!("block {}: v, x0 and xs must be numbers", k + 1));
                continue;
            }
            let n: Vec<f64> = vals.iter().map(|v| number_of(v.unwrap()).unwrap()).collect();
            if n[0] < 0.0 {
                warnings.push(format!("block {}: negative height {} is used as {}", k + 1, sig(n[0]), sig(-n[0])));
            }
            match b.get("v2") {
                None | Some(Value::Null) => {}
                Some(v2) if !finite(Some(v2)) => errors.push(format!("block {}: v2 must be a number", k + 1)),
                Some(v2) => {
                    let v2 = number_of(v2).unwrap();
                    if v2 < 0.0 {
                        warnings.push(format!("block {}: negative v2 {} is used as {}", k + 1, sig(v2), sig(-v2)));
                    }
                }
            }
            if !(n[2] > n[1]) {
                errors.push(format!("block {}: xs must be greater than x0", k + 1));
            } else if n[2] <= cf(&c, "Lo") || n[1] >= cf(&c, "Ls") {
                warnings.push(format!("block {}: lies outside the well and has no effect", k + 1));
            }
        }
    }
    if let Some(d) = raw.get("deltas") {
        if !d.is_array() {
            errors.push("deltas must be a list".into());
        }
    }
    if let Some(Value::Array(deltas)) = raw.get("deltas") {
        for (k, d) in deltas.iter().enumerate() {
            let vals: Vec<Option<&Value>> = ["s", "x"].iter().map(|key| d.get(key)).collect();
            if !vals.iter().all(|v| finite(*v)) {
                errors.push(format!("delta {}: s and x must be numbers", k + 1));
                continue;
            }
            let sv = number_of(vals[0].unwrap()).unwrap();
            let x = number_of(vals[1].unwrap()).unwrap();
            if sv < 0.0 {
                warnings.push(format!("delta {}: negative strength {} is used as {}", k + 1, sig(sv), sig(-sv)));
            }
            if x <= cf(&c, "Lo") || x >= cf(&c, "Ls") {
                warnings.push(format!("delta {}: lies on or outside the walls and has no effect", k + 1));
            }
        }
    }
    (errors, warnings)
}

fn cmd_config(a: &Args) -> R<Vec<String>> {
    match a.positionals.first().map(|s| s.as_str()) {
        Some("new") => {
            let c = build_config(a)?;
            let path = a.positionals.get(1).cloned().or_else(|| flag_s(a, "out")).unwrap_or_else(|| "quantum-config.json".into());
            write_file(&path, &config_file(&c))?;
            Ok(vec![format!("written {path}")])
        }
        Some("show") => {
            let text = config_file(&build_config(a)?);
            Ok(text.trim_end_matches('\n').split('\n').map(String::from).collect())
        }
        Some("check") => {
            let Some(path) = a.positionals.get(1).cloned().or_else(|| flag_s(a, "config")) else {
                return usage("config check needs a file: qwell config check quantum-config.json");
            };
            let (errors, warnings) = check_config(&path);
            let mut out: Vec<String> = errors.iter().map(|e| format!("error: {e}")).collect();
            out.extend(warnings.iter().map(|w| format!("warning: {w}")));
            if errors.is_empty() {
                let tail = if warnings.is_empty() {
                    String::new()
                } else {
                    format!(" ({} warning{})", warnings.len(), if warnings.len() == 1 { "" } else { "s" })
                };
                out.push(format!("{path}: ok{tail}"));
                Ok(out)
            } else {
                runerr(out.join("\n"))
            }
        }
        _ => usage("config needs a subcommand: new, show or check"),
    }
}

fn open_browser(url: &str) {
    let (cmd, args): (&str, Vec<&str>) = if cfg!(windows) {
        ("cmd", vec!["/c", "start", "", url])
    } else if cfg!(target_os = "macos") {
        ("open", vec![url])
    } else {
        ("xdg-open", vec![url])
    };
    let _ = std::process::Command::new(cmd)
        .args(args)
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null())
        .spawn();
}

fn cmd_share(a: &Args) -> R<Vec<String>> {
    let url = share_url(&build_config(a)?);
    if flag_b(a, "open") {
        open_browser(&url);
    }
    Ok(vec![url])
}

fn cmd_presets(a: &Args) -> R<Vec<String>> {
    if a.positionals.first().map(|s| s.as_str()) == Some("show") {
        let name = a.positionals.get(1);
        return match name.and_then(|n| preset(n)) {
            Some(c) => Ok(pretty(&Value::Object(c))),
            None => usage(match name {
                Some(n) => format!("unknown preset {n} (see: qwell presets)"),
                None => "unknown preset (see: qwell presets)".into(),
            }),
        };
    }
    if let Some(s) = a.positionals.first() {
        return usage(format!("unknown presets subcommand {s}"));
    }
    if flag_b(a, "json") {
        let mut m = Map::new();
        for (n, c) in presets() {
            m.insert(n.into(), Value::Object(c));
        }
        return Ok(pretty(&Value::Object(m)));
    }
    Ok(PRESET_NOTES.iter().map(|(n, note)| format!("  {}{}", pad_end(n, 12), note)).collect())
}

const COMPLETION_VALUES: [(&str, &[&str]); 7] = [
    ("--preset", &["default", "empty", "barrier", "doubleWell", "step", "finiteWell", "harmonic", "kronig", "ramp", "delta"]),
    ("--direction", &["increase", "decrease"]),
    ("--precision", &["1", "2", "3"]),
    ("--only", &["psi", "prob"]),
    ("--range", &["main", "ext"]),
    ("--what", &["levels", "states"]),
    ("--format", &["csv", "json"]),
];
const COMPLETION_OPTIONS: [&str; 33] = [
    "--preset", "--config", "--energy", "--lo", "--ls", "--mass", "--block", "--delta", "--periodic", "--precision", "--direction",
    "--level", "--count", "--levels", "--packet", "--t-end", "--frames", "--width", "--height", "--only", "--range", "--from", "--to",
    "--step", "--what", "--format", "--out", "--csv", "--open", "--check", "--json", "--help", "--version",
];

pub fn completion_script(shell: &str) -> Option<String> {
    let cmds: Vec<&str> = COMMANDS.iter().map(|c| c.0).collect();
    let cmds = cmds.join(" ");
    let opts = COMPLETION_OPTIONS.join(" ");
    let values = |o: &str| COMPLETION_VALUES.iter().find(|(k, _)| *k == o).map(|(_, v)| *v);
    match shell {
        "bash" | "zsh" => {
            let mut l = vec![format!("# qwell completion — add to your shell profile: eval \"$(qwell completion {shell})\"")];
            if shell == "zsh" {
                l.push("autoload -U +X bashcompinit && bashcompinit".into());
            }
            l.extend(
                ["_qwell() {", "  local cur prev", "  cur=\"${COMP_WORDS[COMP_CWORD]}\"", "  prev=\"${COMP_WORDS[COMP_CWORD-1]}\"", "  case \"$prev\" in"]
                    .map(String::from),
            );
            for (o, v) in COMPLETION_VALUES {
                l.push(format!("    {o}) COMPREPLY=($(compgen -W \"{}\" -- \"$cur\")); return ;;", v.join(" ")));
            }
            l.push("    --config|--out|--csv) COMPREPLY=($(compgen -f -- \"$cur\")); return ;;".into());
            l.push("  esac".into());
            l.push("  if [ \"$COMP_CWORD\" -eq 1 ]; then".into());
            l.push(format!("    COMPREPLY=($(compgen -W \"{cmds}\" -- \"$cur\"))"));
            l.push("  else".into());
            l.push(format!("    COMPREPLY=($(compgen -W \"{opts}\" -- \"$cur\"))"));
            l.push("  fi".into());
            l.push("}".into());
            l.push("complete -F _qwell qwell qw".into());
            Some(l.join("\n"))
        }
        "fish" => {
            let mut l = vec!["# qwell completion — save as ~/.config/fish/completions/qwell.fish".to_string()];
            for prog in ["qwell", "qw"] {
                l.push(format!("complete -c {prog} -f -n \"__fish_use_subcommand\" -a \"{cmds}\""));
                for o in COMPLETION_OPTIONS {
                    let tail = values(o).map(|v| format!(" -xa \"{}\"", v.join(" "))).unwrap_or_default();
                    l.push(format!("complete -c {prog} -l {}{tail}", &o[2..]));
                }
            }
            Some(l.join("\n"))
        }
        "powershell" => {
            let q = |s: &str| format!("'{s}'");
            let mut l = vec![
                "# qwell completion — add to $PROFILE: qwell completion powershell | Out-String | Invoke-Expression".to_string(),
                "Register-ArgumentCompleter -Native -CommandName qwell, qw -ScriptBlock {".into(),
                "  param($wordToComplete, $commandAst, $cursorPosition)".into(),
                format!("  $commands = @({})", COMMANDS.iter().map(|c| q(c.0)).collect::<Vec<_>>().join(", ")),
                format!("  $options = @({})", COMPLETION_OPTIONS.iter().map(|o| q(o)).collect::<Vec<_>>().join(", ")),
                "  $values = @{".into(),
            ];
            for (o, v) in COMPLETION_VALUES {
                l.push(format!("    '{o}' = @({})", v.iter().map(|x| q(x)).collect::<Vec<_>>().join(", ")));
            }
            l.extend(
                [
                    "  }",
                    "  $words = $commandAst.CommandElements | ForEach-Object { $_.ToString() }",
                    "  $prev = if ($words.Count -ge 2) { $words[$words.Count - 1] } else { \"\" }",
                    "  if ($wordToComplete -ne \"\" -and $words.Count -ge 2) { $prev = $words[$words.Count - 2] }",
                    "  if ($values.ContainsKey($prev)) { $list = $values[$prev] }",
                    "  elseif ($words.Count -le 2 -and -not $wordToComplete.StartsWith(\"-\")) { $list = $commands }",
                    "  else { $list = $options }",
                    "  $list | Where-Object { $_ -like \"$wordToComplete*\" } | ForEach-Object { [System.Management.Automation.CompletionResult]::new($_, $_, 'ParameterValue', $_) }",
                    "}",
                ]
                .map(String::from),
            );
            Some(l.join("\n"))
        }
        _ => None,
    }
}

fn main_help() -> Vec<String> {
    let mut l: Vec<String> = vec![
        format!("qwell {VERSION} — the one-dimensional Schrödinger equation in an infinite well"),
        String::new(),
        "Usage: qwell <command> [options]      (short name: qw)".into(),
        String::new(),
        "Commands".into(),
    ];
    l.extend(COMMANDS.iter().map(|(n, s, _)| format!("  {}{}", pad_end(n, 12), s)));
    l.push(String::new());
    l.push("Options".into());
    l.extend(OPTIONS.iter().map(|(o, d)| format!("  {}{}", pad_end(o, 28), d)));
    l.extend(
        [
            "",
            "Examples",
            "  qwell levels --preset kronig --count 16",
            "  qwell search -E 4 --block 2:8:15 --block 5:5:8",
            "  qwell plot 3 --preset doubleWell",
            "  qwell evolve 1,2 --preset doubleWell",
            "  qwell scatter --preset barrier",
            "  qwell evolve --packet 6:1:2",
            "  qwell help evolve",
        ]
        .map(String::from),
    );
    l
}

fn command_help(name: &str) -> Option<Vec<String>> {
    COMMANDS.iter().find(|c| c.0 == name).map(|(n, s, u)| {
        vec![
            format!("qwell {n} — {s}"),
            String::new(),
            format!("Usage: {u}"),
            String::new(),
            "Settings options (--preset, --config, -E, --lo, --ls, --mass, --block, --delta, --periodic, --precision) apply to every command that computes.".into(),
            "See: qwell --help".into(),
        ]
    })
}

// ── environment-dependent commands (not part of the cross-edition parity test) ──

const SETTINGS_FLAGS: [&str; 9] = ["preset", "config", "E", "Lo", "Ls", "massExponent", "precision", "direction", "periodic"];

const GUI_MISSING: &str =
    "the desktop app comes with the Python edition: pip install qwell, then run qwell-gui (qwell web opens the app in the browser)";

mod web_assets {
    include!(concat!(env!("OUT_DIR"), "/web_assets.rs"));
}

fn mime(path: &str) -> &'static str {
    match path.rsplit('.').next().unwrap_or("") {
        "html" => "text/html; charset=utf-8",
        "js" => "text/javascript; charset=utf-8",
        "css" => "text/css; charset=utf-8",
        "svg" => "image/svg+xml",
        "png" => "image/png",
        "woff" => "font/woff",
        "woff2" => "font/woff2",
        "json" | "webmanifest" => "application/json",
        _ => "application/octet-stream",
    }
}

/// Serves the bundled web app on 127.0.0.1 until Ctrl+C.
fn serve_bundled(fragment: &str) -> R<()> {
    use std::io::{BufRead, BufReader, Write};
    let listener = std::net::TcpListener::bind("127.0.0.1:0").or_else(|e| runerr(format!("cannot start the local server: {e}")))?;
    let port = listener.local_addr().map(|a| a.port()).unwrap_or(0);
    let url = format!("http://127.0.0.1:{port}/{fragment}");
    println!("qwell web app: {url}");
    println!("Ctrl+C to stop");
    open_browser(&url);
    for stream in listener.incoming().flatten() {
        let mut stream = stream;
        let mut line = String::new();
        if BufReader::new(&stream).read_line(&mut line).is_err() {
            continue;
        }
        let path = line.split_whitespace().nth(1).unwrap_or("/");
        let path = path.split(['?', '#']).next().unwrap_or("/").trim_start_matches('/');
        let path = if path.is_empty() || path.ends_with('/') { format!("{path}index.html") } else { path.to_string() };
        let reply = match web_assets::ASSETS.iter().find(|(p, _)| *p == path) {
            Some((p, body)) => {
                let mut r = format!("HTTP/1.1 200 OK\r\nContent-Type: {}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n", mime(p), body.len()).into_bytes();
                r.extend_from_slice(body);
                r
            }
            None => b"HTTP/1.1 404 Not Found\r\nContent-Length: 9\r\nConnection: close\r\n\r\nnot found".to_vec(),
        };
        let _ = stream.write_all(&reply);
    }
    Ok(())
}

fn cmd_web(a: &Args) -> R<Vec<String>> {
    let has = !a.blocks.is_empty() || !a.deltas.is_empty() || SETTINGS_FLAGS.iter().any(|k| a.flags.contains_key(k));
    let fragment = if has { share_url(&build_config(a)?)[LIVE_URL.len()..].to_string() } else { String::new() };
    if !web_assets::ASSETS.is_empty() {
        serve_bundled(&fragment)?;
        return Ok(vec![]);
    }
    let url = format!("{LIVE_URL}{fragment}");
    open_browser(&url);
    Ok(vec![format!("qwell web app: {url}"), "This build has no bundled web app, so the live app opens.".into()])
}

fn cmd_info() -> Vec<String> {
    let exe = std::env::current_exe().map(|p| p.display().to_string()).unwrap_or_else(|_| "?".into());
    vec![
        format!("qwell {VERSION} (Rust edition, crates.io qwell)"),
        format!("  built for   {}-{}", std::env::consts::OS, std::env::consts::ARCH),
        format!("  program     {exe}"),
        if web_assets::ASSETS.is_empty() { "  web app     not bundled (qwell web opens the live app)".into() } else { "  web app     bundled (qwell web works offline)".into() },
        format!("  live app    {LIVE_URL}"),
        format!("  source      {REPO_URL}"),
        "  also        pip install qwell (desktop window) · npm install -g @bayramkotan/qwell".into(),
    ]
}

fn cmd_update(a: &Args) -> i32 {
    let search = std::process::Command::new("cargo").args(["search", "qwell", "--limit", "1"]).output();
    let latest = search.ok().and_then(|o| {
        let text = String::from_utf8_lossy(&o.stdout).to_string();
        text.lines().find(|l| l.starts_with("qwell ")).and_then(|l| l.split('"').nth(1).map(String::from))
    });
    let Some(latest) = latest else {
        eprintln!("qwell: could not reach crates.io (is cargo installed?)");
        return 1;
    };
    if latest == VERSION {
        println!("qwell {VERSION} is up to date");
        return 0;
    }
    println!("qwell {VERSION} → {latest} available");
    if flag_b(a, "check") {
        return 0;
    }
    match std::process::Command::new("cargo").args(["install", "qwell"]).status() {
        Ok(s) if s.success() => 0,
        _ => 1,
    }
}

// ───────────────────────────── entry point ─────────────────────────────

/// Runs one command and returns (exit code, output lines, error lines) without printing.
pub fn execute(argv: &[String]) -> (i32, Vec<String>, Vec<String>) {
    let a = match parse_args(argv) {
        Ok(a) => a,
        Err(Fail::Usage(m)) | Err(Fail::Run(m)) => return (2, vec![], vec![format!("qwell: {m}"), "Try: qwell --help".into()]),
    };
    if flag_b(&a, "version") && a.command.is_none() {
        return (0, vec![format!("qwell {VERSION}")], vec![]);
    }
    let cmd = a.command.clone().unwrap_or_else(|| "levels".into());
    if flag_b(&a, "help") || cmd == "help" {
        let topic = if cmd == "help" { a.positionals.first().cloned() } else { a.command.clone() };
        if let Some(t) = &topic {
            if command_help(t).is_none() {
                return (2, vec![], vec![format!("qwell: unknown command {t}"), "Try: qwell --help".into()]);
            }
        }
        return (0, topic.map(|t| command_help(&t).unwrap()).unwrap_or_else(main_help), vec![]);
    }
    let result: R<Vec<String>> = (|| {
        match cmd.as_str() {
            "version" => return Ok(vec![format!("qwell {VERSION}")]),
            "presets" => return cmd_presets(&a),
            "config" => return cmd_config(&a),
            "share" => return cmd_share(&a),
            "completion" => {
                return match a.positionals.first().and_then(|s| completion_script(s)) {
                    Some(s) => Ok(s.split('\n').map(String::from).collect()),
                    None => usage("completion needs a shell: bash, zsh, fish or powershell"),
                }
            }
            "info" => return Ok(cmd_info()),
            "web" => return cmd_web(&a),
            "gui" => {
                // the desktop app is the Python edition's qwell-gui; pass the options through
                let rest: Vec<&String> = argv.iter().filter(|x| x.as_str() != "gui").collect();
                return match std::process::Command::new("qwell-gui").args(rest).spawn() {
                    Ok(_) => Ok(vec!["qwell: opening the desktop app (qwell-gui)".into()]),
                    Err(_) => runerr(GUI_MISSING),
                };
            }
            "levels" | "search" | "state" | "fixed" | "plot" | "potential" | "table" | "bands" | "tunnel" | "scatter" | "analytic"
            | "evolve" | "export" => {}
            other => return Err(Fail::Usage(format!("unknown command {other}\nTry: qwell --help"))),
        }
        let c = build_config(&a)?;
        let p = problem_of(&c);
        let tol = precision(cf(&c, "precision") as u8).unwrap().1;
        match cmd.as_str() {
            "levels" => cmd_levels(&a, &c, &p, tol),
            "search" => cmd_state(&a, &c, &p, tol, "search"),
            "state" => cmd_state(&a, &c, &p, tol, "state"),
            "fixed" => cmd_state(&a, &c, &p, tol, "fixed"),
            "plot" => cmd_plot(&a, &c, &p, tol),
            "potential" => cmd_potential(&a, &c, &p),
            "table" => cmd_table(&a, &c, &p, tol),
            "bands" => cmd_bands(&a, &c, &p, tol),
            "tunnel" => cmd_tunnel(&a, &c, &p, tol),
            "scatter" => cmd_scatter(&a, &c, &p),
            "analytic" => cmd_analytic(&a, &c, &p, tol),
            "evolve" => cmd_evolve(&a, &c, &p, tol),
            _ => cmd_export(&a, &c, &p, tol),
        }
    })();
    match result {
        Ok(lines) => (0, lines, vec![]),
        Err(Fail::Usage(m)) => {
            let mut parts = m.split('\n');
            let mut e = vec![format!("qwell: {}", parts.next().unwrap_or(""))];
            e.extend(parts.map(String::from));
            (2, vec![], e)
        }
        Err(Fail::Run(m)) => {
            let mut parts = m.split('\n');
            let mut e = vec![format!("qwell: {}", parts.next().unwrap_or(""))];
            e.extend(parts.map(String::from));
            (1, vec![], e)
        }
    }
}

/// The `qwell` / `qw` programs.
pub fn main_with(argv: &[String]) -> i32 {
    if let Ok(a) = parse_args(argv) {
        if !flag_b(&a, "help") && a.command.as_deref() == Some("update") {
            return cmd_update(&a);
        }
    }
    let (code, lines, errors) = execute(argv);
    if !lines.is_empty() {
        println!("{}", lines.join("\n"));
    }
    if !errors.is_empty() {
        eprintln!("{}", errors.join("\n"));
    }
    code
}
