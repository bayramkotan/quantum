//! qwell command line (Rust edition) — the same commands and options as the
//! Python (`pip install qwell`) and Node (`npm install -g @bayramkotan/qwell`) editions.

use qwell::{
    analytic_level, eigenstate, fixed_energy, precision, search_from, spectrum, Block, Direction, Problem, Search,
    State,
};
use serde_json::{json, Map, Value};
use std::fs;
use std::io::Write;
use std::process::ExitCode;

const VERSION: &str = env!("CARGO_PKG_VERSION");

fn help() -> String {
    format!(
        "qwell {VERSION} — the one-dimensional Schrödinger equation in an infinite well

Usage: qwell <command> [options]

Commands
  levels      the first energy levels (default)
  search      eigenstate found from --energy, upward or downward (\"Find the function\")
  state       eigenstate number --level
  fixed       shoot ψ at a fixed --energy and report ψ(Ls) (\"Vary: Phi(1)\")
  presets     list the built-in examples
  web         where to find the interactive web app
  version     print the version

Options
  --preset NAME          start from a built-in example (see: qwell presets)
  --config FILE          settings saved by the web app (quantum-config.json)
  -E, --energy X         energy E                        (default 4)
  --lo X, --ls X         walls of the infinite well      (default 0 and 20)
  --mass N               mass exponent, m = 10^N         (default 0)
  --block V:X0:XS        potential block; repeat for several
  --periodic             repeat the block pattern across the well
  --precision 1|2|3      bisection tolerance 1e-6, 1e-9, 1e-12 (default 2)
  --direction D          increase | decrease             (default increase)
  --level N              level for \"state\"
  --count N              number of levels for \"levels\"   (default 10)
  --csv FILE             write x, V, ψ, |ψ|² for every grid point
  --json                 machine-readable output
  -h, --help             this help

Examples
  qwell levels --preset kronig --count 16
  qwell search -E 4 --block 2:8:15 --block 5:5:8
  qwell state --level 3 --preset doubleWell --csv psi3.csv
"
    )
}

#[derive(Clone, Debug)]
struct Config {
    e: f64,
    lo: f64,
    ls: f64,
    mass_exponent: f64,
    precision: u8,
    direction: Direction,
    periodic: bool,
    blocks: Vec<Block>,
}

fn b(v: f64, x0: f64, xs: f64) -> Block {
    Block::new(v, x0, xs)
}

fn default_config() -> Config {
    Config {
        e: 4.0,
        lo: 0.0,
        ls: 20.0,
        mass_exponent: 0.0,
        precision: 2,
        direction: Direction::Increase,
        periodic: false,
        blocks: vec![b(2.0, 8.0, 15.0), b(5.0, 5.0, 8.0)],
    }
}

const PRESET_NAMES: [(&str, &str); 8] = [
    ("default", "step and barrier (the start-up set-up)"),
    ("empty", "empty infinite well"),
    ("barrier", "single barrier, tunnelling"),
    ("doubleWell", "double well, symmetric splitting"),
    ("step", "potential step"),
    ("finiteWell", "finite square well"),
    ("harmonic", "stepped harmonic approximation"),
    ("kronig", "Kronig–Penney lattice, energy bands"),
];

/// The built-in examples, as in src/presets.js.
fn preset(name: &str) -> Option<Config> {
    let mut c = default_config();
    match name {
        "default" => {}
        "empty" => {
            c.e = 0.1;
            c.blocks = vec![];
        }
        "barrier" => {
            c.e = 1.0;
            c.blocks = vec![b(1.5, 9.0, 11.0)];
        }
        "doubleWell" => {
            c.e = 0.2;
            c.blocks = vec![b(3.0, 0.0, 4.0), b(3.0, 9.0, 11.0), b(3.0, 16.0, 20.0)];
        }
        "step" => {
            c.e = 1.0;
            c.blocks = vec![b(1.0, 10.0, 20.0)];
        }
        "finiteWell" => {
            c.e = 0.3;
            c.blocks = vec![b(2.0, 0.0, 7.0), b(2.0, 13.0, 20.0)];
        }
        "harmonic" => {
            c.e = 0.5;
            c.blocks = (0..20)
                .map(|x| {
                    let cc = x as f64 + 0.5 - 10.0;
                    let v: f64 = format!("{:.4}", 0.03 * cc * cc).parse().unwrap();
                    b(v, x as f64, x as f64 + 1.0)
                })
                .collect();
        }
        "kronig" => {
            c.e = 0.3;
            c.periodic = true;
            c.blocks = vec![b(3.0, 0.0, 0.5), b(0.0, 0.5, 2.5)];
        }
        _ => return None,
    }
    Some(c)
}

fn preset_json(name: &str) -> Value {
    let c = preset(name).unwrap();
    config_json(&c)
}

fn config_json(c: &Config) -> Value {
    json!({
        "E": num(c.e),
        "Lo": num(c.lo),
        "Ls": num(c.ls),
        "massExponent": num(c.mass_exponent),
        "precision": c.precision,
        "direction": match c.direction { Direction::Increase => "increase", Direction::Decrease => "decrease" },
        "periodic": c.periodic,
        "blocks": c.blocks.iter().map(|b| json!({"v": num(b.v), "x0": num(b.x0), "xs": num(b.xs)})).collect::<Vec<_>>(),
    })
}

/// Integral values print without ".0" in JSON, like JavaScript.
fn num(x: f64) -> Value {
    if x.is_finite() && x.fract() == 0.0 && x.abs() < 1e15 {
        json!(x as i64)
    } else {
        json!(x)
    }
}

/// Ten significant digits, trailing zeros dropped (as Number(x.toPrecision(10)) in JavaScript).
fn sig(x: f64) -> String {
    if !x.is_finite() {
        return format!("{x}");
    }
    let y: f64 = format!("{:.9e}", x).parse().unwrap();
    if y == 0.0 {
        return "0".into();
    }
    let a = y.abs();
    if (1e-6..1e21).contains(&a) {
        format!("{y}")
    } else {
        format!("{y:e}")
    }
}

struct Args {
    command: Option<String>,
    blocks: Vec<Block>,
    help: bool,
    json: bool,
    periodic: bool,
    preset: Option<String>,
    config: Option<String>,
    e: Option<f64>,
    lo: Option<f64>,
    ls: Option<f64>,
    mass: Option<f64>,
    precision: Option<f64>,
    direction: Option<String>,
    level: Option<f64>,
    count: Option<f64>,
    csv: Option<String>,
}

fn parse_num(v: &str, name: &str) -> Result<f64, String> {
    v.replace(',', ".")
        .parse::<f64>()
        .ok()
        .filter(|x| x.is_finite())
        .ok_or_else(|| format!("{name}: not a number: {v}"))
}

fn parse_args(argv: &[String]) -> Result<Args, String> {
    let mut a = Args {
        command: None,
        blocks: vec![],
        help: false,
        json: false,
        periodic: false,
        preset: None,
        config: None,
        e: None,
        lo: None,
        ls: None,
        mass: None,
        precision: None,
        direction: None,
        level: None,
        count: None,
        csv: None,
    };
    let mut i = 0;
    while i < argv.len() {
        let arg = argv[i].as_str();
        let value = |i: usize| -> Result<String, String> {
            argv.get(i + 1).cloned().ok_or_else(|| format!("{arg} needs a value"))
        };
        match arg {
            "-h" | "--help" => a.help = true,
            "--json" => a.json = true,
            "--periodic" => a.periodic = true,
            "--preset" => {
                a.preset = Some(value(i)?);
                i += 1;
            }
            "--config" => {
                a.config = Some(value(i)?);
                i += 1;
            }
            "--csv" => {
                a.csv = Some(value(i)?);
                i += 1;
            }
            "--direction" => {
                a.direction = Some(value(i)?);
                i += 1;
            }
            "-E" | "--energy" | "--lo" | "--ls" | "--mass" | "--precision" | "--level" | "--count" => {
                let x = parse_num(&value(i)?, arg)?;
                match arg {
                    "-E" | "--energy" => a.e = Some(x),
                    "--lo" => a.lo = Some(x),
                    "--ls" => a.ls = Some(x),
                    "--mass" => a.mass = Some(x),
                    "--precision" => a.precision = Some(x),
                    "--level" => a.level = Some(x),
                    _ => a.count = Some(x),
                }
                i += 1;
            }
            "--block" => {
                let v = value(i)?;
                let parts: Vec<&str> = v.split(':').collect();
                if parts.len() != 3 {
                    return Err(format!("--block wants V:X0:XS, got {v}"));
                }
                let n: Result<Vec<f64>, String> = parts.iter().map(|p| parse_num(p, "--block")).collect();
                let n = n?;
                a.blocks.push(Block::new(n[0], n[1], n[2]));
                i += 1;
            }
            s if s.starts_with('-') => return Err(format!("unknown option {s}")),
            s => {
                if a.command.is_some() {
                    return Err(format!("unexpected argument {s}"));
                }
                a.command = Some(s.to_string());
            }
        }
        i += 1;
    }
    Ok(a)
}

/// Math.round: halves go up.
fn js_round(x: f64) -> f64 {
    (x + 0.5).floor()
}

fn apply_file(c: &mut Config, path: &str) -> Result<(), String> {
    let text = fs::read_to_string(path).map_err(|e| format!("{path}: {e}"))?;
    let v: Value = serde_json::from_str(&text).map_err(|e| format!("{path}: {e}"))?;
    if let Some(f) = v.get("format").and_then(|f| f.as_str()) {
        if f != "quantum-config" {
            return Err(format!("{path}: not a quantum-config file"));
        }
    }
    let n = |k: &str| v.get(k).and_then(|x| x.as_f64()).filter(|x| x.is_finite());
    if let Some(x) = n("E") {
        c.e = x;
    }
    if let Some(x) = n("Lo") {
        c.lo = x;
    }
    if let Some(x) = n("Ls") {
        c.ls = x;
    }
    if let Some(x) = n("massExponent") {
        c.mass_exponent = x;
    }
    if let Some(x) = n("precision") {
        if x == 1.0 || x == 2.0 || x == 3.0 {
            c.precision = x as u8;
        }
    }
    match v.get("direction").and_then(|x| x.as_str()) {
        Some("increase") => c.direction = Direction::Increase,
        Some("decrease") => c.direction = Direction::Decrease,
        _ => {}
    }
    if let Some(p) = v.get("periodic").and_then(|x| x.as_bool()) {
        c.periodic = p;
    }
    if let Some(arr) = v.get("blocks").and_then(|x| x.as_array()) {
        c.blocks = arr
            .iter()
            .filter_map(|b| {
                let g = |k: &str| b.get(k).and_then(|x| x.as_f64()).filter(|x| x.is_finite());
                Some(Block::new(g("v")?.abs(), g("x0")?, g("xs")?))
            })
            .take(64)
            .collect();
    }
    Ok(())
}

/// defaults ← preset ← config file ← explicit options
fn build_config(a: &Args) -> Result<Config, String> {
    let mut c = default_config();
    if let Some(p) = &a.preset {
        c = preset(p).ok_or_else(|| format!("unknown preset {p} (see: qwell presets)"))?;
    }
    if let Some(path) = &a.config {
        apply_file(&mut c, path)?;
    }
    if let Some(x) = a.e {
        c.e = x;
    }
    if let Some(x) = a.lo {
        c.lo = x;
    }
    if let Some(x) = a.ls {
        c.ls = x;
    }
    if let Some(x) = a.mass {
        c.mass_exponent = x;
    }
    if let Some(x) = a.precision {
        if x != 1.0 && x != 2.0 && x != 3.0 {
            return Err("--precision must be 1, 2 or 3".into());
        }
        c.precision = x as u8;
    }
    if let Some(d) = &a.direction {
        c.direction = match d.as_str() {
            "increase" => Direction::Increase,
            "decrease" => Direction::Decrease,
            _ => return Err("--direction must be increase or decrease".into()),
        };
    }
    if a.periodic {
        c.periodic = true;
    }
    if !a.blocks.is_empty() {
        c.blocks = a.blocks.iter().map(|b| Block::new(b.v.abs(), b.x0, b.xs)).collect();
    }
    c.e = c.e.abs();
    c.mass_exponent = js_round(c.mass_exponent).clamp(-10.0, 10.0);
    if !(c.ls > c.lo) {
        return Err("Ls must be greater than Lo".into());
    }
    Ok(c)
}

fn header(c: &Config, p: &Problem) -> String {
    let n = p.blocks.len();
    format!(
        "qwell {VERSION} · Lo = {}, Ls = {}, m = 10^{}, {n} block{}{}",
        sig(c.lo),
        sig(c.ls),
        c.mass_exponent as i64,
        if n == 1 { "" } else { "s" },
        if c.periodic { ", periodic" } else { "" }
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

fn print_state(st: &State, p: &Problem) {
    let mut rows: Vec<(&str, String)> = vec![
        ("level n", st.n.map_or("—".into(), |n| n.to_string())),
        ("energy E", sig(st.energy)),
        ("nodes", st.nodes.to_string()),
        ("<x>", sig(st.obs.mean_x)),
        ("Δx", sig(st.obs.delta_x)),
        ("<T>", sig(st.obs.mean_t)),
        ("<V>", sig(st.obs.mean_v)),
        ("P(V > E)", format!("{} %", sig(st.obs.forbidden * 100.0))),
        ("ψ max", sig(st.obs.max)),
        ("ψ min", sig(st.obs.min)),
    ];
    if let Some(r) = st.residual {
        rows.push(("ψ(Ls)/ψ max", sig(r)));
    }
    if let (Some(n), true) = (st.n, p.is_empty_well()) {
        rows.push(("analytic E", sig(analytic_level(p, n))));
    }
    for (k, v) in rows {
        println!("  {:<13}{}", k, v);
    }
}

fn write_csv(path: &str, p: &Problem, st: &State) -> Result<(), String> {
    let mut out = String::with_capacity(64 * (p.total + 2));
    out.push_str("i,x,V,psi,psi2\n");
    for i in 0..=p.total {
        let x = p.lo + i as f64 * p.dx;
        let v = st.psi[i];
        out.push_str(&format!("{i},{},{},{:.10e},{:.10e}\n", sig(x), num(p.v[i]), v, v * v));
    }
    fs::File::create(path).and_then(|mut f| f.write_all(out.as_bytes())).map_err(|e| format!("{path}: {e}"))
}

fn run(argv: &[String]) -> Result<u8, (u8, String)> {
    let a = parse_args(argv).map_err(|e| (2, format!("{e}\nTry: qwell --help")))?;
    if a.help {
        print!("{}", help());
        return Ok(0);
    }
    let cmd = a.command.clone().unwrap_or_else(|| "levels".into());
    match cmd.as_str() {
        "version" => {
            println!("qwell {VERSION}");
            return Ok(0);
        }
        "presets" => {
            if a.json {
                let mut m = Map::new();
                for (name, _) in PRESET_NAMES {
                    m.insert(name.into(), preset_json(name));
                }
                println!("{}", serde_json::to_string_pretty(&Value::Object(m)).unwrap());
            } else {
                for (name, note) in PRESET_NAMES {
                    println!("  {:<12}{}", name, note);
                }
            }
            return Ok(0);
        }
        "web" => {
            println!("The interactive web app: https://bayramkotan.github.io/quantum/");
            println!("Run it locally with `npx @bayramkotan/qwell web` or `pip install qwell && qwell web`.");
            return Ok(0);
        }
        "levels" | "search" | "state" | "fixed" => {}
        other => return Err((2, format!("unknown command {other}\nTry: qwell --help"))),
    }

    let c = build_config(&a).map_err(|e| (2, e))?;
    let p = Problem::new(c.lo, c.ls, &c.blocks, c.mass_exponent, c.periodic).map_err(|e| (2, e))?;
    let (phi1_exp, tol) = precision(c.precision).unwrap();

    if cmd == "levels" {
        let count = js_round(a.count.unwrap_or(10.0)).clamp(1.0, 60.0) as usize;
        let levels = spectrum(&p, count, tol, 0);
        let empty = p.is_empty_well();
        if a.json {
            let rows: Vec<Value> = levels
                .iter()
                .map(|&(n, e)| {
                    let mut m = Map::new();
                    m.insert("n".into(), json!(n));
                    m.insert("E".into(), num(e));
                    if empty {
                        m.insert("analytic".into(), num(analytic_level(&p, n)));
                    }
                    Value::Object(m)
                })
                .collect();
            let out = json!({"version": VERSION, "config": config_json(&c), "levels": rows});
            println!("{}", serde_json::to_string_pretty(&out).unwrap());
            return Ok(0);
        }
        println!("{}", header(&c, &p));
        println!("  {:>3}  {:<18}{}", "n", "E", if empty { "analytic" } else { "" });
        for (n, e) in levels {
            let tail = if empty { sig(analytic_level(&p, n)) } else { String::new() };
            println!("  {:>3}  {:<18}{}", n, sig(e), tail);
        }
        return Ok(0);
    }

    let st = match cmd.as_str() {
        "search" => match search_from(&p, c.e, c.direction, tol) {
            Search::Found(s) => s,
            Search::NoLevelBelow => {
                return Err((1, "there is no level below this energy; use --direction increase or a higher --energy".into()))
            }
            Search::BeyondResolution(n) => {
                return Err((1, format!("level n = {n} is beyond the grid resolution; lower --mass or --energy")))
            }
        },
        "state" => {
            let n = js_round(a.level.unwrap_or(1.0));
            if n < 1.0 {
                return Err((2, "--level must be 1 or more".into()));
            }
            eigenstate(&p, n as usize, tol)
        }
        _ => fixed_energy(&p, c.e, 10f64.powi(-phi1_exp)),
    };
    if let Some(path) = &a.csv {
        write_csv(path, &p, &st).map_err(|e| (1, e))?;
    }
    if a.json {
        let out = json!({"version": VERSION, "config": config_json(&c), "state": Value::Object(state_report(&p, &st))});
        println!("{}", serde_json::to_string_pretty(&out).unwrap());
    } else {
        println!("{}", header(&c, &p));
        print_state(&st, &p);
        if let Some(path) = &a.csv {
            println!("  {:<13}{}", "written", path);
        }
    }
    Ok(0)
}

fn main() -> ExitCode {
    let argv: Vec<String> = std::env::args().skip(1).collect();
    match run(&argv) {
        Ok(code) => ExitCode::from(code),
        Err((code, msg)) => {
            eprintln!("qwell: {msg}");
            ExitCode::from(code)
        }
    }
}
