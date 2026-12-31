import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import Plot, { fmt } from "./components/Plot.jsx";
import Ladder from "./components/Ladder.jsx";
import PotentialTable from "./components/PotentialTable.jsx";
import PhiTable from "./components/PhiTable.jsx";
import ScatterChart from "./components/ScatterChart.jsx";
import { useJob } from "./lib/useJob.js";
import { STRINGS } from "./i18n.js";
import { DEFAULT_CONFIG, PRESETS } from "./presets.js";
import {
  PRECISION,
  analyticLevel,
  eigenstate,
  fixedEnergy,
  makeProblem,
  maxResolvableLevel,
  searchFrom,
  transmission,
} from "./physics/solver.js";
import {
  configFromHash,
  configFromJson,
  configToHash,
  configToJson,
  download,
  sanitiseConfig,
  stateToCsv,
  storage,
} from "./lib/io.js";

const VERSION = __APP_VERSION__;

// Inside the qwell desktop window the menu bar replaces the toolbar.
const LIVE_SITE = "https://bayramkotan.github.io/quantum/";
const DESKTOP = new URLSearchParams(window.location.search).has("desktop");

function NumberField({ label, value, onCommit, hint, id, positive }) {
  const [text, setText] = useState(String(value));
  useEffect(() => setText(String(value)), [value]);
  const commit = () => {
    let v = Number(String(text).replace(",", "."));
    if (!Number.isFinite(v)) return setText(String(value));
    if (positive) v = Math.abs(v);
    setText(String(v));
    if (v !== value) onCommit(v);
  };
  return (
    <label className="field" htmlFor={id}>
      <span className="field-label">{label}</span>
      <input
        id={id}
        inputMode="decimal"
        value={text}
        onChange={(e) => setText(e.target.value)}
        onBlur={commit}
        onKeyDown={(e) => e.key === "Enter" && e.currentTarget.blur()}
      />
      {hint && <span className="field-hint">{hint}</span>}
    </label>
  );
}

function Seg({ value, options, onChange, label, disabled }) {
  return (
    <div className="seg-field">
      <span className="field-label">{label}</span>
      <div className="seg" role="radiogroup" aria-label={label}>
        {options.map((o) => (
          <button
            key={o.value}
            type="button"
            role="radio"
            aria-checked={value === o.value}
            disabled={disabled}
            onClick={() => onChange(o.value)}
          >
            {o.label}
          </button>
        ))}
      </div>
    </div>
  );
}

function Check({ checked, onChange, children }) {
  return (
    <label className="check">
      <input
        type="checkbox"
        checked={checked}
        onChange={(e) => onChange(e.target.checked)}
      />
      <span>{children}</span>
    </label>
  );
}

function initialConfig() {
  return (
    configFromHash(window.location.hash) ||
    sanitiseConfig(storage.get("quantum.config", DEFAULT_CONFIG))
  );
}

export default function App() {
  const [lang, setLang] = useState(() => storage.get("quantum.lang", "tr"));
  const [theme, setTheme] = useState(() =>
    storage.get("quantum.theme", "paper"),
  );
  const [config, setConfig] = useState(initialConfig);
  const [override, setOverride] = useState(null);
  const [superposition, setSuperposition] = useState([]);
  const [playing, setPlaying] = useState(false);
  const [speed, setSpeed] = useState(1);
  const [time, setTime] = useState(0);
  const [phiOpen, setPhiOpen] = useState(false);
  const [drawing, setDrawing] = useState(false);
  const [scatterOpen, setScatterOpen] = useState(() =>
    storage.get("quantum.scatter", false),
  );
  const [packetForm, setPacketForm] = useState(null);
  const [packetOn, setPacketOn] = useState(false);
  const [toast, setToast] = useState(null);
  const plotRef = useRef(null);
  const fileRef = useRef(null);
  const s = STRINGS[lang];

  const set = useCallback(
    (patch) => setConfig((c) => ({ ...c, ...patch })),
    [],
  );

  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    storage.set("quantum.theme", theme);
  }, [theme]);
  useEffect(() => {
    document.documentElement.lang = lang;
    storage.set("quantum.lang", lang);
  }, [lang]);
  useEffect(() => {
    storage.set("quantum.config", config);
    window.history.replaceState(null, "", configToHash(config));
  }, [config]);
  useEffect(() => {
    if (!toast) return undefined;
    const t = setTimeout(() => setToast(null), 2600);
    return () => clearTimeout(t);
  }, [toast]);

  const tol = PRECISION[config.precision].tol;

  const problemArgs = useMemo(
    () => ({
      Lo: config.Lo,
      Ls: config.Ls,
      blocks: config.blocks,
      deltas: config.deltas,
      massExponent: config.massExponent,
      periodic: config.periodic,
    }),
    [
      config.Lo,
      config.Ls,
      config.blocks,
      config.deltas,
      config.massExponent,
      config.periodic,
    ],
  );
  const problemKey = useMemo(() => JSON.stringify(problemArgs), [problemArgs]);

  const problem = useMemo(() => {
    try {
      return makeProblem(problemArgs);
    } catch {
      return null;
    }
  }, [problemArgs]);

  // Any change to the physics or the search restarts from "Fonksiyonu bul".
  useEffect(() => {
    setOverride(null);
    setSuperposition([]);
    setPlaying(false);
    setPacketOn(false);
  }, [problem, config.E, config.direction, config.variable, config.precision]);

  useEffect(() => storage.set("quantum.scatter", scatterOpen), [scatterOpen]);

  const result = useMemo(() => {
    if (!problem) return { error: "badRange" };
    if (config.variable === "phi1") {
      return fixedEnergy(
        problem,
        config.E,
        Math.pow(10, -PRECISION[config.precision].phi1Exp),
      );
    }
    return searchFrom(problem, config.E, config.direction, tol);
  }, [
    problem,
    config.E,
    config.direction,
    config.variable,
    config.precision,
    tol,
  ]);

  const shown = useMemo(() => {
    if (!problem) return null;
    if (override) return eigenstate(problem, override, tol);
    return result.error ? null : result;
  }, [problem, override, result, tol]);

  const selectedN = shown ? shown.n : null;
  const topLevel = Math.max(selectedN || 0, ...superposition);

  // The spectrum (and every level's ψ for "all levels") is worked out in a Web Worker.
  const withStates = !!(config.showAll && config.view !== "raw");
  const spectrumJob = problem
    ? {
        kind: "spectrum",
        problem: problemArgs,
        count: config.levelCount,
        tol,
        mustInclude: topLevel,
        withStates,
        skip: selectedN,
      }
    : null;
  const spec = useJob(
    spectrumJob,
    `${problemKey}|${config.levelCount}|${tol}|${topLevel}|${withStates}|${withStates ? selectedN : ""}`,
  );
  const levels = useMemo(
    () => (problem && spec.data ? spec.data.levels : []),
    [problem, spec.data],
  );
  const others = withStates && spec.data ? spec.data.others : null;

  const superStates = useMemo(
    () =>
      problem && superposition.length >= 2
        ? superposition.map((n) => eigenstate(problem, n, tol))
        : null,
    [problem, superposition, tol],
  );

  // Gaussian wave packet, written in the first 40 eigenstates (in the worker).
  const packetDefaults = useMemo(() => {
    const L = config.Ls - config.Lo;
    return {
      x0: +(config.Lo + 0.3 * L).toPrecision(4),
      sigma: +(L / 30).toPrecision(3),
      k0: 2,
    };
  }, [config.Lo, config.Ls]);
  const pf = packetForm || packetDefaults;
  const packetJob =
    problem && packetOn
      ? {
          kind: "packet",
          problem: problemArgs,
          x0: pf.x0,
          sigma: pf.sigma,
          k0: pf.k0,
          count: 40,
          tol,
        }
      : null;
  const packet = useJob(
    packetJob,
    packetOn ? `${problemKey}|${pf.x0}|${pf.sigma}|${pf.k0}|${tol}` : null,
  );
  const packetReady =
    packetOn && packet.data && !packet.pending ? packet.data : null;

  // What evolves: the packet, or the levels picked on the ladder with equal weights.
  const evoSet = useMemo(() => {
    if (packetReady)
      return {
        states: packetReady.states,
        cRe: packetReady.cRe,
        cIm: packetReady.cIm,
        packet: true,
      };
    if (superStates) {
      const c = 1 / Math.sqrt(superStates.length);
      return {
        states: superStates,
        cRe: superStates.map(() => c),
        cIm: superStates.map(() => 0),
        packet: false,
      };
    }
    return null;
  }, [packetReady, superStates]);

  const evolution = useMemo(() => {
    if (!evoSet || !problem) return null;
    const len = problem.total + 1;
    const re = new Float64Array(len);
    const im = new Float64Array(len);
    evoSet.states.forEach((st, k) => {
      const co = Math.cos(-st.E * time);
      const si = Math.sin(-st.E * time);
      const cr = evoSet.cRe[k] * co - evoSet.cIm[k] * si;
      const ci = evoSet.cRe[k] * si + evoSet.cIm[k] * co;
      for (let i = 0; i <= problem.N; i++) {
        re[i] += cr * st.psi[i];
        im[i] += ci * st.psi[i];
      }
    });
    const prob = new Float64Array(len);
    for (let i = 0; i <= problem.N; i++)
      prob[i] = re[i] * re[i] + im[i] * im[i];
    let base = 0;
    evoSet.states.forEach(
      (st, k) => (base += st.E * (evoSet.cRe[k] ** 2 + evoSet.cIm[k] ** 2)),
    );
    return { re, prob, base };
  }, [evoSet, problem, time]);

  // Scattering curve T(E), R(E) with the walls taken away (in the worker).
  const scatterRange = useMemo(() => {
    if (!problem) return null;
    const top = Math.max(problem.vMax, config.E);
    const kMax = Math.PI / (12 * problem.dx);
    const to = Math.min(
      top > 0 ? 2 * top : 1,
      (kMax * kMax) / (2 * problem.mass),
    );
    return { from: to / 240, to };
  }, [problem, config.E]);
  const scatterJob =
    problem && scatterOpen && scatterRange
      ? { kind: "scatter", problem: problemArgs, ...scatterRange, count: 240 }
      : null;
  const scatter = useJob(
    scatterJob,
    scatterOpen && scatterRange
      ? `${problemKey}|${scatterRange.from}|${scatterRange.to}`
      : null,
  );
  const scatterAt = useMemo(
    () =>
      problem && scatterOpen && config.E > 0
        ? transmission(problem, config.E)
        : null,
    [problem, scatterOpen, config.E],
  );

  // Animation clock: one slowest beat period (or one packet revival) ≈ 8–12 s at speed 1.
  useEffect(() => {
    if (!playing || !evoSet) return undefined;
    const Es = evoSet.states.map((st) => st.E);
    const span = evoSet.packet
      ? (2 * Math.PI) / Math.max(Es[0], 1e-12) / 12
      : (2 * Math.PI) / Math.max(Math.max(...Es) - Math.min(...Es), 1e-12) / 8;
    const perSecond = span * speed;
    let raf;
    let last = performance.now();
    const tick = (now) => {
      setTime((t) => t + ((now - last) / 1000) * perSecond);
      last = now;
      raf = requestAnimationFrame(tick);
    };
    raf = requestAnimationFrame(tick);
    return () => cancelAnimationFrame(raf);
  }, [playing, evoSet, speed]);

  const yRange = useMemo(() => {
    const top = Math.max(
      problem ? problem.vMax : 0,
      Number.isFinite(config.E) ? config.E : 0,
      ...levels.map((l) => l.E),
      shown ? shown.E : 0,
      1e-12,
    );
    const yMax = top * 1.14;
    return { yMin: -0.06 * yMax, yMax };
  }, [problem, config.E, levels, shown]);

  const pickLevel = useCallback(
    (n, additive) => {
      if (additive) {
        setSuperposition((sp) => {
          const base = sp.length ? sp : selectedN ? [selectedN] : [];
          const next = base.includes(n)
            ? base.filter((k) => k !== n)
            : [...base, n].sort((a, b) => a - b);
          return next;
        });
        setPacketOn(false);
        setTime(0);
      } else {
        setOverride(n);
        setSuperposition([]);
        setPacketOn(false);
        setPlaying(false);
      }
    },
    [selectedN],
  );

  useEffect(() => {
    const onKey = (e) => {
      const tag = e.target.tagName;
      if (
        tag === "INPUT" ||
        tag === "SELECT" ||
        tag === "TEXTAREA" ||
        e.target.isContentEditable
      )
        return;
      if (!problem) return;
      if ((e.key === "ArrowUp" || e.key === "ArrowDown") && selectedN) {
        e.preventDefault();
        const n = Math.max(
          1,
          Math.min(
            maxResolvableLevel(problem),
            selectedN + (e.key === "ArrowUp" ? 1 : -1),
          ),
        );
        pickLevel(n, false);
      }
      if (e.key === " " && evoSet) {
        e.preventDefault();
        setPlaying((p) => !p);
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [problem, selectedN, evoSet, pickLevel]);

  const applyPreset = (key) => {
    if (!key) return;
    const p = PRESETS[key];
    setConfig((c) => ({
      ...c,
      ...p,
      blocks: p.blocks.map((b) => ({ ...b })),
      deltas: (p.deltas || []).map((d) => ({ ...d })),
    }));
  };

  // A hand-drawn profile (one height per slice) becomes blocks: equal neighbours merge.
  const commitDrawing = (slices) => {
    const L = config.Ls - config.Lo;
    const n = slices.length;
    const at = (k) => +(config.Lo + (k * L) / n).toPrecision(6);
    const blocks = [];
    let k = 0;
    while (k < n) {
      const v = +slices[k].toPrecision(3);
      let j = k + 1;
      while (j < n && +slices[j].toPrecision(3) === v) j++;
      if (v > 0) blocks.push({ v, x0: at(k), xs: at(j) });
      k = j;
    }
    set({ blocks, periodic: false });
  };

  const startPacket = () => {
    setSuperposition([]);
    setTime(0);
    setPacketOn(true);
    setPlaying(true);
  };

  const onOpen = async (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!file) return;
    try {
      setConfig(configFromJson(await file.text()));
      setToast(s.loaded);
    } catch {
      setToast(s.loadError);
    }
  };

  const onPng = () => {
    const c = plotRef.current && plotRef.current.canvas();
    if (!c) return;
    c.toBlob(
      (b) =>
        b &&
        download(`quantum-${shown && shown.n ? "n" + shown.n : "plot"}.png`, b),
    );
  };

  const onLink = async () => {
    const url =
      (DESKTOP ? LIVE_SITE : window.location.href.split("#")[0]) +
      configToHash(config);
    try {
      await navigator.clipboard.writeText(url);
      setToast(s.linkCopied);
    } catch {
      window.prompt(s.copyLink, url);
    }
  };

  const onCsv = () =>
    shown &&
    download(
      `quantum-n${shown.n ?? "E"}.csv`,
      stateToCsv(problem, shown),
      "text/csv",
    );

  // The desktop window drives the app through window.qwellApi (menus, shortcuts, files).
  const apiRef = useRef(null);
  apiRef.current = {
    version: () => VERSION,
    getConfigJson: () => configToJson(config, VERSION),
    loadConfigJson: (text) => {
      try {
        setConfig(configFromJson(text));
        return true;
      } catch {
        return false;
      }
    },
    newConfig: () => setConfig(sanitiseConfig(DEFAULT_CONFIG)),
    set: (patch) => set(patch),
    preset: (key) => applyPreset(key),
    presets: () => Object.keys(PRESETS).map((k) => [k, s.presetNames[k]]),
    find: () => {
      setOverride(null);
      setSuperposition([]);
      setPacketOn(false);
      setPlaying(false);
    },
    level: (step) => {
      if (!problem || !selectedN) return;
      pickLevel(
        Math.max(1, Math.min(maxResolvableLevel(problem), selectedN + step)),
        false,
      );
    },
    exportCsv: onCsv,
    exportPng: onPng,
    shareUrl: () => LIVE_SITE + configToHash(config),
    setTheme: (t) => setTheme(t === "board" ? "board" : "paper"),
    setLang: (l) => setLang(l === "en" ? "en" : "tr"),
    togglePhi: () => shown && setPhiOpen((o) => !o),
    toggleScatter: () => setScatterOpen((o) => !o),
    toggleDraw: () => {
      if (!drawing && config.view !== "diagram") set({ view: "diagram" });
      setDrawing((d) => !d);
    },
    startPacket: () => problem && startPacket(),
    togglePlay: () => evoSet && setPlaying((p) => !p),
    stopEvolution: () => {
      setSuperposition([]);
      setPacketOn(false);
      setPlaying(false);
      setTime(0);
    },
    toast: (text) => setToast(String(text)),
    state: () => ({
      lang,
      theme,
      view: config.view,
      drawMode: config.drawMode,
      showAll: config.showAll,
      periodic: config.periodic,
      scatter: scatterOpen,
      drawing,
      phi: phiOpen,
      playing,
      canPlay: !!evoSet,
      n: shown && shown.n ? shown.n : null,
      E: shown ? shown.E : null,
      ok: !!problem,
    }),
  };
  useEffect(() => {
    const call =
      (name) =>
      (...args) =>
        apiRef.current[name](...args);
    window.qwellApi = Object.fromEntries(
      Object.keys(apiRef.current).map((k) => [k, call(k)]),
    );
    return () => {
      delete window.qwellApi;
    };
  }, []);

  // Status line
  let status = null;
  if (!problem) status = { kind: "error", text: s.badRange };
  else if (override && shown)
    status = { kind: "ok", text: s.statusFound(shown.n, fmt(shown.E, 8)) };
  else if (result.error === "noLevelBelow")
    status = { kind: "error", text: s.noLevelBelow };
  else if (result.error === "beyondResolution")
    status = { kind: "error", text: s.beyondResolution(result.n) };
  else if (shown && shown.n)
    status = { kind: "ok", text: s.statusFound(shown.n, fmt(shown.E, 8)) };
  else if (shown)
    status = {
      kind: Math.abs(shown.residual) < 1e-3 ? "ok" : "warn",
      text: s.statusFixed(fmt(shown.residual, 3)),
    };

  const emptyWell =
    problem &&
    problem.blocks.every((b) => b.v === 0 && !b.v2) &&
    !problem.deltas.length;
  const analytic =
    emptyWell && shown && shown.n ? analyticLevel(problem, shown.n) : null;

  let caption = "";
  if (evolution && evoSet.packet)
    caption = s.figPacket(fmt(pf.x0, 3), fmt(pf.sigma, 3), fmt(pf.k0, 3));
  else if (evolution) caption = s.figEvolution(superposition.join(", "));
  else if (shown && shown.n) caption = s.figState(shown.n, fmt(shown.E, 6));
  else if (shown) caption = s.figFixed(fmt(shown.E, 6));

  const readouts = shown
    ? [
        [s.realEnergy, fmt(shown.E, 8), "big"],
        [s.level, shown.n ?? "—", "big"],
        [s.nodes, shown.n ? shown.n - 1 : shown.nodes],
        [s.meanX, fmt(shown.obs.meanX, 5)],
        [s.deltaX, fmt(shown.obs.deltaX, 5)],
        [s.meanT, fmt(shown.obs.meanT, 5)],
        [s.meanV, fmt(shown.obs.meanV, 5)],
        [s.forbidden, `${fmt(shown.obs.forbidden * 100, 3)} %`],
        [s.psiMax, fmt(shown.obs.max, 5)],
        [s.psiMin, fmt(shown.obs.min, 5)],
        ...(shown.n ? [] : [[s.residual, fmt(shown.residual, 4)]]),
        ...(analytic
          ? [
              [s.analytic, fmt(analytic, 8)],
              [
                s.analyticError,
                fmt(Math.abs(shown.E - analytic) / analytic, 2),
              ],
            ]
          : []),
      ]
    : [];

  return (
    <div className={DESKTOP ? "app is-desktop" : "app"}>
      <header className="masthead">
        <div className="brand">
          <h1>
            Quantum
            <span className="psi-mark" aria-hidden="true">
              ψ
            </span>
          </h1>
          <p>{s.subtitle}</p>
        </div>
        {!DESKTOP && (
          <nav className="toolbar" aria-label="toolbar">
            <div className="tool-group">
              <button
                type="button"
                className="btn"
                onClick={() => fileRef.current.click()}
              >
                {s.open}
              </button>
              <button
                type="button"
                className="btn"
                onClick={() =>
                  download(
                    "quantum-config.json",
                    configToJson(config, VERSION),
                    "application/json",
                  )
                }
              >
                {s.save}
              </button>
              <button type="button" className="btn" onClick={onLink}>
                {s.copyLink}
              </button>
              <input
                ref={fileRef}
                type="file"
                accept=".json,application/json"
                hidden
                onChange={onOpen}
              />
            </div>
            <div className="tool-group">
              <button
                type="button"
                className="btn"
                disabled={!shown}
                onClick={onCsv}
              >
                {s.exportCsv}
              </button>
              <button type="button" className="btn" onClick={onPng}>
                {s.exportPng}
              </button>
              <button
                type="button"
                className="btn"
                disabled={!shown}
                onClick={() => setPhiOpen(true)}
              >
                {s.phiTable}
              </button>
            </div>
            <div className="tool-group">
              <div
                className="seg seg-small"
                role="radiogroup"
                aria-label="Language"
              >
                {["tr", "en"].map((l) => (
                  <button
                    key={l}
                    type="button"
                    role="radio"
                    aria-checked={lang === l}
                    onClick={() => setLang(l)}
                  >
                    {l.toUpperCase()}
                  </button>
                ))}
              </div>
              <div
                className="seg seg-small"
                role="radiogroup"
                aria-label="Theme"
              >
                <button
                  type="button"
                  role="radio"
                  aria-checked={theme === "paper"}
                  onClick={() => setTheme("paper")}
                >
                  {s.themePaper}
                </button>
                <button
                  type="button"
                  role="radio"
                  aria-checked={theme === "board"}
                  onClick={() => setTheme("board")}
                >
                  {s.themeBoard}
                </button>
              </div>
            </div>
          </nav>
        )}
      </header>

      <main className="layout">
        <aside className="controls">
          <section>
            <h2>{s.well}</h2>
            <NumberField
              id="E"
              label={s.energy}
              value={config.E}
              positive
              onCommit={(E) => set({ E })}
            />
            <div className="pair">
              <NumberField
                id="Lo"
                label={s.lo}
                value={config.Lo}
                onCommit={(Lo) => set({ Lo })}
              />
              <NumberField
                id="Ls"
                label={s.ls}
                value={config.Ls}
                onCommit={(Ls) => set({ Ls })}
              />
            </div>
            <label className="field" htmlFor="mass">
              <span className="field-label">
                {s.massExp} <output>{config.massExponent}</output>
              </span>
              <input
                id="mass"
                type="range"
                min="-10"
                max="10"
                step="1"
                value={config.massExponent}
                onChange={(e) => set({ massExponent: Number(e.target.value) })}
              />
              <span className="field-hint">{s.massHint}</span>
            </label>
          </section>

          <section>
            <h2>{s.search}</h2>
            <Seg
              label={s.variable}
              value={config.variable}
              onChange={(variable) => set({ variable })}
              options={[
                { value: "energy", label: s.varEnergy },
                { value: "phi1", label: s.varPhi1 },
              ]}
            />
            {config.variable === "phi1" && (
              <p className="hint">{s.varPhi1Hint}</p>
            )}
            <Seg
              label={s.direction}
              value={config.direction}
              disabled={config.variable === "phi1"}
              onChange={(direction) => set({ direction })}
              options={[
                { value: "increase", label: s.increase },
                { value: "decrease", label: s.decrease },
              ]}
            />
            <Seg
              label={s.precision}
              value={config.precision}
              onChange={(precision) => set({ precision })}
              options={[1, 2, 3].map((p) => ({ value: p, label: String(p) }))}
            />
            <button
              type="button"
              className="btn btn-primary"
              onClick={() => {
                setOverride(null);
                setSuperposition([]);
                setPlaying(false);
              }}
            >
              {s.findFunction}
            </button>
          </section>

          <section>
            <h2>{s.potentials}</h2>
            <label className="field" htmlFor="preset">
              <span className="field-label">{s.presets}</span>
              <select
                id="preset"
                value=""
                onChange={(e) => applyPreset(e.target.value)}
              >
                <option value="">{s.presetPick}</option>
                {Object.keys(PRESETS).map((k) => (
                  <option key={k} value={k}>
                    {s.presetNames[k]}
                  </option>
                ))}
              </select>
            </label>
            <PotentialTable
              blocks={config.blocks}
              deltas={config.deltas}
              Lo={config.Lo}
              Ls={config.Ls}
              strings={s}
              onChange={(blocks) => set({ blocks })}
              onDeltas={(deltas) => set({ deltas })}
            />
            <button
              type="button"
              className={drawing ? "btn btn-primary btn-wide" : "btn btn-wide"}
              aria-pressed={drawing}
              onClick={() => {
                if (!drawing && config.view !== "diagram")
                  set({ view: "diagram" });
                setDrawing((d) => !d);
              }}
            >
              {drawing ? s.drawOn : s.draw}
            </button>
            {drawing && <p className="hint">{s.drawHint}</p>}
            <Check
              checked={config.periodic}
              onChange={(periodic) => set({ periodic })}
            >
              {s.periodic}
            </Check>
            {config.periodic && <p className="hint">{s.periodicHint}</p>}
          </section>
        </aside>

        <section className="stage" aria-live="polite">
          <div className="figure">
            <Plot
              ref={plotRef}
              problem={problem}
              state={shown}
              others={others}
              evolution={evolution}
              config={config}
              yMin={yRange.yMin}
              yMax={yRange.yMax}
              theme={theme}
              strings={s}
              drawing={drawing && config.view === "diagram"}
              onDraw={commitDrawing}
            />
            {config.view === "diagram" && (
              <Ladder
                levels={levels}
                selected={selectedN}
                superposition={superposition}
                yMin={yRange.yMin}
                yMax={yRange.yMax}
                onPick={pickLevel}
                strings={s}
              />
            )}
          </div>
          <p className="caption">{caption && s.figure(caption)}</p>

          <div className="view-bar">
            <Seg
              label={s.view}
              value={config.view}
              onChange={(view) => set({ view })}
              options={[
                { value: "diagram", label: s.viewDiagram },
                { value: "raw", label: s.viewRaw },
              ]}
            />
            <Seg
              label={s.drawing}
              value={config.drawMode}
              onChange={(drawMode) => set({ drawMode })}
              options={[
                { value: "line", label: s.line },
                { value: "points", label: s.points },
              ]}
            />
            <div className="checks">
              <Check
                checked={config.showPsi}
                onChange={(showPsi) => set({ showPsi })}
              >
                {s.showPsi}
              </Check>
              <Check
                checked={config.showProb}
                onChange={(showProb) => set({ showProb })}
              >
                {s.showProb}
              </Check>
              <Check
                checked={config.showForbidden}
                onChange={(showForbidden) => set({ showForbidden })}
              >
                {s.showForbidden}
              </Check>
              <Check
                checked={config.showAll}
                onChange={(showAll) => set({ showAll })}
              >
                {s.showAll}
              </Check>
            </div>
            <label className="field field-inline" htmlFor="levels">
              <span className="field-label">
                {s.levelCount} <output>{config.levelCount}</output>
              </span>
              <input
                id="levels"
                type="range"
                min="4"
                max="40"
                value={config.levelCount}
                onChange={(e) => set({ levelCount: Number(e.target.value) })}
              />
            </label>
          </div>

          <div className="evolution">
            <h2>{s.evolution}</h2>
            {evoSet || (packetOn && packet.pending) ? (
              <div className="evo-controls">
                <button
                  type="button"
                  className="btn btn-primary"
                  disabled={!evoSet}
                  onClick={() => setPlaying((p) => !p)}
                >
                  {playing ? s.pause : s.play}
                </button>
                <span className="evo-set">
                  {packetOn ? (
                    packetReady ? (
                      <>
                        {s.packet} ·{" "}
                        {s.packetKept(fmt(packetReady.captured * 100, 3))}
                      </>
                    ) : (
                      s.computing
                    )
                  ) : (
                    <>
                      ψ<sub>{superposition.join(" + ψ")}</sub>
                    </>
                  )}
                </span>
                <label className="field field-inline" htmlFor="speed">
                  <span className="field-label">
                    {s.speed} <output>{speed}×</output>
                  </span>
                  <input
                    id="speed"
                    type="range"
                    min="0.25"
                    max="4"
                    step="0.25"
                    value={speed}
                    onChange={(e) => setSpeed(Number(e.target.value))}
                  />
                </label>
                <span className="evo-time">
                  {s.t} = {fmt(time, 4)}
                </span>
                <button
                  type="button"
                  className="btn btn-quiet"
                  onClick={() => {
                    setSuperposition([]);
                    setPacketOn(false);
                    setPlaying(false);
                    setTime(0);
                  }}
                >
                  {s.close}
                </button>
              </div>
            ) : (
              <p className="hint">{s.evolutionHint}</p>
            )}
            <div className="packet">
              <span className="field-label packet-title">{s.packet}</span>
              <div className="packet-fields">
                <NumberField
                  id="px0"
                  label={s.packetX0}
                  value={pf.x0}
                  onCommit={(x0) => setPacketForm({ ...pf, x0 })}
                />
                <NumberField
                  id="psigma"
                  label={s.packetSigma}
                  value={pf.sigma}
                  positive
                  onCommit={(sigma) =>
                    sigma > 0 && setPacketForm({ ...pf, sigma })
                  }
                />
                <NumberField
                  id="pk0"
                  label={s.packetK0}
                  value={pf.k0}
                  onCommit={(k0) => setPacketForm({ ...pf, k0 })}
                />
                <button
                  type="button"
                  className="btn"
                  disabled={!problem}
                  onClick={startPacket}
                >
                  {s.packetStart}
                </button>
              </div>
              <p className="hint">{s.packetHint}</p>
            </div>
          </div>

          <div className="scattering">
            <div className="scatter-head">
              <h2>{s.scattering}</h2>
              <Check checked={scatterOpen} onChange={setScatterOpen}>
                {s.scatterShow}
              </Check>
            </div>
            {scatterOpen && (
              <>
                <ScatterChart
                  points={scatter.data ? scatter.data.points : null}
                  E={config.E}
                  strings={s}
                />
                {scatterAt && (
                  <p className="scatter-at">
                    {s.scatterAt(
                      fmt(scatterAt.E, 5),
                      fmt(scatterAt.T, 5),
                      fmt(scatterAt.R, 5),
                    )}
                  </p>
                )}
                <p className="hint">{s.scatterHint}</p>
              </>
            )}
          </div>

          {status && (
            <p className={`status status-${status.kind}`}>{status.text}</p>
          )}

          <dl className="readouts">
            {readouts.map(([k, v, cls]) => (
              <div
                key={k}
                className={cls ? `readout readout-${cls}` : "readout"}
              >
                <dt>{k}</dt>
                <dd>{v}</dd>
              </div>
            ))}
          </dl>
        </section>
      </main>

      <footer className="colophon">
        <p>
          {s.footer}.{" "}
          <a href="https://github.com/bayramkotan/quantum">GitHub</a> ·{" "}
          <a href="https://bayramkotan.com">Bayram Kotan</a> · v{VERSION}
        </p>
        <p className="shortcuts">{s.shortcuts}</p>
      </footer>

      {phiOpen && shown && (
        <PhiTable
          problem={problem}
          state={shown}
          strings={s}
          onClose={() => setPhiOpen(false)}
        />
      )}
      {toast && (
        <div className="toast" role="status">
          {toast}
        </div>
      )}
    </div>
  );
}
