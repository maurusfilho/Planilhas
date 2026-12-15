// Fluxo pessoal: saldo do mês, entradas e saídas lançadas por toques.
// Toques do mesmo tipo em até 2 minutos somam no mesmo lançamento.
const DAY = 86400000;
const dayAt = (year, month, day) => Date.UTC(year, month - 1, day) / DAY;
const FORMATS = new Map(), formatOf = (locale, options) => { const key = locale + JSON.stringify(options); if (!FORMATS.has(key)) FORMATS.set(key, new Intl.DateTimeFormat(locale, options)); return FORMATS.get(key); };
const dayOf = (when, zone) => {
  if (typeof when === "string" && /^\d{4}-\d{2}-\d{2}([T ][\d:.]+)?$/.test(when)) return dayAt(+when.slice(0, 4), +when.slice(5, 7), +when.slice(8, 10));
  if (typeof when === "number" && Math.abs(when) < 1e7) return when;
  const date = new Date(typeof when === "number" && when >= 1e9 && when < 4e9 ? when * 1000 : when ?? NaN), p = {};
  if (isNaN(date)) return NaN;
  for (const { type, value } of formatOf("en-US", { timeZone: zone, year: "numeric", month: "numeric", day: "numeric" }).formatToParts(date)) p[type] = +value;
  return dayAt(p.year, p.month, p.day);
};
const partsOf = day => { const d = new Date(day * DAY); return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1, n: d.getUTCDate(), weekday: d.getUTCDay() }; };
const daysInMonth = (year, month) => partsOf(dayAt(year, month + 1, 0)).n;
const midnights = (now, n = 3) => Array.from({ length: n }, (_, i) => { const d = new Date(now); return { at: new Date(d.getFullYear(), d.getMonth(), d.getDate() + i + 1).getTime() + 1000, state: {} }; });

const FULL = { maxWidth: "infinity", maxHeight: "infinity" };
const system = ({ ground = { light: "#FFFFFF", dark: "#1F1F1F" }, well = { light: "#F4F4F4", dark: "#2C2C2C" }, ink = { light: "#1A1A1A", dark: "#EFEFEF" }, gray = { light: "#1A1A1AB3", dark: "#EFEFEFB3" }, accent = ink, muted = { light: "#1A1A1A9E", dark: "#EFEFEF8C" } } = {}) => {
  const t = (s, font, weight, o = {}) => Text(String(s), { font, weight, color: ink, lineLimit: 1, ...o });
  return { ground, well, ink, gray, accent, muted, t, second: (s, font = 15, o = {}) => t(s, font, "regular", { color: gray, ...o }),
    round: (icon, label, action, args, o = {}) => Button({ action, args }, Icon(icon, { label, font: 17, color: gray, width: 32, height: 32, ...o })),
    root: { containerBackground: { linear: [ground, ground] }, tint: accent, color: ink, lineGap: 3, padding: 4, ...FULL } }; };
const P = (light, dark) => ({ light, dark });
const IN = P("#145C27", "#6FE39B"), OUT = P("#A3221A", "#FF8E80"), TRACK = P("#06243D2E", "#EAF6FF2E"), DOT = P("#06243D33", "#EAF6FF33");
const { ground, well, ink, gray, muted, t, second, round, root } = system({ ground: P("#BEE3FF", "#0B3050"), well: P("#A8D7FA", "#0F4170"), ink: P("#06243D", "#EAF6FF"), gray: P("#06243DB3", "#EAF6FFB3"), accent: P("#0A4FB5", "#7CC8FF"), muted: P("#06243DB0", "#EAF6FF9E") });
const MINE = { privacy: true };
const LEFT = { maxWidth: "infinity", frameAlign: "leading" };
const MERGE = 120000;

const fmt = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL", maximumFractionDigits: 0, minimumFractionDigits: 0 });
const money = v => fmt.format(Math.abs(v)).replace(/ /g, " ");
const signed = v => (v < 0 ? "−" : v > 0 ? "+" : "") + money(v);
const num = v => new Intl.NumberFormat("pt-BR", { maximumFractionDigits: 0 }).format(Math.abs(v));
const short = v => (v < 0 ? "−" : "") + new Intl.NumberFormat("pt-BR", { notation: "compact", maximumFractionDigits: 1 }).format(Math.abs(v));

// Os números do mês corrente.
const monthOf = ctx => {
  const today = dayOf(ctx.now, ctx.timeZone), p = partsOf(today), days = daysInMonth(p.year, p.month);
  const inc = Array(days).fill(0), out = Array(days).fill(0), rows = [];
  for (const e of ctx.state.log || []) {
    const q = partsOf(dayOf(e.t, ctx.timeZone));
    if (q.year !== p.year || q.month !== p.month) continue;
    if (e.v > 0) inc[q.n - 1] += e.v; else out[q.n - 1] -= e.v;
    rows.push(e);
  }
  const tin = inc.reduce((a, b) => a + b, 0), tout = out.reduce((a, b) => a + b, 0);
  const name = formatOf("pt-BR", { month: "long", timeZone: "UTC" }).format(new Date(today * DAY));
  return { today: p.n, days, inc, out, tin, tout, saldo: tin - tout, rows: rows.reverse(), name };
};
const canUndo = ctx => (ctx.state.taps || []).length > 0 && (ctx.state.log || []).length > 0;
const heroColor = m => (m.saldo < 0 ? OUT : ink);

// Partes comuns.
const undoBtn = ctx => round("arrow-bend-up-left", "Desfazer o último toque", "undo", {}, { hidden: !canUndo(ctx), frameAlign: "trailing" });
const key = (s, n, o = {}) => { const c = s < 0 ? OUT : IN;
  return Button({ action: "tap", args: { s, n } }, Text((s < 0 ? "−" : "+") + n, { font: 15, weight: "semibold", color: c, lineLimit: 1, height: 32, maxWidth: "infinity", clip: "capsule", border: { color: { color: c, opacity: 0.5 }, width: 1 }, ...o })); };
const keyRows = (steps, h = 32) => VStack({ spacing: 8, maxWidth: "infinity" },
  HStack({ spacing: 8 }, steps.map(n => key(-1, n, { height: h }))),
  HStack({ spacing: 8 }, steps.map(n => key(1, n, { height: h }))));
// O mês em barras de duas mãos: entradas sobem, saídas descem.
const bars = (m, w, h, labels = true) => {
  const n = labels ? m.days : Math.min(10, m.days), from = labels ? 0 : Math.max(0, m.today - n);
  const inc = m.inc.slice(from, from + n), out = m.out.slice(from, from + n);
  const gap = labels ? 3 : 4, cw = (w - gap * (n - 1)) / n, half = h / 2;
  const top = Math.max(1, ...m.inc, ...m.out), size = v => Math.max(cw, Math.sqrt(v / top) * (half - 2));
  return VStack({ spacing: 4, width: w },
    HStack({ spacing: gap, width: w, height: h, label: "Entradas e saídas por dia de " + m.name, ...MINE }, inc.map((v, i) => {
      const o = out[i], none = v === 0 && o === 0, now = from + i + 1 === m.today;
      return ZStack({ width: cw, height: h },
        Rectangle({ fill: TRACK, width: cw, height: 1 }),
        VStack({ spacing: 0 },
          ZStack({ align: "bottom", width: cw, height: half }, v > 0 ? Capsule({ fill: IN, width: cw, height: size(v) }) : null),
          ZStack({ align: "top", width: cw, height: half }, o > 0 ? Capsule({ fill: OUT, width: cw, height: size(o) }) : null)),
        none ? Circle({ fill: now ? ink : DOT, width: Math.min(cw, 8), height: Math.min(cw, 8) }) : null);
    })),
    !labels ? null : HStack({ spacing: 0, width: w }, t("1", 13, "regular", { color: muted }), Spacer(), t(m.name + ", hoje " + m.today, 13, "regular", { color: muted }), Spacer(), t(String(m.days), 13, "regular", { color: muted })));
};
const totals = (m, font = 15) => HStack({ spacing: 8, maxWidth: "infinity" },
  t("Entradas " + money(m.tin), font, "semibold", { color: IN, ...MINE }), Spacer({ minLength: 0 }),
  t("Saídas " + money(m.tout), font, "semibold", { color: OUT, ...MINE }));
const when = (ctx, e) => formatOf("pt-BR", { day: "numeric", month: "short", hour: "2-digit", minute: "2-digit", timeZone: ctx.timeZone }).format(new Date(e.t)).replace(".", "");
const entry = (ctx, e) => HStack({ spacing: 12, height: 36, maxWidth: "infinity" },
  Icon(e.v < 0 ? "arrow-down" : "arrow-up", { font: 17, weight: "semibold", color: e.v < 0 ? OUT : IN, label: e.v < 0 ? "Saída" : "Entrada" }),
  t(e.v < 0 ? "Saída" : "Entrada", 15, "semibold"),
  second(when(ctx, e), 15, { fixedSize: true }), Spacer({ minLength: 0 }),
  t(signed(e.v), 15, "semibold", { color: e.v < 0 ? OUT : IN, monospacedDigit: true, fixedSize: true, ...MINE }));

widget = {
  layout: 2,
  initialState: { log: [], taps: [] },
  refreshMinutes: 720,
  timeline(ctx) { return midnights(ctx.now); },
  actions: {
    async tap(ctx, args) {
      const s = ctx.state, v = (args?.s < 0 ? -1 : 1) * Math.abs(+args?.n || 0);
      if (!v) return;
      s.log = s.log || []; s.taps = s.taps || [];
      const last = s.log[s.log.length - 1];
      if (last && Math.sign(last.v) === Math.sign(v) && ctx.now - (last.u || last.t) < MERGE) { last.v += v; last.u = ctx.now; }
      else s.log.push({ t: ctx.now, u: ctx.now, v });
      s.taps.push(v);
      if (s.taps.length > 30) s.taps = s.taps.slice(-30);
      const cut = ctx.now - 100 * DAY;
      s.log = s.log.filter(e => e.t >= cut).slice(-800);
    },
    async undo(ctx) {
      const s = ctx.state, last = (s.log || [])[s.log.length - 1];
      if (!last || !(s.taps || []).length) return;
      last.v -= s.taps.pop();
      if (last.v === 0 || Math.sign(last.v) !== Math.sign(last.v + 0)) s.log.pop();
    },
  },
  leftOut: { small: ["undo"] },
  render(ctx) {
    const f = ctx.family, m = monthOf(ctx), W = ctx.width - 40, col = { ...root, align: "leading", spacing: 0 };
    const value = (font, o = {}) => t(signed(m.saldo), font, "bold", { color: heroColor(m), contentTransition: "numericText", accentable: true, minScale: 0.5, ...MINE, ...o });
    if (f === "small") return VStack(col,
      HStack({ height: 32, maxWidth: "infinity" }, second("Saldo do mês", 15, LEFT)),
      value(28),
      Spacer({ minLength: 0 }),
      HStack({ spacing: 8, maxWidth: "infinity" },
        key(-1, 10, { height: 36, color: ground, background: OUT, border: undefined }),
        key(1, 10, { height: 36 })));
    if (f === "medium") return HStack({ ...root, spacing: 16, align: "top" },
      VStack({ align: "leading", spacing: 0, width: 136, maxHeight: "infinity", frameAlign: "topLeading" },
        second("Saldo de " + m.name, 15),
        value(28, { padding: { top: 2 } }),
        Spacer({ minLength: 0 }),
        t("Entradas " + num(m.tin), 15, "semibold", { color: IN, minScale: 0.8, ...MINE }),
        ZStack({ width: 136, height: 40, margin: { vertical: 2 } }, RoundedRectangle({ radius: 10, fill: well, width: 136, height: 40 }), bars(m, 120, 32, false)),
        t("Saídas " + num(m.tout), 15, "semibold", { color: OUT, minScale: 0.8, ...MINE })),
      VStack({ align: "leading", spacing: 8, maxWidth: "infinity", maxHeight: "infinity" },
        HStack({ height: 32, spacing: 4 }, t("Lançar", 15, "semibold", LEFT), undoBtn(ctx)),
        keyRows([1, 10, 100])));
    const xl = f === "extraLarge", bh = xl ? 96 : Math.max(60, ctx.height - 40 - 58 - 16 - 18 - 12 - 17 - 16 - 80);
    const top = VStack({ align: "leading", spacing: 0, height: xl ? 308 : ctx.height - 40, maxWidth: "infinity", frameAlign: "topLeading" },
      HStack({ spacing: 8, align: "top", maxWidth: "infinity" },
        VStack({ align: "leading", spacing: 2 }, second("Saldo de " + m.name, 15), value(34, { height: 41 })),
        Spacer({ minLength: 0 }), undoBtn(ctx)),
      VStack({ height: 16 }), totals(m),
      VStack({ height: 12 }), bars(m, W, bh),
      VStack({ height: 16 }), keyRows([1, 5, 10, 50, 100]));
    if (!xl) return VStack(col, top);
    return VStack(col, top, VStack({ height: 16 }),
      m.rows.length
        ? List({ id: "lanc", spacing: 0 }, Header({ height: 32 }, t(m.rows.length + (m.rows.length === 1 ? " lançamento" : " lançamentos"), 17, "semibold", { ...LEFT, minScale: 0.8 })), m.rows.slice(0, 16).map(e => entry(ctx, e)))
        : VStack({ spacing: 8, ...FULL }, Icon("wallet", { font: 28, style: "duotone", color: gray, fill: P("#A8D7FA", "#0F4170"), label: "Carteira" }), second("Nenhum lançamento em " + m.name, 15)));
  },
  lockScreen: {
    circular: ctx => { const m = monthOf(ctx); return VStack({ spacing: 0 }, Icon("wallet", { font: 17, label: "Saldo do mês" }), Text(short(m.saldo), { font: 15, weight: "semibold", lineLimit: 1, minScale: 0.6, ...MINE })); },
    rectangular: ctx => { const m = monthOf(ctx); return VStack({ align: "leading", spacing: 0, maxWidth: "infinity", frameAlign: "leading" },
      Text("Saldo do mês", { font: 15, weight: "semibold", lineLimit: 1 }),
      Text(signed(m.saldo), { font: 15, lineLimit: 1, minScale: 0.6, ...MINE }),
      Text("+" + short(m.tin) + "  −" + short(m.tout), { font: 15, color: "secondary", lineLimit: 1, minScale: 0.6, ...MINE })); },
    inline: ctx => Text("Saldo " + signed(monthOf(ctx).saldo), { lineLimit: 1, ...MINE }),
  },
};
