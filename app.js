/* ============ SETTINGS — edit these ============ */
const CONFIG = {
  // Your daily maintenance calories
  maintenance: 2175,

  // Up to this % above maintenance shows YELLOW; beyond it shows RED.
  yellowTolerancePercent: 10,

  // kcal needed to gain/lose 1 kg of body weight (7700 is the common estimate)
  kcalPerKg: 7700,

  // false = estimate waits for the day to end, true = today counts live.
  // (The button at the top right switches this and remembers your choice.)
  countToday: false,

  // Only used if your sheet shows dates with a 2-digit year, like 26-12-3.
  // "ymd" = year-month-day, "dmy" = day-month-year.
  shortDateOrder: 'ymd',

  // Where the data comes from: "data.xlsx" or a published Google Sheet CSV link
  source:
    'https://docs.google.com/spreadsheets/d/e/2PACX-1vQmR2EWoQhk7Idd6H-zthfclNCiwWjs48fUtrDN5AV6tLYb7e1t4qF9bM-kWMtpLV_FwW88CQptFJG6/pub?gid=0&single=true&output=csv',
}
/* =============================================== */

const MEAL_ORDER = ['breakfast', 'lunch', 'snacks', 'snack', 'dinner']
const MEAL_COLORS = ['#e0a526', '#2e9e6b', '#8e6bd6', '#d6577a', '#2b8ac7', '#d9722c']
const $ = (id) => document.getElementById(id)
const pad = (n) => String(n).padStart(2, '0')
const key = (y, m, d) => `${y}-${pad(m + 1)}-${pad(d)}`
const fmt = (n) => Math.round(n).toLocaleString()
const kg = (n) => n.toFixed(1)
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c])
const nice = (k, o) => { const [y, m, d] = k.split('-').map(Number); return new Date(y, m - 1, d).toLocaleDateString('en', o) }

let days = {} // { "2026-12-03": { total, meals: { Breakfast: [{item,kcal}] } } }
let weights = [] // [{k:"2026-12-01", v:82.5}] sorted by date
let view = new Date()
view.setDate(1)
let current = null // day open in the detail sheet

/* ---------- Load + parse ---------- */
async function load() {
  const url = CONFIG.source + (CONFIG.source.includes('?') ? '&' : '?') + 't=' + Date.now()
  const res = await fetch(url)
  if (!res.ok) throw new Error(`Could not load "${CONFIG.source}" (HTTP ${res.status}).`)
  const wb = CONFIG.source.toLowerCase().includes('.xlsx')
    ? XLSX.read(await res.arrayBuffer(), { type: 'array', cellDates: true })
    : XLSX.read(await res.text(), { type: 'string', cellDates: true })
  const ws = wb.Sheets[wb.SheetNames[0]]
  parse(XLSX.utils.sheet_to_json(ws, { raw: false, dateNF: 'yyyy-mm-dd', defval: '' }))
}

function normDate(v) {
  const s = String(v).trim()
  let m = s.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/)
  if (m) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`
  m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/)
  if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`
  m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{1,2})$/)
  if (m) {
    const [a, b, c] = m.slice(1).map(Number)
    return CONFIG.shortDateOrder === 'dmy' ? `20${pad(c)}-${pad(b)}-${pad(a)}` : `20${pad(a)}-${pad(b)}-${pad(c)}`
  }
  const d = new Date(s)
  return isNaN(d) ? null : key(d.getFullYear(), d.getMonth(), d.getDate())
}

function parse(rows) {
  days = {}
  weights = []
  for (const r of rows) {
    const g = (name) => {
      const k = Object.keys(r).find((x) => x.trim().toLowerCase().startsWith(name))
      return k ? r[k] : ''
    }
    const date = normDate(g('date'))
    const kcal = parseFloat(String(g('kcal') || g('cal')).replace(/[^\d.]/g, ''))
    if (!date || isNaN(kcal)) continue
    const meal = String(g('meal')).trim() || 'Other'
    // Weight rows: Meal = "Weight", the Kcal column holds your weight in kg
    if (meal.toLowerCase().startsWith('weight')) { weights.push({ k: date, v: kcal }); continue }
    const item = String(g('item')).trim() || '—'
    const d = (days[date] ||= { total: 0, meals: {} })
    ;(d.meals[meal] ||= []).push({ item, kcal })
    d.total += kcal
  }
  weights.sort((a, b) => a.k.localeCompare(b.k))
}

/* ---------- Helpers ---------- */
function status(total) {
  const limit = CONFIG.maintenance
  if (total <= limit) return 'green'
  if (total <= limit * (1 + CONFIG.yellowTolerancePercent / 100)) return 'yellow'
  return 'red'
}

function monthStats(y, m) {
  const N = new Date(y, m + 1, 0).getDate()
  const out = { N, y, m, entries: [], sum: 0, good: 0, meals: {}, foods: {} }
  for (let d = 1; d <= N; d++) {
    const k = key(y, m, d), data = days[k]
    if (!data) continue
    out.entries.push({ d, k, total: data.total })
    out.sum += data.total
    if (status(data.total) === 'green') out.good++
    for (const [meal, items] of Object.entries(data.meals))
      for (const it of items) {
        out.meals[meal] = (out.meals[meal] || 0) + it.kcal
        const f = it.item.replace(/\s*\(.*?\)\s*/g, '').trim().toLowerCase()
        out.foods[f] = (out.foods[f] || 0) + it.kcal
      }
  }
  out.logged = out.entries.length
  out.avg = out.logged ? out.sum / out.logged : 0
  // For the weight estimate, skip today (the day is unfinished) when earlier days exist
  const n = new Date(), tk = key(n.getFullYear(), n.getMonth(), n.getDate())
  const done = out.entries.filter((e) => CONFIG.countToday || e.k !== tk)
  out.estDays = done.length
  out.estAvg = done.length ? done.reduce((a, e) => a + e.total, 0) / done.length : out.avg
  if (!done.length) out.estDays = out.logged
  return out
}

function streaks() {
  const ks = Object.keys(days).sort()
  let logging = 0, best = 0, run = 0, prev = null
  for (const k of ks) {
    const [y, m, d] = k.split('-').map(Number)
    const t = Date.UTC(y, m - 1, d)
    run = prev !== null && t - prev === 864e5 ? run + 1 : 1
    prev = t
    best = Math.max(best, run)
  }
  // current streak = run ending today or yesterday
  const now = new Date()
  const last = ks[ks.length - 1]
  if (last) {
    const [y, m, d] = last.split('-').map(Number)
    const gap = (Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) - Date.UTC(y, m - 1, d)) / 864e5
    logging = gap <= 1 ? run : 0
  }
  return { logging, best }
}

/* ---------- Weight card ---------- */
function weightCard(ms) {
  const first = key(ms.y, ms.m, 1), last = key(ms.y, ms.m, ms.N)
  const inMonth = weights.filter((w) => w.k >= first && w.k <= last)
  const before = weights.filter((w) => w.k < first)
  const start = inMonth[0] || before[before.length - 1]
  const box = $('weightCard')
  if (!start) {
    box.innerHTML = `<div class="wc-empty"><b>Add your start weight</b><span>In your sheet add a row like
      <code>${first} | Weight | Start weight | 82.5</code> (weight in kg goes in the Kcal column).</span></div>`
    return
  }
  const cells = [['Start weight', kg(start.v) + ' kg', nice(start.k, { day: 'numeric', month: 'short' })]]
  if (ms.logged) {
    const daily = CONFIG.maintenance - ms.estAvg                  // + = deficit, − = surplus
    const soFar = (daily * ms.estDays) / CONFIG.kcalPerKg
    const toEnd = (daily * ms.N) / CONFIG.kcalPerKg
    const endW = start.v - toEnd
    const cls = daily >= 0 ? 'loss' : 'gain'
    cells.push(['Estimate so far', kg(start.v - soFar) + ' kg', `from ${ms.estDays} full day${ms.estDays === 1 ? '' : 's'}`])
    cells.push([`Est. ${nice(last, { day: 'numeric', month: 'short' })}`, kg(endW) + ' kg',
      `${toEnd >= 0 ? '−' : '+'}${kg(Math.abs(toEnd))} kg this month`, 'hero ' + cls])
    cells.push([daily >= 0 ? 'Avg daily deficit' : 'Avg daily surplus', fmt(Math.abs(daily)) + ' kcal',
      `≈ ${kg(Math.abs((daily * 7) / CONFIG.kcalPerKg))} kg / week`])
  } else cells.push(['Estimate', '—', 'Log some meals first'])
  const lastW = inMonth[inMonth.length - 1]
  if (lastW && lastW !== start) cells.push(['Latest weigh-in', kg(lastW.v) + ' kg', nice(lastW.k, { day: 'numeric', month: 'short' })])
  box.innerHTML = cells.map(([l, v, s, c]) => `<div class="wc ${c || ''}"><span>${l}</span><b>${v}</b><small>${s}</small></div>`).join('')
}

/* ---------- Charts / insights ---------- */
function barChart(ms) {
  if (!ms.logged) return '<p class="muted">No data for this month yet.</p>'
  const W = 700, H = 190, L = 34, B = 20, T = 8
  const top = Math.max(CONFIG.maintenance * 1.35, ...ms.entries.map((e) => e.total))
  const y = (v) => T + (H - T - B) * (1 - v / top)
  const bw = (W - L) / ms.N
  const bars = ms.entries.map((e) =>
    `<rect class="b ${status(e.total)}" data-k="${e.k}" x="${L + (e.d - 1) * bw + 2}" y="${y(e.total)}" width="${bw - 4}" height="${H - B - y(e.total)}" rx="3"><title>${e.d}: ${fmt(e.total)} kcal</title></rect>`).join('')
  const labels = Array.from({ length: ms.N }, (_, i) => i + 1).filter((d) => d === 1 || d % 5 === 0)
    .map((d) => `<text x="${L + (d - 0.5) * bw}" y="${H - 5}" text-anchor="middle">${d}</text>`).join('')
  const yl = y(CONFIG.maintenance)
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Daily calories chart">
    <line class="mline" x1="${L}" x2="${W}" y1="${yl}" y2="${yl}"/>
    <text class="mtxt" x="${L - 4}" y="${yl + 4}" text-anchor="end">${fmt(CONFIG.maintenance)}</text>${bars}${labels}</svg>`
}

function insights(ms) {
  $('chart').innerHTML = barChart(ms)
  if (!ms.logged) { $('mealSplit').innerHTML = ''; $('topFoods').innerHTML = ''; return }
  const meals = Object.entries(ms.meals).sort((a, b) => {
    const ia = MEAL_ORDER.indexOf(a[0].toLowerCase()), ib = MEAL_ORDER.indexOf(b[0].toLowerCase())
    return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib)
  })
  $('mealSplit').innerHTML = `<h4>Where your calories come from</h4>
    <div class="bar">${meals.map(([n, v], i) => `<i style="width:${(v / ms.sum) * 100}%;background:${MEAL_COLORS[i % 6]}" title="${esc(n)}"></i>`).join('')}</div>
    <ul class="split">${meals.map(([n, v], i) => `<li><i style="background:${MEAL_COLORS[i % 6]}"></i>${esc(n)}<b>${Math.round((v / ms.sum) * 100)}%</b></li>`).join('')}</ul>`
  const foods = Object.entries(ms.foods).sort((a, b) => b[1] - a[1]).slice(0, 5)
  $('topFoods').innerHTML = `<h4>Biggest calorie sources</h4>` +
    foods.map(([n, v]) => `<div class="item"><span>${esc(n)}</span><span>${fmt(v)} kcal</span></div>`).join('')
}

/* ---------- Render ---------- */
function render() {
  const lt = $('liveToggle')
  lt.setAttribute('aria-pressed', CONFIG.countToday)
  lt.textContent = CONFIG.countToday ? 'Live today: ON' : 'Live today: OFF'
  const y = view.getFullYear(), m = view.getMonth()
  $('monthLabel').textContent = view.toLocaleString('en', { month: 'long', year: 'numeric' })
  $('goalText').textContent = `Maintenance: ${fmt(CONFIG.maintenance)} kcal/day`
  const ms = monthStats(y, m)
  const now = new Date(), todayKey = key(now.getFullYear(), now.getMonth(), now.getDate())

  let html = ''
  for (let i = 0; i < new Date(y, m, 1).getDay(); i++) html += `<div class="day empty"></div>`
  for (let d = 1; d <= ms.N; d++) {
    const k = key(y, m, d), data = days[k], today = k === todayKey ? ' today' : ''
    if (data) {
      const s = status(data.total)
      html += `<button class="day logged ${s}${today}" data-k="${k}" aria-label="${k}: ${fmt(data.total)} kcal">
        <span class="n">${d}</span><span class="k">${fmt(data.total)}<small>kcal</small></span></button>`
    } else html += `<div class="day nodata${today}"><span class="n">${d}</span></div>`
  }
  $('grid').innerHTML = html

  const diff = ms.estAvg - CONFIG.maintenance
  const st = streaks()
  const high = ms.entries.reduce((a, b) => (b.total > (a ? a.total : 0) ? b : a), null)
  const low = ms.entries.reduce((a, b) => (!a || b.total < a.total ? b : a), null)
  $('stats').innerHTML = [
    [ms.logged, 'days logged'],
    [ms.logged ? fmt(ms.estAvg) : '–', `avg kcal / day (${ms.estDays} full day${ms.estDays === 1 ? '' : 's'})`],
    [ms.logged ? `${ms.good}<small>/${ms.logged}</small>` : '–', 'days on target'],
    [ms.logged ? (diff > 0 ? '+' : '') + fmt(diff) : '–', 'avg vs maintenance'],
    [`🔥 ${st.logging}`, `day streak · best ${st.best}`],
    [low ? fmt(low.total) : '–', low ? `lightest day (${low.d}${high ? '' : ''})` : 'lightest day'],
  ].map(([b, s]) => `<div class="stat"><b>${b}</b><span>${s}</span></div>`).join('')

  weightCard(ms)
  insights(ms)
}

/* ---------- Day detail ---------- */
function openDay(k) {
  current = k
  const data = days[k]
  $('dTitle').textContent = nice(k, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' })
  const diff = data.total - CONFIG.maintenance
  $('dTotal').textContent = `${fmt(data.total)} kcal · ${diff > 0 ? fmt(diff) + ' over' : fmt(-diff) + ' under'} maintenance`
  const wt = weights.find((w) => w.k === k)
  if (wt) $('dTotal').textContent += ` · weighed ${kg(wt.v)} kg`

  const meals = Object.entries(data.meals)
    .map(([name, items]) => ({ name, items, sum: items.reduce((a, b) => a + b.kcal, 0) }))
    .sort((a, b) => {
      const ia = MEAL_ORDER.indexOf(a.name.toLowerCase()), ib = MEAL_ORDER.indexOf(b.name.toLowerCase())
      return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib)
    })
  $('dBar').innerHTML = meals.map((m, i) =>
    `<i style="width:${(m.sum / data.total) * 100}%;background:${MEAL_COLORS[i % 6]}" title="${esc(m.name)}"></i>`).join('')
  $('dBody').innerHTML = meals.map((m, i) => `
    <div class="meal">
      <div class="meal-h"><span><i style="background:${MEAL_COLORS[i % 6]}"></i>${esc(m.name)}</span><span>${fmt(m.sum)} kcal</span></div>
      ${m.items.map((it) => `<div class="item"><span>${esc(it.item)}</span><span>${fmt(it.kcal)} kcal</span></div>`).join('')}
    </div>`).join('')
  const ks = Object.keys(days).sort(), i = ks.indexOf(k)
  $('prevDay').disabled = i <= 0
  $('nextDay').disabled = i >= ks.length - 1
  $('overlay').hidden = false
  $('close').focus()
}
const stepDay = (dir) => {
  const ks = Object.keys(days).sort(), n = ks[ks.indexOf(current) + dir]
  if (n) openDay(n)
}
const closeDay = () => ($('overlay').hidden = true)

/* ---------- Events ---------- */
function init() {
  try {
    const saved = localStorage.getItem('countToday')
    if (saved !== null) CONFIG.countToday = saved === '1'
  } catch {}
  $('liveToggle').onclick = () => {
    CONFIG.countToday = !CONFIG.countToday
    try { localStorage.setItem('countToday', CONFIG.countToday ? '1' : '0') } catch {}
    render()
  }
  $('dow').innerHTML = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].map((d) => `<div>${d}</div>`).join('')
  $('prev').onclick = () => { view.setMonth(view.getMonth() - 1); render() }
  $('next').onclick = () => { view.setMonth(view.getMonth() + 1); render() }
  $('today').onclick = () => { view = new Date(); view.setDate(1); render() }
  const pick = (e) => { const b = e.target.closest('[data-k]'); if (b && days[b.dataset.k]) openDay(b.dataset.k) }
  $('grid').onclick = pick
  $('chart').onclick = pick
  $('close').onclick = closeDay
  $('prevDay').onclick = () => stepDay(-1)
  $('nextDay').onclick = () => stepDay(1)
  $('overlay').onclick = (e) => { if (e.target.id === 'overlay') closeDay() }
  document.addEventListener('keydown', (e) => {
    if ($('overlay').hidden) return
    if (e.key === 'Escape') closeDay()
    if (e.key === 'ArrowLeft') stepDay(-1)
    if (e.key === 'ArrowRight') stepDay(1)
  })
  render()
  load().then(render).catch((err) => {
    const box = $('error')
    box.hidden = false
    box.textContent = err.message + ' If you opened index.html directly from a folder, run it through a web server or GitHub Pages.'
  })
}
init()