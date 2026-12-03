/* ============ SETTINGS — edit these ============ */
const CONFIG = {
  // Your daily maintenance calories
  maintenance: 2175,

  // Up to this % above maintenance shows YELLOW; beyond it shows RED.
  // (At or below maintenance = GREEN)
  yellowTolerancePercent: 10,

  // Only used if your sheet shows dates with a 2-digit year, like 26-12-3.
  // "ymd" = year-month-day (26-12-3 is 3 Dec 2026), "dmy" = day-month-year.
  shortDateOrder: 'ymd',

  // Where the data comes from. Use ONE:
  //  1) An Excel file in this repo:          "data.xlsx"
  //  2) A published Google Sheet CSV link:   "https://docs.google.com/spreadsheets/d/e/XXXX/pub?output=csv"
  // source: "data.xlsx",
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

let days = {} // { "2026-12-03": { total, meals: { Breakfast: [{item,kcal}] } } }
let view = new Date() // month being shown
view.setDate(1)

/* ---------- Load + parse ---------- */
async function load() {
  const url = CONFIG.source + (CONFIG.source.includes('?') ? '&' : '?') + 't=' + Date.now()
  const res = await fetch(url)
  if (!res.ok) throw new Error(`Could not load "${CONFIG.source}" (HTTP ${res.status}).`)
  const wb = CONFIG.source.toLowerCase().includes('.xlsx')
    ? XLSX.read(await res.arrayBuffer(), { type: 'array', cellDates: true })
    : XLSX.read(await res.text(), { type: 'string', cellDates: true })
  const ws = wb.Sheets[wb.SheetNames[0]]
  const rows = XLSX.utils.sheet_to_json(ws, { raw: false, dateNF: 'yyyy-mm-dd', defval: '' })
  parse(rows)
}

function normDate(v) {
  const s = String(v).trim()
  // yyyy-m-d  (also yyyy/m/d)
  let m = s.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/)
  if (m) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`
  // d/m/yyyy  (day first, 4-digit year)
  m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/)
  if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`
  // Two-digit year formats such as 26-12-3. Order is set by CONFIG.shortDateOrder
  m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{1,2})$/)
  if (m) {
    const [a, b, c] = m.slice(1).map(Number)
    return CONFIG.shortDateOrder === 'dmy'
      ? `20${pad(c)}-${pad(b)}-${pad(a)}`
      : `20${pad(a)}-${pad(b)}-${pad(c)}`
  }
  const d = new Date(s)
  return isNaN(d) ? null : key(d.getFullYear(), d.getMonth(), d.getDate())
}

function parse(rows) {
  days = {}
  for (const r of rows) {
    // Match headers case-insensitively: Date | Meal | Item | Kcal
    const g = (name) => {
      const k = Object.keys(r).find((x) => x.trim().toLowerCase().startsWith(name))
      return k ? r[k] : ''
    }
    const date = normDate(g('date'))
    const kcal = parseFloat(String(g('kcal') || g('cal')).replace(/[^\d.]/g, ''))
    if (!date || isNaN(kcal)) continue
    const meal = String(g('meal')).trim() || 'Other'
    const item = String(g('item')).trim() || '—'
    const d = (days[date] ||= { total: 0, meals: {} })
    ;(d.meals[meal] ||= []).push({ item, kcal })
    d.total += kcal
  }
}

/* ---------- Status ---------- */
function status(total) {
  const limit = CONFIG.maintenance
  if (total <= limit) return 'green'
  if (total <= limit * (1 + CONFIG.yellowTolerancePercent / 100)) return 'yellow'
  return 'red'
}

/* ---------- Render calendar ---------- */
function render() {
  const y = view.getFullYear(),
    m = view.getMonth()
  $('monthLabel').textContent = view.toLocaleString('en', { month: 'long', year: 'numeric' })
  $('goalText').textContent = `Maintenance: ${fmt(CONFIG.maintenance)} kcal/day`

  const first = new Date(y, m, 1).getDay() // 0 = Sunday
  const count = new Date(y, m + 1, 0).getDate()
  const todayKey = key(...[new Date()].map((d) => [d.getFullYear(), d.getMonth(), d.getDate()])[0])

  let html = ''
  for (let i = 0; i < first; i++) html += `<div class="day empty"></div>`
  let logged = 0,
    sum = 0,
    good = 0

  for (let d = 1; d <= count; d++) {
    const k = key(y, m, d)
    const data = days[k]
    const today = k === todayKey ? ' today' : ''
    if (data) {
      const s = status(data.total)
      logged++
      sum += data.total
      if (s === 'green') good++
      html += `<button class="day logged ${s}${today}" data-k="${k}" aria-label="${k}: ${fmt(data.total)} kcal">
        <span class="n">${d}</span><span class="k">${fmt(data.total)}<small>kcal</small></span></button>`
    } else {
      html += `<div class="day nodata${today}"><span class="n">${d}</span></div>`
    }
  }
  $('grid').innerHTML = html

  const avg = logged ? sum / logged : 0
  $('stats').innerHTML = [
    [logged, 'days logged'],
    [fmt(avg), 'avg kcal / day'],
    [good, 'days on target'],
    [
      logged
        ? Math.round(avg - CONFIG.maintenance) > 0
          ? '+' + fmt(avg - CONFIG.maintenance)
          : fmt(avg - CONFIG.maintenance)
        : '–',
      'avg vs maintenance',
    ],
  ]
    .map(([b, s]) => `<div class="stat"><b>${b}</b><span>${s}</span></div>`)
    .join('')
}

/* ---------- Day detail ---------- */
function openDay(k) {
  const data = days[k]
  const [y, mo, d] = k.split('-').map(Number)
  $('dTitle').textContent = new Date(y, mo - 1, d).toLocaleDateString('en', {
    weekday: 'long',
    day: 'numeric',
    month: 'long',
    year: 'numeric',
  })
  const diff = data.total - CONFIG.maintenance
  $('dTotal').textContent =
    `${fmt(data.total)} kcal · ${diff > 0 ? fmt(diff) + ' over' : fmt(-diff) + ' under'} maintenance`

  const meals = Object.entries(data.meals)
    .map(([name, items]) => ({
      name,
      items,
      sum: items.reduce((a, b) => a + b.kcal, 0),
    }))
    .sort((a, b) => {
      const ia = MEAL_ORDER.indexOf(a.name.toLowerCase()),
        ib = MEAL_ORDER.indexOf(b.name.toLowerCase())
      return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib)
    })

  $('dBar').innerHTML = meals
    .map(
      (m, i) =>
        `<i style="width:${(m.sum / data.total) * 100}%;background:${MEAL_COLORS[i % MEAL_COLORS.length]}" title="${m.name}"></i>`,
    )
    .join('')

  $('dBody').innerHTML = meals
    .map(
      (m, i) => `
    <div class="meal">
      <div class="meal-h"><span><i style="background:${MEAL_COLORS[i % MEAL_COLORS.length]}"></i>${esc(m.name)}</span><span>${fmt(m.sum)} kcal</span></div>
      ${m.items.map((it) => `<div class="item"><span>${esc(it.item)}</span><span>${fmt(it.kcal)} kcal</span></div>`).join('')}
    </div>`,
    )
    .join('')

  $('overlay').hidden = false
  $('close').focus()
}
const esc = (s) =>
  String(s).replace(
    /[&<>"]/g,
    (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c],
  )
const closeDay = () => ($('overlay').hidden = true)

/* ---------- Events ---------- */
function init() {
  $('dow').innerHTML = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']
    .map((d) => `<div>${d}</div>`)
    .join('')
  $('prev').onclick = () => {
    view.setMonth(view.getMonth() - 1)
    render()
  }
  $('next').onclick = () => {
    view.setMonth(view.getMonth() + 1)
    render()
  }
  $('today').onclick = () => {
    view = new Date()
    view.setDate(1)
    render()
  }
  $('grid').onclick = (e) => {
    const b = e.target.closest('[data-k]')
    if (b) openDay(b.dataset.k)
  }
  $('close').onclick = closeDay
  $('overlay').onclick = (e) => {
    if (e.target.id === 'overlay') closeDay()
  }
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeDay()
  })

  render()
  load()
    .then(render)
    .catch((err) => {
      const box = $('error')
      box.hidden = false
      box.textContent =
        err.message +
        ' If you opened index.html directly from a folder, run it through a web server or GitHub Pages.'
    })
}
init()
