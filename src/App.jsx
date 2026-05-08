import { useState, useEffect } from "react"
import { supabase } from "./supabase"
import * as XLSX from "xlsx"

const STATUTS = ["Planifiée", "En cours", "Terminée", "Annulée"]

const STATUS = {
  "Planifiée": { bg: "#eff6ff", color: "#1d4ed8", ring: "#bfdbfe" },
  "En cours":  { bg: "#fffbeb", color: "#b45309", ring: "#fde68a" },
  "Terminée":  { bg: "#f0fdf4", color: "#15803d", ring: "#bbf7d0" },
  "Annulée":   { bg: "#fef2f2", color: "#b91c1c", ring: "#fecaca" },
}

const ICONS = {
  calendar:     "M8 2v4M16 2v4M3 10h18M5 4h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2z",
  clipboard:    "M9 5H7a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2M9 5a2 2 0 0 0 2 2h2a2 2 0 0 0 2-2M9 5a2 2 0 0 0 2-2h2a2 2 0 0 0 2 2",
  building:     "M3 21h18M5 21V7l8-4v18M19 21V11l-6-4M9 9v.01M9 12v.01M9 15v.01M9 18v.01",
  users:        "M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2M12 7a4 4 0 1 0 0-8 4 4 0 0 0 0 8zM22 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75",
  plus:         "M12 5v14M5 12h14",
  chevronLeft:  "M15 18l-6-6 6-6",
  chevronRight: "M9 18l6-6-6-6",
  edit:         "M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z",
  trash:        "M3 6h18M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2",
  x:            "M18 6L6 18M6 6l12 12",
  phone:        "M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z",
  mapPin:       "M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0zM12 10a2 2 0 1 0 0-4 2 2 0 0 0 0 4z",
  clock:        "M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20zM12 6v6l4 2",
  grid:         "M3 3h7v7H3zM14 3h7v7h-7zM3 14h7v7H3zM14 14h7v7h-7z",
  rows:         "M3 10h18M3 14h18M3 6h18",
  download:     "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3",
}

const Icon = ({ path, size = 18, color = "currentColor" }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke={color} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d={path} />
  </svg>
)

// Mon-indexed: ["Lun","Mar","Mer","Jeu","Ven","Sam","Dim"]
const DAY_NAMES = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"]
// Sun-indexed for getDay(): ["Di","Lu","Ma","Me","Je","Ve","Sa"]
const DAY_ABBR = ["Di", "Lu", "Ma", "Me", "Je", "Ve", "Sa"]

const toLocalStr = (d) => {
  const y = d.getFullYear()
  const m = String(d.getMonth() + 1).padStart(2, "0")
  const day = String(d.getDate()).padStart(2, "0")
  return `${y}-${m}-${day}`
}

const isToday = (d) => toLocalStr(d) === toLocalStr(new Date())
const isWeekend = (d) => d.getDay() === 0 || d.getDay() === 6

const calcDuree = (debut, fin) => {
  if (!debut || !fin) return null
  const [dh, dm] = debut.split(":").map(Number)
  const [fh, fm] = fin.split(":").map(Number)
  const mins = (fh * 60 + fm) - (dh * 60 + dm)
  if (mins <= 0) return null
  const h = Math.floor(mins / 60)
  const m = mins % 60
  return m > 0 ? `${h}h${String(m).padStart(2, "0")}` : `${h}h`
}

const getWeekStart = (offset = 0) => {
  const now = new Date()
  const day = now.getDay()
  const diff = day === 0 ? -6 : 1 - day
  const monday = new Date(now)
  monday.setDate(now.getDate() + diff + offset * 7)
  monday.setHours(0, 0, 0, 0)
  return monday
}

const getWeekDays = (start) =>
  Array.from({ length: 7 }, (_, i) => {
    const d = new Date(start)
    d.setDate(start.getDate() + i)
    return d
  })

const weekRangeLabel = (days) => {
  const s = days[0], e = days[6]
  const sm = s.toLocaleDateString("fr-FR", { month: "long" })
  const em = e.toLocaleDateString("fr-FR", { month: "long" })
  const year = e.getFullYear()
  return sm === em
    ? `${s.getDate()} – ${e.getDate()} ${sm} ${year}`
    : `${s.getDate()} ${sm} – ${e.getDate()} ${em} ${year}`
}

const getMonthDays = (offset = 0) => {
  const base = new Date()
  const d = new Date(base.getFullYear(), base.getMonth() + offset, 1)
  const daysInMonth = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate()
  return Array.from({ length: daysInMonth }, (_, i) => new Date(d.getFullYear(), d.getMonth(), i + 1))
}

const getCalendarWeeks = (offset = 0) => {
  const base = new Date()
  const firstDay = new Date(base.getFullYear(), base.getMonth() + offset, 1)
  const dow = firstDay.getDay()
  const diff = dow === 0 ? -6 : 1 - dow
  const start = new Date(firstDay)
  start.setDate(firstDay.getDate() + diff)
  return Array.from({ length: 6 }, (_, w) =>
    Array.from({ length: 7 }, (_, d) => {
      const day = new Date(start)
      day.setDate(start.getDate() + w * 7 + d)
      return day
    })
  )
}

export default function App() {
  const [page, setPage] = useState("planning")
  const [view, setView] = useState("week")           // "week" | "month"
  const [employes, setEmployes] = useState([])
  const [clients, setClients] = useState([])
  const [interventions, setInterventions] = useState([])
  const [modal, setModal] = useState(null)
  const [form, setForm] = useState({})
  const [loading, setLoading] = useState(true)
  const [weekOffset, setWeekOffset] = useState(0)
  const [monthOffset, setMonthOffset] = useState(0)

  useEffect(() => { fetchAll() }, [])

  const fetchAll = async () => {
    setLoading(true)
    const [emp, cli, int] = await Promise.all([
      supabase.from("employes").select("*"),
      supabase.from("clients").select("*"),
      supabase.from("interventions").select("*"),
    ])
    setEmployes(emp.data || [])
    setClients(cli.data || [])
    setInterventions(int.data || [])
    setLoading(false)
  }

  const getClient = (id) => clients.find(c => c.id === id)
  const getEmploye = (id) => employes.find(e => e.id === id)

  const openModal = (type, data = {}) => { setModal(type); setForm(data) }
  const closeModal = () => { setModal(null); setForm({}) }

  const saveIntervention = async () => {
    const fields = {
      client_id: form.client_id, employe_id: form.employe_id,
      date: form.date, heure: form.heure, heure_fin: form.heure_fin,
      duree: calcDuree(form.heure, form.heure_fin),
      statut: form.statut || "Planifiée", notes: form.notes,
    }
    if (form.id) await supabase.from("interventions").update(fields).eq("id", form.id)
    else await supabase.from("interventions").insert(fields)
    await fetchAll(); closeModal()
  }

  const saveClient = async () => {
    const fields = { nom: form.nom, adresse: form.adresse, contact: form.contact, tel: form.tel, type: form.type }
    if (form.id) await supabase.from("clients").update(fields).eq("id", form.id)
    else await supabase.from("clients").insert(fields)
    await fetchAll(); closeModal()
  }

  const saveEmploye = async () => {
    const fields = { nom: form.nom, poste: form.poste, tel: form.tel }
    if (form.id) await supabase.from("employes").update(fields).eq("id", form.id)
    else await supabase.from("employes").insert(fields)
    await fetchAll(); closeModal()
  }

  const deleteItem = async (table, id) => {
    await supabase.from(table).delete().eq("id", id)
    await fetchAll(); closeModal()
  }

  const changeStatut = async (id, statut) => {
    await supabase.from("interventions").update({ statut }).eq("id", id)
    await fetchAll()
  }

  const exportPlanning = () => {
    const days = view !== "week" ? monthDays : weekDays
    const label = view !== "week" ? monthLabel : weekRangeLabel(weekDays)
    const rows = employes.map(emp => {
      const row = { "Agent": emp.nom, "Poste": emp.poste || "" }
      days.forEach(day => {
        const dayStr = toLocalStr(day)
        const col = `${DAY_ABBR[day.getDay()]} ${day.getDate()}`
        const dayInts = interventions.filter(i => i.employe_id === emp.id && i.date === dayStr)
        row[col] = dayInts.map(it => {
          const client = getClient(it.client_id)?.nom || "?"
          const t = it.heure ? it.heure.slice(0, 5) : ""
          const tf = it.heure_fin ? `→${it.heure_fin.slice(0, 5)}` : ""
          return `${client}${t ? ` (${t}${tf})` : ""}`
        }).join(" | ")
      })
      row["Total"] = interventions.filter(i => i.employe_id === emp.id && days.map(toLocalStr).includes(i.date)).length
      return row
    })
    const ws = XLSX.utils.json_to_sheet(rows)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, label.slice(0, 31))
    XLSX.writeFile(wb, `planning_${label.replace(/\s+/g, "_")}.xlsx`)
  }

  const exportExcel = () => {
    const data = [...interventions]
      .sort((a, b) => (b.date + (b.heure || "")).localeCompare(a.date + (a.heure || "")))
      .map(it => ({
        "Date": it.date,
        "Heure début": it.heure?.slice(0, 5) || "",
        "Heure fin": it.heure_fin?.slice(0, 5) || "",
        "Durée": it.duree || "",
        "Client": getClient(it.client_id)?.nom || "",
        "Employé": getEmploye(it.employe_id)?.nom || "",
        "Statut": it.statut,
        "Notes": it.notes || "",
      }))
    const ws = XLSX.utils.json_to_sheet(data)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, "Interventions")
    XLSX.writeFile(wb, `interventions_${toLocalStr(new Date())}.xlsx`)
  }

  // ── Derived values ──────────────────────────────────────────────────────────
  const weekStart  = getWeekStart(weekOffset)
  const weekDays   = getWeekDays(weekStart)
  const monthDays  = getMonthDays(monthOffset)
  const monthLabel    = monthDays[0].toLocaleDateString("fr-FR", { month: "long", year: "numeric" })
  const calendarWeeks = getCalendarWeeks(monthOffset)
  const todayStr   = toLocalStr(new Date())
  const enCours    = interventions.filter(i => i.statut === "En cours").length
  const todayCount = interventions.filter(i => i.date === todayStr).length
  const todayDone  = interventions.filter(i => i.date === todayStr && i.statut === "Terminée").length

  const interventionsForDay = (day) =>
    interventions
      .filter(i => i.date === toLocalStr(day))
      .sort((a, b) => (a.heure || "").localeCompare(b.heure || ""))

  // ── Styles ──────────────────────────────────────────────────────────────────
  const card = {
    background: "#fff", borderRadius: 14, padding: 20,
    boxShadow: "0 1px 3px rgba(0,0,0,0.07), 0 1px 2px rgba(0,0,0,0.04)",
  }
  const inputStyle = {
    width: "100%", border: "1.5px solid #e2e8f0", borderRadius: 8,
    padding: "9px 12px", fontSize: 14, fontFamily: "'Inter', sans-serif",
    boxSizing: "border-box", marginBottom: 12, color: "#1e293b", background: "#fff", outline: "none",
  }
  const labelStyle = {
    fontSize: 11, fontWeight: 700, color: "#64748b", marginBottom: 4,
    display: "block", textTransform: "uppercase", letterSpacing: "0.06em",
  }
  const badge = (statut) => ({
    background: STATUS[statut]?.bg || "#f1f5f9",
    color: STATUS[statut]?.color || "#64748b",
    border: `1px solid ${STATUS[statut]?.ring || "#e2e8f0"}`,
    borderRadius: 20, padding: "3px 10px", fontSize: 11, fontWeight: 700,
    display: "inline-flex", alignItems: "center", whiteSpace: "nowrap",
  })
  const btnPrimary = {
    background: "#2563eb", color: "#fff", border: "none", borderRadius: 8,
    padding: "9px 18px", cursor: "pointer", fontWeight: 600, fontSize: 13,
    fontFamily: "'Inter', sans-serif", display: "inline-flex", alignItems: "center", gap: 6,
  }
  const btnOutline = {
    background: "#fff", color: "#64748b", border: "1.5px solid #e2e8f0",
    borderRadius: 8, padding: "8px 16px", cursor: "pointer", fontWeight: 600,
    fontSize: 13, fontFamily: "'Inter', sans-serif",
    display: "inline-flex", alignItems: "center", gap: 6,
  }
  const btnDanger = { ...btnPrimary, background: "#ef4444" }

  const NAV_ITEMS = [
    { key: "planning",      label: "Planning",      icon: ICONS.calendar },
    { key: "interventions", label: "Interventions", icon: ICONS.clipboard },
    { key: "clients",       label: "Clients",       icon: ICONS.building },
    { key: "equipes",       label: "Équipes",       icon: ICONS.users },
  ]
  const PAGE_TITLES = {
    planning: "Planning", interventions: "Interventions",
    clients: "Clients & Sites", equipes: "Équipes",
  }

  if (loading) return (
    <div style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100vh", background: "#f1f5f9", fontFamily: "'Inter', sans-serif" }}>
      <div style={{ textAlign: "center" }}>
        <div style={{ width: 44, height: 44, border: "3px solid #e2e8f0", borderTopColor: "#2563eb", borderRadius: "50%", animation: "spin 0.8s linear infinite", margin: "0 auto 14px" }} />
        <div style={{ color: "#64748b", fontSize: 14 }}>Chargement...</div>
      </div>
    </div>
  )

  return (
    <>
      <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet" />
      <style>{`
        * { box-sizing: border-box; }
        body { margin: 0; }
        #root { width: 100% !important; max-width: 100% !important; border: none !important; text-align: left !important; }
        @keyframes spin { to { transform: rotate(360deg); } }
        @keyframes fadeIn { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: translateY(0); } }
        .nav-btn { transition: background 0.15s, color 0.15s; }
        .nav-btn:hover { background: rgba(255,255,255,0.07) !important; }
        .nav-btn.active { background: #2563eb !important; color: #fff !important; }
        .week-card { transition: transform 0.12s, box-shadow 0.12s; cursor: pointer; }
        .week-card:hover { transform: translateY(-2px); box-shadow: 0 6px 16px rgba(37,99,235,0.18) !important; }
        .table-row:hover td { background: #f8fafc; }
        .icon-btn { transition: background 0.12s; border-radius: 7px; }
        .icon-btn:hover { background: #f1f5f9 !important; }
        .gantt-cell { transition: background 0.1s; }
        .gantt-cell:hover { background: #eff6ff !important; }
        .gantt-int { transition: opacity 0.1s; }
        .gantt-int:hover { opacity: 0.85; }
        input:focus, select:focus, textarea:focus { border-color: #2563eb !important; box-shadow: 0 0 0 3px rgba(37,99,235,0.12) !important; }
        ::-webkit-scrollbar { width: 6px; height: 6px; }
        ::-webkit-scrollbar-track { background: transparent; }
        ::-webkit-scrollbar-thumb { background: #e2e8f0; border-radius: 3px; }
      `}</style>

      <div style={{ display: "flex", height: "100vh", fontFamily: "'Inter', sans-serif", color: "#1e293b", overflow: "hidden" }}>

        {/* ═══════════════════════ SIDEBAR ═══════════════════════ */}
        <aside style={{ width: 248, background: "#0f1d3a", display: "flex", flexDirection: "column", flexShrink: 0, userSelect: "none" }}>
          <div style={{ padding: "22px 20px 18px", borderBottom: "1px solid rgba(255,255,255,0.07)" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <div style={{ width: 40, height: 40, background: "linear-gradient(135deg, #3b82f6, #1d4ed8)", borderRadius: 11, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, boxShadow: "0 4px 12px rgba(37,99,235,0.4)" }}>
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#fff" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
                  <path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z" />
                  <path d="M9 22V12h6v10" />
                </svg>
              </div>
              <div>
                <div style={{ color: "#fff", fontWeight: 800, fontSize: 16, lineHeight: 1.2, letterSpacing: "-0.02em" }}>NetPro</div>
                <div style={{ color: "#475569", fontSize: 11, fontWeight: 500 }}>Manager</div>
              </div>
            </div>
          </div>

          <nav style={{ padding: "16px 12px", flex: 1, overflowY: "auto" }}>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#334155", letterSpacing: "0.1em", textTransform: "uppercase", padding: "0 8px", marginBottom: 8 }}>Navigation</div>
            {NAV_ITEMS.map(({ key, label, icon }) => (
              <button
                key={key}
                className={`nav-btn ${page === key ? "active" : ""}`}
                onClick={() => setPage(key)}
                style={{
                  display: "flex", alignItems: "center", gap: 10,
                  width: "100%", padding: "10px 12px", marginBottom: 2,
                  borderRadius: 9, border: "none", cursor: "pointer",
                  background: page === key ? "#2563eb" : "transparent",
                  color: page === key ? "#fff" : "#94a3b8",
                  fontFamily: "'Inter', sans-serif", fontSize: 13.5,
                  fontWeight: page === key ? 600 : 500, textAlign: "left",
                }}
              >
                <Icon path={icon} size={16} color={page === key ? "#fff" : "#64748b"} />
                {label}
                {key === "planning" && enCours > 0 && (
                  <span style={{ marginLeft: "auto", background: "#f59e0b", color: "#fff", borderRadius: 10, padding: "1px 7px", fontSize: 10, fontWeight: 800 }}>
                    {enCours}
                  </span>
                )}
              </button>
            ))}
          </nav>

          <div style={{ padding: "14px 12px 20px", borderTop: "1px solid rgba(255,255,255,0.07)" }}>
            <div style={{ background: "rgba(37,99,235,0.12)", border: "1px solid rgba(37,99,235,0.2)", borderRadius: 11, padding: "14px 16px" }}>
              <div style={{ fontSize: 11, color: "#475569", marginBottom: 6, fontWeight: 500 }}>Aujourd'hui</div>
              <div style={{ fontSize: 26, fontWeight: 800, color: "#fff", lineHeight: 1 }}>{todayCount}</div>
              <div style={{ fontSize: 11, color: "#3b82f6", marginTop: 5, fontWeight: 600 }}>
                {todayDone} terminée{todayDone > 1 ? "s" : ""}
              </div>
            </div>
          </div>
        </aside>

        {/* ═══════════════════════ MAIN ═══════════════════════ */}
        <main style={{ flex: 1, background: "#f1f5f9", display: "flex", flexDirection: "column", overflow: "hidden" }}>

          {/* Top bar */}
          <div style={{ background: "#fff", borderBottom: "1px solid #e2e8f0", padding: "0 28px", height: 64, display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0 }}>
            <div>
              <h1 style={{ margin: 0, fontSize: 18, fontWeight: 800, color: "#0f172a", letterSpacing: "-0.02em" }}>
                {PAGE_TITLES[page]}
                {page === "planning" && (
                  <span style={{ marginLeft: 10, fontSize: 13, fontWeight: 500, color: "#94a3b8" }}>
                    {view === "week" ? "— Vue semaine" : view === "month" ? "— Calendrier mensuel" : "— Planning agents"}
                  </span>
                )}
              </h1>
              <div style={{ fontSize: 12, color: "#94a3b8", marginTop: 1, textTransform: "capitalize" }}>
                {new Date().toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long", year: "numeric" })}
              </div>
            </div>
            <button style={btnPrimary} onClick={() => openModal(page === "clients" ? "client" : page === "equipes" ? "employe" : "intervention", page !== "clients" && page !== "equipes" ? { statut: "Planifiée" } : {})}>
              <Icon path={ICONS.plus} size={14} color="#fff" />
              {page === "clients" ? "Nouveau client" : page === "equipes" ? "Nouvel agent" : "Nouvelle intervention"}
            </button>
          </div>

          {/* Page content */}
          <div style={{ flex: 1, overflowY: view !== "week" ? "hidden" : "auto", display: "flex", flexDirection: "column", padding: view !== "week" ? 0 : "24px 28px" }}>

            {/* ══════════════ PLANNING ══════════════ */}
            {page === "planning" && (
              <div style={{ animation: "fadeIn 0.2s ease", flex: 1, display: "flex", flexDirection: "column", padding: view !== "week" ? "20px 24px 0" : 0 }}>

                {/* Stats + view toggle */}
                <div style={{ display: "flex", gap: 14, marginBottom: 18, alignItems: "stretch", flexWrap: "wrap" }}>
                  {[
                    { label: "Total",      val: interventions.length,                                      color: "#6366f1", bg: "#eef2ff", ring: "#c7d2fe" },
                    { label: "Planifiées", val: interventions.filter(i => i.statut === "Planifiée").length, color: "#2563eb", bg: "#eff6ff", ring: "#bfdbfe" },
                    { label: "En cours",   val: interventions.filter(i => i.statut === "En cours").length,  color: "#d97706", bg: "#fffbeb", ring: "#fde68a" },
                    { label: "Terminées",  val: interventions.filter(i => i.statut === "Terminée").length,  color: "#16a34a", bg: "#f0fdf4", ring: "#bbf7d0" },
                  ].map(({ label, val, color, bg, ring }) => (
                    <div key={label} style={{ flex: "1 1 120px", background: bg, border: `1px solid ${ring}`, borderRadius: 12, padding: "14px 18px", boxShadow: "0 1px 3px rgba(0,0,0,0.05)" }}>
                      <div style={{ fontSize: 26, fontWeight: 800, color, lineHeight: 1 }}>{val}</div>
                      <div style={{ fontSize: 12, color: "#64748b", marginTop: 4, fontWeight: 500 }}>{label}</div>
                    </div>
                  ))}

                  {/* Export planning */}
                  <button style={{ ...btnOutline, alignSelf: "center" }} onClick={exportPlanning}>
                    <Icon path={ICONS.download} size={14} color="#64748b" /> Exporter Excel
                  </button>

                  {/* View toggle */}
                  <div style={{ display: "flex", alignItems: "center", background: "#fff", border: "1.5px solid #e2e8f0", borderRadius: 10, padding: 3, gap: 2, height: "fit-content", alignSelf: "center" }}>
                    {[
                      { key: "week",  label: "Semaine",    icon: ICONS.grid },
                      { key: "month", label: "Calendrier", icon: ICONS.calendar },
                      { key: "gantt", label: "Agents",     icon: ICONS.rows },
                    ].map(v => (
                      <button
                        key={v.key}
                        onClick={() => setView(v.key)}
                        style={{
                          display: "flex", alignItems: "center", gap: 6,
                          padding: "7px 14px", borderRadius: 7, border: "none", cursor: "pointer",
                          background: view === v.key ? "#2563eb" : "transparent",
                          color: view === v.key ? "#fff" : "#64748b",
                          fontFamily: "'Inter', sans-serif", fontSize: 13, fontWeight: 600,
                          transition: "all 0.15s",
                        }}
                      >
                        <Icon path={v.icon} size={14} color={view === v.key ? "#fff" : "#94a3b8"} />
                        {v.label}
                      </button>
                    ))}
                  </div>
                </div>

                {/* ── WEEK VIEW ── */}
                {view === "week" && (
                  <>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
                      <div style={{ fontSize: 14, fontWeight: 600, color: "#334155", textTransform: "capitalize" }}>
                        {weekRangeLabel(weekDays)}
                      </div>
                      <div style={{ display: "flex", gap: 6 }}>
                        <button onClick={() => setWeekOffset(0)} style={{ ...btnOutline, padding: "6px 14px", fontSize: 12, color: weekOffset === 0 ? "#2563eb" : "#64748b", borderColor: weekOffset === 0 ? "#bfdbfe" : "#e2e8f0", background: weekOffset === 0 ? "#eff6ff" : "#fff" }}>
                          Aujourd'hui
                        </button>
                        <button onClick={() => setWeekOffset(o => o - 1)} style={{ ...btnOutline, padding: "6px 10px" }}>
                          <Icon path={ICONS.chevronLeft} size={15} color="#64748b" />
                        </button>
                        <button onClick={() => setWeekOffset(o => o + 1)} style={{ ...btnOutline, padding: "6px 10px" }}>
                          <Icon path={ICONS.chevronRight} size={15} color="#64748b" />
                        </button>
                      </div>
                    </div>

                    <div style={{ display: "grid", gridTemplateColumns: "repeat(7, 1fr)", gap: 1, background: "#e2e8f0", borderRadius: 14, overflow: "hidden", border: "1px solid #e2e8f0" }}>
                      {weekDays.map((day, i) => {
                        const dayInts = interventionsForDay(day)
                        const today = isToday(day)
                        return (
                          <div key={i} style={{ background: today ? "#f0f7ff" : "#fff", minHeight: 200, display: "flex", flexDirection: "column" }}>
                            <div style={{ padding: "10px 8px", textAlign: "center", background: today ? "#2563eb" : "#f8fafc", borderBottom: `1px solid ${today ? "#1d4ed8" : "#e2e8f0"}` }}>
                              <div style={{ fontSize: 10, fontWeight: 700, color: today ? "rgba(255,255,255,0.75)" : "#94a3b8", textTransform: "uppercase", letterSpacing: "0.08em" }}>{DAY_NAMES[i]}</div>
                              <div style={{ fontSize: 20, fontWeight: 800, color: today ? "#fff" : "#1e293b", lineHeight: 1.2, marginTop: 2 }}>{day.getDate()}</div>
                              {dayInts.length > 0 && <div style={{ marginTop: 3, fontSize: 10, color: today ? "rgba(255,255,255,0.7)" : "#94a3b8", fontWeight: 600 }}>{dayInts.length} rdv</div>}
                            </div>
                            <div style={{ padding: "8px 5px", display: "flex", flexDirection: "column", gap: 5, flex: 1 }}>
                              {dayInts.map(it => (
                                <div key={it.id} className="week-card" onClick={() => openModal("intervention", { ...it })} style={{ background: STATUS[it.statut]?.bg || "#f8fafc", border: `1px solid ${STATUS[it.statut]?.ring || "#e2e8f0"}`, borderLeft: `3px solid ${STATUS[it.statut]?.color || "#94a3b8"}`, borderRadius: 7, padding: "6px 8px" }}>
                                  <div style={{ fontSize: 11, fontWeight: 700, color: STATUS[it.statut]?.color }}>{it.heure?.slice(0, 5)}{it.heure_fin ? ` → ${it.heure_fin.slice(0, 5)}` : ""}</div>
                                  <div style={{ fontSize: 11, fontWeight: 600, color: "#0f172a", marginTop: 1, lineHeight: 1.3 }}>{getClient(it.client_id)?.nom || "—"}</div>
                                  <div style={{ fontSize: 10, color: "#64748b", marginTop: 2 }}>{getEmploye(it.employe_id)?.nom?.split(" ")[0] || "Non assigné"}{it.duree && ` · ${it.duree}`}</div>
                                </div>
                              ))}
                              {dayInts.length === 0 && <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center" }}><div style={{ color: "#cbd5e1", fontSize: 18 }}>·</div></div>}
                            </div>
                          </div>
                        )
                      })}
                    </div>
                  </>
                )}

                {/* ── CALENDAR MONTH VIEW ── */}
                {view === "month" && (
                  <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
                      <div style={{ fontSize: 14, fontWeight: 600, color: "#334155", textTransform: "capitalize" }}>{monthLabel}</div>
                      <div style={{ display: "flex", gap: 6 }}>
                        <button onClick={() => setMonthOffset(0)} style={{ ...btnOutline, padding: "6px 14px", fontSize: 12, color: monthOffset === 0 ? "#2563eb" : "#64748b", borderColor: monthOffset === 0 ? "#bfdbfe" : "#e2e8f0", background: monthOffset === 0 ? "#eff6ff" : "#fff" }}>Ce mois</button>
                        <button onClick={() => setMonthOffset(o => o - 1)} style={{ ...btnOutline, padding: "6px 10px" }}><Icon path={ICONS.chevronLeft} size={15} color="#64748b" /></button>
                        <button onClick={() => setMonthOffset(o => o + 1)} style={{ ...btnOutline, padding: "6px 10px" }}><Icon path={ICONS.chevronRight} size={15} color="#64748b" /></button>
                      </div>
                    </div>
                    <div style={{ flex: 1, display: "grid", gridTemplateColumns: "repeat(7, 1fr)", gridTemplateRows: "auto", gap: 1, background: "#e2e8f0", borderRadius: 14, overflow: "hidden", border: "1px solid #e2e8f0", alignContent: "start" }}>
                      {DAY_NAMES.map(d => (
                        <div key={d} style={{ background: "#f8fafc", padding: "8px 4px", textAlign: "center", fontSize: 10, fontWeight: 700, color: "#94a3b8", textTransform: "uppercase", letterSpacing: "0.07em" }}>{d}</div>
                      ))}
                      {calendarWeeks.flat().map((day, idx) => {
                        const dayStr = toLocalStr(day)
                        const inMonth = day.getMonth() === monthDays[0].getMonth()
                        const today = isToday(day)
                        const dayInts = interventions.filter(i => i.date === dayStr).sort((a, b) => (a.heure || "").localeCompare(b.heure || ""))
                        return (
                          <div key={idx} onClick={() => inMonth && openModal("intervention", { date: dayStr, statut: "Planifiée" })}
                            className={inMonth ? "gantt-cell" : ""}
                            style={{ background: today ? "#f0f7ff" : "#fff", minHeight: 110, display: "flex", flexDirection: "column", opacity: inMonth ? 1 : 0.3, cursor: inMonth ? "pointer" : "default" }}
                          >
                            <div style={{ padding: "5px 7px", background: today ? "#2563eb" : "transparent", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                              <span style={{ fontSize: 13, fontWeight: today ? 800 : 600, color: today ? "#fff" : inMonth ? "#0f172a" : "#94a3b8" }}>{day.getDate()}</span>
                              {dayInts.length > 0 && inMonth && <span style={{ fontSize: 10, fontWeight: 700, color: today ? "rgba(255,255,255,0.75)" : "#94a3b8" }}>{dayInts.length}</span>}
                            </div>
                            {inMonth && (
                              <div style={{ padding: "3px 4px", display: "flex", flexDirection: "column", gap: 2 }}>
                                {dayInts.slice(0, 3).map(it => (
                                  <div key={it.id} onClick={e => { e.stopPropagation(); openModal("intervention", { ...it }) }} className="week-card"
                                    style={{ background: STATUS[it.statut]?.bg, borderLeft: `3px solid ${STATUS[it.statut]?.color}`, borderRadius: 5, padding: "2px 5px", cursor: "pointer" }}
                                  >
                                    <div style={{ fontSize: 10, fontWeight: 700, color: STATUS[it.statut]?.color }}>{it.heure?.slice(0, 5)}{it.heure_fin ? `→${it.heure_fin.slice(0, 5)}` : ""}</div>
                                    <div style={{ fontSize: 10, fontWeight: 600, color: "#0f172a", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{getClient(it.client_id)?.nom || "—"}</div>
                                    <div style={{ fontSize: 9, color: "#64748b", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{getEmploye(it.employe_id)?.nom?.split(" ")[0] || ""}</div>
                                  </div>
                                ))}
                                {dayInts.length > 3 && <div style={{ fontSize: 10, color: "#2563eb", fontWeight: 700, textAlign: "center" }}>+{dayInts.length - 3}</div>}
                              </div>
                            )}
                          </div>
                        )
                      })}
                    </div>
                  </div>
                )}

                {/* ── GANTT AGENTS VIEW ── */}
                {view === "gantt" && (
                  <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>
                    {/* Month nav */}
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
                      <div style={{ fontSize: 14, fontWeight: 600, color: "#334155", textTransform: "capitalize" }}>{monthLabel}</div>
                      <div style={{ display: "flex", gap: 6 }}>
                        <button onClick={() => setMonthOffset(0)} style={{ ...btnOutline, padding: "6px 14px", fontSize: 12, color: monthOffset === 0 ? "#2563eb" : "#64748b", borderColor: monthOffset === 0 ? "#bfdbfe" : "#e2e8f0", background: monthOffset === 0 ? "#eff6ff" : "#fff" }}>
                          Ce mois
                        </button>
                        <button onClick={() => setMonthOffset(o => o - 1)} style={{ ...btnOutline, padding: "6px 10px" }}>
                          <Icon path={ICONS.chevronLeft} size={15} color="#64748b" />
                        </button>
                        <button onClick={() => setMonthOffset(o => o + 1)} style={{ ...btnOutline, padding: "6px 10px" }}>
                          <Icon path={ICONS.chevronRight} size={15} color="#64748b" />
                        </button>
                      </div>
                    </div>

                    {/* Gantt table */}
                    <div style={{ flex: 1, overflowX: "auto", overflowY: "auto", borderRadius: 14, border: "1px solid #e2e8f0", background: "#fff", boxShadow: "0 1px 3px rgba(0,0,0,0.07)" }}>
                      <table style={{ borderCollapse: "collapse", minWidth: "max-content", width: "100%" }}>
                        <thead style={{ position: "sticky", top: 0, zIndex: 4 }}>
                          <tr>
                            {/* Agent column header */}
                            <th style={{ width: 200, position: "sticky", left: 0, zIndex: 5, background: "#f8fafc", padding: "12px 16px", borderBottom: "2px solid #e2e8f0", borderRight: "2px solid #e2e8f0", textAlign: "left", fontSize: 10, color: "#64748b", fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.07em" }}>
                              Agent
                            </th>
                            {/* Day columns */}
                            {monthDays.map((day, i) => {
                              const weekend = isWeekend(day)
                              const today = isToday(day)
                              return (
                                <th key={i} style={{ width: 88, minWidth: 88, padding: "8px 4px", textAlign: "center", background: today ? "#2563eb" : weekend ? "#f5f7fa" : "#f8fafc", borderBottom: "2px solid #e2e8f0", borderRight: `1px solid ${today ? "#1d4ed8" : "#f0f0f0"}` }}>
                                  <div style={{ fontSize: 10, fontWeight: 600, color: today ? "rgba(255,255,255,0.75)" : weekend ? "#b0b8c4" : "#94a3b8", textTransform: "uppercase", letterSpacing: "0.06em" }}>
                                    {DAY_ABBR[day.getDay()]}
                                  </div>
                                  <div style={{ fontSize: 16, fontWeight: 800, color: today ? "#fff" : weekend ? "#b0b8c4" : "#1e293b", lineHeight: 1.3 }}>
                                    {day.getDate()}
                                  </div>
                                </th>
                              )
                            })}
                            {/* Total column header */}
                            <th style={{ width: 64, position: "sticky", right: 0, zIndex: 5, background: "#f8fafc", padding: "12px 8px", borderBottom: "2px solid #e2e8f0", borderLeft: "2px solid #e2e8f0", textAlign: "center", fontSize: 10, color: "#64748b", fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.07em" }}>
                              Total
                            </th>
                          </tr>
                        </thead>
                        <tbody>
                          {employes.map((emp, rowIdx) => {
                            const monthStr = monthDays.map(toLocalStr)
                            const monthInts = interventions.filter(i => i.employe_id === emp.id && monthStr.includes(i.date))
                            const initials = emp.nom?.split(" ").map(n => n[0]).join("").slice(0, 2).toUpperCase() || "?"
                            const rowBg = rowIdx % 2 === 0 ? "#fff" : "#fafbfc"
                            return (
                              <tr key={emp.id}>
                                {/* Sticky agent cell */}
                                <td onClick={() => openModal("agent-planning", { employe_id: emp.id })} style={{ position: "sticky", left: 0, zIndex: 2, background: rowBg, padding: "10px 14px", borderBottom: "1px solid #f1f5f9", borderRight: "2px solid #e2e8f0", boxShadow: "2px 0 6px rgba(0,0,0,0.04)", minWidth: 200, cursor: "pointer" }}>
                                  <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                    <div style={{ width: 34, height: 34, borderRadius: "50%", background: "linear-gradient(135deg, #3b82f6, #1d4ed8)", display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", fontWeight: 800, fontSize: 12, flexShrink: 0 }}>
                                      {initials}
                                    </div>
                                    <div>
                                      <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a", whiteSpace: "nowrap" }}>{emp.nom}</div>
                                      <div style={{ fontSize: 11, color: "#94a3b8", whiteSpace: "nowrap" }}>{emp.poste || "—"}</div>
                                    </div>
                                  </div>
                                </td>

                                {/* Day cells */}
                                {monthDays.map((day, j) => {
                                  const dayStr = toLocalStr(day)
                                  const dayInts = interventions
                                    .filter(i => i.employe_id === emp.id && i.date === dayStr)
                                    .sort((a, b) => (a.heure || "").localeCompare(b.heure || ""))
                                  const weekend = isWeekend(day)
                                  const today = isToday(day)
                                  const cellBg = today ? "#eff6ff" : weekend ? "#f7f8fa" : rowBg

                                  return (
                                    <td
                                      key={j}
                                      className="gantt-cell"
                                      title={`Ajouter une intervention pour ${emp.nom} le ${day.toLocaleDateString("fr-FR")}`}
                                      onClick={() => openModal("intervention", { employe_id: emp.id, date: dayStr, statut: "Planifiée" })}
                                      style={{ background: cellBg, padding: "4px 3px", verticalAlign: "top", borderBottom: "1px solid #f1f5f9", borderRight: `1px solid ${today ? "#dbeafe" : "#f0f0f0"}`, cursor: "pointer", minHeight: 64 }}
                                    >
                                      <div style={{ display: "flex", flexDirection: "column", gap: 2, minHeight: 56 }}>
                                        {dayInts.slice(0, 2).map(it => (
                                          <div
                                            key={it.id}
                                            className="gantt-int"
                                            onClick={e => { e.stopPropagation(); openModal("intervention", { ...it }) }}
                                            style={{ background: STATUS[it.statut]?.bg, borderLeft: `3px solid ${STATUS[it.statut]?.color}`, borderRadius: 5, padding: "3px 6px", cursor: "pointer" }}
                                          >
                                            <div style={{ fontSize: 10, fontWeight: 700, color: STATUS[it.statut]?.color, lineHeight: 1.2 }}>
                                              {it.heure?.slice(0, 5) || "—"}{it.heure_fin ? `→${it.heure_fin.slice(0, 5)}` : ""}
                                            </div>
                                            <div style={{ fontSize: 10, fontWeight: 600, color: "#0f172a", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 74, lineHeight: 1.3 }}>
                                              {getClient(it.client_id)?.nom?.split(" ")[0] || "—"}
                                            </div>
                                          </div>
                                        ))}
                                        {dayInts.length > 2 && (
                                          <div style={{ fontSize: 10, color: "#2563eb", fontWeight: 700, textAlign: "center", padding: "2px 0" }}>
                                            +{dayInts.length - 2}
                                          </div>
                                        )}
                                        {dayInts.length === 0 && !weekend && (
                                          <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", opacity: 0 }} className="gantt-add">
                                            <Icon path={ICONS.plus} size={13} color="#bfdbfe" />
                                          </div>
                                        )}
                                      </div>
                                    </td>
                                  )
                                })}

                                {/* Sticky total cell */}
                                <td style={{ position: "sticky", right: 0, zIndex: 2, background: rowBg, padding: "10px 8px", textAlign: "center", borderBottom: "1px solid #f1f5f9", borderLeft: "2px solid #e2e8f0", boxShadow: "-2px 0 6px rgba(0,0,0,0.04)" }}>
                                  <div style={{ fontSize: 18, fontWeight: 800, color: monthInts.length > 0 ? "#2563eb" : "#cbd5e1" }}>
                                    {monthInts.length}
                                  </div>
                                  <div style={{ fontSize: 9, color: "#94a3b8", textTransform: "uppercase", letterSpacing: "0.05em" }}>rdv</div>
                                </td>
                              </tr>
                            )
                          })}
                          {employes.length === 0 && (
                            <tr>
                              <td colSpan={monthDays.length + 2} style={{ textAlign: "center", padding: 48, color: "#94a3b8", fontSize: 14 }}>
                                Aucun agent — ajoutez des membres dans l'onglet Équipes
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>
            )}

            {/* ══════════════ INTERVENTIONS ══════════════ */}
            {page === "interventions" && (
              <div style={{ animation: "fadeIn 0.2s ease" }}>
                <div style={{ display: "flex", gap: 8, marginBottom: 16, flexWrap: "wrap", alignItems: "center" }}>
                  {STATUTS.map(st => (
                    <span key={st} style={{ ...badge(st), fontSize: 12, padding: "5px 14px", gap: 6 }}>
                      {st}
                      <span style={{ opacity: 0.7, fontWeight: 800 }}>{interventions.filter(i => i.statut === st).length}</span>
                    </span>
                  ))}
                  <button style={{ ...btnOutline, marginLeft: "auto" }} onClick={exportExcel}>
                    <Icon path={ICONS.download} size={14} color="#64748b" /> Exporter Excel
                  </button>
                </div>
                <div style={{ ...card, padding: 0, overflow: "hidden" }}>
                  <table style={{ width: "100%", borderCollapse: "collapse" }}>
                    <thead>
                      <tr style={{ background: "#f8fafc" }}>
                        {["Date", "Début", "Fin", "Durée", "Client", "Employé", "Statut", ""].map(h => (
                          <th key={h} style={{ padding: "12px 16px", textAlign: "left", fontSize: 10, color: "#64748b", fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.07em", borderBottom: "1px solid #e2e8f0" }}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {[...interventions]
                        .sort((a, b) => (b.date + (b.heure || "")).localeCompare(a.date + (a.heure || "")))
                        .map(it => (
                          <tr key={it.id} className="table-row">
                            <td style={{ padding: "13px 16px", fontSize: 13, fontWeight: 600, color: "#0f172a", borderBottom: "1px solid #f1f5f9" }}>{it.date}</td>
                            <td style={{ padding: "13px 16px", fontSize: 13, color: "#475569", borderBottom: "1px solid #f1f5f9" }}>
                              <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
                                <Icon path={ICONS.clock} size={12} color="#94a3b8" />
                                {it.heure?.slice(0, 5) || "—"}
                              </div>
                            </td>
                            <td style={{ padding: "13px 16px", fontSize: 13, color: "#475569", borderBottom: "1px solid #f1f5f9" }}>
                              {it.heure_fin?.slice(0, 5) || <span style={{ color: "#cbd5e1" }}>—</span>}
                            </td>
                            <td style={{ padding: "13px 16px", fontSize: 13, color: "#475569", borderBottom: "1px solid #f1f5f9" }}>{it.duree || "—"}</td>
                            <td style={{ padding: "13px 16px", fontSize: 13, fontWeight: 600, color: "#0f172a", borderBottom: "1px solid #f1f5f9" }}>{getClient(it.client_id)?.nom || <span style={{ color: "#cbd5e1" }}>—</span>}</td>
                            <td style={{ padding: "13px 16px", fontSize: 13, color: "#475569", borderBottom: "1px solid #f1f5f9" }}>{getEmploye(it.employe_id)?.nom || <span style={{ color: "#cbd5e1" }}>Non assigné</span>}</td>
                            <td style={{ padding: "13px 16px", borderBottom: "1px solid #f1f5f9" }}>
                              <select value={it.statut} onChange={e => changeStatut(it.id, e.target.value)} style={{ background: STATUS[it.statut]?.bg, color: STATUS[it.statut]?.color, border: `1px solid ${STATUS[it.statut]?.ring}`, borderRadius: 6, padding: "4px 8px", fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: "'Inter', sans-serif", outline: "none" }}>
                                {STATUTS.map(st => <option key={st} value={st}>{st}</option>)}
                              </select>
                            </td>
                            <td style={{ padding: "13px 16px", borderBottom: "1px solid #f1f5f9" }}>
                              <button className="icon-btn" onClick={() => openModal("intervention", { ...it })} style={{ background: "transparent", border: "none", cursor: "pointer", padding: "5px 7px", color: "#94a3b8" }}>
                                <Icon path={ICONS.edit} size={15} />
                              </button>
                            </td>
                          </tr>
                        ))}
                    </tbody>
                  </table>
                  {interventions.length === 0 && <div style={{ textAlign: "center", padding: 48, color: "#94a3b8", fontSize: 14 }}>Aucune intervention enregistrée</div>}
                </div>
              </div>
            )}

            {/* ══════════════ CLIENTS ══════════════ */}
            {page === "clients" && (
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(300px, 1fr))", gap: 16, animation: "fadeIn 0.2s ease" }}>
                {clients.map(cl => {
                  const nbInts = interventions.filter(i => i.client_id === cl.id).length
                  return (
                    <div key={cl.id} style={{ ...card, display: "flex", flexDirection: "column", gap: 14 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
                          <div style={{ width: 42, height: 42, background: "linear-gradient(135deg, #3b82f6, #1d4ed8)", borderRadius: 11, display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", fontWeight: 800, fontSize: 16, flexShrink: 0 }}>
                            {cl.nom?.[0]?.toUpperCase() || "?"}
                          </div>
                          <div>
                            <div style={{ fontWeight: 700, fontSize: 15, color: "#0f172a" }}>{cl.nom}</div>
                            {cl.type && <span style={{ background: "#f1f5f9", color: "#475569", border: "1px solid #e2e8f0", borderRadius: 20, padding: "2px 8px", fontSize: 10, fontWeight: 600, display: "inline-block", marginTop: 3 }}>{cl.type}</span>}
                          </div>
                        </div>
                        <button className="icon-btn" onClick={() => openModal("client", { ...cl })} style={{ background: "transparent", border: "none", cursor: "pointer", padding: "5px 7px", color: "#94a3b8" }}>
                          <Icon path={ICONS.edit} size={15} />
                        </button>
                      </div>
                      <div style={{ display: "flex", flexDirection: "column", gap: 7, fontSize: 13, color: "#64748b" }}>
                        {cl.adresse && <div style={{ display: "flex", gap: 8, alignItems: "flex-start" }}><Icon path={ICONS.mapPin} size={13} color="#94a3b8" /><span style={{ lineHeight: 1.4 }}>{cl.adresse}</span></div>}
                        {cl.contact && <div style={{ display: "flex", gap: 8, alignItems: "center" }}><Icon path={ICONS.users} size={13} color="#94a3b8" />{cl.contact}</div>}
                        {cl.tel && <div style={{ display: "flex", gap: 8, alignItems: "center" }}><Icon path={ICONS.phone} size={13} color="#94a3b8" />{cl.tel}</div>}
                      </div>
                      <div style={{ fontSize: 12, color: "#94a3b8", paddingTop: 10, borderTop: "1px solid #f1f5f9", fontWeight: 500 }}>
                        {nbInts} intervention{nbInts > 1 ? "s" : ""}
                      </div>
                    </div>
                  )
                })}
                {clients.length === 0 && <div style={{ ...card, textAlign: "center", padding: 48, color: "#94a3b8", gridColumn: "1/-1" }}>Aucun client enregistré</div>}
              </div>
            )}

            {/* ══════════════ ÉQUIPES ══════════════ */}
            {page === "equipes" && (
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(260px, 1fr))", gap: 16, animation: "fadeIn 0.2s ease" }}>
                {employes.map(emp => {
                  const nbTotal = interventions.filter(i => i.employe_id === emp.id).length
                  const nbToday = interventions.filter(i => i.employe_id === emp.id && i.date === todayStr).length
                  const initials = emp.nom?.split(" ").map(n => n[0]).join("").slice(0, 2).toUpperCase() || "?"
                  return (
                    <div key={emp.id} style={{ ...card }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 14, marginBottom: 14 }}>
                        <div style={{ width: 50, height: 50, borderRadius: "50%", background: "linear-gradient(135deg, #3b82f6, #1d4ed8)", display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", fontWeight: 800, fontSize: 17, flexShrink: 0, boxShadow: "0 4px 10px rgba(37,99,235,0.25)" }}>
                          {initials}
                        </div>
                        <div>
                          <div style={{ fontWeight: 700, fontSize: 15, color: "#0f172a" }}>{emp.nom}</div>
                          <div style={{ fontSize: 12, color: "#64748b", marginTop: 2 }}>{emp.poste || "—"}</div>
                        </div>
                      </div>
                      {emp.tel && <div style={{ fontSize: 13, color: "#64748b", display: "flex", gap: 8, marginBottom: 14, alignItems: "center" }}><Icon path={ICONS.phone} size={13} color="#94a3b8" />{emp.tel}</div>}
                      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 14 }}>
                        <div style={{ background: "#f8fafc", borderRadius: 9, padding: "10px 12px", textAlign: "center" }}>
                          <div style={{ fontSize: 20, fontWeight: 800, color: "#0f172a" }}>{nbTotal}</div>
                          <div style={{ fontSize: 10, color: "#94a3b8", textTransform: "uppercase", letterSpacing: "0.06em", marginTop: 2 }}>Total</div>
                        </div>
                        <div style={{ background: "#eff6ff", border: "1px solid #bfdbfe", borderRadius: 9, padding: "10px 12px", textAlign: "center" }}>
                          <div style={{ fontSize: 20, fontWeight: 800, color: "#2563eb" }}>{nbToday}</div>
                          <div style={{ fontSize: 10, color: "#64748b", textTransform: "uppercase", letterSpacing: "0.06em", marginTop: 2 }}>Auj.</div>
                        </div>
                      </div>
                      <button onClick={() => openModal("employe", { ...emp })} style={{ ...btnOutline, width: "100%", justifyContent: "center" }}>
                        <Icon path={ICONS.edit} size={14} color="#64748b" /> Modifier
                      </button>
                    </div>
                  )
                })}
                {employes.length === 0 && <div style={{ ...card, textAlign: "center", padding: 48, color: "#94a3b8", gridColumn: "1/-1" }}>Aucun membre dans l'équipe</div>}
              </div>
            )}
          </div>
        </main>
      </div>

      {/* ═══════════════════════ MODALS ═══════════════════════ */}
      {modal && (
        <div onClick={e => e.target === e.currentTarget && closeModal()} style={{ position: "fixed", inset: 0, background: "rgba(15,23,58,0.55)", backdropFilter: "blur(4px)", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center" }}>
          <div style={{ background: "#fff", borderRadius: 18, padding: 28, width: modal === "agent-planning" ? 640 : 480, maxHeight: "90vh", overflowY: "auto", boxShadow: "0 25px 60px rgba(0,0,0,0.25)", animation: "fadeIn 0.2s ease" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 24 }}>
              <div style={{ fontWeight: 800, fontSize: 18, color: "#0f172a", letterSpacing: "-0.02em" }}>
                {modal === "intervention" && (form.id ? "Modifier l'intervention" : "Nouvelle intervention")}
                {modal === "client" && (form.id ? "Modifier le client" : "Nouveau client")}
                {modal === "employe" && (form.id ? "Modifier le membre" : "Nouveau membre")}
                {modal === "agent-planning" && `${getEmploye(form.employe_id)?.nom} — ${monthLabel}`}
              </div>
              <button onClick={closeModal} className="icon-btn" style={{ background: "#f1f5f9", border: "none", borderRadius: 8, padding: "6px 8px", cursor: "pointer", color: "#64748b" }}>
                <Icon path={ICONS.x} size={16} />
              </button>
            </div>

            {modal === "intervention" && (
              <>
                <label style={labelStyle}>Client</label>
                <select style={inputStyle} value={form.client_id || ""} onChange={e => setForm(f => ({ ...f, client_id: e.target.value }))}>
                  <option value="">— Choisir un client —</option>
                  {clients.map(c => <option key={c.id} value={c.id}>{c.nom}</option>)}
                </select>
                <label style={labelStyle}>Employé</label>
                <select style={inputStyle} value={form.employe_id || ""} onChange={e => setForm(f => ({ ...f, employe_id: e.target.value }))}>
                  <option value="">— Choisir un employé —</option>
                  {employes.map(e => <option key={e.id} value={e.id}>{e.nom}</option>)}
                </select>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14 }}>
                  <div>
                    <label style={labelStyle}>Date</label>
                    <input style={inputStyle} type="date" value={form.date || ""} onChange={e => setForm(f => ({ ...f, date: e.target.value }))} />
                  </div>
                  <div>
                    <label style={labelStyle}>Heure début</label>
                    <input style={inputStyle} type="time" value={form.heure || ""} onChange={e => setForm(f => ({ ...f, heure: e.target.value }))} />
                  </div>
                  <div>
                    <label style={labelStyle}>Heure fin</label>
                    <input style={inputStyle} type="time" value={form.heure_fin || ""} onChange={e => setForm(f => ({ ...f, heure_fin: e.target.value }))} />
                  </div>
                </div>
                {form.heure && form.heure_fin && calcDuree(form.heure, form.heure_fin) && (
                  <div style={{ fontSize: 12, color: "#2563eb", marginBottom: 12, background: "#eff6ff", border: "1px solid #bfdbfe", borderRadius: 8, padding: "8px 12px" }}>
                    Durée : <strong>{calcDuree(form.heure, form.heure_fin)}</strong>
                  </div>
                )}
                <label style={labelStyle}>Statut</label>
                <select style={inputStyle} value={form.statut || "Planifiée"} onChange={e => setForm(f => ({ ...f, statut: e.target.value }))}>
                  {STATUTS.map(st => <option key={st} value={st}>{st}</option>)}
                </select>
                <label style={labelStyle}>Notes</label>
                <textarea style={{ ...inputStyle, minHeight: 80, resize: "vertical" }} value={form.notes || ""} onChange={e => setForm(f => ({ ...f, notes: e.target.value }))} />
              </>
            )}

            {modal === "client" && (
              <>
                <label style={labelStyle}>Nom</label>
                <input style={inputStyle} value={form.nom || ""} onChange={e => setForm(f => ({ ...f, nom: e.target.value }))} />
                <label style={labelStyle}>Adresse</label>
                <input style={inputStyle} value={form.adresse || ""} onChange={e => setForm(f => ({ ...f, adresse: e.target.value }))} />
                <label style={labelStyle}>Contact</label>
                <input style={inputStyle} value={form.contact || ""} onChange={e => setForm(f => ({ ...f, contact: e.target.value }))} />
                <label style={labelStyle}>Téléphone</label>
                <input style={inputStyle} value={form.tel || ""} onChange={e => setForm(f => ({ ...f, tel: e.target.value }))} />
                <label style={labelStyle}>Type de site</label>
                <select style={inputStyle} value={form.type || ""} onChange={e => setForm(f => ({ ...f, type: e.target.value }))}>
                  <option value="">— Type —</option>
                  {["Bureaux", "Résidentiel", "Médical", "Industriel", "Commerce", "Autre"].map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </>
            )}

            {modal === "employe" && (
              <>
                <label style={labelStyle}>Nom complet</label>
                <input style={inputStyle} value={form.nom || ""} onChange={e => setForm(f => ({ ...f, nom: e.target.value }))} />
                <label style={labelStyle}>Poste</label>
                <select style={inputStyle} value={form.poste || ""} onChange={e => setForm(f => ({ ...f, poste: e.target.value }))}>
                  <option value="">— Poste —</option>
                  {["Agente d'entretien", "Agent d'entretien", "Chef d'équipe", "Responsable de site", "Autre"].map(p => <option key={p} value={p}>{p}</option>)}
                </select>
                <label style={labelStyle}>Téléphone</label>
                <input style={inputStyle} value={form.tel || ""} onChange={e => setForm(f => ({ ...f, tel: e.target.value }))} />
              </>
            )}

            {modal === "agent-planning" && (() => {
              const agentInts = interventions
                .filter(i => i.employe_id === form.employe_id && monthDays.map(toLocalStr).includes(i.date))
                .sort((a, b) => (a.date + (a.heure || "")).localeCompare(b.date + (b.heure || "")))
              return agentInts.length === 0 ? (
                <div style={{ textAlign: "center", padding: "32px 0", color: "#94a3b8", fontSize: 14 }}>Aucune intervention ce mois</div>
              ) : (
                <>
                  <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 16 }}>
                    {agentInts.map(it => {
                      const cl = getClient(it.client_id)
                      const duree = it.duree || calcDuree(it.heure, it.heure_fin)
                      const dateLabel = new Date(it.date + "T12:00:00").toLocaleDateString("fr-FR", { weekday: "short", day: "numeric", month: "short" })
                      return (
                        <div key={it.id} onClick={() => openModal("intervention", { ...it })} style={{ display: "flex", alignItems: "center", gap: 12, padding: "11px 14px", background: STATUS[it.statut]?.bg, border: `1px solid ${STATUS[it.statut]?.ring}`, borderLeft: `4px solid ${STATUS[it.statut]?.color}`, borderRadius: 10, cursor: "pointer", transition: "opacity 0.1s" }} className="gantt-int">
                          <div style={{ fontWeight: 700, fontSize: 13, color: "#0f172a", minWidth: 90, textTransform: "capitalize" }}>{dateLabel}</div>
                          <div style={{ fontSize: 12, fontWeight: 700, color: STATUS[it.statut]?.color, minWidth: 100 }}>
                            {it.heure?.slice(0, 5) || "—"}{it.heure_fin ? ` → ${it.heure_fin.slice(0, 5)}` : ""}
                            {duree && <span style={{ color: "#94a3b8", fontWeight: 500 }}> · {duree}</span>}
                          </div>
                          <div style={{ flex: 1, fontWeight: 600, fontSize: 13, color: "#0f172a", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{cl?.nom || <span style={{ color: "#cbd5e1" }}>Sans client</span>}</div>
                          <span style={badge(it.statut)}>{it.statut}</span>
                        </div>
                      )
                    })}
                  </div>
                  <div style={{ padding: "12px 16px", background: "#f8fafc", borderRadius: 10, fontSize: 13, color: "#64748b", display: "flex", justifyContent: "space-between" }}>
                    <span><strong style={{ color: "#0f172a" }}>{agentInts.length}</strong> intervention{agentInts.length > 1 ? "s" : ""} ce mois</span>
                    <span><strong style={{ color: "#16a34a" }}>{agentInts.filter(i => i.statut === "Terminée").length}</strong> terminée{agentInts.filter(i => i.statut === "Terminée").length > 1 ? "s" : ""}</span>
                  </div>
                </>
              )
            })()}

            <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", marginTop: 8, paddingTop: 16, borderTop: "1px solid #f1f5f9" }}>
              {form.id && modal !== "agent-planning" && (
                <button style={btnDanger} onClick={() => deleteItem(
                  modal === "intervention" ? "interventions" : modal === "client" ? "clients" : "employes", form.id
                )}>
                  <Icon path={ICONS.trash} size={14} color="#fff" /> Supprimer
                </button>
              )}
              <button style={btnOutline} onClick={closeModal}>{modal === "agent-planning" ? "Fermer" : "Annuler"}</button>
              {modal !== "agent-planning" && (
                <button style={btnPrimary} onClick={modal === "intervention" ? saveIntervention : modal === "client" ? saveClient : saveEmploye}>
                  Enregistrer
                </button>
              )}
            </div>
          </div>
        </div>
      )}
    </>
  )
}
