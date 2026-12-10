import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, PieChart, Pie, Cell, Legend } from "recharts";
import { LayoutDashboard, ListChecks, Upload, Users, Star, TrendingUp, ChevronRight, Plus, Check, AlertCircle, FileSpreadsheet, ArrowLeft, Trash2, MessageSquareQuote, GraduationCap, Gem, Pencil } from "lucide-react";
import { supabase, makeProjectId } from "./supabase";

const blank = { events: [], registrations: [], feedback: [] };
const uid = () => crypto.randomUUID();
const SERIF = "'Iowan Old Style', 'Palatino Linotype', Palatino, Georgia, serif";
const INK = "#2B2D33";
const CHARCOAL = "#232429";
const GOLD = "#D4AF37";
const GOLD_DEEP = "#A9821F";
const MUTED = "#726F68";
const DANGER = "#B33F3F";
const glass = { background: "rgba(255,255,255,.78)", backdropFilter: "blur(20px) saturate(160%)", WebkitBackdropFilter: "blur(20px) saturate(160%)", border: "1px solid rgba(255,255,255,.9)", boxShadow: "0 12px 28px rgba(180,160,120,.14), inset 0 1px 0 rgba(255,255,255,.9)" };
const button = { display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 6, border: 0, borderRadius: 12, padding: "10px 16px", fontSize: 13, fontWeight: 650, cursor: "pointer" };
const primary = { ...button, background: CHARCOAL, color: "white", boxShadow: "0 8px 18px rgba(35,36,41,.25)" };
const secondary = { ...button, background: "rgba(255,255,255,.6)", color: INK, border: "1px solid rgba(43,45,51,.12)" };
const normalize = (value) => String(value || "").toLowerCase().replace(/[^a-z]/g, "");
const yearOf = (value) => { const text = String(value || "").trim().toLowerCase(); if (/alumni/.test(text)) return "Alumni"; if (/staff|lecturer|advisor|committee|exco/.test(text)) return "Staff"; const match = text.match(/[1-4]/); return match ? `Year ${match[0]}` : null; };
const yearColors = { "Year 1": GOLD, "Year 2": "#C7CBD1", "Year 3": "#8B5E3C", "Year 4": "#1F1F1F", Alumni: "#6F7378", Staff: "#1F3A5F" };
const orderedYears = (counts) => Object.keys(counts).length ? ["Year 1", "Year 2", "Year 3", "Year 4", "Alumni", "Staff"].map((name) => ({ name, value: counts[name] || 0 })) : [];
const peopleFor = (id, registrations, feedback) => { const rows = registrations.filter((row) => row.eventId === id); return rows.length ? rows : feedback.filter((row) => row.eventId === id); };
const averageFor = (id, feedback) => { const rows = feedback.filter((row) => row.eventId === id && Number(row.rating)); return rows.length ? rows.reduce((sum, row) => sum + Number(row.rating), 0) / rows.length : null; };
function readLocalProject(id) {
  const cached = localStorage.getItem(`event-insights:${id}`);
  if (!cached) return blank;
  const data = JSON.parse(cached);
  if (!data || !Array.isArray(data.events) || !Array.isArray(data.registrations) || !Array.isArray(data.feedback)) {
    throw new Error("The browser-saved project copy has an invalid format.");
  }
  return data;
}
const messageFor = (error) => error instanceof Error ? error.message : error && typeof error === "object" && "message" in error ? String(error.message) : String(error);
const networkRetryDelays = [1000, 2000, 4000];
const isNetworkFetchError = (error) => error instanceof TypeError || /failed to fetch|networkerror|err_name_not_resolved/i.test(messageFor(error));
async function withNetworkRetry(request) {
  for (let attempt = 0; ; attempt += 1) {
    try {
      const result = await request();
      if (result.error && isNetworkFetchError(result.error)) throw result.error;
      return result;
    } catch (error) {
      const delay = networkRetryDelays[attempt];
      if (delay === undefined || !isNetworkFetchError(error)) throw error;
      await new Promise((resolve) => setTimeout(resolve, delay));
    }
  }
}
const eventTerm = (event) => String(event.term || "").trim();
const compareTerms = (a, b) => !a ? (b ? 1 : 0) : !b ? -1 : a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" });
const availableTerms = (events) => [...new Set(events.map(eventTerm).filter(Boolean))].sort(compareTerms);
const sortEventsByTimeline = (events) => [...events].sort((a, b) => {
  const aDate = Date.parse(a.date || "");
  const bDate = Date.parse(b.date || "");
  if (!Number.isFinite(aDate)) return Number.isFinite(bDate) ? 1 : 0;
  if (!Number.isFinite(bDate)) return -1;
  return aDate - bDate;
});
const groupEventsByTerm = (events) => {
  const groups = new Map();
  events.forEach((event) => {
    const term = eventTerm(event);
    if (!groups.has(term)) groups.set(term, []);
    groups.get(term).push(event);
  });
  return [...groups].map(([term, groupedEvents]) => ({ term, events: groupedEvents }));
};

async function readSheet(file) {
  if (/\.csv$/i.test(file.name)) { const result = Papa.parse(await file.text(), { header: true, skipEmptyLines: true }); return { rows: result.data, headers: result.meta.fields || [] }; }
  const workbook = XLSX.read(await file.arrayBuffer(), { type: "array" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  return { rows: XLSX.utils.sheet_to_json(sheet, { defval: "" }), headers: XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" })[0] || [] };
}
function guessHeader(headers, field) {
  const terms = { name: ["fullname", "name", "respondent"], matric: ["matric", "studentid", "studentnumber"], email: ["siswamail", "email"], year: ["yearofstudy", "year", "studyyear"], rating: ["rating", "rate", "score", "satisfaction", "overall"], comment: ["improvement", "comment", "feedback", "suggestion", "couldbeimproved", "improve"] };
  return headers.find((header) => terms[field].some((term) => normalize(header).includes(term))) || "";
}

export default function App() {
  const urlProject = new URLSearchParams(location.search).get("project");
  const [projectId, setProjectId] = useState(urlProject);
  const [data, setData] = useState(blank);
  const [loaded, setLoaded] = useState(false);
  const [view, setView] = useState("dashboard");
  const [selectedEventId, setSelectedEventId] = useState(null);
  const [draft, setDraft] = useState(null);
  const [toast, setToast] = useState(null);
  const [error, setError] = useState("");
  const [offline, setOffline] = useState(false);
  const timer = useRef();
  const notify = (message, kind = "success") => { setToast({ message, kind }); setTimeout(() => setToast(null), kind === "error" ? 6000 : 3000); };
  const changeUrl = (id) => { const url = new URL(location.href); url.searchParams.set("project", id); history.replaceState({}, "", url); };
  const loadProject = useCallback(async (id) => {
    setLoaded(false); setError(""); setOffline(!supabase);
    try {
      if (!supabase) {
        setData(readLocalProject(id));
        return;
      }
      const { data: row, error: readError } = await withNetworkRetry(() => supabase.from("projects").select("data").eq("id", id).maybeSingle());
      if (readError) throw readError;
      if (row) setData(row.data || blank);
      else {
        const { error: createError } = await supabase.from("projects").insert({ id, data: blank });
        if (!createError) setData(blank);
        else if (createError.code === "23505") {
          const { data: existing, error: rereadError } = await withNetworkRetry(() => supabase.from("projects").select("data").eq("id", id).maybeSingle());
          if (rereadError) throw rereadError;
          setData(existing?.data || blank);
        } else throw createError;
      }
    } catch (loadError) {
      setOffline(true);
      try {
        setData(readLocalProject(id));
        setError(`The shared project is unavailable. Showing this browser's saved copy, if present. ${messageFor(loadError)}`);
      } catch (cacheError) {
        setData(blank);
        setError(`The shared project is unavailable, and the browser-saved copy could not be read. ${messageFor(cacheError)}`);
      }
    } finally {
      setLoaded(true);
    }
  }, []);
  useEffect(() => { const id = projectId || makeProjectId(); if (!projectId) { setProjectId(id); changeUrl(id); } loadProject(id); }, [projectId, loadProject]);
  useEffect(() => { if (!supabase || !projectId || !loaded || offline) return undefined; const channel = supabase.channel(`project:${projectId}`).on("postgres_changes", { event: "UPDATE", schema: "public", table: "projects", filter: `id=eq.${projectId}` }, ({ new: row }) => { if (row.data) setData(row.data); }).subscribe(); return () => supabase.removeChannel(channel); }, [projectId, loaded, offline]);
  const persist = (next) => {
    setData(next);
    clearTimeout(timer.current);
    timer.current = setTimeout(async () => {
      if (!supabase || offline) {
        try {
          localStorage.setItem(`event-insights:${projectId}`, JSON.stringify(next));
          return;
        } catch (saveError) {
          setError(`Could not save a browser-only copy. ${messageFor(saveError)}`);
          notify("Could not save changes in this browser.", "error");
          return;
        }
      }
      try {
        const { error: saveError } = await supabase.from("projects").update({ data: next, updated_at: new Date().toISOString() }).eq("id", projectId);
        if (saveError) throw saveError;
      } catch (saveError) {
        setOffline(true);
        try {
          localStorage.setItem(`event-insights:${projectId}`, JSON.stringify(next));
          setError(`The shared project is unavailable. Changes are saved only in this browser. ${messageFor(saveError)}`);
          notify("Cloud save failed; changes were saved in this browser only.", "error");
        } catch (cacheError) {
          setError(`Could not save changes to the shared project or this browser. ${messageFor(cacheError)}`);
          notify("Could not save changes.", "error");
        }
      }
    }, 350);
  };
  const terms = availableTerms(data.events);
  const selectedEvent = data.events.find((event) => event.id === selectedEventId);
  const createEvent = (name, date, term) => { const event = { id: uid(), name, date, term }; persist({ ...data, events: [...data.events, event] }); setSelectedEventId(event.id); setView("eventDetail"); notify("Event created"); };
  const updateEvent = (id, name, date, term) => { persist({ ...data, events: data.events.map((event) => event.id === id ? { ...event, name, date, term } : event) }); notify("Event details updated"); };
  const deleteEvent = (id) => { persist({ events: data.events.filter((event) => event.id !== id), registrations: data.registrations.filter((row) => row.eventId !== id), feedback: data.feedback.filter((row) => row.eventId !== id) }); setSelectedEventId(null); setView("events"); notify("Event deleted"); };
  const beginImport = async (eventId, type, file) => { try { const { rows, headers } = await readSheet(file); const fields = ["name", "matric", "email", "year", ...(type === "feedback" ? ["rating", "comment"] : [])]; setDraft({ eventId, type, rows, headers, fileName: file.name, mapping: Object.fromEntries(fields.map((field) => [field, guessHeader(headers, field)])) }); } catch { notify("That file could not be read. Use a CSV or Excel file.", "error"); } };
  const finishImport = (mapping) => { const value = (row, field) => mapping[field] ? row[mapping[field]] : ""; const key = draft.type === "feedback" ? "feedback" : "registrations"; const imported = draft.rows.map((row) => ({ id: uid(), eventId: draft.eventId, name: value(row, "name") || (draft.type === "feedback" ? value(row, "matric") : ""), matric: value(row, "matric"), email: value(row, "email"), year: value(row, "year"), rating: draft.type === "feedback" ? Number(value(row, "rating")) || null : null, comment: draft.type === "feedback" ? value(row, "comment") : "" })).filter((row) => row.name || row.email || (draft.type === "feedback" && row.matric)); const next = { ...data, [key]: [...data[key].filter((row) => row.eventId !== draft.eventId), ...imported], events: data.events.map((event) => event.id === draft.eventId ? { ...event, [draft.type === "feedback" ? "feedbackFile" : "registrationFile"]: draft.fileName } : event) }; persist(next); setDraft(null); notify(`${imported.length} ${draft.type === "feedback" ? "feedback responses" : "participants"} imported`); };
  if (!loaded) return <div className="loading-screen">Loading shared project...</div>;
  return <div className="dashboard-shell"><Sidebar view={view} setView={setView} onNew={() => setView("createEvent")}/><main className="dashboard-main">{error && <div className="app-alert"><AlertCircle size={15}/>{error}</div>}{offline && <div className="app-warning">Offline mode: edits are saved only in this browser and are not shared.</div>}{view === "dashboard" && <Dashboard data={data} openEvent={(id) => { setSelectedEventId(id); setView("eventDetail"); }}/>} {view === "events" && <Events data={data} openEvent={(id) => { setSelectedEventId(id); setView("eventDetail"); }}/>} {view === "createEvent" && <CreateEvent terms={terms} onCreate={createEvent} onCancel={() => setView("events")}/>} {view === "eventDetail" && selectedEvent && <EventTermEditor key={selectedEvent.id} event={selectedEvent} terms={terms} onSave={(term) => updateEvent(selectedEvent.id, selectedEvent.name, selectedEvent.date, term)}/>} {view === "eventDetail" && <EventDetail data={data} eventId={selectedEventId} onBack={() => setView("events")} onImport={beginImport} onDelete={deleteEvent} onUpdate={updateEvent}/>}</main>{draft && <MappingModal draft={draft} onCancel={() => setDraft(null)} onConfirm={finishImport}/>} {toast && <div className="dashboard-toast"><span>{toast.kind === "error" ? <AlertCircle size={12}/> : <Check size={12}/>}</span>{toast.message}</div>}</div>;
}

function Sidebar({ view, setView, onNew }) { const items = [{ key: "dashboard", label: "Dashboard", icon: LayoutDashboard }, { key: "events", label: "Events", icon: ListChecks }]; return <aside className="sidebar" style={glass}><div className="side-brand"><span><Gem size={16}/></span><div><strong>MESA LogiTech</strong><small>Participants &amp; feedback</small></div></div><div className="side-label">Menu</div>{items.map(({ key, label, icon: Icon }) => <button key={key} className={`side-item ${view === key || (key === "events" && view === "eventDetail") ? "active" : ""}`} onClick={() => setView(key)}><Icon size={16}/>{label}</button>)}<button className="new-side-event" onClick={onNew}><Plus size={15}/>New event</button></aside>; }
function Header({ eyebrow, title, sub }) { return <div className="page-header"><div className="eyebrow">{eyebrow}</div><h1>{title}</h1>{sub && <p>{sub}</p>}</div>; }
function Stat({ label, value, icon: Icon, tint = "gold" }) { return <div className="glass-card stat-card"><span className={tint}><Icon size={18}/></span><div><strong>{value}</strong><small>{label}</small></div></div>; }
function Card({ title, icon: Icon, children, className = "" }) { return <div className={`glass-card chart-card ${className}`}><div className="chart-title"><Icon size={14}/><strong>{title}</strong></div>{children}</div>; }
const chartOptions = { grid: <CartesianGrid strokeDasharray="3 3" stroke="rgba(43,45,51,.07)" vertical={false}/>, x: { tick: { fontSize: 11, fill: MUTED }, axisLine: { stroke: "rgba(43,45,51,.1)" }, tickLine: false }, y: { tick: { fontSize: 11, fill: MUTED }, axisLine: false, tickLine: false }, tooltip: { contentStyle: { borderRadius: 10, border: "1px solid rgba(43,45,51,.08)", fontSize: 12, background: "rgba(255,255,255,.95)" } } };
function Dashboard({ data, openEvent }) {
  const { events, registrations, feedback } = data;
  const terms = availableTerms(events);
  const hasUnassigned = events.some((event) => !eventTerm(event));
  const [termFilter, setTermFilter] = useState("all");
  const visibleEvents = sortEventsByTimeline(termFilter === "all" ? events : events.filter((event) => eventTerm(event) === termFilter));
  const visibleEventIds = new Set(visibleEvents.map((event) => event.id));
  const visibleRegistrations = registrations.filter((row) => visibleEventIds.has(row.eventId));
  const visibleFeedback = feedback.filter((row) => visibleEventIds.has(row.eventId));
  const total = visibleEvents.reduce((sum, event) => sum + peopleFor(event.id, visibleRegistrations, visibleFeedback).length, 0);
  const ratings = visibleFeedback.map((row) => Number(row.rating)).filter(Boolean);
  const average = ratings.length ? (ratings.reduce((a, b) => a + b, 0) / ratings.length).toFixed(2) : "—";
  const trend = visibleEvents.map((event) => ({ name: event.name, registrations: peopleFor(event.id, visibleRegistrations, visibleFeedback).length, avgRating: Number((averageFor(event.id, visibleFeedback) || 0).toFixed(2)) }));
  const years = {};
  visibleEvents.forEach((event) => peopleFor(event.id, visibleRegistrations, visibleFeedback).forEach((row) => { const year = yearOf(row.year); if (year) years[year] = (years[year] || 0) + 1; }));
  const yearData = orderedYears(years);
  const subtitle = termFilter === "all" ? "Aggregated across every event you've added" : `Aggregated for ${termFilter || "unassigned events"}`;
  return <div>
    <Header eyebrow="Overview" title="Total analysis" sub={subtitle}/>
    <label htmlFor="dashboard-term-filter" style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 18, fontSize: 13, color: MUTED }}>
      Filter by term
      <select id="dashboard-term-filter" value={termFilter} onChange={(event) => setTermFilter(event.target.value)} style={{ padding: "8px 10px", border: "1px solid rgba(43,45,51,.14)", borderRadius: 10, background: "rgba(255,255,255,.8)", color: INK, font: "inherit" }}>
        <option value="all">All terms</option>
        {terms.map((term) => <option key={term} value={term}>{term}</option>)}
        {hasUnassigned && <option value="">Unassigned</option>}
      </select>
    </label>
    <div className="stat-grid"><Stat label="Events held" value={visibleEvents.length} icon={ListChecks}/><Stat label="Total participants" value={total} icon={Users} tint="silver"/><Stat label="Overall avg. rating" value={average} icon={Star} tint="charcoal"/></div>
    {visibleEvents.length ? <>
      <div className="chart-grid dashboard-chart-grid">
        <Card title="Participants per event" icon={TrendingUp} className="wide dashboard-chart-card"><ResponsiveContainer width="100%" height={260}><BarChart data={trend}>{chartOptions.grid}<XAxis dataKey="name" {...chartOptions.x}/><YAxis allowDecimals={false} {...chartOptions.y}/><Tooltip {...chartOptions.tooltip}/><Bar dataKey="registrations" fill={GOLD} radius={[8,8,0,0]} maxBarSize={44}/></BarChart></ResponsiveContainer></Card>
        <Card title="Average rating trend" icon={Star} className="dashboard-chart-card"><ResponsiveContainer width="100%" height={260}><BarChart data={trend}>{chartOptions.grid}<XAxis dataKey="name" {...chartOptions.x}/><YAxis domain={[0,5]} {...chartOptions.y}/><Tooltip {...chartOptions.tooltip}/><Bar dataKey="avgRating" fill="#8B94A3" radius={[8,8,0,0]} maxBarSize={44}/></BarChart></ResponsiveContainer></Card>
      </div>
      <Card title={`Year of study ${termFilter === "all" ? "across all events" : "in selected term"}`} icon={GraduationCap} className="year-overview dashboard-chart-card">{yearData.length ? <ResponsiveContainer width="100%" height={220}><PieChart><Pie data={yearData} dataKey="value" nameKey="name" innerRadius={46} outerRadius={80} paddingAngle={3}>{yearData.map((entry) => <Cell key={entry.name} fill={yearColors[entry.name] || "#B0B0B0"}/>)}</Pie><Tooltip {...chartOptions.tooltip}/><Legend wrapperStyle={{ fontSize: 11 }}/></PieChart></ResponsiveContainer> : <p className="muted">Import participant data to see this.</p>}</Card>
      <div className="section-title"><span><ListChecks size={15}/></span><strong>Events</strong></div>
      <EventTable events={visibleEvents} registrations={visibleRegistrations} feedback={visibleFeedback} openEvent={openEvent}/>
    </> : events.length ? <EmptyState title="No events for this term" body="Choose another term to view its events."/> : <EmptyState title="No events yet" body="Use New event in the sidebar to add an event, then import participant and feedback data."/>}
  </div>;
}
function EventTable({ events, registrations, feedback, openEvent }) { return <div className="glass-card event-table-wrap"><table><thead><tr><th>Event</th><th>Term</th><th>Date</th><th>Participants</th><th>Avg. rating</th><th/></tr></thead><tbody>{events.map((event) => { const average = averageFor(event.id, feedback); return <tr key={event.id} onClick={() => openEvent(event.id)}><td><span className="event-dot">{event.name.charAt(0).toUpperCase()}</span>{event.name}</td><td>{eventTerm(event) || "Unassigned"}</td><td>{event.date || "—"}</td><td>{peopleFor(event.id, registrations, feedback).length}</td><td><div className="rating-bar"><i style={{ width: `${average ? average / 5 * 100 : 0}%` }}/><span>{average ? average.toFixed(2) : "—"}</span></div></td><td><ChevronRight size={15}/></td></tr>; })}</tbody></table></div>; }
function Events({ data, openEvent }) {
  const terms = availableTerms(data.events);
  const hasUnassigned = data.events.some((event) => !eventTerm(event));
  const [termFilter, setTermFilter] = useState("__all__");
  const selectedTerm = termFilter.startsWith("term:") ? termFilter.slice(5) : "";
  const filterIsValid = termFilter === "__all__" || (termFilter === "__unassigned__" ? hasUnassigned : terms.includes(selectedTerm));
  const activeFilter = filterIsValid ? termFilter : "__all__";
  const visibleEvents = sortEventsByTimeline(activeFilter === "__all__" ? data.events
    : activeFilter === "__unassigned__" ? data.events.filter((event) => !eventTerm(event))
      : data.events.filter((event) => eventTerm(event) === selectedTerm));
  const groups = groupEventsByTerm(visibleEvents);
  const subtitle = activeFilter === "__all__" ? "Grouped by academic term"
    : activeFilter === "__unassigned__" ? "Events without an academic term"
      : `Events in ${selectedTerm}`;
  return <div>
    <Header eyebrow="Manage" title="Events" sub={subtitle}/>
    <label htmlFor="events-term-filter" style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 18, fontSize: 13, color: MUTED }}>
      Filter by term
      <select id="events-term-filter" value={activeFilter} onChange={(event) => setTermFilter(event.target.value)} style={{ padding: "8px 10px", border: "1px solid rgba(43,45,51,.14)", borderRadius: 10, background: "rgba(255,255,255,.8)", color: INK, font: "inherit" }}>
        <option value="__all__">All terms</option>
        {terms.map((term) => <option key={term} value={`term:${term}`}>{term}</option>)}
        {hasUnassigned && <option value="__unassigned__">Unassigned</option>}
      </select>
    </label>
    {groups.length ? groups.map(({ term, events }) => <section key={term || "unassigned"}>
      <div className="section-title"><span><ListChecks size={15}/></span><strong>{term || "Unassigned"}</strong></div>
      <EventTable events={events} registrations={data.registrations} feedback={data.feedback} openEvent={openEvent}/>
    </section>) : <EmptyState title={data.events.length ? "No events in this term" : "No events yet"} body={data.events.length ? "Choose another term to view its events." : "There are no events to display in this project."}/>}
  </div>;
}
function EmptyState({ title, body }) { return <div className="glass-card empty-state"><span><Gem size={20}/></span><strong>{title}</strong><p>{body}</p></div>; }
function TermInput({ id, value, onChange, terms }) { const listId = `${id}-options`; return <><label htmlFor={id}>Academic term</label><input id={id} list={listId} value={value} onChange={(event) => onChange(event.target.value)} placeholder="e.g. 24/25 term"/><datalist id={listId}>{terms.map((term) => <option key={term} value={term}/>)}</datalist></>; }
function CreateEvent({ terms, onCreate, onCancel }) {
  const [name, setName] = useState("");
  const [date, setDate] = useState("");
  const [term, setTerm] = useState("");
  const [error, setError] = useState("");
  const create = () => {
    if (!name.trim()) return setError("Enter an event name.");
    if (!term.trim()) return setError("Choose or enter an academic term.");
    onCreate(name.trim(), date, term.trim());
  };
  return <div className="create-page"><Header eyebrow="Create" title="New event"/><div className="glass-card create-card">
    <label htmlFor="new-event-name">Event name</label><input id="new-event-name" value={name} onChange={(event) => { setName(event.target.value); setError(""); }} placeholder="e.g. Welcome Talk 2026"/>
    <TermInput id="new-event-term" value={term} onChange={(value) => { setTerm(value); setError(""); }} terms={terms}/>
    <label htmlFor="new-event-date">Date</label><input id="new-event-date" type="date" value={date} onChange={(event) => setDate(event.target.value)}/>
    {error && <p className="form-error">{error}</p>}
    <div className="button-row"><button style={primary} onClick={create}><Check size={15}/>Create</button><button style={secondary} onClick={onCancel}>Cancel</button></div>
  </div></div>;
}
function EventTermEditor({ event, terms, onSave }) {
  const [term, setTerm] = useState(eventTerm(event));
  const [error, setError] = useState("");
  const save = () => {
    if (!term.trim()) return setError("Choose or enter an academic term.");
    onSave(term.trim());
    setError("");
  };
  return <div className="glass-card edit-card" style={{ marginBottom: 16 }}>
    <TermInput id="edit-event-term" value={term} onChange={(value) => { setTerm(value); setError(""); }} terms={terms}/>
    {error && <p className="form-error">{error}</p>}
    <button style={primary} onClick={save}><Check size={14}/>Save term</button>
  </div>;
}
function EventDetail({ data, eventId, onBack, onImport, onDelete, onUpdate }) { const event = data.events.find((item) => item.id === eventId); const registrations = data.registrations.filter((row) => row.eventId === eventId); const feedback = data.feedback.filter((row) => row.eventId === eventId); const source = registrations.length ? registrations : feedback; const average = averageFor(eventId, feedback); const [editing, setEditing] = useState(false); const [name, setName] = useState(""); const [date, setDate] = useState(""); const [confirm, setConfirm] = useState(false); const years = {}; source.forEach((row) => { const year = yearOf(row.year); if (year) years[year] = (years[year] || 0) + 1; }); const yearData = orderedYears(years); const distribution = [1,2,3,4,5].map((rating) => ({ name: `${rating}★`, value: feedback.filter((row) => Math.round(Number(row.rating)) === rating).length })); const comments = feedback.filter((row) => String(row.comment || "").trim()); if (!event) return <p>Event not found.</p>; return <div><button className="back-button" onClick={onBack}><ArrowLeft size={14}/>Back to events</button><div className="detail-heading">{editing ? <div className="glass-card edit-card"><label>Event name</label><input value={name} onChange={(e) => setName(e.target.value)}/><label>Date</label><input type="date" value={date} onChange={(e) => setDate(e.target.value)}/><div className="button-row"><button style={primary} onClick={() => { if (name.trim()) { onUpdate(eventId, name.trim(), date); setEditing(false); } }}><Check size={14}/>Save</button><button style={secondary} onClick={() => setEditing(false)}>Cancel</button></div></div> : <div><Header eyebrow="Event" title={event.name} sub={event.date ? `Held on ${event.date}` : "Date not set"}/><button style={secondary} onClick={() => { setName(event.name); setDate(event.date || ""); setEditing(true); }}><Pencil size={13}/>Edit</button></div>}{confirm ? <div className="delete-confirm"><span>Delete this event and all its data?</span><button style={{ ...primary, background: DANGER }} onClick={() => onDelete(eventId)}>Yes, delete</button><button style={secondary} onClick={() => setConfirm(false)}>Cancel</button></div> : <button style={{ ...secondary, color: DANGER }} onClick={() => setConfirm(true)}><Trash2 size={14}/>Delete event</button>}</div><div className="stat-grid"><Stat label="Participants" value={source.length} icon={Users} tint="silver"/><Stat label="Feedback received" value={feedback.length} icon={FileSpreadsheet}/><Stat label="Response rate" value={registrations.length ? `${Math.round(feedback.length / registrations.length * 100)}%` : "—"} icon={TrendingUp} tint="charcoal"/></div><div className="import-grid"><ImportPanel title="Participants" icon={Users} count={registrations.length} fileName={event.registrationFile} onImport={(file) => onImport(eventId, "registration", file)}/><ImportPanel title="Feedback" icon={MessageSquareQuote} count={feedback.length} fileName={event.feedbackFile} onImport={(file) => onImport(eventId, "feedback", file)}/></div><div className="chart-grid detail-charts"><div className="glass-card dark-rating"><div><Star size={14}/>Average rating</div><strong>{average ? average.toFixed(2) : "—"}<small>{average ? " / 5" : ""}</small></strong><i><b style={{ width: `${average ? average / 5 * 100 : 0}%` }}/></i></div><Card title="Year of study" icon={GraduationCap}>{yearData.length ? <ResponsiveContainer width="100%" height={190}><PieChart><Pie data={yearData} dataKey="value" nameKey="name" innerRadius={38} outerRadius={68} paddingAngle={3}>{yearData.map((entry) => <Cell key={entry.name} fill={yearColors[entry.name] || "#B0B0B0"}/>)}</Pie><Tooltip {...chartOptions.tooltip}/><Legend wrapperStyle={{ fontSize: 11 }}/></PieChart></ResponsiveContainer> : <p className="muted">Import participant data to see this.</p>}</Card><Card title="Rating distribution" icon={TrendingUp}>{feedback.length ? <ResponsiveContainer width="100%" height={190}><BarChart data={distribution}>{chartOptions.grid}<XAxis dataKey="name" {...chartOptions.x}/><YAxis allowDecimals={false} {...chartOptions.y}/><Tooltip {...chartOptions.tooltip}/><Bar dataKey="value" fill={GOLD} radius={[6,6,0,0]}/></BarChart></ResponsiveContainer> : <p className="muted">Import feedback to see this.</p>}</Card></div><div className="section-title"><span><Users size={15}/></span><strong>Participants &amp; feedback</strong></div><div className="people-comments"><div className="glass-card people-list"><strong>Participants ({source.length})</strong>{source.length ? source.map((row, index) => <div key={row.id} className={`person ${index % 2 ? "shaded" : ""}`}><span>{row.name || row.matric || "—"}</span>{row.name && row.matric && row.name !== row.matric && <b>{row.matric}</b>}</div>) : <p className="muted">No participants imported yet.</p>}</div><div className="comments"><p className="muted">{comments.length} comment{comments.length === 1 ? "" : "s"} from the feedback file</p>{comments.length ? comments.map((row) => <div className="comment-card" key={row.id}><q>{row.comment}</q><small>{row.name}{row.year ? ` · ${row.year}` : ""}{row.rating ? ` · rated ${row.rating}★` : ""}</small></div>) : <div className="glass-card no-comments">No improvement comments in the feedback file yet.</div>}</div></div></div>; }
function ImportPanel({ title, icon: Icon, count, fileName, onImport }) { const ref = useRef(); return <div className="glass-card import-panel"><div className="import-panel-heading"><span><Icon size={14}/><strong>{title}</strong></span><small>{count} on file</small></div>{fileName && <p className="file-name"><FileSpreadsheet size={14}/>{fileName}</p>}<input ref={ref} type="file" accept=".csv,.xlsx,.xls" hidden onChange={(e) => { if (e.target.files[0]) onImport(e.target.files[0]); e.target.value = ""; }}/><button className="upload-zone" onClick={() => ref.current.click()}><Upload size={18}/><strong>{fileName ? "Replace file" : "Drop a file or click to upload"}</strong><small>.csv or .xlsx export</small></button></div>; }
function MappingModal({ draft, onCancel, onConfirm }) { const fields = [{ id: "name", label: "Name", required: draft.type !== "feedback" }, { id: "matric", label: "Matric number" }, { id: "email", label: "Siswamail" }, { id: "year", label: "Year of study" }, ...(draft.type === "feedback" ? [{ id: "rating", label: "Rating", required: true }, { id: "comment", label: "Improvement" }] : [])]; const [mapping, setMapping] = useState(draft.mapping); return <div className="modal-backdrop"><div className="mapping-modal"><div className="mapping-header"><div><strong>{draft.type === "feedback" ? "Feedback" : "Participants"}</strong><p>{draft.rows.length} rows found in <b>{draft.fileName}</b>. Match its columns to each field.</p></div><button style={secondary} onClick={onCancel}>Cancel</button></div><div className="mapping-fields">{fields.map((field) => <label key={field.id}><span>{field.label} {field.required && <b>*</b>}</span><select value={mapping[field.id] || ""} onChange={(e) => setMapping({ ...mapping, [field.id]: e.target.value })}><option value="">— not mapped —</option>{draft.headers.map((header) => <option key={header} value={header}>{header}</option>)}</select></label>)}</div><div className="mapping-actions"><button style={primary} onClick={() => onConfirm(mapping)}><Check size={14}/>Import {draft.rows.length}</button></div></div></div>; }
 

