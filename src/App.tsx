import React, { useEffect, useMemo, useState } from "react";
import {
  LogIn, LogOut, Car, Settings as SettingsIcon, ClipboardList, LayoutDashboard,
  Wrench, User, Search, PlusCircle, Filter, UploadCloud, DownloadCloud,
  ChevronRight, ChevronDown, Trash2, Clock, CheckCircle2, BarChart3
} from "lucide-react";

/**
 * Used Car Lot Reconditioning App — COMPLETE & FIXED
 * -----------------------------------------------------------
 * Implements:
 *  - Inventory Intake Screen
 *  - Vehicle Page (per-section status/tags/notes)
 *  - Dashboard (filters, search, metrics)
 *  - Assignments (sort by time open)
 *  - Settings (role-aware)
 *  - Google Sheets integration skeleton (GIS + gapi)
 *
 * Notes:
 *  - This file is TSX but uses mostly `any` to keep it drop-in friendly.
 *  - LocalStorage persistence for users & vehicles.
 *  - Roles: Admin, Manager, Tech (Tech only sees/edits assigned vehicles).
 */

// ----------------------------- Types ------------------------------
const ROLES = {
  ADMIN: "Admin",
  MANAGER: "Manager",
  TECH: "Tech",
} as const;

type Role = typeof ROLES[keyof typeof ROLES];

const SECTION_KEYS = [
  { key: "mech", label: "Mech/Service" },
  { key: "body", label: "Body" },
  { key: "windshield", label: "Windshield" },
  { key: "detail", label: "Detail" },
  { key: "tires", label: "Tires" },
  { key: "other", label: "Other" },
] as const;

type SectionKey = typeof SECTION_KEYS[number]["key"];

const STATUS = {
  PENDING: "Pending",
  IN_PROGRESS: "In Progress",
  DONE: "Done",
} as const;

type Status = typeof STATUS[keyof typeof STATUS];

const QUICK_TABS: Record<SectionKey, string[]> = {
  mech: ["Oil", "Brakes", "Alignment", "Battery", "AC"],
  body: ["Dent", "Scratch", "Paint", "Panel"],
  windshield: ["Chip", "Crack", "Replace"],
  detail: ["Interior", "Exterior", "Engine Bay", "Odor"],
  tires: ["Replace", "Rotate", "Balance", "TPMS"],
  other: [],
};

// -------------------------- Utilities ----------------------------
const key = (k: string) => `uclr_${k}`;
const nowISO = () => new Date().toISOString();
const daysBetween = (start: string, end: string) => {
  const s = new Date(start).getTime();
  const e = new Date(end).getTime();
  return Math.max(0, Math.round((e - s) / (1000 * 60 * 60 * 24)));
};

function saveLS(name: string, value: unknown) {
  localStorage.setItem(key(name), JSON.stringify(value));
}
function loadLS<T>(name: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key(name));
    if (!raw) return fallback;
    const v = JSON.parse(raw);
    return (v ?? fallback) as T;
  } catch {
    return fallback;
  }
}

// ----------------------- Google Sheets (GIS + gapi skeleton) -----------------------
const GOOGLE = {
  API_KEY: "<YOUR_GOOGLE_API_KEY>",
  CLIENT_ID: "<YOUR_OAUTH_CLIENT_ID>.apps.googleusercontent.com",
  DISCOVERY_DOCS: ["https://sheets.googleapis.com/$discovery/rest?version=v4"],
  SCOPES: "https://www.googleapis.com/auth/spreadsheets",
  SPREADSHEET_ID: "<YOUR_SPREADSHEET_ID>",
};

function loadScript(id: string, src: string) {
  return new Promise((resolve) => {
    if (document.getElementById(id)) return resolve(true);
    const s = document.createElement("script");
    s.id = id; s.src = src; s.async = true; s.onload = () => resolve(true);
    document.head.appendChild(s);
  });
}

const sheets = {
  isAuthed: false,
  token: null as string | null,
  tokenClient: null as any,
  async init(){
    await loadScript("gapi_script", "https://apis.google.com/js/api.js");
    await loadScript("gis_script", "https://accounts.google.com/gsi/client");
    // @ts-ignore
    await new Promise((r)=> window.gapi.load("client", r));
    // @ts-ignore
    await window.gapi.client.init({ apiKey: GOOGLE.API_KEY, discoveryDocs: GOOGLE.DISCOVERY_DOCS });
    // @ts-ignore
    this.tokenClient = window.google.accounts.oauth2.initTokenClient({
      client_id: GOOGLE.CLIENT_ID,
      scope: GOOGLE.SCOPES,
      callback: (resp: any)=>{
        if(resp && resp.access_token){
          // @ts-ignore
          window.gapi.client.setToken({ access_token: resp.access_token });
          this.token = resp.access_token;
          this.isAuthed = true;
        }
      }
    });
    return true;
  },
  async signIn(){
    if (this.token) { this.isAuthed = true; return true; }
    this.tokenClient.requestAccessToken({ prompt: "consent" });
    return true;
  },
  async signOut(){
    try {
      if (this.token) {
        // @ts-ignore
        window.google.accounts.oauth2.revoke(this.token, ()=>{});
      }
    } finally {
      // @ts-ignore
      window.gapi.client.setToken(null);
      this.token = null;
      this.isAuthed = false;
    }
    return true;
  },
  async exportVehicles(vehicles: any[]){
    const header = ["id","stock","year","make","model","color","intakeDate","intakeBy","assignedTo","statusSummary"];
    const rows = vehicles.map(v => [v.id, v.stock, v.year, v.make, v.model, v.color, v.intakeDate, v.intakeBy, v.assignedTo || "", vehicleStatus(v).label]);
    // @ts-ignore
    return window.gapi.client.sheets.spreadsheets.values.update({
      spreadsheetId: GOOGLE.SPREADSHEET_ID,
      range: "Vehicles!A1",
      valueInputOption: "RAW",
      resource: { values: [header, ...rows] },
    });
  },
  async importVehicles(){
    // @ts-ignore
    const res = await window.gapi.client.sheets.spreadsheets.values.get({
      spreadsheetId: GOOGLE.SPREADSHEET_ID,
      range: "Vehicles!A2:J",
    });
    const rows: any[][] = res.result.values || [];
    const toSections = () => Object.fromEntries(SECTION_KEYS.map(({key})=> [key,{ status: STATUS.PENDING, tags: [], notes: "" }]));
    return rows.map(r => ({
      id: r[0], stock: r[1], year: Number(r[2]), make: r[3], model: r[4], color: r[5],
      intakeDate: r[6], intakeBy: r[7], assignedTo: r[8] || null, sections: toSections(), events: []
    }));
  }
};

// --------------------------- Seed Data ---------------------------
const seedUsers = [
  { id: "u1", name: "Alex Admin", role: ROLES.ADMIN, email: "admin@example.com" },
  { id: "u2", name: "Mia Manager", role: ROLES.MANAGER, email: "manager@example.com" },
  { id: "u3", name: "Tom Tech", role: ROLES.TECH, email: "tech1@example.com" },
  { id: "u4", name: "Tia Tech", role: ROLES.TECH, email: "tech2@example.com" },
];

const seedVehicles = [
  {
    id: "v1",
    stock: "A123",
    year: 2018,
    make: "Toyota",
    model: "Camry",
    color: "Blue",
    intakeDate: new Date(Date.now() - 1000 * 60 * 60 * 24 * 6).toISOString(),
    intakeBy: "Mia Manager",
    assignedTo: "u3",
    sections: {
      mech: { status: STATUS.IN_PROGRESS, tags: ["Brakes"], notes: "Rotors noisy" },
      body: { status: STATUS.PENDING, tags: [], notes: "" },
      windshield: { status: STATUS.DONE, tags: ["Chip"], notes: "Filled" },
      detail: { status: STATUS.PENDING, tags: [], notes: "" },
      tires: { status: STATUS.PENDING, tags: [], notes: "" },
      other: { status: STATUS.PENDING, tags: [], notes: "Check key fob" },
    },
    events: [],
  },
  {
    id: "v2",
    stock: "B456",
    year: 2020,
    make: "Ford",
    model: "F-150",
    color: "Black",
    intakeDate: new Date(Date.now() - 1000 * 60 * 60 * 24 * 2).toISOString(),
    intakeBy: "Alex Admin",
    assignedTo: "u4",
    sections: {
      mech: { status: STATUS.PENDING, tags: [], notes: "Recall check" },
      body: { status: STATUS.PENDING, tags: [], notes: "" },
      windshield: { status: STATUS.PENDING, tags: [], notes: "" },
      detail: { status: STATUS.IN_PROGRESS, tags: ["Interior"], notes: "Shampoo" },
      tires: { status: STATUS.DONE, tags: ["Rotate"], notes: "" },
      other: { status: STATUS.PENDING, tags: [], notes: "Bed liner scuff" },
    },
    events: [],
  },
];

// ----------------------- Permission Helpers ----------------------
const can = {
  viewAll: (user: any) => [ROLES.ADMIN, ROLES.MANAGER].includes(user?.role),
  manageUsers: (user: any) => [ROLES.ADMIN, ROLES.MANAGER].includes(user?.role),
  editRoles: (actor: any, target: any) => {
    if (actor?.role === ROLES.ADMIN) return true; // Admin can edit all
    if (actor?.role === ROLES.MANAGER) {
      // Manager cannot change Admin permissions
      return target?.role !== ROLES.ADMIN;
    }
    return false;
  },
  editVehicle: (user: any, vehicle: any) => {
    if (!user || !vehicle) return false;
    if (can.viewAll(user)) return true;
    return user.role === ROLES.TECH && vehicle.assignedTo === user.id;
  },
  assignVehicles: (user: any) => [ROLES.ADMIN, ROLES.MANAGER].includes(user?.role),
  deleteAssignment: (user: any) => [ROLES.ADMIN, ROLES.MANAGER].includes(user?.role),
};

// ----------------------------- UI Primitives -------------------------------
const NavButton = ({ icon: Icon, label, active, onClick }: any) => (
  <button
    onClick={onClick}
    className={`flex items-center gap-2 px-3 py-2 rounded-xl transition ${
      active ? "bg-zinc-900 text-white shadow" : "hover:bg-zinc-100"
    }`}
  >
    <Icon className="w-4 h-4" />
    <span className="text-sm font-medium">{label}</span>
  </button>
);

const Card = ({ children, className = "" }: any) => (
  <div className={`bg-white rounded-2xl shadow-sm border border-zinc-200 ${className}`}>{children}</div>
);

const SectionHeader = ({ title, icon: Icon, actions }: any) => (
  <div className="flex items-center justify-between p-4 border-b border-zinc-200">
    <div className="flex items-center gap-2">
      {Icon && <Icon className="w-5 h-5" />}
      <h3 className="font-semibold">{title}</h3>
    </div>
    <div className="flex items-center gap-2">{actions}</div>
  </div>
);

// ----------------------------- App Root -------------------------------
function UsedCarRecondApp() {
  const [currentUser, setCurrentUser] = useState<any>(null);
  const [tab, setTab] = useState("dashboard");
  const [users, setUsers] = useState<any[]>(loadLS("users", seedUsers));
  const [vehicles, setVehicles] = useState<any[]>(loadLS("vehicles", seedVehicles));
  const [query, setQuery] = useState("");
  const [filters, setFilters] = useState({ status: "All" });
  const [report, setReport] = useState({ type: "Throughput", days: 30 });
  const [expandedVehicleId, setExpandedVehicleId] = useState<string | null>(null);

  useEffect(() => saveLS("users", users), [users]);
  useEffect(() => saveLS("vehicles", vehicles), [vehicles]);

  const userIndex = useMemo(() => Object.fromEntries(users.map((u) => [u.id, u])), [users]);

  // ------------------- Dashboard Metrics -------------------
  const dashboardData = useMemo(() => {
    const total = vehicles.length;
    const done = vehicles.filter((v) => isVehicleDone(v)).length;
    const inProgress = vehicles.filter((v) => !isVehicleDone(v)).length;

    // Avg recon time for DONE
    const durations = vehicles
      .filter(isVehicleDone)
      .map((v) => daysBetween(v.intakeDate, completedAt(v) ?? nowISO()));
    const avgDays = durations.length
      ? (durations.reduce((a, b) => a + b, 0) / durations.length).toFixed(1)
      : 0;

    return { total, done, inProgress, avgDays };
  }, [vehicles]);

  // ------------------------ Filtering/Search ---------------------------
  const filteredVehicles = useMemo(() => {
    let data = vehicles;
    if (query.trim()) {
      const q = query.toLowerCase();
      data = data.filter((v) =>
        `${v.stock} ${v.year} ${v.make} ${v.model} ${v.color}`.toLowerCase().includes(q)
      );
    }
    if (filters.status !== "All") {
      data = data.filter((v) => (filters.status === "Done" ? isVehicleDone(v) : !isVehicleDone(v)));
    }
    if (currentUser?.role === ROLES.TECH) {
      data = data.filter((v) => v.assignedTo === currentUser.id);
    }
    return data;
  }, [vehicles, query, filters, currentUser]);

  // ----------------------------- Handlers ------------------------------
  function addVehicle(intake: any) {
    const id = crypto.randomUUID();
    const sections: Record<SectionKey, { status: Status; tags: string[]; notes: string }> =
      Object.fromEntries(SECTION_KEYS.map(({ key }) => [key, { status: STATUS.PENDING, tags: [], notes: "" }])) as any;
    const v = { id, assignedTo: null, sections, events: [], ...intake };
    setVehicles((prev) => [v, ...prev]);
    setTab("assignments");
  }

  function updateVehicle(id: string, patch: any) {
    setVehicles((prev) => prev.map((v) => (v.id === id ? { ...v, ...patch } : v)));
  }

  function assignVehicle(id: string, userId: string | null) {
    setVehicles((prev) => prev.map((v) => (v.id === id ? { ...v, assignedTo: userId } : v)));
  }

  function deleteAssignment(id: string) {
    setVehicles((prev) => prev.map((v) => (v.id === id ? { ...v, assignedTo: null } : v)));
  }

  function upsertUser(u: any) {
    setUsers((prev) => {
      const idx = prev.findIndex((x) => x.id === u.id);
      if (idx === -1) return [u, ...prev];
      const copy = [...prev];
      copy[idx] = u;
      return copy;
    });
  }

  function removeUser(id: string) {
    setUsers((prev) => prev.filter((u) => u.id !== id));
  }

  function handleSheetsExport() { sheets.exportVehicles(vehicles); }
  function handleSheetsImport() { (async () => { const imported = await sheets.importVehicles(); if (imported?.length) setVehicles(imported); })(); }

  // ----------------------------- Rendering -----------------------------
  if (!currentUser) return <Login users={users} onSelect={setCurrentUser} onImpersonate={setCurrentUser} />;

  return (
    <div className="min-h-screen bg-zinc-50 text-zinc-900">
      {/* Top Bar */}
      <header className="sticky top-0 z-20 bg-white border-b border-zinc-200">
        <div className="max-w-7xl mx-auto px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <Car className="w-6 h-6" />
            <div>
              <h1 className="font-semibold leading-tight">Used Lot Reconditioning</h1>
              <div className="text-xs text-zinc-500">Signed in as {currentUser.name} · {currentUser.role}</div>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button onClick={() => setTab("dashboard")} title="Dashboard" className="hidden md:block"><LayoutDashboard className="w-5 h-5" /></button>
            <button onClick={() => setTab("intake")} title="Intake" className="hidden md:block"><PlusCircle className="w-5 h-5" /></button>
            <button onClick={() => setTab("assignments")} title="Assignments" className="hidden md:block"><ClipboardList className="w-5 h-5" /></button>
            <button onClick={() => setTab("settings")} title="Settings" className="hidden md:block"><SettingsIcon className="w-5 h-5" /></button>
            <button onClick={() => setCurrentUser(null)} className="ml-2 inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-zinc-300 hover:bg-zinc-100 text-sm"><LogOut className="w-4 h-4" /> Log out</button>
          </div>
        </div>
      </header>

      {/* Main */}
      <main className="max-w-7xl mx-auto px-4 py-6">
        {/* Top-level nav buttons */}
        <div className="flex gap-2 mb-4 overflow-x-auto">
          <NavButton icon={LayoutDashboard} label="Dashboard" active={tab === "dashboard"} onClick={() => setTab("dashboard")} />
          <NavButton icon={PlusCircle} label="Intake" active={tab === "intake"} onClick={() => setTab("intake")} />
          <NavButton icon={ClipboardList} label="Assignments" active={tab === "assignments"} onClick={() => setTab("assignments")} />
          <NavButton icon={SettingsIcon} label="Settings" active={tab === "settings"} onClick={() => setTab("settings")} />
        </div>

        {tab === "dashboard" && (
          <Dashboard
            vehicles={filteredVehicles}
            users={users}
            userIndex={userIndex}
            currentUser={currentUser}
            data={dashboardData}
            query={query}
            onQuery={setQuery}
            filters={filters}
            onFilters={setFilters}
            report={report}
            onReport={setReport}
            onOpenVehicle={setExpandedVehicleId}
          />
        )}

        {tab === "intake" && (
          <IntakeScreen onSubmit={addVehicle} currentUser={currentUser} />
        )}

        {tab === "assignments" && (
          <Assignments
            vehicles={vehicles}
            users={users}
            currentUser={currentUser}
            onAssign={assignVehicle}
            onUnassign={deleteAssignment}
            onOpenVehicle={setExpandedVehicleId}
          />
        )}

        {tab === "settings" && (
          <Settings
            users={users}
            me={currentUser}
            onUpsertUser={upsertUser}
            onRemoveUser={removeUser}
            onExport={handleSheetsExport}
            onImport={handleSheetsImport}
          />
        )}
      </main>

      {/* Vehicle Drawer */}
      {expandedVehicleId && (
        <VehicleDrawer
          vehicle={vehicles.find((v) => v.id === expandedVehicleId)!}
          onClose={() => setExpandedVehicleId(null)}
          onChange={updateVehicle}
          currentUser={currentUser}
          users={users}
        />
      )}
    </div>
  );
}

// --------------------------- Subviews ----------------------------
function Login({ users, onSelect, onImpersonate }: any) {
  const [open, setOpen] = useState(false);
  const [email, setEmail] = useState("");
  const [name, setName] = useState("");
  const [role, setRole] = useState<Role>(ROLES.TECH);

  return (
    <div className="min-h-screen grid place-items-center bg-gradient-to-br from-zinc-50 to-zinc-100">
      <Card className="w-[520px] max-w-[92vw]">
        <SectionHeader title="Sign in" icon={LogIn} />
        <div className="p-4 grid gap-3">
          <div className="text-sm text-zinc-600">Quick sign-in as a demo user:</div>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
            {users.map((u: any) => (
              <button key={u.id} onClick={() => onSelect(u)} className="p-3 rounded-xl border hover:bg-zinc-50 flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <User className="w-4 h-4" />
                  <div className="text-left">
                    <div className="text-sm font-medium">{u.name}</div>
                    <div className="text-xs text-zinc-500">{u.role}</div>
                  </div>
                </div>
                <ChevronRight className="w-4 h-4" />
              </button>
            ))}
          </div>

          <button onClick={() => setOpen(!open)} className="text-sm underline mt-2">Or create a new account</button>
          {open && (
            <div className="grid gap-2 mt-2">
              <input value={name} onChange={(e) => setName(e.target.value)} placeholder="Full name" className="px-3 py-2 rounded-xl border" />
              <input value={email} onChange={(e) => setEmail(e.target.value)} placeholder="Email" className="px-3 py-2 rounded-xl border" />
              <select value={role} onChange={(e) => setRole(e.target.value as Role)} className="px-3 py-2 rounded-xl border">
                {Object.values(ROLES).map((r) => (
                  <option key={r} value={r}>{r}</option>
                ))}
              </select>
              <button
                onClick={() => onImpersonate({ id: crypto.randomUUID(), name, email, role })}
                className="mt-1 inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-zinc-900 text-white"
              >
                <LogIn className="w-4 h-4" /> Continue
              </button>
            </div>
          )}
        </div>
      </Card>
    </div>
  );
}

function IntakeScreen({ onSubmit, currentUser }: any) {
  const [form, setForm] = useState({
    stock: "",
    year: "",
    make: "",
    model: "",
    color: "",
    intakeDate: new Date().toISOString(),
    intakeBy: currentUser?.name || "",
  });

  function handleChange(e: React.ChangeEvent<HTMLInputElement>) {
    const { name, value } = e.target as any;
    setForm((f) => ({ ...f, [name]: value }));
  }

  function handleSubmit(e: React.FormEvent) {
    e.preventDefault();
    // Basic validation
    if (!form.stock || !form.year || !form.make || !form.model) return;
    onSubmit(form);
    setForm({ stock: "", year: "", make: "", model: "", color: "", intakeDate: new Date().toISOString(), intakeBy: currentUser?.name || "" });
  }

  return (
    <div className="grid gap-4">
      <Card>
        <SectionHeader title="Inventory Intake" icon={PlusCircle} />
        <form onSubmit={handleSubmit} className="p-4 grid grid-cols-1 md:grid-cols-3 gap-3">
          <Input name="stock" value={form.stock} onChange={handleChange} label="Stock #" required />
          <Input name="year" value={form.year} onChange={handleChange} label="Year" type="number" required />
          <Input name="make" value={form.make} onChange={handleChange} label="Make" required />
          <Input name="model" value={form.model} onChange={handleChange} label="Model" required />
          <Input name="color" value={form.color} onChange={handleChange} label="Color" />
          <Input name="intakeDate" value={(form.intakeDate || "").slice(0, 10)} onChange={(e:any)=> setForm((f)=> ({...f, intakeDate: new Date(e.target.value).toISOString()}))} label="Date" type="date" />
          <Input name="intakeBy" value={form.intakeBy} onChange={handleChange} label="Checked in by" />

          <div className="md:col-span-3 flex items-center gap-2 mt-2">
            <button type="submit" className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-zinc-900 text-white">
              <PlusCircle className="w-4 h-4" /> Add Vehicle
            </button>
          </div>
        </form>
      </Card>
    </div>
  );
}
function Dashboard({ vehicles, users, userIndex, currentUser, data, query, onQuery, filters, onFilters, report, onReport, onOpenVehicle }: any) {
  const visible = currentUser.role === ROLES.TECH ? vehicles.filter((v: any) => v.assignedTo === currentUser.id) : vehicles;

  return (
    <div className="grid gap-4">
      <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
        <Stat title="Total" value={data.total} icon={Car} />
        <Stat title="In Progress" value={data.inProgress} icon={Clock} />
        <Stat title="Done" value={data.done} icon={CheckCircle2} />
        <Stat title={`Avg Days (Done)`} value={data.avgDays} icon={BarChart3} />
      </div>

      {/* Per-user dashboard / technician KPIs */}
      <MyPerformance vehicles={visible} users={users} currentUser={currentUser} />

      <Card>
        <SectionHeader
          title="Vehicles"
          icon={LayoutDashboard}
          actions={
            <div className="flex items-center gap-2">
              <div className="relative">
                <Search className="w-4 h-4 absolute left-2 top-2.5 text-zinc-400" />
                <input value={query} onChange={(e)=> onQuery(e.target.value)} placeholder="Search stock #, make, model, color" className="pl-8 pr-3 py-2 rounded-xl border w-64" />
              </div>
              <div className="flex items-center gap-2">
                <Filter className="w-4 h-4" />
                <select value={filters.status} onChange={(e) => onFilters((f:any)=> ({...f, status: (e.target as any).value}))} className="px-3 py-2 rounded-xl border">
                  <option>All</option>
                  <option>In Progress</option>
                  <option>Done</option>
                </select>
              </div>
              <div className="hidden md:flex items-center gap-2">
                <BarChart3 className="w-4 h-4" />
                <select value={report.type} onChange={(e)=> onReport((r:any)=> ({...r, type: (e.target as any).value}))} className="px-3 py-2 rounded-xl border">
                  <option>Throughput</option>
                  <option>Average Days</option>
                </select>
                <input type="number" min={7} max={180} value={report.days} onChange={(e)=> onReport((r:any)=> ({...r, days: Number((e.target as any).value)}))} className="w-24 px-3 py-2 rounded-xl border" />
                <span className="text-sm text-zinc-600">days</span>
              </div>
            </div>
          }
        />
        <div className="p-2 grid grid-cols-1">
          {visible.map((v: any) => (
            <VehicleRow key={v.id} v={v} userIndex={userIndex} onOpen={() => onOpenVehicle(v.id)} />
          ))}
          {!visible.length && <div className="p-6 text-sm text-zinc-500">No vehicles match your filters.</div>}
        </div>
      </Card>
    </div>
  );
}

function VehicleRow({ v, userIndex, onOpen }: any) {
  const status = vehicleStatus(v);
  const openDays = daysBetween(v.intakeDate, nowISO());
  return (
    <div className="flex items-center justify-between p-3 border-b last:border-b-0">
      <div className="flex items-center gap-4">
        <div className="w-20 text-sm font-mono">{v.stock}</div>
        <div className="text-sm">{v.year} {v.make} {v.model} · <span className="text-zinc-500">{v.color}</span></div>
        <div className="text-xs text-zinc-500">Open {openDays}d</div>
      </div>
      <div className="flex items-center gap-3">
        <Badge color={status.color}>{status.label}</Badge>
        <div className="text-xs text-zinc-500">Assigned: {v.assignedTo ? userIndex[v.assignedTo]?.name : "—"}</div>
        <button onClick={onOpen} className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border hover:bg-zinc-50 text-sm">Open</button>
      </div>
    </div>
  );
}

function Assignments({ vehicles, users, currentUser, onAssign, onUnassign, onOpenVehicle }: any) {
  const [sort, setSort] = useState("Time open (desc)");
  const techs = users.filter((u: any) => u.role === ROLES.TECH);

  let openVehicles = vehicles.filter((v: any) => !isVehicleDone(v));
  if (currentUser.role === ROLES.TECH) {
    openVehicles = openVehicles.filter((v: any) => v.assignedTo === currentUser.id);
  }

  const sorted = [...openVehicles].sort((a: any, b: any) => {
    const da = daysBetween(a.intakeDate, nowISO());
    const db = daysBetween(b.intakeDate, nowISO());
    if (sort.includes("desc")) return db - da; else return da - db;
  });

  return (
    <div className="grid gap-4">
      <Card>
        <SectionHeader
          title="Assignments"
          icon={ClipboardList}
          actions={
            <div className="flex items-center gap-2">
              <span className="text-sm text-zinc-600">Sort</span>
              <select value={sort} onChange={(e)=> setSort((e.target as any).value)} className="px-3 py-2 rounded-xl border">
                <option>Time open (desc)</option>
                <option>Time open (asc)</option>
              </select>
            </div>
          }
        />
        <div className="p-2">
          {sorted.map((v: any) => (
            <div key={v.id} className="flex items-center justify-between p-3 border-b last:border-b-0">
              <div className="flex items-center gap-4">
                <div className="w-20 text-sm font-mono">{v.stock}</div>
                <div className="text-sm">{v.year} {v.make} {v.model}</div>
                <div className="text-xs text-zinc-500">Open {daysBetween(v.intakeDate, nowISO())}d</div>
              </div>
              <div className="flex items-center gap-2">
                <AssignPicker
                  value={v.assignedTo}
                  options={techs}
                  onChange={(uid: string) => can.assignVehicles(currentUser) ? onAssign(v.id, uid) : null}
                />
                <button
                  onClick={() => can.deleteAssignment(currentUser) ? onUnassign(v.id) : null}
                  disabled={!can.deleteAssignment(currentUser) || currentUser.role === ROLES.TECH}
                  className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border hover:bg-zinc-50 text-sm disabled:opacity-50"
                  title={currentUser.role === ROLES.TECH ? "Techs cannot remove assignments" : "Remove assignment"}
                >
                  <Trash2 className="w-4 h-4" />
                </button>
                <button onClick={() => onOpenVehicle(v.id)} className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border hover:bg-zinc-50 text-sm">Open</button>
              </div>
            </div>
          ))}
          {!sorted.length && <div className="p-6 text-sm text-zinc-500">No open vehicles.</div>}
        </div>
      </Card>
    </div>
  );
}

function VehicleDrawer({ vehicle, onClose, onChange, currentUser, users }: any) {
  const [open, setOpen] = useState({ mech: true, body: false, windshield: false, detail: false, tires: false, other: false });
  const canEdit = can.editVehicle(currentUser, vehicle);

  function setSection(key: SectionKey, patch: Partial<{ status: Status; tags: string[]; notes: string }>) {
    const prev = vehicle.sections[key];
    const next = { ...prev, ...patch };
    const updates = { sections: { ...vehicle.sections, [key]: next } };
    // Event logging for reporting (status transitions, notes updates)
    const events = vehicle.events ? [...vehicle.events] : [];
    if ((patch as any).status && (patch as any).status !== prev.status) {
      events.push({
        ts: nowISO(),
        userId: currentUser?.id || null,
        type: "status_change",
        section: key,
        from: prev.status,
        to: (patch as any).status,
      });
    }
    if (typeof (patch as any).notes === "string" && (patch as any).notes !== prev.notes) {
      events.push({ ts: nowISO(), userId: currentUser?.id || null, type: "notes_update", section: key });
    }
    onChange(vehicle.id, { ...updates, events });
  }

  const assignedUser = users.find((u: any) => u.id === vehicle.assignedTo);
  const overall = vehicleStatus(vehicle);

  return (
    <div className="fixed inset-0 z-30 bg-black/30 flex">
      <div className="ml-auto w-full max-w-3xl bg-white rounded-l-2xl shadow-xl flex flex-col">
        <div className="p-4 border-b flex items-center justify-between">
          <div>
            <div className="text-sm text-zinc-500">Stock {vehicle.stock}</div>
            <div className="font-semibold">{vehicle.year} {vehicle.make} {vehicle.model} · <span className="text-zinc-500">{vehicle.color}</span></div>
          </div>
          <div className="flex items-center gap-2">
            <Badge color={overall.color}>{overall.label}</Badge>
            <button onClick={onClose} className="px-3 py-1.5 rounded-xl border hover:bg-zinc-50 text-sm">Close</button>
          </div>
        </div>

        <div className="p-4 grid gap-3 overflow-y-auto">
          <Card>
            <SectionHeader title="Assignment" icon={User} />
            <div className="p-4 flex items-center justify-between">
              <div className="text-sm">Assigned to: <span className="font-medium">{assignedUser ? assignedUser.name : "—"}</span></div>
              <div>
                <AssignPicker
                  value={vehicle.assignedTo}
                  options={users.filter((u: any) => u.role === ROLES.TECH)}
                  onChange={(uid: string) => can.assignVehicles(currentUser) ? onChange(vehicle.id, { assignedTo: uid }) : null}
                />
              </div>
            </div>
          </Card>

          {SECTION_KEYS.map(({ key, label }) => (
            <Card key={key}>
              <div className="flex items-center justify-between p-4 border-b">
                <div className="flex items-center gap-2">
                  <Wrench className="w-4 h-4" />
                  <h3 className="font-semibold">{label}</h3>
                  <Badge color={statusColor(vehicle.sections[key].status)}>{vehicle.sections[key].status}</Badge>
                </div>
                <button onClick={() => setOpen((o) => ({ ...o, [key]: !o[key as keyof typeof o] }))} className="p-1 rounded-lg hover:bg-zinc-100">
                  {open[key as keyof typeof open] ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
                </button>
              </div>
              {open[key as keyof typeof open] && (
                <div className="p-4 grid gap-3">
                  {QUICK_TABS[key]?.length ? (
                    <div className="flex flex-wrap gap-2">
                      {QUICK_TABS[key].map((t) => (
                        <button
                          key={t}
                          disabled={!canEdit}
                          onClick={() => setSection(key, { tags: Array.from(new Set([...(vehicle.sections[key].tags || []), t])) as any })}
                          className="px-3 py-1.5 rounded-xl border text-sm hover:bg-zinc-50 disabled:opacity-50"
                        >
                          + {t}
                        </button>
                      ))}
                    </div>
                  ) : (
                    <div className="text-xs text-zinc-500">No quick tabs for this section.</div>
                  )}

                  <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
                    <div className="md:col-span-2">
                      <label className="text-xs text-zinc-500">Notes</label>
                      <textarea
                        disabled={!canEdit}
                        value={vehicle.sections[key].notes}
                        onChange={(e)=> setSection(key, { notes: (e.target as any).value })}
                        rows={3}
                        className="w-full px-3 py-2 rounded-xl border disabled:opacity-50"
                        placeholder="Add details..."
                      />
                    </div>
                    <div>
                      <label className="text-xs text-zinc-500">Status</label>
                      <select
                        disabled={!canEdit}
                        value={vehicle.sections[key].status}
                        onChange={(e)=> setSection(key, { status: (e.target as any).value as Status })}
                        className="w-full px-3 py-2 rounded-xl border disabled:opacity-50"
                      >
                        {Object.values(STATUS).map((s) => <option key={s}>{s}</option>)}
                      </select>
                    </div>
                  </div>

                  {!!(vehicle.sections[key].tags?.length) && (
                    <div className="flex items-center gap-2 flex-wrap">
                      {vehicle.sections[key].tags.map((tag: string) => (
                        <Badge key={tag}>{tag}</Badge>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </Card>
          ))}
        </div>
      </div>
    </div>
  );
}

function Settings({ users, me, onUpsertUser, onRemoveUser, onExport, onImport }: any) {
  const [gAuthed, setGAuthed] = useState(sheets.isAuthed);
  const [open, setOpen] = useState(false);

  function handleRoleChange(u: any, role: Role) {
    if (!can.editRoles(me, u)) return;
    onUpsertUser({ ...u, role });
  }

  return (
    <div className="grid gap-4">
      <Card>
        <SectionHeader title="Google Sheets" icon={UploadCloud} />
        <div className="p-4 flex flex-wrap items-center gap-2">
          <button
            onClick={async ()=> { await sheets.init(); await sheets.signIn(); setGAuthed(true); }}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-xl border hover:bg-zinc-50"
          >
            <LogIn className="w-4 h-4" /> {gAuthed ? "Re-auth" : "Connect"}
          </button>
          <button onClick={async ()=> { await sheets.signOut(); setGAuthed(false); }} className="inline-flex items-center gap-2 px-4 py-2 rounded-xl border hover:bg-zinc-50">
            <LogOut className="w-4 h-4" /> Disconnect
          </button>
          <button onClick={onExport} className="inline-flex items-center gap-2 px-4 py-2 rounded-xl border hover:bg-zinc-50">
            <UploadCloud className="w-4 h-4" /> Export Vehicles
          </button>
          <button onClick={onImport} className="inline-flex items-center gap-2 px-4 py-2 rounded-xl border hover:bg-zinc-50">
            <DownloadCloud className="w-4 h-4" /> Import Vehicles
          </button>
        </div>
      </Card>

      <Card>
        <SectionHeader title="Users & Permissions" icon={SettingsIcon} actions={<button onClick={()=> setOpen(!open)} className="text-sm underline">Add user</button>} />
        <div className="p-4 grid gap-2">
          {users.map((u: any) => (
            <div key={u.id} className="flex items-center justify-between p-3 border rounded-xl">
              <div>
                <div className="text-sm font-medium">{u.name} <span className="text-xs text-zinc-500">({u.email})</span></div>
                <div className="text-xs text-zinc-500">ID: {u.id}</div>
              </div>
              <div className="flex items-center gap-2">
                <select value={u.role} onChange={(e)=> handleRoleChange(u, (e.target as any).value)} disabled={!can.editRoles(me, u)} className="px-3 py-2 rounded-xl border disabled:opacity-50">
                  {Object.values(ROLES).map((r) => <option key={r}>{r}</option>)}
                </select>
                <button
                  onClick={() => onRemoveUser(u.id)}
                  disabled={!can.editRoles(me, u)}
                  className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border hover:bg-zinc-50 text-sm disabled:opacity-50"
                >
                  <Trash2 className="w-4 h-4" /> Remove
                </button>
              </div>
            </div>
          ))}
          {!users.length && <div className="text-sm text-zinc-500">No users.</div>}

          {open && (
            <div className="grid grid-cols-1 md:grid-cols-4 gap-2 border rounded-xl p-3">
              <Input label="Name" placeholder="Full name" id="nu_name" />
              <Input label="Email" placeholder="email@company.com" id="nu_email" />
              <div>
                <label className="text-xs text-zinc-500">Role</label>
                <select id="nu_role" className="w-full px-3 py-2 rounded-xl border">
                  {Object.values(ROLES).map((r) => <option key={r}>{r}</option>)}
                </select>
              </div>
              <div className="flex items-end">
                <button
                  onClick={() => {
                    const nameEl = document.getElementById("nu_name") as HTMLInputElement | null;
                    const emailEl = document.getElementById("nu_email") as HTMLInputElement | null;
                    const roleEl = document.getElementById("nu_role") as HTMLSelectElement | null;
                    const name = nameEl?.value || "";
                    const email = emailEl?.value || "";
                    const role = (roleEl?.value || ROLES.TECH) as Role;
                    if (!name || !email) return;
                    onUpsertUser({ id: crypto.randomUUID(), name, email, role });
                  }}
                  className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-zinc-900 text-white"
                >
                  <PlusCircle className="w-4 h-4" /> Add
                </button>
              </div>
            </div>
          )}
        </div>
      </Card>

      <Card>
        <SectionHeader title="Access Control Notes" icon={ShieldIcon} />
        <div className="p-4 text-sm text-zinc-600">
          <ul className="list-disc ml-5 space-y-1">
            <li>Admin: full access, may change any role.</li>
            <li>Manager: all admin capabilities except changing Admin roles.</li>
            <li>Tech: can only view/edit vehicles assigned to them. Cannot delete assignments.</li>
            <li>Settings tab content adapts to your role.</li>
          </ul>
        </div>
      </Card>
    </div>
  );
}

// ----------------------------- Widgets ----------------------------
function Input({ label, ...props }: any) {
  return (
    <div className="grid gap-1">
      <label className="text-xs text-zinc-500">{label}</label>
      <input {...props} className={`px-3 py-2 rounded-xl border ${props.className || ""}`} />
    </div>
  );
}

function Badge({ children, color = "zinc" }: any) {
  const classes: Record<string, string> = {
    green: "bg-green-50 text-green-700 border-green-200",
    red: "bg-red-50 text-red-700 border-red-200",
    amber: "bg-amber-50 text-amber-700 border-amber-200",
    blue: "bg-blue-50 text-blue-700 border-blue-200",
    zinc: "bg-zinc-50 text-zinc-700 border-zinc-200",
  };
  const cls = classes[color] || classes.zinc;
  return <span className={`inline-flex items-center px-2 py-0.5 text-xs border rounded-full ${cls}`}>{children}</span>;
}

function Stat({ title, value, icon: Icon }: any) {
  return (
    <Card>
      <div className="p-4 flex items-center gap-3">
        <Icon className="w-5 h-5" />
        <div>
          <div className="text-xs text-zinc-500">{title}</div>
          <div className="text-lg font-semibold">{value}</div>
        </div>
      </div>
    </Card>
  );
}

function AssignPicker({ value, options, onChange }: any) {
  return (
    <select value={value || ""} onChange={(e)=> onChange((e.target as any).value || null)} className="px-3 py-2 rounded-xl border">
      <option value="">Unassigned</option>
      {options.map((o: any) => (
        <option key={o.id} value={o.id}>{o.name}</option>
      ))}
    </select>
  );
}

function ShieldIcon(props: any){
  return (
    <svg viewBox="0 0 24 24" width="20" height="20" {...props}>
      <path d="M12 2l7 4v6c0 5-3.5 9.5-7 10-3.5-.5-7-5-7-10V6l7-4z" fill="currentColor"/>
    </svg>
  )
}

// --------------------------- Reporting helpers ---------------------------
function sectionCycleTimes(events: any[], sectionKey: SectionKey){
  // Walk event log for first IN_PROGRESS and first DONE for a section
  let startedAt: string | null = null, doneAt: string | null = null;
  for(const e of events || []){
    if (e.type === "status_change" && e.section === sectionKey){
      if (e.to === STATUS.IN_PROGRESS && !startedAt) startedAt = e.ts;
      if (e.to === STATUS.DONE && !doneAt) doneAt = e.ts;
    }
  }
  const seconds = (startedAt && doneAt) ? (new Date(doneAt).getTime() - new Date(startedAt).getTime())/1000 : null;
  return { startedAt, doneAt, seconds };
}

function technicianThroughput(vehicles: any[], userId: string, sinceDays=30){
  const since = Date.now() - sinceDays*24*3600*1000;
  let sectionsDone = 0;
  let vehiclesDone = 0;
  for(const v of vehicles){
    const assigned = v.assignedTo === userId;
    // Vehicle done in window
    const doneTs = completedAt(v);
    if (assigned && doneTs && new Date(doneTs).getTime() >= since) vehiclesDone++;
    // Section completions
    for(const s of SECTION_KEYS){
      const ct = sectionCycleTimes(v.events||[], s.key as SectionKey);
      if (assigned && ct.doneAt && new Date(ct.doneAt).getTime() >= since) sectionsDone++;
    }
  }
  return { sectionsDone, vehiclesDone };
}

function secondsToHms(s: number | null){
  if (s==null) return "—";
  const h=Math.floor(s/3600), m=Math.floor((s%3600)/60);
  return `${h}h ${m}m`;
}

function MyPerformance({ vehicles, users, currentUser }: any){
  const [range, setRange] = useState(30);
  const techs = (users || []).filter((u: any) => u.role === ROLES.TECH);
  const [userId, setUserId] = useState(currentUser.id);
  const mine = currentUser.role === ROLES.TECH ? currentUser.id : userId;
  const tp = useMemo(()=> technicianThroughput(vehicles, mine, range), [vehicles, mine, range]);

  let totalSeconds = 0, n=0;
  for(const v of vehicles){
    if (v.assignedTo !== mine) continue;
    for(const s of SECTION_KEYS){
      const ct = sectionCycleTimes(v.events||[], s.key as SectionKey);
      if (ct.seconds){ totalSeconds += ct.seconds; n++; }
    }
  }
  const avgSec = n ? Math.round(totalSeconds/n) : null;

  return (
    <Card>
      <SectionHeader
        title={currentUser.role===ROLES.TECH? "My Performance" : "Technician Performance"}
        icon={BarChart3}
        actions={
          <div className="flex items-center gap-2">
            {currentUser.role!==ROLES.TECH && (
              <select value={userId} onChange={(e)=> setUserId((e.target as any).value)} className="px-3 py-2 rounded-xl border">
                {[currentUser, ...techs].map((u: any) => <option key={u.id} value={u.id}>{u.name}</option>)}
              </select>
            )}
            <select value={range} onChange={(e)=> setRange(Number((e.target as any).value))} className="px-3 py-2 rounded-xl border">
              <option value={7}>7 days</option>
              <option value={30}>30 days</option>
              <option value={90}>90 days</option>
            </select>
          </div>
        }
      />
      <div className="p-4 grid grid-cols-1 md:grid-cols-3 gap-3">
        <Stat title="Sections done" value={tp.sectionsDone} icon={CheckCircle2} />
        <Stat title="Vehicles done" value={tp.vehiclesDone} icon={Car} />
        <Stat title="Avg section cycle" value={secondsToHms(avgSec)} icon={Clock} />
      </div>
    </Card>
  );
}

// --------------------------- Status utils ---------------------------
function isVehicleDone(v: any) {
  return SECTION_KEYS.every(({ key }) => v.sections[key].status === STATUS.DONE);
}
function completedAt(v: any) {
  // In this demo, we don't persist a vehicle-level completed time per se.
  // If all sections are Done, we estimate completion as now.
  return isVehicleDone(v) ? v.completedAt || v.lastUpdated || nowISO() : null;
}
function statusColor(status: Status) {
  switch (status) {
    case STATUS.DONE: return "green";
    case STATUS.IN_PROGRESS: return "amber";
    default: return "zinc";
  }
}
function vehicleStatus(v: any) {
  const total = SECTION_KEYS.length;
  const done = SECTION_KEYS.filter(({ key }) => v.sections[key].status === STATUS.DONE).length;
  if (done === 0) return { label: "Pending", color: "zinc" } as const;
  if (done === total) return { label: "Done", color: "green" } as const;
  return { label: `${done}/${total} Done`, color: "amber" } as const;
}

export default UsedCarRecondApp;
