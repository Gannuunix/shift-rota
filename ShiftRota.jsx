import { useState, useEffect, useMemo } from "react";
import {
  Calendar, Clock, Plus, X, Check, User, DollarSign,
  Users as UsersIcon, LogOut, Download, Upload, LogIn,
  PlayCircle, StopCircle, ShieldCheck
} from "lucide-react";
import * as XLSX from "xlsx";

if (typeof window !== "undefined" && !window.storage) {
     window.storage = {
       get: async (key) => {
         const v = localStorage.getItem(key);
         if (v === null) throw new Error("not found");
         return { key, value: v };
       },
       set: async (key, value) => {
         localStorage.setItem(key, value);
         return { key, value };
       },
     };
   }

// ---------------------------------------------------------------------------
// Business logic (matches spec section 4). Uses actual clock times when the
// employee has clocked in/out; falls back to the scheduled start/end
// otherwise (e.g. shifts marked completed manually by a manager).
// ---------------------------------------------------------------------------
function calcPay(shift, hourlyRate) {
  const start = new Date(shift.clock_in || shift.start_time);
  const end = new Date(shift.clock_out || shift.end_time);
  const grossHours = (end - start) / (1000 * 60 * 60);
  let breakHours;
  if (shift.break_start && shift.break_end) {
    breakHours = (new Date(shift.break_end) - new Date(shift.break_start)) / (1000 * 60 * 60);
  } else {
    breakHours = grossHours >= 5 ? shift.unpaid_break_minutes / 60 : 0;
  }
  const paidHours = grossHours - breakHours;
  const totalPay = Math.round(paidHours * hourlyRate * 100) / 100;
  return {
    grossHours: Math.round(grossHours * 100) / 100,
    breakHours: Math.round(breakHours * 100) / 100,
    paidHours: Math.round(paidHours * 100) / 100,
    totalPay,
  };
}

const uid = () => Math.random().toString(36).slice(2, 10);
const STORAGE_KEY = "shift-rota:data-v2";

// ---------------------------------------------------------------------------
// Seed data — includes demo login credentials shown on the login screen
// ---------------------------------------------------------------------------
function seedData() {
  const users = [
    { id: "u-mgr", employee_id: "MGR001", password: "manager123", name: "Priya Shah", email: "priya@store.co.uk", role: "manager", hourly_rate: 0, account_status: "approved" },
    { id: "u-1", employee_id: "EMP001", password: "pass123", name: "Sai Gannu", email: "sai@personal-mail.com", role: "employee", hourly_rate: 12.5, account_status: "approved" },
    { id: "u-2", employee_id: "EMP002", password: "pass123", name: "Alex Reid", email: "alex@personal-mail.com", role: "employee", hourly_rate: 11.75, account_status: "approved" },
    { id: "u-3", employee_id: "EMP003", password: "pass123", name: "Jordan Lee", email: "jordan@personal-mail.com", role: "employee", hourly_rate: 13.0, account_status: "approved" },
  ];

  const today = new Date();
  const day = (offset, h1, m1, h2, m2) => {
    const d = new Date(today);
    d.setDate(d.getDate() + offset);
    const s = new Date(d); s.setHours(h1, m1, 0, 0);
    const e = new Date(d); e.setHours(h2, m2, 0, 0);
    return { start: s.toISOString(), end: e.toISOString() };
  };

  const raw = [
    { user_id: "u-1", role_required: "Cashier", off: -3, t: [9, 0, 17, 0], brk: 60, status: "completed" },
    { user_id: "u-1", role_required: "Cashier", off: -1, t: [9, 0, 13, 0], brk: 60, status: "completed" },
    { user_id: "u-1", role_required: "Cashier", off: 0, t: [9, 0, 17, 30], brk: 30, status: "scheduled" },
    { user_id: "u-1", role_required: "Kitchen Staff", off: 3, t: [14, 0, 22, 0], brk: 60, status: "scheduled" },
    { user_id: "u-2", role_required: "Kitchen Staff", off: -2, t: [8, 0, 16, 0], brk: 45, status: "completed" },
    { user_id: "u-2", role_required: "Cashier", off: 0, t: [12, 0, 20, 0], brk: 60, status: "scheduled" },
    { user_id: "u-3", role_required: "Stock", off: -4, t: [7, 0, 12, 0], brk: 0, status: "completed" },
    { user_id: "u-3", role_required: "Stock", off: 2, t: [7, 0, 15, 0], brk: 60, status: "scheduled" },
    { user_id: null, role_required: "Cashier", off: 4, t: [9, 0, 17, 0], brk: 60, status: "scheduled" },
  ];

  const shifts = raw.map((r) => {
    const { start, end } = day(r.off, r.t[0], r.t[1], r.t[2], r.t[3]);
    return {
      id: uid(),
      user_id: r.user_id,
      role_required: r.role_required,
      start_time: start,
      end_time: end,
      unpaid_break_minutes: r.brk,
      status: r.status,
      requested_by: null,
      clock_in: null,
      clock_out: null,
      break_start: null,
      break_end: null,
      overtime_reason: null,
    };
  });

  return { users, shifts };
}

// ---------------------------------------------------------------------------
// Small presentational helpers
// ---------------------------------------------------------------------------
const STATUS_STYLES = {
  scheduled: "bg-amber-100 text-amber-800 border-amber-300",
  pending_review: "bg-sky-100 text-sky-800 border-sky-300",
  completed: "bg-emerald-100 text-emerald-800 border-emerald-300",
  absent: "bg-rose-100 text-rose-800 border-rose-300",
  cancelled: "bg-stone-200 text-stone-500 border-stone-300",
};
const STATUS_LABELS = {
  scheduled: "scheduled",
  pending_review: "awaiting confirmation",
  completed: "completed",
  absent: "absent",
  cancelled: "cancelled",
};

function StatusBadge({ status }) {
  return (
    <span className={`inline-flex items-center px-2 py-0.5 rounded border text-[11px] font-mono uppercase tracking-wide ${STATUS_STYLES[status] || STATUS_STYLES.cancelled}`}>
      {STATUS_LABELS[status] || status}
    </span>
  );
}

function fmtDate(iso) {
  return new Date(iso).toLocaleDateString("en-GB", { weekday: "short", day: "2-digit", month: "short" });
}
function fmtTime(iso) {
  return new Date(iso).toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit", hour12: false });
}
function money(n) {
  return `£${n.toFixed(2)}`;
}

// ---------------------------------------------------------------------------
// Main App
// ---------------------------------------------------------------------------
export default function ShiftRotaApp() {
  const [loading, setLoading] = useState(true);
  const [users, setUsers] = useState([]);
  const [shifts, setShifts] = useState([]);
  const [currentUser, setCurrentUser] = useState(null);
  const [authScreen, setAuthScreen] = useState("login"); // 'login' | 'signup'
  const [showAddModal, setShowAddModal] = useState(false);
  const [saveError, setSaveError] = useState("");
  const [banner, setBanner] = useState("");

  useEffect(() => {
    (async () => {
      try {
        const result = await window.storage.get(STORAGE_KEY, true);
        const parsed = JSON.parse(result.value);
        setUsers(parsed.users);
        setShifts(parsed.shifts);
      } catch {
        const seeded = seedData();
        setUsers(seeded.users);
        setShifts(seeded.shifts);
        try {
          await window.storage.set(STORAGE_KEY, JSON.stringify(seeded), true);
        } catch {
          // non-fatal: works in-memory this session
        }
      } finally {
        setLoading(false);
      }
    })();
  }, []);

  async function persist(nextUsers, nextShifts) {
    try {
      await window.storage.set(STORAGE_KEY, JSON.stringify({ users: nextUsers, shifts: nextShifts }), true);
      setSaveError("");
    } catch {
      setSaveError("Changes are saved for this session, but couldn't sync to storage.");
    }
  }

  // ---- Auth ----
  function login(employeeId, password) {
    const match = users.find((u) => u.employee_id === employeeId.trim().toUpperCase() && u.password === password);
    if (!match) return "No account matches that Employee ID and password.";
    if (match.account_status === "pending") return "Your account is still awaiting manager approval.";
    if (match.account_status === "rejected") return "This account was not approved. Contact your manager.";
    setCurrentUser(match);
    return null;
  }

  function logout() {
    setCurrentUser(null);
    setAuthScreen("login");
  }

  function signUp({ name, email, password }) {
    const employeeId = "EMP" + uid().slice(0, 5).toUpperCase();
    const newUser = {
      id: uid(),
      employee_id: employeeId,
      password,
      name,
      email,
      role: "employee",
      hourly_rate: 0,
      account_status: "pending",
    };
    const next = [...users, newUser];
    setUsers(next);
    persist(next, shifts);
    return employeeId;
  }

  function approveSignup(userId, hourlyRate) {
    const next = users.map((u) =>
      u.id === userId ? { ...u, account_status: "approved", hourly_rate: Number(hourlyRate) || 0 } : u
    );
    setUsers(next);
    persist(next, shifts);
  }

  function rejectSignup(userId) {
    const next = users.map((u) => (u.id === userId ? { ...u, account_status: "rejected" } : u));
    setUsers(next);
    persist(next, shifts);
  }

  // ---- Shift mutations ----
  function addShift(newShift) {
    const shift = { id: uid(), status: "scheduled", requested_by: null, clock_in: null, clock_out: null, break_start: null, break_end: null, overtime_reason: null, ...newShift };
    const next = [...shifts, shift];
    setShifts(next);
    persist(users, next);
    setShowAddModal(false);
  }

  function setShiftStatus(shiftId, status) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, status } : s));
    setShifts(next);
    persist(users, next);
  }

  function dropShift(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, user_id: null, requested_by: null } : s));
    setShifts(next);
    persist(users, next);
  }

  function requestShift(shiftId, employeeId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, requested_by: employeeId } : s));
    setShifts(next);
    persist(users, next);
  }

  function approveRequest(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, user_id: s.requested_by, requested_by: null } : s));
    setShifts(next);
    persist(users, next);
  }

  function declineRequest(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, requested_by: null } : s));
    setShifts(next);
    persist(users, next);
  }

  function clockIn(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, clock_in: new Date().toISOString() } : s));
    setShifts(next);
    persist(users, next);
  }

  function startBreak(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, break_start: new Date().toISOString() } : s));
    setShifts(next);
    persist(users, next);
  }

  function endBreak(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, break_end: new Date().toISOString() } : s));
    setShifts(next);
    persist(users, next);
  }

  function clockOut(shiftId, overtimeReason) {
    const next = shifts.map((s) => {
      if (s.id !== shiftId) return s;
      const now = new Date();
      const isLate = now > new Date(s.end_time);
      return isLate
        ? { ...s, clock_out: now.toISOString(), status: "pending_review", overtime_reason: overtimeReason || "" }
        : { ...s, clock_out: now.toISOString(), status: "completed" };
    });
    setShifts(next);
    persist(users, next);
  }

  function approveOvertime(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, status: "completed" } : s));
    setShifts(next);
    persist(users, next);
  }

  function capOvertime(shiftId) {
    const next = shifts.map((s) => (s.id === shiftId ? { ...s, clock_out: s.end_time, status: "completed" } : s));
    setShifts(next);
    persist(users, next);
  }

  // ---- Excel export / import ----
  function exportToExcel() {
    const userMapLocal = Object.fromEntries(users.map((u) => [u.id, u]));
    const shiftRows = shifts.map((s) => {
      const emp = s.user_id ? userMapLocal[s.user_id] : null;
      const pay = emp ? calcPay(s, emp.hourly_rate) : null;
      return {
        id: s.id,
        employee_name: emp ? emp.name : "Unassigned",
        user_id: s.user_id || "",
        role_required: s.role_required,
        date: fmtDate(s.start_time),
        start_time: s.start_time,
        end_time: s.end_time,
        clock_in: s.clock_in || "",
        clock_out: s.clock_out || "",
        break_start: s.break_start || "",
        break_end: s.break_end || "",
        unpaid_break_minutes: s.unpaid_break_minutes,
        status: s.status,
        requested_by: s.requested_by || "",
        overtime_reason: s.overtime_reason || "",
        gross_hours: pay ? pay.grossHours : "",
        break_hours: pay ? pay.breakHours : "",
        paid_hours: pay ? pay.paidHours : "",
        hourly_rate: emp ? emp.hourly_rate : "",
        total_pay: pay ? pay.totalPay : "",
      };
    });
    const userRows = users.map((u) => ({
      id: u.id,
      employee_id: u.employee_id,
      password: u.password,
      name: u.name,
      email: u.email,
      role: u.role,
      hourly_rate: u.hourly_rate,
      account_status: u.account_status,
    }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(shiftRows), "Shifts");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(userRows), "Users");
    XLSX.writeFile(wb, `shift-rota-${new Date().toISOString().slice(0, 10)}.xlsx`);
  }

  function importFromExcel(file) {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const usersSheet = wb.Sheets["Users"];
        const shiftsSheet = wb.Sheets["Shifts"];
        if (!usersSheet || !shiftsSheet) {
          setSaveError("That file doesn't look like a Shift Rota export (missing Users/Shifts sheets).");
          return;
        }
        const importedUsers = XLSX.utils.sheet_to_json(usersSheet).map((r) => ({
          id: String(r.id),
          employee_id: String(r.employee_id || "").toUpperCase(),
          password: String(r.password || ""),
          name: r.name,
          email: r.email,
          role: r.role,
          hourly_rate: Number(r.hourly_rate) || 0,
          account_status: r.account_status || "approved",
        }));
        const importedShifts = XLSX.utils.sheet_to_json(shiftsSheet).map((r) => ({
          id: String(r.id),
          user_id: r.user_id ? String(r.user_id) : null,
          role_required: r.role_required,
          start_time: r.start_time,
          end_time: r.end_time,
          clock_in: r.clock_in || null,
          clock_out: r.clock_out || null,
          break_start: r.break_start || null,
          break_end: r.break_end || null,
          unpaid_break_minutes: Number(r.unpaid_break_minutes) || 0,
          status: r.status || "scheduled",
          requested_by: r.requested_by ? String(r.requested_by) : null,
          overtime_reason: r.overtime_reason || null,
        }));
        setUsers(importedUsers);
        setShifts(importedShifts);
        setCurrentUser(null);
        persist(importedUsers, importedShifts);
        setSaveError("");
        setBanner("Data imported. Please log in again.");
      } catch {
        setSaveError("Couldn't read that file. Make sure it's a .xlsx exported from this app.");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  const userMap = useMemo(() => Object.fromEntries(users.map((u) => [u.id, u])), [users]);
  const employees = users.filter((u) => u.role === "employee" && u.account_status === "approved");
  const pendingSignups = users.filter((u) => u.role === "employee" && u.account_status === "pending");

  if (loading) {
    return (
      <div className="min-h-[400px] flex items-center justify-center bg-stone-50 font-sans text-stone-500 text-sm">
        Loading rota…
      </div>
    );
  }

  if (!currentUser) {
    return authScreen === "login" ? (
      <LoginScreen onLogin={login} onGoToSignup={() => setAuthScreen("signup")} banner={banner} />
    ) : (
      <SignupScreen onSignUp={signUp} onBackToLogin={() => setAuthScreen("login")} />
    );
  }

  return (
    <div className="min-h-[600px] bg-stone-50 font-sans text-stone-900">
      <div className="bg-stone-900 text-stone-50">
        <div className="max-w-5xl mx-auto px-4 py-4 flex items-center justify-between flex-wrap gap-3">
          <div className="flex items-center gap-2">
            <Clock className="w-5 h-5 text-amber-400" strokeWidth={2} />
            <div>
              <div className="font-bold tracking-tight text-base leading-none">Shift Rota</div>
              <div className="text-[11px] text-stone-400 font-mono mt-0.5">
                {currentUser.name} · {currentUser.employee_id} · {currentUser.role}
              </div>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button
              onClick={exportToExcel}
              title="Download your data as an Excel file"
              className="flex items-center gap-1.5 text-xs font-medium bg-stone-800 hover:bg-stone-700 text-stone-200 px-2.5 py-2 rounded-md transition-colors"
            >
              <Download className="w-3.5 h-3.5" /> Export
            </button>
            <ImportButton onImportFile={importFromExcel} />
            <button
              onClick={logout}
              className="flex items-center gap-1.5 text-xs font-medium bg-stone-800 hover:bg-stone-700 text-stone-200 px-2.5 py-2 rounded-md transition-colors"
            >
              <LogOut className="w-3.5 h-3.5" /> Log out
            </button>
          </div>
        </div>
      </div>

      {saveError && (
        <div className="max-w-5xl mx-auto px-4 pt-3">
          <div className="text-xs text-rose-700 bg-rose-50 border border-rose-200 rounded px-3 py-2">{saveError}</div>
        </div>
      )}

      <div className="max-w-5xl mx-auto px-4 py-6">
        {currentUser.role === "manager" ? (
          <ManagerView
            users={users}
            employees={employees}
            pendingSignups={pendingSignups}
            shifts={shifts}
            userMap={userMap}
            onAddShift={addShift}
            onSetStatus={setShiftStatus}
            onApproveRequest={approveRequest}
            onDeclineRequest={declineRequest}
            onApproveOvertime={approveOvertime}
            onCapOvertime={capOvertime}
            onApproveSignup={approveSignup}
            onRejectSignup={rejectSignup}
            showAddModal={showAddModal}
            setShowAddModal={setShowAddModal}
          />
        ) : (
          <EmployeeView
            employee={currentUser}
            shifts={shifts}
            onDropShift={dropShift}
            onRequestShift={requestShift}
            onClockIn={clockIn}
            onClockOut={clockOut}
            onStartBreak={startBreak}
            onEndBreak={endBreak}
          />
        )}
      </div>
    </div>
  );
}

function ImportButton({ onImportFile }) {
  return (
    <label className="flex items-center gap-1.5 text-xs font-medium bg-stone-800 hover:bg-stone-700 text-stone-200 px-2.5 py-2 rounded-md transition-colors cursor-pointer">
      <Upload className="w-3.5 h-3.5" /> Import
      <input
        type="file"
        accept=".xlsx,.xls"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) onImportFile(file);
          e.target.value = "";
        }}
      />
    </label>
  );
}

// ---------------------------------------------------------------------------
// Login screen
// ---------------------------------------------------------------------------
function LoginScreen({ onLogin, onGoToSignup, banner }) {
  const [employeeId, setEmployeeId] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");

  function submit(e) {
    e.preventDefault();
    const err = onLogin(employeeId, password);
    if (err) setError(err);
  }

  return (
    <div className="min-h-[600px] bg-stone-950 font-sans flex items-center justify-center p-4">
      <div className="w-full max-w-sm">
        <div className="flex items-center gap-2 justify-center mb-6">
          <Clock className="w-6 h-6 text-amber-400" />
          <span className="text-white font-bold tracking-tight text-lg">Shift Rota</span>
        </div>
        <form onSubmit={submit} className="bg-white rounded-xl p-6 space-y-3">
          <h1 className="font-bold text-sm tracking-tight mb-1">Log in</h1>
          {banner && <p className="text-xs text-emerald-700 bg-emerald-50 border border-emerald-200 rounded px-2.5 py-2">{banner}</p>}
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Employee ID</label>
            <input
              value={employeeId}
              onChange={(e) => setEmployeeId(e.target.value)}
              placeholder="e.g. EMP001"
              className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm font-mono uppercase"
              autoFocus
            />
          </div>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Password</label>
            <input
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm"
            />
          </div>
          {error && <p className="text-xs text-rose-600">{error}</p>}
          <button
            type="submit"
            className="w-full bg-stone-900 text-white text-sm font-medium py-2.5 rounded-md hover:bg-stone-800 transition-colors flex items-center justify-center gap-1.5"
          >
            <LogIn className="w-4 h-4" /> Log in
          </button>
          <button
            type="button"
            onClick={onGoToSignup}
            className="w-full text-xs text-stone-500 hover:text-stone-800 py-1"
          >
            New employee? Create an account
          </button>
        </form>
        <div className="mt-4 bg-stone-800 rounded-lg p-3 text-[11px] font-mono text-stone-400 leading-relaxed">
          Demo credentials — Manager: MGR001 / manager123 · Employee: EMP001 / pass123
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Signup screen
// ---------------------------------------------------------------------------
function SignupScreen({ onSignUp, onBackToLogin }) {
  const [name, setName] = useState("");
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [confirm, setConfirm] = useState("");
  const [error, setError] = useState("");
  const [result, setResult] = useState(null);

  function submit(e) {
    e.preventDefault();
    if (!name.trim() || !email.trim() || !password) {
      setError("All fields are required.");
      return;
    }
    if (password !== confirm) {
      setError("Passwords don't match.");
      return;
    }
    const newId = onSignUp({ name: name.trim(), email: email.trim(), password });
    setResult(newId);
  }

  if (result) {
    return (
      <div className="min-h-[600px] bg-stone-950 font-sans flex items-center justify-center p-4">
        <div className="w-full max-w-sm bg-white rounded-xl p-6 text-center space-y-3">
          <ShieldCheck className="w-8 h-8 text-emerald-600 mx-auto" />
          <h1 className="font-bold text-sm tracking-tight">Request sent</h1>
          <p className="text-sm text-stone-600">
            Your Employee ID is <span className="font-mono font-semibold">{result}</span>. Your account needs manager approval before you can log in — you'll be able to sign in with this ID once approved.
          </p>
          <button onClick={onBackToLogin} className="w-full bg-stone-900 text-white text-sm font-medium py-2.5 rounded-md hover:bg-stone-800 transition-colors">
            Back to login
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-[600px] bg-stone-950 font-sans flex items-center justify-center p-4">
      <div className="w-full max-w-sm">
        <div className="flex items-center gap-2 justify-center mb-6">
          <Clock className="w-6 h-6 text-amber-400" />
          <span className="text-white font-bold tracking-tight text-lg">Shift Rota</span>
        </div>
        <form onSubmit={submit} className="bg-white rounded-xl p-6 space-y-3">
          <h1 className="font-bold text-sm tracking-tight mb-1">Create employee account</h1>
          <p className="text-xs text-stone-500 -mt-2 mb-1">Your manager will assign your Employee ID and confirm your account before you can log in.</p>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Full name</label>
            <input value={name} onChange={(e) => setName(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm" autoFocus />
          </div>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Personal email</label>
            <input type="email" value={email} onChange={(e) => setEmail(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm" />
          </div>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Password</label>
            <input type="password" value={password} onChange={(e) => setPassword(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm" />
          </div>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Confirm password</label>
            <input type="password" value={confirm} onChange={(e) => setConfirm(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm" />
          </div>
          {error && <p className="text-xs text-rose-600">{error}</p>}
          <button type="submit" className="w-full bg-stone-900 text-white text-sm font-medium py-2.5 rounded-md hover:bg-stone-800 transition-colors">
            Submit for approval
          </button>
          <button type="button" onClick={onBackToLogin} className="w-full text-xs text-stone-500 hover:text-stone-800 py-1">
            Back to login
          </button>
        </form>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Manager view
// ---------------------------------------------------------------------------
function ManagerView({
  users, employees, pendingSignups, shifts, userMap,
  onAddShift, onSetStatus, onApproveRequest, onDeclineRequest,
  onApproveOvertime, onCapOvertime,
  onApproveSignup, onRejectSignup, showAddModal, setShowAddModal,
}) {
  const sorted = [...shifts].sort((a, b) => new Date(a.start_time) - new Date(b.start_time));
  const grouped = sorted.reduce((acc, s) => {
    const key = fmtDate(s.start_time);
    (acc[key] ||= []).push(s);
    return acc;
  }, {});
  const now = new Date();
  const pendingRequests = shifts.filter((s) => s.requested_by);
  const pendingReview = shifts.filter((s) => s.status === "pending_review");

  return (
    <div>
      <div className="flex items-center justify-between mb-4">
        <div>
          <h1 className="text-lg font-bold tracking-tight">Weekly rota</h1>
          <p className="text-xs text-stone-500 font-mono">{shifts.length} shifts scheduled across {employees.length} staff</p>
        </div>
        <button
          onClick={() => setShowAddModal(true)}
          className="flex items-center gap-1.5 bg-stone-900 text-white text-sm font-medium px-3 py-2 rounded-lg hover:bg-stone-800 transition-colors"
        >
          <Plus className="w-4 h-4" /> Add shift
        </button>
      </div>

      {pendingSignups.length > 0 && (
        <PanelList
          title={`Pending sign-ups (${pendingSignups.length})`}
          colorClass="bg-violet-50 border-violet-300"
          headerClass="bg-violet-100 border-violet-300 text-violet-900"
        >
          {pendingSignups.map((u) => (
            <SignupRow key={u.id} user={u} onApprove={onApproveSignup} onReject={onRejectSignup} />
          ))}
        </PanelList>
      )}

      {pendingRequests.length > 0 && (
        <PanelList
          title={`Pending shift requests (${pendingRequests.length})`}
          colorClass="bg-amber-50 border-amber-300"
          headerClass="bg-amber-100 border-amber-300 text-amber-900"
        >
          {pendingRequests.map((s) => {
            const requester = userMap[s.requested_by];
            return (
              <div key={s.id} className="px-4 py-3 flex items-center justify-between gap-3">
                <div className="min-w-0">
                  <div className="text-sm font-medium">{requester ? requester.name : "Unknown"} wants this shift</div>
                  <div className="text-xs text-stone-500 font-mono mt-0.5">
                    {s.role_required} · {fmtDate(s.start_time)} · {fmtTime(s.start_time)}–{fmtTime(s.end_time)}
                  </div>
                </div>
                <div className="flex items-center gap-1.5 shrink-0">
                  <button onClick={() => onApproveRequest(s.id)} className="flex items-center gap-1 text-xs font-medium text-emerald-700 border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 rounded-md hover:bg-emerald-100 transition-colors">
                    <Check className="w-3.5 h-3.5" /> Approve
                  </button>
                  <button onClick={() => onDeclineRequest(s.id)} className="text-xs font-medium text-stone-500 border border-stone-300 px-2.5 py-1.5 rounded-md hover:bg-stone-100">
                    Decline
                  </button>
                </div>
              </div>
            );
          })}
        </PanelList>
      )}

      {pendingReview.length > 0 && (
        <PanelList
          title={`Overtime approvals (${pendingReview.length})`}
          colorClass="bg-sky-50 border-sky-300"
          headerClass="bg-sky-100 border-sky-300 text-sky-900"
        >
          {pendingReview.map((s) => {
            const emp = s.user_id ? userMap[s.user_id] : null;
            const scheduledPay = emp ? calcPay({ ...s, clock_in: null, clock_out: null }, emp.hourly_rate) : null;
            const overtimePay = emp ? calcPay(s, emp.hourly_rate) : null;
            const extraMinutes = Math.round(((new Date(s.clock_out) - new Date(s.end_time)) / 60000));
            return (
              <div key={s.id} className="px-4 py-3">
                <div className="flex items-center justify-between gap-3 flex-wrap">
                  <div className="min-w-0">
                    <div className="text-sm font-medium">{emp ? emp.name : "Unknown"} · {emp?.employee_id}</div>
                    <div className="text-xs text-stone-500 font-mono mt-0.5">
                      {s.role_required} · scheduled to end {fmtTime(s.end_time)}, clocked out {fmtTime(s.clock_out)} · <span className="text-sky-700 font-semibold">+{extraMinutes}m over</span>
                    </div>
                  </div>
                  <div className="flex items-center gap-1.5 shrink-0">
                    <button onClick={() => onCapOvertime(s.id)} className="text-xs font-medium text-stone-600 border border-stone-300 px-2.5 py-1.5 rounded-md hover:bg-stone-100" title={`Pay only until ${fmtTime(s.end_time)}`}>
                      Pay scheduled time only
                    </button>
                    <button onClick={() => onApproveOvertime(s.id)} className="flex items-center gap-1 text-xs font-medium text-emerald-700 border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 rounded-md hover:bg-emerald-100 transition-colors">
                      <Check className="w-3.5 h-3.5" /> Approve overtime
                    </button>
                  </div>
                </div>
                {s.overtime_reason && (
                  <div className="text-xs text-stone-600 bg-stone-50 border border-stone-200 rounded px-2.5 py-1.5 mt-2">
                    <span className="font-medium">Reason given:</span> {s.overtime_reason}
                  </div>
                )}
                {scheduledPay && overtimePay && (
                  <div className="text-[11px] font-mono text-stone-400 mt-1.5">
                    Scheduled: {money(scheduledPay.totalPay)} · With overtime: {money(overtimePay.totalPay)}
                  </div>
                )}
              </div>
            );
          })}
        </PanelList>
      )}

      <div className="space-y-4">
        {Object.entries(grouped).map(([dateLabel, dayShifts]) => (
          <div key={dateLabel} className="bg-white border border-stone-200 rounded-lg overflow-hidden">
            <div className="px-4 py-2 bg-stone-100 border-b border-stone-200 flex items-center gap-2">
              <Calendar className="w-3.5 h-3.5 text-stone-500" />
              <span className="text-xs font-mono font-semibold text-stone-700 uppercase tracking-wide">{dateLabel}</span>
            </div>
            <div className="divide-y divide-stone-100">
              {dayShifts.map((s) => {
                const employee = s.user_id ? userMap[s.user_id] : null;
                const isPast = new Date(s.end_time) < now;
                return (
                  <div key={s.id} className="px-4 py-3 flex items-center justify-between gap-3">
                    <div className="min-w-0">
                      <div className="flex items-center gap-2">
                        <span className="font-medium text-sm truncate">{employee ? employee.name : "Unassigned"}</span>
                        <StatusBadge status={s.status} />
                        {s.requested_by && (
                          <span className="text-[11px] font-mono uppercase tracking-wide text-amber-700 bg-amber-100 border border-amber-300 rounded px-1.5 py-0.5">Requested</span>
                        )}
                      </div>
                      <div className="text-xs text-stone-500 font-mono mt-0.5">
                        {s.role_required} · {fmtTime(s.start_time)}–{fmtTime(s.end_time)} · break {s.unpaid_break_minutes}m
                        {s.clock_in && <> · clocked in {fmtTime(s.clock_in)}</>}
                        {s.clock_out && <> · out {fmtTime(s.clock_out)}</>}
                      </div>
                    </div>
                    {isPast && s.status === "scheduled" && (
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button onClick={() => onSetStatus(s.id, "completed")} className="flex items-center gap-1 text-xs font-medium text-emerald-700 border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 rounded-md hover:bg-emerald-100 transition-colors">
                          <Check className="w-3.5 h-3.5" /> Mark completed
                        </button>
                        <button onClick={() => onSetStatus(s.id, "absent")} className="text-xs font-medium text-rose-700 border border-rose-300 bg-rose-50 px-2.5 py-1.5 rounded-md hover:bg-rose-100 transition-colors">
                          Mark absent
                        </button>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        ))}
      </div>

      {showAddModal && (
        <AddShiftModal employees={employees} onClose={() => setShowAddModal(false)} onAdd={onAddShift} />
      )}
    </div>
  );
}

function PanelList({ title, colorClass, headerClass, children }) {
  return (
    <div className={`mb-5 border rounded-lg overflow-hidden ${colorClass}`}>
      <div className={`px-4 py-2 border-b ${headerClass}`}>
        <span className="text-xs font-mono font-semibold uppercase tracking-wide">{title}</span>
      </div>
      <div className="divide-y divide-black/5">{children}</div>
    </div>
  );
}

function SignupRow({ user, onApprove, onReject }) {
  const [rate, setRate] = useState("11.50");
  return (
    <div className="px-4 py-3 flex items-center justify-between gap-3 flex-wrap">
      <div className="min-w-0">
        <div className="text-sm font-medium">{user.name}</div>
        <div className="text-xs text-stone-500 font-mono mt-0.5">{user.email}</div>
      </div>
      <div className="flex items-center gap-2 shrink-0">
        <div className="flex items-center gap-1">
          <span className="text-xs text-stone-500">£</span>
          <input
            type="number"
            step="0.01"
            min="0"
            value={rate}
            onChange={(e) => setRate(e.target.value)}
            className="w-20 border border-stone-300 rounded-md px-2 py-1.5 text-xs font-mono"
          />
          <span className="text-xs text-stone-500">/hr</span>
        </div>
        <button onClick={() => onApprove(user.id, rate)} className="flex items-center gap-1 text-xs font-medium text-emerald-700 border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 rounded-md hover:bg-emerald-100 transition-colors">
          <Check className="w-3.5 h-3.5" /> Approve
        </button>
        <button onClick={() => onReject(user.id)} className="text-xs font-medium text-stone-500 border border-stone-300 px-2.5 py-1.5 rounded-md hover:bg-stone-100">
          Reject
        </button>
      </div>
    </div>
  );
}

function AddShiftModal({ employees, onClose, onAdd }) {
  const [employeeId, setEmployeeId] = useState(employees[0]?.id ?? "");
  const [role, setRole] = useState("Cashier");
  const [date, setDate] = useState(new Date().toISOString().slice(0, 10));
  const [startTime, setStartTime] = useState("09:00");
  const [endTime, setEndTime] = useState("17:00");
  const [breakMins, setBreakMins] = useState(60);
  const [error, setError] = useState("");

  function submit() {
    const start = new Date(`${date}T${startTime}:00`);
    const end = new Date(`${date}T${endTime}:00`);
    if (end <= start) {
      setError("End time must be after start time.");
      return;
    }
    onAdd({
      user_id: employeeId || null,
      role_required: role,
      start_time: start.toISOString(),
      end_time: end.toISOString(),
      unpaid_break_minutes: Number(breakMins) || 0,
    });
  }

  return (
    <div className="fixed inset-0 bg-stone-900/50 flex items-center justify-center p-4 z-50" onClick={onClose}>
      <div className="bg-white rounded-xl w-full max-w-sm p-5" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <h2 className="font-bold text-sm tracking-tight">Add shift</h2>
          <button onClick={onClose} className="text-stone-400 hover:text-stone-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="space-y-3">
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Employee</label>
            <select value={employeeId} onChange={(e) => setEmployeeId(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm">
              <option value="">Unassigned</option>
              {employees.map((e) => (
                <option key={e.id} value={e.id}>{e.name} ({e.employee_id})</option>
              ))}
            </select>
          </div>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Role required</label>
            <input value={role} onChange={(e) => setRole(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm" placeholder="e.g. Cashier" />
          </div>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Date</label>
            <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm font-mono" />
          </div>
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="text-xs font-medium text-stone-600 block mb-1">Start time</label>
              <input type="time" value={startTime} onChange={(e) => setStartTime(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm font-mono" />
            </div>
            <div>
              <label className="text-xs font-medium text-stone-600 block mb-1">End time</label>
              <input type="time" value={endTime} onChange={(e) => setEndTime(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm font-mono" />
            </div>
          </div>
          <div>
            <label className="text-xs font-medium text-stone-600 block mb-1">Unpaid break (minutes)</label>
            <input type="number" min="0" value={breakMins} onChange={(e) => setBreakMins(e.target.value)} className="w-full border border-stone-300 rounded-md px-2.5 py-2 text-sm font-mono" />
            <p className="text-[11px] text-stone-400 mt-1">Only deducted automatically if the shift is 5+ hours.</p>
          </div>
          {error && <p className="text-xs text-rose-600">{error}</p>}
          <button onClick={submit} className="w-full bg-stone-900 text-white text-sm font-medium py-2.5 rounded-md hover:bg-stone-800 transition-colors mt-1">
            Add to rota
          </button>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Employee view — scoped entirely to the logged-in employee
// ---------------------------------------------------------------------------
function EmployeeView({ employee, shifts, onDropShift, onRequestShift, onClockIn, onClockOut, onStartBreak, onEndBreak }) {
  const [confirmDropId, setConfirmDropId] = useState(null);
  const [overtimeDraftId, setOvertimeDraftId] = useState(null);
  const [overtimeReason, setOvertimeReason] = useState("");
  const [summary, setSummary] = useState(null);
  const now = new Date();

  const mine = shifts.filter((s) => s.user_id === employee.id);
  const upcoming = mine
    .filter((s) => ["scheduled", "pending_review"].includes(s.status))
    .sort((a, b) => new Date(a.start_time) - new Date(b.start_time));

  const availableShifts = shifts
    .filter((s) => !s.user_id && s.status === "scheduled" && new Date(s.start_time) >= now)
    .sort((a, b) => new Date(a.start_time) - new Date(b.start_time));

  const thisMonth = now.getMonth();
  const thisYear = now.getFullYear();
  const completedThisMonth = mine.filter((s) => {
    const d = new Date(s.start_time);
    return s.status === "completed" && d.getMonth() === thisMonth && d.getFullYear() === thisYear;
  });
  const rows = completedThisMonth
    .map((s) => ({ shift: s, pay: calcPay(s, employee.hourly_rate) }))
    .sort((a, b) => new Date(b.shift.start_time) - new Date(a.shift.start_time));
  const totalHours = rows.reduce((sum, r) => sum + r.pay.paidHours, 0);
  const totalEarnings = rows.reduce((sum, r) => sum + r.pay.totalPay, 0);

  return (
    <div>
      <div className="mb-5">
        <h1 className="text-lg font-bold tracking-tight">{employee.name}</h1>
        <p className="text-xs text-stone-500 font-mono">{employee.employee_id} · {money(employee.hourly_rate)}/hr</p>
      </div>

      <div className="grid grid-cols-2 gap-3 mb-6">
        <div className="bg-white border border-stone-200 rounded-lg p-4">
          <div className="text-[11px] font-mono uppercase tracking-wide text-stone-500 mb-1">Hours worked this month</div>
          <div className="text-2xl font-bold font-mono">{totalHours.toFixed(1)}</div>
        </div>
        <div className="bg-white border border-stone-200 rounded-lg p-4">
          <div className="text-[11px] font-mono uppercase tracking-wide text-stone-500 mb-1 flex items-center gap-1">
            <DollarSign className="w-3 h-3" /> Estimated earnings
          </div>
          <div className="text-2xl font-bold font-mono text-emerald-700">{money(totalEarnings)}</div>
        </div>
      </div>

      <div className="mb-6">
        <h2 className="text-sm font-bold tracking-tight mb-2">My shifts</h2>
        {upcoming.length === 0 ? (
          <div className="text-sm text-stone-400 bg-white border border-dashed border-stone-300 rounded-lg p-4 text-center">
            No upcoming shifts scheduled.
          </div>
        ) : (
          <div className="space-y-2">
            {upcoming.map((s) => {
              const startPassed = new Date(s.start_time) <= now;
              const canClockIn = startPassed && !s.clock_in && s.status === "scheduled";
              const canClockOut = s.clock_in && !s.clock_out && s.status === "scheduled";
              const onBreak = s.clock_in && s.break_start && !s.break_end && !s.clock_out;
              const canStartBreak = s.clock_in && !s.clock_out && !s.break_start;
              const canEndBreak = onBreak;

              function doClockOut(reason) {
                const clockOutTime = new Date();
                const isLate = clockOutTime > new Date(s.end_time);
                const provisional = { ...s, clock_out: clockOutTime.toISOString() };
                const pay = calcPay(provisional, employee.hourly_rate);
                setSummary({ shift: provisional, pay, pending: isLate, reason: reason || "" });
                onClockOut(s.id, reason);
              }

              return (
                <div key={s.id} className="bg-white border border-stone-200 rounded-lg px-4 py-3">
                  <div className="flex items-center justify-between gap-3">
                    <div className="min-w-0">
                      <div className="text-sm font-medium">{s.role_required}</div>
                      <div className="text-xs text-stone-500 font-mono mt-0.5">
                        {fmtDate(s.start_time)} · {fmtTime(s.start_time)}–{fmtTime(s.end_time)}
                      </div>
                    </div>
                    <StatusBadge status={s.status} />
                  </div>

                  {(s.clock_in || s.clock_out || s.break_start) && (
                    <div className="text-[11px] font-mono text-stone-500 mt-2">
                      {s.clock_in && <>In {fmtTime(s.clock_in)}</>}
                      {s.break_start && <> · break {fmtTime(s.break_start)}{s.break_end ? `–${fmtTime(s.break_end)}` : " (ongoing)"}</>}
                      {s.clock_out && <> · out {fmtTime(s.clock_out)}</>}
                    </div>
                  )}

                  <div className="flex items-center gap-2 mt-2 flex-wrap">
                    {canClockIn && (
                      <button onClick={() => onClockIn(s.id)} className="flex items-center gap-1 text-xs font-medium text-emerald-700 border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 rounded-md hover:bg-emerald-100 transition-colors">
                        <PlayCircle className="w-3.5 h-3.5" /> Clock in
                      </button>
                    )}
                    {canStartBreak && (
                      <button onClick={() => onStartBreak(s.id)} className="flex items-center gap-1 text-xs font-medium text-amber-700 border border-amber-300 bg-amber-50 px-2.5 py-1.5 rounded-md hover:bg-amber-100 transition-colors">
                        <Clock className="w-3.5 h-3.5" /> Start break
                      </button>
                    )}
                    {canEndBreak && (
                      <button onClick={() => onEndBreak(s.id)} className="flex items-center gap-1 text-xs font-medium text-amber-700 border border-amber-300 bg-amber-50 px-2.5 py-1.5 rounded-md hover:bg-amber-100 transition-colors">
                        <Clock className="w-3.5 h-3.5" /> End break
                      </button>
                    )}
                    {canClockOut && overtimeDraftId !== s.id && !onBreak && (
                      <button
                        onClick={() => {
                          if (now > new Date(s.end_time)) {
                            setOvertimeDraftId(s.id);
                            setOvertimeReason("");
                          } else {
                            doClockOut();
                          }
                        }}
                        className="flex items-center gap-1 text-xs font-medium text-sky-700 border border-sky-300 bg-sky-50 px-2.5 py-1.5 rounded-md hover:bg-sky-100 transition-colors"
                      >
                        <StopCircle className="w-3.5 h-3.5" /> Clock out
                      </button>
                    )}
                    {canClockOut && onBreak && (
                      <span className="text-xs font-mono text-amber-700">End your break before clocking out</span>
                    )}
                    {s.status === "pending_review" && (
                      <span className="text-xs font-mono text-sky-700">Stayed past end time — waiting for manager to approve the extra time</span>
                    )}
                    {s.status === "scheduled" && !s.clock_in && (
                      confirmDropId === s.id ? (
                        <div className="flex items-center gap-1.5">
                          <button onClick={() => { onDropShift(s.id); setConfirmDropId(null); }} className="text-xs font-medium text-rose-700 border border-rose-300 bg-rose-50 px-2 py-1 rounded-md hover:bg-rose-100">
                            Confirm drop
                          </button>
                          <button onClick={() => setConfirmDropId(null)} className="text-xs font-medium text-stone-500 px-2 py-1 rounded-md hover:bg-stone-100">
                            Cancel
                          </button>
                        </div>
                      ) : (
                        <button onClick={() => setConfirmDropId(s.id)} className="text-xs font-medium text-stone-500 border border-stone-300 px-2 py-1 rounded-md hover:bg-stone-100 hover:text-stone-700">
                          Drop shift
                        </button>
                      )
                    )}
                  </div>

                  {overtimeDraftId === s.id && (
                    <div className="mt-2 bg-sky-50 border border-sky-200 rounded-md p-2.5">
                      <p className="text-[11px] text-sky-800 mb-1.5">
                        You're clocking out after {fmtTime(s.end_time)}. Let your manager know why you stayed longer — they'll need to approve the extra time.
                      </p>
                      <textarea
                        value={overtimeReason}
                        onChange={(e) => setOvertimeReason(e.target.value)}
                        placeholder="e.g. Covered the till while closing up, handover ran late…"
                        rows={2}
                        className="w-full border border-sky-300 rounded-md px-2 py-1.5 text-xs"
                        autoFocus
                      />
                      <div className="flex items-center gap-1.5 mt-1.5">
                        <button
                          onClick={() => {
                            doClockOut(overtimeReason.trim());
                            setOvertimeDraftId(null);
                          }}
                          disabled={!overtimeReason.trim()}
                          className="text-xs font-medium text-white bg-sky-700 px-2.5 py-1.5 rounded-md hover:bg-sky-800 transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
                        >
                          Submit &amp; clock out
                        </button>
                        <button onClick={() => setOvertimeDraftId(null)} className="text-xs font-medium text-stone-500 px-2.5 py-1.5 rounded-md hover:bg-stone-100">
                          Cancel
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        )}
      </div>

      <div className="mb-6">
        <h2 className="text-sm font-bold tracking-tight mb-2">Available shifts</h2>
        {availableShifts.length === 0 ? (
          <div className="text-sm text-stone-400 bg-white border border-dashed border-stone-300 rounded-lg p-4 text-center">
            No open shifts to pick up right now.
          </div>
        ) : (
          <div className="space-y-2">
            {availableShifts.map((s) => {
              const alreadyRequested = s.requested_by === employee.id;
              return (
                <div key={s.id} className="bg-white border border-stone-200 rounded-lg px-4 py-3 flex items-center justify-between gap-3">
                  <div className="min-w-0">
                    <div className="text-sm font-medium">{s.role_required}</div>
                    <div className="text-xs text-stone-500 font-mono mt-0.5">{fmtDate(s.start_time)} · {fmtTime(s.start_time)}–{fmtTime(s.end_time)}</div>
                  </div>
                  {alreadyRequested ? (
                    <span className="text-xs font-mono uppercase tracking-wide text-amber-700 bg-amber-100 border border-amber-300 rounded px-2 py-1 shrink-0">Requested — awaiting approval</span>
                  ) : s.requested_by ? (
                    <span className="text-xs font-mono uppercase tracking-wide text-stone-400 shrink-0">Pending another request</span>
                  ) : (
                    <button onClick={() => onRequestShift(s.id, employee.id)} className="text-xs font-medium text-stone-900 border border-stone-300 bg-stone-50 px-2.5 py-1.5 rounded-md hover:bg-stone-100 transition-colors shrink-0">
                      Request shift
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        )}
      </div>

      <div>
        <h2 className="text-sm font-bold tracking-tight mb-2">Shift history — completed, this month</h2>
        {rows.length === 0 ? (
          <div className="text-sm text-stone-400 bg-white border border-dashed border-stone-300 rounded-lg p-4 text-center">
            No completed shifts yet this month.
          </div>
        ) : (
          <div className="bg-white border border-stone-200 rounded-lg overflow-x-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="bg-stone-100 text-[11px] font-mono uppercase tracking-wide text-stone-500 text-left">
                  <th className="px-3 py-2">Date</th>
                  <th className="px-3 py-2">Time</th>
                  <th className="px-3 py-2 text-right">Gross</th>
                  <th className="px-3 py-2 text-right">Break</th>
                  <th className="px-3 py-2 text-right">Paid</th>
                  <th className="px-3 py-2 text-right">Rate</th>
                  <th className="px-3 py-2 text-right">Payout</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-stone-100 font-mono">
                {rows.map(({ shift, pay }) => (
                  <tr key={shift.id}>
                    <td className="px-3 py-2 whitespace-nowrap">{fmtDate(shift.start_time)}</td>
                    <td className="px-3 py-2 whitespace-nowrap text-stone-500">{fmtTime(shift.start_time)}–{fmtTime(shift.end_time)}</td>
                    <td className="px-3 py-2 text-right">{pay.grossHours.toFixed(2)}h</td>
                    <td className="px-3 py-2 text-right text-stone-500">{pay.breakHours.toFixed(2)}h</td>
                    <td className="px-3 py-2 text-right">{pay.paidHours.toFixed(2)}h</td>
                    <td className="px-3 py-2 text-right">{money(employee.hourly_rate)}</td>
                    <td className="px-3 py-2 text-right font-semibold text-emerald-700">{money(pay.totalPay)}</td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="border-t-2 border-stone-300 font-mono font-bold">
                  <td colSpan={4} className="px-3 py-2 text-right text-xs text-stone-500 uppercase tracking-wide">Total</td>
                  <td className="px-3 py-2 text-right">{totalHours.toFixed(2)}h</td>
                  <td></td>
                  <td className="px-3 py-2 text-right text-emerald-700">{money(totalEarnings)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </div>

      {summary && (
        <ShiftSummaryModal summary={summary} employee={employee} onClose={() => setSummary(null)} />
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Popup shown the moment an employee clocks out — the shift breakdown
// ---------------------------------------------------------------------------
function ShiftSummaryModal({ summary, employee, onClose }) {
  const { shift, pay, pending, reason } = summary;
  return (
    <div className="fixed inset-0 bg-stone-900/50 flex items-center justify-center p-4 z-50" onClick={onClose}>
      <div className="bg-white rounded-xl w-full max-w-sm p-5" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-1">
          <h2 className="font-bold text-sm tracking-tight flex items-center gap-1.5">
            <ShieldCheck className="w-4 h-4 text-emerald-600" /> Shift complete
          </h2>
          <button onClick={onClose} className="text-stone-400 hover:text-stone-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <p className="text-xs text-stone-500 mb-4">{shift.role_required} · {fmtDate(shift.start_time)}</p>

        <div className="space-y-2 font-mono text-sm">
          <Row label="Start time" value={fmtTime(shift.clock_in || shift.start_time)} />
          <Row label="End time" value={fmtTime(shift.clock_out)} />
          <Row
            label="Break"
            value={
              shift.break_start && shift.break_end
                ? `${fmtTime(shift.break_start)} – ${fmtTime(shift.break_end)}`
                : `${shift.unpaid_break_minutes}m (standard)`
            }
          />
          <div className="border-t border-stone-200 my-2"></div>
          <Row label="Gross hours" value={`${pay.grossHours.toFixed(2)}h`} />
          <Row label="Break deducted" value={`${pay.breakHours.toFixed(2)}h`} />
          <Row label="Paid hours" value={`${pay.paidHours.toFixed(2)}h`} />
          <Row label="Hourly rate" value={money(employee.hourly_rate)} />
          <div className="border-t border-stone-200 my-2"></div>
          <Row label="Total pay" value={money(pay.totalPay)} bold highlight />
        </div>

        {pending ? (
          <div className="mt-4 bg-sky-50 border border-sky-200 rounded-md p-3">
            <p className="text-xs text-sky-800">
              You clocked out after your scheduled end time. This total includes the extra time — it's{" "}
              <span className="font-semibold">pending your manager's approval</span> before it's confirmed.
              {reason && <> Reason given: "{reason}"</>}
            </p>
          </div>
        ) : (
          <div className="mt-4 bg-emerald-50 border border-emerald-200 rounded-md p-3">
            <p className="text-xs text-emerald-800">This shift is confirmed and added to your earnings.</p>
          </div>
        )}

        <button onClick={onClose} className="w-full bg-stone-900 text-white text-sm font-medium py-2.5 rounded-md hover:bg-stone-800 transition-colors mt-4">
          Done
        </button>
      </div>
    </div>
  );
}

function Row({ label, value, bold, highlight }) {
  return (
    <div className="flex items-center justify-between">
      <span className="text-stone-500 text-xs uppercase tracking-wide">{label}</span>
      <span className={`${bold ? "font-bold" : ""} ${highlight ? "text-emerald-700 text-base" : ""}`}>{value}</span>
    </div>
  );
}