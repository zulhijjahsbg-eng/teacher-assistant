import React, { useState, useEffect, useRef } from 'react';
import { initializeApp } from 'firebase/app';
import {
  getAuth,
  signInWithEmailAndPassword,
  signOut,
  onAuthStateChanged,
  updatePassword,
  sendPasswordResetEmail
} from 'firebase/auth';
import {
  getFirestore,
  doc,
  setDoc,
  onSnapshot
} from 'firebase/firestore';
import {
  LayoutDashboard,
  Database,
  CheckSquare,
  BookOpen,
  HeartHandshake,
  Award,
  ClipboardList,
  TrendingUp,
  FileSpreadsheet,
  Settings,
  Plus,
  Trash2,
  Edit3,
  Download,
  Upload,
  Sparkles,
  FileText,
  Save,
  X,
  Menu,
  Users,
  CheckCircle2,
  AlertCircle,
  LogOut,
  Lock,
  User,
  Eye,
  EyeOff
} from 'lucide-react';

// ============================================================================
// FIREBASE INITIALIZATION
// ============================================================================
const firebaseConfig = {
  apiKey: "AIzaSyCzN0tHW9bU2RvT1QIJHHAf8pL6XUrhaDA",
  authDomain: "adm-guru-dalam-kelas.firebaseapp.com",
  projectId: "adm-guru-dalam-kelas",
  storageBucket: "adm-guru-dalam-kelas.firebasestorage.app",
  messagingSenderId: "843898354176",
  appId: "1:843898354176:web:24397a36910dacafc9b6e5",
  measurementId: "G-1LW4Q0R9P3"
};

const firebaseApp = initializeApp(firebaseConfig);
const auth = getAuth(firebaseApp);
const db = getFirestore(firebaseApp);
const APP_ID = firebaseConfig.projectId || 'adm-guru-dalam-kelas';
const USERNAME_DOMAIN = '@madrasah.local';

// ============================================================================
// HELPER UTILITIES (DATE, EXCEL .XLSX, PDF .PDF, AI ASSIST)
// ============================================================================
function todayISO() {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

function loadScriptOnce(src) {
  return new Promise((resolve, reject) => {
    const existing = document.querySelector(`script[src="${src}"]`);
    if (existing) {
      if (existing.getAttribute('data-loaded') === 'true') return resolve();
      existing.addEventListener('load', () => resolve());
      existing.addEventListener('error', () => reject(new Error('Failed to load script')));
      return;
    }
    const script = document.createElement('script');
    script.src = src;
    script.async = true;
    script.onload = () => {
      script.setAttribute('data-loaded', 'true');
      resolve();
    };
    script.onerror = () => reject(new Error(`Failed to load ${src}`));
    document.head.appendChild(script);
  });
}

async function exportTableToExcel(filename, sheetName, headers, rows) {
  await loadScriptOnce('https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js');
  const XLSX = window.XLSX;
  const aoa = [headers, ...rows];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName || 'Data');
  const safeName = filename.endsWith('.xlsx') ? filename : `${filename}.xlsx`;
  XLSX.writeFile(wb, safeName);
}

async function exportTableToPDF(filename, title, headers, rows) {
  await loadScriptOnce('https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js');
  await loadScriptOnce('https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js');
  const { jsPDF } = window.jspdf;
  const isLandscape = headers.length > 6;
  const docPDF = new jsPDF({ orientation: isLandscape ? 'landscape' : 'portrait', unit: 'pt', format: 'a4' });

  docPDF.setFontSize(14);
  docPDF.setTextColor(15, 41, 74);
  docPDF.text(title, 40, 40);

  docPDF.autoTable({
    startY: 56,
    head: [headers],
    body: rows.length > 0 ? rows : [headers.map(() => '-')],
    styles: { fontSize: 8, cellPadding: 4 },
    headStyles: { fillColor: [15, 41, 74], textColor: 255, fontStyle: 'bold' },
    alternateRowStyles: { fillColor: [248, 250, 252] }
  });

  const safeName = filename.endsWith('.pdf') ? filename : `${filename}.pdf`;
  docPDF.save(safeName);
}

async function callAIAssist(rawText, contextLabel) {
  const apiKey = import.meta.env?.VITE_GEMINI_API_KEY || '';
  if (!apiKey) {
    throw new Error('API Key belum terbaca di Vercel');
  }
  const apiUrl = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${apiKey}`;
  const prompt = `Rapikan redaksi kalimat berikut untuk keperluan ${contextLabel} administrasi guru madrasah. Gunakan bahasa Indonesia yang formal, objektif, dan profesional tanpa mengarang fakta baru. Kembalikan HANYA 1 kalimat hasil perbaikan terbaik saja tanpa pengantar, tanpa daftar opsi/pilihan, dan tanpa tanda kutip.\n\nTeks asli:\n${rawText}`;

  const response = await fetch(apiUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] })
  });
  if (!response.ok) {
    let detail = `HTTP ${response.status}`;
    try {
      const errData = await response.json();
      detail = errData?.error?.message || detail;
    } catch {
      // Abaikan jika body bukan JSON
    }
    throw new Error(`AI Assist gagal: ${detail}`);
  }
  const data = await response.json();
  const text = data?.candidates?.[0]?.content?.parts?.[0]?.text;
  if (!text) throw new Error('Empty AI response');
  return text.trim().replace(/^["']|["']$/g, '');
}

// ============================================================================
// MAIN APP (WITH FIREBASE AUTH & FIRESTORE SYNC)
// ============================================================================
export default function App() {
  const [user, setUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [cloudLoaded, setCloudLoaded] = useState(false);

  const [activeMenu, setActiveMenu] = useState('dashboard');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [toast, setToast] = useState(null);

  const showToast = (message, type = 'success') => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 3200);
  };

  // App State
  const [profile, setProfile] = useState({
    teacherName: 'Nama Guru',
    nip: '',
    nuptk: '',
    schoolName: 'Madrasah Aliyah / MTs',
    role: 'Guru Mata Pelajaran',
    academicYear: '2026/2027',
    semester: 'Ganjil'
  });

  const [classes, setClasses] = useState([]);
  const [subjects, setSubjects] = useState([]);
  const [students, setStudents] = useState([]);
  const [schedules, setSchedules] = useState([]);
  const [attendanceSessions, setAttendanceSessions] = useState([]);
  const [journals, setJournals] = useState([]);
  const [observations, setObservations] = useState([]);
  const [assessments, setAssessments] = useState([]);
  const [assignments, setAssignments] = useState([]);
  const [developments, setDevelopments] = useState([]);

  // 1. Auth Listener
  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (currentUser) => {
      setUser(currentUser);
      setAuthLoading(false);
      if (!currentUser) {
        setCloudLoaded(false);
      }
    });
    return () => unsubscribe();
  }, []);

  // 2. Firestore Realtime Sync (per user)
  useEffect(() => {
    if (!user) return;
    const stateRef = doc(db, 'artifacts', APP_ID, 'users', user.uid, 'data', 'state');
    const unsubscribe = onSnapshot(
      stateRef,
      (snap) => {
        if (snap.exists()) {
          const data = snap.data();
          if (data.profile) setProfile(data.profile);
          if (Array.isArray(data.classes)) setClasses(data.classes);
          if (Array.isArray(data.subjects)) setSubjects(data.subjects);
          if (Array.isArray(data.students)) setStudents(data.students);
          if (Array.isArray(data.schedules)) setSchedules(data.schedules);
          if (Array.isArray(data.attendanceSessions)) setAttendanceSessions(data.attendanceSessions);
          if (Array.isArray(data.journals)) setJournals(data.journals);
          if (Array.isArray(data.observations)) setObservations(data.observations);
          if (Array.isArray(data.assessments)) setAssessments(data.assessments);
          if (Array.isArray(data.assignments)) setAssignments(data.assignments);
          if (Array.isArray(data.developments)) setDevelopments(data.developments);
        }
        setCloudLoaded(true);
      },
      () => {
        setCloudLoaded(true);
        showToast('Gagal menyinkronkan data dari cloud', 'error');
      }
    );
    return () => unsubscribe();
  }, [user]);

  // 3. Auto-save changes to Firestore
  const saveTimerRef = useRef(null);
  useEffect(() => {
    if (!user || !cloudLoaded) return;
    if (saveTimerRef.current) clearTimeout(saveTimerRef.current);
    saveTimerRef.current = setTimeout(async () => {
      try {
        const stateRef = doc(db, 'artifacts', APP_ID, 'users', user.uid, 'data', 'state');
        await setDoc(
          stateRef,
          {
            profile,
            classes,
            subjects,
            students,
            schedules,
            attendanceSessions,
            journals,
            observations,
            assessments,
            assignments,
            developments,
            updatedAt: new Date().toISOString()
          },
          { merge: true }
        );
      } catch {
        // Silent retry on next update
      }
    }, 600);
    return () => {
      if (saveTimerRef.current) clearTimeout(saveTimerRef.current);
    };
  }, [
    user,
    cloudLoaded,
    profile,
    classes,
    subjects,
    students,
    schedules,
    attendanceSessions,
    journals,
    observations,
    assessments,
    assignments,
    developments
  ]);

  const handleLogout = async () => {
    await signOut(auth);
    showToast('Berhasil keluar');
  };

  if (authLoading) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center text-[#0f294a] font-medium">
        Memuat aplikasi...
      </div>
    );
  }

  if (!user) {
    return <LoginView showToast={showToast} toast={toast} />;
  }

  const navItems = [
    { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
    { id: 'master', label: 'Data Master', icon: Database },
    { id: 'attendance', label: 'Absensi', icon: CheckSquare },
    { id: 'journal', label: 'Jurnal Mengajar', icon: BookOpen },
    { id: 'observation', label: 'Observasi Sikap', icon: HeartHandshake },
    { id: 'grades', label: 'Nilai Siswa', icon: Award },
    { id: 'assignments', label: 'Catatan Tugas', icon: ClipboardList },
    { id: 'development', label: 'Perkembangan Siswa', icon: TrendingUp },
    { id: 'reports', label: 'Laporan & Rekap', icon: FileSpreadsheet },
    { id: 'settings', label: 'Pengaturan', icon: Settings }
  ];

  const handleNavClick = (id) => {
    setActiveMenu(id);
    setMobileMenuOpen(false);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 flex flex-col md:flex-row font-sans">
      {/* Toast Notification */}
      {toast && (
        <div
          className={`fixed top-4 right-4 z-50 flex items-center gap-2 px-4 py-3 rounded-lg shadow-lg text-white text-sm font-medium transition-all ${
            toast.type === 'error' ? 'bg-red-600' : 'bg-[#0f294a]'
          }`}
        >
          {toast.type === 'error' ? <AlertCircle className="w-4 h-4" /> : <CheckCircle2 className="w-4 h-4" />}
          <span>{toast.message}</span>
        </div>
      )}

      {/* Mobile Header */}
      <header className="md:hidden bg-[#0f294a] text-white px-4 py-3 flex items-center justify-between sticky top-0 z-30 shadow">
        <div>
          <h1 className="font-bold text-base leading-tight">Teacher Assistant</h1>
          <p className="text-[11px] text-blue-200">{profile.schoolName}</p>
        </div>
        <button
          onClick={() => setMobileMenuOpen(!mobileMenuOpen)}
          className="p-2 rounded-lg hover:bg-white/10"
          aria-label="Menu"
        >
          {mobileMenuOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
        </button>
      </header>

      {/* Sidebar */}
      <aside
        className={`${
          mobileMenuOpen ? 'block' : 'hidden'
        } md:block md:w-64 bg-[#0f294a] text-white flex-shrink-0 md:sticky md:top-0 md:h-screen overflow-y-auto z-20`}
      >
        <div className="hidden md:block p-5 border-b border-white/10">
          <h1 className="text-lg font-bold tracking-tight">Teacher Assistant</h1>
          <p className="text-xs text-blue-200 mt-0.5">Personal Teacher Administration</p>
        </div>
        <nav className="p-3 space-y-1">
          {navItems.map((item) => {
            const Icon = item.icon;
            const active = activeMenu === item.id;
            return (
              <button
                key={item.id}
                onClick={() => handleNavClick(item.id)}
                className={`w-full flex items-center gap-3 px-3 py-2.5 rounded-lg text-sm font-medium transition-colors ${
                  active ? 'bg-blue-600 text-white shadow-sm' : 'text-blue-100 hover:bg-white/10'
                }`}
              >
                <Icon className="w-4 h-4" />
                <span>{item.label}</span>
              </button>
            );
          })}
        </nav>
        <div className="p-4 mt-4 border-t border-white/10 text-xs text-blue-200 space-y-2">
          <div>
            <div className="font-semibold text-white truncate">{profile.teacherName}</div>
            <div>TA {profile.academicYear} • {profile.semester}</div>
          </div>
          <button
            onClick={handleLogout}
            className="w-full flex items-center justify-center gap-1.5 py-2 rounded-lg bg-white/10 hover:bg-red-600/80 text-white font-medium transition-colors"
          >
            <LogOut className="w-3.5 h-3.5" /> Keluar
          </button>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 p-4 md:p-6 max-w-7xl w-full mx-auto">
        {activeMenu === 'dashboard' && (
          <DashboardView
            profile={profile}
            classes={classes}
            subjects={subjects}
            students={students}
            attendanceSessions={attendanceSessions}
            journals={journals}
            onNavigate={handleNavClick}
          />
        )}
        {activeMenu === 'master' && (
          <MasterDataView
            classes={classes}
            setClasses={setClasses}
            subjects={subjects}
            setSubjects={setSubjects}
            students={students}
            setStudents={setStudents}
            schedules={schedules}
            setSchedules={setSchedules}
            showToast={showToast}
          />
        )}
        {activeMenu === 'attendance' && (
          <AttendanceView
            classes={classes}
            subjects={subjects}
            students={students}
            attendanceSessions={attendanceSessions}
            setAttendanceSessions={setAttendanceSessions}
            showToast={showToast}
          />
        )}
        {activeMenu === 'journal' && (
          <JournalView
            classes={classes}
            subjects={subjects}
            attendanceSessions={attendanceSessions}
            journals={journals}
            setJournals={setJournals}
            showToast={showToast}
          />
        )}
        {activeMenu === 'observation' && (
          <ObservationView
            classes={classes}
            students={students}
            observations={observations}
            setObservations={setObservations}
            showToast={showToast}
          />
        )}
        {activeMenu === 'grades' && (
          <GradesView
            classes={classes}
            subjects={subjects}
            students={students}
            assessments={assessments}
            setAssessments={setAssessments}
            showToast={showToast}
          />
        )}
        {activeMenu === 'assignments' && (
          <AssignmentsView
            classes={classes}
            subjects={subjects}
            students={students}
            assignments={assignments}
            setAssignments={setAssignments}
            showToast={showToast}
          />
        )}
        {activeMenu === 'development' && (
          <DevelopmentView
            classes={classes}
            students={students}
            developments={developments}
            setDevelopments={setDevelopments}
            showToast={showToast}
          />
        )}
        {activeMenu === 'reports' && (
          <ReportsView
            profile={profile}
            attendanceSessions={attendanceSessions}
            journals={journals}
            observations={observations}
            assessments={assessments}
            assignments={assignments}
            developments={developments}
            showToast={showToast}
          />
        )}
        {activeMenu === 'settings' && (
          <SettingsView profile={profile} setProfile={setProfile} user={user} showToast={showToast} />
        )}
      </main>
    </div>
  );
}

// ============================================================================
// LOGIN VIEW (USERNAME + PASSWORD)
// ============================================================================
function LoginView({ showToast, toast }) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [loading, setLoading] = useState(false);

  const handleSubmit = async (e) => {
    e.preventDefault();
    const cleanUser = username.trim().toLowerCase();
    if (!cleanUser || !password) {
      showToast('Masukkan username dan password', 'error');
      return;
    }
    const email = cleanUser.includes('@') ? cleanUser : `${cleanUser}${USERNAME_DOMAIN}`;
    setLoading(true);
    try {
      await signInWithEmailAndPassword(auth, email, password);
    } catch {
      showToast('Username atau password salah', 'error');
    } finally {
      setLoading(false);
    }
  };

  const handleForgotPassword = async () => {
    const cleanUser = username.trim().toLowerCase();
    if (!cleanUser) {
      showToast('Masukkan username atau email terlebih dahulu', 'error');
      return;
    }
    if (!cleanUser.includes('@')) {
      showToast('Akun username hanya bisa di-reset oleh Admin melalui Firebase Console', 'error');
      return;
    }
    try {
      await sendPasswordResetEmail(auth, cleanUser);
      showToast('Link reset password telah dikirim ke email Anda');
    } catch {
      showToast('Gagal mengirim link reset password. Pastikan email terdaftar.', 'error');
    }
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-[#0f294a] via-slate-900 to-blue-950 flex items-center justify-center p-4">
      {toast && (
        <div
          className={`fixed top-4 right-4 z-50 flex items-center gap-2 px-4 py-3 rounded-lg shadow-lg text-white text-sm font-medium ${
            toast.type === 'error' ? 'bg-red-600' : 'bg-emerald-600'
          }`}
        >
          {toast.type === 'error' ? <AlertCircle className="w-4 h-4" /> : <CheckCircle2 className="w-4 h-4" />}
          <span>{toast.message}</span>
        </div>
      )}
      <div className="w-full max-w-md bg-white rounded-2xl shadow-2xl p-6 md:p-8 space-y-6">
        <div className="text-center space-y-1">
          <div className="w-12 h-12 mx-auto rounded-xl bg-[#0f294a] text-white flex items-center justify-center mb-3">
            <BookOpen className="w-6 h-6" />
          </div>
          <h1 className="text-2xl font-bold text-[#0f294a]">Teacher Assistant</h1>
          <p className="text-xs text-slate-500">Administrasi Guru dalam Kelas • Login Akun Guru</p>
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Username</label>
            <div className="relative">
              <User className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
              <input
                type="text"
                placeholder="Contoh: ahmad"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                className="w-full border border-slate-300 rounded-lg pl-9 pr-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
              />
            </div>
          </div>
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Password</label>
            <div className="relative">
              <Lock className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
              <input
                type={showPassword ? 'text' : 'password'}
                placeholder="Masukkan password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                className="w-full border border-slate-300 rounded-lg pl-9 pr-10 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
              />
              <button
                type="button"
                onClick={() => setShowPassword(!showPassword)}
                className="absolute right-3 top-2.5 text-slate-400 hover:text-slate-600"
                aria-label={showPassword ? 'Sembunyikan password' : 'Lihat password'}
              >
                {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
              </button>
            </div>
            <div className="flex justify-end mt-1.5">
              <button
                type="button"
                onClick={handleForgotPassword}
                className="text-xs font-medium text-blue-700 hover:underline"
              >
                Lupa Password?
              </button>
            </div>
          </div>
          <button
            type="submit"
            disabled={loading}
            className="w-full py-2.5 bg-[#0f294a] hover:bg-blue-900 text-white text-sm font-semibold rounded-lg transition-colors disabled:opacity-60"
          >
            {loading ? 'Memeriksa...' : 'Masuk ke Aplikasi'}
          </button>
        </form>
        <p className="text-[11px] text-center text-slate-400">
          Akun dibuat oleh Admin. Anda dapat mengubah password di menu Pengaturan setelah masuk.
        </p>
      </div>
    </div>
  );
}

// ============================================================================
// 1. DASHBOARD VIEW
// ============================================================================
function DashboardView({ profile, classes, subjects, students, attendanceSessions, journals, onNavigate }) {
  const stats = [
    { label: 'Total Kelas', value: classes.length, icon: Database, color: 'bg-blue-50 text-blue-700', menu: 'master' },
    { label: 'Mata Pelajaran', value: subjects.length, icon: BookOpen, color: 'bg-indigo-50 text-indigo-700', menu: 'master' },
    { label: 'Total Siswa', value: students.length, icon: Users, color: 'bg-emerald-50 text-emerald-700', menu: 'master' },
    { label: 'Sesi Absensi', value: attendanceSessions.length, icon: CheckSquare, color: 'bg-amber-50 text-amber-700', menu: 'attendance' },
    { label: 'Jurnal Mengajar', value: journals.length, icon: ClipboardList, color: 'bg-purple-50 text-purple-700', menu: 'journal' }
  ];

  return (
    <div className="space-y-6">
      <div className="bg-gradient-to-r from-[#0f294a] to-blue-800 rounded-2xl p-6 text-white shadow-sm">
        <p className="text-xs text-blue-200 uppercase tracking-wider font-semibold">Selamat Datang</p>
        <h2 className="text-2xl font-bold mt-1">{profile.teacherName}</h2>
        <p className="text-sm text-blue-100 mt-1">
          {profile.schoolName} • TA {profile.academicYear} • Semester {profile.semester}
        </p>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-4">
        {stats.map((s) => {
          const Icon = s.icon;
          return (
            <button
              key={s.label}
              onClick={() => onNavigate(s.menu)}
              className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm hover:shadow-md transition-shadow text-left space-y-2"
            >
              <div className={`w-9 h-9 rounded-lg flex items-center justify-center ${s.color}`}>
                <Icon className="w-5 h-5" />
              </div>
              <div className="text-2xl font-bold text-[#0f294a]">{s.value}</div>
              <div className="text-xs font-medium text-slate-500">{s.label}</div>
            </button>
          );
        })}
      </div>

      <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm">
        <h3 className="font-bold text-[#0f294a] mb-3">Akses Cepat</h3>
        <div className="flex flex-wrap gap-2">
          <button onClick={() => onNavigate('attendance')} className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg hover:bg-blue-900">
            + Input Absensi
          </button>
          <button onClick={() => onNavigate('journal')} className="px-4 py-2 bg-blue-600 text-white text-sm font-medium rounded-lg hover:bg-blue-700">
            + Tulis Jurnal Mengajar
          </button>
          <button onClick={() => onNavigate('grades')} className="px-4 py-2 bg-emerald-600 text-white text-sm font-medium rounded-lg hover:bg-emerald-700">
            + Input Nilai Siswa
          </button>
          <button onClick={() => onNavigate('reports')} className="px-4 py-2 bg-slate-100 text-slate-700 text-sm font-medium rounded-lg hover:bg-slate-200">
            Lihat Laporan & Rekap
          </button>
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// 2. DATA MASTER VIEW (KELAS, MATA PELAJARAN, SISWA + EXCEL .XLSX)
// ============================================================================
function MasterDataView({ classes, setClasses, subjects, setSubjects, students, setStudents, showToast }) {
  const [tab, setTab] = useState('students');
  const [className, setClassName] = useState('');
  const [subjectName, setSubjectName] = useState('');

  // Student form state
  const [nis, setNis] = useState('');
  const [studentName, setStudentName] = useState('');
  const [studentClassId, setStudentClassId] = useState('');
  const [gender, setGender] = useState('L');
  const [editingStudentId, setEditingStudentId] = useState(null);

  // Bulk paste state
  const [showBulkPaste, setShowBulkPaste] = useState(false);
  const [bulkClassId, setBulkClassId] = useState('');
  const [bulkText, setBulkText] = useState('');
  const fileInputRef = useRef(null);

  const handleAddClass = (e) => {
    e.preventDefault();
    if (!className.trim()) return;
    setClasses([...classes, { id: Date.now().toString(), name: className.trim() }]);
    setClassName('');
    showToast('Kelas berhasil ditambahkan');
  };

  const handleAddSubject = (e) => {
    e.preventDefault();
    if (!subjectName.trim()) return;
    setSubjects([...subjects, { id: Date.now().toString(), name: subjectName.trim() }]);
    setSubjectName('');
    showToast('Mata pelajaran berhasil ditambahkan');
  };

  const handleSaveStudent = (e) => {
    e.preventDefault();
    if (!studentName.trim() || !studentClassId) {
      showToast('Nama siswa dan kelas wajib diisi', 'error');
      return;
    }
    const cls = classes.find((c) => c.id === studentClassId);
    if (editingStudentId) {
      setStudents(
        students.map((s) =>
          s.id === editingStudentId
            ? { ...s, nis: nis.trim(), name: studentName.trim(), classId: studentClassId, className: cls?.name || '', gender }
            : s
        )
      );
      setEditingStudentId(null);
      showToast('Data siswa berhasil diperbarui');
    } else {
      if (nis.trim() && students.some((s) => s.nis && s.nis === nis.trim())) {
        showToast('Peringatan: NIS/NISN sudah ada!', 'error');
        return;
      }
      setStudents([
        ...students,
        {
          id: Date.now().toString(),
          nis: nis.trim(),
          name: studentName.trim(),
          classId: studentClassId,
          className: cls?.name || '',
          gender
        }
      ]);
      showToast('Siswa berhasil ditambahkan');
    }
    setNis('');
    setStudentName('');
  };

  const handleEditStudent = (s) => {
    setEditingStudentId(s.id);
    setNis(s.nis || '');
    setStudentName(s.name || '');
    setStudentClassId(s.classId || '');
    setGender(s.gender || 'L');
  };

  const handleDownloadTemplate = async () => {
    try {
      const sampleClass = classes[0]?.name || 'X IPA 1';
      await exportTableToExcel(
        'template_data_siswa.xlsx',
        'Data Siswa',
        ['NIS/NISN', 'Nama Lengkap', 'Kelas', 'Jenis Kelamin (L/P)'],
        [
          ['1001', 'Ahmad Fauzi', sampleClass, 'L'],
          ['1002', 'Siti Aisyah', sampleClass, 'P']
        ]
      );
      showToast('Template Excel (.xlsx) berhasil diunduh');
    } catch {
      showToast('Gagal mengunduh template Excel', 'error');
    }
  };

  const handleUploadExcel = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      await loadScriptOnce('https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js');
      const XLSX = window.XLSX;
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
      if (rows.length < 2) {
        showToast('Tidak ada data siswa yang terbaca pada file', 'error');
        return;
      }
      const existingNis = new Set(students.map((s) => String(s.nis || '').trim()).filter(Boolean));
      const newStudents = [];
      let updatedClasses = [...classes];

      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r || (!r[0] && !r[1])) continue;
        const rNis = String(r[0] || '').trim();
        const rName = String(r[1] || '').trim();
        const rClass = String(r[2] || '').trim();
        const rGender = String(r[3] || 'L').trim().toUpperCase().startsWith('P') ? 'P' : 'L';
        if (!rName) continue;
        if (rNis && existingNis.has(rNis)) continue;
        if (rNis) existingNis.add(rNis);

        let cls = updatedClasses.find((c) => c.name.toLowerCase() === rClass.toLowerCase());
        if (!cls && rClass) {
          cls = { id: `cls_${Date.now()}_${i}`, name: rClass };
          updatedClasses.push(cls);
        }
        newStudents.push({
          id: `std_${Date.now()}_${i}`,
          nis: rNis,
          name: rName,
          classId: cls?.id || '',
          className: cls?.name || rClass,
          gender: rGender
        });
      }

      if (newStudents.length === 0) {
        showToast('Tidak ada data siswa baru (atau semua NIS duplikat)', 'error');
      } else {
        setClasses(updatedClasses);
        setStudents([...students, ...newStudents]);
        showToast(`${newStudents.length} siswa berhasil diimpor dari Excel`);
      }
    } catch {
      showToast('Gagal membaca file Excel. Pastikan format .xlsx / .xls / .csv valid', 'error');
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleBulkPasteSave = () => {
    if (!bulkClassId || !bulkText.trim()) {
      showToast('Pilih kelas dan tempel daftar nama siswa', 'error');
      return;
    }
    const cls = classes.find((c) => c.id === bulkClassId);
    const lines = bulkText.split('\n').map((l) => l.trim()).filter(Boolean);
    const added = lines.map((line, i) => ({
      id: `bulk_${Date.now()}_${i}`,
      nis: '',
      name: line,
      classId: bulkClassId,
      className: cls?.name || '',
      gender: 'L'
    }));
    setStudents([...students, ...added]);
    setBulkText('');
    setShowBulkPaste(false);
    showToast(`${added.length} siswa berhasil ditambahkan sekaligus`);
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h2 className="text-xl font-bold text-[#0f294a]">Data Master</h2>
        <div className="flex bg-white border border-slate-200 rounded-lg p-1 gap-1">
          {[
            { id: 'students', label: 'Data Siswa' },
            { id: 'classes', label: 'Data Kelas' },
            { id: 'subjects', label: 'Mata Pelajaran' }
          ].map((t) => (
            <button
              key={t.id}
              onClick={() => setTab(t.id)}
              className={`px-3 py-1.5 text-sm font-medium rounded-md ${
                tab === t.id ? 'bg-[#0f294a] text-white' : 'text-slate-600 hover:bg-slate-100'
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>
      </div>

      {/* DATA KELAS */}
      {tab === 'classes' && (
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
          <form onSubmit={handleAddClass} className="flex gap-2">
            <input
              type="text"
              placeholder="Contoh: X IPA 1"
              value={className}
              onChange={(e) => setClassName(e.target.value)}
              className="flex-1 border border-slate-300 rounded-lg px-3 py-2 text-sm"
            />
            <button type="submit" className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg flex items-center gap-1.5">
              <Plus className="w-4 h-4" /> Tambah Kelas
            </button>
          </form>
          <div className="divide-y divide-slate-100">
            {classes.length === 0 && <p className="text-sm text-slate-500 py-4 text-center">Belum ada data kelas.</p>}
            {classes.map((c) => (
              <div key={c.id} className="py-2.5 flex items-center justify-between">
                <span className="font-medium text-slate-800">{c.name}</span>
                <button
                  onClick={() => setClasses(classes.filter((x) => x.id !== c.id))}
                  className="text-red-600 hover:bg-red-50 p-1.5 rounded-lg"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* DATA MATA PELAJARAN */}
      {tab === 'subjects' && (
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
          <form onSubmit={handleAddSubject} className="flex gap-2">
            <input
              type="text"
              placeholder="Contoh: Bahasa Inggris"
              value={subjectName}
              onChange={(e) => setSubjectName(e.target.value)}
              className="flex-1 border border-slate-300 rounded-lg px-3 py-2 text-sm"
            />
            <button type="submit" className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg flex items-center gap-1.5">
              <Plus className="w-4 h-4" /> Tambah Mapel
            </button>
          </form>
          <div className="divide-y divide-slate-100">
            {subjects.length === 0 && <p className="text-sm text-slate-500 py-4 text-center">Belum ada data mata pelajaran.</p>}
            {subjects.map((s) => (
              <div key={s.id} className="py-2.5 flex items-center justify-between">
                <span className="font-medium text-slate-800">{s.name}</span>
                <button
                  onClick={() => setSubjects(subjects.filter((x) => x.id !== s.id))}
                  className="text-red-600 hover:bg-red-50 p-1.5 rounded-lg"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* DATA SISWA */}
      {tab === 'students' && (
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              onClick={handleDownloadTemplate}
              className="px-3 py-2 bg-emerald-600 text-white text-sm font-medium rounded-lg flex items-center gap-1.5 hover:bg-emerald-700"
            >
              <Download className="w-4 h-4" /> Download Template Excel
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleUploadExcel}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="px-3 py-2 bg-blue-600 text-white text-sm font-medium rounded-lg flex items-center gap-1.5 hover:bg-blue-700"
            >
              <Upload className="w-4 h-4" /> Upload Template Excel
            </button>
            <button
              type="button"
              onClick={() => setShowBulkPaste(!showBulkPaste)}
              className="px-3 py-2 bg-slate-100 text-slate-700 text-sm font-medium rounded-lg flex items-center gap-1.5 hover:bg-slate-200"
            >
              <Users className="w-4 h-4" /> Tambah Banyak Siswa
            </button>
          </div>

          {showBulkPaste && (
            <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-3">
              <div className="flex items-center justify-between">
                <h4 className="font-semibold text-sm text-[#0f294a]">Tambah Massal (Copy-Paste Nama Siswa)</h4>
                <button onClick={() => setShowBulkPaste(false)} className="text-slate-500 hover:text-slate-800">
                  <X className="w-4 h-4" />
                </button>
              </div>
              <select
                value={bulkClassId}
                onChange={(e) => setBulkClassId(e.target.value)}
                className="w-full md:w-64 border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white"
              >
                <option value="">-- Pilih Kelas Tujuan --</option>
                {classes.map((c) => (
                  <option key={c.id} value={c.id}>{c.name}</option>
                ))}
              </select>
              <textarea
                rows={4}
                placeholder="Tempel daftar nama siswa di sini (satu nama per baris)"
                value={bulkText}
                onChange={(e) => setBulkText(e.target.value)}
                className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white"
              />
              <button
                type="button"
                onClick={handleBulkPasteSave}
                className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg"
              >
                Simpan Semua Siswa
              </button>
            </div>
          )}

          <form onSubmit={handleSaveStudent} className="grid grid-cols-1 md:grid-cols-5 gap-2 pt-2 border-t border-slate-100">
            <input
              type="text"
              placeholder="NIS / NISN"
              value={nis}
              onChange={(e) => setNis(e.target.value)}
              className="border border-slate-300 rounded-lg px-3 py-2 text-sm"
            />
            <input
              type="text"
              placeholder="Nama Lengkap Siswa"
              value={studentName}
              onChange={(e) => setStudentName(e.target.value)}
              className="md:col-span-2 border border-slate-300 rounded-lg px-3 py-2 text-sm"
            />
            <select
              value={studentClassId}
              onChange={(e) => setStudentClassId(e.target.value)}
              className="border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white"
            >
              <option value="">-- Pilih Kelas --</option>
              {classes.map((c) => (
                <option key={c.id} value={c.id}>{c.name}</option>
              ))}
            </select>
            <div className="flex gap-1">
              <button type="submit" className="flex-1 bg-[#0f294a] text-white text-sm font-medium rounded-lg px-3 py-2">
                {editingStudentId ? 'Simpan Edit' : 'Tambah'}
              </button>
              {editingStudentId && (
                <button
                  type="button"
                  onClick={() => {
                    setEditingStudentId(null);
                    setNis('');
                    setStudentName('');
                  }}
                  className="px-3 py-2 bg-slate-200 text-slate-700 text-sm rounded-lg"
                >
                  Batal
                </button>
              )}
            </div>
          </form>

          <div className="overflow-x-auto">
            <table className="w-full text-sm border-collapse">
              <thead>
                <tr className="bg-[#0f294a] text-white text-left">
                  <th className="p-2.5 border border-slate-300">No</th>
                  <th className="p-2.5 border border-slate-300">NIS/NISN</th>
                  <th className="p-2.5 border border-slate-300">Nama Lengkap</th>
                  <th className="p-2.5 border border-slate-300">Kelas</th>
                  <th className="p-2.5 border border-slate-300 text-center">Aksi</th>
                </tr>
              </thead>
              <tbody>
                {students.length === 0 && (
                  <tr>
                    <td colSpan={5} className="text-center py-6 text-slate-500 border border-slate-200">
                      Belum ada data siswa.
                    </td>
                  </tr>
                )}
                {students.map((s, idx) => (
                  <tr key={s.id} className="hover:bg-slate-50">
                    <td className="p-2.5 border border-slate-200">{idx + 1}</td>
                    <td className="p-2.5 border border-slate-200">{s.nis || '-'}</td>
                    <td className="p-2.5 border border-slate-200 font-medium">{s.name}</td>
                    <td className="p-2.5 border border-slate-200">{s.className || classes.find((c) => c.id === s.classId)?.name || '-'}</td>
                    <td className="p-2.5 border border-slate-200 text-center">
                      <div className="inline-flex gap-1">
                        <button
                          onClick={() => handleEditStudent(s)}
                          className="p-1.5 text-blue-600 hover:bg-blue-50 rounded"
                          title="Edit"
                        >
                          <Edit3 className="w-4 h-4" />
                        </button>
                        <button
                          onClick={() => setStudents(students.filter((x) => x.id !== s.id))}
                          className="p-1.5 text-red-600 hover:bg-red-50 rounded"
                          title="Hapus"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}

// ============================================================================
// 3. ABSENSI VIEW
// ============================================================================
function AttendanceView({ classes, subjects, students, attendanceSessions, setAttendanceSessions, showToast }) {
  const [date, setDate] = useState(todayISO());
  const [classId, setClassId] = useState('');
  const [subjectId, setSubjectId] = useState('');
  const [period, setPeriod] = useState('1-2');
  const [records, setRecords] = useState({});
  const [editingId, setEditingId] = useState(null);

  const selectedClass = classes.find((c) => c.id === classId);
  const classStudents = students.filter(
    (s) =>
      (classId && s.classId === classId) ||
      (selectedClass && String(s.className || '').trim().toLowerCase() === selectedClass.name.trim().toLowerCase())
  );

  const markAllPresent = () => {
    const next = {};
    classStudents.forEach((s) => { next[s.id] = 'Hadir'; });
    setRecords(next);
  };

  const handleSave = () => {
    if (!classId || !subjectId || !date) {
      showToast('Pilih tanggal, kelas, dan mata pelajaran', 'error');
      return;
    }
    const counts = { Hadir: 0, Sakit: 0, Izin: 0, Alpa: 0, Terlambat: 0 };
    classStudents.forEach((s) => {
      const st = records[s.id] || 'Hadir';
      counts[st] = (counts[st] || 0) + 1;
    });
    const sessionData = {
      id: editingId || Date.now().toString(),
      date,
      classId,
      className: selectedClass?.name || '',
      subjectId,
      subjectName: subjects.find((x) => x.id === subjectId)?.name || '',
      period,
      records,
      counts
    };
    if (editingId) {
      setAttendanceSessions(attendanceSessions.map((a) => (a.id === editingId ? sessionData : a)));
      setEditingId(null);
      showToast('Absensi berhasil diperbarui');
    } else {
      setAttendanceSessions([sessionData, ...attendanceSessions]);
      showToast('Absensi berhasil disimpan');
    }
  };

  const handleEditSession = (a) => {
    setEditingId(a.id);
    setDate(a.date);
    setClassId(a.classId);
    setSubjectId(a.subjectId);
    setPeriod(a.period);
    setRecords(a.records || {});
  };

  return (
    <div className="space-y-5">
      <h2 className="text-xl font-bold text-[#0f294a]">Absensi Siswa</h2>
      <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
        <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
          <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          <select value={classId} onChange={(e) => setClassId(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white">
            <option value="">-- Pilih Kelas --</option>
            {classes.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
          </select>
          <select value={subjectId} onChange={(e) => setSubjectId(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white">
            <option value="">-- Pilih Mapel --</option>
            {subjects.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
          <input type="text" placeholder="Jam ke (mis: 1-2)" value={period} onChange={(e) => setPeriod(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm" />
        </div>

        {classId && (
          <>
            <div className="flex flex-wrap gap-2">
              <button onClick={markAllPresent} className="px-3 py-1.5 bg-emerald-600 text-white text-sm font-medium rounded-lg">
                Hadir Semua
              </button>
              <button onClick={handleSave} className="px-4 py-1.5 bg-[#0f294a] text-white text-sm font-medium rounded-lg flex items-center gap-1.5">
                <Save className="w-4 h-4" /> {editingId ? 'Simpan Perubahan' : 'Simpan Absensi'}
              </button>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm border-collapse">
                <thead>
                  <tr className="bg-[#0f294a] text-white text-left">
                    <th className="p-2 border">No</th>
                    <th className="p-2 border">Nama Siswa</th>
                    <th className="p-2 border">Status Kehadiran</th>
                  </tr>
                </thead>
                <tbody>
                  {classStudents.length === 0 && (
                    <tr><td colSpan={3} className="p-4 text-center text-slate-500 border">Belum ada siswa di kelas ini.</td></tr>
                  )}
                  {classStudents.map((s, idx) => (
                    <tr key={s.id} className="hover:bg-slate-50">
                      <td className="p-2 border">{idx + 1}</td>
                      <td className="p-2 border font-medium">{s.name}</td>
                      <td className="p-2 border">
                        <div className="flex flex-wrap gap-1.5">
                          {['Hadir', 'Sakit', 'Izin', 'Alpa', 'Terlambat'].map((st) => (
                            <button
                              key={st}
                              type="button"
                              onClick={() => setRecords({ ...records, [s.id]: st })}
                              className={`px-2.5 py-1 rounded text-xs font-medium border ${
                                (records[s.id] || 'Hadir') === st
                                  ? 'bg-blue-600 text-white border-blue-600'
                                  : 'bg-white text-slate-600 border-slate-300'
                              }`}
                            >
                              {st}
                            </button>
                          ))}
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        )}
      </div>

      {/* Riwayat Absensi */}
      <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm">
        <h3 className="font-semibold text-[#0f294a] mb-3">Riwayat Absensi</h3>
        <div className="overflow-x-auto">
          <table className="w-full text-sm border-collapse">
            <thead>
              <tr className="bg-slate-100 text-slate-700 text-left">
                <th className="p-2 border">Tanggal</th>
                <th className="p-2 border">Kelas</th>
                <th className="p-2 border">Mapel</th>
                <th className="p-2 border">Jam Ke</th>
                <th className="p-2 border">Ringkasan (H/S/I/A/T)</th>
                <th className="p-2 border text-center">Aksi</th>
              </tr>
            </thead>
            <tbody>
              {attendanceSessions.length === 0 && (
                <tr><td colSpan={6} className="p-4 text-center text-slate-500 border">Belum ada riwayat absensi.</td></tr>
              )}
              {attendanceSessions.map((a) => (
                <tr key={a.id}>
                  <td className="p-2 border">{a.date}</td>
                  <td className="p-2 border">{a.className}</td>
                  <td className="p-2 border">{a.subjectName}</td>
                  <td className="p-2 border">{a.period}</td>
                  <td className="p-2 border">
                    H:{a.counts?.Hadir || 0} S:{a.counts?.Sakit || 0} I:{a.counts?.Izin || 0} A:{a.counts?.Alpa || 0} T:{a.counts?.Terlambat || 0}
                  </td>
                  <td className="p-2 border text-center">
                    <div className="inline-flex gap-1">
                      <button onClick={() => handleEditSession(a)} className="p-1.5 text-blue-600 hover:bg-blue-50 rounded" title="Edit">
                        <Edit3 className="w-4 h-4" />
                      </button>
                      <button
                        onClick={() => setAttendanceSessions(attendanceSessions.filter((x) => x.id !== a.id))}
                        className="p-1.5 text-red-600 hover:bg-red-50 rounded"
                        title="Hapus"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// 4. JURNAL MENGAJAR VIEW (11 KOLOM STANDAR MADRASAH + AI ASSIST)
// ============================================================================
function JournalView({ classes, subjects, attendanceSessions, journals, setJournals, showToast }) {
  const [date, setDate] = useState(todayISO());
  const [classId, setClassId] = useState('');
  const [subjectId, setSubjectId] = useState('');
  const [period, setPeriod] = useState('1-2');
  const [topic, setTopic] = useState('');
  const [limitNote, setLimitNote] = useState('');
  const [importantNote, setImportantNote] = useState('');
  const [remark, setRemark] = useState('');
  const [aiLoading, setAiLoading] = useState(false);
  const [editingId, setEditingId] = useState(null);

  // Cari batas mengajar sebelumnya
  const prevJournal = journals.find((j) => j.classId === classId && j.subjectId === subjectId && j.id !== editingId);

  // Sinkronisasi otomatis dari Absensi
  const matchedAttendance = attendanceSessions.find(
    (a) => a.date === date && a.classId === classId && a.subjectId === subjectId
  );
  const hadirCount = matchedAttendance ? (matchedAttendance.counts?.Hadir || 0) + (matchedAttendance.counts?.Terlambat || 0) : 0;
  const alpaCount = matchedAttendance?.counts?.Alpa || 0;
  const sakitCount = matchedAttendance?.counts?.Sakit || 0;
  const izinCount = matchedAttendance?.counts?.Izin || 0;

  const handleAI = async (field) => {
    const raw = field === 'important' ? importantNote : remark;
    if (!raw.trim()) return;
    setAiLoading(true);
    try {
      const improved = await callAIAssist(raw, field === 'important' ? 'Catatan Penting Jurnal' : 'Keterangan Jurnal');
      if (field === 'important') setImportantNote(improved);
      else setRemark(improved);
      showToast('Redaksi dirapikan oleh AI Assist');
    } catch (err) {
     showToast(err?.message || 'AI Assist belum tersedia saat ini', 'error');
    } finally {
      setAiLoading(false);
    }
  };

  const handleSave = (e) => {
    e.preventDefault();
    if (!classId || !subjectId || !topic.trim()) {
      showToast('Kelas, mapel, dan materi wajib diisi', 'error');
      return;
    }
    const item = {
      id: editingId || Date.now().toString(),
      date,
      classId,
      className: classes.find((c) => c.id === classId)?.name || '',
      subjectId,
      subjectName: subjects.find((s) => s.id === subjectId)?.name || '',
      period,
      topic,
      limitNote,
      importantNote,
      hadir: hadirCount,
      alpa: alpaCount,
      sakit: sakitCount,
      izin: izinCount,
      remark
    };
    if (editingId) {
      setJournals(journals.map((j) => (j.id === editingId ? item : j)));
      setEditingId(null);
      showToast('Jurnal mengajar diperbarui');
    } else {
      setJournals([item, ...journals]);
      showToast('Jurnal mengajar tersimpan');
    }
    setTopic('');
    setLimitNote('');
    setImportantNote('');
    setRemark('');
  };

  const handleEdit = (j) => {
    setEditingId(j.id);
    setDate(j.date);
    setClassId(j.classId);
    setSubjectId(j.subjectId);
    setPeriod(j.period);
    setTopic(j.topic);
    setLimitNote(j.limitNote || '');
    setImportantNote(j.importantNote || '');
    setRemark(j.remark || '');
  };

  const headers = ['Hari/Tanggal', 'Kelas', 'Jam Ke', 'Materi', 'Batas Mengajar', 'Catatan Penting', 'Hadir', 'Alpa', 'Sakit', 'Izin', 'Keterangan'];
  const getRows = () =>
    journals.map((j) => [j.date, j.className, j.period, j.topic, j.limitNote, j.importantNote, j.hadir, j.alpa, j.sakit, j.izin, j.remark]);

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <h2 className="text-xl font-bold text-[#0f294a]">Jurnal Mengajar</h2>
        <div className="flex gap-2">
          <button
            onClick={() => exportTableToExcel('jurnal_mengajar.xlsx', 'Jurnal', headers, getRows())}
            className="px-3 py-1.5 bg-emerald-600 text-white text-sm font-medium rounded-lg flex items-center gap-1.5"
          >
            <Download className="w-4 h-4" /> Excel
          </button>
          <button
            onClick={() => exportTableToPDF('jurnal_mengajar.pdf', 'Jurnal Mengajar', headers, getRows())}
            className="px-3 py-1.5 bg-red-600 text-white text-sm font-medium rounded-lg flex items-center gap-1.5"
          >
            <FileText className="w-4 h-4" /> PDF
          </button>
        </div>
      </div>

      <form onSubmit={handleSave} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-3">
        <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
          <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          <select value={classId} onChange={(e) => setClassId(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white">
            <option value="">-- Pilih Kelas --</option>
            {classes.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
          </select>
          <select value={subjectId} onChange={(e) => setSubjectId(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white">
            <option value="">-- Pilih Mapel --</option>
            {subjects.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
          <input type="text" placeholder="Jam Ke" value={period} onChange={(e) => setPeriod(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm" />
        </div>

        {prevJournal?.limitNote && (
          <div className="p-3 bg-amber-50 border border-amber-200 rounded-lg text-xs text-amber-900">
            <strong>Pengingat Batas Mengajar Sebelumnya ({prevJournal.date}):</strong> {prevJournal.limitNote}
          </div>
        )}

        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          <input type="text" placeholder="Materi Pembelajaran" value={topic} onChange={(e) => setTopic(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          <input type="text" placeholder="Batas Mengajar" value={limitNote} onChange={(e) => setLimitNote(e.target.value)} className="border border-slate-300 rounded-lg px-3 py-2 text-sm" />
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div className="space-y-1">
            <textarea rows={2} placeholder="Catatan Penting (opsional)" value={importantNote} onChange={(e) => setImportantNote(e.target.value)} className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" />
            <button type="button" disabled={aiLoading} onClick={() => handleAI('important')} className="text-xs text-blue-700 hover:underline flex items-center gap-1">
              <Sparkles className="w-3.5 h-3.5" /> AI Assist: Rapikan Catatan
            </button>
          </div>
          <div className="space-y-1">
            <textarea rows={2} placeholder="Keterangan (opsional)" value={remark} onChange={(e) => setRemark(e.target.value)} className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" />
            <button type="button" disabled={aiLoading} onClick={() => handleAI('remark')} className="text-xs text-blue-700 hover:underline flex items-center gap-1">
              <Sparkles className="w-3.5 h-3.5" /> AI Assist: Rapikan Keterangan
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
          <div className="text-xs text-slate-600">
            Sinkron Absensi: <strong>Hadir {hadirCount}</strong> | Alpa {alpaCount} | Sakit {sakitCount} | Izin {izinCount}
          </div>
          <div className="flex gap-2">
            {editingId && (
              <button
                type="button"
                onClick={() => {
                  setEditingId(null);
                  setTopic('');
                  setLimitNote('');
                  setImportantNote('');
                  setRemark('');
                }}
                className="px-4 py-2 bg-slate-200 text-slate-700 text-sm font-medium rounded-lg"
              >
                Batal
              </button>
            )}
            <button type="submit" className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg flex items-center gap-1.5">
              <Save className="w-4 h-4" /> {editingId ? 'Simpan Edit' : 'Simpan Jurnal'}
            </button>
          </div>
        </div>
      </form>

      <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm overflow-x-auto">
        <table className="w-full text-xs border-collapse min-w-[900px]">
          <thead>
            <tr className="bg-[#0f294a] text-white text-left">
              {headers.map((h) => <th key={h} className="p-2 border border-slate-300">{h}</th>)}
              <th className="p-2 border border-slate-300 text-center">Aksi</th>
            </tr>
          </thead>
          <tbody>
            {journals.length === 0 && (
              <tr><td colSpan={12} className="text-center py-6 text-slate-500 border">Belum ada jurnal mengajar.</td></tr>
            )}
            {journals.map((j) => (
              <tr key={j.id} className="hover:bg-slate-50">
                <td className="p-2 border">{j.date}</td>
                <td className="p-2 border">{j.className}</td>
                <td className="p-2 border">{j.period}</td>
                <td className="p-2 border font-medium">{j.topic}</td>
                <td className="p-2 border">{j.limitNote}</td>
                <td className="p-2 border">{j.importantNote}</td>
                <td className="p-2 border text-center">{j.hadir}</td>
                <td className="p-2 border text-center">{j.alpa}</td>
                <td className="p-2 border text-center">{j.sakit}</td>
                <td className="p-2 border text-center">{j.izin}</td>
                <td className="p-2 border">{j.remark}</td>
                <td className="p-2 border text-center">
                  <div className="inline-flex gap-1">
                    <button onClick={() => handleEdit(j)} className="text-blue-600 hover:bg-blue-50 p-1 rounded" title="Edit">
                      <Edit3 className="w-3.5 h-3.5" />
                    </button>
                    <button onClick={() => setJournals(journals.filter((x) => x.id !== j.id))} className="text-red-600 hover:bg-red-50 p-1 rounded" title="Hapus">
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ============================================================================
// 5. OBSERVASI SIKAP VIEW
// ============================================================================
function ObservationView({ classes, students, observations, setObservations, showToast }) {
  const [date, setDate] = useState(todayISO());
  const [classId, setClassId] = useState('');
  const [studentName, setStudentName] = useState('');
  const [aspect, setAspect] = useState('Disiplin');
  const [note, setNote] = useState('');
  const [editingId, setEditingId] = useState(null);

  const classStudents = students.filter((s) => !classId || s.classId === classId);

  const handleAI = async () => {
    if (!note.trim()) return;
    try {
      const res = await callAIAssist(note, 'Observasi Sikap Siswa');
      setNote(res);
      showToast('Deskripsi dirapikan AI Assist');
    } catch (err) {
      showToast(err?.message ||'AI Assist gagal dihubungi', 'error');
    }
  };

  const handleSave = (e) => {
    e.preventDefault();
    if (!studentName || !note.trim()) return;
    const item = {
      id: editingId || Date.now().toString(),
      date,
      classId,
      className: classes.find((c) => c.id === classId)?.name || '',
      studentName,
      aspect,
      note
    };
    if (editingId) {
      setObservations(observations.map((o) => (o.id === editingId ? item : o)));
      setEditingId(null);
      showToast('Observasi sikap diperbarui');
    } else {
      setObservations([item, ...observations]);
      showToast('Observasi sikap tersimpan');
    }
    setNote('');
  };

  const handleEdit = (o) => {
    setEditingId(o.id);
    setDate(o.date);
    setClassId(o.classId || '');
    setStudentName(o.studentName);
    setAspect(o.aspect);
    setNote(o.note);
  };

  return (
    <div className="space-y-5">
      <h2 className="text-xl font-bold text-[#0f294a]">Observasi Sikap</h2>
      <form onSubmit={handleSave} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-3">
        <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
          <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="border rounded-lg px-3 py-2 text-sm" />
          <select value={classId} onChange={(e) => setClassId(e.target.value)} className="border rounded-lg px-3 py-2 text-sm bg-white">
            <option value="">Semua Kelas</option>
            {classes.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
          </select>
          <select value={studentName} onChange={(e) => setStudentName(e.target.value)} className="border rounded-lg px-3 py-2 text-sm bg-white">
            <option value="">-- Pilih Siswa --</option>
            {classStudents.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
          </select>
          <select value={aspect} onChange={(e) => setAspect(e.target.value)} className="border rounded-lg px-3 py-2 text-sm bg-white">
            {['Disiplin', 'Tanggung Jawab', 'Kerja Sama', 'Kejujuran', 'Kesantunan', 'Kepedulian', 'Kemandirian'].map((a) => (
              <option key={a} value={a}>{a}</option>
            ))}
          </select>
        </div>
        <textarea rows={2} placeholder="Deskripsi perilaku yang diamati..." value={note} onChange={(e) => setNote(e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm" />
        <div className="flex items-center justify-between">
          <button type="button" onClick={handleAI} className="text-xs text-blue-700 hover:underline flex items-center gap-1">
            <Sparkles className="w-3.5 h-3.5" /> AI Assist: Rapikan Deskripsi
          </button>
          <div className="flex gap-2">
            {editingId && (
              <button type="button" onClick={() => { setEditingId(null); setNote(''); }} className="px-4 py-2 bg-slate-200 text-slate-700 text-sm font-medium rounded-lg">
                Batal
              </button>
            )}
            <button type="submit" className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg">
              {editingId ? 'Simpan Edit' : 'Simpan Observasi'}
            </button>
          </div>
        </div>
      </form>
      <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm overflow-x-auto">
        <table className="w-full text-sm border-collapse">
          <thead>
            <tr className="bg-slate-100 text-left">
              <th className="p-2 border">Tanggal</th>
              <th className="p-2 border">Siswa</th>
              <th className="p-2 border">Aspek</th>
              <th className="p-2 border">Deskripsi</th>
              <th className="p-2 border text-center">Aksi</th>
            </tr>
          </thead>
          <tbody>
            {observations.map((o) => (
              <tr key={o.id}>
                <td className="p-2 border">{o.date}</td>
                <td className="p-2 border font-medium">{o.studentName}</td>
                <td className="p-2 border">{o.aspect}</td>
                <td className="p-2 border">{o.note}</td>
                <td className="p-2 border text-center">
                  <div className="inline-flex gap-1">
                    <button onClick={() => handleEdit(o)} className="text-blue-600 hover:bg-blue-50 p-1 rounded" title="Edit">
                      <Edit3 className="w-4 h-4" />
                    </button>
                    <button onClick={() => setObservations(observations.filter((x) => x.id !== o.id))} className="text-red-600 hover:bg-red-50 p-1 rounded" title="Hapus">
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ============================================================================
// 6. NILAI SISWA VIEW
// ============================================================================
function GradesView({ classes, subjects, students, assessments, setAssessments, showToast }) {
  const [title, setTitle] = useState('');
  const [classId, setClassId] = useState('');
  const [subjectId, setSubjectId] = useState('');
  const [activeId, setActiveId] = useState(null);

  const handleCreate = (e) => {
    e.preventDefault();
    if (!title.trim() || !classId || !subjectId) return;
    const item = {
      id: Date.now().toString(),
      title: title.trim(),
      classId,
      className: classes.find((c) => c.id === classId)?.name || '',
      subjectId,
      subjectName: subjects.find((s) => s.id === subjectId)?.name || '',
      date: todayISO(),
      scores: {}
    };
    setAssessments([item, ...assessments]);
    setTitle('');
    setActiveId(item.id);
    showToast('Penilaian baru dibuat');
  };

  const activeAssessment = assessments.find((a) => a.id === activeId);
  const classStudents = activeAssessment
    ? students.filter((s) => s.classId === activeAssessment.classId || s.className === activeAssessment.className)
    : [];

  const updateScore = (studentId, val) => {
    setAssessments(
      assessments.map((a) =>
        a.id === activeId ? { ...a, scores: { ...(a.scores || {}), [studentId]: val } } : a
      )
    );
  };

  return (
    <div className="space-y-5">
      <h2 className="text-xl font-bold text-[#0f294a]">Nilai Siswa</h2>
      <form onSubmit={handleCreate} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm grid grid-cols-1 md:grid-cols-4 gap-3">
        <input type="text" placeholder="Nama Penilaian (mis: SUM 1)" value={title} onChange={(e) => setTitle(e.target.value)} className="border rounded-lg px-3 py-2 text-sm" />
        <select value={classId} onChange={(e) => setClassId(e.target.value)} className="border rounded-lg px-3 py-2 text-sm bg-white">
          <option value="">-- Pilih Kelas --</option>
          {classes.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
        </select>
        <select value={subjectId} onChange={(e) => setSubjectId(e.target.value)} className="border rounded-lg px-3 py-2 text-sm bg-white">
          <option value="">-- Pilih Mapel --</option>
          {subjects.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
        </select>
        <button type="submit" className="bg-[#0f294a] text-white text-sm font-medium rounded-lg px-4 py-2">+ Buat Penilaian</button>
      </form>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
        {assessments.map((a) => (
          <div key={a.id} className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm space-y-2">
            <div className="flex justify-between items-start">
              <div>
                <h4 className="font-bold text-[#0f294a]">{a.title}</h4>
                <p className="text-xs text-slate-500">{a.className} • {a.subjectName}</p>
              </div>
              <button onClick={() => setAssessments(assessments.filter((x) => x.id !== a.id))} className="text-red-500"><Trash2 className="w-4 h-4" /></button>
            </div>
            <button onClick={() => setActiveId(a.id)} className="w-full py-1.5 bg-blue-50 text-blue-700 text-xs font-semibold rounded-lg">
              Isi / Edit Nilai Siswa
            </button>
          </div>
        ))}
      </div>

      {activeAssessment && (
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h3 className="font-bold text-[#0f294a]">Input Nilai: {activeAssessment.title} ({activeAssessment.className})</h3>
            <div className="flex gap-2">
              <button
                onClick={() =>
                  exportTableToExcel(
                    `nilai_${activeAssessment.title}.xlsx`,
                    'Nilai',
                    ['No', 'Nama Siswa', 'Nilai'],
                    classStudents.map((s, i) => [i + 1, s.name, activeAssessment.scores?.[s.id] ?? ''])
                  )
                }
                className="px-3 py-1.5 bg-emerald-600 text-white text-xs rounded-lg"
              >
                Unduh Excel
              </button>
              <button
                onClick={() =>
                  exportTableToPDF(
                    `nilai_${activeAssessment.title}.pdf`,
                    `Daftar Nilai ${activeAssessment.title} - ${activeAssessment.className}`,
                    ['No', 'Nama Siswa', 'Nilai'],
                    classStudents.map((s, i) => [i + 1, s.name, activeAssessment.scores?.[s.id] ?? '-'])
                  )
                }
                className="px-3 py-1.5 bg-red-600 text-white text-xs rounded-lg"
              >
                Simpan PDF
              </button>
            </div>
          </div>
          <table className="w-full text-sm border-collapse">
            <thead>
              <tr className="bg-[#0f294a] text-white text-left">
                <th className="p-2 border w-12">No</th>
                <th className="p-2 border">Nama Siswa</th>
                <th className="p-2 border w-32">Nilai</th>
              </tr>
            </thead>
            <tbody>
              {classStudents.map((s, i) => (
                <tr key={s.id}>
                  <td className="p-2 border">{i + 1}</td>
                  <td className="p-2 border">{s.name}</td>
                  <td className="p-2 border">
                    <input
                      type="number"
                      value={activeAssessment.scores?.[s.id] ?? ''}
                      onChange={(e) => updateScore(s.id, e.target.value)}
                      className="w-full border rounded px-2 py-1 text-sm"
                    />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ============================================================================
// 7. CATATAN TUGAS VIEW
// ============================================================================
function AssignmentsView({ classes, subjects, students, assignments, setAssignments, showToast }) {
  const [title, setTitle] = useState('');
  const [classId, setClassId] = useState('');
  const [dueDate, setDueDate] = useState(todayISO());
  const [activeId, setActiveId] = useState(null);

  const handleCreate = (e) => {
    e.preventDefault();
    if (!title.trim() || !classId) return;
    const item = {
      id: Date.now().toString(),
      title: title.trim(),
      classId,
      className: classes.find((c) => c.id === classId)?.name || '',
      dueDate,
      submissions: {}
    };
    setAssignments([item, ...assignments]);
    setTitle('');
    setActiveId(item.id);
    showToast('Catatan tugas ditambahkan');
  };

  const activeTask = assignments.find((a) => a.id === activeId);
  const classStudents = activeTask ? students.filter((s) => s.classId === activeTask.classId || s.className === activeTask.className) : [];

  const updateSub = (studentId, patch) => {
    setAssignments(
      assignments.map((a) => {
        if (a.id !== activeId) return a;
        const curr = a.submissions?.[studentId] || { status: 'Belum', date: '' };
        return { ...a, submissions: { ...(a.submissions || {}), [studentId]: { ...curr, ...patch } } };
      })
    );
  };

  return (
    <div className="space-y-5">
      <h2 className="text-xl font-bold text-[#0f294a]">Catatan Tugas</h2>
      <form onSubmit={handleCreate} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm grid grid-cols-1 md:grid-cols-4 gap-3">
        <input type="text" placeholder="Nama Tugas" value={title} onChange={(e) => setTitle(e.target.value)} className="border rounded-lg px-3 py-2 text-sm" />
        <select value={classId} onChange={(e) => setClassId(e.target.value)} className="border rounded-lg px-3 py-2 text-sm bg-white">
          <option value="">-- Pilih Kelas --</option>
          {classes.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
        </select>
        <input type="date" value={dueDate} onChange={(e) => setDueDate(e.target.value)} className="border rounded-lg px-3 py-2 text-sm" />
        <button type="submit" className="bg-[#0f294a] text-white text-sm font-medium rounded-lg px-4 py-2">+ Tambah Tugas</button>
      </form>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
        {assignments.map((a) => (
          <div key={a.id} className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm space-y-2">
            <div className="flex justify-between">
              <div>
                <h4 className="font-bold text-[#0f294a]">{a.title}</h4>
                <p className="text-xs text-slate-500">{a.className} • Tenggat: {a.dueDate}</p>
              </div>
              <button onClick={() => setAssignments(assignments.filter((x) => x.id !== a.id))} className="text-red-500"><Trash2 className="w-4 h-4" /></button>
            </div>
            <button onClick={() => setActiveId(a.id)} className="w-full py-1.5 bg-blue-50 text-blue-700 text-xs font-semibold rounded-lg">
              Cek Status Pengumpulan Siswa
            </button>
          </div>
        ))}
      </div>

      {activeTask && (
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-3">
          <div className="flex flex-wrap justify-between items-center gap-2">
            <h3 className="font-bold text-[#0f294a]">Pengumpulan: {activeTask.title}</h3>
            <div className="flex gap-2">
              <button
                onClick={() =>
                  exportTableToExcel(
                    `tugas_${activeTask.title}.xlsx`,
                    'Tugas',
                    ['No', 'Nama Siswa', 'Status', 'Tanggal Mengumpulkan'],
                    classStudents.map((s, i) => [i + 1, s.name, activeTask.submissions?.[s.id]?.status || 'Belum', activeTask.submissions?.[s.id]?.date || '-'])
                  )
                }
                className="px-3 py-1.5 bg-emerald-600 text-white text-xs rounded-lg"
              >
                Unduh Excel
              </button>
              <button
                onClick={() =>
                  exportTableToPDF(
                    `tugas_${activeTask.title}.pdf`,
                    `Rekap Tugas ${activeTask.title}`,
                    ['No', 'Nama Siswa', 'Status', 'Tanggal Mengumpulkan'],
                    classStudents.map((s, i) => [i + 1, s.name, activeTask.submissions?.[s.id]?.status || 'Belum', activeTask.submissions?.[s.id]?.date || '-'])
                  )
                }
                className="px-3 py-1.5 bg-red-600 text-white text-xs rounded-lg"
              >
                Simpan PDF
              </button>
            </div>
          </div>
          <table className="w-full text-sm border-collapse">
            <thead>
              <tr className="bg-[#0f294a] text-white text-left">
                <th className="p-2 border">Nama Siswa</th>
                <th className="p-2 border">Status</th>
                <th className="p-2 border">Tanggal Mengumpulkan</th>
              </tr>
            </thead>
            <tbody>
              {classStudents.map((s) => {
                const sub = activeTask.submissions?.[s.id] || { status: 'Belum', date: '' };
                return (
                  <tr key={s.id}>
                    <td className="p-2 border font-medium">{s.name}</td>
                    <td className="p-2 border">
                      <select
                        value={sub.status}
                        onChange={(e) => {
                          const st = e.target.value;
                          updateSub(s.id, { status: st, date: st !== 'Belum' && !sub.date ? todayISO() : sub.date });
                        }}
                        className="border rounded px-2 py-1 text-xs bg-white"
                      >
                        <option value="Belum">Belum</option>
                        <option value="Sudah">Sudah</option>
                        <option value="Terlambat">Terlambat</option>
                      </select>
                    </td>
                    <td className="p-2 border">
                      <input type="date" value={sub.date || ''} onChange={(e) => updateSub(s.id, { date: e.target.value })} className="border rounded px-2 py-1 text-xs" />
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ============================================================================
// 8. PERKEMBANGAN SISWA VIEW
// ============================================================================
function DevelopmentView({ classes, students, developments, setDevelopments, showToast }) {
  const [date, setDate] = useState(todayISO());
  const [studentName, setStudentName] = useState('');
  const [aspect, setAspect] = useState('Kemampuan Belajar');
  const [note, setNote] = useState('');
  const [editingId, setEditingId] = useState(null);

  const handleAI = async () => {
    if (!note.trim()) return;
    try {
      const res = await callAIAssist(note, 'Perkembangan Belajar Siswa');
      setNote(res);
      showToast('Catatan perkembangan dirapikan AI Assist');
    } catch (err) {
      showToast(err?.message || 'AI Assist gagal dihubungi', 'error');
    }
  };

  const handleSave = (e) => {
    e.preventDefault();
    if (!studentName || !note.trim()) return;
    const item = { id: editingId || Date.now().toString(), date, studentName, aspect, note };
    if (editingId) {
      setDevelopments(developments.map((d) => (d.id === editingId ? item : d)));
      setEditingId(null);
      showToast('Perkembangan siswa diperbarui');
    } else {
      setDevelopments([item, ...developments]);
      showToast('Perkembangan siswa tersimpan');
    }
    setNote('');
  };

  const handleEdit = (d) => {
    setEditingId(d.id);
    setDate(d.date);
    setStudentName(d.studentName);
    setAspect(d.aspect);
    setNote(d.note);
  };

  return (
    <div className="space-y-5">
      <h2 className="text-xl font-bold text-[#0f294a]">Perkembangan Siswa</h2>
      <form onSubmit={handleSave} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-3">
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
          <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="border rounded-lg px-3 py-2 text-sm" />
          <select value={studentName} onChange={(e) => setStudentName(e.target.value)} className="border rounded-lg px-3 py-2 text-sm bg-white">
            <option value="">-- Pilih Siswa --</option>
            {students.map((s) => <option key={s.id} value={s.name}>{s.name} ({s.className})</option>)}
          </select>
          <input type="text" placeholder="Aspek Perkembangan" value={aspect} onChange={(e) => setAspect(e.target.value)} className="border rounded-lg px-3 py-2 text-sm" />
        </div>
        <textarea rows={2} placeholder="Deskripsi perkembangan belajar..." value={note} onChange={(e) => setNote(e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm" />
        <div className="flex items-center justify-between">
          <button type="button" onClick={handleAI} className="text-xs text-blue-700 hover:underline flex items-center gap-1">
            <Sparkles className="w-3.5 h-3.5" /> AI Assist: Rapikan Catatan
          </button>
          <div className="flex gap-2">
            {editingId && (
              <button type="button" onClick={() => { setEditingId(null); setNote(''); }} className="px-4 py-2 bg-slate-200 text-slate-700 text-sm font-medium rounded-lg">
                Batal
              </button>
            )}
            <button type="submit" className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg">
              {editingId ? 'Simpan Edit' : 'Simpan Catatan'}
            </button>
          </div>
        </div>
      </form>
      <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm overflow-x-auto">
        <table className="w-full text-sm border-collapse">
          <thead>
            <tr className="bg-slate-100 text-left">
              <th className="p-2 border">Tanggal</th>
              <th className="p-2 border">Siswa</th>
              <th className="p-2 border">Aspek</th>
              <th className="p-2 border">Catatan</th>
              <th className="p-2 border text-center">Aksi</th>
            </tr>
          </thead>
          <tbody>
            {developments.map((d) => (
              <tr key={d.id}>
                <td className="p-2 border">{d.date}</td>
                <td className="p-2 border font-medium">{d.studentName}</td>
                <td className="p-2 border">{d.aspect}</td>
                <td className="p-2 border">{d.note}</td>
                <td className="p-2 border text-center">
                  <div className="inline-flex gap-1">
                    <button onClick={() => handleEdit(d)} className="text-blue-600 hover:bg-blue-50 p-1 rounded" title="Edit">
                      <Edit3 className="w-4 h-4" />
                    </button>
                    <button onClick={() => setDevelopments(developments.filter((x) => x.id !== d.id))} className="text-red-600 hover:bg-red-50 p-1 rounded" title="Hapus">
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ============================================================================
// 9. LAPORAN & REKAP VIEW (6 ITEM LENGKAP: EXCEL .XLSX & PDF .PDF)
// ============================================================================
function ReportsView({ attendanceSessions, journals, observations, assessments, assignments, developments, showToast }) {
  const reportCards = [
    {
      title: '1. Rekap Absensi Siswa',
      count: `${attendanceSessions.length} sesi`,
      file: 'rekap_absensi',
      headers: ['Tanggal', 'Kelas', 'Mapel', 'Jam Ke', 'Hadir', 'Sakit', 'Izin', 'Alpa', 'Terlambat'],
      rows: attendanceSessions.map((a) => [a.date, a.className, a.subjectName, a.period, a.counts?.Hadir || 0, a.counts?.Sakit || 0, a.counts?.Izin || 0, a.counts?.Alpa || 0, a.counts?.Terlambat || 0])
    },
    {
      title: '2. Rekap Jurnal Mengajar',
      count: `${journals.length} jurnal`,
      file: 'rekap_jurnal',
      headers: ['Tanggal', 'Kelas', 'Jam Ke', 'Materi', 'Batas Mengajar', 'Catatan Penting', 'H', 'A', 'S', 'I', 'Keterangan'],
      rows: journals.map((j) => [j.date, j.className, j.period, j.topic, j.limitNote, j.importantNote, j.hadir, j.alpa, j.sakit, j.izin, j.remark])
    },
    {
      title: '3. Rekap Observasi Sikap',
      count: `${observations.length} catatan`,
      file: 'rekap_observasi',
      headers: ['Tanggal', 'Siswa', 'Kelas', 'Aspek', 'Deskripsi'],
      rows: observations.map((o) => [o.date, o.studentName, o.className, o.aspect, o.note])
    },
    {
      title: '4. Rekap Nilai Siswa',
      count: `${assessments.length} penilaian`,
      file: 'rekap_nilai',
      headers: ['Tanggal', 'Penilaian', 'Kelas', 'Mapel', 'Jumlah Dinilai'],
      rows: assessments.map((a) => [a.date, a.title, a.className, a.subjectName, Object.keys(a.scores || {}).length])
    },
    {
      title: '5. Rekap Catatan Tugas',
      count: `${assignments.length} tugas`,
      file: 'rekap_tugas',
      headers: ['Nama Tugas', 'Kelas', 'Tenggat', 'Jumlah Tercatat'],
      rows: assignments.map((a) => [a.title, a.className, a.dueDate, Object.keys(a.submissions || {}).length])
    },
    {
      title: '6. Rekap Perkembangan Siswa',
      count: `${developments.length} catatan`,
      file: 'rekap_perkembangan',
      headers: ['Tanggal', 'Siswa', 'Aspek', 'Catatan'],
      rows: developments.map((d) => [d.date, d.studentName, d.aspect, d.note])
    }
  ];

  const handleExcel = async (card) => {
    try {
      await exportTableToExcel(`${card.file}.xlsx`, 'Laporan', card.headers, card.rows);
      showToast(`${card.title} berhasil diunduh (.xlsx)`);
    } catch {
      showToast('Gagal mengunduh Excel', 'error');
    }
  };

  const handlePDF = async (card) => {
    try {
      await exportTableToPDF(`${card.file}.pdf`, card.title, card.headers, card.rows);
      showToast(`${card.title} berhasil diunduh (.pdf)`);
    } catch {
      showToast('Gagal mengunduh PDF', 'error');
    }
  };

  return (
    <div className="space-y-5">
      <h2 className="text-xl font-bold text-[#0f294a]">Laporan dan Rekap</h2>
      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
        {reportCards.map((card) => (
          <div key={card.file} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm flex flex-col justify-between gap-4">
            <div>
              <h3 className="font-bold text-[#0f294a]">{card.title}</h3>
              <p className="text-xs text-slate-500 mt-1">Total data: {card.count}</p>
            </div>
            <div className="flex gap-2">
              <button
                onClick={() => handleExcel(card)}
                className="flex-1 py-2 bg-emerald-600 text-white text-xs font-medium rounded-lg flex items-center justify-center gap-1.5 hover:bg-emerald-700"
              >
                <Download className="w-3.5 h-3.5" /> Excel (.xlsx)
              </button>
              <button
                onClick={() => handlePDF(card)}
                className="flex-1 py-2 bg-red-600 text-white text-xs font-medium rounded-lg flex items-center justify-center gap-1.5 hover:bg-red-700"
              >
                <FileText className="w-3.5 h-3.5" /> Simpan PDF
              </button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ============================================================================
// 10. PENGATURAN VIEW
// ============================================================================
function SettingsView({ profile, setProfile, user, showToast }) {
  const [form, setForm] = useState(profile);
  const [isDirty, setIsDirty] = useState(false);
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [pwLoading, setPwLoading] = useState(false);

  // Sinkronkan form dari cloud hanya jika pengguna belum sedang mengetik/mengubah
  useEffect(() => {
    if (!isDirty) {
      setForm(profile);
    }
  }, [profile, isDirty]);

  const handleFieldChange = (field, value) => {
    setIsDirty(true);
    setForm((prev) => ({ ...prev, [field]: value }));
  };

  const handleSave = (e) => {
    e.preventDefault();
    setProfile(form);
    setIsDirty(false);
    showToast('Profil guru dan pengaturan tersimpan');
  };

  const handleChangePassword = async (e) => {
    e.preventDefault();
    if (!newPassword || newPassword.length < 6) {
      showToast('Password baru minimal 6 karakter', 'error');
      return;
    }
    if (newPassword !== confirmPassword) {
      showToast('Konfirmasi password tidak sama', 'error');
      return;
    }
    setPwLoading(true);
    try {
      await updatePassword(user, newPassword);
      setNewPassword('');
      setConfirmPassword('');
      showToast('Password berhasil diperbarui');
    } catch {
      showToast('Gagal ubah password. Silakan keluar lalu login ulang dulu.', 'error');
    } finally {
      setPwLoading(false);
    }
  };

  return (
    <div className="space-y-5 max-w-2xl">
      <h2 className="text-xl font-bold text-[#0f294a]">Pengaturan</h2>
      <form onSubmit={handleSave} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
        <div>
          <label className="block text-xs font-semibold text-slate-600 mb-1">Nama Guru</label>
          <input type="text" value={form.teacherName} onChange={(e) => handleFieldChange('teacherName', e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm" />
        </div>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">NIP / NIK (opsional)</label>
            <input type="text" value={form.nip} onChange={(e) => handleFieldChange('nip', e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">NUPTK (opsional)</label>
            <input type="text" value={form.nuptk} onChange={(e) => handleFieldChange('nuptk', e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm" />
          </div>
        </div>
        <div>
          <label className="block text-xs font-semibold text-slate-600 mb-1">Nama Madrasah / Sekolah</label>
          <input type="text" value={form.schoolName} onChange={(e) => handleFieldChange('schoolName', e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm" />
        </div>
        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Tahun Pelajaran</label>
            <input type="text" value={form.academicYear} onChange={(e) => handleFieldChange('academicYear', e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Semester</label>
            <select value={form.semester} onChange={(e) => handleFieldChange('semester', e.target.value)} className="w-full border rounded-lg px-3 py-2 text-sm bg-white">
              <option value="Ganjil">Ganjil</option>
              <option value="Genap">Genap</option>
            </select>
          </div>
        </div>
        <button type="submit" className="px-4 py-2 bg-[#0f294a] text-white text-sm font-medium rounded-lg">
          Simpan Pengaturan
        </button>
      </form>

      <form onSubmit={handleChangePassword} className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
        <div className="flex items-center gap-2 text-[#0f294a] font-bold">
          <Lock className="w-4 h-4" />
          <h3>Ubah Password Akun</h3>
        </div>
        <p className="text-xs text-slate-500">
          Login aktif: <strong>{user?.email?.replace(USERNAME_DOMAIN, '')}</strong>
        </p>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Password Baru</label>
            <input
              type="password"
              placeholder="Minimal 6 karakter"
              value={newPassword}
              onChange={(e) => setNewPassword(e.target.value)}
              className="w-full border rounded-lg px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Ulangi Password Baru</label>
            <input
              type="password"
              placeholder="Ulangi password"
              value={confirmPassword}
              onChange={(e) => setConfirmPassword(e.target.value)}
              className="w-full border rounded-lg px-3 py-2 text-sm"
            />
          </div>
        </div>
        <button
          type="submit"
          disabled={pwLoading}
          className="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white text-sm font-medium rounded-lg disabled:opacity-60"
        >
          {pwLoading ? 'Menyimpan...' : 'Simpan Password Baru'}
        </button>
      </form>
    </div>
  );
}