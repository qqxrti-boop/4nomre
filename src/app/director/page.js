'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase, calculateGrade } from '../../lib/supabase';
import {
  DEFAULT_RULES,
  computeClassPriorities,
  computeDailyDirectorAlerts,
  computeUnifiedClassMatrix,
  computeStudentDevelopmentMap,
} from '../../lib/analytics';
import {
  ShieldCheck, LogOut, BarChart3, Award, Layers, Users, BookOpen,
  ClipboardList, Eye, Sparkles, FileSpreadsheet, Bell, RefreshCw,
  ArrowLeft, Printer, Download, CheckCircle2, AlertTriangle, Plus, Menu, X,
  Search, TrendingUp, TrendingDown
} from 'lucide-react';

export default function DirectorPanel() {
  const router = useRouter();
  const [profile, setProfile] = useState(null);
  const [tab, setTab] = useState('overview'); // overview | priority | unified | subjects | students | development | observations | practices | reports | notifications
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [refreshing, setRefreshing] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');

  const [rules, setRules] = useState(DEFAULT_RULES);
  const [schools, setSchools] = useState([]);
  const [students, setStudents] = useState([]);
  const [schoolClasses, setSchoolClasses] = useState([]);
  const [subjects, setSubjects] = useState([]);
  const [profiles, setProfiles] = useState([]);
  const [submissions, setSubmissions] = useState([]);
  const [scores, setScores] = useState([]);
  const [devPlans, setDevPlans] = useState([]);
  const [observations, setObservations] = useState([]);
  const [practices, setPractices] = useState([]);

  // Filters & Selections
  const [unifiedClass, setUnifiedClass] = useState('');
  const [selectedUnifiedSubject, setSelectedUnifiedSubject] = useState(null);
  const [studSearch, setStudSearch] = useState('');
  const [studClassFilter, setStudClassFilter] = useState('');
  const [selectedStudent, setSelectedStudent] = useState(null);

  // Development Plan Form
  const [dpClass, setDpClass] = useState('');
  const [dpSubject, setDpSubject] = useState('');
  const [dpAssignee, setDpAssignee] = useState('');
  const [dpProblem, setDpProblem] = useState('');
  const [dpGoal, setDpGoal] = useState('');
  const [dpAction, setDpAction] = useState('');
  const [dpDueDate, setDpDueDate] = useState('');
  const [dpExpected, setDpExpected] = useState('');

  useEffect(() => {
    initDirector();
  }, []);

  async function initDirector() {
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return router.push('/');
    const { data: prof } = await supabase.from('profiles').select('*').eq('id', user.id).maybeSingle();
    if (!prof || prof.is_active === false) {
      await supabase.auth.signOut();
      return router.push('/');
    }
    if (!['director', 'administrator'].includes(prof.role)) {
      if (prof.role === 'deputy') return router.replace('/deputy');
      return router.replace('/dashboard');
    }
    setProfile(prof);
    await refreshAll();
  }

  async function refreshAll() {
    setRefreshing(true);
    try {
      const [
        { data: schData },
        { data: ruleRow },
        { data: studData },
        { data: clsData },
        { data: subjData },
        { data: profData },
        { data: subData },
        { data: scData },
        { data: dpData },
        { data: obsData },
        { data: pracData },
      ] = await Promise.all([
        supabase.from('schools').select('*').limit(1),
        supabase.from('system_rules').select('*').eq('id', 1).maybeSingle(),
        supabase.from('students').select('*').order('class_name').order('full_name'),
        supabase.from('school_classes').select('*').order('grade_level').order('section_index'),
        supabase.from('subjects').select('*').order('name'),
        supabase.from('profiles').select('*').order('full_name'),
        supabase.from('ksq_submissions').select('*, profiles(full_name), ksq_periods(title, ksq_date, eval_type, semester)').order('confirmed_at', { ascending: false }),
        supabase.from('ksq_scores').select('score, grade, is_absent, student_id, submission_id, students(full_name, utis_code, class_name), ksq_submissions(subject, class_name, ksq_period_id, ksq_periods(title, ksq_date, eval_type))'),
        supabase.from('development_plans').select('*, assignee:profiles!development_plans_assigned_to_fkey(full_name, role)').order('created_at', { ascending: false }),
        supabase.from('lesson_observations').select('*, teacher:profiles!lesson_observations_teacher_id_fkey(full_name), observer:profiles!lesson_observations_observer_id_fkey(full_name)').order('observation_date', { ascending: false }),
        supabase.from('successful_practices').select('*, author:profiles!successful_practices_author_id_fkey(full_name)').order('created_at', { ascending: false }),
      ]);

      setSchools(schData || []);
      if (ruleRow) setRules({ ...DEFAULT_RULES, ...ruleRow });
      setStudents(studData || []);
      setSchoolClasses(clsData || []);
      setSubjects(subjData || []);
      setProfiles(profData || []);
      setSubmissions(subData || []);
      setScores(scData || []);
      setDevPlans(dpData || []);
      setObservations(obsData || []);
      setPractices(pracData || []);

      const knownCls = Array.from(new Set([...(clsData || []).map((c) => c.class_name), ...(studData || []).map((s) => s.class_name)])).sort();
      if (!unifiedClass && knownCls.length) setUnifiedClass(knownCls[0]);
      if (!dpClass && knownCls.length) setDpClass(knownCls[0]);
      if (!dpSubject && subjData?.length) setDpSubject(subjData[0].name);
    } finally {
      setRefreshing(false);
    }
  }

  async function createDevelopmentPlan(e) {
    e.preventDefault();
    const { error } = await supabase.from('development_plans').insert({
      school_id: schools[0]?.id || profile?.school_id || null,
      class_name: dpClass || null,
      subject: dpSubject || null,
      assigned_to: dpAssignee || null,
      created_by: profile?.id,
      problem: dpProblem.trim(),
      goal: dpGoal.trim(),
      action_plan: dpAction.trim(),
      due_date: dpDueDate || null,
      expected_result: dpExpected.trim() || null,
      status: 'pending',
      is_approved: true,
    });
    if (error) return setStatusMsg(error.message);
    setDpProblem(''); setDpGoal(''); setDpAction(''); setDpExpected('');
    setStatusMsg('İnkişaf tapşırığı yaradıldı və təsdiqləndi!');
    await refreshAll();
  }

  async function updatePlanStatus(id, status) {
    await supabase.from('development_plans').update({ status }).eq('id', id);
    setStatusMsg('Tapşırıq statusu yeniləndi.');
    await refreshAll();
  }

  async function togglePracticeApproval(prac) {
    await supabase.from('successful_practices').update({ is_approved: !prac.is_approved }).eq('id', prac.id);
    setStatusMsg(prac.is_approved ? 'Təcrübə təsdiqdən çıxarıldı.' : 'Uğurlu təcrübə təsdiqləndi!');
    await refreshAll();
  }

  async function logout() {
    await supabase.auth.signOut();
    router.push('/');
  }

  const isSuperView = profile?.role === 'administrator';
  const schoolName = schools[0]?.name || 'Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-lisey';
  const allClasses = Array.from(new Set([...schoolClasses.map((c) => c.class_name), ...students.map((s) => s.class_name)])).sort();
  const teachersList = profiles.filter((p) => ['teacher', 'deputy'].includes(p.role));

  const graded = scores.filter((s) => !s.is_absent && s.score !== null);
  const schoolAvg = graded.length ? (graded.reduce((a, b) => a + Number(b.score), 0) / graded.length).toFixed(1) : '0.0';
  const ksqSubs = submissions.filter((s) => (s.ksq_periods?.eval_type || 'KSQ') === 'KSQ');
  const bsqSubs = submissions.filter((s) => s.ksq_periods?.eval_type === 'BSQ');
  const confirmedKsqPct = ksqSubs.length ? Math.round((ksqSubs.filter((s) => s.confirmed_at).length / ksqSubs.length) * 100) : 0;
  const confirmedBsqPct = bsqSubs.length ? Math.round((bsqSubs.filter((s) => s.confirmed_at).length / bsqSubs.length) * 100) : 0;

  const classPriorities = computeClassPriorities(allClasses, students, submissions, scores, rules);
  const dailyAlerts = computeDailyDirectorAlerts(classPriorities, submissions, scores, devPlans);
  const unifiedMatrix = unifiedClass ? computeUnifiedClassMatrix(unifiedClass, submissions, scores) : { periodHeaders: [], rows: [] };

  // Subject analytics across school
  const subjectStats = subjects.map((subj) => {
    const sScores = graded.filter((sc) => sc.ksq_submissions?.subject === subj.name);
    const ksqS = sScores.filter((sc) => (sc.ksq_submissions?.ksq_periods?.eval_type || 'KSQ') === 'KSQ');
    const bsqS = sScores.filter((sc) => sc.ksq_submissions?.ksq_periods?.eval_type === 'BSQ');
    const avg = sScores.length ? (sScores.reduce((a, b) => a + Number(b.score), 0) / sScores.length).toFixed(1) : '—';
    const ksqAvg = ksqS.length ? (ksqS.reduce((a, b) => a + Number(b.score), 0) / ksqS.length).toFixed(1) : '—';
    const bsqAvg = bsqS.length ? (bsqS.reduce((a, b) => a + Number(b.score), 0) / bsqS.length).toFixed(1) : '—';
    const quality = sScores.length ? ((sScores.filter((x) => (x.grade || calculateGrade(x.score)) >= 4).length / sScores.length) * 100).toFixed(1) : '0.0';
    return { name: subj.name, count: sScores.length, avg, ksqAvg, bsqAvg, quality };
  }).filter((r) => r.count > 0);

  function exportDirectorReportExcel() {
    const wb = XLSX.utils.book_new();
    const wsPrior = XLSX.utils.json_to_sheet(classPriorities.map((c) => ({
      'Sinif': c.className,
      'Şagird sayı': c.studentCount,
      'Orta bal': c.avg ?? '—',
      'Qeyri-kafi %': c.lowShare,
      'Dinamika': c.delta ?? '—',
      'Prioritet Status': c.label,
      'İzah': c.reasons.join(' '),
    })));
    XLSX.utils.book_append_sheet(wb, wsPrior, 'Sinif_Prioritetleri');

    const wsSubj = XLSX.utils.json_to_sheet(subjectStats.map((s) => ({
      'Fənn': s.name,
      'Nəticə sayı': s.count,
      'Ümumi Orta': s.avg,
      'KSQ Orta': s.ksqAvg,
      'BSQ Orta': s.bsqAvg,
      'Keyfiyyət %': s.quality,
    })));
    XLSX.utils.book_append_sheet(wb, wsSubj, 'Fenn_Analitikasi');

    XLSX.writeFile(wb, 'QUBA04_Direktor_Hesabati.xlsx');
  }

  const sideBtn = (id, label, Icon, badge = 0) => (
    <button
      onClick={() => { setTab(id); setSidebarOpen(false); }}
      className={`w-full flex items-center justify-between gap-2 px-3.5 py-2.5 rounded-xl text-xs sm:text-sm transition ${
        tab === id ? 'bg-[#3478DB] text-white font-bold shadow-md' : 'text-[#EAF2FF]/80 hover:bg-white/10 hover:text-white'
      }`}
    >
      <span className="flex items-center gap-2.5 min-w-0">
        <Icon className="w-4 h-4 shrink-0" />
        <span className="truncate">{label}</span>
      </span>
      {badge > 0 && <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-[#159B75] text-white">{badge}</span>}
    </button>
  );

  return (
    <div className="min-h-screen bg-[#F4F7FB] flex flex-col font-sans">
      {isSuperView && (
        <div className="no-print bg-amber-400 text-[#172B4D] px-4 py-2 text-xs font-bold flex flex-wrap items-center justify-between gap-2">
          <span>İdarəetmə Baxışı Rejimi (Rəhbər) — Direktor kabinetinə baxırsınız</span>
          <button onClick={() => router.push('/admin')} className="px-3 py-1 rounded-lg bg-[#172B4D] text-white text-xs font-bold">
            Super Admin Panelinə Qayıt
          </button>
        </div>
      )}

      <header className="no-print bg-[#172B4D] text-white px-3 sm:px-6 py-3 sticky top-0 z-30 shadow-lg border-b border-white/10">
        <div className="max-w-7xl mx-auto flex items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <button onClick={() => setSidebarOpen(!sidebarOpen)} className="lg:hidden p-2 rounded-xl text-[#EAF2FF] hover:bg-white/10">
              {sidebarOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
            </button>
            <div className="w-9 h-9 rounded-xl bg-gradient-to-br from-[#3478DB] to-[#159B75] flex items-center justify-center shrink-0">
              <ShieldCheck className="w-5 h-5 text-white" />
            </div>
            <div className="min-w-0">
              <h1 className="font-extrabold text-sm sm:text-base truncate">Direktor İdarəetmə Paneli</h1>
              <p className="text-[11px] text-[#EAF2FF]/75 truncate">{profile?.full_name} • {schoolName}</p>
            </div>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button onClick={refreshAll} className="p-2 sm:px-3 sm:py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-xs font-semibold flex items-center gap-1.5">
              <RefreshCw className={`w-3.5 h-3.5 ${refreshing ? 'animate-spin' : ''}`} />
              <span className="hidden md:inline">Yenilə</span>
            </button>
            <button onClick={logout} className="px-3 py-1.5 rounded-xl bg-rose-500/20 border border-rose-400/30 text-rose-100 text-xs font-semibold flex items-center gap-1.5">
              <LogOut className="w-3.5 h-3.5" /> <span className="hidden sm:inline">Çıxış</span>
            </button>
          </div>
        </div>
      </header>

      <div className="flex-1 flex max-w-7xl w-full mx-auto">
        <aside className={`no-print ${sidebarOpen ? 'fixed top-[61px] bottom-0 left-0 z-40 block' : 'hidden'} lg:block w-64 shrink-0 bg-[#172B4D] text-white p-4 space-y-1.5 overflow-y-auto`}>
          {sideBtn('overview', 'Gündəlik İdarəetmə', BarChart3)}
          {sideBtn('priority', 'Prioritet Siniflər', Award, classPriorities.filter((c) => c.status === 'red').length)}
          {sideBtn('unified', 'Birləşdirilmiş Sinif Bazası', Layers)}
          {sideBtn('subjects', 'Fənn Analitikası', BookOpen)}
          {sideBtn('students', 'Şagird İnkişaf Xəritəsi', Users)}
          {sideBtn('development', 'İnkişaf Planları', ClipboardList, devPlans.filter((p) => p.status !== 'completed').length)}
          {sideBtn('observations', 'Dərs Müşahidələri', Eye)}
          {sideBtn('practices', 'Uğurlu Təcrübələr', Sparkles)}
          {sideBtn('reports', 'Avtomatik Hesabatlar', FileSpreadsheet)}
          {sideBtn('notifications', 'Bildirişlər', Bell, dailyAlerts.length)}
        </aside>

        <main className="flex-1 p-4 sm:p-6 space-y-6 overflow-x-hidden">
          {statusMsg && (
            <div className="no-print p-3.5 rounded-2xl bg-[#159B75]/10 border border-[#159B75]/30 text-[#159B75] text-sm font-semibold flex justify-between items-center">
              <span>{statusMsg}</span>
              <button onClick={() => setStatusMsg('')} className="text-xs font-bold">Bağla</button>
            </div>
          )}

          {/* OVERVIEW */}
          {tab === 'overview' && (
            <div className="space-y-6">
              <div className="grid grid-cols-2 lg:grid-cols-5 gap-4">
                <div className="bg-white rounded-2xl p-4 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase">Ümumi Şagird</p>
                  <p className="text-2xl font-extrabold text-[#172B4D] mt-1">{students.length}</p>
                </div>
                <div className="bg-white rounded-2xl p-4 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase">Müəllimlər</p>
                  <p className="text-2xl font-extrabold text-[#3478DB] mt-1">{profiles.filter((p) => p.role === 'teacher').length}</p>
                </div>
                <div className="bg-white rounded-2xl p-4 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase">Aktiv Siniflər</p>
                  <p className="text-2xl font-extrabold text-[#159B75] mt-1">{allClasses.length}</p>
                </div>
                <div className="bg-white rounded-2xl p-4 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase">KSQ / BSQ Təsdiq</p>
                  <p className="text-lg font-extrabold text-[#172B4D] mt-1">{confirmedKsqPct}% / {confirmedBsqPct}%</p>
                </div>
                <div className="bg-white rounded-2xl p-4 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase">Akademik Orta</p>
                  <p className="text-2xl font-extrabold text-amber-600 mt-1">{schoolAvg}</p>
                </div>
              </div>

              {/* Daily Director Alerts */}
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-3">
                <h2 className="font-bold text-[#172B4D] text-sm flex items-center gap-2">
                  <AlertTriangle className="w-4 h-4 text-amber-500" /> Gündəlik İdarəetmə Göstəriciləri
                </h2>
                {dailyAlerts.length ? (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                    {dailyAlerts.map((al) => (
                      <button
                        key={al.id}
                        onClick={() => setTab(al.targetTab)}
                        className={`text-left p-3.5 rounded-xl border transition flex items-center justify-between gap-2 ${
                          al.severity === 'urgent' ? 'bg-rose-50 border-rose-200 text-rose-800 hover:bg-rose-100' :
                          al.severity === 'warning' ? 'bg-amber-50 border-amber-200 text-amber-800 hover:bg-amber-100' :
                          al.severity === 'success' ? 'bg-[#159B75]/10 border-[#159B75]/30 text-[#159B75]' :
                          'bg-[#EAF2FF] border-[#3478DB]/30 text-[#172B4D]'
                        }`}
                      >
                        <span className="text-xs font-semibold">{al.text}</span>
                        <span className="text-[11px] font-bold shrink-0">Bax →</span>
                      </button>
                    ))}
                  </div>
                ) : (
                  <p className="text-sm text-slate-400">Hazırda kritik xəbərdarlıq yoxdur.</p>
                )}
              </div>
            </div>
          )}

          {/* PRIORITY CLASSES */}
          {tab === 'priority' && (
            <div className="space-y-4">
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm">
                <h2 className="text-lg font-bold text-[#172B4D]">Siniflərin Avtomatik Prioritetləşdirilməsi</h2>
                <p className="text-xs text-slate-500 mt-0.5">Orta bal, aşağı nəticə payı, fənn fərqi və qiymətləndirmə dinamikası əsasında hesablanır.</p>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {classPriorities.map((c) => (
                  <div key={c.className} className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-2.5">
                    <div className="flex items-center justify-between gap-2">
                      <div className="flex items-center gap-2">
                        <span className="px-3 py-1 rounded-xl bg-[#172B4D] text-white font-bold text-sm">{c.className} sinfi</span>
                        <span className="text-xs text-slate-500">{c.studentCount} şagird</span>
                      </div>
                      <span className={`px-2.5 py-1 rounded-full text-[11px] font-bold border ${c.badgeClass}`}>{c.label}</span>
                    </div>
                    {c.avg !== null && (
                      <div className="flex flex-wrap gap-4 text-xs text-slate-600">
                        <span>Orta bal: <strong className="text-[#172B4D]">{c.avg}</strong></span>
                        <span>Qeyri-kafi: <strong>{c.lowShare}%</strong></span>
                        {c.delta !== null && (
                          <span className={`inline-flex items-center gap-1 font-bold ${c.delta >= 0 ? 'text-[#159B75]' : 'text-rose-600'}`}>
                            {c.delta >= 0 ? <TrendingUp className="w-3.5 h-3.5" /> : <TrendingDown className="w-3.5 h-3.5" />}
                            {c.delta > 0 ? `+${c.delta}` : c.delta} bal
                          </span>
                        )}
                      </div>
                    )}
                    <ul className="text-xs text-slate-600 space-y-1 list-disc pl-4">
                      {c.reasons.map((r, i) => <li key={i}>{r}</li>)}
                    </ul>
                    <div className="pt-1 flex justify-end">
                      <button
                        onClick={() => { setUnifiedClass(c.className); setTab('unified'); }}
                        className="text-xs font-bold text-[#3478DB] hover:underline"
                      >
                        Birləşdirilmiş cədvələ keç →
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* UNIFIED CLASS MATRIX */}
          {tab === 'unified' && (
            <div className="space-y-4">
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-lg font-bold text-[#172B4D]">Sinif üzrə Birləşdirilmiş KSQ / BSQ Bazası</h2>
                  <p className="text-xs text-slate-500">Müxtəlif müəllimlərin daxil etdiyi bütün fənlər üzrə qiymətləndirmələr</p>
                </div>
                <select value={unifiedClass} onChange={(e) => { setUnifiedClass(e.target.value); setSelectedUnifiedSubject(null); }} className="border rounded-xl px-3.5 py-2 text-sm font-bold bg-[#F4F7FB]">
                  {allClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                </select>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/80 overflow-x-auto shadow-sm">
                <table className="w-full text-left text-xs sm:text-sm">
                  <thead>
                    <tr className="bg-[#F4F7FB] border-b text-xs text-slate-600 uppercase">
                      <th className="py-3 px-4">Fənn</th>
                      <th className="py-3 px-4">Müəllim</th>
                      {unifiedMatrix.periodHeaders.map((h) => <th key={h} className="py-3 px-3 text-center">{h}</th>)}
                      <th className="py-3 px-4 text-center">Ümumi Orta</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {unifiedMatrix.rows.length ? unifiedMatrix.rows.map((r, i) => (
                      <tr key={i} onClick={() => setSelectedUnifiedSubject(r)} className="hover:bg-[#EAF2FF]/40 cursor-pointer">
                        <td className="py-3 px-4 font-bold text-[#3478DB]">{r.subject}</td>
                        <td className="py-3 px-4">{r.teacher}</td>
                        {unifiedMatrix.periodHeaders.map((h) => {
                          const cell = r.periods[h];
                          return (
                            <td key={h} className="py-3 px-3 text-center">
                              {cell ? (
                                <span className={`px-2 py-0.5 rounded-lg text-xs font-bold ${cell.confirmed ? 'bg-[#159B75]/15 text-[#159B75]' : 'bg-amber-100 text-amber-800'}`}>
                                  {cell.avg ?? 'Var'}
                                </span>
                              ) : <span className="text-slate-300">Yox</span>}
                            </td>
                          );
                        })}
                        <td className="py-3 px-4 text-center font-extrabold text-[#172B4D]">{r.allAvg ?? '—'}</td>
                      </tr>
                    )) : <tr><td colSpan={3 + unifiedMatrix.periodHeaders.length} className="py-8 text-center text-slate-400">Bu sinif üzrə hələ KSQ/BSQ daxil edilməyib.</td></tr>}
                  </tbody>
                </table>
              </div>

              {selectedUnifiedSubject && (
                <div className="bg-white rounded-2xl border border-[#3478DB]/30 p-5 shadow-sm space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-bold text-[#172B4D]">{unifiedClass} — {selectedUnifiedSubject.subject} ({selectedUnifiedSubject.teacher})</h3>
                    <button onClick={() => setSelectedUnifiedSubject(null)} className="text-xs font-bold text-slate-500">Bağla</button>
                  </div>
                  <div className="overflow-x-auto max-h-80">
                    <table className="w-full text-left text-xs">
                      <thead>
                        <tr className="bg-[#F4F7FB] border-b uppercase text-slate-600">
                          <th className="py-2 px-3">Şagird</th>
                          <th className="py-2 px-3">Qiymətləndirmə</th>
                          <th className="py-2 px-3">Bal</th>
                          <th className="py-2 px-3">Qiymət</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y">
                        {scores.filter((sc) => sc.ksq_submissions?.class_name === unifiedClass && sc.ksq_submissions?.subject === selectedUnifiedSubject.subject).map((sc, idx) => (
                          <tr key={idx}>
                            <td className="py-2 px-3 font-medium">{sc.students?.full_name}</td>
                            <td className="py-2 px-3">{sc.ksq_submissions?.ksq_periods?.title}</td>
                            <td className="py-2 px-3 font-bold">{sc.is_absent ? 'Qaib' : sc.score}</td>
                            <td className="py-2 px-3 font-bold">{sc.is_absent ? 'Qaib' : sc.grade}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* SUBJECT ANALYTICS */}
          {tab === 'subjects' && (
            <div className="bg-white rounded-2xl border border-slate-200/80 overflow-x-auto shadow-sm">
              <div className="p-5 border-b">
                <h2 className="text-lg font-bold text-[#172B4D]">Məktəb üzrə Fənn Analitikası</h2>
                <p className="text-xs text-slate-500">Fənlər üzrə KSQ, BSQ orta balları və keyfiyyət faizləri</p>
              </div>
              <table className="w-full text-left text-sm">
                <thead>
                  <tr className="bg-[#F4F7FB] border-b text-xs text-slate-600 uppercase">
                    <th className="py-3 px-4">Fənn</th>
                    <th className="py-3 px-4">Qiymət Sayı</th>
                    <th className="py-3 px-4">KSQ Orta</th>
                    <th className="py-3 px-4">BSQ Orta</th>
                    <th className="py-3 px-4">Ümumi Orta</th>
                    <th className="py-3 px-4">Keyfiyyət %</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {subjectStats.length ? subjectStats.map((s) => (
                    <tr key={s.name}>
                      <td className="py-3 px-4 font-bold text-[#172B4D]">{s.name}</td>
                      <td className="py-3 px-4">{s.count}</td>
                      <td className="py-3 px-4">{s.ksqAvg}</td>
                      <td className="py-3 px-4">{s.bsqAvg}</td>
                      <td className="py-3 px-4 font-bold text-[#3478DB]">{s.avg}</td>
                      <td className="py-3 px-4 font-bold text-[#159B75]">{s.quality}%</td>
                    </tr>
                  )) : <tr><td colSpan="6" className="py-8 text-center text-slate-400">Hələ fənn nəticəsi yoxdur.</td></tr>}
                </tbody>
              </table>
            </div>
          )}

          {/* STUDENT DEVELOPMENT MAP */}
          {tab === 'students' && (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
              <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-3">
                <h2 className="font-bold text-[#172B4D]">Şagird Seçin ({students.length})</h2>
                <div className="flex gap-2">
                  <div className="relative flex-1">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-2.5" />
                    <input value={studSearch} onChange={(e) => setStudSearch(e.target.value)} placeholder="Ad və ya UTİS..." className="w-full border rounded-xl pl-8 pr-3 py-2 text-xs" />
                  </div>
                  <select value={studClassFilter} onChange={(e) => setStudClassFilter(e.target.value)} className="border rounded-xl px-2.5 py-2 text-xs bg-white">
                    <option value="">Bütün siniflər</option>
                    {allClasses.map((c) => <option key={c} value={c}>{c}</option>)}
                  </select>
                </div>
                <div className="divide-y max-h-[480px] overflow-y-auto">
                  {students.filter((s) => (!studClassFilter || s.class_name === studClassFilter) && (!studSearch.trim() || s.full_name.toLowerCase().includes(studSearch.toLowerCase()) || s.utis_code.includes(studSearch))).slice(0, 60).map((s) => (
                    <button key={s.id} onClick={() => setSelectedStudent(s)} className={`w-full text-left py-2.5 px-3 rounded-xl flex justify-between items-center text-xs transition ${selectedStudent?.id === s.id ? 'bg-[#EAF2FF] text-[#172B4D] font-bold' : 'hover:bg-[#F4F7FB]'}`}>
                      <span>{s.full_name}</span>
                      <span className="px-2 py-0.5 rounded bg-slate-100 font-bold">{s.class_name}</span>
                    </button>
                  ))}
                </div>
              </div>

              <div className="lg:col-span-7 bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-4">
                {selectedStudent ? (() => {
                  const devMap = computeStudentDevelopmentMap(selectedStudent, scores, rules);
                  return (
                    <>
                      <div className="flex flex-wrap items-center justify-between gap-2 border-b pb-3">
                        <div>
                          <h3 className="text-lg font-bold text-[#172B4D]">{selectedStudent.full_name}</h3>
                          <p className="text-xs text-slate-500">{selectedStudent.class_name} sinfi • UTİS: {selectedStudent.utis_code}</p>
                        </div>
                        {devMap.needsSupportNotice && (
                          <span className="px-3 py-1 rounded-full bg-amber-100 text-amber-800 text-xs font-bold">
                            Əlavə metodik dəstək tövsiyə olunur
                          </span>
                        )}
                      </div>
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                        <div className="p-3 rounded-xl bg-[#159B75]/10 border border-[#159B75]/20">
                          <p className="font-bold text-[#159B75]">Güclü fənlər</p>
                          <p className="mt-1 text-slate-700">{devMap.strongSubjects.length ? devMap.strongSubjects.map((x) => `${x.subject} (${x.avg})`).join(', ') : 'Hələ müəyyən edilməyib'}</p>
                        </div>
                        <div className="p-3 rounded-xl bg-amber-50 border border-amber-200">
                          <p className="font-bold text-amber-800">Dəstək tələb edən fənlər</p>
                          <p className="mt-1 text-slate-700">{devMap.needsSupportSubjects.length ? devMap.needsSupportSubjects.map((x) => `${x.subject} (${x.avg})`).join(', ') : 'Yoxdur'}</p>
                        </div>
                      </div>
                      <table className="w-full text-left text-xs">
                        <thead>
                          <tr className="bg-[#F4F7FB] border-b uppercase text-slate-600">
                            <th className="py-2 px-3">Fənn</th>
                            <th className="py-2 px-3">Orta Bal</th>
                            <th className="py-2 px-3">Dinamika</th>
                            <th className="py-2 px-3">Yarımillik</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y">
                          {devMap.subjectRows.length ? devMap.subjectRows.map((r) => (
                            <tr key={r.subject}>
                              <td className="py-2 px-3 font-bold">{r.subject}</td>
                              <td className="py-2 px-3">{r.avg ?? '—'}</td>
                              <td className="py-2 px-3">{r.delta !== null ? (r.delta >= 0 ? `+${r.delta}` : r.delta) : '—'}</td>
                              <td className="py-2 px-3 font-bold">{r.sem.semScore ?? '—'} ({r.sem.semGrade ?? '—'})</td>
                            </tr>
                          )) : <tr><td colSpan="4" className="py-6 text-center text-slate-400">Bu şagird üçün hələ qiymət yoxdur.</td></tr>}
                        </tbody>
                      </table>
                    </>
                  );
                })() : <p className="text-sm text-slate-400 py-16 text-center">Fərdi inkişaf xəritəsinə baxmaq üçün soldan şagird seçin.</p>}
              </div>
            </div>
          )}

          {/* DEVELOPMENT PLANS */}
          {tab === 'development' && (
            <div className="space-y-6">
              <form onSubmit={createDevelopmentPlan} className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-3">
                <h2 className="font-bold text-[#172B4D] flex items-center gap-2"><Plus className="w-4 h-4 text-[#159B75]" /> Yeni İnkişaf Tapşırığı / Planı</h2>
                <div className="grid grid-cols-1 sm:grid-cols-4 gap-3">
                  <select value={dpClass} onChange={(e) => setDpClass(e.target.value)} className="border rounded-xl px-3 py-2 text-xs bg-white">
                    {allClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                  </select>
                  <select value={dpSubject} onChange={(e) => setDpSubject(e.target.value)} className="border rounded-xl px-3 py-2 text-xs bg-white">
                    {subjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                  </select>
                  <select value={dpAssignee} onChange={(e) => setDpAssignee(e.target.value)} className="border rounded-xl px-3 py-2 text-xs bg-white">
                    <option value="">Məsul şəxs seçin</option>
                    {teachersList.map((t) => <option key={t.id} value={t.id}>{t.full_name} ({t.role})</option>)}
                  </select>
                  <input type="date" value={dpDueDate} onChange={(e) => setDpDueDate(e.target.value)} className="border rounded-xl px-3 py-2 text-xs bg-white" />
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <input required value={dpProblem} onChange={(e) => setDpProblem(e.target.value)} placeholder="Müəyyən edilmiş problem" className="border rounded-xl px-3 py-2 text-xs" />
                  <input required value={dpGoal} onChange={(e) => setDpGoal(e.target.value)} placeholder="Məqsəd" className="border rounded-xl px-3 py-2 text-xs" />
                  <input required value={dpAction} onChange={(e) => setDpAction(e.target.value)} placeholder="Görüləcək tədbir" className="border rounded-xl px-3 py-2 text-xs" />
                  <input value={dpExpected} onChange={(e) => setDpExpected(e.target.value)} placeholder="Gözlənilən nəticə" className="border rounded-xl px-3 py-2 text-xs" />
                </div>
                <button type="submit" className="px-4 py-2 rounded-xl bg-[#3478DB] text-white text-xs font-bold">Tapşırığı Yarat və Təsdiqlə</button>
              </form>

              <div className="space-y-3">
                {devPlans.map((p) => (
                  <div key={p.id} className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-2">
                    <div className="flex flex-wrap justify-between gap-2">
                      <span className="font-bold text-sm text-[#172B4D]">{p.class_name} • {p.subject} — {p.problem}</span>
                      <select value={p.status} onChange={(e) => updatePlanStatus(p.id, e.target.value)} className="border rounded-lg px-2.5 py-1 text-xs font-semibold">
                        <option value="pending">Gözləyir</option>
                        <option value="in_progress">İcradadır</option>
                        <option value="completed">Tamamlandı</option>
                        <option value="overdue">Müddəti bitib</option>
                      </select>
                    </div>
                    <p className="text-xs text-slate-600"><strong>Məqsəd:</strong> {p.goal} • <strong>Tədbir:</strong> {p.action_plan}</p>
                    <p className="text-xs text-slate-500">Məsul: {p.assignee?.full_name || '—'} • Müddət: {p.due_date || '—'} {p.actual_result ? `• Faktiki nəticə: ${p.actual_result}` : ''}</p>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* OBSERVATIONS */}
          {tab === 'observations' && (
            <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-4">
              <h2 className="font-bold text-[#172B4D]">Dərs Müşahidələri və Metodik Monitorinq ({observations.length})</h2>
              <div className="space-y-3">
                {observations.length ? observations.map((o) => (
                  <div key={o.id} className="p-4 rounded-xl border bg-[#F4F7FB]/50 space-y-1.5 text-xs">
                    <div className="flex justify-between font-bold text-[#172B4D]">
                      <span>{o.teacher?.full_name} — {o.class_name} ({o.subject})</span>
                      <span>{o.observation_date}</span>
                    </div>
                    <p><strong>Güclü tərəflər:</strong> {o.strengths || '—'}</p>
                    <p><strong>İnkişaf ehtiyacları:</strong> {o.needs || '—'}</p>
                    <p><strong>Metodik tövsiyələr:</strong> {o.recommendations || '—'}</p>
                  </div>
                )) : <p className="text-sm text-slate-400">Hələ dərs müşahidəsi qeydi yoxdur.</p>}
              </div>
            </div>
          )}

          {/* SUCCESSFUL PRACTICES */}
          {tab === 'practices' && (
            <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-4">
              <h2 className="font-bold text-[#172B4D]">Uğurlu Təcrübələr ({practices.length})</h2>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {practices.length ? practices.map((pr) => (
                  <div key={pr.id} className="p-4 rounded-2xl border space-y-2">
                    <div className="flex justify-between items-start gap-2">
                      <div>
                        <span className="text-[11px] font-bold px-2 py-0.5 rounded-full bg-[#EAF2FF] text-[#3478DB]">{pr.activity_type}</span>
                        <h3 className="font-bold text-sm text-[#172B4D] mt-1">{pr.title}</h3>
                        <p className="text-xs text-slate-500">{pr.author?.full_name} • {pr.subject} {pr.class_name}</p>
                      </div>
                      <button onClick={() => togglePracticeApproval(pr)} className={`px-2.5 py-1 rounded-lg text-xs font-bold ${pr.is_approved ? 'bg-[#159B75] text-white' : 'bg-slate-100 text-slate-600'}`}>
                        {pr.is_approved ? 'Təsdiqlənib' : 'Təsdiqlə'}
                      </button>
                    </div>
                    <p className="text-xs text-slate-600">{pr.description}</p>
                  </div>
                )) : <p className="text-sm text-slate-400">Hələ paylaşılmış uğurlu təcrübə yoxdur.</p>}
              </div>
            </div>
          )}

          {/* REPORTS */}
          {tab === 'reports' && (
            <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-lg font-bold text-[#172B4D]">Məktəbin Avtomatik Hesabatları</h2>
                  <p className="text-xs text-slate-500">Sinif prioritetləri, fənn nəticələri və inkişaf tədbirlərini ixrac edin</p>
                </div>
                <div className="flex gap-2">
                  <button onClick={exportDirectorReportExcel} className="px-4 py-2 rounded-xl bg-[#159B75] text-white text-xs font-bold flex items-center gap-1.5">
                    <Download className="w-4 h-4" /> Excel İxrac Et
                  </button>
                  <button onClick={() => window.print()} className="px-4 py-2 rounded-xl border text-xs font-bold flex items-center gap-1.5">
                    <Printer className="w-4 h-4" /> Çap / PDF
                  </button>
                </div>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 text-xs">
                <div className="p-4 rounded-xl bg-[#F4F7FB]"><strong>Prioritet Siniflər:</strong> {classPriorities.filter((c) => c.status === 'red').length} təcili, {classPriorities.filter((c) => c.status === 'green').length} müsbət</div>
                <div className="p-4 rounded-xl bg-[#F4F7FB]"><strong>Fənn Sayı:</strong> {subjectStats.length} aktiv fənn</div>
                <div className="p-4 rounded-xl bg-[#F4F7FB]"><strong>İnkişaf Planları:</strong> {devPlans.filter((p) => p.status === 'completed').length} / {devPlans.length} tamamlanıb</div>
              </div>
            </div>
          )}

          {/* NOTIFICATIONS */}
          {tab === 'notifications' && (
            <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-3">
              <h2 className="font-bold text-[#172B4D]">Sistem Xəbərdarlıqları</h2>
              {dailyAlerts.length ? dailyAlerts.map((a) => (
                <div key={a.id} className="p-3.5 rounded-xl border bg-[#F4F7FB]/50 flex justify-between items-center text-xs font-semibold">
                  <span>{a.text}</span>
                  <button onClick={() => setTab(a.targetTab)} className="text-[#3478DB] font-bold">Keçid →</button>
                </div>
              )) : <p className="text-sm text-slate-400">Yeni bildiriş yoxdur.</p>}
            </div>
          )}
        </main>
      </div>
    </div>
  );
}
