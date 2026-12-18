'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase, calculateGrade } from '../../lib/supabase';
import {
  buildObservationLandscapeHtml,
  buildObservationsSummaryHtml,
  buildDocumentTableHtml,
  printCleanHtml,
  downloadWordHtml,
  downloadPdfFromHtml,
} from '../../lib/printDoc';
import {
  DEFAULT_RULES,
  computeClassPriorities,
  computeDailyDirectorAlerts,
  computeUnifiedClassMatrix,
  computeStudentDevelopmentMap,
  isBsqGradeAllowed,
  mergeSubgroupSubmissions,
} from '../../lib/analytics';
import {
  ShieldCheck, LogOut, BarChart3, Award, Layers, Users, BookOpen,
  ClipboardList, Eye, Sparkles, FileSpreadsheet, Bell, RefreshCw,
  ArrowLeft, Printer, Download, CheckCircle2, AlertTriangle, Plus, Menu, X,
  Search, TrendingUp, TrendingDown, Target, CalendarDays
} from 'lucide-react';


const RUBRIK_CRITERIA = [
  { id: 1, title: 'Dərsin planlaşdırılması', hint: 'Təlim nəticəsi, meyarlar, fəaliyyət ardıcıllığı və planla real gedişin uyğunluğu' },
  { id: 2, title: 'Fəaliyyətlərin təlim nəticəsinə uyğunluğu', hint: 'Hər tapşırığın şagirdi təlim nəticəsinə yaxınlaşdırması' },
  { id: 3, title: 'Öyrənmə vəziyyətinin izlənilməsi', hint: 'Çətinliyin vaxtında görülməsi, dəstək və nəticənin yenidən yoxlanılması' },
  { id: 4, title: 'Əks-əlaqənin keyfiyyəti', hint: 'Şagirdə konkret düzəliş addımının göstərilməsi' },
  { id: 5, title: 'Təlim nəticəsi və qiymətləndirmə meyarlarının təqdim edilməsi', hint: 'Nəticə və meyarların nümunə üzərində izahı və xatırladılması' },
  { id: 6, title: 'Diferensial yanaşma', hint: 'Fərqli ehtiyacı olan şagirdlər üçün tapşırıq və dəstəyin uyğunlaşdırılması' },
  { id: 7, title: 'Sual-cavab və müzakirənin təşkili', hint: 'Düşünmə vaxtı, əsaslandırma sualları və müzakirəyə cəlb' },
  { id: 8, title: 'Qiymətləndirmə meyarları', hint: 'Elan edilmiş meyarların şagird işini yoxlamaq üçün ardıcıl tətbiqi' },
  { id: 9, title: 'Sinifdə nizam-intizamın idarə olunması', hint: 'Qaydalar, fəaliyyətlərarası keçidlər və pozuntuya reaksiya' },
  { id: 10, title: 'Qarşılıqlı münasibətlər və ünsiyyət', hint: 'Səhv cavaba münasibət və şagirdlərin fikir bildirmə imkanı' },
  { id: 11, title: 'Resurslardan səmərəli istifadə', hint: 'Resursun mövzuya köməyi və şagirdlərin ondan istifadə edib-etməməsi' },
];
const emptyRubricItems = () => RUBRIK_CRITERIA.map((c) => ({ id: c.id, title: c.title, level: 3, note: '', direction: '' }));

export default function DirectorPanel() {
  const router = useRouter();
  const [profile, setProfile] = useState(null);
  const [tab, setTab] = useState('overview');
  const [selectedKsqOwnerId, setSelectedKsqOwnerId] = useState('ADMIN_BSQ');
  const [selectedSubClass, setSelectedSubClass] = useState('');
  const [subSubjectFilter, setSubSubjectFilter] = useState('ALL');
  const [viewSubModal, setViewSubModal] = useState(null); // overview | priority | unified | subjects | students | development | observations | practices | reports | notifications
  const tabRestoredRef = useRef(false);
  useEffect(() => {
    if (typeof window !== 'undefined') {
      const savedTab = sessionStorage.getItem('quba04_tab_director');
      if (savedTab) setTab(savedTab);
      tabRestoredRef.current = true;
    }
  }, []);
  useEffect(() => {
    if (tabRestoredRef.current && typeof window !== 'undefined') {
      sessionStorage.setItem('quba04_tab_director', tab);
    }
  }, [tab]);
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
  const [periods, setPeriods] = useState([]);
  const [devPlans, setDevPlans] = useState([]);
  const [observations, setObservations] = useState([]);
  const [obsFilter, setObsFilter] = useState('all'); // all | mine | deputy
  const [selectedObs, setSelectedObs] = useState(null);
  const [obsForm, setObsForm] = useState({
    teacher_id: '', class_name: '', subject: '', lesson_topic: '',
    learning_outcome: '', presented_criteria: '',
    observation_date: new Date().toISOString().split('T')[0],
    strengths: '', needs: '', recommendations: '', discussion_note: '', follow_up_date: '',
    rubric_items: emptyRubricItems(),
  });
  const [practices, setPractices] = useState([]);

  // Filters & Selections
  const [unifiedClass, setUnifiedClass] = useState('');
  const [bsqForm, setBsqForm] = useState({ title: 'BSQ 1', ksq_date: new Date().toISOString().slice(0, 10), semester: '1', target_classes: [] });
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
        { data: periodData },
        { data: dpData },
        { data: obsData },
        { data: pracData },
      ] = await Promise.all([
        supabase.from('schools').select('*').limit(1),
        supabase.from('system_rules').select('*').eq('id', 1).maybeSingle(),
        supabase.from('students').select('*').order('class_name').order('full_name').range(0, 4999),
        supabase.from('school_classes').select('*').order('grade_level').order('section_index'),
        supabase.from('subjects').select('*').order('name'),
        supabase.from('profiles').select('*').order('full_name'),
        supabase.from('ksq_submissions').select('*, ksq_periods(title, ksq_date, eval_type, semester)').order('confirmed_at', { ascending: false }),
        supabase.from('ksq_scores').select('score, grade, is_absent, student_id, submission_id, students(full_name, utis_code, class_name), ksq_submissions(subject, class_name, ksq_period_id, ksq_periods(title, ksq_date, eval_type, semester))'),
        supabase.from('ksq_periods').select('*').order('ksq_date', { ascending: false }),
        supabase.from('development_plans').select('*, assignee:profiles!development_plans_assigned_to_fkey(full_name, role)').order('created_at', { ascending: false }),
        supabase.from('lesson_observations').select('*, teacher:profiles!lesson_observations_teacher_id_fkey(full_name), observer:profiles!lesson_observations_observer_id_fkey(full_name, role)').order('observation_date', { ascending: false }),
        supabase.from('successful_practices').select('*, author:profiles!successful_practices_author_id_fkey(full_name)').order('created_at', { ascending: false }),
      ]);

      setSchools(schData || []);
      if (ruleRow) setRules({ ...DEFAULT_RULES, ...ruleRow });
      setStudents(studData || []);
      setSchoolClasses(clsData || []);
      setSubjects(subjData || []);
      setProfiles(profData || []);
      const profMap = Object.fromEntries((profData || []).map((p) => [p.id, p]));
    setSubmissions((subData || []).map((s) => ({ ...s, profiles: profMap[s.teacher_id] ? { full_name: profMap[s.teacher_id].full_name } : null })));
      setScores(scData || []);
      setPeriods(periodData || []);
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

  async function createPlanFromQualityRow(clsObj) {
    const { error } = await supabase.from('development_plans').insert({
      school_id: schools[0]?.id || profile?.school_id || null,
      created_by: profile?.id,
      class_name: clsObj.className,
      subject: 'Ümumi',
      problem_summary: `${clsObj.className} sinfi üzrə orta bal: ${clsObj.avg ?? '—'}, zəif nəticə payı: ${clsObj.lowShare}%. ${clsObj.reasons.join(' ')}`,
      action_plan: 'Fərdi dəstək dərsləri, mövzu üzrə təkrar KSQ monitorinqi və metodik dərs dinləməsi təşkil edilsin.',
      target_indicator: `Orta bal ≥ ${rules.priority_green_avg}`,
      status: 'pending',
    });
    if (error) { setStatusMsg('Xəta: ' + error.message); return; }
    setStatusMsg(`${clsObj.className} sinfi üçün tədbir İnkişaf Planına əlavə edildi.`);
    await refreshAll();
  }

  function exportQualityPlanExcel() {
    const rows = classPriorities.map((c) => ({
      'Sinif': c.className,
      'Şagird sayı': c.studentCount,
      'Orta bal': c.avg ?? '—',
      'Zəif nəticə %': c.lowShare,
      'Status': c.label,
      'Hədəf': `Orta bal ≥ ${rules.priority_green_avg}`,
      'Əsaslandırma': c.reasons.join(' | '),
    }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Keyfiyyet_Plani');
    XLSX.writeFile(wb, `Mektebin_Keyfiyyet_Plani_${new Date().toISOString().slice(0, 10)}.xlsx`);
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

  // Real-data SWOT computation
  const redCls = classPriorities.filter((c) => c.status === 'red');
  const yellowCls = classPriorities.filter((c) => c.status === 'yellow');
  const greenCls = classPriorities.filter((c) => c.status === 'green');
  const blueCls = classPriorities.filter((c) => c.status === 'blue');
  const insuffCls = classPriorities.filter((c) => c.status === 'insufficient');
  const strongSubjs = subjectStats.filter((s) => s.avg !== '—' && Number(s.avg) >= Number(rules.priority_green_avg));
  const weakSubjs = subjectStats.filter((s) => s.avg !== '—' && Number(s.avg) < Number(rules.priority_yellow_avg));
  const unconfirmedSubs = submissions.filter((s) => !s.confirmed_at);
  const posDynCls = classPriorities.filter((c) => c.delta !== null && c.delta > 0);
  const negDynCls = classPriorities.filter((c) => c.delta !== null && c.delta < -5);
  const approvedPracs = practices.filter((p) => p.is_approved || p.status === 'approved');
  const highRatedObs = observations.filter((o) => Number(o.rating || 0) >= 4);

  const swotData = {
    S: [
      greenCls.length ? `${greenCls.length} sinif yüksək nəticə zonası (Yaşıl) tələblərini ödəyir: ${greenCls.map((c) => c.className).join(', ')}.` : null,
      blueCls.length ? `${blueCls.length} sinif stabil nəticə göstərir (${blueCls.map((c) => c.className).join(', ')}).` : null,
      strongSubjs.length ? `${strongSubjs.length} fənn üzrə orta bal ${rules.priority_green_avg}+ səviyyəsindədir (${strongSubjs.map((s) => `${s.name}: ${s.avg}`).join(', ')}).` : null,
      approvedPracs.length ? `${approvedPracs.length} təsdiqlənmiş uğurlu metodik təcrübə bazada mövcuddur.` : null,
      highRatedObs.length ? `${highRatedObs.length} dərs müşahidəsində 4–5 bal səviyyəsində tədris keyfiyyəti qeydə alınıb.` : null,
    ].filter(Boolean),
    W: [
      redCls.length ? `${redCls.length} kritik (Qırmızı) sinif təcili müdaxilə tələb edir: ${redCls.map((c) => `${c.className} (${c.avg ?? '—'})`).join(', ')}.` : null,
      yellowCls.length ? `${yellowCls.length} nəzarət (Sarı) sinfində dəstək ehtiyacı var (${yellowCls.map((c) => c.className).join(', ')}).` : null,
      weakSubjs.length ? `${weakSubjs.length} fənn üzrə orta bal hədəfdən aşağıdır (${weakSubjs.map((s) => `${s.name}: ${s.avg}`).join(', ')}).` : null,
      unconfirmedSubs.length ? `${unconfirmedSubs.length} KSQ/BSQ cədvəli hələ müəllimlər tərəfindən yekun təsdiqlənməyib.` : null,
    ].filter(Boolean),
    O: [
      posDynCls.length ? `${posDynCls.length} sinifdə son qiymətləndirmədə müsbət artım dinamikası var (${posDynCls.map((c) => `${c.className}: +${c.delta}`).join(', ')}).` : null,
      devPlans.filter((p) => p.status !== 'completed').length ? `Hazırda ${devPlans.filter((p) => p.status !== 'completed').length} aktiv inkişaf tədbiri icra olunur.` : null,
      observations.length ? `Məktəb üzrə ${observations.length} dərs müşahidəsi əsasında müəllimlərə fərdi metodik dəstək vermək mümkündür.` : null,
      practices.length ? `Paylaşılmış ${practices.length} metodik təcrübəni digər sinif və müəllimlərə yaymaq imkanı var.` : null,
    ].filter(Boolean),
    T: [
      negDynCls.length ? `${negDynCls.length} sinifdə nəticələrdə 5+ bal azalma müşahidə olunur (${negDynCls.map((c) => `${c.className}: ${c.delta}`).join(', ')}).` : null,
      classPriorities.filter((c) => c.lowShare >= 25).length ? `${classPriorities.filter((c) => c.lowShare >= 25).length} sinifdə "2" qiyməti alanların payı 25%-i keçib.` : null,
      insuffCls.length ? `${insuffCls.length} sinifdə analitika üçün məlumat kifayət deyil (<3 qiymət) — kor zona riski.` : null,
      dailyAlerts.filter((a) => a.severity === 'urgent').length ? `${dailyAlerts.filter((a) => a.severity === 'urgent').length} təcili idarəetmə xəbərdarlığı aktivdir.` : null,
    ].filter(Boolean),
  };

  const qualityPctAll = graded.length
    ? ((graded.filter((s) => (s.grade || calculateGrade(s.score)) >= 4).length / graded.length) * 100).toFixed(1)
    : '0.0';
  const quantityPctAll = graded.length
    ? ((graded.filter((s) => (s.grade || calculateGrade(s.score)) >= 3).length / graded.length) * 100).toFixed(1)
    : '0.0';

  async function handleDirectorAddBsq(e) {
    e.preventDefault();
    if (!bsqForm.title.trim() || !bsqForm.ksq_date) return;
    const sid = profile?.school_id;
    const { error } = await supabase.from('ksq_periods').insert({
      school_id: sid,
      title: bsqForm.title.trim(),
      ksq_date: bsqForm.ksq_date,
      eval_type: 'BSQ',
      semester: Number(bsqForm.semester || 1),
      target_classes: bsqForm.target_classes,
    });
    if (error) { alert(error.message); return; }
    setBsqForm({ title: 'BSQ 1', ksq_date: new Date().toISOString().slice(0, 10), semester: '1', target_classes: [] });
    await refreshAll(profile);
  }

  async function handleDirectorDeletePeriod(id) {
    await supabase.from('ksq_periods').delete().eq('id', id);
    await refreshAll(profile);
  }

  async function saveDirectorObservation(e) {
    e.preventDefault();
    if (!obsForm.teacher_id || !obsForm.class_name || !obsForm.subject) {
      setStatusMsg('Zəhmət olmasa müəllim, sinif və fənni seçin.');
      return;
    }
    const avgLvl = obsForm.rubric_items?.length
      ? Math.round(obsForm.rubric_items.reduce((a, b) => a + Number(b.level || 3), 0) / obsForm.rubric_items.length)
      : 4;
    const { error } = await supabase.from('lesson_observations').insert({
      school_id: schools[0]?.id || profile?.school_id || null,
      observer_id: profile.id,
      teacher_id: obsForm.teacher_id,
      class_name: obsForm.class_name,
      subject: obsForm.subject,
      lesson_topic: obsForm.lesson_topic,
      observation_date: obsForm.observation_date,
      rating: Math.min(5, Math.max(1, avgLvl)),
      criteria_scores: {
        form_type: 'RUBRİK – MÜŞAHİDƏ FORMASI',
        learning_outcome: obsForm.learning_outcome,
        presented_criteria: obsForm.presented_criteria,
        discussion_note: obsForm.discussion_note,
        criteria: obsForm.rubric_items,
      },
      strengths: obsForm.strengths,
      needs: obsForm.needs,
      recommendations: obsForm.recommendations,
      follow_up_date: obsForm.follow_up_date || null,
    });
    if (error) { setStatusMsg('Xəta: ' + error.message); return; }
    setStatusMsg('Direktor dərs müşahidəsi (RUBRİK – MÜŞAHİDƏ FORMASI) qeydə alındı.');
    setObsForm({
      teacher_id: '', class_name: '', subject: '', lesson_topic: '',
      learning_outcome: '', presented_criteria: '',
      observation_date: new Date().toISOString().split('T')[0],
      strengths: '', needs: '', recommendations: '', discussion_note: '', follow_up_date: '',
      rubric_items: emptyRubricItems(),
    });
    await refreshAll(profile);
  }

  const escHtml = (v) => String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  function buildObservationLandscapeHtml(obs) {
    const cs = obs.criteria_scores || {};
    const critList = Array.isArray(cs.criteria) ? cs.criteria : [];
    const rowsHtml = critList.map((c) => `
      <tr>
        <td style="border:1px solid #94a3b8;padding:5px 7px;width:25%;vertical-align:top;"><strong>${escHtml(c.id)}. ${escHtml(c.title)}</strong></td>
        <td style="border:1px solid #94a3b8;padding:5px 7px;width:9%;text-align:center;font-weight:bold;vertical-align:top;">${escHtml(c.level)}</td>
        <td style="border:1px solid #94a3b8;padding:5px 7px;width:34%;vertical-align:top;">${escHtml(c.note || '—')}</td>
        <td style="border:1px solid #94a3b8;padding:5px 7px;width:32%;vertical-align:top;">${escHtml(c.direction || '—')}</td>
      </tr>
    `).join('');
    return `
      <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
      <head>
        <meta charset='utf-8'>
        <title>RUBRİK – MÜŞAHİDƏ FORMASI (Albom)</title>
        <!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom><w:DoNotOptimizeForBrowser/></w:WordDocument></xml><![endif]-->
        <style>
          @page { size: A4 landscape; mso-page-orientation: landscape; margin: 1.0cm 1.2cm; }
          @page WordSection1 { size: 29.7cm 21.0cm; mso-page-orientation: landscape; margin: 1.0cm 1.2cm; }
          div.WordSection1 { page: WordSection1; }
          body { font-family: Arial, sans-serif; font-size: 11px; color: #172B4D; margin: 0; padding: 12px; }
          table { width: 100%; border-collapse: collapse; margin-top: 8px; table-layout: fixed; }
          th, td { border: 1px solid #94a3b8; padding: 5px 7px; word-wrap: break-word; }
          .meta-grid { width: 100%; border-collapse: collapse; margin-bottom: 6px; }
          .meta-grid td { border: 1px solid #cbd5e1; padding: 4px 8px; font-size: 11px; }
          @media print {
            body { padding: 0; }
            .no-print-btn { display: none !important; }
          }
        </style>
      </head>
      <body>
        <div class="WordSection1">
          <h2 style="text-align:center;margin:0 0 8px 0;font-size:15px;">Dərs müşahidəsi və inkişaf istiqamətləri üzrə<br/>RUBRİK – MÜŞAHİDƏ FORMASI</h2>
          <table class="meta-grid">
            <tr>
              <td><strong>Məktəb:</strong> ${escHtml(schoolName)}</td>
              <td><strong>Tarix:</strong> ${escHtml(obs.observation_date || '—')}</td>
              <td><strong>Sinif / Fənn:</strong> ${escHtml(obs.class_name || '—')} • ${escHtml(obs.subject || '—')}</td>
            </tr>
            <tr>
              <td><strong>Müəllim:</strong> ${escHtml(obs.teacher?.full_name || '—')}</td>
              <td><strong>Müşahidəçi:</strong> ${escHtml(obs.observer?.full_name || '—')}</td>
              <td><strong>Dərsin mövzusu:</strong> ${escHtml(obs.lesson_topic || '—')}</td>
            </tr>
            ${(cs.learning_outcome || cs.presented_criteria) ? `
            <tr>
              <td colspan="2"><strong>Təlim nəticəsi:</strong> ${escHtml(cs.learning_outcome || '—')}</td>
              <td><strong>Şagirdlərə təqdim edilən meyarlar:</strong> ${escHtml(cs.presented_criteria || '—')}</td>
            </tr>` : ''}
          </table>
          <table>
            <thead>
              <tr style="background:#EAF2FF;">
                <th style="width:25%;text-align:left;">№ / Meyar</th>
                <th style="width:9%;text-align:center;">Seçim (1–4)</th>
                <th style="width:34%;text-align:left;">Müşahidə qeydi / Konkret nümunə</th>
                <th style="width:32%;text-align:left;">Güclü tərəf / İnkişaf istiqaməti</th>
              </tr>
            </thead>
            <tbody>${rowsHtml}</tbody>
          </table>
          <table class="meta-grid" style="margin-top:8px;">
            <tr>
              <td style="width:50%;"><strong>Ümumi güclü tərəflər:</strong> ${escHtml(obs.strengths || '—')}</td>
              <td style="width:50%;"><strong>İnkişaf ehtiyacları:</strong> ${escHtml(obs.needs || '—')}</td>
            </tr>
            <tr>
              <td><strong>Növbəti diqqət nöqtəsi:</strong> ${escHtml(obs.recommendations || '—')}</td>
              <td><strong>Müəllimlə müzakirə qeydi:</strong> ${escHtml(cs.discussion_note || '—')}</td>
            </tr>
          </table>
          <p style="margin-top:16px;font-size:11px;">Müəllimin imzası: ________________________ &nbsp;&nbsp;&nbsp;&nbsp; Müşahidəçinin imzası: ________________________ &nbsp;&nbsp;&nbsp;&nbsp; Tarix: ____________</p>
        </div>
      </body></html>
    `;
  }

  function exportObservationWord(obs) {
    const html = buildObservationLandscapeHtml(obs, school?.name);
    downloadWordHtml(html, `Ders_Musahidesi_${obs.class_name}_${obs.observation_date}.doc`);
  }

  function exportObservationPdf(obs) {
    const html = buildObservationLandscapeHtml(obs, school?.name);
    downloadPdfFromHtml(html, `Ders_Musahidesi_${obs.class_name}_${obs.observation_date}.pdf`, true);
  }

  function printObservationLandscape(obs) {
    const html = buildObservationLandscapeHtml(obs, school?.name);
    printCleanHtml(html);
  }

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
          {sideBtn('quality_plan', 'Məktəbin Keyfiyyət Planı', Target)}
          {sideBtn('swot', 'SWOT Analiz', TrendingUp)}
          {sideBtn('unified', 'KSQ və BSQ nəticələrini izlə', Layers)}
          {sideBtn('ksq_dates', 'KSQ / BSQ Tarixləri', CalendarDays)}
          {sideBtn('class_submissions', 'Sinif üzrə Yazılmış KSQ-lər', ClipboardList)}
          {sideBtn('subjects', 'Fənn Analitikası', BookOpen)}
          {sideBtn('students', 'Şagird İnkişaf Xəritəsi', Users)}
          {sideBtn('development', 'İnkişaf Planları', ClipboardList, devPlans.filter((p) => p.status !== 'completed').length)}
          {sideBtn('observations', 'Dərs Müşahidələri', Eye)}
          {sideBtn('practices', 'Uğurlu Təcrübələr', Sparkles)}
          {sideBtn('reports', 'Avtomatik Hesabatlar', FileSpreadsheet)}
          {sideBtn('notifications', 'Bildirişlər', Bell, dailyAlerts.length)}
          <div className="pt-3 mt-3 border-t border-white/15 space-y-1.5">
            <button
              onClick={() => { router.push(`/dashboard?viewAs=teacher&teacherId=${profile?.id || ''}`); setSidebarOpen(false); }}
              className="w-full flex items-center gap-2.5 px-3.5 py-2.5 rounded-xl text-xs sm:text-sm font-bold bg-[#159B75] text-white hover:bg-[#128665] shadow-md transition"
            >
              <BookOpen className="w-4 h-4 shrink-0" />
              <span className="truncate">Öz Siniflərim & KSQ</span>
            </button>
            <button
              onClick={() => {
                const firstT = teachers?.[0]?.id || '';
                router.push(`/dashboard?viewAs=teacher${firstT ? `&teacherId=${firstT}` : ''}`);
                setSidebarOpen(false);
              }}
              className="w-full flex items-center gap-2.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white/10 text-white hover:bg-white/20 transition"
            >
              <Eye className="w-4 h-4 shrink-0" />
              <span className="truncate">Müəllim Kabinetinə Bax</span>
            </button>
          </div>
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

          {/* MƏKTƏBİN KEYFİYYƏT PLANI */}
          {tab === 'quality_plan' && (
            <div className="space-y-6">
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-lg font-bold text-[#172B4D]">Məktəbin Keyfiyyət Planı (Real Baza Göstəriciləri Əsasında)</h2>
                  <p className="text-xs text-slate-500">Ümumi tədris vəziyyəti, siniflərin prioritet bölgüsü və avtomatik tədbir planı</p>
                </div>
                <div className="flex gap-2">
                  <button onClick={exportQualityPlanExcel} className="px-3.5 py-2 rounded-xl bg-[#159B75] text-white text-xs font-bold flex items-center gap-1.5"><Download className="w-3.5 h-3.5" /> Excel</button>
                  <button onClick={() => printCleanHtml(buildDocumentTableHtml({
      title: 'Məktəb Üzrə Hesabat',
      subtitle: school?.name || 'Quba 4 №-li məktəb-lisey',
      schoolName: school?.name,
      headers: ['Sinif', 'Şagird Sayı', 'Orta Bal', 'Keyfiyyət %', 'Müvəffəqiyyət %', 'Status'],
      rows: classPriorities.map((c) => [c.className, c.studentCount, c.avg ?? '—', `${c.quality ?? 0}%`, `${c.quantity ?? 0}%`, c.statusLabel || c.status]),
    }))} className="px-3.5 py-2 rounded-xl bg-[#172B4D] text-white text-xs font-bold flex items-center gap-1.5"><Printer className="w-3.5 h-3.5" /> Çap</button>
                </div>
              </div>

              <div className="grid grid-cols-2 lg:grid-cols-5 gap-4">
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-semibold">Məktəb Orta Balı</div>
                  <div className="text-2xl font-extrabold text-[#3478DB] mt-1">{schoolAvg}</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-semibold">Keyfiyyət % (4–5)</div>
                  <div className="text-2xl font-extrabold text-[#159B75] mt-1">{qualityPctAll}%</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-semibold">Kəmiyyət % (3–5)</div>
                  <div className="text-2xl font-extrabold text-[#172B4D] mt-1">{quantityPctAll}%</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-semibold">KSQ / BSQ Təsdiq %</div>
                  <div className="text-2xl font-extrabold text-[#3478DB] mt-1">{confirmedKsqPct}% / {confirmedBsqPct}%</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-semibold">Plan İcrası (Tam / Cəmi)</div>
                  <div className="text-2xl font-extrabold text-amber-600 mt-1">{devPlans.filter((p) => p.status === 'completed').length} / {devPlans.length}</div>
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
                <div className="p-3.5 rounded-2xl bg-rose-50 border border-rose-200 text-rose-800 text-xs font-bold">Qırmızı (Təcili): {redCls.length} sinif</div>
                <div className="p-3.5 rounded-2xl bg-amber-50 border border-amber-200 text-amber-800 text-xs font-bold">Sarı (Nəzarət): {yellowCls.length} sinif</div>
                <div className="p-3.5 rounded-2xl bg-blue-50 border border-blue-200 text-blue-800 text-xs font-bold">Mavi (Stabil): {blueCls.length} sinif</div>
                <div className="p-3.5 rounded-2xl bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-bold">Yaşıl (Yüksək): {greenCls.length} sinif</div>
                <div className="p-3.5 rounded-2xl bg-slate-100 border border-slate-200 text-slate-700 text-xs font-bold">Məlumat az: {insuffCls.length} sinif</div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/80 overflow-x-auto shadow-sm">
                <table className="w-full text-left text-xs">
                  <thead>
                    <tr className="bg-[#F4F7FB] border-b text-slate-600 uppercase">
                      <th className="py-3 px-4">Sinif</th>
                      <th className="py-3 px-4">Status</th>
                      <th className="py-3 px-4">Orta Bal</th>
                      <th className="py-3 px-4">Hədəf</th>
                      <th className="py-3 px-4">Baza Əsaslandırması</th>
                      <th className="py-3 px-4">Plan Vəziyyəti</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {classPriorities.map((c) => {
                      const hasPlan = devPlans.some((p) => p.class_name === c.className && p.status !== 'completed');
                      return (
                        <tr key={c.className} className="hover:bg-[#F4F7FB]/60">
                          <td className="py-3 px-4 font-bold text-[#172B4D]">{c.className}</td>
                          <td className="py-3 px-4"><span className={`px-2 py-0.5 rounded-full font-bold border ${c.badgeClass}`}>{c.label}</span></td>
                          <td className="py-3 px-4 font-bold text-[#3478DB]">{c.avg ?? '—'}</td>
                          <td className="py-3 px-4 font-semibold text-[#159B75]">≥ {rules.priority_green_avg}</td>
                          <td className="py-3 px-4 text-slate-600 max-w-md">{c.reasons.join(' ')}</td>
                          <td className="py-3 px-4">
                            {hasPlan ? (
                              <span className="px-2.5 py-1 rounded-lg bg-emerald-50 text-[#159B75] font-semibold">Aktiv plan var</span>
                            ) : (c.status === 'red' || c.status === 'yellow') ? (
                              <button onClick={() => createPlanFromQualityRow(c)} className="px-2.5 py-1 rounded-lg bg-[#3478DB] text-white font-semibold hover:opacity-90">
                                + İnkişaf Planına Əlavə Et
                              </button>
                            ) : (
                              <span className="text-slate-400">Monitorinq</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* SWOT ANALİZ (BAZA MƏLUMATLARI ƏSASINDA) */}
          {tab === 'swot' && (
            <div className="space-y-5">
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-lg font-bold text-[#172B4D]">Məktəbin SWOT Analizi (Real Baza Göstəriciləri)</h2>
                  <p className="text-xs text-slate-500">Məlumatlar KSQ/BSQ nəticələri, sinif prioritetləri, dərs müşahidələri və inkişaf planlarından avtomatik hesablanır</p>
                </div>
                <button onClick={() => printCleanHtml(buildDocumentTableHtml({
      title: 'Məktəb Üzrə Hesabat',
      subtitle: school?.name || 'Quba 4 №-li məktəb-lisey',
      schoolName: school?.name,
      headers: ['Sinif', 'Şagird Sayı', 'Orta Bal', 'Keyfiyyət %', 'Müvəffəqiyyət %', 'Status'],
      rows: classPriorities.map((c) => [c.className, c.studentCount, c.avg ?? '—', `${c.quality ?? 0}%`, `${c.quantity ?? 0}%`, c.statusLabel || c.status]),
    }))} className="px-3.5 py-2 rounded-xl bg-[#172B4D] text-white text-xs font-bold flex items-center gap-1.5">
                  <Printer className="w-3.5 h-3.5" /> Çap / PDF
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                <div className="bg-emerald-50/70 border border-emerald-200 rounded-2xl p-5 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-extrabold text-emerald-900 text-sm">S — Güclü Tərəflər (Strengths)</h3>
                    <span className="px-2.5 py-0.5 rounded-full bg-emerald-600 text-white text-xs font-bold">{swotData.S.length}</span>
                  </div>
                  {swotData.S.length ? (
                    <ul className="space-y-2 text-xs text-emerald-900 list-disc list-inside">
                      {swotData.S.map((item, i) => <li key={i}>{item}</li>)}
                    </ul>
                  ) : <p className="text-xs text-emerald-700">Bazada hələ güclü tərəf kimi qeydə alınacaq kifayət qədər nəticə yoxdur.</p>}
                </div>

                <div className="bg-rose-50/70 border border-rose-200 rounded-2xl p-5 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-extrabold text-rose-900 text-sm">W — Zəif Tərəflər (Weaknesses)</h3>
                    <span className="px-2.5 py-0.5 rounded-full bg-rose-600 text-white text-xs font-bold">{swotData.W.length}</span>
                  </div>
                  {swotData.W.length ? (
                    <ul className="space-y-2 text-xs text-rose-900 list-disc list-inside">
                      {swotData.W.map((item, i) => <li key={i}>{item}</li>)}
                    </ul>
                  ) : <p className="text-xs text-rose-700">Hazırda kritik zəif tərəf aşkarlanmayıb.</p>}
                </div>

                <div className="bg-blue-50/70 border border-blue-200 rounded-2xl p-5 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-extrabold text-[#172B4D] text-sm">O — İmkanlar (Opportunities)</h3>
                    <span className="px-2.5 py-0.5 rounded-full bg-[#3478DB] text-white text-xs font-bold">{swotData.O.length}</span>
                  </div>
                  {swotData.O.length ? (
                    <ul className="space-y-2 text-xs text-[#172B4D] list-disc list-inside">
                      {swotData.O.map((item, i) => <li key={i}>{item}</li>)}
                    </ul>
                  ) : <p className="text-xs text-slate-600">İnkişaf imkanları üçün yeni KSQ/BSQ və ya dərs müşahidəsi məlumatları gözlənilir.</p>}
                </div>

                <div className="bg-amber-50/70 border border-amber-200 rounded-2xl p-5 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-extrabold text-amber-900 text-sm">T — Təhdidlər və Risklər (Threats)</h3>
                    <span className="px-2.5 py-0.5 rounded-full bg-amber-600 text-white text-xs font-bold">{swotData.T.length}</span>
                  </div>
                  {swotData.T.length ? (
                    <ul className="space-y-2 text-xs text-amber-900 list-disc list-inside">
                      {swotData.T.map((item, i) => <li key={i}>{item}</li>)}
                    </ul>
                  ) : <p className="text-xs text-amber-800">Hazırda ciddi risk faktoru qeydə alınmayıb.</p>}
                </div>
              </div>
            </div>
          )}

          {/* UNIFIED CLASS MATRIX */}
          {tab === 'unified' && (
            <div className="space-y-4">
              {/* BSQ Tarixləri Aç (Direktor / Rəhbərlik) */}
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-3">
                <div>
                  <h3 className="text-sm font-bold text-[#172B4D]">BSQ Tarixlərini Aç və Sinifləri Təyin Et</h3>
                  <p className="text-xs text-slate-500">BSQ tarixlərini yalnız rəhbərlik (Direktor / Müavin / Admin) açır; seçilmiş siniflərin müəllimləri həmin BSQ-ni görəcək.</p>
                </div>
                <form onSubmit={handleDirectorAddBsq} className="space-y-3 bg-[#EAF2FF]/50 p-3.5 rounded-xl border border-[#3478DB]/20">
                  <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
                    <input required value={bsqForm.title} onChange={(e) => setBsqForm({ ...bsqForm, title: e.target.value })} placeholder="BSQ 1" className="border rounded-xl px-3 py-2 text-xs bg-white" />
                    <input required type="date" value={bsqForm.ksq_date} onChange={(e) => setBsqForm({ ...bsqForm, ksq_date: e.target.value })} className="border rounded-xl px-3 py-2 text-xs bg-white" />
                    <select value={bsqForm.semester} onChange={(e) => setBsqForm({ ...bsqForm, semester: e.target.value })} className="border rounded-xl px-3 py-2 text-xs bg-white">
                      <option value="1">1-ci yarımil</option>
                      <option value="2">2-ci yarımil</option>
                    </select>
                    <button type="submit" className="px-3 py-2 rounded-xl bg-[#3478DB] text-white text-xs font-bold">BSQ Aç</button>
                  </div>
                  <div>
                    <div className="text-[11px] font-semibold text-slate-600 mb-1.5">
                      Siniflər ({bsqForm.target_classes.length ? bsqForm.target_classes.join(', ') : 'Boş qalsa bütün siniflər'})
                    </div>
                    <div className="flex flex-wrap gap-1.5">
                      {allClasses.filter((c) => isBsqGradeAllowed(c)).map((c) => {
                        const sel = bsqForm.target_classes.includes(c);
                        return (
                          <button
                            key={c}
                            type="button"
                            onClick={() => setBsqForm((prev) => ({
                              ...prev,
                              target_classes: sel ? prev.target_classes.filter((x) => x !== c) : [...prev.target_classes, c],
                            }))}
                            className={`px-2.5 py-1 rounded-lg text-[11px] font-bold border transition ${sel ? 'bg-[#172B4D] text-white border-[#172B4D]' : 'bg-white text-slate-700 border-slate-200 hover:bg-blue-50'}`}
                          >
                            {c}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                </form>
                {periods.filter((p) => p.eval_type === 'BSQ').length > 0 && (
                  <div className="flex flex-wrap gap-2 pt-1">
                    {periods.filter((p) => p.eval_type === 'BSQ').map((p) => (
                      <div key={p.id} className="inline-flex items-center gap-2 px-3 py-1.5 rounded-xl bg-[#F4F7FB] border border-slate-200 text-xs">
                        <span className="font-bold text-[#172B4D]">{p.title} ({p.ksq_date})</span>
                        <span className="text-slate-500">{Array.isArray(p.target_classes) && p.target_classes.length ? `Siniflər: ${p.target_classes.join(', ')}` : 'Bütün siniflər'}</span>
                        <button type="button" onClick={() => handleDirectorDeletePeriod(p.id)} className="text-rose-600 font-bold hover:underline">Sil</button>
                      </div>
                    ))}
                  </div>
                )}
              </div>
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-lg font-bold text-[#172B4D]">KSQ və BSQ Nəticələrini İzlə</h2>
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

          {/* KSQ / BSQ TARİXLƏRİ */}
          {tab === 'ksq_dates' && (() => {
            const periodOwnerMap = {};
            const roleLabel = (r) => (r === 'administrator' ? 'Admin' : r === 'director' ? 'Direktor' : r === 'deputy' ? 'Müavin' : 'Müəllim');
            periods.forEach((k) => {
              let resolvedTeacherId = k.teacher_id || null;
              if (!resolvedTeacherId) {
                const subMatch = submissions.find((s) => s.ksq_period_id === k.id && s.teacher_id);
                if (subMatch) resolvedTeacherId = subMatch.teacher_id;
              }
              const tProf = resolvedTeacherId ? profiles.find((p) => p.id === resolvedTeacherId) : null;
              const cProf = k.created_by ? profiles.find((p) => p.id === k.created_by) : null;
              let ownerId = 'UNASSIGNED';
              let ownerName = 'Təyin edilməmiş';
              if (tProf) {
                ownerId = tProf.id;
                ownerName = tProf.full_name;
              } else if (cProf) {
                ownerId = `CREATOR_${cProf.id}`;
                ownerName = `${cProf.full_name} (${roleLabel(cProf.role)})`;
              }
              const rowTeacherName = tProf?.full_name || (cProf ? `${cProf.full_name} (${roleLabel(cProf.role)})` : 'Təyin edilməyib');
              if (!periodOwnerMap[ownerId]) periodOwnerMap[ownerId] = { id: ownerId, name: ownerName, items: [] };
              periodOwnerMap[ownerId].items.push({ ...k, _resolvedOwnerName: rowTeacherName });
            });
            const ownerList = Object.values(periodOwnerMap).sort((a, b) => a.name.localeCompare(b.name, 'az'));
            const activeOwner = ownerList.find((o) => o.id === selectedKsqOwnerId) || ownerList[0];
            const subjMap = {};
            (activeOwner?.items || []).forEach((k) => {
              const subj = k.subject || (k.eval_type === 'BSQ' ? 'Ümumi BSQ' : 'Digər');
              if (!subjMap[subj]) subjMap[subj] = [];
              subjMap[subj].push(k);
            });
            const subjGroups = Object.entries(subjMap).sort(([a], [b]) => a.localeCompare(b, 'az')).map(([subject, items]) => ({
              subject,
              items: [...items].sort((a, b) => (a.ksq_date || '').localeCompare(b.ksq_date || '')),
            }));

            return (
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 space-y-4 shadow-sm">
                <div>
                  <h2 className="text-base font-bold text-[#172B4D]">Mövcud KSQ və BSQ Tarixləri ({periods.length})</h2>
                  <p className="text-xs text-slate-500 mt-0.5">Soldan müəllim və ya Rəhbərlik (BSQ) seçin; sağda fənlər üzrə tarix cədvəli açılacaq.</p>
                </div>
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                  <div className="lg:col-span-4 border border-slate-200/80 rounded-2xl p-3 bg-[#F4F7FB]/40">
                    <div className="text-[11px] font-bold text-slate-400 uppercase px-2 pb-2">Müəllimlər ({ownerList.length})</div>
                    <div className="space-y-1.5 max-h-[480px] overflow-y-auto pr-1">
                      {ownerList.map((o) => {
                        const isSel = activeOwner?.id === o.id;
                        return (
                          <button
                            key={o.id}
                            type="button"
                            onClick={() => setSelectedKsqOwnerId(o.id)}
                            className={`w-full flex items-center justify-between gap-2 px-3 py-2.5 rounded-xl text-left text-xs font-semibold transition ${
                              isSel ? 'bg-indigo-600 text-white shadow-sm' : 'bg-white text-[#172B4D] border border-slate-200/60 hover:bg-[#EAF2FF]'
                            }`}
                          >
                            <span className="truncate">{o.name}</span>
                            <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold shrink-0 ${
                              isSel ? 'bg-white/20 text-white' : 'bg-slate-100 text-slate-700'
                            }`}>{o.items.length}</span>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                  <div className="lg:col-span-8 space-y-4">
                    {subjGroups.length ? subjGroups.map((g) => (
                      <div key={g.subject} className="border border-slate-200/80 rounded-2xl overflow-hidden shadow-sm">
                        <div className="px-4 py-3 bg-[#F4F7FB]/70 border-b border-slate-100 flex items-center justify-between">
                          <span className="font-bold text-sm text-[#172B4D]">{g.subject}</span>
                          <span className="px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200 text-[11px] font-bold">{g.items.length} tarix</span>
                        </div>
                        <table className="w-full text-left text-xs">
                          <thead>
                            <tr className="border-b text-[10px] text-slate-400 uppercase bg-white">
                              <th className="py-2 px-4">Summativ</th>
                              <th className="py-2 px-4">Sinif</th>
                              <th className="py-2 px-4">Müəllim / Qeyd edən</th>
                              <th className="py-2 px-4">Tarix</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y bg-white">
                            {g.items.map((k) => {
                              const clsLabel = k.class_name || (Array.isArray(k.target_classes) && k.target_classes.length ? k.target_classes.join(', ') : 'Ümumi');
                              return (
                                <tr key={k.id} className="hover:bg-[#F4F7FB]/50">
                                  <td className="py-2.5 px-4">
                                    <span className={`inline-block px-2 py-0.5 rounded text-[10px] font-bold mr-2 ${(k.eval_type || 'KSQ') === 'BSQ' ? 'bg-amber-100 text-amber-800' : 'bg-indigo-50 text-indigo-700'}`}>
                                      {k.eval_type || 'KSQ'}
                                    </span>
                                    <span className="font-bold text-[#172B4D]">{k.title}</span>
                                  </td>
                                  <td className="py-2.5 px-4 font-bold text-indigo-600">{clsLabel}</td>
                                  <td className="py-2.5 px-4 text-slate-700 font-medium">{k._resolvedOwnerName || activeOwner?.name || '—'}</td>
                                  <td className="py-2.5 px-4 font-mono text-slate-600">{k.ksq_date}</td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    )) : (
                      <div className="border border-slate-200/80 rounded-2xl p-10 text-center text-xs text-slate-400">Bu seçim üzrə KSQ və ya BSQ tarixi yoxdur.</div>
                    )}
                  </div>
                </div>
              </div>
            );
          })()}

          {/* SİNİF ÜZRƏ YAZILMIŞ KSQ-LƏR */}
          {tab === 'class_submissions' && (() => {
            const availSubjList = [...new Set(submissions.map((s) => s.subject).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'az'));
            const filteredSubs = submissions.filter((s) => subSubjectFilter === 'ALL' || s.subject === subSubjectFilter);
            const classMap = {};
            filteredSubs.forEach((s) => {
              const cls = s.class_name || 'Digər';
              if (!classMap[cls]) classMap[cls] = [];
              classMap[cls].push(s);
            });
            const classGroups = Object.entries(classMap).sort(([a], [b]) => a.localeCompare(b, 'az', { numeric: true })).map(([cls, items]) => ({ className: cls, items }));
            const activeClsGroup = classGroups.find((g) => g.className === selectedSubClass) || classGroups[0] || null;
            const subjMap = {};
            (activeClsGroup?.items || []).forEach((s) => {
              const key = s.subject || 'Digər';
              if (!subjMap[key]) subjMap[key] = { subject: key, teacherNames: new Set(), items: [] };
              if (s.profiles?.full_name) subjMap[key].teacherNames.add(s.profiles.full_name);
              subjMap[key].items.push(s);
            });
            const subjGroups = Object.values(subjMap)
              .map((sg) => ({
                subject: sg.subject,
                teacherName: Array.from(sg.teacherNames).join(' + ') || 'Müəllim',
                mergedItems: mergeSubgroupSubmissions(sg.items, scores),
              }))
              .sort((a, b) => a.subject.localeCompare(b.subject, 'az'));

            return (
              <div className="space-y-4">
                <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-base font-bold text-[#172B4D]">Sinif üzrə Yazılmış KSQ və BSQ-lər ({filteredSubs.length})</h2>
                    <p className="text-xs text-slate-500 mt-0.5">Soldan sinif seçin; sağda fənlər üzrə yazılmış KSQ/BSQ cədvəli açılacaq.</p>
                  </div>
                  <select value={subSubjectFilter} onChange={(e) => setSubSubjectFilter(e.target.value)} className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white font-semibold">
                    <option value="ALL">Bütün fənlər ({availSubjList.length})</option>
                    {availSubjList.map((subj) => <option key={subj} value={subj}>{subj}</option>)}
                  </select>
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                  <div className="lg:col-span-3 bg-white rounded-2xl border border-slate-200/80 p-3 shadow-sm">
                    <div className="text-[11px] font-bold text-slate-400 uppercase px-2 pb-2">Siniflər ({classGroups.length})</div>
                    <div className="space-y-1.5 max-h-[500px] overflow-y-auto pr-1">
                      {classGroups.length ? classGroups.map((g) => {
                        const isSel = activeClsGroup?.className === g.className;
                        return (
                          <button
                            key={g.className}
                            type="button"
                            onClick={() => setSelectedSubClass(g.className)}
                            className={`w-full flex items-center justify-between gap-2 px-3 py-2.5 rounded-xl text-left text-xs font-semibold transition ${
                              isSel ? 'bg-indigo-600 text-white shadow-sm' : 'bg-[#F4F7FB]/70 text-[#172B4D] hover:bg-[#EAF2FF]'
                            }`}
                          >
                            <span className="truncate">{g.className} sinfi</span>
                            <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold shrink-0 ${isSel ? 'bg-white/20 text-white' : 'bg-white text-slate-700 border border-slate-200'}`}>{g.items.length}</span>
                          </button>
                        );
                      }) : <div className="py-8 text-center text-xs text-slate-400">Yazılmış KSQ/BSQ tapılmadı.</div>}
                    </div>
                  </div>
                  <div className="lg:col-span-9 space-y-4">
                    {subjGroups.length ? subjGroups.map((sg) => (
                      <div key={sg.subject} className="bg-white rounded-2xl border border-slate-200/80 overflow-hidden shadow-sm">
                        <div className="px-4 py-3 bg-[#F4F7FB]/60 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2">
                            <span className="px-2 py-0.5 rounded-lg bg-indigo-600 text-white text-[11px] font-bold">{activeClsGroup.className}</span>
                            <span className="font-bold text-sm text-[#172B4D]">{sg.subject}</span>
                            <span className="text-xs text-slate-500">• {sg.teacherName}</span>
                          </div>
                          <span className="px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200 text-[11px] font-bold">{sg.mergedItems.length} summativ</span>
                        </div>
                        <div className="overflow-x-auto">
                          <table className="w-full text-left text-xs">
                            <thead>
                              <tr className="border-b text-[10px] text-slate-400 uppercase bg-white">
                                <th className="py-2.5 px-4">Summativ</th>
                                <th className="py-2.5 px-3">Tarix</th>
                                <th className="py-2.5 px-3 text-center">Şagird</th>
                                <th className="py-2.5 px-3 text-center">Orta Bal</th>
                                <th className="py-2.5 px-3 text-center">Status</th>
                                <th className="py-2.5 px-4 text-right">Əməliyyat</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y">
                              {sg.mergedItems.map((sub) => {
                                const subScores = sub._mergedScores || [];
                                const graded = subScores.filter((sc) => !sc.is_absent && sc.score !== null && sc.score !== undefined);
                                const avg = graded.length ? (graded.reduce((acc, cur) => acc + Number(cur.score), 0) / graded.length).toFixed(1) : '—';
                                const isSubLocked = sub._groupSubs.every((gs) => gs.confirmed_at && Date.now() > (gs.unlocked_until ? new Date(gs.unlocked_until).getTime() : 0));
                                const evalType = sub.ksq_periods?.eval_type || 'KSQ';
                                return (
                                  <tr key={sub._mergedSubIds.join('_')} className="hover:bg-[#F4F7FB]/50">
                                    <td className="py-2.5 px-4">
                                      <span className={`inline-block px-2 py-0.5 rounded text-[10px] font-bold mr-2 ${evalType === 'BSQ' ? 'bg-amber-100 text-amber-800' : 'bg-indigo-50 text-indigo-700'}`}>{evalType}</span>
                                      <span className="font-bold text-[#172B4D]">{sub.ksq_periods?.title || 'KSQ'}</span>
                                      {sub._isMerged ? (
                                        <span className="ml-2 inline-block px-2 py-0.5 rounded-full bg-emerald-100 text-[#159B75] text-[10px] font-bold">
                                          Birləşdirilib ({sub._groupCount} qrup)
                                        </span>
                                      ) : sub._isSplit ? (
                                        <span className="ml-2 inline-block px-2 py-0.5 rounded-full bg-amber-50 text-amber-700 border border-amber-200 text-[10px] font-bold">
                                          {sub._confirmedCount}/{Math.max(2, sub._groupCount)} qrup təsdiqləyib
                                        </span>
                                      ) : null}
                                    </td>
                                    <td className="py-2.5 px-3 font-mono text-slate-600">{sub._displayDate || '—'}</td>
                                    <td className="py-2.5 px-3 text-center font-bold text-[#172B4D]">{subScores.length}</td>
                                    <td className="py-2.5 px-3 text-center font-bold text-indigo-600">{avg}</td>
                                    <td className="py-2.5 px-3 text-center">
                                      {isSubLocked
                                        ? <span className="px-2.5 py-0.5 rounded-full bg-rose-100 text-rose-700 text-[10px] font-bold">Kilidli</span>
                                        : <span className="px-2.5 py-0.5 rounded-full bg-emerald-100 text-[#159B75] text-[10px] font-bold">Açıq</span>}
                                    </td>
                                    <td className="py-2.5 px-4 text-right">
                                      <button
                                        type="button"
                                        onClick={() => setViewSubModal({ sub, subScores })}
                                        className="px-3 py-1 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-[11px] font-bold border border-indigo-200 transition"
                                      >
                                        Bax
                                      </button>
                                    </td>
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )) : <div className="bg-white rounded-2xl border border-slate-200/80 p-10 text-center text-xs text-slate-400">Bu sinif üzrə yazılmış KSQ/BSQ tapılmadı.</div>}
                  </div>
                </div>
              </div>
            );
          })()}

          {viewSubModal && (
            <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
              <div className="bg-white rounded-2xl max-w-2xl w-full max-h-[85vh] flex flex-col shadow-2xl overflow-hidden">
                <div className="px-5 py-4 border-b border-slate-100 flex items-center justify-between bg-[#F4F7FB]">
                  <div>
                    <h3 className="font-bold text-[#172B4D] text-sm">
                      {viewSubModal.sub.class_name} sinfi • {viewSubModal.sub.subject} — {viewSubModal.sub.ksq_periods?.title || 'KSQ'}
                    </h3>
                    <p className="text-xs text-slate-500">{viewSubModal.sub.profiles?.full_name || 'Müəllim'} • {viewSubModal.sub.ksq_periods?.ksq_date || ''}</p>
                  </div>
                  <button onClick={() => setViewSubModal(null)} className="px-3 py-1.5 rounded-lg bg-white border text-xs font-bold">Bağla</button>
                </div>
                <div className="p-4 overflow-y-auto">
                  <table className="w-full text-left text-xs">
                    <thead>
                      <tr className="border-b text-[11px] text-slate-500 uppercase">
                        <th className="py-2 px-3">№</th>
                        <th className="py-2 px-3">Şagird</th>
                        <th className="py-2 px-3 text-center">Bal</th>
                        <th className="py-2 px-3 text-center">Qiymət</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y">
                      {viewSubModal.subScores.length ? viewSubModal.subScores.map((sc, i) => (
                        <tr key={i} className="hover:bg-[#F4F7FB]/50">
                          <td className="py-2 px-3 text-slate-400">{i + 1}</td>
                          <td className="py-2 px-3 font-semibold text-[#172B4D]">{sc.students?.full_name || 'Şagird'}</td>
                          <td className="py-2 px-3 text-center font-bold">{sc.is_absent ? 'İ.E' : (sc.score ?? '—')}</td>
                          <td className="py-2 px-3 text-center font-bold text-[#3478DB]">{sc.is_absent ? 'Qaib' : (sc.grade || '—')}</td>
                        </tr>
                      )) : <tr><td colSpan="4" className="py-8 text-center text-slate-400">Bal daxil edilməyib.</td></tr>}
                    </tbody>
                  </table>
                </div>
              </div>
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
                          <p className="text-xs text-slate-500">{selectedStudent.class_name} sinfi • UTİS: {selectedStudent.utis_code} • Qiymətləndirmə sayı: {devMap.totalAssessments}</p>
                        </div>
                        <div className="flex flex-wrap items-center gap-2">
                          {devMap.riskLevel === 'high' && (
                            <span className="px-3 py-1 rounded-full bg-rose-100 text-rose-700 text-xs font-bold">Yüksək dəstək prioriteti</span>
                          )}
                          {devMap.riskLevel === 'medium' && (
                            <span className="px-3 py-1 rounded-full bg-amber-100 text-amber-800 text-xs font-bold">Nəzarət və dəstək tövsiyə olunur</span>
                          )}
                          {devMap.riskLevel === 'low' && (
                            <span className="px-3 py-1 rounded-full bg-emerald-100 text-[#159B75] text-xs font-bold">Sabit / Yaxşı inkişaf</span>
                          )}
                        </div>
                      </div>

                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 text-xs">
                        <div className="p-3 rounded-xl bg-[#F4F7FB] border border-slate-200/80">
                          <p className="text-[11px] text-slate-500 font-semibold">Ümumi Orta</p>
                          <p className="text-lg font-extrabold text-[#172B4D] mt-0.5">{devMap.overallAvg ?? '—'} <span className="text-xs font-bold text-[#3478DB]">{devMap.overallGrade ? `(${devMap.overallGrade})` : ''}</span></p>
                        </div>
                        <div className="p-3 rounded-xl bg-[#EAF2FF]/60 border border-[#3478DB]/20">
                          <p className="text-[11px] text-slate-600 font-semibold">KSQ / BSQ Orta</p>
                          <p className="text-sm font-extrabold text-[#172B4D] mt-1">{devMap.ksqOverallAvg ?? '—'} / {devMap.bsqOverallAvg ?? '—'}</p>
                        </div>
                        <div className="p-3 rounded-xl bg-[#159B75]/10 border border-[#159B75]/20">
                          <p className="text-[11px] text-[#159B75] font-semibold">Güclü Fənlər</p>
                          <p className="text-sm font-extrabold text-[#159B75] mt-1">{devMap.strongSubjects.length} fənn</p>
                        </div>
                        <div className="p-3 rounded-xl bg-rose-50 border border-rose-200">
                          <p className="text-[11px] text-rose-700 font-semibold">Qaib Sayı</p>
                          <p className="text-lg font-extrabold text-rose-700 mt-0.5">{devMap.absentTotal ?? 0}</p>
                        </div>
                      </div>

                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                        <div className="p-3 rounded-xl bg-[#159B75]/10 border border-[#159B75]/20">
                          <p className="font-bold text-[#159B75]">Güclü fənlər (≥{rules.priority_green_avg})</p>
                          <p className="mt-1 text-slate-700">{devMap.strongSubjects.length ? devMap.strongSubjects.map((x) => `${x.subject} (${x.avg})`).join(', ') : 'Hələ müəyyən edilməyib'}</p>
                        </div>
                        <div className="p-3 rounded-xl bg-amber-50 border border-amber-200">
                          <p className="font-bold text-amber-800">Dəstək tələb edən fənlər (&lt;{rules.priority_red_avg})</p>
                          <p className="mt-1 text-slate-700">{devMap.needsSupportSubjects.length ? devMap.needsSupportSubjects.map((x) => `${x.subject} (${x.avg})`).join(', ') : 'Yoxdur'}</p>
                        </div>
                      </div>

                      {devMap.topRecommendations?.length > 0 && (
                        <div className="p-3.5 rounded-xl bg-[#EAF2FF]/60 border border-[#3478DB]/25 space-y-1.5 text-xs">
                          <p className="font-bold text-[#172B4D] flex items-center gap-1.5"><Target className="w-3.5 h-3.5 text-[#3478DB]" /> Fərdi İnkişaf Tövsiyələri</p>
                          <ul className="list-disc pl-4 space-y-1 text-slate-700">
                            {devMap.topRecommendations.map((rec, idx) => <li key={idx}>{rec}</li>)}
                          </ul>
                        </div>
                      )}

                      <div className="overflow-x-auto"><table className="w-full text-left text-xs">
                        <thead>
                          <tr className="bg-[#F4F7FB] border-b uppercase text-slate-600">
                            <th className="py-2 px-3">Fənn &amp; Gedişat</th>
                            <th className="py-2 px-3 text-center">KSQ / BSQ</th>
                            <th className="py-2 px-3 text-center">Siniflə Fərq</th>
                            <th className="py-2 px-3 text-center">I / II Yarımil</th>
                            <th className="py-2 px-3 text-center">İllik</th>
                            <th className="py-2 px-3 text-center">Dinamika</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y">
                          {devMap.subjectRows.length ? devMap.subjectRows.map((r) => (
                            <tr key={r.subject} className="align-top hover:bg-[#F4F7FB]/50">
                              <td className="py-2.5 px-3">
                                <div className="font-bold text-[#172B4D]">{r.subject} <span className="text-[11px] font-semibold text-[#3478DB]">({r.avg ?? '—'} bal)</span></div>
                                <div className="flex flex-wrap gap-1 mt-1">
                                  {r.timeline.map((t, idx) => (
                                    <span key={idx} className={`px-1.5 py-0.5 rounded text-[10px] font-semibold ${t.evalType === 'BSQ' ? 'bg-purple-100 text-purple-800' : 'bg-slate-100 text-slate-700'}`}>
                                      {t.title}: {t.score}
                                    </span>
                                  ))}
                                  {r.absentCount > 0 && (
                                    <span className="px-1.5 py-0.5 rounded text-[10px] font-semibold bg-rose-100 text-rose-700">Qaib: {r.absentCount}</span>
                                  )}
                                </div>
                                <p className="text-[11px] text-slate-500 mt-1">{r.recommendation}</p>
                              </td>
                              <td className="py-2.5 px-3 text-center font-semibold">{r.ksqAvg ?? '—'} / {r.bsqAvg ?? '—'}</td>
                              <td className="py-2.5 px-3 text-center">
                                {r.diffFromClass !== null ? (
                                  <span className={`px-2 py-0.5 rounded-full font-bold ${r.diffFromClass >= 0 ? 'bg-emerald-50 text-[#159B75]' : 'bg-rose-50 text-rose-700'}`}>
                                    {r.diffFromClass >= 0 ? `+${r.diffFromClass}` : r.diffFromClass}
                                  </span>
                                ) : '—'}
                              </td>
                              <td className="py-2.5 px-3 text-center font-semibold">
                                <div>I: {r.sem1?.semScore ?? '—'} {r.sem1?.semGrade ? `(${r.sem1.semGrade})` : ''}</div>
                                <div>II: {r.sem2?.semScore ?? '—'} {r.sem2?.semGrade ? `(${r.sem2.semGrade})` : ''}</div>
                              </td>
                              <td className="py-2.5 px-3 text-center font-bold text-[#172B4D]">
                                {r.annualScore !== null ? `${r.annualScore} (${r.annualGrade})` : `${r.sem.semScore ?? '—'} (${r.sem.semGrade ?? '—'})`}
                              </td>
                              <td className="py-2.5 px-3 text-center font-bold">
                                {r.delta !== null ? (
                                  <span className={r.delta >= 0 ? 'text-[#159B75]' : 'text-rose-600'}>
                                    {r.delta >= 0 ? `+${r.delta}` : r.delta}
                                  </span>
                                ) : '—'}
                              </td>
                            </tr>
                          )) : <tr><td colSpan="6" className="py-6 text-center text-slate-400">Bu şagird üçün hələ qiymət yoxdur.</td></tr>}
                        </tbody>
                      </table></div>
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

          {/* OBSERVATIONS (DİREKTOR VƏ MÜAVİNLƏRİN 11-MEYARLI DƏRS DİNLƏMƏSİ) */}
          {tab === 'observations' && (() => {
            const teacherProfiles = profiles.filter((p) => p.role === 'teacher');
            const filteredObs = observations.filter((o) => {
              if (obsFilter === 'mine') return o.observer_id === profile?.id;
              if (obsFilter === 'deputy') return o.observer?.role === 'deputy';
              return true;
            });
            return (
              <div className="space-y-6">
                <form onSubmit={saveDirectorObservation} className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-5">
                  <div className="flex flex-wrap items-center justify-between gap-2 border-b pb-4">
                    <div>
                      <span className="text-[11px] font-bold uppercase tracking-wider text-[#3478DB]">Direktor Dərsdinləməsi</span>
                      <h2 className="text-lg font-extrabold text-[#172B4D]">RUBRİK – MÜŞAHİDƏ FORMASI (11 Meyar)</h2>
                    </div>
                    <span className="px-3 py-1 rounded-full bg-[#EAF2FF] text-[#3478DB] text-xs font-bold">Meyar əsaslı müşahidə</span>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                    <select value={obsForm.teacher_id} onChange={(e) => setObsForm({ ...obsForm, teacher_id: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs bg-white">
                      <option value="">Müəllim seçin...</option>
                      {teacherProfiles.map((t) => <option key={t.id} value={t.id}>{t.full_name}</option>)}
                    </select>
                    <select value={obsForm.class_name} onChange={(e) => setObsForm({ ...obsForm, class_name: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs bg-white">
                      <option value="">Sinif seçin...</option>
                      {allClasses.map((c) => <option key={c} value={c}>{c}</option>)}
                    </select>
                    <input type="text" placeholder="Fənn (məs: Riyaziyyat)" value={obsForm.subject} onChange={(e) => setObsForm({ ...obsForm, subject: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                    <input type="date" value={obsForm.observation_date} onChange={(e) => setObsForm({ ...obsForm, observation_date: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
                    <input type="text" placeholder="Dərsin mövzusu" value={obsForm.lesson_topic} onChange={(e) => setObsForm({ ...obsForm, lesson_topic: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                    <input type="text" placeholder="Təlim nəticəsi" value={obsForm.learning_outcome} onChange={(e) => setObsForm({ ...obsForm, learning_outcome: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                    <input type="text" placeholder="Şagirdlərə təqdim edilən meyarlar" value={obsForm.presented_criteria} onChange={(e) => setObsForm({ ...obsForm, presented_criteria: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  </div>

                  <div className="overflow-x-auto border border-slate-200 rounded-2xl">
                    <table className="w-full text-xs text-left">
                      <thead className="bg-[#F4F7FB] text-slate-700 font-bold border-b">
                        <tr>
                          <th className="p-3 min-w-[200px]">№ / Meyar</th>
                          <th className="p-3 text-center min-w-[130px]">Seçim (1–4)</th>
                          <th className="p-3 min-w-[200px]">Müşahidə qeydi / Konkret nümunə</th>
                          <th className="p-3 min-w-[180px]">Güclü tərəf / İnkişaf istiqaməti</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y">
                        {obsForm.rubric_items.map((item, idx) => (
                          <tr key={item.id} className="align-top">
                            <td className="p-3">
                              <div className="font-bold text-[#172B4D]">{item.id}. {item.title}</div>
                              <div className="text-[11px] text-slate-400 mt-0.5">{RUBRIK_CRITERIA[idx]?.hint}</div>
                            </td>
                            <td className="p-3">
                              <div className="flex items-center justify-center gap-1">
                                {[1, 2, 3, 4].map((lv) => (
                                  <button
                                    key={lv}
                                    type="button"
                                    onClick={() => {
                                      const next = [...obsForm.rubric_items];
                                      next[idx] = { ...next[idx], level: lv };
                                      setObsForm({ ...obsForm, rubric_items: next });
                                    }}
                                    className={`w-7 h-7 rounded-lg font-bold text-xs ${item.level === lv ? 'bg-[#3478DB] text-white' : 'bg-slate-100 text-slate-600'}`}
                                  >
                                    {lv}
                                  </button>
                                ))}
                              </div>
                            </td>
                            <td className="p-3">
                              <textarea rows={2} placeholder="Konkret müşahidə faktı..." value={item.note} onChange={(e) => {
                                const next = [...obsForm.rubric_items];
                                next[idx] = { ...next[idx], note: e.target.value };
                                setObsForm({ ...obsForm, rubric_items: next });
                              }} className="w-full px-2.5 py-1.5 rounded-lg border border-slate-200 text-xs" />
                            </td>
                            <td className="p-3">
                              <textarea rows={2} placeholder="İnkişaf istiqaməti..." value={item.direction} onChange={(e) => {
                                const next = [...obsForm.rubric_items];
                                next[idx] = { ...next[idx], direction: e.target.value };
                                setObsForm({ ...obsForm, rubric_items: next });
                              }} className="w-full px-2.5 py-1.5 rounded-lg border border-slate-200 text-xs" />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                    <textarea rows={2} placeholder="Ümumi güclü tərəflər" value={obsForm.strengths} onChange={(e) => setObsForm({ ...obsForm, strengths: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                    <textarea rows={2} placeholder="İnkişaf ehtiyacları" value={obsForm.needs} onChange={(e) => setObsForm({ ...obsForm, needs: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                    <textarea rows={2} placeholder="Növbəti müşahidə üçün diqqət nöqtəsi / tövsiyələr" value={obsForm.recommendations} onChange={(e) => setObsForm({ ...obsForm, recommendations: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                    <div className="space-y-2">
                      <textarea rows={1} placeholder="Müəllimlə müzakirə qeydi" value={obsForm.discussion_note} onChange={(e) => setObsForm({ ...obsForm, discussion_note: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                      <div className="flex items-center gap-2">
                        <span className="text-xs font-semibold text-slate-500">Növbəti müşahidə:</span>
                        <input type="date" value={obsForm.follow_up_date} onChange={(e) => setObsForm({ ...obsForm, follow_up_date: e.target.value })} className="flex-1 px-3 py-1.5 rounded-xl border border-slate-200 text-xs" />
                      </div>
                    </div>
                  </div>
                  <div className="flex justify-end">
                    <button type="submit" className="px-6 py-2.5 rounded-xl bg-[#159B75] text-white text-xs font-bold hover:opacity-90">
                      Direktor Müşahidəsini Yadda Saxla
                    </button>
                  </div>
                </form>

                <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <h2 className="font-bold text-[#172B4D]">Məktəb Üzrə Dərs Müşahidələri ({filteredObs.length})</h2>
                    <div className="flex flex-wrap items-center gap-1.5 text-xs">
                      {filteredObs.length > 0 && (
                        <>
                          <button type="button" onClick={() => printCleanHtml(buildObservationsSummaryHtml(filteredObs, school?.name))} className="px-2.5 py-1.5 rounded-xl bg-[#172B4D] text-white font-semibold inline-flex items-center gap-1">
                            <Printer className="w-3.5 h-3.5" /> Hamısını Çap et
                          </button>
                          <button type="button" onClick={() => downloadWordHtml(buildObservationsSummaryHtml(filteredObs, school?.name), 'Ders_Musahideleri_Umumi.doc')} className="px-2.5 py-1.5 rounded-xl bg-[#159B75] text-white font-semibold">
                            Word
                          </button>
                          <button type="button" onClick={() => downloadPdfFromHtml(buildObservationsSummaryHtml(filteredObs, school?.name), 'Ders_Musahideleri_Umumi.pdf', true)} className="px-2.5 py-1.5 rounded-xl bg-rose-600 text-white font-semibold">
                            PDF
                          </button>
                        </>
                      )}
                      <button onClick={() => setObsFilter('all')} className={`px-3 py-1.5 rounded-xl font-semibold ${obsFilter === 'all' ? 'bg-[#3478DB] text-white' : 'bg-[#F4F7FB] text-slate-600'}`}>Hamısı ({observations.length})</button>
                      <button onClick={() => setObsFilter('mine')} className={`px-3 py-1.5 rounded-xl font-semibold ${obsFilter === 'mine' ? 'bg-[#3478DB] text-white' : 'bg-[#F4F7FB] text-slate-600'}`}>Öz müşahidələrim</button>
                      <button onClick={() => setObsFilter('deputy')} className={`px-3 py-1.5 rounded-xl font-semibold ${obsFilter === 'deputy' ? 'bg-[#3478DB] text-white' : 'bg-[#F4F7FB] text-slate-600'}`}>Müavinlərin müşahidələri</button>
                    </div>
                  </div>

                  <div className="space-y-3">
                    {filteredObs.length ? filteredObs.map((o) => {
                      const cs = o.criteria_scores || {};
                      const roleBadge = o.observer?.role === 'deputy' ? 'Müavin' : o.observer?.role === 'director' ? 'Direktor' : 'Rəhbər';
                      return (
                        <div key={o.id} className="p-4 rounded-xl border bg-[#F4F7FB]/50 space-y-2 text-xs">
                          <div className="flex flex-wrap justify-between items-center gap-2">
                            <div>
                              <span className="font-bold text-sm text-[#172B4D]">{o.teacher?.full_name} — {o.class_name} ({o.subject})</span>
                              <div className="text-slate-500 mt-0.5">
                                Müşahidəçi: <strong>{o.observer?.full_name || '—'}</strong> ({roleBadge}) • {o.observation_date}
                                {o.lesson_topic ? ` • Mövzu: ${o.lesson_topic}` : ''}
                              </div>
                            </div>
                            <div className="flex items-center gap-2">
                              {Array.isArray(cs.criteria) && (
                                <button onClick={() => setSelectedObs(selectedObs?.id === o.id ? null : o)} className="px-3 py-1.5 rounded-lg bg-[#EAF2FF] text-[#3478DB] font-semibold">
                                  {selectedObs?.id === o.id ? 'Bağla' : 'Rubrikə Bax'}
                                </button>
                              )}
                              <button onClick={() => printObservationLandscape(o)} className="px-3 py-1.5 rounded-lg bg-[#172B4D] text-white font-semibold inline-flex items-center gap-1">
                                <Printer className="w-3 h-3" /> Çap et
                              </button>
                              <button onClick={() => exportObservationWord(o)} className="px-3 py-1.5 rounded-lg bg-[#159B75] text-white font-semibold">
                                Word
                              </button>
                              <button onClick={() => exportObservationPdf(o)} className="px-3 py-1.5 rounded-lg bg-rose-600 text-white font-semibold">
                                PDF
                              </button>
                            </div>
                          </div>
                          {selectedObs?.id === o.id && Array.isArray(cs.criteria) && (
                            <div className="grid md:grid-cols-2 gap-2 pt-2 border-t border-slate-200">
                              {cs.criteria.map((c) => (
                                <div key={c.id} className="p-2.5 rounded-xl bg-white border border-slate-200">
                                  <div className="font-bold text-[#172B4D]">{c.id}. {c.title} — <span className="text-[#3478DB]">Seçim: {c.level}</span></div>
                                  {c.note && <div className="text-slate-600 mt-0.5">{c.note}</div>}
                                  {c.direction && <div className="text-emerald-700 mt-0.5">{c.direction}</div>}
                                </div>
                              ))}
                            </div>
                          )}
                          <p><strong>Güclü tərəflər:</strong> {o.strengths || '—'}</p>
                          <p><strong>İnkişaf ehtiyacları:</strong> {o.needs || '—'}</p>
                          <p><strong>Tövsiyələr:</strong> {o.recommendations || '—'}</p>
                        </div>
                      );
                    }) : <p className="text-sm text-slate-400">Seçilmiş filtr üzrə dərs müşahidəsi yoxdur.</p>}
                  </div>
                </div>
              </div>
            );
          })()}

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
                  <button onClick={() => printCleanHtml(buildDocumentTableHtml({
      title: 'Məktəb Üzrə Hesabat',
      subtitle: school?.name || 'Quba 4 №-li məktəb-lisey',
      schoolName: school?.name,
      headers: ['Sinif', 'Şagird Sayı', 'Orta Bal', 'Keyfiyyət %', 'Müvəffəqiyyət %', 'Status'],
      rows: classPriorities.map((c) => [c.className, c.studentCount, c.avg ?? '—', `${c.quality ?? 0}%`, `${c.quantity ?? 0}%`, c.statusLabel || c.status]),
    }))} className="px-4 py-2 rounded-xl border text-xs font-bold flex items-center gap-1.5">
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
