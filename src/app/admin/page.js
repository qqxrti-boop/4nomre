'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase, formatDuration } from '../../lib/supabase';
import {
  ShieldCheck, LogOut, LockKeyhole, CalendarDays, Users,
  UploadCloud, Download, Building2, History, Settings, MessageSquare,
  BarChart3, ArrowLeft, Pencil, Trash2, Eye, EyeOff, CheckCircle2, Printer,
  Layers, Plus, ExternalLink, Share2, X, GraduationCap, Award, Menu
} from 'lucide-react';

export default function DedicatedAdminPanel() {
  const router = useRouter();
  const [profile, setProfile] = useState(null);
  const [tab, setTab] = useState('stats'); // stats | quality | locks | messages | classes | ksq | audit | users | services | schools | settings
  const [sidebarOpen, setSidebarOpen] = useState(false);

  const [schools, setSchools] = useState([]);
  const [selectedSchoolId, setSelectedSchoolId] = useState('');
  const [submissions, setSubmissions] = useState([]);
  const [students, setStudents] = useState([]);
  const [ksqPeriods, setKsqPeriods] = useState([]);
  const [subjects, setSubjects] = useState([]);
  const [profiles, setProfiles] = useState([]);
  const [allScores, setAllScores] = useState([]);
  const [auditLogs, setAuditLogs] = useState([]);
  const [messages, setMessages] = useState([]);
  const [servicesList, setServicesList] = useState([]);
  const [schoolClasses, setSchoolClasses] = useState([]);

  const [replyMap, setReplyMap] = useState({});
  const [newSubjectName, setNewSubjectName] = useState('');
  const [bsqTitle, setBsqTitle] = useState('');
  const [bsqDate, setBsqDate] = useState('');
  const [bsqSem, setBsqSem] = useState('1');
  const [unlockHours, setUnlockHours] = useState({});

  // Quality & Quantity filters
  const [qSchool, setQSchool] = useState('');
  const [qClass, setQClass] = useState('ALL');
  const [qSubject, setQSubject] = useState('ALL');

  // Services form
  const [svcTitle, setSvcTitle] = useState('');
  const [svcDesc, setSvcDesc] = useState('');
  const [svcUrl, setSvcUrl] = useState('');
  const [svcVisibility, setSvcVisibility] = useState('all');

  // Class & Student CRUD
  const [clsGrade, setClsGrade] = useState('5');
  const [clsIndex, setClsIndex] = useState('a');
  const [clsEditId, setClsEditId] = useState(null);

  const [studFormId, setStudFormId] = useState(null);
  const [studUtis, setStudUtis] = useState('');
  const [studName, setStudName] = useState('');
  const [studClass, setStudClass] = useState('5a');
  const [studSection, setStudSection] = useState('Azərbaycan');
  const [studClassFilter, setStudClassFilter] = useState('');

  // Class Results Modal
  const [resClass, setResClass] = useState('5a');
  const [resSubject, setResSubject] = useState('ALL');
  const [resKsqId, setResKsqId] = useState('ALL');
  const [showResultsModal, setShowResultsModal] = useState(false);

  // School CRUD
  const [schoolFormId, setSchoolFormId] = useState(null);
  const [schoolName, setSchoolName] = useState('');
  const [schoolCode, setSchoolCode] = useState('');

  const [siteSettings, setSiteSettings] = useState({
    hero_badge: 'Quba Məktəbləri Qiymətləndirmə Platforması',
    hero_title_1: 'Şəffaf Qiymətləndirmə,',
    hero_title_2: 'Güclü Gələcək!',
    hero_subtitle: '2–11-ci siniflər üzrə KSQ və BSQ ballarının elektron daxil edilməsi, avtomatik yarımillik hesablama və UTİS inteqrasiyası tək mərkəzdə.',
    card1_title: 'UTİS Excel',
    card2_title: 'KSQ & BSQ',
    card3_title: '24 Saat Nəzarət',
    menu_stats: 'Statistika',
    menu_my_info: 'Məlumatlarım',
    menu_ksq: 'KSQ / BSQ Daxil et',
    menu_services: 'Xidmətlər',
    menu_admin: 'Admin Panel',
  });

  const [statusMsg, setStatusMsg] = useState('');
  const [nowMs, setNowMs] = useState(Date.now());

  useEffect(() => {
    initAdmin();
    const t = setInterval(() => setNowMs(Date.now()), 1000);
    return () => clearInterval(t);
  }, []);

  async function initAdmin() {
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return router.push('/');
    const { data: prof } = await supabase.from('profiles').select('*').eq('id', user.id).maybeSingle();
    if (!prof || !['administrator', 'director', 'deputy'].includes(prof.role)) {
      return router.push('/dashboard');
    }
    setProfile(prof);
    if (prof.role !== 'administrator' && prof.school_id) {
      setSelectedSchoolId(prof.school_id);
      setQSchool(prof.school_id);
    }
    await refreshAll();
  }

  async function refreshAll() {
    const [
      { data: schData },
      { data: subData },
      { data: studData },
      { data: ksqData },
      { data: subjData },
      { data: profData },
      { data: scData },
      { data: logData },
      { data: msgData },
      { data: setRow },
      { data: svcData },
      { data: scClsData },
    ] = await Promise.all([
      supabase.from('schools').select('*').order('name'),
      supabase.from('ksq_submissions').select('*, profiles(full_name), ksq_periods(title, ksq_date, eval_type), schools(name)').order('confirmed_at', { ascending: false }),
      supabase.from('students').select('*, schools(name)').order('class_name').order('full_name'),
      supabase.from('ksq_periods').select('*, schools(name)').order('ksq_date'),
      supabase.from('subjects').select('*').order('name'),
      supabase.from('profiles').select('*, schools(name)').order('full_name'),
      supabase.from('ksq_scores').select('score, grade, is_absent, student_id, students(full_name, utis_code, class_name, school_id), ksq_submissions(subject, class_name, school_id, ksq_period_id, ksq_periods(title, eval_type))'),
      supabase.from('score_audit_logs').select('*, profiles(full_name), students(full_name, class_name)').order('created_at', { ascending: false }).limit(50),
      supabase.from('support_messages').select('*, profiles(full_name, phone), schools(name)').order('created_at', { ascending: false }),
      supabase.from('site_settings').select('*').eq('id', 1).maybeSingle(),
      supabase.from('services').select('*').order('created_at', { ascending: false }),
      supabase.from('school_classes').select('*, schools(name)').order('grade_level').order('section_index'),
    ]);

    setSchools(schData || []);
    setSubmissions(subData || []);
    setStudents(studData || []);
    setKsqPeriods(ksqData || []);
    setSubjects(subjData || []);
    setProfiles(profData || []);
    setAllScores(scData || []);
    setAuditLogs(logData || []);
    setMessages(msgData || []);
    if (setRow) setSiteSettings((p) => ({ ...p, ...setRow }));
    setServicesList(svcData || []);
    setSchoolClasses(scClsData || []);
  }

  const isSuper = profile?.role === 'administrator';
  const singleSchoolId = schools[0]?.id || profile?.school_id || null;
  const filterBySchool = (arr) => arr;
  const targetSchoolForCreate = singleSchoolId;

  // Global stats (for Statistika tab)
  const visibleStudents = filterBySchool(students);
  const visibleSubmissions = filterBySchool(submissions);
  const visibleProfiles = filterBySchool(profiles);
  const visibleMessages = filterBySchool(messages);
  const openMsgCount = visibleMessages.filter((m) => m.status === 'open').length;

  const visibleScores = allScores;

  const gradedScores = visibleScores.filter((s) => !s.is_absent && s.grade);
  const gCounts = { 2: 0, 3: 0, 4: 0, 5: 0 };
  let sumVal = 0;
  const classAvgMap = {};
  gradedScores.forEach((s) => {
    gCounts[s.grade]++;
    sumVal += Number(s.score);
    const c = s.ksq_submissions?.class_name || s.students?.class_name || 'Digər';
    if (!classAvgMap[c]) classAvgMap[c] = { sum: 0, count: 0 };
    classAvgMap[c].sum += Number(s.score);
    classAvgMap[c].count++;
  });
  const totalGraded = gradedScores.length;
  const avgVal = totalGraded ? (sumVal / totalGraded).toFixed(1) : '0.0';
  const classChartRows = Object.entries(classAvgMap).sort().slice(0, 12).map(([cls, d]) => ({
    cls,
    avg: Number((d.sum / d.count).toFixed(1)),
  }));

  // Quality & Quantity filtered calculations
  const qFilteredScores = allScores.filter((sc) => {
    if (sc.is_absent || !sc.grade) return false;
    const schId = sc.ksq_submissions?.school_id || sc.students?.school_id;
    if (!isSuper && profile?.school_id && schId !== profile.school_id) return false;
    if (isSuper && qSchool !== 'ALL' && schId !== qSchool) return false;
    const c = sc.ksq_submissions?.class_name || sc.students?.class_name;
    if (qClass !== 'ALL' && c !== qClass) return false;
    if (qSubject !== 'ALL' && sc.ksq_submissions?.subject !== qSubject) return false;
    return true;
  });

  const qMap = {};
  qFilteredScores.forEach((s) => {
    const cls = s.ksq_submissions?.class_name || s.students?.class_name || 'Digər';
    const subj = s.ksq_submissions?.subject || 'Ümumi';
    const key = `${cls}__${subj}`;
    if (!qMap[key]) qMap[key] = { cls, subj, total: 0, g2: 0, g3: 0, g4: 0, g5: 0, sum: 0 };
    qMap[key].total++;
    qMap[key]['g' + s.grade]++;
    qMap[key].sum += Number(s.score);
  });
  const qRows = Object.values(qMap).sort((a, b) => a.cls.localeCompare(b.cls)).map((d) => ({
    ...d,
    avg: (d.sum / d.total).toFixed(1),
    quantity: (((d.g3 + d.g4 + d.g5) / d.total) * 100).toFixed(1),
    quality: (((d.g4 + d.g5) / d.total) * 100).toFixed(1),
  }));

  const qTotal = qFilteredScores.length;
  const qAvgAll = qTotal ? (qFilteredScores.reduce((a, b) => a + Number(b.score), 0) / qTotal).toFixed(1) : '0.0';
  const qQuantityAll = qTotal ? ((qFilteredScores.filter((s) => s.grade >= 3).length / qTotal) * 100).toFixed(1) : '0.0';
  const qQualityAll = qTotal ? ((qFilteredScores.filter((s) => s.grade >= 4).length / qTotal) * 100).toFixed(1) : '0.0';

  // Actions
  async function unlockSubmission(id) {
    const hours = Number(unlockHours[id] || 24);
    await supabase.from('ksq_submissions').update({ unlocked_until: new Date(Date.now() + hours * 3600 * 1000).toISOString() }).eq('id', id);
    setStatusMsg(`Kilid ${hours} saat müddətinə açıldı.`);
    await refreshAll();
  }

  async function replyMessage(id) {
    await supabase.from('support_messages').update({ admin_reply: replyMap[id] || 'Baxıldı', status: 'resolved' }).eq('id', id);
    setStatusMsg('Cavab göndərildi.');
    await refreshAll();
  }

  async function handleExcelUpload(e) {
    const file = e.target.files[0];
    if (!file || !targetSchoolForCreate) return;
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
    const payload = rows
      .map((r) => ({
        school_id: targetSchoolForCreate,
        class_name: String(r['Sinif'] || r['sinif'] || '').trim().toLowerCase(),
        utis_code: String(r['UTİS kodu'] || r['UTIS'] || r['utis'] || '').trim(),
        full_name: String(r['Ad Soyad'] || r['ASA'] || r['Şagird'] || '').trim(),
        section: String(r['Bölmə'] || 'Azərbaycan').trim(),
      }))
      .filter((r) => r.class_name && r.utis_code && r.full_name);

    if (payload.length) {
      const { error } = await supabase.from('students').upsert(payload, { onConflict: 'utis_code' });
      setStatusMsg(error ? error.message : `${payload.length} şagird yükləndi!`);
      await refreshAll();
    }
    e.target.value = '';
  }

  function downloadSampleExcel() {
    const ws = XLSX.utils.json_to_sheet([{ 'Sinif': '5a', 'UTİS kodu': '1049001', 'Ad Soyad': 'Əli Məmmədov', 'Bölmə': 'Azərbaycan' }]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'UTIS');
    XLSX.writeFile(wb, 'UTIS_numune.xlsx');
  }

  async function addBsqPeriod(e) {
    e.preventDefault();
    if (!targetSchoolForCreate) return setStatusMsg('Əvvəlcə məktəb seçin.');
    const { error } = await supabase.from('ksq_periods').insert({
      title: bsqTitle.trim(),
      ksq_date: bsqDate,
      eval_type: 'BSQ',
      semester: Number(bsqSem),
      school_id: targetSchoolForCreate,
    });
    if (error) return setStatusMsg(error.message);
    setBsqTitle(''); setBsqDate('');
    setStatusMsg('BSQ tarixi aktiv edildi!');
    await refreshAll();
  }

  async function addSubject(e) {
    e.preventDefault();
    if (!newSubjectName.trim()) return;
    await supabase.from('subjects').insert({ name: newSubjectName.trim() });
    setNewSubjectName('');
    await refreshAll();
  }

  async function updateUserRole(userId, role) {
    await supabase.from('profiles').update({ role }).eq('id', userId);
    setStatusMsg('Rol yeniləndi.');
    await refreshAll();
  }

  async function updateUserSchool(userId, schoolId) {
    await supabase.from('profiles').update({ school_id: schoolId || null }).eq('id', userId);
    setStatusMsg('Məktəb yeniləndi.');
    await refreshAll();
  }

  async function saveSchool(e) {
    e.preventDefault();
    if (schoolFormId) {
      await supabase.from('schools').update({ name: schoolName.trim(), code: schoolCode.trim() || null }).eq('id', schoolFormId);
      setStatusMsg('Məktəb yeniləndi!');
    } else {
      await supabase.from('schools').insert({ name: schoolName.trim(), code: schoolCode.trim() || null });
      setStatusMsg('Yeni məktəb əlavə edildi!');
    }
    setSchoolFormId(null); setSchoolName(''); setSchoolCode('');
    await refreshAll();
  }

  async function toggleSchoolVisibility(s) {
    await supabase.from('schools').update({ show_in_registration: s.show_in_registration === false }).eq('id', s.id);
    await refreshAll();
  }

  async function deleteSchool(id) {
    await supabase.from('schools').delete().eq('id', id);
    if (selectedSchoolId === id) setSelectedSchoolId('ALL');
    await refreshAll();
  }

  async function addService(e) {
    e.preventDefault();
    const { error } = await supabase.from('services').insert({
      title: svcTitle.trim(), description: svcDesc.trim(), url: svcUrl.trim() || null, visibility: svcVisibility,
    });
    if (error) return setStatusMsg(error.message);
    setSvcTitle(''); setSvcDesc(''); setSvcUrl('');
    setStatusMsg('Yeni xidmət əlavə edildi!');
    await refreshAll();
  }

  async function deleteService(id) {
    await supabase.from('services').delete().eq('id', id);
    await refreshAll();
  }

  async function saveSchoolClass(e) {
    e.preventDefault();
    if (!targetSchoolForCreate) return setStatusMsg('Əvvəlcə məktəb seçin.');
    if (clsEditId) {
      const { error } = await supabase.from('school_classes').update({
        grade_level: Number(clsGrade), section_index: clsIndex.trim().toLowerCase(),
      }).eq('id', clsEditId);
      if (error) return setStatusMsg(error.message);
      setStatusMsg('Sinif yeniləndi!');
    } else {
      const { error } = await supabase.from('school_classes').insert({
        school_id: targetSchoolForCreate, grade_level: Number(clsGrade), section_index: clsIndex.trim().toLowerCase(),
      });
      if (error) return setStatusMsg(error.message);
      setStatusMsg('Yeni sinif əlavə edildi!');
    }
    setClsEditId(null); setClsIndex('a');
    await refreshAll();
  }

  async function seedStandardClassesForSchool() {
    if (!targetSchoolForCreate) return setStatusMsg('Əvvəlcə yuxarıdan məktəb seçin.');
    const rows = [];
    for (let g = 2; g <= 11; g++) {
      for (const idx of ['a', 'b']) {
        rows.push({ school_id: targetSchoolForCreate, grade_level: g, section_index: idx });
      }
    }
    const { error } = await supabase.from('school_classes').upsert(rows, { onConflict: 'school_id,grade_level,section_index' });
    if (error) return setStatusMsg(error.message);
    setStatusMsg('2–11-ci siniflər (a, b indeksləri ilə) seçilmiş məktəbə əlavə edildi!');
    await refreshAll();
  }

  async function deleteSchoolClass(id) {
    await supabase.from('school_classes').delete().eq('id', id);
    await refreshAll();
  }

  async function saveStudent(e) {
    e.preventDefault();
    if (!targetSchoolForCreate) return setStatusMsg('Əvvəlcə məktəb seçin.');
    const payload = {
      school_id: targetSchoolForCreate, utis_code: studUtis.trim(), full_name: studName.trim(),
      class_name: studClass.trim().toLowerCase(), section: studSection,
    };
    if (studFormId) {
      const { error } = await supabase.from('students').update(payload).eq('id', studFormId);
      if (error) return setStatusMsg(error.message);
      setStatusMsg('Şagird yeniləndi!');
    } else {
      const { error } = await supabase.from('students').insert(payload);
      if (error) return setStatusMsg(error.message);
      setStatusMsg('Şagird əlavə edildi!');
    }
    setStudFormId(null); setStudUtis(''); setStudName('');
    await refreshAll();
  }

  async function deleteStudent(id) {
    await supabase.from('students').delete().eq('id', id);
    await refreshAll();
  }

  function getModalResults() {
    const matchingScores = visibleScores.filter((sc) => {
      const c = sc.ksq_submissions?.class_name || sc.students?.class_name;
      if (c !== resClass) return false;
      if (resSubject !== 'ALL' && sc.ksq_submissions?.subject !== resSubject) return false;
      if (resKsqId !== 'ALL' && sc.ksq_submissions?.ksq_period_id !== resKsqId) return false;
      return true;
    });
    return { matchingScores };
  }

  function exportClassResultsExcel() {
    const { matchingScores } = getModalResults();
    if (!matchingScores.length) return setStatusMsg('Nəticə tapılmadı.');
    const rows = matchingScores.map((sc) => ({
      'Sinif': resClass, 'UTİS Kodu': sc.students?.utis_code || '', 'Şagird': sc.students?.full_name || '',
      'Fənn': sc.ksq_submissions?.subject || '', 'Qiymətləndirmə': sc.ksq_submissions?.ksq_periods?.title || '',
      'Bal': sc.is_absent ? 'Qaib' : sc.score, 'Qiymət': sc.is_absent ? 'Qaib' : sc.grade,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `${resClass}_Neticeler`);
    XLSX.writeFile(wb, `${resClass}_KSQ_Neticeler.xlsx`);
  }

  function shareClassResultsWhatsApp() {
    const { matchingScores } = getModalResults();
    const lines = matchingScores.slice(0, 35).map((sc, i) =>
      `${i + 1}. ${sc.students?.full_name || ''} (${sc.ksq_submissions?.subject || ''}): ${sc.is_absent ? 'Qaib' : `${sc.score} bal (${sc.grade})`}`
    );
    const text = `*${resClass} sinfi KSQ Nəticələri*\n\n` + (lines.length ? lines.join('\n') : 'Nəticə yoxdur');
    window.open(`https://wa.me/?text=${encodeURIComponent(text)}`, '_blank');
  }

  async function saveSiteSettings(e) {
    e.preventDefault();
    await supabase.from('site_settings').upsert({ id: 1, ...siteSettings, updated_at: new Date().toISOString() });
    setStatusMsg('Sayt və menyu ayarları yadda saxlanıldı!');
    await refreshAll();
  }

  async function logout() {
    await supabase.auth.signOut();
    router.push('/');
  }

  const roleTitle = profile?.role === 'administrator' ? 'Rəhbər İdarəetmə Paneli' : profile?.role === 'director' ? 'Direktor Paneli' : 'Müavin Paneli';
  const allKnownClasses = Array.from(new Set([...filterBySchool(schoolClasses).map(c => c.class_name), ...visibleStudents.map(s => s.class_name)])).sort();

  const sideBtn = (id, label, Icon) => (
    <button
      onClick={() => { setTab(id); setSidebarOpen(false); }}
      className={`w-full flex items-center gap-2.5 px-3 py-2.5 rounded-xl text-xs sm:text-sm transition ${
        tab === id ? 'bg-amber-500 text-slate-950 font-bold shadow-sm' : 'text-slate-300 hover:bg-slate-800 hover:text-white'
      }`}
    >
      <Icon className="w-4 h-4 shrink-0" />
      <span className="truncate">{label}</span>
    </button>
  );

  return (
    <div className="min-h-screen bg-slate-100 flex flex-col">
      <header className="no-print bg-slate-950 text-white px-3 sm:px-6 py-2.5 sticky top-0 z-30 shadow-md">
        <div className="max-w-7xl mx-auto flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5 min-w-0">
            <button onClick={() => setSidebarOpen(!sidebarOpen)} className="lg:hidden p-1.5 rounded-lg text-slate-300 hover:bg-slate-800 shrink-0">
              {sidebarOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
            </button>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-xl bg-amber-500 text-slate-950 flex items-center justify-center font-bold shrink-0">
              <ShieldCheck className="w-4 h-4 sm:w-5 sm:h-5" />
            </div>
            <div className="min-w-0">
              <h1 className="font-bold text-xs sm:text-base truncate">{roleTitle}</h1>
              <p className="text-[11px] sm:text-xs text-slate-300 truncate">{profile?.full_name}</p>
            </div>
          </div>



          <div className="flex items-center gap-1.5 sm:gap-2.5 shrink-0 order-2 sm:order-3">
            <button onClick={() => router.push('/dashboard')} className="px-2.5 sm:px-3 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 text-[11px] sm:text-xs font-semibold flex items-center gap-1">
              <ArrowLeft className="w-3.5 h-3.5" /> <span className="hidden xs:inline sm:inline">Əsas Menyu</span>
            </button>
            <button onClick={logout} className="px-2.5 sm:px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-[11px] sm:text-xs flex items-center gap-1">
              <LogOut className="w-3.5 h-3.5" /> <span className="hidden sm:inline">Çıxış</span>
            </button>
          </div>
        </div>
      </header>

      <div className="flex-1 flex max-w-7xl w-full mx-auto">
        {/* Left Admin Sidebar */}
        <aside className={`no-print ${sidebarOpen ? 'fixed top-24 bottom-0 left-0 z-40 block' : 'hidden'} lg:block w-64 shrink-0 bg-slate-900 text-white p-4 space-y-1.5 overflow-y-auto`}>
          {sideBtn('stats', 'Statistika & Diaqramlar', BarChart3)}
          {sideBtn('quality', 'Keyfiyyət, Kəmiyyət, Orta Bal', Award)}
          {sideBtn('classes', 'Siniflər & Şagirdlər', GraduationCap)}
          {sideBtn('locks', 'Kilid İdarəetməsi', LockKeyhole)}
          {sideBtn('messages', `Müəllim Mesajları (${openMsgCount})`, MessageSquare)}
          {sideBtn('ksq', 'KSQ / BSQ & Fənlər', CalendarDays)}
          {sideBtn('audit', 'Tarixçə (Audit Log)', History)}
          {sideBtn('users', 'İstifadəçilər', Users)}
          {sideBtn('services', 'Xidmətlər', Layers)}
          {isSuper && sideBtn('settings', 'Sayt & Menyu Ayarları', Settings)}
        </aside>

        <main className="flex-1 p-4 sm:p-6 space-y-6 overflow-x-hidden">


          {statusMsg && (
            <div className="no-print p-3.5 rounded-2xl bg-emerald-50 border border-emerald-200 text-emerald-800 text-sm flex justify-between items-center">
              <span>{statusMsg}</span>
              <button onClick={() => setStatusMsg('')} className="text-xs font-bold">Bağla</button>
            </div>
          )}

          {/* TAB: OFFICIAL STATISTIKA & CHARTS */}
          {tab === 'stats' && (
            <div className="space-y-6">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-xl font-bold text-slate-900">Rəsmi Statistika və Göstəricilər</h2>
                  <p className="text-xs text-slate-500">Ümumi şagird, yazılmış summativ sayı və qiymət diaqramları</p>
                </div>
                <button onClick={() => setShowResultsModal(true)} className="no-print px-3.5 py-2 rounded-xl bg-indigo-600 text-white text-xs font-semibold">
                  Sinif KSQ Nəticələrinə Bax (Pəncərə)
                </button>
              </div>

              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-white rounded-2xl p-5 border border-slate-200 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Qeydiyyatlı Şagird Sayı</p>
                  <p className="text-3xl font-extrabold text-slate-900 mt-1">{visibleStudents.length}</p>
                </div>
                <div className="bg-white rounded-2xl p-5 border border-slate-200 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Yazılmış Summativ Sayı</p>
                  <p className="text-3xl font-extrabold text-indigo-600 mt-1">{visibleSubmissions.length}</p>
                </div>
                <div className="bg-white rounded-2xl p-5 border border-slate-200 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Aktiv Müəllim Sayı</p>
                  <p className="text-3xl font-extrabold text-emerald-600 mt-1">{visibleProfiles.filter((p) => p.role === 'teacher').length}</p>
                </div>
                <div className="bg-white rounded-2xl p-5 border border-slate-200 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Ümumi Orta Bal</p>
                  <p className="text-3xl font-extrabold text-amber-600 mt-1">{avgVal}</p>
                </div>
              </div>

              {/* Official Visual Charts */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                {/* Grade Distribution Bar Chart */}
                <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                  <h3 className="font-bold text-slate-900 text-sm">Qiymətlərin Rəsmi Paylanma Diaqramı</h3>
                  <div className="space-y-3">
                    {[
                      { g: 5, label: 'Qiymət 5 (Əla)', color: 'bg-emerald-500', count: gCounts[5] },
                      { g: 4, label: 'Qiymət 4 (Yaxşı)', color: 'bg-sky-500', count: gCounts[4] },
                      { g: 3, label: 'Qiymət 3 (Kafi)', color: 'bg-amber-500', count: gCounts[3] },
                      { g: 2, label: 'Qiymət 2 (Qeyri-kafi)', color: 'bg-rose-500', count: gCounts[2] },
                    ].map((item) => {
                      const pct = totalGraded ? Math.round((item.count / totalGraded) * 100) : 0;
                      return (
                        <div key={item.g} className="space-y-1">
                          <div className="flex justify-between text-xs font-semibold text-slate-700">
                            <span>{item.label}</span>
                            <span>{item.count} nəfər ({pct}%)</span>
                          </div>
                          <div className="w-full h-3 bg-slate-100 rounded-full overflow-hidden">
                            <div className={`h-full ${item.color} rounded-full transition-all`} style={{ width: `${pct}%` }} />
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* Class Average Vertical Bar Chart */}
                <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                  <h3 className="font-bold text-slate-900 text-sm">Siniflər üzrə Orta Bal Diaqramı</h3>
                  {classChartRows.length ? (
                    <div className="h-48 flex items-end gap-3 pt-4 border-b border-slate-200">
                      {classChartRows.map((c) => (
                        <div key={c.cls} className="flex-1 flex flex-col items-center gap-1.5 h-full justify-end">
                          <span className="text-[11px] font-bold text-slate-700">{c.avg}</span>
                          <div className="w-full max-w-[36px] bg-indigo-600 rounded-t-lg transition-all" style={{ height: `${Math.max(8, c.avg)}%` }} />
                          <span className="text-xs font-semibold text-slate-600 pb-1">{c.cls}</span>
                        </div>
                      ))}
                    </div>
                  ) : (
                    <p className="text-sm text-slate-400 py-12 text-center">Diaqram üçün hələ qiymət daxil edilməyib.</p>
                  )}
                </div>
              </div>
            </div>
          )}

          {/* TAB: KEYFİYYƏT, KƏMİYYƏT VƏ ORTA BAL (SOL MENYUDAN + FİLTRLƏR) */}
          {tab === 'quality' && (
            <div className="space-y-5">
              <div className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-lg font-bold text-slate-900">Keyfiyyət, Kəmiyyət və Orta Bal</h2>
                    <p className="text-xs text-slate-500">Məktəb, sinif və fənn üzrə filtr seçərək rəsmi göstəricilərə baxın</p>
                  </div>
                  <button onClick={() => window.print()} className="no-print px-3 py-1.5 rounded-xl border text-xs font-semibold flex items-center gap-1.5">
                    <Printer className="w-4 h-4" /> Çap / PDF
                  </button>
                </div>

                {/* Filters: School, Class, Subject */}
                <div className="no-print grid grid-cols-1 sm:grid-cols-3 gap-3">

                  <select value={qClass} onChange={(e) => setQClass(e.target.value)} className="border rounded-xl px-3 py-2 text-xs bg-white font-medium">
                    <option value="ALL">Bütün siniflər</option>
                    {allKnownClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                  </select>
                  <select value={qSubject} onChange={(e) => setQSubject(e.target.value)} className="border rounded-xl px-3 py-2 text-xs bg-white font-medium">
                    <option value="ALL">Bütün fənlər</option>
                    {subjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                  </select>
                </div>

                {/* Summary KPIs */}
                <div className="grid grid-cols-3 gap-4">
                  <div className="p-4 rounded-xl bg-amber-50 text-amber-900">
                    <p className="text-xs font-semibold">Orta Bal</p>
                    <p className="text-2xl font-extrabold mt-1">{qAvgAll}</p>
                  </div>
                  <div className="p-4 rounded-xl bg-sky-50 text-sky-900">
                    <p className="text-xs font-semibold">Kəmiyyət Faizi</p>
                    <p className="text-2xl font-extrabold mt-1">{qQuantityAll}%</p>
                  </div>
                  <div className="p-4 rounded-xl bg-emerald-50 text-emerald-900">
                    <p className="text-xs font-semibold">Keyfiyyət Faizi</p>
                    <p className="text-2xl font-extrabold mt-1">{qQualityAll}%</p>
                  </div>
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto shadow-sm">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                      <th className="py-3 px-4">Sinif</th>
                      <th className="py-3 px-4">Fənn</th>
                      <th className="py-3 px-4">5 / 4 / 3 / 2</th>
                      <th className="py-3 px-4">Orta Bal</th>
                      <th className="py-3 px-4">Kəmiyyət %</th>
                      <th className="py-3 px-4">Keyfiyyət %</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {qRows.length ? qRows.map((r, i) => (
                      <tr key={i}>
                        <td className="py-2.5 px-4 font-bold">{r.cls}</td>
                        <td className="py-2.5 px-4">{r.subj}</td>
                        <td className="py-2.5 px-4 font-mono text-xs">{r.g5} / {r.g4} / {r.g3} / {r.g2}</td>
                        <td className="py-2.5 px-4 font-semibold">{r.avg}</td>
                        <td className="py-2.5 px-4 text-sky-700 font-bold">{r.quantity}%</td>
                        <td className="py-2.5 px-4 text-emerald-700 font-bold">{r.quality}%</td>
                      </tr>
                    )) : <tr><td colSpan="6" className="py-8 text-center text-slate-400">Seçilmiş filtr üzrə məlumat tapılmadı.</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* TAB: CLASSES & STUDENTS + UTIS EXCEL */}
          {tab === 'classes' && (() => {
            const dbClasses = filterBySchool(schoolClasses);
            const dbNames = new Set(dbClasses.map((c) => c.class_name));
            const extraFromStudents = Array.from(new Set(visibleStudents.map((s) => s.class_name)))
              .filter((name) => name && !dbNames.has(name))
              .map((name) => {
                const m = name.match(/^(\d+)(.*)$/);
                return { id: null, class_name: name, grade_level: m ? Number(m[1]) : 5, section_index: m && m[2] ? m[2] : 'a' };
              });
            const mergedClasses = [...dbClasses, ...extraFromStudents].sort((a, b) =>
              a.grade_level !== b.grade_level ? a.grade_level - b.grade_level : a.section_index.localeCompare(b.section_index)
            );

            return (
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200 p-6 space-y-4 shadow-sm">
                  <div className="flex items-center justify-between gap-2">
                    <h2 className="font-bold text-slate-900">Mövcud Siniflər ({mergedClasses.length})</h2>
                    {targetSchoolForCreate && (
                      <button type="button" onClick={seedStandardClassesForSchool} className="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-[11px] font-semibold">
                        + 2–11 Sinifləri Yarat
                      </button>
                    )}
                  </div>
                  <form onSubmit={saveSchoolClass} className="flex flex-wrap gap-2 bg-slate-50 p-3 rounded-xl border">
                    <select value={clsGrade} onChange={(e) => setClsGrade(e.target.value)} className="border rounded-xl px-2.5 py-2 text-sm bg-white">
                      {[2,3,4,5,6,7,8,9,10,11].map((g) => <option key={g} value={g}>{g}-ci sinif</option>)}
                    </select>
                    <input required maxLength={3} value={clsIndex} onChange={(e) => setClsIndex(e.target.value)} placeholder="İndeks" className="border rounded-xl px-3 py-2 text-sm w-24 bg-white" />
                    <button type="submit" className="px-3.5 py-2 rounded-xl bg-indigo-600 text-white text-xs font-semibold">{clsEditId ? 'Saxla' : 'Əlavə et'}</button>
                    {clsEditId && <button type="button" onClick={() => { setClsEditId(null); setClsIndex('a'); }} className="px-2.5 py-2 rounded-xl border text-xs">Ləğv</button>}
                  </form>
                  <div className="divide-y max-h-[460px] overflow-y-auto">
                    {mergedClasses.map((c) => (
                      <div key={c.id || c.class_name} className="py-2.5 flex items-center justify-between text-sm">
                        <div className="flex items-center gap-2">
                          <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 font-bold text-xs">{c.grade_level}</span>
                          <span className="px-2 py-0.5 rounded bg-amber-50 text-amber-800 font-semibold text-xs">{c.section_index}</span>
                          <span className="font-bold text-slate-900">{c.class_name} sinfi</span>
                        </div>
                        <div className="flex gap-2">
                          <button onClick={() => { setClsEditId(c.id || null); setClsGrade(String(c.grade_level)); setClsIndex(c.section_index); }} className="px-2 py-1 rounded-lg border text-xs text-indigo-600 flex items-center gap-1"><Pencil className="w-3 h-3" /> Redaktə</button>
                          {c.id && <button onClick={() => deleteSchoolClass(c.id)} className="px-2 py-1 rounded-lg border border-rose-200 text-xs text-rose-600 flex items-center gap-1"><Trash2 className="w-3 h-3" /> Sil</button>}
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="lg:col-span-7 bg-white rounded-2xl border border-slate-200 p-6 space-y-4 shadow-sm">
                  <div className="bg-indigo-50/40 border border-dashed border-indigo-200 rounded-2xl p-4 flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="font-bold text-slate-900 text-sm">UTİS Excel-dən Kütləvi İmport</h3>
                      <p className="text-xs text-slate-500">Sinif, UTİS kodu, Ad Soyad, Bölmə</p>
                    </div>
                    <div className="flex gap-2">
                      <button onClick={downloadSampleExcel} className="px-3 py-1.5 rounded-xl border bg-white text-xs font-semibold flex items-center gap-1.5"><Download className="w-3.5 h-3.5" /> Nümunə</button>
                      <label className="px-3 py-1.5 rounded-xl bg-indigo-600 text-white text-xs font-semibold flex items-center gap-1.5 cursor-pointer">
                        <UploadCloud className="w-3.5 h-3.5" /> Excel Yüklə
                        <input type="file" accept=".xlsx,.xls,.csv" onChange={handleExcelUpload} className="hidden" />
                      </label>
                    </div>
                  </div>

                  <div className="flex justify-between items-center">
                    <h2 className="font-bold text-slate-900">Şagirdlər ({visibleStudents.length})</h2>
                    <select value={studClassFilter} onChange={(e) => setStudClassFilter(e.target.value)} className="border rounded-xl px-2.5 py-1.5 text-xs bg-white">
                      <option value="">Bütün siniflər</option>
                      {allKnownClasses.map((c) => <option key={c} value={c}>{c}</option>)}
                    </select>
                  </div>
                  <form onSubmit={saveStudent} className="grid grid-cols-2 sm:grid-cols-5 gap-2 bg-slate-50 p-3 rounded-xl border">
                    <input required value={studUtis} onChange={(e) => setStudUtis(e.target.value)} placeholder="UTİS kodu" className="border rounded-xl px-2.5 py-2 text-xs bg-white" />
                    <input required value={studName} onChange={(e) => setStudName(e.target.value)} placeholder="Ad Soyad" className="border rounded-xl px-2.5 py-2 text-xs bg-white sm:col-span-2" />
                    <input required value={studClass} onChange={(e) => setStudClass(e.target.value)} placeholder="Sinif (5a)" className="border rounded-xl px-2.5 py-2 text-xs bg-white" />
                    <button type="submit" className="px-3 py-2 rounded-xl bg-emerald-600 text-white text-xs font-semibold">{studFormId ? 'Yenilə' : 'Əlavə et'}</button>
                  </form>
                  <div className="overflow-x-auto max-h-96">
                    <table className="w-full text-left text-xs">
                      <thead>
                        <tr className="bg-slate-50 border-b text-slate-600 uppercase">
                          <th className="py-2 px-3">Sinif</th>
                          <th className="py-2 px-3">UTİS</th>
                          <th className="py-2 px-3">Ad Soyad</th>
                          <th className="py-2 px-3 text-right">Əməliyyat</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y">
                        {visibleStudents.filter((s) => !studClassFilter || s.class_name === studClassFilter).map((s) => (
                          <tr key={s.id}>
                            <td className="py-2 px-3 font-bold">{s.class_name}</td>
                            <td className="py-2 px-3 font-mono">{s.utis_code}</td>
                            <td className="py-2 px-3 font-medium">{s.full_name}</td>
                            <td className="py-2 px-3 text-right space-x-2">
                              <button onClick={() => { setStudFormId(s.id); setStudUtis(s.utis_code); setStudName(s.full_name); setStudClass(s.class_name); }} className="text-indigo-600 hover:underline">Redaktə</button>
                              <button onClick={() => deleteStudent(s.id)} className="text-rose-600 hover:underline">Sil</button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            );
          })()}

          {/* TAB: LOCKS */}
          {tab === 'locks' && (
            <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto shadow-sm">
              <table className="w-full text-left text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                    {isSuper && <th className="py-3 px-4">Məktəb</th>}
                    <th className="py-3 px-4">Müəllim</th>
                    <th className="py-3 px-4">Fənn / Sinif</th>
                    <th className="py-3 px-4">Qiymətləndirmə</th>
                    <th className="py-3 px-4">Status</th>
                    <th className="py-3 px-4 text-right">Kilidi Aç</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {visibleSubmissions.map((s) => {
                    const untilMs = s.unlocked_until ? new Date(s.unlocked_until).getTime() : 0;
                    const locked = s.confirmed_at && nowMs > untilMs;
                    return (
                      <tr key={s.id}>
                        {isSuper && <td className="py-3 px-4 text-xs text-slate-500">{s.schools?.name || '—'}</td>}
                        <td className="py-3 px-4 font-medium">{s.profiles?.full_name}</td>
                        <td className="py-3 px-4">{s.subject} • <strong>{s.class_name}</strong></td>
                        <td className="py-3 px-4">[{s.ksq_periods?.eval_type || 'KSQ'}] {s.ksq_periods?.title}</td>
                        <td className="py-3 px-4">
                          {locked
                            ? <span className="px-2.5 py-1 rounded-full bg-rose-100 text-rose-700 text-xs font-semibold">Kilidli</span>
                            : <span className="px-2.5 py-1 rounded-full bg-emerald-100 text-emerald-700 text-xs font-semibold">Açıq ({formatDuration(untilMs - nowMs)})</span>}
                        </td>
                        <td className="py-3 px-4 text-right flex justify-end gap-2">
                          <select value={unlockHours[s.id] || 24} onChange={(e) => setUnlockHours({ ...unlockHours, [s.id]: e.target.value })} className="border rounded-lg px-2 py-1 text-xs">
                            <option value="1">1 saat</option>
                            <option value="6">6 saat</option>
                            <option value="24">24 saat</option>
                            <option value="48">48 saat</option>
                          </select>
                          <button onClick={() => unlockSubmission(s.id)} className="px-3 py-1 rounded-lg bg-amber-600 text-white text-xs font-semibold">Aç</button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}

          {/* TAB: MESSAGES */}
          {tab === 'messages' && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 space-y-4 shadow-sm">
              <h2 className="font-bold text-slate-900">Müəllimlərdən Gələn Bildiriş və Problemlər</h2>
              <div className="space-y-3">
                {visibleMessages.length ? visibleMessages.map((m) => (
                  <div key={m.id} className="p-4 rounded-2xl border bg-slate-50/50 space-y-2">
                    <div className="flex flex-wrap justify-between gap-2">
                      <div>
                        <span className="font-bold text-sm">{m.title}</span>
                        <span className="ml-2 text-xs text-slate-500">— {m.profiles?.full_name} ({m.profiles?.phone || '—'})</span>
                      </div>
                      <span className={`px-2.5 py-0.5 rounded-full text-xs font-semibold ${m.status === 'resolved' ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-800'}`}>
                        {m.status === 'resolved' ? 'Həll edildi' : 'Gözləyir'}
                      </span>
                    </div>
                    <p className="text-sm text-slate-700">{m.message}</p>
                    {m.admin_reply && <div className="p-2.5 rounded-xl bg-indigo-50 text-indigo-800 text-xs"><strong>Cavab:</strong> {m.admin_reply}</div>}
                    <div className="flex gap-2">
                      <input value={replyMap[m.id] || ''} onChange={(e) => setReplyMap({ ...replyMap, [m.id]: e.target.value })} placeholder="Cavab yazın..." className="flex-1 border rounded-xl px-3 py-1.5 text-xs bg-white" />
                      <button onClick={() => replyMessage(m.id)} className="px-3.5 py-1.5 rounded-xl bg-emerald-600 text-white text-xs font-semibold flex items-center gap-1"><CheckCircle2 className="w-3.5 h-3.5" /> Cavabla</button>
                    </div>
                  </div>
                )) : <p className="text-sm text-slate-400">Hələ mesaj yoxdur.</p>}
              </div>
            </div>
          )}

          {/* TAB: KSQ & SUBJECTS */}
          {tab === 'ksq' && (
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              <div className="bg-white rounded-2xl border border-slate-200 p-6 space-y-4 shadow-sm">
                <div>
                  <h3 className="font-bold text-slate-900">BSQ Aktivləşdirmə (Yalnız Rəhbərlik)</h3>
                  <p className="text-xs text-slate-500">BSQ tarixini yalnız məktəb rəhbərliyi əlavə edib aktiv edir; KSQ tarixlərini müəllimlər özləri daxil edir.</p>
                </div>
                <form onSubmit={addBsqPeriod} className="grid grid-cols-1 sm:grid-cols-4 gap-2 bg-amber-50/60 p-3 rounded-xl border border-amber-200">
                  <input required value={bsqTitle} onChange={(e) => setBsqTitle(e.target.value)} placeholder="BSQ-1" className="border rounded-xl px-2.5 py-2 text-xs bg-white" />
                  <input required type="date" value={bsqDate} onChange={(e) => setBsqDate(e.target.value)} className="border rounded-xl px-2.5 py-2 text-xs bg-white" />
                  <select value={bsqSem} onChange={(e) => setBsqSem(e.target.value)} className="border rounded-xl px-2.5 py-2 text-xs bg-white">
                    <option value="1">1-ci yarımil</option>
                    <option value="2">2-ci yarımil</option>
                  </select>
                  <button type="submit" className="px-3 py-2 rounded-xl bg-amber-600 text-white text-xs font-semibold">BSQ Aktiv Et</button>
                </form>
                <h4 className="font-bold text-slate-800 text-xs uppercase pt-2">Mövcud KSQ və BSQ Tarixləri</h4>
                <div className="divide-y">
                  {filterBySchool(ksqPeriods).map((k) => (
                    <div key={k.id} className="py-2.5 flex justify-between text-sm">
                      <span><strong>[{k.eval_type || 'KSQ'}] {k.title}</strong> ({k.semester || 1}-ci yarımil)</span>
                      <span className="text-slate-500 font-mono text-xs">{k.ksq_date}</span>
                    </div>
                  ))}
                </div>
              </div>
              <div className="bg-white rounded-2xl border border-slate-200 p-6 space-y-4 shadow-sm">
                <h3 className="font-bold">Fənlər ({subjects.length})</h3>
                <form onSubmit={addSubject} className="flex gap-2">
                  <input required value={newSubjectName} onChange={(e) => setNewSubjectName(e.target.value)} placeholder="Yeni fənn" className="border rounded-xl px-3 py-2 text-sm flex-1" />
                  <button type="submit" className="px-4 py-2 rounded-xl bg-indigo-600 text-white text-sm font-semibold">Əlavə et</button>
                </form>
                <div className="flex flex-wrap gap-2">
                  {subjects.map((s) => <span key={s.id} className="px-3 py-1 rounded-full bg-indigo-50 text-indigo-700 text-xs font-semibold">{s.name}</span>)}
                </div>
              </div>
            </div>
          )}

          {/* TAB: AUDIT */}
          {tab === 'audit' && (
            <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto shadow-sm">
              <table className="w-full text-left text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                    <th className="py-3 px-4">Tarix</th>
                    <th className="py-3 px-4">Dəyişən</th>
                    <th className="py-3 px-4">Şagird</th>
                    <th className="py-3 px-4">Köhnə → Yeni</th>
                    <th className="py-3 px-4">Qeyd</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {filterBySchool(auditLogs).map((l) => (
                    <tr key={l.id}>
                      <td className="py-2.5 px-4 text-xs text-slate-500">{new Date(l.created_at).toLocaleString('az-AZ')}</td>
                      <td className="py-2.5 px-4 font-medium">{l.profiles?.full_name || '—'}</td>
                      <td className="py-2.5 px-4">{l.students?.full_name} ({l.students?.class_name})</td>
                      <td className="py-2.5 px-4 font-mono text-xs">{l.old_score ?? '—'} → <strong>{l.new_score ?? 'Qaib'}</strong></td>
                      <td className="py-2.5 px-4 text-xs text-slate-500">{l.note}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {/* TAB: USERS */}
          {tab === 'users' && (
            <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto shadow-sm">
              <table className="w-full text-left text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                    <th className="py-3 px-4">Ad Soyad</th>
                    <th className="py-3 px-4">Mobil</th>
                    <th className="py-3 px-4">Məktəb</th>
                    <th className="py-3 px-4">Rol</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {visibleProfiles.map((p) => (
                    <tr key={p.id}>
                      <td className="py-3 px-4 font-medium">{p.full_name}<div className="text-xs text-slate-400">{p.email}</div></td>
                      <td className="py-3 px-4 text-xs">{p.phone || '—'}</td>
                      <td className="py-3 px-4">
                        {isSuper ? (
                          <select value={p.school_id || ''} onChange={(e) => updateUserSchool(p.id, e.target.value)} className="border rounded-lg px-2 py-1 text-xs">
                            <option value="">Təyin edilməyib</option>
                            {schools.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                          </select>
                        ) : <span className="text-xs">{p.schools?.name || '—'}</span>}
                      </td>
                      <td className="py-3 px-4">
                        <select value={p.role} disabled={!isSuper && profile?.role !== 'director'} onChange={(e) => updateUserRole(p.id, e.target.value)} className="border rounded-lg px-2 py-1 text-xs">
                          <option value="teacher">Müəllim</option>
                          <option value="deputy">Müavin</option>
                          <option value="director">Direktor</option>
                          {isSuper && <option value="administrator">Rəhbər</option>}
                        </select>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {/* TAB: SERVICES */}
          {tab === 'services' && (
            <div className="space-y-5">
              <form onSubmit={addService} className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm grid grid-cols-1 sm:grid-cols-5 gap-3">
                <input required value={svcTitle} onChange={(e) => setSvcTitle(e.target.value)} placeholder="Xidmət adı" className="border rounded-xl px-3 py-2 text-sm" />
                <input value={svcDesc} onChange={(e) => setSvcDesc(e.target.value)} placeholder="Qısa təsvir" className="border rounded-xl px-3 py-2 text-sm" />
                <input value={svcUrl} onChange={(e) => setSvcUrl(e.target.value)} placeholder="Link (istəyə bağlı)" className="border rounded-xl px-3 py-2 text-sm" />
                <select value={svcVisibility} onChange={(e) => setSvcVisibility(e.target.value)} className="border rounded-xl px-3 py-2 text-sm bg-white">
                  <option value="all">Hamıya görünsün</option>
                  <option value="admin_only">Yalnız Rəhbər/Admin</option>
                </select>
                <button type="submit" className="px-4 py-2 rounded-xl bg-emerald-600 text-white text-sm font-semibold flex items-center justify-center gap-1.5"><Plus className="w-4 h-4" /> Əlavə Et</button>
              </form>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                {servicesList.map((sv) => (
                  <div key={sv.id} className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col justify-between gap-3">
                    <div>
                      <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700">{sv.visibility === 'admin_only' ? 'Yalnız Admin' : 'Hamıya açıq'}</span>
                      <h3 className="font-bold text-slate-900 mt-2">{sv.title}</h3>
                      <p className="text-xs text-slate-500 mt-1">{sv.description}</p>
                    </div>
                    <div className="flex justify-between pt-2 border-t text-xs">
                      {sv.url ? <a href={sv.url} target="_blank" rel="noreferrer" className="text-indigo-600 font-semibold flex items-center gap-1">Keçid <ExternalLink className="w-3.5 h-3.5" /></a> : <span className="text-slate-400">Daxili</span>}
                      <button onClick={() => deleteService(sv.id)} className="text-rose-600 font-medium">Sil</button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* TAB: SETTINGS */}
          {tab === 'settings' && isSuper && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 space-y-4 shadow-sm max-w-3xl">
              <h2 className="text-lg font-bold text-slate-900">Giriş Ekranı və Menyu Ayarları</h2>
              <form onSubmit={saveSiteSettings} className="space-y-4">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <input value={siteSettings.hero_badge} onChange={(e) => setSiteSettings({ ...siteSettings, hero_badge: e.target.value })} placeholder="Üst Nişan" className="border rounded-xl px-3 py-2 text-sm" />
                  <input value={siteSettings.hero_title_1} onChange={(e) => setSiteSettings({ ...siteSettings, hero_title_1: e.target.value })} placeholder="Şüar 1" className="border rounded-xl px-3 py-2 text-sm" />
                  <input value={siteSettings.hero_title_2} onChange={(e) => setSiteSettings({ ...siteSettings, hero_title_2: e.target.value })} placeholder="Şüar 2" className="border rounded-xl px-3 py-2 text-sm" />
                  <div className="grid grid-cols-3 gap-2">
                    <input value={siteSettings.card1_title} onChange={(e) => setSiteSettings({ ...siteSettings, card1_title: e.target.value })} className="border rounded-xl px-2 py-2 text-xs" />
                    <input value={siteSettings.card2_title} onChange={(e) => setSiteSettings({ ...siteSettings, card2_title: e.target.value })} className="border rounded-xl px-2 py-2 text-xs" />
                    <input value={siteSettings.card3_title} onChange={(e) => setSiteSettings({ ...siteSettings, card3_title: e.target.value })} className="border rounded-xl px-2 py-2 text-xs" />
                  </div>
                </div>
                <textarea rows={2} value={siteSettings.hero_subtitle} onChange={(e) => setSiteSettings({ ...siteSettings, hero_subtitle: e.target.value })} className="w-full border rounded-xl px-3 py-2 text-sm" />
                <div className="pt-3 border-t grid grid-cols-2 sm:grid-cols-5 gap-3">
                  <input value={siteSettings.menu_stats} onChange={(e) => setSiteSettings({ ...siteSettings, menu_stats: e.target.value })} className="border rounded-xl px-2.5 py-2 text-xs" />
                  <input value={siteSettings.menu_my_info} onChange={(e) => setSiteSettings({ ...siteSettings, menu_my_info: e.target.value })} className="border rounded-xl px-2.5 py-2 text-xs" />
                  <input value={siteSettings.menu_ksq} onChange={(e) => setSiteSettings({ ...siteSettings, menu_ksq: e.target.value })} className="border rounded-xl px-2.5 py-2 text-xs" />
                  <input value={siteSettings.menu_services} onChange={(e) => setSiteSettings({ ...siteSettings, menu_services: e.target.value })} className="border rounded-xl px-2.5 py-2 text-xs" />
                  <input value={siteSettings.menu_admin} onChange={(e) => setSiteSettings({ ...siteSettings, menu_admin: e.target.value })} className="border rounded-xl px-2.5 py-2 text-xs" />
                </div>
                <button type="submit" className="px-5 py-2.5 rounded-xl bg-indigo-600 text-white text-sm font-semibold">Yadda Saxla</button>
              </form>
            </div>
          )}

          {/* POPUP MODAL: CLASS KSQ RESULTS */}
          {showResultsModal && (() => {
            const { matchingScores } = getModalResults();
            return (
              <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4">
                <div className="bg-white rounded-3xl max-w-4xl w-full max-h-[90vh] flex flex-col shadow-2xl border overflow-hidden">
                  <div className="no-print p-5 border-b flex items-center justify-between bg-slate-50">
                    <div>
                      <h3 className="font-bold text-slate-900">{resClass} sinfi — KSQ / BSQ Nəticələri</h3>
                      <p className="text-xs text-slate-500">Excel, Çap və WhatsApp paylaşımı</p>
                    </div>
                    <button onClick={() => setShowResultsModal(false)} className="p-2 rounded-xl hover:bg-slate-200"><X className="w-5 h-5" /></button>
                  </div>
                  <div className="no-print p-4 border-b flex flex-wrap items-center justify-between gap-3">
                    <div className="flex flex-wrap gap-2">
                      <select value={resClass} onChange={(e) => setResClass(e.target.value)} className="border rounded-xl px-3 py-1.5 text-xs bg-white font-semibold">
                        {allKnownClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                      </select>
                      <select value={resSubject} onChange={(e) => setResSubject(e.target.value)} className="border rounded-xl px-3 py-1.5 text-xs bg-white">
                        <option value="ALL">Bütün fənlər</option>
                        {subjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                      </select>
                      <select value={resKsqId} onChange={(e) => setResKsqId(e.target.value)} className="border rounded-xl px-3 py-1.5 text-xs bg-white">
                        <option value="ALL">Bütün KSQ/BSQ</option>
                        {filterBySchool(ksqPeriods).map((k) => <option key={k.id} value={k.id}>{k.title}</option>)}
                      </select>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button onClick={exportClassResultsExcel} className="px-3 py-1.5 rounded-xl bg-emerald-600 text-white text-xs font-semibold flex items-center gap-1.5"><Download className="w-3.5 h-3.5" /> Excel</button>
                      <button onClick={() => window.print()} className="px-3 py-1.5 rounded-xl border text-xs font-semibold flex items-center gap-1.5"><Printer className="w-3.5 h-3.5" /> Çap Et</button>
                      <button onClick={shareClassResultsWhatsApp} className="px-3 py-1.5 rounded-xl bg-green-600 text-white text-xs font-semibold flex items-center gap-1.5"><Share2 className="w-3.5 h-3.5" /> WhatsApp</button>
                    </div>
                  </div>
                  <div className="flex-1 overflow-y-auto p-5">
                    <table className="w-full text-left text-sm">
                      <thead>
                        <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                          <th className="py-2 px-3">№</th>
                          <th className="py-2 px-3">Şagird</th>
                          <th className="py-2 px-3">Fənn</th>
                          <th className="py-2 px-3">KSQ / BSQ</th>
                          <th className="py-2 px-3">Bal</th>
                          <th className="py-2 px-3 text-center">Qiymət</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y">
                        {matchingScores.length ? matchingScores.map((sc, i) => (
                          <tr key={i}>
                            <td className="py-2 px-3 text-slate-500">{i + 1}</td>
                            <td className="py-2 px-3 font-medium">{sc.students?.full_name}</td>
                            <td className="py-2 px-3">{sc.ksq_submissions?.subject}</td>
                            <td className="py-2 px-3 text-xs">{sc.ksq_submissions?.ksq_periods?.title}</td>
                            <td className="py-2 px-3 font-semibold">{sc.is_absent ? 'Qaib' : sc.score}</td>
                            <td className="py-2 px-3 text-center font-bold">{sc.is_absent ? 'Qaib' : sc.grade}</td>
                          </tr>
                        )) : <tr><td colSpan="6" className="py-8 text-center text-slate-400">Nəticə tapılmadı.</td></tr>}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            );
          })()}
        </main>
      </div>
    </div>
  );
}
