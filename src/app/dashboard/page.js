'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase, calculateGrade, formatDuration } from '../../lib/supabase';
import {
  GraduationCap, LogOut, BarChart3, User, ChevronDown, ChevronRight,
  BookOpen, Users, ClipboardEdit, Layers, ShieldCheck, LockKeyhole,
  Plus, CheckCircle2, Lock, Unlock, Menu, X, ExternalLink, Printer, MessageSquare, Award, Calculator
} from 'lucide-react';

const STANDARD_CLASSES = [
  '2a','2b','3a','3b','4a','4b','5a','5b','6a','6b',
  '7a','7b','8a','8b','9a','9b','10a','10b','11a','11b'
];

export default function MainDashboard() {
  const router = useRouter();
  const [profile, setProfile] = useState(null);
  const [activeView, setActiveView] = useState('stats');
  const [sidebarOpen, setSidebarOpen] = useState(false);

  const [openMyInfo, setOpenMyInfo] = useState(true);
  const [openServices, setOpenServices] = useState(false);

  const [schools, setSchools] = useState([]);
  const [subjects, setSubjects] = useState([]);
  const [ksqPeriods, setKsqPeriods] = useState([]);
  const [students, setStudents] = useState([]);
  const [myClasses, setMyClasses] = useState([]);
  const [submissions, setSubmissions] = useState([]);
  const [servicesList, setServicesList] = useState([]);
  const [allScores, setAllScores] = useState([]);
  const [schoolClasses, setSchoolClasses] = useState([]);

  const [statusMsg, setStatusMsg] = useState('');
  const [nowMs, setNowMs] = useState(Date.now());

  // My Info
  const [editFullName, setEditFullName] = useState('');
  const [editPhone, setEditPhone] = useState('');
  const [editSchoolId, setEditSchoolId] = useState('');
  const [editSubject, setEditSubject] = useState('');
  const [editClasses, setEditClasses] = useState([]);
  const [classToAdd, setClassToAdd] = useState('5a');

  // KSQ / BSQ Entry
  const [entrySchoolId, setEntrySchoolId] = useState('');
  const [entrySubject, setEntrySubject] = useState('');
  const [entryClass, setEntryClass] = useState('');
  const [entryKsq, setEntryKsq] = useState('');
  const [currentSubmission, setCurrentSubmission] = useState(null);
  const [scoresMap, setScoresMap] = useState({}); // { studentId: { score: '', is_absent: false } }
  const [prevScoresMap, setPrevScoresMap] = useState({});

  // Semester Report filter
  const [semClass, setSemClass] = useState('');
  const [semSubject, setSemSubject] = useState('');

  const [myMessages, setMyMessages] = useState([]);
  const [msgTitle, setMsgTitle] = useState('');
  const [msgBody, setMsgBody] = useState('');
  const [msgCategory, setMsgCategory] = useState('KSQ / BSQ kilidinin açılması');
  const [showTeacherKsqForm, setShowTeacherKsqForm] = useState(false);
  const [tKsqTitle, setTKsqTitle] = useState('');
  const [tKsqDate, setTKsqDate] = useState('');
  const [tKsqType, setTKsqType] = useState('KSQ');
  const [tKsqSem, setTKsqSem] = useState('1');
  const [onbSubject, setOnbSubject] = useState('');
  const [onbClasses, setOnbClasses] = useState([]);

  const [siteSettings, setSiteSettings] = useState({
    hero_badge: '4 Nömrəli Məktəb-Lisey Qiymətləndirmə Portalı',
    hero_title_1: 'Şəffaf Qiymətləndirmə,',
    hero_title_2: 'Güclü Gələcək!',
    hero_subtitle: '2–11-ci siniflər üzrə KSQ və BSQ ballarının elektron daxil edilməsi, avtomatik yarımillik hesablama və UTİS inteqrasiyası tək mərkəzdə.',
    card1_title: 'UTİS Excel',
    card2_title: 'KSQ & BSQ',
    card3_title: '24 Saat Nəzarət',
    menu_stats: 'Statistika & Yarımillik',
    menu_my_info: 'Məlumatlarım',
    menu_ksq: 'KSQ / BSQ Daxil et',
    menu_services: 'Xidmətlər',
    menu_admin: 'Admin Panel',
  });

  useEffect(() => {
    initDashboard();
    const timer = setInterval(() => setNowMs(Date.now()), 1000);
    return () => clearInterval(timer);
  }, []);

  async function initDashboard() {
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return router.push('/');

    let { data: prof } = await supabase.from('profiles').select('*').eq('id', user.id).maybeSingle();
    if (!prof) {
      const { data: created } = await supabase
        .from('profiles')
        .upsert({
          id: user.id,
          full_name: user.user_metadata?.full_name || user.email || 'İstifadəçi',
          email: user.email,
          phone: user.user_metadata?.phone || '',
          role: ['teacher', 'director', 'deputy'].includes(user.user_metadata?.role) ? user.user_metadata.role : 'teacher',
          school_id: user.user_metadata?.school_id || null,
        })
        .select()
        .maybeSingle();
      if (!created) {
        setStatusMsg('Profil tapılmadı. Zəhmət olmasa Supabase SQL Editor-da schema.sql kodunu işə salın.');
        return;
      }
      prof = created;
    }

    if (prof.role === 'administrator') {
      router.replace('/admin');
      return;
    }

    setProfile(prof);
    setEditFullName(prof.full_name || '');
    setEditPhone(prof.phone || '');
    setEditSchoolId(prof.school_id || '');
    setEditSubject(prof.subject || '');
    await refreshAll(prof);
  }

  async function refreshAll(currentProf = profile) {
    if (!currentProf) return;
    const [
      { data: schData },
      { data: subjData },
      { data: ksqData },
      { data: studData },
      { data: tcData },
      { data: subData },
      { data: svcData },
      { data: scData },
      { data: scClsData },
    ] = await Promise.all([
      supabase.from('schools').select('*').order('name'),
      supabase.from('subjects').select('*').order('name'),
      supabase.from('ksq_periods').select('*, schools(name)').order('ksq_date'),
      supabase.from('students').select('*, schools(name)').order('class_name').order('full_name'),
      supabase.from('teacher_classes').select('*').eq('teacher_id', currentProf.id),
      supabase.from('ksq_submissions').select('*, profiles(full_name), ksq_periods(title, ksq_date, eval_type, semester), schools(name)').order('confirmed_at', { ascending: false }),
      supabase.from('services').select('*').order('created_at', { ascending: false }),
      supabase.from('school_classes').select('*').order('grade_level').order('section_index'),
      supabase.from('ksq_scores').select('score, grade, is_absent, student_id, submission_id, students(full_name, class_name, school_id), ksq_submissions(subject, class_name, ksq_periods(eval_type, title))'),
    ]);

    setSchools(schData || []);
    setSubjects(subjData || []);
    if (!onbSubject && subjData?.length) setOnbSubject(currentProf.subject || subjData[0].name);
    setKsqPeriods(ksqData || []);
    setStudents(studData || []);
    setMyClasses(tcData || []);
    setSubmissions(subData || []);
    setServicesList(svcData || []);
    setSchoolClasses(scClsData || []);
    setAllScores(scData || []);

    const { data: msgRows } = await supabase.from('support_messages').select('*').eq('sender_id', currentProf.id).order('created_at', { ascending: false });
    setMyMessages(msgRows || []);

    const { data: setRow } = await supabase.from('site_settings').select('*').eq('id', 1).maybeSingle();
    if (setRow) setSiteSettings((prev) => ({ ...prev, ...setRow }));

    if (!currentProf.school_id && schData?.length) {
      setEditSchoolId(schData[0].id);
      setEntrySchoolId(schData[0].id);
    } else if (currentProf.school_id) {
      setEntrySchoolId(currentProf.school_id);
    }

    if (tcData?.length) {
      setEditClasses(tcData.map((c) => c.class_name));
      if (!entrySubject) setEntrySubject(tcData[0].subject);
      if (!entryClass) setEntryClass(tcData[0].class_name);
      if (!semSubject) setSemSubject(tcData[0].subject);
      if (!semClass) setSemClass(tcData[0].class_name);
    } else {
      if (!entrySubject && (currentProf.subject || subjData?.length)) setEntrySubject(currentProf.subject || subjData[0].name);
      if (!editSubject && subjData?.length) setEditSubject(currentProf.subject || subjData[0].name);
      if (!semSubject && subjData?.length) setSemSubject(currentProf.subject || subjData[0].name);
      if (!semClass) setSemClass('5a');
    }

    if (!entryKsq && ksqData?.length) setEntryKsq(ksqData[0].id);
  }

  useEffect(() => {
    if (profile && entrySubject && entryClass && entryKsq) {
      loadCurrentSubmission();
    }
  }, [profile, entrySubject, entryClass, entryKsq]);

  async function loadCurrentSubmission() {
    const { data: sub } = await supabase
      .from('ksq_submissions')
      .select('*')
      .eq('teacher_id', profile.id)
      .eq('subject', entrySubject)
      .eq('class_name', entryClass)
      .eq('ksq_period_id', entryKsq)
      .maybeSingle();

    setCurrentSubmission(sub || null);
    if (sub) {
      const { data: sc } = await supabase.from('ksq_scores').select('*').eq('submission_id', sub.id);
      const map = {};
      const prev = {};
      (sc || []).forEach((item) => {
        map[item.student_id] = { score: item.score ?? '', is_absent: Boolean(item.is_absent) };
        prev[item.student_id] = item.score ?? null;
      });
      setScoresMap(map);
      setPrevScoresMap(prev);
    } else {
      setScoresMap({});
      setPrevScoresMap({});
    }
  }

  const SUBJECT_ORDER = [
    'Azərbaycan dili', 'Ədəbiyyat',
    'İngilis dili', 'Rus dili', 'Fransız dili', 'Alman dili',
    'Riyaziyyat', 'İnformatika', 'Fizika', 'Kimya', 'Biologiya',
    'Azərbaycan tarixi', 'Ümumi tarix', 'Tarix', 'Coğrafiya', 'Həyat bilgisi',
    'Texnologiya', 'Təsviri incəsənət', 'Musiqi', 'Fiziki tərbiyə', 'Çağırışaqədərki hazırlıq'
  ];
  const sortedSubjects = [...subjects].sort((a, b) => {
    const ia = SUBJECT_ORDER.indexOf(a.name);
    const ib = SUBJECT_ORDER.indexOf(b.name);
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return a.name.localeCompare(b.name);
  });

  const isSuper = profile?.role === 'administrator';
  const isAdmin = ['administrator', 'director', 'deputy'].includes(profile?.role);

  function getRoleLabel(role) {
    if (role === 'administrator') return 'Rəhbər';
    if (role === 'director') return 'Direktor';
    if (role === 'deputy') return 'Müavin';
    return 'Müəllim';
  }

  const singleSchoolId = schools[0]?.id || profile?.school_id || null;
  const filterBySchool = (arr) => arr;

  async function savePersonalInfo(e) {
    e.preventDefault();
    await supabase.from('profiles').update({
      full_name: editFullName.trim(),
      phone: editPhone.trim(),
      school_id: editSchoolId || singleSchoolId || null,
    }).eq('id', profile.id);
    setStatusMsg('Şəxsi məlumatlarınız yeniləndi!');
    await initDashboard();
  }

  async function saveMySubject() {
    await supabase.from('profiles').update({ subject: editSubject }).eq('id', profile.id);
    setEntrySubject(editSubject);
    setStatusMsg('Fənniniz yeniləndi!');
    await initDashboard();
  }

  async function addTeacherClassItem() {
    if (!classToAdd) return;
    if (editClasses.includes(classToAdd)) {
      setStatusMsg(`${classToAdd} sinfi artıq siyahınızdadır.`);
      return;
    }
    const next = [...editClasses, classToAdd];
    setEditClasses(next);
    const subj = profile.subject || editSubject || sortedSubjects[0]?.name || 'Ümumi';
    await supabase.from('teacher_classes').insert({
      teacher_id: profile.id,
      school_id: profile.school_id || editSchoolId || null,
      subject: subj,
      class_name: classToAdd,
    });
    setStatusMsg(`${classToAdd} sinfi aktiv edildi!`);
    await refreshAll();
  }

  async function removeTeacherClassItem(clsName) {
    const next = editClasses.filter((x) => x !== clsName);
    setEditClasses(next);
    await supabase.from('teacher_classes').delete().eq('teacher_id', profile.id).eq('class_name', clsName);
    setStatusMsg(`${clsName} sinfi çıxarıldı.`);
    await refreshAll();
  }

  async function saveMyClasses() {
    const subj = profile.subject || editSubject || subjects[0]?.name || 'Ümumi';
    await supabase.from('teacher_classes').delete().eq('teacher_id', profile.id);
    if (editClasses.length) {
      await supabase.from('teacher_classes').insert(
        editClasses.map((cls) => ({
          teacher_id: profile.id,
          school_id: profile.school_id || editSchoolId || null,
          subject: subj,
          class_name: cls,
        }))
      );
    }
    setStatusMsg('Sinifləriniz aktiv edildi!');
    await refreshAll();
  }

  async function saveScoresToDb(shouldConfirm) {
    if (!profile || !entrySubject || !entryClass || !entryKsq) return;
    let subId = currentSubmission?.id;
    const activeSchId = isSuper ? (entrySchoolId || profile.school_id) : profile.school_id;
    const wasConfirmed = Boolean(currentSubmission?.confirmed_at);

    if (!subId) {
      const nowIso = new Date().toISOString();
      const unlockedUntil = shouldConfirm ? new Date(Date.now() + 24 * 3600 * 1000).toISOString() : null;
      const { data: created, error } = await supabase
        .from('ksq_submissions')
        .insert({
          teacher_id: profile.id,
          school_id: activeSchId,
          subject: entrySubject,
          class_name: entryClass,
          ksq_period_id: entryKsq,
          confirmed_at: shouldConfirm ? nowIso : null,
          unlocked_until: unlockedUntil,
        })
        .select()
        .single();
      if (error) return setStatusMsg(error.message);
      subId = created.id;
    } else if (shouldConfirm && !wasConfirmed) {
      const unlockedUntil = new Date(Date.now() + 24 * 3600 * 1000).toISOString();
      await supabase.from('ksq_submissions').update({
        confirmed_at: new Date().toISOString(),
        unlocked_until: unlockedUntil,
      }).eq('id', subId);
    }

    const classStudents = students.filter((s) => s.class_name === entryClass && (!activeSchId || s.school_id === activeSchId));
    const upsertRows = [];
    const auditRows = [];

    classStudents.forEach((s) => {
      const entry = scoresMap[s.id];
      if (!entry) return;
      const isAbs = Boolean(entry.is_absent);
      const val = isAbs ? null : (entry.score === '' || entry.score === undefined ? null : Number(entry.score));
      if (isAbs || val !== null) {
        upsertRows.push({
          submission_id: subId,
          student_id: s.id,
          score: val,
          is_absent: isAbs,
        });
        if (wasConfirmed && prevScoresMap[s.id] !== val) {
          auditRows.push({
            submission_id: subId,
            student_id: s.id,
            changed_by: profile.id,
            school_id: activeSchId,
            old_score: prevScoresMap[s.id] ?? null,
            new_score: val,
            note: isAbs ? 'Qaib qeyd edildi' : 'Bal redaktə edildi',
          });
        }
      }
    });

    if (upsertRows.length) {
      const { error: upErr } = await supabase.from('ksq_scores').upsert(upsertRows, { onConflict: 'submission_id,student_id' });
      if (upErr) return setStatusMsg(upErr.message);
    }
    if (auditRows.length) {
      await supabase.from('score_audit_logs').insert(auditRows);
    }

    setStatusMsg(shouldConfirm ? 'Ballar təsdiqləndi! 24 saat düzəliş müddəti başladı.' : 'Ballar qaralama kimi yadda saxlanıldı!');
    await loadCurrentSubmission();
    await refreshAll();
  }

  async function completeTeacherOnboarding(e) {
    e.preventDefault();
    if (!onbSubject || !onbClasses.length) {
      setStatusMsg('Zəhmət olmasa fənninizi və ən azı 1 sinif seçin.');
      return;
    }
    await supabase.from('profiles').update({ subject: onbSubject }).eq('id', profile.id);
    await supabase.from('teacher_classes').delete().eq('teacher_id', profile.id);
    await supabase.from('teacher_classes').insert(
      onbClasses.map((cls) => ({
        teacher_id: profile.id,
        school_id: profile.school_id || null,
        subject: onbSubject,
        class_name: cls,
      }))
    );
    setEntrySubject(onbSubject);
    setEntryClass(onbClasses[0]);
    setStatusMsg('Fənniniz və sinifləriniz aktiv edildi!');
    await initDashboard();
  }

  async function addTeacherKsqDate(e) {
    e.preventDefault();
    const activeSchId = isSuper ? (entrySchoolId || profile.school_id) : profile.school_id;
    const { data: created, error } = await supabase
      .from('ksq_periods')
      .insert({
        title: tKsqTitle.trim(),
        ksq_date: tKsqDate,
        eval_type: 'KSQ',
        semester: Number(tKsqSem),
        school_id: activeSchId,
      })
      .select()
      .single();
    if (error) return setStatusMsg(error.message);
    setTKsqTitle(''); setTKsqDate('');
    setShowTeacherKsqForm(false);
    if (created?.id) setEntryKsq(created.id);
    setStatusMsg('Yeni KSQ / BSQ tarixi əlavə edildi!');
    await refreshAll();
  }

  async function sendSupportMessage(e) {
    e.preventDefault();
    const { error } = await supabase.from('support_messages').insert({
      sender_id: profile.id,
      school_id: profile.school_id || null,
      title: msgTitle.trim() ? `${msgCategory}: ${msgTitle.trim()}` : msgCategory,
      message: msgBody.trim(),
    });
    if (error) return setStatusMsg(error.message);
    setMsgTitle(''); setMsgBody('');
    setStatusMsg('Mesajınız rəhbərliyə göndərildi!');
    await refreshAll();
  }

  async function logout() {
    await supabase.auth.signOut();
    router.push('/');
  }

  const visibleStudents = filterBySchool(students);
  const visibleSchoolClasses = filterBySchool(schoolClasses).map((c) => c.class_name);
  const dynamicClasses = Array.from(new Set([...STANDARD_CLASSES, ...visibleSchoolClasses, ...visibleStudents.map((s) => s.class_name)]));
  const visibleSubmissions = filterBySchool(submissions);

  const gradeCounts = { 2: 0, 3: 0, 4: 0, 5: 0 };
  let scoreSum = 0;
  let scoreCount = 0;
  allScores.forEach((sc) => {
    if (!sc.is_absent && sc.grade) gradeCounts[sc.grade]++;
    if (!sc.is_absent && sc.score !== null && sc.score !== undefined) {
      scoreSum += Number(sc.score);
      scoreCount++;
    }
  });
  const avgScore = scoreCount ? (scoreSum / scoreCount).toFixed(1) : '—';

  // Semester calculation for selected class & subject
  const semStudents = visibleStudents.filter((s) => s.class_name === semClass);
  const semRows = semStudents.map((st) => {
    const stScores = allScores.filter(
      (sc) => sc.student_id === st.id && !sc.is_absent && sc.score !== null && sc.ksq_submissions?.subject === semSubject
    );
    const ksqVals = stScores.filter((x) => (x.ksq_submissions?.ksq_periods?.eval_type || 'KSQ') === 'KSQ').map((x) => Number(x.score));
    const bsqVals = stScores.filter((x) => x.ksq_submissions?.ksq_periods?.eval_type === 'BSQ').map((x) => Number(x.score));
    const ksqAvg = ksqVals.length ? ksqVals.reduce((a, b) => a + b, 0) / ksqVals.length : null;
    const bsqVal = bsqVals.length ? bsqVals[bsqVals.length - 1] : null;
    let semScore = null;
    if (ksqAvg !== null && bsqVal !== null) semScore = Math.round(ksqAvg * 0.4 + bsqVal * 0.6);
    else if (ksqAvg !== null) semScore = Math.round(ksqAvg);
    else if (bsqVal !== null) semScore = bsqVal;
    return {
      student: st,
      ksqAvg: ksqAvg !== null ? ksqAvg.toFixed(1) : '—',
      bsqVal: bsqVal !== null ? bsqVal : '—',
      semScore: semScore !== null ? semScore : '—',
      semGrade: semScore !== null ? calculateGrade(semScore) : null,
    };
  });

  const entryStudents = students.filter((s) => s.class_name === entryClass && (!entrySchoolId || s.school_id === entrySchoolId));
  const isConfirmed = Boolean(currentSubmission?.confirmed_at);
  const unlockedUntilMs = currentSubmission?.unlocked_until ? new Date(currentSubmission.unlocked_until).getTime() : 0;
  const isLocked = isConfirmed && nowMs > unlockedUntilMs;

  const navBtn = (view, label, Icon) => (
    <button
      onClick={() => { setActiveView(view); setSidebarOpen(false); }}
      className={`w-full flex items-center gap-2.5 px-3 py-2 rounded-xl text-sm transition ${
        activeView === view ? 'bg-indigo-600 text-white font-semibold shadow-sm' : 'text-slate-600 hover:bg-indigo-50 hover:text-indigo-700'
      }`}
    >
      <Icon className="w-4 h-4 shrink-0" />
      <span className="truncate">{label}</span>
    </button>
  );

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col">
      <header className="no-print bg-white border-b border-slate-200 min-h-16 py-2 px-3 sm:px-6 flex items-center justify-between gap-2 sticky top-0 z-30">
        <div className="flex items-center gap-2.5 min-w-0">
          <button onClick={() => setSidebarOpen(!sidebarOpen)} className="lg:hidden p-2 rounded-lg text-slate-600 hover:bg-slate-100">
            {sidebarOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
          </button>
          <div className="w-9 h-9 rounded-xl bg-gradient-to-br from-indigo-600 to-violet-600 text-white flex items-center justify-center shadow-sm">
            <GraduationCap className="w-5 h-5" />
          </div>
          <div>
            <h1 className="font-bold text-slate-900 text-xs sm:text-base truncate">Məktəb Qiymətləndirmə Portalı</h1>
            <p className="text-[11px] sm:text-xs text-slate-500 truncate">
              {profile?.full_name} • <span className="font-semibold text-indigo-600">{getRoleLabel(profile?.role)}</span>
            </p>
          </div>
        </div>

        <div className="flex items-center gap-2.5">
          {isAdmin && (
            <button onClick={() => router.push('/admin')} className="hidden sm:flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold hover:bg-amber-100 transition">
              <ShieldCheck className="w-4 h-4" /> Admin Panelə Keç
            </button>
          )}
          <button onClick={logout} className="px-3 py-1.5 rounded-xl border border-slate-200 text-xs sm:text-sm text-slate-600 hover:bg-slate-100 flex items-center gap-1.5">
            <LogOut className="w-4 h-4" /> Çıxış
          </button>
        </div>
      </header>

      {/* Mandatory Teacher Onboarding Modal */}
      {profile?.role === 'teacher' && (!profile.subject || myClasses.length === 0) && (
        <div className="fixed inset-0 z-40 bg-slate-900/70 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-3xl max-w-2xl w-full p-6 sm:p-8 shadow-2xl border border-slate-200 space-y-5 max-h-[90vh] overflow-y-auto">
            <div>
              <span className="px-3 py-1 rounded-full bg-indigo-50 text-indigo-700 text-xs font-bold">İlk Addım</span>
              <h2 className="text-xl font-bold text-slate-900 mt-2">Fənninizi və Siniflərinizi Seçin</h2>
              <p className="text-xs text-slate-500 mt-0.5">Əsas ekrana keçmək üçün tədris etdiyiniz fənni və ən azı bir sinfi seçib aktiv edin.</p>
            </div>
            <form onSubmit={completeTeacherOnboarding} className="space-y-4">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1.5">Fənniniz</label>
                <select required value={onbSubject} onChange={(e) => setOnbSubject(e.target.value)} className="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm bg-white">
                  {sortedSubjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1.5">Dərs dediyiniz siniflər (2–11)</label>
                <div className="grid grid-cols-4 sm:grid-cols-5 gap-2">
                  {dynamicClasses.map((c) => {
                    const checked = onbClasses.includes(c);
                    return (
                      <label key={c} className={`flex items-center gap-2 p-2.5 rounded-xl border cursor-pointer text-xs font-semibold transition ${checked ? 'border-indigo-500 bg-indigo-50 text-indigo-700' : 'border-slate-200'}`}>
                        <input type="checkbox" checked={checked} onChange={(e) => setOnbClasses(e.target.checked ? [...onbClasses, c] : onbClasses.filter((x) => x !== c))} />
                        <span>{c}</span>
                      </label>
                    );
                  })}
                </div>
              </div>
              <button type="submit" className="w-full py-3 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-bold shadow-sm transition">
                Aktiv Et və Əsas Ekrana Keç
              </button>
            </form>
          </div>
        </div>
      )}

      <div className="flex-1 flex max-w-7xl w-full mx-auto">
        <aside className={`no-print ${sidebarOpen ? 'fixed inset-y-16 left-0 z-40 block' : 'hidden'} lg:block w-64 shrink-0 bg-white border-r border-slate-200 p-4 space-y-2 overflow-y-auto`}>
          {navBtn('stats', siteSettings.menu_stats || 'Statistika & Yarımillik', BarChart3)}

          <div className="pt-1">
            <button onClick={() => setOpenMyInfo(!openMyInfo)} className="w-full flex items-center justify-between px-3 py-2 rounded-xl text-sm font-semibold text-slate-700 hover:bg-slate-100 transition">
              <span className="flex items-center gap-2.5"><User className="w-4 h-4 text-indigo-600" /> {siteSettings.menu_my_info || "Məlumatlarım"}</span>
              {openMyInfo ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
            </button>
            {openMyInfo && (
              <div className="pl-4 mt-1 space-y-1 border-l-2 border-indigo-100 ml-3">
                {navBtn('my-profile', 'Şəxsi məlumatlar', User)}
                {navBtn('my-classes', 'Siniflərim (2–11)', Users)}
                {navBtn('my-subject', 'Müəllimin fənni', BookOpen)}
              </div>
            )}
          </div>

          {navBtn('confirmed-ksqs', 'Təsdiq edilmiş KSQ-lər', CheckCircle2)}
          {navBtn('semester', 'Yarımillik Hesablama', Calculator)}
          {navBtn('quality', 'Keyfiyyət və Kəmiyyət %', Award)}
          {navBtn('support', 'Rəhbərliyə Yaz', MessageSquare)}

          <div className="pt-1">
            <button onClick={() => { setOpenServices(!openServices); setActiveView('services'); }} className={`w-full flex items-center justify-between px-3 py-2 rounded-xl text-sm font-semibold transition ${activeView === 'services' ? 'bg-indigo-50 text-indigo-700' : 'text-slate-700 hover:bg-slate-100'}`}>
              <span className="flex items-center gap-2.5"><Layers className="w-4 h-4 text-emerald-600" /> {siteSettings.menu_services || "Xidmətlər"}</span>
              {openServices ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
            </button>
            {openServices && (
              <div className="pl-4 mt-1 space-y-1 border-l-2 border-emerald-100 ml-3 text-xs text-slate-600">
                <button onClick={() => setActiveView('services')} className="w-full text-left px-2 py-1.5 rounded-lg hover:bg-slate-100">Bütün xidmətlər ({servicesList.length})</button>
              </div>
            )}
          </div>

          {isAdmin && (
            <div className="pt-2 border-t border-slate-100">
              <button onClick={() => router.push('/admin')} className="w-full flex items-center justify-between px-3 py-2.5 rounded-xl text-sm font-semibold text-amber-900 bg-amber-50 hover:bg-amber-100 border border-amber-200 transition">
                <span className="flex items-center gap-2.5"><ShieldCheck className="w-4 h-4 text-amber-600" /> {siteSettings.menu_admin || "Admin Panel"}</span>
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          )}
        </aside>

        <main className="flex-1 p-4 sm:p-6 space-y-6 overflow-x-hidden">
          {statusMsg && (
            <div className="no-print p-3.5 rounded-2xl bg-emerald-50 border border-emerald-200 text-emerald-800 text-sm flex justify-between items-center shadow-sm">
              <span>{statusMsg}</span>
              <button onClick={() => setStatusMsg('')} className="text-xs font-bold px-2 py-1 rounded-lg hover:bg-emerald-100">Bağla</button>
            </div>
          )}

          {/* ANA SƏHİFƏ / STATİSTİKA */}
          {activeView === 'stats' && (
            <div className="space-y-6">
              <div className="bg-gradient-to-r from-indigo-600 via-indigo-700 to-slate-900 rounded-3xl p-6 sm:p-8 text-white shadow-lg flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                <div>
                  <span className="px-3 py-1 rounded-full bg-white/15 text-xs font-semibold">{getRoleLabel(profile?.role)} Kabineti</span>
                  <h2 className="text-2xl font-extrabold mt-2">Xoş gəlmisiniz, {profile?.full_name}!</h2>
                  <p className="text-indigo-100 text-xs sm:text-sm mt-1">
                    {schools.find((s) => s.id === profile?.school_id)?.name || 'Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-lisey'}
                  </p>
                </div>
                <div className="flex flex-wrap gap-2">
                  <button onClick={() => setActiveView('my-classes')} className="px-4 py-2.5 rounded-xl bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold text-xs sm:text-sm transition">
                    KSQ / BSQ Daxil et
                  </button>
                  <button onClick={() => setActiveView('my-classes')} className="px-4 py-2.5 rounded-xl bg-white/15 hover:bg-white/25 text-white font-semibold text-xs sm:text-sm transition">
                    Siniflərim ({myClasses.length})
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Aktiv Siniflərim</p>
                  <p className="text-2xl font-extrabold text-indigo-600 mt-1">{myClasses.length}</p>
                </div>
                <div className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Məktəb Şagirdləri</p>
                  <p className="text-2xl font-extrabold text-emerald-600 mt-1">{visibleStudents.length}</p>
                </div>
                <div className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Yazılmış Summativ</p>
                  <p className="text-2xl font-extrabold text-amber-600 mt-1">{visibleSubmissions.length}</p>
                </div>
                <div className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Orta Bal</p>
                  <p className="text-2xl font-extrabold text-slate-900 mt-1">{avgScore}</p>
                </div>
              </div>

            </div>
          )}

          {/* YARIMİLLİK HESABLAMA (SOL MENYUDAN) */}
          {activeView === 'semester' && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-lg font-bold text-slate-900">Məktəb üzrə Yarımillik Qiymət Cədvəli</h2>
                  <p className="text-xs text-slate-500">BSQ varsa (KSQ orta × 0.4 + BSQ × 0.6), yoxdursa KSQ orta balı əsasında hesablanır</p>
                </div>
                <div className="flex gap-2">
                  <select value={semClass} onChange={(e) => setSemClass(e.target.value)} className="border rounded-xl px-3 py-1.5 text-xs bg-white">
                    {dynamicClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                  </select>
                  <select value={semSubject} onChange={(e) => setSemSubject(e.target.value)} className="border rounded-xl px-3 py-1.5 text-xs bg-white">
                    {sortedSubjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                  </select>
                  <button onClick={() => window.print()} className="no-print px-3 py-1.5 rounded-xl border text-xs font-semibold flex items-center gap-1.5 hover:bg-slate-50">
                    <Printer className="w-3.5 h-3.5" /> Çap / PDF
                  </button>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                      <th className="py-2.5 px-4">Şagird</th>
                      <th className="py-2.5 px-4">KSQ Orta</th>
                      <th className="py-2.5 px-4">BSQ</th>
                      <th className="py-2.5 px-4">Yarımillik Bal</th>
                      <th className="py-2.5 px-4 text-center">Yarımillik Qiymət</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {semRows.length ? semRows.map((r) => (
                      <tr key={r.student.id}>
                        <td className="py-2.5 px-4 font-medium">{r.student.full_name}</td>
                        <td className="py-2.5 px-4">{r.ksqAvg}</td>
                        <td className="py-2.5 px-4">{r.bsqVal}</td>
                        <td className="py-2.5 px-4 font-semibold">{r.semScore}</td>
                        <td className="py-2.5 px-4 text-center font-bold">{r.semGrade || '—'}</td>
                      </tr>
                    )) : <tr><td colSpan="5" className="py-6 text-center text-slate-400">Bu sinifdə şagird yoxdur.</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* KEYFİYYƏT VƏ KƏMİYYƏT FAİZİ */}
          {activeView === 'quality' && (() => {
            const valid = semRows.filter((r) => r.semGrade !== null);
            const t = valid.length;
            const c5 = valid.filter((r) => r.semGrade === 5).length;
            const c4 = valid.filter((r) => r.semGrade === 4).length;
            const c3 = valid.filter((r) => r.semGrade === 3).length;
            const c2 = valid.filter((r) => r.semGrade === 2).length;
            const qnt = t ? (((c3 + c4 + c5) / t) * 100).toFixed(1) : '0.0';
            const ql = t ? (((c4 + c5) / t) * 100).toFixed(1) : '0.0';
            return (
              <div className="space-y-5">
                <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <h2 className="text-lg font-bold text-slate-900">Sinif Keyfiyyət və Kəmiyyət Faizi</h2>
                      <p className="text-xs text-slate-500">Kəmiyyət: 3, 4, 5 alanlar • Keyfiyyət: 4 və 5 alanlar</p>
                    </div>
                    <div className="flex gap-2">
                      <select value={semClass} onChange={(e) => setSemClass(e.target.value)} className="border rounded-xl px-3 py-1.5 text-xs bg-white">
                        {dynamicClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                      </select>
                      <select value={semSubject} onChange={(e) => setSemSubject(e.target.value)} className="border rounded-xl px-3 py-1.5 text-xs bg-white">
                        {sortedSubjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                      </select>
                    </div>
                  </div>
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
                    <div className="p-4 rounded-xl bg-sky-50 text-sky-800">
                      <p className="text-xs font-semibold">Kəmiyyət Faizi</p>
                      <p className="text-2xl font-extrabold mt-1">{qnt}%</p>
                    </div>
                    <div className="p-4 rounded-xl bg-emerald-50 text-emerald-800">
                      <p className="text-xs font-semibold">Keyfiyyət Faizi</p>
                      <p className="text-2xl font-extrabold mt-1">{ql}%</p>
                    </div>
                    <div className="p-4 rounded-xl bg-indigo-50 text-indigo-800">
                      <p className="text-xs font-semibold">4 və 5 Alanlar</p>
                      <p className="text-2xl font-extrabold mt-1">{c4 + c5} / {t}</p>
                    </div>
                    <div className="p-4 rounded-xl bg-rose-50 text-rose-800">
                      <p className="text-xs font-semibold">2 Alanlar</p>
                      <p className="text-2xl font-extrabold mt-1">{c2}</p>
                    </div>
                  </div>
                </div>
              </div>
            );
          })()}

          {/* RƏHBƏRLİYƏ YAZ */}
          {activeView === 'support' && (
            <div className="space-y-5 max-w-3xl">
              <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                <h2 className="text-lg font-bold text-slate-900">Rəhbərliyə Bildiriş və Problem Yaz</h2>
                <form onSubmit={sendSupportMessage} className="space-y-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">Mövzu bölməsi</label>
                    <select value={msgCategory} onChange={(e) => setMsgCategory(e.target.value)} className="w-full border rounded-xl px-3.5 py-2 text-sm bg-white">
                      <option value="KSQ / BSQ kilidinin açılması">KSQ / BSQ kilidinin açılması</option>
                      <option value="Şagird siyahısı / UTİS xətası">Şagird siyahısı / UTİS xətası</option>
                      <option value="Fənn və ya sinif seçimi problemi">Fənn və ya sinif seçimi problemi</option>
                      <option value="Texniki nasazlıq">Texniki nasazlıq</option>
                      <option value="Təklif və ya digər müraciət">Təklif və ya digər müraciət</option>
                    </select>
                  </div>
                  <input value={msgTitle} onChange={(e) => setMsgTitle(e.target.value)} placeholder="Qısa başlıq (istəyə bağlı)" className="w-full border rounded-xl px-3.5 py-2 text-sm" />
                  <textarea required rows={3} value={msgBody} onChange={(e) => setMsgBody(e.target.value)} placeholder="Mövzu üzrə mesajınızı yazın..." className="w-full border rounded-xl px-3.5 py-2 text-sm" />
                  <button type="submit" className="px-5 py-2.5 rounded-xl bg-indigo-600 text-white text-sm font-semibold">Rəhbərliyə Göndər</button>
                </form>
              </div>
              <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-3">
                <h3 className="font-bold text-sm text-slate-900">Göndərdiyim Müraciətlər</h3>
                {myMessages.length ? myMessages.map((m) => (
                  <div key={m.id} className="p-3.5 rounded-xl border border-slate-200 space-y-1.5">
                    <div className="flex justify-between items-center">
                      <span className="font-semibold text-sm">{m.title}</span>
                      <span className={`px-2 py-0.5 rounded-full text-xs font-semibold ${m.status === 'resolved' ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-800'}`}>
                        {m.status === 'resolved' ? 'Həll edildi' : 'Baxılır'}
                      </span>
                    </div>
                    <p className="text-xs text-slate-600">{m.message}</p>
                    {m.admin_reply && <div className="p-2 rounded-lg bg-indigo-50 text-indigo-800 text-xs"><strong>Cavab:</strong> {m.admin_reply}</div>}
                  </div>
                )) : <p className="text-xs text-slate-400">Hələ müraciət göndərməmisiniz.</p>}
              </div>
            </div>
          )}

          {/* ŞƏXSİ MƏLUMATLAR */}
          {activeView === 'my-profile' && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm max-w-xl space-y-4">
              <h2 className="text-lg font-bold text-slate-900">Şəxsi Məlumatlar</h2>
              <form onSubmit={savePersonalInfo} className="space-y-4">
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Ad və Soyad</label>
                  <input required value={editFullName} onChange={(e) => setEditFullName(e.target.value)} className="w-full border border-slate-300 rounded-xl px-3.5 py-2 text-sm" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Mobil nömrə</label>
                  <input value={editPhone} onChange={(e) => setEditPhone(e.target.value)} className="w-full border border-slate-300 rounded-xl px-3.5 py-2 text-sm" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">E-poçt</label>
                  <input disabled value={profile?.email || ''} className="w-full border border-slate-200 bg-slate-50 rounded-xl px-3.5 py-2 text-sm text-slate-500" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Rol</label>
                  <input disabled value={getRoleLabel(profile?.role)} className="w-full border border-slate-200 bg-slate-50 rounded-xl px-3.5 py-2 text-sm font-semibold text-indigo-700" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Məktəb</label>
                  <input
                    disabled
                    value={schools.find((s) => s.id === (editSchoolId || profile?.school_id))?.name || 'Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-lisey'}
                    className="w-full border border-slate-200 bg-slate-50 rounded-xl px-3.5 py-2 text-xs font-semibold text-slate-700"
                  />
                </div>
                <button type="submit" className="px-5 py-2.5 rounded-xl bg-indigo-600 text-white text-sm font-semibold">Yadda Saxla</button>
              </form>
            </div>
          )}

          {/* SİNİFLƏRİM (AÇILAN MENYU + KLİKLƏNƏN SİNİF KARTLARI) */}
          {activeView === 'my-classes' && (
            <div className="space-y-6">
              <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                <h2 className="text-lg font-bold text-slate-900">Sinifini Seç və Aktiv Et</h2>
                <div className="flex flex-wrap gap-3 items-center">
                  <select value={classToAdd} onChange={(e) => setClassToAdd(e.target.value)} className="border border-slate-300 rounded-xl px-4 py-2.5 text-sm bg-white min-w-[200px]">
                    {dynamicClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                  </select>
                  <button type="button" onClick={addTeacherClassItem} className="px-5 py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold flex items-center gap-1.5">
                    <Plus className="w-4 h-4" /> Sinifi Aktiv Et
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
                <div>
                  <h3 className="text-base font-bold text-slate-900">Siniflərim</h3>
                  <p className="text-xs text-slate-500">Üzərinə kliklədikdə həmin sinfin şagird siyahısı və KSQ qiymət daxiletməsi açılır</p>
                </div>
                {editClasses.length ? (
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                    {editClasses.map((cls) => {
                      const stCount = visibleStudents.filter((s) => s.class_name === cls).length;
                      const m = cls.match(/^(\d+)(.*)$/);
                      return (
                        <div key={cls} className="rounded-2xl border border-slate-200 hover:border-indigo-400 bg-slate-50/50 p-4 flex items-center justify-between transition">
                          <button
                            type="button"
                            onClick={() => { setEntryClass(cls); setActiveView('ksq-entry'); }}
                            className="text-left flex-1"
                          >
                            <div className="flex items-center gap-2">
                              <span className="px-2.5 py-1 rounded-lg bg-indigo-600 text-white font-bold text-sm">{m ? m[1] : cls}</span>
                              {m && m[2] && <span className="px-2 py-0.5 rounded-lg bg-amber-100 text-amber-800 font-bold text-xs">{m[2]}</span>}
                              <span className="font-bold text-slate-900">{cls} sinfi</span>
                            </div>
                            <p className="text-xs text-slate-500 mt-1.5">{stCount} şagird • KSQ daxil et →</p>
                          </button>
                          <button type="button" onClick={() => removeTeacherClassItem(cls)} className="text-xs text-rose-600 hover:underline ml-2">Çıxar</button>
                        </div>
                      );
                    })}
                  </div>
                ) : (
                  <p className="text-sm text-slate-400">Hələ sinif seçməmisiniz. Yuxarıdakı menyudan sinif seçib aktiv edin.</p>
                )}
              </div>
            </div>
          )}

          {/* MÜƏLLİMİN FƏNNİ */}
          {activeView === 'my-subject' && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm max-w-md space-y-4">
              <h2 className="text-lg font-bold text-slate-900">Müəllimin Fənni</h2>
              <select value={editSubject} onChange={(e) => setEditSubject(e.target.value)} className="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm bg-white">
                {sortedSubjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
              </select>
              <button onClick={saveMySubject} className="px-5 py-2.5 rounded-xl bg-indigo-600 text-white text-sm font-semibold">Fənni Yadda Saxla</button>
            </div>
          )}

          {/* TƏSDİQ EDİLMİŞ KSQ-LƏR */}
          {activeView === 'confirmed-ksqs' && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
              <div>
                <h2 className="text-lg font-bold text-slate-900">Təsdiq Edilmiş KSQ və BSQ-lər</h2>
                <p className="text-xs text-slate-500">Təsdiq etdiyiniz qiymətləndirmələrin 24 saatlıq statusu və keçid</p>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                      <th className="py-3 px-4">Sinif</th>
                      <th className="py-3 px-4">Fənn</th>
                      <th className="py-3 px-4">Qiymətləndirmə</th>
                      <th className="py-3 px-4">Status</th>
                      <th className="py-3 px-4 text-right">Əməliyyat</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {submissions.filter((s) => s.teacher_id === profile?.id && s.confirmed_at).map((s) => {
                      const untilMs = s.unlocked_until ? new Date(s.unlocked_until).getTime() : 0;
                      const locked = nowMs > untilMs;
                      return (
                        <tr key={s.id}>
                          <td className="py-3 px-4 font-bold">{s.class_name}</td>
                          <td className="py-3 px-4">{s.subject}</td>
                          <td className="py-3 px-4">[{s.ksq_periods?.eval_type || 'KSQ'}] {s.ksq_periods?.title}</td>
                          <td className="py-3 px-4">
                            {locked
                              ? <span className="px-2.5 py-1 rounded-full bg-rose-100 text-rose-700 text-xs font-semibold">Kilidli</span>
                              : <span className="px-2.5 py-1 rounded-full bg-emerald-100 text-emerald-700 text-xs font-semibold">Açıq ({formatDuration(untilMs - nowMs)})</span>}
                          </td>
                          <td className="py-3 px-4 text-right">
                            <button
                              onClick={() => {
                                setEntrySubject(s.subject);
                                setEntryClass(s.class_name);
                                setEntryKsq(s.ksq_period_id);
                                setActiveView('ksq-entry');
                              }}
                              className="px-3 py-1 rounded-lg bg-indigo-50 text-indigo-700 text-xs font-semibold hover:bg-indigo-100"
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
          )}

          {/* KSQ / BSQ DAXİL ET */}
          {activeView === 'ksq-entry' && (
            <div className="space-y-4">
              <div className="no-print bg-white rounded-2xl border border-slate-200 p-5 shadow-sm grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div>
                  <label className="block text-xs font-semibold text-slate-500 uppercase mb-1">Fənn</label>
                  <select value={entrySubject} onChange={(e) => setEntrySubject(e.target.value)} className="w-full text-sm border border-slate-300 rounded-xl px-3 py-2 bg-white">
                    {sortedSubjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-500 uppercase mb-1">Sinif</label>
                  <select value={entryClass} onChange={(e) => setEntryClass(e.target.value)} className="w-full text-sm border border-slate-300 rounded-xl px-3 py-2 bg-white">
                    {(myClasses.length && !isAdmin ? myClasses.map((c) => c.class_name) : dynamicClasses).map((c) => (
                      <option key={c} value={c}>{c} sinfi</option>
                    ))}
                  </select>
                </div>
                <div>
                  <div className="flex items-center justify-between mb-1">
                    <label className="block text-xs font-semibold text-slate-500 uppercase">KSQ / BSQ Tarixi</label>
                    <button type="button" onClick={() => setShowTeacherKsqForm(!showTeacherKsqForm)} className="text-[11px] font-bold text-indigo-600 hover:underline">
                      + Yeni Tarix
                    </button>
                  </div>
                  <select value={entryKsq} onChange={(e) => setEntryKsq(e.target.value)} className="w-full text-sm border border-slate-300 rounded-xl px-3 py-2 bg-white">
                    {ksqPeriods.map((k) => <option key={k.id} value={k.id}>[{k.eval_type || 'KSQ'}] {k.title} ({k.ksq_date})</option>)}
                  </select>
                </div>
              </div>

              {showTeacherKsqForm && (
                <form onSubmit={addTeacherKsqDate} className="no-print bg-indigo-50/70 border border-indigo-200 rounded-2xl p-4 grid grid-cols-1 sm:grid-cols-5 gap-2.5 items-end">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">Növ</label>
                    <input disabled value="KSQ (BSQ rəhbərlik tərəfindən açılır)" className="w-full border rounded-xl px-2.5 py-2 text-xs bg-slate-100 text-slate-600" />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">Yarımil</label>
                    <select value={tKsqSem} onChange={(e) => setTKsqSem(e.target.value)} className="w-full border rounded-xl px-2.5 py-2 text-xs bg-white">
                      <option value="1">1-ci yarımil</option>
                      <option value="2">2-ci yarımil</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">Ad (məs: KSQ-2)</label>
                    <input required value={tKsqTitle} onChange={(e) => setTKsqTitle(e.target.value)} placeholder="KSQ-1" className="w-full border rounded-xl px-2.5 py-2 text-xs bg-white" />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">Tarix</label>
                    <input required type="date" value={tKsqDate} onChange={(e) => setTKsqDate(e.target.value)} className="w-full border rounded-xl px-2.5 py-2 text-xs bg-white" />
                  </div>
                  <button type="submit" className="px-3 py-2 rounded-xl bg-indigo-600 text-white text-xs font-semibold">Tarixi Əlavə Et</button>
                </form>
              )}

              {entryClass && (
                <div className={`no-print p-3.5 rounded-xl border text-sm flex items-center gap-2 ${isLocked ? 'bg-rose-50 border-rose-200 text-rose-800' : isConfirmed ? 'bg-emerald-50 border-emerald-200 text-emerald-800' : 'bg-indigo-50 border-indigo-200 text-indigo-800'}`}>
                  {isLocked ? <Lock className="w-4 h-4" /> : <Unlock className="w-4 h-4" />}
                  {isLocked
                    ? '24 saatlıq düzəliş müddəti bitib və cədvəl kilidlənib.'
                    : isConfirmed
                    ? `Təsdiqlənib! Düzəliş üçün qalan vaxt: ${formatDuration(unlockedUntilMs - nowMs)}`
                    : 'Balları daxil edib təsdiq etdikdən sonra 24 saat düzəliş imkanı veriləcək.'}
                </div>
              )}

              <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="p-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h3 className="font-bold text-slate-900">{entrySubject} — {entryClass} sinfi ({entryStudents.length} şagird)</h3>
                  </div>
                  <div className="no-print flex items-center gap-2">
                    <button onClick={() => window.print()} className="px-3 py-2 rounded-xl border border-slate-300 text-xs font-semibold flex items-center gap-1.5 hover:bg-slate-50">
                      <Printer className="w-4 h-4" /> Çap / PDF
                    </button>
                    <button onClick={() => saveScoresToDb(false)} disabled={isLocked || !entryClass} className="px-3.5 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold disabled:opacity-50">
                      Yadda Saxla (Qaralama)
                    </button>
                    <button onClick={() => saveScoresToDb(true)} disabled={isLocked || !entryClass} className="px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs sm:text-sm font-semibold disabled:opacity-50 flex items-center gap-1.5">
                      <CheckCircle2 className="w-4 h-4" /> {isConfirmed ? 'Düzəlişi Saxla' : 'Təsdiq Et (24 saat)'}
                    </button>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="bg-slate-50 border-b text-xs text-slate-600 uppercase">
                        <th className="py-3 px-4">№</th>
                        <th className="py-3 px-4">UTİS Kodu</th>
                        <th className="py-3 px-4">Şagird</th>
                        <th className="py-3 px-4">Qaib</th>
                        <th className="py-3 px-4">Bal (0–100)</th>
                        <th className="py-3 px-4 text-center">Qiymət</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y">
                      {entryStudents.map((st, idx) => {
                        const row = scoresMap[st.id] || { score: '', is_absent: false };
                        const grade = row.is_absent ? null : calculateGrade(row.score);
                        return (
                          <tr key={st.id}>
                            <td className="py-2.5 px-4 text-slate-500">{idx + 1}</td>
                            <td className="py-2.5 px-4 font-mono text-xs">{st.utis_code}</td>
                            <td className="py-2.5 px-4 font-medium">{st.full_name}</td>
                            <td className="py-2.5 px-4">
                              <input
                                type="checkbox"
                                disabled={isLocked}
                                checked={row.is_absent}
                                onChange={(e) => setScoresMap({
                                  ...scoresMap,
                                  [st.id]: { score: e.target.checked ? '' : row.score, is_absent: e.target.checked }
                                })}
                              />
                            </td>
                            <td className="py-2.5 px-4">
                              <input
                                type="number"
                                min="0"
                                max="100"
                                disabled={isLocked || row.is_absent}
                                value={row.is_absent ? '' : row.score}
                                placeholder={row.is_absent ? 'Qaib' : '0–100'}
                                onChange={(e) => setScoresMap({
                                  ...scoresMap,
                                  [st.id]: { score: e.target.value, is_absent: false }
                                })}
                                className="w-24 border border-slate-300 rounded-lg px-2.5 py-1.5 font-semibold disabled:bg-slate-100"
                              />
                            </td>
                            <td className="py-2.5 px-4 text-center font-bold">
                              {row.is_absent
                                ? <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-500 text-xs">Qaib</span>
                                : grade ? <span className="px-2.5 py-1 rounded-lg bg-indigo-50 text-indigo-700">{grade}</span> : '—'}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* XİDMƏTLƏR (YALNIZ RƏHBƏRLİYİN YERLƏŞDİRDİYİ XİDMƏTLƏR) */}
          {activeView === 'services' && (
            <div className="space-y-5">
              <div>
                <h2 className="text-lg font-bold text-slate-900">Xidmətlər və Əlavə Alətlər</h2>
                <p className="text-xs text-slate-500">Rəhbərlik tərəfindən yerləşdirilmiş elektron xidmətlər</p>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                {servicesList.length ? servicesList.map((sv) => (
                  <div key={sv.id} className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col justify-between gap-3">
                    <div>
                      <span className="text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700">{sv.category}</span>
                      <h3 className="font-bold text-slate-900 mt-2">{sv.title}</h3>
                      <p className="text-xs text-slate-500 mt-1">{sv.description}</p>
                    </div>
                    <div className="flex items-center justify-between pt-2 border-t border-slate-100">
                      {sv.url ? (
                        <a href={sv.url} target="_blank" rel="noreferrer" className="text-xs font-semibold text-indigo-600 hover:underline flex items-center gap-1">
                          Keçid et <ExternalLink className="w-3.5 h-3.5" />
                        </a>
                      ) : <span className="text-xs text-slate-400">Daxili xidmət</span>}
                    </div>
                  </div>
                )) : <p className="text-sm text-slate-400">Hələ xidmət əlavə edilməyib.</p>}
              </div>
            </div>
          )}

        </main>
      </div>
    </div>
  );
}
