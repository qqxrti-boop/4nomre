'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase, formatDuration } from '../../lib/supabase';
import {
  DEFAULT_RULES,
  calculateGradeWithRules,
  computeSemesterResult,
  computeStudentDevelopmentMap,
} from '../../lib/analytics';
import {
  LayoutDashboard, Layers, ClipboardEdit, CheckCircle2, FileCheck2,
  Calculator, CalendarRange, BarChart3, Target, Bell, User,
  LogOut, RefreshCw, Lock, Unlock, Plus, Printer, Download,
  Wifi, WifiOff, Cloud, AlertCircle, Shield, ArrowLeft, ExternalLink, Award, Eye, Menu, X,
} from 'lucide-react';

const STANDARD_CLASSES = [
  '2a','2b','3a','3b','4a','4b','5a','5b','6a','6b',
  '7a','7b','8a','8b','9a','9b','10a','10b','11a','11b',
];

const MENU_ITEMS = [
  { id: 'overview', label: 'Ana səhifə', icon: LayoutDashboard },
  { id: 'classes', label: 'Sinif və fənn seç', icon: Layers },
  { id: 'ksq_entry', label: 'KSQ / BSQ daxil et', icon: ClipboardEdit },
  { id: 'my_ksq', label: 'Mənim KSQ nəticələrim', icon: CheckCircle2 },
  { id: 'semester', label: 'Yarımillik nəticələr', icon: Calculator },
  { id: 'annual', label: 'İllik nəticələr', icon: CalendarRange },
  { id: 'analysis', label: 'Nəticələrin təhlili', icon: BarChart3 },
  { id: 'tasks', label: 'İnkişaf tapşırıqlarım', icon: Target },
  { id: 'notifications', label: 'Bildirişlər', icon: Bell },
  { id: 'profile', label: 'Profilim', icon: User },
];

function isSplitAllowedSubject(subjectName = '') {
  return /(xarici dil|ingilis|rus dili|alman|frans|ərəb|fars|ispan|fiziki tərbiyə|bədən tərbiyəsi)/i.test(subjectName);
}

export default function TeacherDashboard() {
  const router = useRouter();
  const [loading, setLoading] = useState(true);
  const [refreshing, setRefreshing] = useState(false);
  const [profile, setProfile] = useState(null);
  const [isViewAs, setIsViewAs] = useState(false);
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [activeTab, setActiveTab] = useState('overview');
  const [nowMs, setNowMs] = useState(Date.now());

  const [school, setSchool] = useState(null);
  const [rules, setRules] = useState(DEFAULT_RULES);
  const [subjects, setSubjects] = useState([]);
  const [schoolClasses, setSchoolClasses] = useState([]);
  const [students, setStudents] = useState([]);
  const [ksqPeriods, setKsqPeriods] = useState([]);
  const [myClasses, setMyClasses] = useState([]);
  const [allTeacherClasses, setAllTeacherClasses] = useState([]);
  const [submissions, setSubmissions] = useState([]);
  const [myScores, setMyScores] = useState([]);
  const [plans, setPlans] = useState([]);
  const [observations, setObservations] = useState([]);
  const [practices, setPractices] = useState([]);
  const [notifications, setNotifications] = useState([]);
  const [myMessages, setMyMessages] = useState([]);
  const [servicesList, setServicesList] = useState([]);

  // Score entry state (shared for KSQ & BSQ)
  const [entrySubject, setEntrySubject] = useState('');
  const [entryClass, setEntryClass] = useState('');
  const [entryPeriodId, setEntryPeriodId] = useState('');
  const [currentSubmission, setCurrentSubmission] = useState(null);
  const [scoresMap, setScoresMap] = useState({});
  const [prevScoresMap, setPrevScoresMap] = useState({});
  const [syncStatus, setSyncStatus] = useState('saved'); // 'saved' | 'saving' | 'error' | 'offline' | 'pending'
  const [showConfirmModal, setShowConfirmModal] = useState(false);
  const autoSaveTimerRef = useRef(null);

  // Add KSQ/BSQ date
  const [showKsqForm, setShowKsqForm] = useState(false);
  const [tKsqTitle, setTKsqTitle] = useState('');
  const [tKsqDate, setTKsqDate] = useState('');
  const [tKsqSem, setTKsqSem] = useState('1');

  // Semester & Annual filters
  const [semClass, setSemClass] = useState('');
  const [semSubject, setSemSubject] = useState('');
  const [semNumber, setSemNumber] = useState('1');

  // Analysis student map
  const [selectedStudentId, setSelectedStudentId] = useState('');

  // Profile & Class management
  const [editFullName, setEditFullName] = useState('');
  const [editPhone, setEditPhone] = useState('');
  const [editSubject, setEditSubject] = useState('');
  const [newClassSubject, setNewClassSubject] = useState('');
  const [newClassName, setNewClassName] = useState('5a');
  const [selectedSubjects, setSelectedSubjects] = useState([]);
  const [selectedClasses, setSelectedClasses] = useState([]);
  const [classesLocked, setClassesLocked] = useState(false);

  // Forms: support message & successful practice
  const [msgCategory, setMsgCategory] = useState('KSQ / BSQ kilidinin açılması');
  const [msgTitle, setMsgTitle] = useState('');
  const [msgBody, setMsgBody] = useState('');
  const [practiceForm, setPracticeForm] = useState({ title: '', subject: '', class_name: '', description: '', impact_summary: '' });

  const [toast, setToast] = useState(null);
  const showToast = (msg, type = 'success') => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3500);
  };

  useEffect(() => {
    init();
    const timer = setInterval(() => setNowMs(Date.now()), 1000);
    const handleOnline = () => {
      flushOfflineQueue();
    };
    const handleOffline = () => setSyncStatus('offline');
    if (typeof window !== 'undefined') {
      window.addEventListener('online', handleOnline);
      window.addEventListener('offline', handleOffline);
    }
    return () => {
      clearInterval(timer);
      if (typeof window !== 'undefined') {
        window.removeEventListener('online', handleOnline);
        window.removeEventListener('offline', handleOffline);
      }
    };
  }, []);

  async function init() {
    const { data: { session } } = await supabase.auth.getSession();
    if (!session) { router.push('/'); return; }

    const { data: prof } = await supabase
      .from('profiles')
      .select('*, schools(*)')
      .eq('id', session.user.id)
      .maybeSingle();

    if (!prof || prof.is_active === false) {
      await supabase.auth.signOut();
      router.push('/');
      return;
    }

    const params = typeof window !== 'undefined' ? new URLSearchParams(window.location.search) : null;
    const viewAsParam = params?.get('viewAs') === 'teacher';

    if (prof.role === 'administrator' && viewAsParam) {
      setIsViewAs(true);
    } else if (prof.role === 'administrator') {
      router.replace('/admin');
      return;
    } else if (prof.role === 'director') {
      router.replace('/director');
      return;
    } else if (prof.role === 'deputy') {
      router.replace('/deputy');
      return;
    }

    setProfile(prof);
    setSchool(prof.schools);
    setEditFullName(prof.full_name || '');
    setEditPhone(prof.phone || '');
    setEditSubject(prof.subject || '');
    await refreshAll(prof);
    setLoading(false);
    flushOfflineQueue(prof);
  }

  async function refreshAll(profObj = profile) {
    if (!profObj) return;
    setRefreshing(true);
    const sid = profObj.school_id;

    const [
      { data: rulesData },
      { data: subjData },
      { data: scClsData },
      { data: studData },
      { data: periodData },
      { data: tcData },
      { data: subData },
      { data: scData },
      { data: planData },
      { data: obsData },
      { data: pracData },
      { data: notifData },
      { data: msgData },
      { data: svcData },
    ] = await Promise.all([
      supabase.from('system_rules').select('*').eq('school_id', sid).maybeSingle(),
      supabase.from('subjects').select('*').order('name'),
      supabase.from('school_classes').select('*').eq('school_id', sid).order('grade_level').order('section_index'),
      supabase.from('students').select('*').eq('school_id', sid).order('class_name').order('full_name'),
      supabase.from('ksq_periods').select('*').eq('school_id', sid).order('ksq_date'),
      supabase.from('teacher_classes').select('*'),
      supabase.from('ksq_submissions').select('*, ksq_periods(title, ksq_date, eval_type, semester)').eq('teacher_id', profObj.id).order('confirmed_at', { ascending: false }),
      supabase.from('ksq_scores').select('*, students(full_name, class_name), ksq_submissions!inner(teacher_id, subject, class_name, ksq_period_id, confirmed_at, unlocked_until, ksq_periods(title, ksq_date, eval_type, semester))').eq('ksq_submissions.teacher_id', profObj.id),
      supabase.from('development_plans').select('*').eq('school_id', sid).order('created_at', { ascending: false }),
      supabase.from('lesson_observations').select('*, observer:profiles!lesson_observations_observer_id_fkey(full_name)').eq('teacher_id', profObj.id).order('observation_date', { ascending: false }),
      supabase.from('successful_practices').select('*').eq('author_id', profObj.id).order('created_at', { ascending: false }),
      supabase.from('notifications').select('*').eq('school_id', sid).order('created_at', { ascending: false }).limit(50),
      supabase.from('support_messages').select('*').eq('sender_id', profObj.id).order('created_at', { ascending: false }),
      supabase.from('services').select('*').order('created_at', { ascending: false }),
    ]);

    if (rulesData) setRules({ ...DEFAULT_RULES, ...rulesData });
    setSubjects(subjData || []);
    setSchoolClasses(scClsData || []);
    setStudents(studData || []);
    let finalPeriods = periodData || [];
    if (sid && !finalPeriods.some((p) => /ksq\s*[- ]?1/i.test(p.title))) {
      const todayStr = new Date().toISOString().slice(0, 10);
      const { data: insertedDefaults } = await supabase
        .from('ksq_periods')
        .insert([
          { school_id: sid, title: 'KSQ 1', ksq_date: todayStr, eval_type: 'KSQ', semester: 1 },
          { school_id: sid, title: 'KSQ 2', ksq_date: todayStr, eval_type: 'KSQ', semester: 1 },
        ])
        .select();
      if (insertedDefaults?.length) finalPeriods = [...finalPeriods, ...insertedDefaults];
    }
    setKsqPeriods(finalPeriods);
    const allTc = tcData || [];
    setAllTeacherClasses(allTc);
    const myTcOnly = allTc.filter((c) => c.teacher_id === profObj.id);
    setMyClasses(myTcOnly);
    setSubmissions(subData || []);
    setMyScores(scData || []);
    setPlans(planData || []);
    setObservations(obsData || []);
    setPractices(pracData || []);
    setNotifications((notifData || []).filter((n) => !n.recipient_id || n.recipient_id === profObj.id || n.recipient_role === 'teacher' || n.recipient_role === 'all'));
    setMyMessages(msgData || []);
    setServicesList(svcData || []);

    const tcList = myTcOnly;
    const firstSubj = tcList[0]?.subject || '';
    const firstCls = tcList[0]?.class_name || '';
    setEntrySubject((prev) => (tcList.some((c) => c.subject === prev) ? prev : firstSubj));
    setEntryClass((prev) => (tcList.some((c) => c.class_name === prev) ? prev : firstCls));
    setSemSubject((prev) => (tcList.some((c) => c.subject === prev) ? prev : firstSubj));
    setSemClass((prev) => (tcList.some((c) => c.class_name === prev) ? prev : firstCls));
    if (!newClassSubject) setNewClassSubject(firstSubj || profObj.subject || subjData?.[0]?.name || '');
    if (typeof window !== 'undefined') {
      const storedLock = localStorage.getItem(`quba04_teacher_classes_locked_${profObj.id}`) === '1';
      const hasAssigned = Array.isArray(profObj.assigned_classes) && profObj.assigned_classes.length > 0;
      setClassesLocked(storedLock || hasAssigned);
    }
    setRefreshing(false);
  }

  const selectedPeriodObj = ksqPeriods.find((p) => p.id === entryPeriodId) || ksqPeriods[0] || null;
  const entryModeType = selectedPeriodObj?.eval_type || 'KSQ';
  const filteredPeriods = ksqPeriods;

  useEffect(() => {
    if (activeTab === 'ksq_entry' && filteredPeriods.length > 0) {
      const stillValid = filteredPeriods.some((p) => p.id === entryPeriodId);
      if (!stillValid) setEntryPeriodId(filteredPeriods[0].id);
    }
  }, [activeTab, ksqPeriods.length]);

  async function updatePeriodDate(periodId, newDate) {
    if (!periodId || !newDate) return;
    const { error } = await supabase.from('ksq_periods').update({ ksq_date: newDate }).eq('id', periodId);
    if (error) { showToast(error.message, 'error'); return; }
    setKsqPeriods((prev) => prev.map((p) => (p.id === periodId ? { ...p, ksq_date: newDate } : p)));
    showToast('Tarix yeniləndi');
  }

  useEffect(() => {
    if (profile && entrySubject && entryClass && entryPeriodId) {
      loadCurrentSubmission();
    }
  }, [profile?.id, entrySubject, entryClass, entryPeriodId]);

  async function loadCurrentSubmission() {
    const { data: sub } = await supabase
      .from('ksq_submissions')
      .select('*')
      .eq('teacher_id', profile.id)
      .eq('subject', entrySubject)
      .eq('class_name', entryClass)
      .eq('ksq_period_id', entryPeriodId)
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
    setSyncStatus(typeof navigator !== 'undefined' && !navigator.onLine ? 'offline' : 'saved');
  }

  function isSubmissionLocked(sub) {
    if (!sub || !sub.confirmed_at) return false;
    if (!sub.unlocked_until) return true;
    return new Date(sub.unlocked_until).getTime() <= nowMs;
  }

  const locked = isSubmissionLocked(currentSubmission);
  const remainingMs = currentSubmission?.unlocked_until
    ? new Date(currentSubmission.unlocked_until).getTime() - nowMs
    : 0;

  // Auto-save handler with offline queue
  function updateStudentScore(studentId, field, value) {
    if (locked || !isAllowedEntryPair) return;
    setScoresMap((prev) => {
      const curr = prev[studentId] || { score: '', is_absent: false };
      let cleanVal = value;
      if (field === 'score' && value !== '') {
        const num = Number(value);
        if (!Number.isNaN(num)) cleanVal = String(Math.max(0, Math.min(100, num)));
      }
      const nextItem = { ...curr, [field]: cleanVal };
      if (field === 'is_absent' && value === true) nextItem.score = '';
      const next = { ...prev, [studentId]: nextItem };

      if (autoSaveTimerRef.current) clearTimeout(autoSaveTimerRef.current);
      setSyncStatus(typeof navigator !== 'undefined' && !navigator.onLine ? 'offline' : 'saving');
      autoSaveTimerRef.current = setTimeout(() => {
        persistScores(next, false);
      }, 750);

      return next;
    });
  }

  function queueOfflineSave(payload) {
    try {
      const raw = localStorage.getItem('quba04_offline_scores_queue');
      const queue = raw ? JSON.parse(raw) : [];
      queue.push({ ...payload, queuedAt: Date.now() });
      localStorage.setItem('quba04_offline_scores_queue', JSON.stringify(queue));
      setSyncStatus('pending');
    } catch {
      setSyncStatus('error');
    }
  }

  async function flushOfflineQueue(profObj = profile) {
    if (typeof window === 'undefined' || !navigator.onLine || !profObj) return;
    const raw = localStorage.getItem('quba04_offline_scores_queue');
    if (!raw) return;
    try {
      const queue = JSON.parse(raw);
      if (!Array.isArray(queue) || queue.length === 0) return;
      for (const item of queue) {
        await executeScoreUpsert(item.teacherId, item.schoolId, item.subject, item.className, item.periodId, item.scoresMap, item.prevScoresMap, false);
      }
      localStorage.removeItem('quba04_offline_scores_queue');
      setSyncStatus('saved');
      showToast('Oflayn saxlanılmış ballar sinxronizasiya edildi');
      refreshAll(profObj);
    } catch {
      setSyncStatus('error');
    }
  }

  async function executeScoreUpsert(teacherId, schoolId, subject, className, periodId, mapSnapshot, prevSnapshot, shouldConfirm) {
    let subId = currentSubmission?.id;
    const nowIso = new Date().toISOString();
    const unlockIso = new Date(Date.now() + 24 * 60 * 60 * 1000).toISOString();

    const { data: existingSub } = await supabase
      .from('ksq_submissions')
      .select('id, confirmed_at, unlocked_until')
      .eq('teacher_id', teacherId)
      .eq('subject', subject)
      .eq('class_name', className)
      .eq('ksq_period_id', periodId)
      .maybeSingle();

    if (existingSub) {
      subId = existingSub.id;
      if (shouldConfirm) {
        const { error } = await supabase
          .from('ksq_submissions')
          .update({
            confirmed_at: nowIso,
            unlocked_until: existingSub.unlocked_until || unlockIso,
          })
          .eq('id', subId);
        if (error) throw error;
      }
    } else {
      const { data: inserted, error } = await supabase
        .from('ksq_submissions')
        .insert({
          teacher_id: teacherId,
          school_id: schoolId,
          subject,
          class_name: className,
          ksq_period_id: periodId,
          confirmed_at: shouldConfirm ? nowIso : null,
          unlocked_until: shouldConfirm ? unlockIso : null,
        })
        .select('id')
        .single();
      if (error) throw error;
      subId = inserted.id;
    }

    const classStudents = students.filter((s) => s.class_name === className);
    const upsertRows = [];
    const auditRows = [];

    for (const st of classStudents) {
      const entry = mapSnapshot[st.id];
      if (!entry) continue;
      const isAbsent = Boolean(entry.is_absent);
      const rawScore = entry.score === '' || entry.score === null || entry.score === undefined ? null : Number(entry.score);
      if (!isAbsent && rawScore === null) continue;
      if (!isAbsent && (isNaN(rawScore) || rawScore < 0 || rawScore > 100)) continue;

      upsertRows.push({
        submission_id: subId,
        student_id: st.id,
        score: isAbsent ? null : Math.round(rawScore),
        is_absent: isAbsent,
      });

      const prevVal = prevSnapshot[st.id] ?? null;
      const nextVal = isAbsent ? null : Math.round(rawScore);
      if (prevVal !== nextVal) {
        auditRows.push({
          submission_id: subId,
          student_id: st.id,
          changed_by: teacherId,
          old_score: prevVal,
          new_score: nextVal,
          action_type: shouldConfirm ? 'confirm' : 'autosave',
        });
      }
    }

    if (upsertRows.length > 0) {
      const { error: upErr } = await supabase.from('ksq_scores').upsert(upsertRows, { onConflict: 'submission_id,student_id' });
      if (upErr) throw upErr;
    }
    if (auditRows.length > 0) {
      await supabase.from('score_audit_logs').insert(auditRows);
    }
    return subId;
  }

  async function persistScores(mapSnapshot = scoresMap, shouldConfirm = false) {
    if (!profile || !entrySubject || !entryClass || !entryPeriodId) return;
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      queueOfflineSave({
        teacherId: profile.id,
        schoolId: profile.school_id,
        subject: entrySubject,
        className: entryClass,
        periodId: entryPeriodId,
        scoresMap: mapSnapshot,
        prevScoresMap,
      });
      return;
    }
    setSyncStatus('saving');
    try {
      await executeScoreUpsert(profile.id, profile.school_id, entrySubject, entryClass, entryPeriodId, mapSnapshot, prevScoresMap, shouldConfirm);
      setSyncStatus('saved');
      if (shouldConfirm) {
        showToast('Qiymətləndirmə yekun təsdiqləndi (24 saat redaktə pəncərəsi aktivdir)');
        setShowConfirmModal(false);
        await loadCurrentSubmission();
        await refreshAll();
      }
    } catch (err) {
      setSyncStatus('error');
      if (shouldConfirm) showToast(err.message || 'Xəta baş verdi', 'error');
    }
  }

  async function addTeacherKsqDate(e) {
    e.preventDefault();
    if (!tKsqTitle.trim() || !tKsqDate) { showToast('Ad və tarixi daxil edin', 'error'); return; }
    const { data, error } = await supabase
      .from('ksq_periods')
      .insert({
        school_id: profile.school_id,
        title: tKsqTitle.trim(),
        ksq_date: tKsqDate,
        eval_type: entryModeType,
        semester: Number(tKsqSem),
      })
      .select()
      .single();
    if (error) { showToast(error.message, 'error'); return; }
    showToast(`${entryModeType} tarixi əlavə edildi`);
    setTKsqTitle('');
    setTKsqDate('');
    setShowKsqForm(false);
    await refreshAll();
    if (data?.id) setEntryPeriodId(data.id);
  }

  function toggleSelectedSubject(subjName) {
    if (classesLocked) return;
    setSelectedSubjects((prev) => prev.includes(subjName) ? prev.filter((s) => s !== subjName) : [...prev, subjName]);
  }

  function toggleSelectedClass(clsName) {
    if (classesLocked) return;
    setSelectedClasses((prev) => prev.includes(clsName) ? prev.filter((c) => c !== clsName) : [...prev, clsName]);
  }

  async function addTeacherClassPair(e) {
    e.preventDefault();
    if (classesLocked) { showToast('Seçiminiz kilidlənib, dəyişiklik edə bilməzsiniz', 'error'); return; }
    if (!selectedSubjects.length || !selectedClasses.length) {
      showToast('Ən azı bir fənn və bir sinif seçin', 'error');
      return;
    }
    const existingKeys = new Set(myClasses.map((tc) => `${tc.subject}__${tc.class_name}`));
    const takenByOthers = new Set(
      allTeacherClasses
        .filter((tc) => tc.teacher_id !== profile.id && !isSplitAllowedSubject(tc.subject))
        .map((tc) => `${tc.subject}__${tc.class_name}`)
    );
    const toInsert = [];
    const blocked = [];
    selectedSubjects.forEach((subj) => {
      selectedClasses.forEach((cls) => {
        const key = `${subj}__${cls}`;
        if (existingKeys.has(key)) return;
        if (takenByOthers.has(key)) {
          blocked.push(`${cls} (${subj})`);
          return;
        }
        toInsert.push({ teacher_id: profile.id, subject: subj, class_name: cls });
      });
    });
    if (!toInsert.length) {
      showToast(
        blocked.length
          ? `Bu sinif və fənlər artıq başqa müəllimlər tərəfindən tutulub: ${blocked.join(', ')}`
          : 'Seçilmiş fənn və siniflər artıq əlavə edilib',
        'error'
      );
      return;
    }
    const { error } = await supabase.from('teacher_classes').insert(toInsert);
    if (error) { showToast(error.message, 'error'); return; }
    showToast(
      blocked.length
        ? `${toInsert.length} cütlük əlavə edildi. Tutulduğu üçün əlavə olunmadı: ${blocked.join(', ')}`
        : `${toInsert.length} fənn-sinif cütlüyü əlavə edildi`
    );
    setSelectedSubjects([]);
    setSelectedClasses([]);
    refreshAll();
  }

  function lockTeacherClasses() {
    if (!myClasses.length) { showToast('Əvvəlcə ən azı bir fənn və sinif əlavə edin', 'error'); return; }
    if (typeof window !== 'undefined') {
      localStorage.setItem(`quba04_teacher_classes_locked_${profile.id}`, '1');
    }
    setClassesLocked(true);
    showToast('Fənn və sinif seçiminiz təsdiqləndi və kilidləndi');
  }

  async function removeTeacherClassPair(id) {
    if (classesLocked) { showToast('Seçiminiz kilidlənib, silmək mümkün deyil', 'error'); return; }
    const { error } = await supabase.from('teacher_classes').delete().eq('id', id);
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Sinif-fənn əlaqəsi silindi');
    refreshAll();
  }

  async function saveProfile(e) {
    e.preventDefault();
    const { error } = await supabase
      .from('profiles')
      .update({ full_name: editFullName.trim(), phone: editPhone.trim(), subject: editSubject })
      .eq('id', profile.id);
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Profil məlumatları yeniləndi');
    refreshAll();
  }

  async function handlePlanStatus(planId, status) {
    const { error } = await supabase.from('development_plans').update({ status, updated_at: new Date().toISOString() }).eq('id', planId);
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Tapşırıq statusu yeniləndi');
    refreshAll();
  }

  async function submitPractice(e) {
    e.preventDefault();
    if (!practiceForm.title.trim()) { showToast('Başlıq daxil edin', 'error'); return; }
    const { error } = await supabase.from('successful_practices').insert({
      school_id: profile.school_id,
      author_id: profile.id,
      title: practiceForm.title.trim(),
      subject: practiceForm.subject || editSubject || null,
      class_name: practiceForm.class_name || null,
      description: practiceForm.description,
      impact_summary: practiceForm.impact_summary,
      status: 'pending',
    });
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Uğurlu təcrübə təqdim edildi');
    setPracticeForm({ title: '', subject: '', class_name: '', description: '', impact_summary: '' });
    refreshAll();
  }

  async function sendSupportMsg(e) {
    e.preventDefault();
    if (!msgTitle.trim() || !msgBody.trim()) { showToast('Başlıq və mətn daxil edin', 'error'); return; }
    const { error } = await supabase.from('support_messages').insert({
      sender_id: profile.id,
      school_id: profile.school_id,
      category: msgCategory,
      title: msgTitle.trim(),
      message: msgBody.trim(),
    });
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Mesaj rəhbərliyə göndərildi');
    setMsgTitle('');
    setMsgBody('');
    refreshAll();
  }

  // Derived lists
  const myClassNames = [...new Set(myClasses.map((c) => c.class_name))].sort((a, b) => a.localeCompare(b, 'az', { numeric: true }));
  const mySubjects = [...new Set(myClasses.map((c) => c.subject).filter(Boolean))];
  const allowedEntryClasses = myClasses.filter((c) => c.subject === entrySubject).map((c) => c.class_name).sort((a, b) => a.localeCompare(b, 'az', { numeric: true }));
  const allowedSemClasses = myClasses.filter((c) => c.subject === semSubject).map((c) => c.class_name).sort((a, b) => a.localeCompare(b, 'az', { numeric: true }));
  const isAllowedEntryPair = myClasses.some((tc) => tc.subject === entrySubject && tc.class_name === entryClass);
  const availableClasses = schoolClasses.length ? schoolClasses.map((c) => c.class_name) : STANDARD_CLASSES;

  const entryStudents = students.filter((s) => s.class_name === entryClass);
  const gradedEntryList = entryStudents.filter((s) => {
    const e = scoresMap[s.id];
    return e && !e.is_absent && e.score !== '' && e.score !== null && e.score !== undefined;
  });
  const absentEntryList = entryStudents.filter((s) => scoresMap[s.id]?.is_absent);
  const entryAvg = gradedEntryList.length
    ? (gradedEntryList.reduce((acc, s) => acc + Number(scoresMap[s.id].score), 0) / gradedEntryList.length).toFixed(1)
    : '—';

  const myGradedScores = myScores.filter((s) => !s.is_absent && s.score !== null && s.score !== undefined);
  const overallAvg = myGradedScores.length
    ? (myGradedScores.reduce((a, b) => a + Number(b.score), 0) / myGradedScores.length).toFixed(1)
    : '—';

  // Semester & Annual computation
  const semStudents = students.filter((s) => s.class_name === semClass);
  function getStudentSemesterData(studentId, semesterNum) {
    const stScores = myScores.filter((sc) =>
      sc.student_id === studentId &&
      sc.ksq_submissions?.subject === semSubject &&
      sc.ksq_submissions?.class_name === semClass &&
      Number(sc.ksq_submissions?.ksq_periods?.semester || 1) === Number(semesterNum) &&
      !sc.is_absent &&
      sc.score !== null
    );
    const ksqVals = stScores.filter((sc) => (sc.ksq_submissions?.ksq_periods?.eval_type || 'KSQ') === 'KSQ').map((sc) => Number(sc.score));
    const bsqItem = stScores.find((sc) => sc.ksq_submissions?.ksq_periods?.eval_type === 'BSQ');
    return computeSemesterResult(ksqVals, bsqItem ? Number(bsqItem.score) : null, rules);
  }

  function exportSemesterExcel(isAnnual = false) {
    const rows = semStudents.map((st, idx) => {
      if (!isAnnual) {
        const res = getStudentSemesterData(st.id, semNumber);
        return {
          '№': idx + 1,
          'Şagird': st.full_name,
          'KSQ orta': res.ksqAvg ?? '—',
          'BSQ': res.bsqVal ?? '—',
          'Yarımillik bal': res.semScore ?? '—',
          'Qiymət': res.semGrade ?? '—',
          'Qeyd': res.formulaText,
        };
      }
      const s1 = getStudentSemesterData(st.id, 1);
      const s2 = getStudentSemesterData(st.id, 2);
      const annScore = s1.semScore !== null && s2.semScore !== null
        ? Math.round((s1.semScore + s2.semScore) / 2)
        : (s1.semScore ?? s2.semScore);
      const annGrade = annScore !== null ? calculateGradeWithRules(annScore, rules) : null;
      return {
        '№': idx + 1,
        'Şagird': st.full_name,
        'I Yarımil': s1.semScore ?? '—',
        'II Yarımil': s2.semScore ?? '—',
        'İllik bal': annScore ?? '—',
        'İllik qiymət': annGrade ?? '—',
        'Status': s1.semScore !== null && s2.semScore !== null ? 'Tam' : 'Natamam',
      };
    });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), isAnnual ? 'İllik' : `Yarımil_${semNumber}`);
    XLSX.writeFile(wb, `${semClass}_${semSubject}_${isAnnual ? 'Illik' : `Yarimil_${semNumber}`}.xlsx`);
    showToast('Excel faylı endirildi');
  }

  // Teacher-scoped student development map
  const analysisStudents = students.filter((s) => myClassNames.includes(s.class_name));
  const activeStudentId = selectedStudentId || analysisStudents[0]?.id || '';
  const activeStudentObj = analysisStudents.find((s) => s.id === activeStudentId) || null;
  const studentMap = activeStudentObj ? computeStudentDevelopmentMap(activeStudentObj, myScores, rules) : null;

  // Teacher tasks
  const myTasks = plans.filter((p) => !p.class_name || myClassNames.includes(p.class_name));

  if (loading) {
    return (
      <div className="min-h-screen bg-[#F4F7FB] flex items-center justify-center">
        <div className="text-center space-y-3">
          <div className="w-10 h-10 border-4 border-[#3478DB] border-t-transparent rounded-full animate-spin mx-auto" />
          <p className="text-sm font-medium text-[#172B4D]">Müəllim kabineti yüklənir...</p>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#F4F7FB] text-[#172B4D] flex flex-col">
      {isViewAs && (
        <div className="bg-[#172B4D] text-white px-4 py-2.5 flex items-center justify-between text-xs font-medium print:hidden">
          <div className="flex items-center gap-2">
            <Shield className="w-4 h-4 text-[#159B75]" />
            <span>İdarəetmə Baxışı Aktivdir: Hazırda <strong>Müəllim Kabineti</strong>nə Rəhbər səlahiyyəti ilə baxırsınız.</span>
          </div>
          <button onClick={() => router.push('/admin')} className="inline-flex items-center gap-1.5 bg-white/15 hover:bg-white/25 px-3 py-1 rounded-lg transition">
            <ArrowLeft className="w-3.5 h-3.5" /> Rəhbər Panelinə Qayıt
          </button>
        </div>
      )}

      {toast && (
        <div className={`fixed top-5 right-5 z-50 px-4 py-3 rounded-xl shadow-lg text-sm font-medium text-white ${toast.type === 'error' ? 'bg-red-600' : 'bg-[#159B75]'}`}>
          {toast.msg}
        </div>
      )}

      {/* Confirm Review Modal */}
      {showConfirmModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 space-y-4 shadow-xl">
            <h3 className="text-base font-bold text-[#172B4D]">Yekun Təsdiq Öncəsi Yoxlama</h3>
            <p className="text-xs text-slate-600">
              <strong>{entryClass}</strong> sinfi • <strong>{entrySubject}</strong> fənni üzrə qiymətləndirməni təsdiqləməyə hazırsınız. Təsdiqdən sonra 24 saat ərzində düzəliş etmək mümkün olacaq, sonra cədvəl avtomatik kilidlənəcək.
            </p>
            <div className="grid grid-cols-3 gap-2 bg-[#F4F7FB] p-3 rounded-xl text-center text-xs">
              <div><div className="text-slate-500">Yazılıb</div><div className="font-bold text-[#159B75]">{gradedEntryList.length}</div></div>
              <div><div className="text-slate-500">Qayıb</div><div className="font-bold text-amber-600">{absentEntryList.length}</div></div>
              <div><div className="text-slate-500">Boş</div><div className="font-bold text-slate-700">{Math.max(0, entryStudents.length - gradedEntryList.length - absentEntryList.length)}</div></div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button onClick={() => setShowConfirmModal(false)} className="px-4 py-2 rounded-xl text-xs font-semibold bg-slate-100 text-slate-700">Ləğv et</button>
              <button onClick={() => persistScores(scoresMap, true)} className="px-4 py-2 rounded-xl text-xs font-semibold bg-[#159B75] text-white">Təsdiqlə və Kilidi Başlat</button>
            </div>
          </div>
        </div>
      )}

            <header className="no-print bg-[#172B4D] text-white px-3 sm:px-6 py-3 sticky top-0 z-30 shadow-lg border-b border-white/10">
        <div className="flex items-center justify-between gap-2">
          <div className="flex items-center gap-2.5 min-w-0">
            <button onClick={() => setSidebarOpen(!sidebarOpen)} className="lg:hidden p-2 rounded-xl text-[#EAF2FF] hover:bg-white/10 shrink-0" aria-label="Menyu">
              {sidebarOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
            </button>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <span className="font-bold text-sm sm:text-base tracking-tight truncate">Müəllim Kabineti</span>
                <span className="hidden sm:inline-block text-[10px] font-semibold px-2 py-0.5 rounded-full bg-[#3478DB]/30 text-[#EAF2FF] border border-[#3478DB]/40">QUBA-04</span>
              </div>
              <p className="text-[11px] text-[#EAF2FF]/70 truncate">{profile?.full_name} • {school?.name || 'Quba 4 №-li məktəb-lisey'}</p>
            </div>
          </div>
          <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
            <button onClick={() => refreshAll()} disabled={refreshing} className="inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-xs font-semibold transition">
              <RefreshCw className={`w-3.5 h-3.5 ${refreshing ? 'animate-spin' : ''}`} />
              <span className="hidden sm:inline">Yenilə</span>
            </button>
            <button onClick={async () => { await supabase.auth.signOut(); router.push('/'); }} className="inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1.5 rounded-xl bg-rose-500/20 hover:bg-rose-500/30 text-rose-100 text-xs font-semibold border border-rose-400/30 transition">
              <LogOut className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Çıxış</span>
            </button>
          </div>
        </div>
      </header>

      <div className="flex flex-1 min-h-0 relative">
        {sidebarOpen && (
          <div onClick={() => setSidebarOpen(false)} className="fixed inset-0 top-[61px] bg-black/40 z-30 lg:hidden" />
        )}
        {/* Sidebar */}
        <aside className={`no-print ${sidebarOpen ? "fixed top-[61px] bottom-0 left-0 z-40 flex shadow-2xl" : "hidden"} lg:flex w-64 bg-white border-r border-slate-200 flex-col shrink-0 print:hidden`}>
          <div className="p-5 border-b border-slate-100">
            <div className="text-xs font-semibold uppercase tracking-wider text-[#3478DB]">Müəllim Kabineti</div>
            <div className="font-bold text-sm text-[#172B4D] mt-1 truncate">{profile?.full_name}</div>
            <div className="text-xs text-slate-500 truncate mt-0.5">{school?.name || 'Quba 4 №-li məktəb-lisey'}</div>
          </div>

          <nav className="flex-1 p-3 space-y-1 overflow-y-auto">
            {MENU_ITEMS.map((item) => {
              const Icon = item.icon;
              const active = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  onClick={() => { setActiveTab(item.id); setSidebarOpen(false); }}
                  className={`w-full flex items-center gap-2.5 px-3 py-2.5 rounded-xl text-xs font-semibold transition ${
                    active ? 'bg-[#3478DB] text-white shadow-sm' : 'text-slate-600 hover:bg-[#EAF2FF] hover:text-[#172B4D]'
                  }`}
                >
                  <Icon className="w-4 h-4 shrink-0" />
                  <span className="truncate">{item.label}</span>
                </button>
              );
            })}

            {servicesList.length > 0 && (
              <div className="pt-3 mt-3 border-t border-slate-100">
                <div className="px-3 text-[10px] font-bold uppercase text-slate-400 mb-1">Xidmətlər</div>
                {servicesList.map((sv) => (
                  <a key={sv.id} href={sv.url} target="_blank" rel="noreferrer" className="flex items-center justify-between px-3 py-2 rounded-xl text-xs text-slate-600 hover:bg-[#EAF2FF]">
                    <span className="truncate">{sv.title}</span>
                    <ExternalLink className="w-3 h-3 shrink-0" />
                  </a>
                ))}
              </div>
            )}
          </nav>

          <div className="p-3 border-t border-slate-100 space-y-2">
            <button onClick={() => refreshAll()} disabled={refreshing} className="w-full flex items-center justify-center gap-2 px-3 py-2 rounded-xl text-xs font-semibold bg-[#EAF2FF] text-[#3478DB] hover:bg-blue-100 transition">
              <RefreshCw className={`w-3.5 h-3.5 ${refreshing ? 'animate-spin' : ''}`} /> Yenilə
            </button>
            <button onClick={async () => { await supabase.auth.signOut(); router.push('/'); }} className="w-full flex items-center justify-center gap-2 px-3 py-2 rounded-xl text-xs font-semibold bg-slate-100 text-slate-700 hover:bg-red-50 hover:text-red-600 transition">
              <LogOut className="w-3.5 h-3.5" /> Çıxış
            </button>
          </div>
        </aside>

        {/* Main */}
        <main className="flex-1 p-4 sm:p-6 overflow-x-hidden space-y-6">
          {/* 1. OVERVIEW */}
          {activeTab === 'overview' && (
            <div className="space-y-6">
              <div className="bg-gradient-to-r from-[#172B4D] to-[#3478DB] text-white p-6 rounded-2xl flex flex-wrap items-center justify-between gap-4 shadow-sm">
                <div>
                  <div className="text-xs uppercase tracking-wider text-blue-200 font-semibold">Müəllim Kabineti</div>
                  <h1 className="text-2xl font-bold mt-1">Xoş gəlmisiniz, {profile?.full_name}!</h1>
                  <p className="text-xs text-blue-100 mt-1">{mySubjects.length ? `Fənn(lər): ${mySubjects.join(', ')}` : 'Fənn və siniflərinizi "Sinif və fənn seç" bölməsindən əlavə edin.'}</p>
                </div>
                <div className="flex flex-wrap gap-2">
                  <button onClick={() => setActiveTab('classes')} className="px-4 py-2.5 rounded-xl bg-[#159B75] text-white text-xs font-semibold hover:opacity-90">Sinif və fənn seç</button>
                  <button onClick={() => setActiveTab('ksq_entry')} className="px-4 py-2.5 rounded-xl bg-white/15 text-white text-xs font-semibold hover:bg-white/25">KSQ / BSQ daxil et</button>
                </div>
              </div>

              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500">Aktiv Siniflərim</div>
                  <div className="text-2xl font-bold text-[#172B4D] mt-1">{myClassNames.length}</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500">Təsdiqlənmiş Cədvəl</div>
                  <div className="text-2xl font-bold text-[#159B75] mt-1">{submissions.filter((s) => s.confirmed_at).length}</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500">Orta Balım</div>
                  <div className="text-2xl font-bold text-[#3478DB] mt-1">{overallAvg}</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500">Dərs Müşahidələrim</div>
                  <div className="text-2xl font-bold text-amber-600 mt-1">{observations.length}</div>
                </div>
              </div>

              {myClasses.length === 0 && (
                <div className="bg-amber-50 border border-amber-200 p-5 rounded-2xl flex items-center justify-between gap-4">
                  <div className="text-xs text-amber-900">
                    <strong>Başlanğıc addımı:</strong> Hələ dərs dediyiniz sinif və fənn əlavə etməmisiniz. KSQ və BSQ daxil etmək üçün siniflərinizi təyin edin.
                  </div>
                  <button onClick={() => setActiveTab('classes')} className="px-4 py-2 rounded-xl bg-[#3478DB] text-white text-xs font-semibold shrink-0">Sinif Əlavə Et</button>
                </div>
              )}
            </div>
          )}

          {/* 2. MY CLASSES */}
          {activeTab === 'classes' && (
            <div className="space-y-6">
              {classesLocked ? (
                <div className="bg-emerald-50 border border-emerald-200 p-4 rounded-2xl flex items-start gap-3 text-xs text-emerald-900">
                  <Lock className="w-4 h-4 text-[#159B75] shrink-0 mt-0.5" />
                  <div>
                    <strong>Fənn və sinif seçiminiz təsdiqlənib və kilidlənib.</strong>
                    <p className="mt-0.5 text-emerald-800">Başqa sinif və fənnlərə müdaxilə bağlıdır. Yalnız aşağıdakı təyin edilmiş fənn və siniflərdə işləyə bilərsiniz (dəyişiklik üçün Admin və ya Direktora müraciət edin).</p>
                  </div>
                </div>
              ) : (
                <form onSubmit={addTeacherClassPair} className="bg-white p-5 rounded-2xl border border-slate-200 space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h2 className="text-sm font-bold text-[#172B4D]">Eyni Anda Bir Neçə Fənn və Sinif Seçin</h2>
                      <p className="text-xs text-slate-500">Başqa müəllimin tutduğu sinif-fənn seçilə bilməz (yalnız <strong>Xarici dillər</strong> və <strong>Fiziki tərbiyə</strong> bölünmə dərslər olduğu üçün bir neçə müəllim seçə bilər).</p>
                    </div>
                    {myClasses.length > 0 && (
                      <button type="button" onClick={lockTeacherClasses} className="px-4 py-2 rounded-xl bg-[#159B75] text-white text-xs font-bold inline-flex items-center gap-1.5 hover:opacity-90">
                        <Lock className="w-3.5 h-3.5" /> Seçimi Təsdiqlə və Kilidlə
                      </button>
                    )}
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-[#172B4D] mb-2">1. Fənlər ({selectedSubjects.length} seçilib)</label>
                    <div className="flex flex-wrap gap-2">
                      {subjects.map((s) => {
                        const active = selectedSubjects.includes(s.name);
                        return (
                          <button
                            key={s.id}
                            type="button"
                            onClick={() => toggleSelectedSubject(s.name)}
                            className={`px-3 py-1.5 rounded-xl text-xs font-semibold border transition ${
                              active ? 'bg-[#3478DB] text-white border-[#3478DB] shadow-sm' : 'bg-[#F4F7FB] text-slate-700 border-slate-200 hover:bg-[#EAF2FF]'
                            }`}
                          >
                            {s.name}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-[#172B4D] mb-2">2. Siniflər ({selectedClasses.length} seçilib)</label>
                    <div className="flex flex-wrap gap-2">
                      {availableClasses.map((c) => {
                        const active = selectedClasses.includes(c);
                        return (
                          <button
                            key={c}
                            type="button"
                            onClick={() => toggleSelectedClass(c)}
                            className={`px-3 py-1.5 rounded-xl text-xs font-semibold border transition ${
                              active ? 'bg-[#172B4D] text-white border-[#172B4D] shadow-sm' : 'bg-[#F4F7FB] text-slate-700 border-slate-200 hover:bg-[#EAF2FF]'
                            }`}
                          >
                            {c}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                    <span className="text-xs text-slate-500">
                      {selectedSubjects.length && selectedClasses.length
                        ? `${selectedSubjects.length * selectedClasses.length} fənn-sinif cütlüyü əlavə ediləcək`
                        : 'Əlavə etmək üçün həm fənn, həm də sinif seçin'}
                    </span>
                    <button type="submit" className="px-4 py-2 rounded-xl bg-[#3478DB] text-white text-xs font-semibold inline-flex items-center gap-1.5">
                      <Plus className="w-4 h-4" /> Seçilmişləri Əlavə Et
                    </button>
                  </div>
                </form>
              )}

              <div className="grid md:grid-cols-2 lg:grid-cols-3 gap-4">
                {myClasses.map((tc) => {
                  const stCount = students.filter((s) => s.class_name === tc.class_name).length;
                  return (
                    <div key={tc.id} className="bg-white p-4 rounded-2xl border border-slate-200 flex items-center justify-between">
                      <div>
                        <div className="font-bold text-sm">{tc.class_name} — {tc.subject}</div>
                        <div className="text-xs text-slate-500 mt-0.5">{stCount} şagird</div>
                      </div>
                      {!classesLocked && (
                        <button onClick={() => removeTeacherClassPair(tc.id)} className="text-xs text-red-600 hover:underline font-semibold">Sil</button>
                      )}
                    </div>
                  );
                })}
              </div>

              {/* KSQ 1, KSQ 2 Avtomatik Tarixlər */}
              <div className="bg-white p-5 rounded-2xl border border-slate-200 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h3 className="text-sm font-bold text-[#172B4D]">KSQ / BSQ Tarixləri (KSQ 1, KSQ 2 avtomatik yaradılıb)</h3>
                    <p className="text-xs text-slate-500">Sinif və fənn seçdikdən sonra KSQ tarixlərini buradan yeniləyə və ya yeni KSQ tarixi əlavə edə bilərsiniz.</p>
                  </div>
                  <button type="button" onClick={() => setShowKsqForm(!showKsqForm)} className="px-3.5 py-2 rounded-xl bg-[#EAF2FF] text-[#3478DB] text-xs font-semibold">
                    + Yeni KSQ Tarixi
                  </button>
                </div>

                {showKsqForm && (
                  <form onSubmit={addTeacherKsqDate} className="p-3 bg-[#F4F7FB] rounded-xl flex flex-wrap gap-2 items-end">
                    <input type="text" placeholder="Məs: KSQ 3" value={tKsqTitle} onChange={(e) => setTKsqTitle(e.target.value)} className="px-3 py-2 rounded-lg border border-slate-200 text-xs" />
                    <input type="date" value={tKsqDate} onChange={(e) => setTKsqDate(e.target.value)} className="px-3 py-2 rounded-lg border border-slate-200 text-xs" />
                    <select value={tKsqSem} onChange={(e) => setTKsqSem(e.target.value)} className="px-3 py-2 rounded-lg border border-slate-200 text-xs">
                      <option value="1">I Yarımil</option>
                      <option value="2">II Yarımil</option>
                    </select>
                    <button type="submit" className="px-3 py-2 rounded-lg bg-[#159B75] text-white text-xs font-semibold">Əlavə Et</button>
                  </form>
                )}

                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                  {ksqPeriods.map((p) => (
                    <div key={p.id} className="p-3.5 rounded-xl bg-[#F4F7FB] border border-slate-200 flex items-center justify-between gap-2">
                      <div>
                        <div className="font-bold text-xs text-[#172B4D]">{p.title}</div>
                        <div className="text-[11px] text-slate-500">{p.eval_type || 'KSQ'} • {p.semester || 1}-ci yarımil</div>
                      </div>
                      <input
                        type="date"
                        value={p.ksq_date || ''}
                        onChange={(e) => updatePeriodDate(p.id, e.target.value)}
                        className="px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white text-xs"
                      />
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}

          {/* 3. KSQ / BSQ ENTRY (SOLDA SİNİFLƏR+FƏNNLƏR, SAĞDA DAXİL ETMƏ + YARIMÇIQ QIRMIZI) */}
          {(activeTab === 'ksq_entry' || activeTab === 'bsq_entry') && (
            <div className="space-y-4">
              {myClasses.length === 0 ? (
                <div className="bg-amber-50 border border-amber-200 p-5 rounded-2xl flex flex-wrap items-center justify-between gap-3 text-xs text-amber-900">
                  <span>Qiymət daxil etmək üçün əvvəlcə <strong>Sinif və fənn seç</strong> bölməsindən öz fənn və siniflərinizi seçin.</span>
                  <button onClick={() => setActiveTab('classes')} className="px-4 py-2 rounded-xl bg-[#3478DB] text-white font-semibold">Sinif və fənn seç</button>
                </div>
              ) : (
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
                  {/* SOL PANEL: Siniflər və altında Fənlər */}
                  <div className="lg:col-span-4 bg-white p-4 rounded-2xl border border-slate-200 space-y-3">
                    <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                      <h2 className="text-sm font-bold text-[#172B4D]">Siniflər və Fənlər</h2>
                      <span className="text-[11px] font-semibold text-slate-500">{myClassNames.length} sinif</span>
                    </div>
                    <div className="space-y-3 max-h-[650px] overflow-y-auto pr-1">
                      {myClassNames.map((clsName) => {
                        const clsSubjects = myClasses.filter((tc) => tc.class_name === clsName).map((tc) => tc.subject);
                        const clsStudCount = students.filter((s) => s.class_name === clsName).length;
                        return (
                          <div key={clsName} className="rounded-xl border border-slate-200 bg-[#F4F7FB]/60 overflow-hidden">
                            <div className="px-3.5 py-2 bg-[#172B4D] text-white flex items-center justify-between text-xs font-bold">
                              <span>{clsName} sinfi</span>
                              <span className="text-[10px] font-normal text-blue-200">{clsStudCount} şagird</span>
                            </div>
                            <div className="p-2 space-y-1">
                              {clsSubjects.map((subj) => {
                                const isActivePair = entryClass === clsName && entrySubject === subj;
                                const pairHasIncomplete = ksqPeriods.some((p) => {
                                  const sub = submissions.find((s) => s.subject === subj && s.class_name === clsName && s.ksq_period_id === p.id);
                                  if (!sub) return false;
                                  const filled = myScores.filter((sc) => sc.submission_id === sub.id && (sc.is_absent || (sc.score !== null && sc.score !== ''))).length;
                                  return filled > 0 && (filled < clsStudCount || !sub.confirmed_at);
                                });
                                return (
                                  <button
                                    key={`${clsName}_${subj}`}
                                    type="button"
                                    onClick={() => { setEntryClass(clsName); setEntrySubject(subj); }}
                                    className={`w-full flex items-center justify-between gap-2 px-3 py-2 rounded-lg text-xs font-semibold transition text-left ${
                                      isActivePair
                                        ? 'bg-[#3478DB] text-white shadow-sm'
                                        : 'bg-white text-[#172B4D] hover:bg-[#EAF2FF] border border-slate-200/70'
                                    }`}
                                  >
                                    <span className="truncate">{subj}</span>
                                    {pairHasIncomplete && (
                                      <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold shrink-0 ${isActivePair ? 'bg-rose-500 text-white' : 'bg-rose-100 text-rose-700'}`}>
                                        Yarımçıq
                                      </span>
                                    )}
                                  </button>
                                );
                              })}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>

                  {/* SAĞ PANEL: Üst menyuda sinif/tarix/KSQ seçimi + Yarımçıq qırmızı + Qiymət cədvəli */}
                  <div className="lg:col-span-8 space-y-4">
                    <div className="bg-white p-4 sm:p-5 rounded-2xl border border-slate-200 space-y-4">
                      {/* Sağ menyu üstü */}
                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <div>
                          <div className="text-[11px] font-semibold uppercase tracking-wider text-[#3478DB]">Seçilmiş Sinif və Fənn</div>
                          <h2 className="text-base sm:text-lg font-bold text-[#172B4D]">{entryClass} — {entrySubject}</h2>
                        </div>
                        <div className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-semibold ${
                          syncStatus === 'saved' ? 'bg-emerald-50 text-[#159B75]'
                            : syncStatus === 'saving' ? 'bg-blue-50 text-[#3478DB]'
                            : syncStatus === 'offline' ? 'bg-slate-100 text-slate-600'
                            : syncStatus === 'pending' ? 'bg-amber-50 text-amber-700'
                            : 'bg-red-50 text-red-600'
                        }`}>
                          {syncStatus === 'saved' && <><Cloud className="w-3.5 h-3.5" /> Yadda saxlandı</>}
                          {syncStatus === 'saving' && <><RefreshCw className="w-3.5 h-3.5 animate-spin" /> Yadda saxlanılır...</>}
                          {syncStatus === 'offline' && <><WifiOff className="w-3.5 h-3.5" /> İnternet bağlantısı yoxdur</>}
                          {syncStatus === 'pending' && <><Wifi className="w-3.5 h-3.5" /> Sinxronizasiya gözlənilir</>}
                          {syncStatus === 'error' && <><AlertCircle className="w-3.5 h-3.5" /> Yadda saxlanılmadı</>}
                        </div>
                      </div>

                      {/* Sağ menyu üstü: Sinif, KSQ/BSQ, Tarix seçimi */}
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 bg-[#F4F7FB] p-3 rounded-xl border border-slate-200">
                        <div>
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">Sinif</label>
                          <select
                            value={entryClass}
                            onChange={(e) => {
                              const nextCls = e.target.value;
                              setEntryClass(nextCls);
                              const validSubjs = myClasses.filter((c) => c.class_name === nextCls).map((c) => c.subject);
                              if (!validSubjs.includes(entrySubject)) setEntrySubject(validSubjs[0] || '');
                            }}
                            className="w-full px-3 py-2 rounded-lg border border-slate-200 bg-white text-xs font-semibold"
                          >
                            {myClassNames.map((c) => <option key={c} value={c}>{c}</option>)}
                          </select>
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">KSQ / BSQ</label>
                          <select value={entryPeriodId} onChange={(e) => setEntryPeriodId(e.target.value)} className="w-full px-3 py-2 rounded-lg border border-slate-200 bg-white text-xs font-semibold">
                            {ksqPeriods.map((p) => <option key={p.id} value={p.id}>{p.title} ({p.eval_type || 'KSQ'})</option>)}
                          </select>
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">Tarix</label>
                          <input
                            type="date"
                            value={selectedPeriodObj?.ksq_date || ''}
                            onChange={(e) => updatePeriodDate(selectedPeriodObj?.id, e.target.value)}
                            className="w-full px-3 py-2 rounded-lg border border-slate-200 bg-white text-xs font-semibold"
                          />
                        </div>
                      </div>

                      {/* KSQ / BSQ Pill düymələri (Yarımçıq qalanlar QIRMIZI) */}
                      <div className="flex flex-wrap gap-2">
                        {ksqPeriods.map((p) => {
                          const sub = submissions.find((s) => s.subject === entrySubject && s.class_name === entryClass && s.ksq_period_id === p.id);
                          const totalSt = entryStudents.length;
                          const filledSt = sub
                            ? (sub.id === currentSubmission?.id
                                ? gradedEntryList.length + absentEntryList.length
                                : myScores.filter((sc) => sc.submission_id === sub.id && (sc.is_absent || (sc.score !== null && sc.score !== ''))).length)
                            : 0;
                          const isIncomplete = filledSt > 0 && (filledSt < totalSt || !sub?.confirmed_at);
                          const isComplete = Boolean(sub?.confirmed_at) && filledSt >= totalSt && totalSt > 0;
                          const isActive = p.id === entryPeriodId;

                          let styleCls = 'bg-[#F4F7FB] border-slate-200 text-slate-700 hover:bg-[#EAF2FF]';
                          if (isIncomplete) {
                            styleCls = 'bg-rose-50 border-rose-500 text-rose-700';
                          } else if (isComplete) {
                            styleCls = 'bg-emerald-50 border-emerald-400 text-[#159B75]';
                          }
                          return (
                            <button
                              key={p.id}
                              type="button"
                              onClick={() => setEntryPeriodId(p.id)}
                              className={`px-3 py-1.5 rounded-xl border text-xs font-bold transition flex items-center gap-1.5 ${styleCls} ${isActive ? 'ring-2 ring-[#3478DB] ring-offset-1' : ''}`}
                            >
                              <span>{p.title}</span>
                              {isIncomplete && (
                                <span className="px-1.5 py-0.5 rounded bg-rose-600 text-white text-[10px]">
                                  Yarımçıq ({filledSt}/{totalSt})
                                </span>
                              )}
                              {isComplete && (
                                <span className="px-1.5 py-0.5 rounded bg-[#159B75] text-white text-[10px]">Tam</span>
                              )}
                            </button>
                          );
                        })}
                      </div>

                      <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100 text-xs">
                        <div className="flex flex-wrap items-center gap-3">
                          <span>Sinif üzrə orta bal: <strong className="text-[#3478DB]">{entryAvg}</strong></span>
                          <span className="text-slate-500">Yazılıb: <strong>{gradedEntryList.length + absentEntryList.length}/{entryStudents.length}</strong></span>
                          {currentSubmission?.confirmed_at && (
                            locked ? (
                              <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-red-50 text-red-700 font-semibold"><Lock className="w-3 h-3" /> Kilidlənib</span>
                            ) : (
                              <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-amber-50 text-amber-700 font-semibold"><Unlock className="w-3 h-3" /> Redaktə müddəti: {formatDuration(remainingMs)}</span>
                            )
                          )}
                        </div>
                        {!locked && (
                          <button onClick={() => setShowConfirmModal(true)} className="px-4 py-2 rounded-xl bg-[#159B75] text-white font-semibold hover:opacity-90">
                            Yekun təsdiq et
                          </button>
                        )}
                      </div>
                    </div>

                    <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto">
                      <table className="w-full text-xs text-left">
                        <thead className="bg-[#F4F7FB] text-slate-600 font-semibold border-b border-slate-200">
                          <tr>
                            <th className="p-3 w-12">№</th>
                            <th className="p-3">Şagirdin Adı, Soyadı</th>
                            <th className="p-3 w-32">Bal (0–100)</th>
                            <th className="p-3 w-24">Qiymət</th>
                            <th className="p-3 w-28">Qayıb (İ.E)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {entryStudents.map((st, idx) => {
                            const item = scoresMap[st.id] || { score: '', is_absent: false };
                            const g = !item.is_absent && item.score !== '' ? calculateGradeWithRules(item.score, rules) : null;
                            return (
                              <tr key={st.id} className="hover:bg-slate-50">
                                <td className="p-3 text-slate-400">{idx + 1}</td>
                                <td className="p-3 font-medium">{st.full_name}</td>
                                <td className="p-3">
                                  <input
                                    type="number"
                                    min={0}
                                    max={100}
                                    disabled={locked || item.is_absent}
                                    value={item.score}
                                    onChange={(e) => updateStudentScore(st.id, 'score', e.target.value)}
                                    className="w-24 px-2.5 py-1.5 rounded-lg border border-slate-200 text-xs disabled:bg-slate-100"
                                  />
                                </td>
                                <td className="p-3 font-bold text-[#3478DB]">{g ?? '—'}</td>
                                <td className="p-3">
                                  <input
                                    type="checkbox"
                                    disabled={locked}
                                    checked={Boolean(item.is_absent)}
                                    onChange={(e) => updateStudentScore(st.id, 'is_absent', e.target.checked)}
                                    className="w-4 h-4 accent-[#3478DB]"
                                  />
                                </td>
                              </tr>
                            );
                          })}
                          {entryStudents.length === 0 && (
                            <tr><td colSpan={5} className="p-6 text-center text-slate-400">Bu sinifdə şagird tapılmadı.</td></tr>
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* 4. MY KSQ RESULTS */}
          {activeTab === 'my_ksq' && (
            <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto">
              <table className="w-full text-xs text-left">
                <thead className="bg-[#F4F7FB] text-slate-600 font-semibold border-b border-slate-200">
                  <tr>
                    <th className="p-3.5">Növ / Başlıq</th>
                    <th className="p-3.5">Sinif</th>
                    <th className="p-3.5">Fənn</th>
                    <th className="p-3.5">Tarix</th>
                    <th className="p-3.5">Status</th>
                    <th className="p-3.5">Əməliyyat</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {submissions.map((sub) => {
                    const isLck = isSubmissionLocked(sub);
                    return (
                      <tr key={sub.id} className="hover:bg-slate-50">
                        <td className="p-3.5 font-semibold">{sub.ksq_periods?.eval_type || 'KSQ'} • {sub.ksq_periods?.title}</td>
                        <td className="p-3.5">{sub.class_name}</td>
                        <td className="p-3.5">{sub.subject}</td>
                        <td className="p-3.5">{sub.ksq_periods?.ksq_date || '—'}</td>
                        <td className="p-3.5">
                          {!sub.confirmed_at ? (
                            <span className="px-2 py-0.5 rounded-full bg-blue-50 text-[#3478DB] font-semibold">Qaralama</span>
                          ) : isLck ? (
                            <span className="px-2 py-0.5 rounded-full bg-red-50 text-red-700 font-semibold">Kilidli</span>
                          ) : (
                            <span className="px-2 py-0.5 rounded-full bg-emerald-50 text-[#159B75] font-semibold">Açıq</span>
                          )}
                        </td>
                        <td className="p-3.5">
                          <button
                            onClick={() => {
                              setEntrySubject(sub.subject);
                              setEntryClass(sub.class_name);
                              setEntryPeriodId(sub.ksq_period_id);
                              setActiveTab('ksq_entry');
                            }}
                            className="text-[#3478DB] font-semibold hover:underline"
                          >
                            Bax / Redaktə et
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                  {submissions.length === 0 && (
                    <tr><td colSpan={6} className="p-6 text-center text-slate-400">Hələ qiymətləndirmə daxil edilməyib.</td></tr>
                  )}
                </tbody>
              </table>
            </div>
          )}

          {/* 6 & 7. SEMESTER & ANNUAL RESULTS */}
          {(activeTab === 'semester' || activeTab === 'annual') && (
            <div className="space-y-4">
              <div className="bg-white p-4 rounded-2xl border border-slate-200 flex flex-wrap items-center gap-3">
                <select
                  value={semSubject}
                  onChange={(e) => {
                    const nextSubj = e.target.value;
                    setSemSubject(nextSubj);
                    const validCls = myClasses.filter((c) => c.subject === nextSubj).map((c) => c.class_name);
                    if (!validCls.includes(semClass)) setSemClass(validCls[0] || '');
                  }}
                  className="px-3 py-2 rounded-xl border border-slate-200 text-xs"
                >
                  {mySubjects.length ? mySubjects.map((s) => <option key={s} value={s}>{s}</option>) : <option value="">Fənn seçilməyib</option>}
                </select>
                <select value={semClass} onChange={(e) => setSemClass(e.target.value)} className="px-3 py-2 rounded-xl border border-slate-200 text-xs">
                  {allowedSemClasses.length ? allowedSemClasses.map((c) => <option key={c} value={c}>{c}</option>) : <option value="">Sinif seçilməyib</option>}
                </select>
                {activeTab === 'semester' && (
                  <select value={semNumber} onChange={(e) => setSemNumber(e.target.value)} className="px-3 py-2 rounded-xl border border-slate-200 text-xs">
                    <option value="1">I Yarımil</option>
                    <option value="2">II Yarımil</option>
                  </select>
                )}
                <button onClick={() => exportSemesterExcel(activeTab === 'annual')} className="ml-auto inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#159B75] text-white text-xs font-semibold">
                  <Download className="w-3.5 h-3.5" /> Excel İxrac
                </button>
                <button onClick={() => window.print()} className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#172B4D] text-white text-xs font-semibold">
                  <Printer className="w-3.5 h-3.5" /> Çap
                </button>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto">
                <table className="w-full text-xs text-left">
                  <thead className="bg-[#F4F7FB] text-slate-600 font-semibold border-b border-slate-200">
                    {activeTab === 'semester' ? (
                      <tr>
                        <th className="p-3">Şagird</th>
                        <th className="p-3">KSQ Orta</th>
                        <th className="p-3">BSQ</th>
                        <th className="p-3">Yarımillik Bal</th>
                        <th className="p-3">Qiymət</th>
                        <th className="p-3">Hesablama Qaydası</th>
                      </tr>
                    ) : (
                      <tr>
                        <th className="p-3">Şagird</th>
                        <th className="p-3">I Yarımil</th>
                        <th className="p-3">II Yarımil</th>
                        <th className="p-3">İllik Bal</th>
                        <th className="p-3">İllik Qiymət</th>
                      </tr>
                    )}
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {semStudents.map((st) => {
                      if (activeTab === 'semester') {
                        const res = getStudentSemesterData(st.id, semNumber);
                        return (
                          <tr key={st.id} className="hover:bg-slate-50">
                            <td className="p-3 font-medium">{st.full_name}</td>
                            <td className="p-3">{res.ksqAvg ?? '—'}</td>
                            <td className="p-3">{res.bsqVal ?? '—'}</td>
                            <td className="p-3 font-bold text-[#3478DB]">{res.semScore ?? '—'}</td>
                            <td className="p-3 font-bold">{res.semGrade ?? '—'}</td>
                            <td className="p-3 text-slate-500">{res.formulaText}</td>
                          </tr>
                        );
                      }
                      const s1 = getStudentSemesterData(st.id, 1);
                      const s2 = getStudentSemesterData(st.id, 2);
                      const annScore = s1.semScore !== null && s2.semScore !== null
                        ? Math.round((s1.semScore + s2.semScore) / 2)
                        : (s1.semScore ?? s2.semScore);
                      const annGrade = annScore !== null ? calculateGradeWithRules(annScore, rules) : null;
                      return (
                        <tr key={st.id} className="hover:bg-slate-50">
                          <td className="p-3 font-medium">{st.full_name}</td>
                          <td className="p-3">{s1.semScore ?? '—'} ({s1.semGrade ?? '—'})</td>
                          <td className="p-3">{s2.semScore ?? '—'} ({s2.semGrade ?? '—'})</td>
                          <td className="p-3 font-bold text-[#3478DB]">{annScore ?? '—'}</td>
                          <td className="p-3 font-bold">{annGrade ?? '—'}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* 8. ANALYSIS & STUDENT DEVELOPMENT MAP */}
          {activeTab === 'analysis' && (
            <div className="space-y-4">
              <div className="bg-white p-4 rounded-2xl border border-slate-200 flex flex-wrap items-center gap-3">
                <label className="text-xs font-semibold">Şagirdin fərdi dinamikası (öz fənnim üzrə):</label>
                <select value={activeStudentId} onChange={(e) => setSelectedStudentId(e.target.value)} className="px-3 py-2 rounded-xl border border-slate-200 text-xs min-w-[240px]">
                  {analysisStudents.map((s) => <option key={s.id} value={s.id}>{s.class_name} — {s.full_name}</option>)}
                </select>
              </div>

              {studentMap && (
                <div className="grid md:grid-cols-2 gap-4">
                  <div className="bg-white p-5 rounded-2xl border border-slate-200 space-y-2">
                    <h3 className="text-sm font-bold">Güclü və Zəif İstiqamətlər</h3>
                    <div className="text-xs text-emerald-700"><strong>Güclü:</strong> {(studentMap.strongSubjects || []).map((x) => x.subject).join(', ') || 'Hələ kifayət qədər məlumat yoxdur'}</div>
                    <div className="text-xs text-red-700"><strong>Risk / Dəstək tələb edən:</strong> {(studentMap.needsSupportSubjects || []).map((x) => x.subject).join(', ') || 'Yoxdur'}</div>
                  </div>
                  <div className="bg-white p-5 rounded-2xl border border-slate-200 space-y-2">
                    <h3 className="text-sm font-bold">Fənn Üzrə Dinamika</h3>
                    {(studentMap.subjectRows || []).map((sr, i) => (
                      <div key={i} className="flex justify-between text-xs border-b border-slate-100 pb-1">
                        <span>{sr.subject} ({sr.timeline.length} qiymət)</span>
                        <span className="font-bold text-[#3478DB]">Orta: {sr.avg ?? '—'} {sr.delta !== null ? `(${sr.delta >= 0 ? '+' : ''}${sr.delta})` : ''}</span>
                      </div>
                    ))}
                    {(studentMap.subjectRows || []).length === 0 && <p className="text-xs text-slate-400">Hələ nəticə yoxdur.</p>}
                  </div>
                </div>
              )}
            </div>
          )}

          {/* 9. DEVELOPMENT TASKS, OBSERVATIONS & PRACTICES */}
          {activeTab === 'tasks' && (
            <div className="grid lg:grid-cols-2 gap-6">
              <div className="space-y-3">
                <h2 className="text-sm font-bold">İnkişaf Tapşırıqlarım</h2>
                {myTasks.map((pl) => (
                  <div key={pl.id} className="bg-white p-4 rounded-2xl border border-slate-200 space-y-2">
                    <div className="flex items-center justify-between">
                      <span className="font-bold text-sm">{pl.title}</span>
                      {pl.status !== 'completed' ? (
                        <button onClick={() => handlePlanStatus(pl.id, 'completed')} className="px-2.5 py-1 rounded-lg bg-[#159B75] text-white text-[11px] font-semibold">Tamamlandı</button>
                      ) : (
                        <span className="text-[11px] text-[#159B75] font-bold">Tamamlanıb</span>
                      )}
                    </div>
                    <div className="text-xs text-slate-500">{pl.class_name || 'Ümumi'} • {pl.subject || 'Fənn'} • Son tarix: {pl.deadline || '—'}</div>
                    {pl.actions_text && <p className="text-xs text-slate-700">{pl.actions_text}</p>}
                  </div>
                ))}

                <h2 className="text-sm font-bold pt-4">Mənə Aid Dərs Müşahidələri</h2>
                {observations.map((o) => (
                  <div key={o.id} className="bg-white p-4 rounded-2xl border border-slate-200 space-y-1">
                    <div className="flex justify-between text-xs font-bold">
                      <span>{o.class_name} • {o.subject}</span>
                      <span className="text-[#3478DB]">{o.rating}/5 • {o.observation_date}</span>
                    </div>
                    {o.recommendations && <p className="text-xs text-slate-700"><strong>Tövsiyə:</strong> {o.recommendations}</p>}
                  </div>
                ))}
              </div>

              <form onSubmit={submitPractice} className="bg-white p-5 rounded-2xl border border-slate-200 space-y-3 h-fit">
                <h2 className="text-sm font-bold flex items-center gap-2"><Award className="w-4 h-4 text-[#159B75]" /> Uğurlu Təcrübə Paylaş</h2>
                <input type="text" placeholder="Təcrübənin başlığı" value={practiceForm.title} onChange={(e) => setPracticeForm({ ...practiceForm, title: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <div className="grid grid-cols-2 gap-2">
                  <input type="text" placeholder="Fənn" value={practiceForm.subject} onChange={(e) => setPracticeForm({ ...practiceForm, subject: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  <input type="text" placeholder="Sinif" value={practiceForm.class_name} onChange={(e) => setPracticeForm({ ...practiceForm, class_name: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                </div>
                <textarea rows={3} placeholder="Təsvir" value={practiceForm.description} onChange={(e) => setPracticeForm({ ...practiceForm, description: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <input type="text" placeholder="Nəticəyə təsiri" value={practiceForm.impact_summary} onChange={(e) => setPracticeForm({ ...practiceForm, impact_summary: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <button type="submit" className="w-full py-2.5 rounded-xl bg-[#159B75] text-white text-xs font-semibold">Direktor Təsdiqinə Göndər</button>
              </form>
            </div>
          )}

          {/* 10. NOTIFICATIONS & SUPPORT MESSAGES */}
          {activeTab === 'notifications' && (
            <div className="grid lg:grid-cols-3 gap-6">
              <form onSubmit={sendSupportMsg} className="bg-white p-5 rounded-2xl border border-slate-200 space-y-3 h-fit">
                <h2 className="text-sm font-bold">Rəhbərliyə Müraciət / Kilid Açma Sorğusu</h2>
                <select value={msgCategory} onChange={(e) => setMsgCategory(e.target.value)} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs">
                  <option>KSQ / BSQ kilidinin açılması</option>
                  <option>Sinif və ya şagird siyahısı düzəlişi</option>
                  <option>Texniki dəstək</option>
                </select>
                <input type="text" placeholder="Başlıq" value={msgTitle} onChange={(e) => setMsgTitle(e.target.value)} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <textarea rows={3} placeholder="Ətraflı məlumat" value={msgBody} onChange={(e) => setMsgBody(e.target.value)} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <button type="submit" className="w-full py-2.5 rounded-xl bg-[#3478DB] text-white text-xs font-semibold">Göndər</button>
              </form>

              <div className="lg:col-span-2 space-y-3">
                <h2 className="text-sm font-bold">Bildirişlər</h2>
                {notifications.map((n) => (
                  <div key={n.id} className="bg-white p-4 rounded-2xl border border-slate-200">
                    <div className="flex justify-between font-bold text-xs"><span>{n.title}</span><span className="text-slate-400">{new Date(n.created_at).toLocaleDateString('az-AZ')}</span></div>
                    <p className="text-xs text-slate-600 mt-1">{n.body}</p>
                  </div>
                ))}
                <h2 className="text-sm font-bold pt-2">Göndərdiyim Müraciətlər</h2>
                {myMessages.map((m) => (
                  <div key={m.id} className="bg-white p-4 rounded-2xl border border-slate-200">
                    <div className="flex justify-between text-xs font-bold"><span>{m.title}</span><span className="text-[#159B75]">{m.status || 'Baxılır'}</span></div>
                    <p className="text-xs text-slate-600 mt-1">{m.message}</p>
                    {m.admin_reply && <p className="text-xs text-[#3478DB] mt-1 font-medium">Cavab: {m.admin_reply}</p>}
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* 11. PROFILE */}
          {activeTab === 'profile' && (
            <form onSubmit={saveProfile} className="bg-white p-6 rounded-2xl border border-slate-200 max-w-lg space-y-4">
              <h2 className="text-base font-bold">Şəxsi Profil Məlumatları</h2>
              <div>
                <label className="block text-xs font-semibold mb-1">Ad, Soyad</label>
                <input type="text" value={editFullName} onChange={(e) => setEditFullName(e.target.value)} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
              </div>
              <div>
                <label className="block text-xs font-semibold mb-1">Telefon</label>
                <input type="text" value={editPhone} onChange={(e) => setEditPhone(e.target.value)} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
              </div>
              <div>
                <label className="block text-xs font-semibold mb-1">Əsas Fənn</label>
                <select value={editSubject} onChange={(e) => setEditSubject(e.target.value)} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs">
                  {subjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                </select>
              </div>
              <button type="submit" className="px-5 py-2.5 rounded-xl bg-[#3478DB] text-white text-xs font-semibold">Yadda Saxla</button>
            </form>
          )}
        </main>
      </div>
    </div>
  );
}
