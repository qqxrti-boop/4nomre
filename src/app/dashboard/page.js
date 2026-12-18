'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase, formatDuration } from '../../lib/supabase';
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
  calculateGradeWithRules,
  computeSemesterResult,
  computeStudentDevelopmentMap,
  isBsqAllowedForClassAndSubject,
} from '../../lib/analytics';
import {
  LayoutDashboard, Layers, ClipboardEdit, CheckCircle2, FileCheck2,
  Calculator, CalendarRange, CalendarDays, BarChart3, Target, Bell, User,
  LogOut, RefreshCw, Lock, Unlock, Plus, Printer, Download,
  Wifi, WifiOff, Cloud, AlertCircle, Shield, ArrowLeft, ExternalLink, Award, Eye, Menu, X, Trash2,
} from 'lucide-react';

const STANDARD_CLASSES = [
  '2a','2b','3a','3b','4a','4b','5a','5b','6a','6b',
  '7a','7b','8a','8b','9a','9b','10a','10b','11a','11b',
];

const MENU_ITEMS = [
  { id: 'overview', label: 'Ana səhifə', icon: LayoutDashboard },
  { id: 'classes', label: 'Fənn və sinif seç', icon: Layers },
  { id: 'ksq_dates', label: 'KSQ tarixlərini qeyd et', icon: CalendarDays },
  { id: 'ksq_entry', label: 'KSQ / BSQ daxil et', icon: ClipboardEdit },
  { id: 'my_ksq', label: 'Mənim KSQ nəticələrim', icon: CheckCircle2 },
  { id: 'semester', label: 'Yarımillik nəticələr', icon: Calculator },
  { id: 'annual', label: 'İllik nəticələr', icon: CalendarRange },
  { id: 'analysis', label: 'Nəticələrin təhlili', icon: BarChart3 },
  { id: 'tasks', label: 'İnkişaf tapşırıqlarım', icon: Target },
  { id: 'notifications', label: 'Bildirişlər', icon: Bell },
  { id: 'profile', label: 'Profilim', icon: User },
];

function getGradeMeta(g) {
  const n = Number(g);
  if (n === 5) return { text: '5 (Əla)', cls: 'bg-emerald-50 text-[#159B75] border-emerald-200' };
  if (n === 4) return { text: '4 (Yaxşı)', cls: 'bg-[#EAF2FF] text-[#3478DB] border-blue-200' };
  if (n === 3) return { text: '3 (Kafi)', cls: 'bg-amber-50 text-amber-700 border-amber-200' };
  if (n === 2) return { text: '2 (Qeyri-kafi)', cls: 'bg-rose-50 text-rose-700 border-rose-200' };
  return null;
}

function normClass(c = '') {
  return String(c || '').trim().toLowerCase().replace(/\s+/g, '');
}

function isSplitAllowedSubject(subjectName = '') {
  return /(xarici dil|ingilis|rus dili|alman|frans|ərəb|fars|ispan|fiziki tərbiyə|bədən tərbiyəsi)/i.test(subjectName);
}

export default function TeacherDashboard() {
  const router = useRouter();
  const [loading, setLoading] = useState(true);
  const [refreshing, setRefreshing] = useState(false);
  const [profile, setProfile] = useState(null);
  const [isViewAs, setIsViewAs] = useState(false);
  const [viewerProfile, setViewerProfile] = useState(null);
  const [viewAsTeachers, setViewAsTeachers] = useState([]);
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [activeTab, setActiveTab] = useState('overview');
  const tabRestoredRef = useRef(false);
  const lastLoadedTeacherIdRef = useRef(null);
  useEffect(() => {
    if (typeof window !== 'undefined') {
      const savedTab = sessionStorage.getItem('quba04_tab_teacher');
      if (savedTab) setActiveTab(savedTab);
      tabRestoredRef.current = true;
    }
  }, []);
  useEffect(() => {
    if (tabRestoredRef.current && typeof window !== 'undefined') {
      sessionStorage.setItem('quba04_tab_teacher', activeTab);
    }
  }, [activeTab]);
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
  const [activeAssignSubject, setActiveAssignSubject] = useState('');
  const [selectedClasses, setSelectedClasses] = useState([]);
  const [classesLocked, setClassesLocked] = useState(false);
  const [focusedClassCard, setFocusedClassCard] = useState(null);
  const [ksqSlotDates, setKsqSlotDates] = useState({});
  const [showEditDateBox, setShowEditDateBox] = useState(false);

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
    if (typeof window !== 'undefined') {
      if (entryClass) sessionStorage.setItem('quba04_teacher_entry_class', entryClass);
      if (entrySubject) sessionStorage.setItem('quba04_teacher_entry_subject', entrySubject);
      if (entryPeriodId) sessionStorage.setItem('quba04_teacher_entry_period', entryPeriodId);
    }
  }, [entryClass, entrySubject, entryPeriodId]);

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
    const teacherIdParam = params?.get('teacherId') || '';

    let activeProf = prof;
    if (['administrator', 'director', 'deputy'].includes(prof.role) && viewAsParam) {
      setIsViewAs(true);
      setViewerProfile(prof);
      const { data: tList } = await supabase
        .from('profiles')
        .select('*, schools(*)')
        .eq('school_id', prof.school_id)
        .order('full_name');
      const allStaff = tList || [];
      setViewAsTeachers(allStaff);

      if (teacherIdParam) {
        const matched = allStaff.find((t) => t.id === teacherIdParam);
        if (matched) activeProf = matched;
      } else if (prof.role === 'administrator') {
        const firstTeacher = allStaff.find((t) => t.role === 'teacher') || allStaff[0];
        if (firstTeacher) activeProf = firstTeacher;
      }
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

    setProfile(activeProf);
    setSchool(activeProf.schools || prof.schools);
    setEditFullName(activeProf.full_name || '');
    setEditPhone(activeProf.phone || '');
    setEditSubject(activeProf.subject || '');
    await refreshAll(activeProf);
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
      supabase.from('school_classes').select('*').order('grade_level').order('section_index'),
      supabase.from('students').select('*').order('class_name').order('full_name').range(0, 4999),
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
    setKsqPeriods(finalPeriods);
    const allTc = tcData || [];
    setAllTeacherClasses(allTc);
    const teacherChanged = lastLoadedTeacherIdRef.current !== profObj.id;
    lastLoadedTeacherIdRef.current = profObj.id;

    const myTcOnly = allTc.filter((c) => c.teacher_id === profObj.id);
    setMyClasses(myTcOnly);
    const savedSubjsFromClasses = [...new Set(myTcOnly.map((c) => c.subject).filter(Boolean))];
    const savedSubjsFromProfile = (profObj?.subject || '').split(',').map((x) => x.trim()).filter(Boolean);
    const initialSubjs = [...new Set([...savedSubjsFromClasses, ...savedSubjsFromProfile])];
    if (teacherChanged) {
      setSelectedSubjects(initialSubjs);
      setActiveAssignSubject(initialSubjs[0] || '');
      setSelectedClasses([]);
      setFocusedClassCard(myTcOnly[0] || null);
      setEntryPeriodId('');
      setScoresMap({});
      setCurrentSubmission(null);
      setKsqSlotDates({});
    } else if (initialSubjs.length) {
      setSelectedSubjects((prev) => (prev.length ? prev : initialSubjs));
      setActiveAssignSubject((prev) => (prev && initialSubjs.includes(prev) ? prev : initialSubjs[0]));
    }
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
    const savedSubj = typeof window !== 'undefined' ? sessionStorage.getItem('quba04_teacher_entry_subject') : '';
    const savedCls = typeof window !== 'undefined' ? sessionStorage.getItem('quba04_teacher_entry_class') : '';
    const savedPer = typeof window !== 'undefined' ? sessionStorage.getItem('quba04_teacher_entry_period') : '';
    setEntrySubject((prev) => (!teacherChanged && tcList.some((c) => c.subject === prev) ? prev : (tcList.some((c) => c.subject === savedSubj) ? savedSubj : firstSubj)));
    setEntryClass((prev) => (!teacherChanged && tcList.some((c) => c.class_name === prev) ? prev : (tcList.some((c) => c.class_name === savedCls) ? savedCls : firstCls)));
    if (!teacherChanged && savedPer && finalPeriods.some((p) => p.id === savedPer)) {
      setEntryPeriodId((prev) => prev || savedPer);
    }
    setSemSubject((prev) => (!teacherChanged && tcList.some((c) => c.subject === prev) ? prev : firstSubj));
    setSemClass((prev) => (!teacherChanged && tcList.some((c) => c.class_name === prev) ? prev : firstCls));
    if (!newClassSubject) setNewClassSubject(firstSubj || profObj.subject || subjData?.[0]?.name || '');
    const { data: freshProf } = await supabase
      .from('profiles')
      .select('permissions, assigned_classes')
      .eq('id', profObj.id)
      .maybeSingle();
    const effectivePerms = freshProf?.permissions ?? profObj.permissions ?? {};
    const effectiveAssigned = freshProf?.assigned_classes ?? profObj.assigned_classes ?? [];
    if (freshProf) {
      setProfile((prev) => prev ? { ...prev, permissions: effectivePerms, assigned_classes: effectiveAssigned } : prev);
    }
    if (effectivePerms.classes_locked === false) {
      if (typeof window !== 'undefined') {
        localStorage.removeItem(`quba04_teacher_classes_locked_${profObj.id}`);
      }
      setClassesLocked(false);
    } else if (effectivePerms.classes_locked === true) {
      if (typeof window !== 'undefined') {
        localStorage.setItem(`quba04_teacher_classes_locked_${profObj.id}`, '1');
      }
      setClassesLocked(true);
    } else if (typeof window !== 'undefined') {
      const storedLock = localStorage.getItem(`quba04_teacher_classes_locked_${profObj.id}`) === '1';
      const hasAssigned = Array.isArray(effectiveAssigned) && effectiveAssigned.length > 0;
      setClassesLocked(storedLock || hasAssigned);
    }
    setRefreshing(false);
  }

  function getIsolatedKsqPeriods(targetCls, targetSubj) {
    return ksqPeriods.filter((p) => {
      if ((p.eval_type || 'KSQ') === 'BSQ') return false;
      return (
        p.teacher_id === profile?.id &&
        normClass(p.class_name) === normClass(targetCls) &&
        p.subject === targetSubj
      );
    });
  }

  const visiblePeriodsForEntryClass = ksqPeriods.filter((p) => {
    if ((p.eval_type || 'KSQ') === 'BSQ') {
      if (!isBsqAllowedForClassAndSubject(entryClass, entrySubject)) return false;
      if (!Array.isArray(p.target_classes) || p.target_classes.length === 0) return true;
      return p.target_classes.some((tc) => normClass(tc) === normClass(entryClass));
    }
    if (p.teacher_id && p.class_name && p.subject) {
      return (
        p.teacher_id === profile?.id &&
        normClass(p.class_name) === normClass(entryClass) &&
        p.subject === entrySubject
      );
    }
    return submissions.some(
      (s) =>
        s.ksq_period_id === p.id &&
        normClass(s.class_name) === normClass(entryClass) &&
        s.subject === entrySubject
    );
  });
  const selectedPeriodObj = visiblePeriodsForEntryClass.find((p) => p.id === entryPeriodId) || visiblePeriodsForEntryClass[0] || null;
  const entryModeType = selectedPeriodObj?.eval_type || 'KSQ';
  const filteredPeriods = visiblePeriodsForEntryClass;

  useEffect(() => {
    if (activeTab === 'ksq_entry' && visiblePeriodsForEntryClass.length > 0) {
      const stillValid = visiblePeriodsForEntryClass.some((p) => p.id === entryPeriodId);
      if (!stillValid) setEntryPeriodId(visiblePeriodsForEntryClass[0].id);
    }
  }, [activeTab, entryClass, ksqPeriods.length]);

  async function saveOrUpdateKsqSlot(slotNum, dateVal, targetCls, targetSubj) {
    const cls = targetCls || focusedClassCard?.class_name || entryClass;
    const subj = targetSubj || focusedClassCard?.subject || entrySubject;
    if (!cls || !subj) { showToast('Sinif və fənn seçilməyib', 'error'); return; }
    const title = `KSQ ${slotNum}`;
    const existing = ksqPeriods.find(
      (p) =>
        (p.eval_type || 'KSQ') !== 'BSQ' &&
        p.teacher_id === profile?.id &&
        normClass(p.class_name) === normClass(cls) &&
        p.subject === subj &&
        p.title.toLowerCase() === title.toLowerCase()
    );
    const useDate = dateVal || new Date().toISOString().slice(0, 10);
    if (existing) {
      await updatePeriodDate(existing.id, useDate);
      return;
    }
    const { data, error } = await supabase
      .from('ksq_periods')
      .insert({
        school_id: profile.school_id,
        teacher_id: profile.id,
        class_name: cls,
        subject: subj,
        title,
        ksq_date: useDate,
        eval_type: 'KSQ',
        semester: slotNum <= 4 ? 1 : 2,
      })
      .select()
      .single();
    if (error) { showToast(error.message, 'error'); return; }
    if (data) setKsqPeriods((prev) => [...prev, data]);
    showToast(`${cls} (${subj}) • ${title} tarixi yadda saxlanıldı`);
  }

  async function deleteKsqPeriod(periodId) {
    if (!periodId) return;
    const { error } = await supabase.from('ksq_periods').delete().eq('id', periodId);
    if (error) { showToast(error.message, 'error'); return; }
    setKsqPeriods((prev) => prev.filter((p) => p.id !== periodId));
    showToast('KSQ tarixi silindi');
  }

  async function deleteDraftSubmission() {
    if (!currentSubmission) { showToast('Silinəcək qaralama yoxdur', 'error'); return; }
    if (locked) { showToast('Kilidlənmiş KSQ silinə bilməz', 'error'); return; }
    const { error } = await supabase.from('ksq_submissions').delete().eq('id', currentSubmission.id);
    if (error) { showToast(error.message, 'error'); return; }
    setCurrentSubmission(null);
    setScoresMap({});
    setPrevScoresMap({});
    showToast('KSQ qaralaması silindi');
    refreshAll();
  }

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
      const perObj = ksqPeriods.find((p) => p.id === entryPeriodId);
      setMyScores((prev) => {
        const others = prev.filter((sc) => !(
          sc.ksq_submissions?.subject === entrySubject &&
          normClass(sc.ksq_submissions?.class_name) === normClass(entryClass) &&
          sc.ksq_submissions?.ksq_period_id === entryPeriodId
        ));
        const liveRows = Object.entries(mapSnapshot)
          .filter(([, v]) => v && (v.is_absent || (v.score !== '' && v.score !== null && v.score !== undefined)))
          .map(([sid, v]) => ({
            student_id: sid,
            score: v.is_absent ? null : Number(v.score),
            grade: v.is_absent ? null : calculateGradeWithRules(v.score, rules),
            is_absent: Boolean(v.is_absent),
            ksq_submissions: {
              teacher_id: profile.id,
              subject: entrySubject,
              class_name: entryClass,
              ksq_period_id: entryPeriodId,
              ksq_periods: perObj || { eval_type: 'KSQ', semester: 1 },
            },
          }));
        return [...others, ...liveRows];
      });
      if (shouldConfirm) {
        showToast(isSplitAllowedSubject(entrySubject) ? 'Qrup nəticəsi təsdiqləndi. Digər müəllim də təsdiq etdikdə KSQ-lər avtomatik birləşdiriləcək.' : 'Qiymətləndirmə yekun təsdiqləndi (24 saat redaktə pəncərəsi aktivdir)');
        setShowConfirmModal(false);
        await loadCurrentSubmission();
        await refreshAll();
      }
    } catch (err) {
      setSyncStatus('error');
      if (shouldConfirm) showToast(err.message || 'Xəta baş verdi', 'error');
    }
  }

  async function addTeacherKsqDate(e, overrideCls, overrideSubj, directDate) {
    if (e && e.preventDefault) e.preventDefault();
    const useDate = directDate || tKsqDate;
    const useTitle = tKsqTitle.trim();
    if (!useTitle || !useDate) {
      if (!directDate) showToast('Ad və tarixi daxil edin', 'error');
      return;
    }
    const targetCls = overrideCls || focusedClassCard?.class_name || entryClass || null;
    const targetSubj = overrideSubj || focusedClassCard?.subject || entrySubject || null;
    const monthNum = Number(useDate.slice(5, 7));
    const autoSemester = (monthNum >= 2 && monthNum <= 8) ? 2 : 1;
    const { data, error } = await supabase
      .from('ksq_periods')
      .insert({
        school_id: profile.school_id,
        teacher_id: profile.id,
        class_name: targetCls,
        subject: targetSubj,
        title: useTitle,
        ksq_date: useDate,
        eval_type: 'KSQ',
        semester: autoSemester,
      })
      .select()
      .single();
    if (error) { showToast(error.message, 'error'); return; }
    showToast(`${useTitle} tarixi avtomatik yadda saxlanıldı`);
    setTKsqTitle('');
    setTKsqDate('');
    setShowKsqForm(false);
    await refreshAll();
    if (data?.id) setEntryPeriodId(data.id);
  }

  function toggleSelectedSubject(subjName) {
    if (classesLocked) return;
    setSelectedSubjects((prev) => {
      const next = prev.includes(subjName) ? prev.filter((s) => s !== subjName) : [...prev, subjName];
      if (!prev.includes(subjName)) setActiveAssignSubject(subjName);
      else if (activeAssignSubject === subjName) setActiveAssignSubject(next[0] || '');
      return next;
    });
  }

  async function saveTeacherSubjects() {
    if (classesLocked) return;
    if (!selectedSubjects.length) { showToast('Ən azı bir fənn seçin', 'error'); return; }
    const { error } = await supabase
      .from('profiles')
      .update({ subject: selectedSubjects.join(', ') })
      .eq('id', profile.id);
    if (error) { showToast(error.message, 'error'); return; }
    if (!activeAssignSubject || !selectedSubjects.includes(activeAssignSubject)) {
      setActiveAssignSubject(selectedSubjects[0]);
    }
    showToast(`${selectedSubjects.length} fənn yadda saxlanıldı`);
  }

  function toggleSelectedClass(clsName) {
    if (classesLocked) return;
    setSelectedClasses((prev) => prev.includes(clsName) ? prev.filter((c) => c !== clsName) : [...prev, clsName]);
  }

  async function addTeacherClassPair(e) {
    e.preventDefault();
    if (classesLocked) { showToast('Seçiminiz kilidlənib, dəyişiklik edə bilməzsiniz', 'error'); return; }
    const targetSubj = activeAssignSubject || selectedSubjects[0] || newClassSubject;
    const subjList = targetSubj ? [targetSubj] : [];
    const clsList = selectedClasses.length ? selectedClasses : (newClassName ? [newClassName] : []);
    if (!subjList.length || !clsList.length) {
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
    subjList.forEach((subj) => {
      clsList.forEach((cls) => {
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
    setSelectedClasses([]);
    refreshAll();
  }

  async function lockTeacherClasses() {
    if (!myClasses.length) { showToast('Əvvəlcə ən azı bir fənn və sinif əlavə edin', 'error'); return; }
    const nextPermissions = { ...(profile?.permissions || {}), classes_locked: true, classes_locked_at: new Date().toISOString().slice(0, 10) };
    const { error } = await supabase
      .from('profiles')
      .update({ permissions: nextPermissions })
      .eq('id', profile.id);
    if (error) { showToast(error.message, 'error'); return; }
    setProfile((prev) => prev ? { ...prev, permissions: nextPermissions } : prev);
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
  const rawCls = [...new Set([...schoolClasses.map((c) => c.class_name), ...students.map((s) => s.class_name)].filter(Boolean))];
  const availableClasses = (rawCls.length ? rawCls : STANDARD_CLASSES).sort((a, b) => a.localeCompare(b, 'az', { numeric: true }));

  const entryStudents = students.filter((s) => normClass(s.class_name) === normClass(entryClass));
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

  // Live Semester & Annual computation (merges DB myScores with active scoresMap keystrokes)
  const semStudents = students.filter((s) => normClass(s.class_name) === normClass(semClass));
  function getLiveStudentSemesterData(studentId, targetSubject, targetClass, semesterNum) {
    const isEditingThisPair = targetSubject === entrySubject && normClass(targetClass) === normClass(entryClass);
    const activePeriod = selectedPeriodObj;
    const activePeriodId = activePeriod?.id;

    const stScores = myScores.filter((sc) =>
      sc.student_id === studentId &&
      sc.ksq_submissions?.subject === targetSubject &&
      normClass(sc.ksq_submissions?.class_name) === normClass(targetClass) &&
      Number(sc.ksq_submissions?.ksq_periods?.semester || 1) === Number(semesterNum) &&
      !(isEditingThisPair && activePeriodId && sc.ksq_submissions?.ksq_period_id === activePeriodId) &&
      !sc.is_absent &&
      sc.score !== null &&
      sc.score !== ''
    );

    const ksqVals = stScores.filter((sc) => (sc.ksq_submissions?.ksq_periods?.eval_type || 'KSQ') === 'KSQ').map((sc) => Number(sc.score));
    let bsqItem = stScores.find((sc) => sc.ksq_submissions?.ksq_periods?.eval_type === 'BSQ');
    let bsqVal = bsqItem ? Number(bsqItem.score) : null;

    if (isEditingThisPair && activePeriod && Number(activePeriod.semester || 1) === Number(semesterNum)) {
      const liveItem = scoresMap[studentId];
      if (liveItem && !liveItem.is_absent && liveItem.score !== '' && liveItem.score !== null && liveItem.score !== undefined) {
        if ((activePeriod.eval_type || 'KSQ') === 'BSQ') {
          bsqVal = Number(liveItem.score);
        } else {
          ksqVals.push(Number(liveItem.score));
        }
      }
    }
    return computeSemesterResult(ksqVals, bsqVal, rules);
  }

  function getStudentSemesterData(studentId, semesterNum) {
    return getLiveStudentSemesterData(studentId, semSubject, semClass, semesterNum);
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
        <div className="bg-[#172B4D] text-white px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs font-medium print:hidden">
          <div className="flex flex-wrap items-center gap-2">
            <Shield className="w-4 h-4 text-[#159B75] shrink-0" />
            <span>
              Müəllim Kabinetinə Baxış: <strong>{profile?.full_name}</strong>
            </span>
            {viewAsTeachers.length > 0 && (
              <select
                value={profile?.id || ''}
                onChange={async (e) => {
                  const target = viewAsTeachers.find((t) => t.id === e.target.value);
                  if (!target) return;
                  setProfile(target);
                  setSchool(target.schools || viewerProfile?.schools || school);
                  setEditFullName(target.full_name || '');
                  setEditPhone(target.phone || '');
                  setEditSubject(target.subject || '');
                  if (typeof window !== 'undefined') {
                    const url = new URL(window.location.href);
                    url.searchParams.set('teacherId', target.id);
                    window.history.replaceState({}, '', url.toString());
                  }
                  await refreshAll(target);
                }}
                className="ml-2 px-2.5 py-1 rounded-lg bg-white text-[#172B4D] text-xs font-bold border border-white/20"
              >
                {viewAsTeachers.map((t) => (
                  <option key={t.id} value={t.id}>
                    {t.full_name} ({t.role === 'teacher' ? 'Müəllim' : t.role === 'director' ? 'Direktor' : t.role === 'deputy' ? 'Müavin' : t.role})
                  </option>
                ))}
              </select>
            )}
          </div>
          <button
            onClick={() => {
              const r = viewerProfile?.role || profile?.role;
              router.push(r === 'director' ? '/director' : r === 'deputy' ? '/deputy' : '/admin');
            }}
            className="inline-flex items-center gap-1.5 bg-white/15 hover:bg-white/25 px-3 py-1 rounded-lg transition"
          >
            <ArrowLeft className="w-3.5 h-3.5" />{' '}
            {(viewerProfile?.role || profile?.role) === 'director'
              ? 'Direktor Panelinə Qayıt'
              : (viewerProfile?.role || profile?.role) === 'deputy'
                ? 'Müavin Panelinə Qayıt'
                : 'Admin Panelinə Qayıt'}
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
            {isSplitAllowedSubject(entrySubject) && (
              <div className="bg-blue-50 border border-blue-200 text-[#172B4D] rounded-xl p-3 text-xs leading-relaxed">
                <strong>Bölünmüş qrup rejimi ({entrySubject}):</strong> Yalnız öz qrupunuzdakı şagirdlərə bal yazıb (məsələn, 10 şagird) dərhal təsdiq edə bilərsiniz. Digər müəllim də öz qrupunu təsdiq etdikdə hər iki KSQ avtomatik birləşdiriləcək.
              </div>
            )}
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

          {/* 2. FƏNN VƏ SİNİF SEÇ (A və B Sütunu) */}
          {activeTab === 'classes' && (
            <div className="space-y-5">
              {classesLocked && (
                <div className="bg-emerald-50 border border-emerald-200 p-4 rounded-2xl flex items-start gap-3 text-xs text-emerald-900">
                  <Lock className="w-4 h-4 text-[#159B75] shrink-0 mt-0.5" />
                  <div>
                    <strong>Fənn və sinif seçiminiz təsdiqlənib və kilidlənib.</strong>
                    <p className="mt-0.5 text-emerald-800">Başqa sinif və fənlərə müdaxilə bağlıdır. KSQ tarixlərini təyin etmək üçün "KSQ tarixlərini qeyd et" bölməsinə keçin.</p>
                  </div>
                </div>
              )}

              <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
                {/* A SÜTUNU: Tədris Etdiyim Fənlər */}
                <div className="lg:col-span-5 bg-white p-5 sm:p-6 rounded-2xl border border-slate-200 space-y-4 shadow-sm">
                  <div>
                    <h2 className="text-base font-bold text-[#172B4D]">1. Tədris Etdiyim Fənlər</h2>
                    <p className="text-xs text-slate-500 mt-0.5">Bir və ya bir neçə fənni klikləyib seçin; sağda həmin fənn üzrə siniflər açılacaq</p>
                  </div>

                  <div>
                    <span className="inline-block px-3 py-1 rounded-full bg-[#EAF2FF] text-[#3478DB] text-xs font-bold">
                      Seçilmiş: {selectedSubjects.length} fənn
                    </span>
                  </div>

                  <div className="flex flex-wrap gap-2">
                    {subjects.map((s) => {
                      const isSel = selectedSubjects.includes(s.name);
                      const isCurr = activeAssignSubject === s.name;
                      return (
                        <button
                          key={s.id}
                          type="button"
                          disabled={classesLocked}
                          onClick={() => toggleSelectedSubject(s.name)}
                          className={`px-3 py-2 rounded-xl text-xs font-bold border transition inline-flex items-center gap-1.5 ${
                            isCurr
                              ? 'bg-[#3478DB] text-white border-[#3478DB] shadow-sm'
                              : isSel
                                ? 'bg-[#EAF2FF] text-[#172B4D] border-[#3478DB]/40'
                                : 'bg-[#F4F7FB] text-slate-700 border-slate-200 hover:bg-[#EAF2FF]/60'
                          } ${classesLocked ? 'opacity-70 cursor-not-allowed' : ''}`}
                        >
                          {isSel && <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />}
                          {s.name}
                        </button>
                      );
                    })}
                  </div>

                  {!classesLocked && (
                    <div className="pt-2 border-t border-slate-100">
                      <button
                        type="button"
                        onClick={saveTeacherSubjects}
                        className="px-4 py-2.5 rounded-xl bg-[#3478DB] hover:bg-[#172B4D] text-white text-xs font-bold transition shadow-sm"
                      >
                        Fənləri Yadda Saxla
                      </button>
                    </div>
                  )}
                </div>

                {/* B SÜTUNU: Fənnə Görə Sinif Seçimi */}
                <div className="lg:col-span-7 bg-white p-5 sm:p-6 rounded-2xl border border-slate-200 space-y-4 shadow-sm">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h2 className="text-base font-bold text-[#172B4D]">2. Fənnə Görə Sinif Seçimi</h2>
                      <p className="text-xs text-slate-500 mt-0.5">Seçdiyiniz fənn üzrə dərs dediyiniz sinifləri işarələyib aktiv edin</p>
                    </div>
                    <span className="px-3 py-1 rounded-full bg-emerald-50 text-[#159B75] border border-emerald-200 text-xs font-bold">
                      Aktiv: {myClasses.length} sinif
                    </span>
                  </div>

                  {selectedSubjects.length > 0 ? (
                    <div className="space-y-3">
                      <div>
                        <div className="text-[11px] font-semibold text-slate-500 mb-1.5">Hansı fənn üçün sinif seçirsiniz:</div>
                        <div className="flex flex-wrap gap-1.5">
                          {selectedSubjects.map((subj) => {
                            const isAct = (activeAssignSubject || selectedSubjects[0]) === subj;
                            return (
                              <button
                                key={subj}
                                type="button"
                                onClick={() => { setActiveAssignSubject(subj); setSelectedClasses([]); }}
                                className={`px-3 py-1.5 rounded-xl text-xs font-bold border transition ${
                                  isAct
                                    ? 'bg-[#172B4D] text-white border-[#172B4D] shadow-sm'
                                    : 'bg-[#F4F7FB] text-slate-700 border-slate-200 hover:bg-[#EAF2FF]'
                                }`}
                              >
                                {subj}
                              </button>
                            );
                          })}
                        </div>
                      </div>

                      {(() => {
                        const curSubj = activeAssignSubject || selectedSubjects[0];
                        return (
                          <form onSubmit={addTeacherClassPair} className="space-y-3">
                            <div className="text-xs">
                              <span className="font-bold text-[#3478DB]">{curSubj}</span> <span className="text-slate-600">fənni üzrə siniflər</span>
                              <div className="text-[11px] text-slate-400 mt-0.5">
                                {isSplitAllowedSubject(curSubj)
                                  ? `Qeyd: "${curSubj}" bölünmə fənn olduğu üçün bir neçə müəllim eyni sinfi seçə bilər.`
                                  : `Qeyd: "${curSubj}" fənni üzrə başqa müəllimin seçdiyi siniflər kilidlidir.`}
                              </div>
                            </div>

                            <div className="flex flex-wrap gap-1.5">
                              {availableClasses.map((c) => {
                                const alreadyMine = myClasses.some((tc) => tc.subject === curSubj && normClass(tc.class_name) === normClass(c));
                                const takenByOther = !isSplitAllowedSubject(curSubj) && allTeacherClasses.some(
                                  (tc) => tc.teacher_id !== profile?.id && tc.subject === curSubj && normClass(tc.class_name) === normClass(c)
                                );
                                const isSel = selectedClasses.includes(c);
                                return (
                                  <button
                                    key={c}
                                    type="button"
                                    disabled={classesLocked || takenByOther || alreadyMine}
                                    onClick={() => toggleSelectedClass(c)}
                                    className={`px-2.5 py-1.5 rounded-lg text-xs font-bold border transition ${
                                      alreadyMine
                                        ? 'bg-emerald-50 text-[#159B75] border-emerald-300 cursor-default'
                                        : takenByOther
                                          ? 'bg-slate-100 text-slate-400 border-slate-200 cursor-not-allowed line-through'
                                          : isSel
                                            ? 'bg-[#3478DB] text-white border-[#3478DB] shadow-sm'
                                            : 'bg-white text-[#172B4D] border-slate-200 hover:bg-[#EAF2FF]'
                                    }`}
                                  >
                                    {alreadyMine ? `${c} ✓` : takenByOther ? `${c} (Tutulub)` : c}
                                  </button>
                                );
                              })}
                            </div>

                            {!classesLocked && (
                              <button
                                type="submit"
                                className="px-4 py-2.5 rounded-xl bg-[#3478DB] hover:bg-[#172B4D] text-white text-xs font-bold inline-flex items-center gap-1.5 shadow-sm transition"
                              >
                                <Plus className="w-4 h-4" /> Seçilmiş Sinif(lər)i Aktiv Et
                              </button>
                            )}
                          </form>
                        );
                      })()}
                    </div>
                  ) : (
                    <div className="p-6 rounded-xl bg-[#F4F7FB] text-center text-xs text-slate-500">
                      Sol tərəfdən ən azı bir fənn seçin ki, sinif siyahısı açılsın.
                    </div>
                  )}

                  {/* Aktiv Fənn və Siniflərim + Kilidləmə */}
                  <div className="pt-4 border-t border-slate-100 space-y-3">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <h3 className="text-xs font-bold text-[#172B4D]">Aktiv Fənn və Siniflərim ({myClasses.length})</h3>
                      <div className="flex flex-wrap items-center gap-2">
                        {!classesLocked && myClasses.length > 0 && (
                          <button
                            type="button"
                            onClick={lockTeacherClasses}
                            className="px-3 py-1.5 rounded-xl bg-[#159B75] text-white text-xs font-bold inline-flex items-center gap-1.5 hover:opacity-90"
                          >
                            <Lock className="w-3.5 h-3.5" /> Seçimi Təsdiqlə və Kilidlə
                          </button>
                        )}
                        {myClasses.length > 0 && (
                          <button
                            type="button"
                            onClick={() => setActiveTab('ksq_dates')}
                            className="px-3 py-1.5 rounded-xl bg-[#EAF2FF] text-[#3478DB] text-xs font-bold hover:bg-blue-100"
                          >
                            KSQ tarixlərini qeyd et →
                          </button>
                        )}
                      </div>
                    </div>

                    <div className="flex flex-wrap gap-2">
                      {myClasses.length ? myClasses.map((tc) => (
                        <span
                          key={tc.id}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#F4F7FB] border border-slate-200 text-xs font-semibold text-[#172B4D]"
                        >
                          <strong className="text-[#3478DB]">{tc.class_name}</strong> • {tc.subject}
                          {!classesLocked && (
                            <button
                              type="button"
                              onClick={() => removeTeacherClassPair(tc.id)}
                              className="text-rose-500 hover:text-rose-700 font-bold ml-1"
                              title="Çıxar"
                            >
                              ×
                            </button>
                          )}
                        </span>
                      )) : (
                        <span className="text-xs text-slate-400">Hələ aktiv sinif-fənn cütlüyü yoxdur.</span>
                      )}
                    </div>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* 2.5 KSQ TARİXLƏRİNİ QEYD ET (Şəkil 2 — Hər sinif və müəllim üzrə tam izolyasiya) */}
          {activeTab === 'ksq_dates' && (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
              {/* Sol Sütun: Sinif və Fənn Kartları */}
              <div className="lg:col-span-4 bg-white p-4 sm:p-5 rounded-2xl border border-slate-200 space-y-3 shadow-sm">
                <div className="flex items-center justify-between gap-2">
                  <div>
                    <h2 className="text-sm font-bold text-[#172B4D]">KSQ Tarixləri ({myClasses.length})</h2>
                    <p className="text-[11px] text-slate-500">Sinif seçin, sağda tarixlər açılır</p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setActiveTab('classes')}
                    className="text-xs font-bold text-[#3478DB] hover:underline"
                  >
                    + Düzəlt
                  </button>
                </div>

                <div className="space-y-2 max-h-[560px] overflow-y-auto pr-1">
                  {myClasses.length ? myClasses.map((tc) => {
                    const activeTarget = focusedClassCard || myClasses[0];
                    const isFocused = activeTarget?.id === tc.id;
                    const stCount = students.filter((s) => normClass(s.class_name) === normClass(tc.class_name)).length;
                    const pairDatesCount = getIsolatedKsqPeriods(tc.class_name, tc.subject).length;
                    return (
                      <button
                        key={tc.id}
                        type="button"
                        onClick={() => setFocusedClassCard(tc)}
                        className={`w-full text-left p-3.5 rounded-2xl border transition flex items-center justify-between gap-2 ${
                          isFocused
                            ? 'bg-[#3478DB] text-white border-[#3478DB] shadow-md'
                            : 'bg-[#F4F7FB]/60 text-[#172B4D] border-slate-200 hover:border-[#3478DB]'
                        }`}
                      >
                        <div className="min-w-0">
                          <div className="font-bold text-sm truncate">{tc.class_name} sinfi</div>
                          <div className={`text-xs font-semibold truncate ${isFocused ? 'text-blue-100' : 'text-[#3478DB]'}`}>{tc.subject}</div>
                          <div className={`text-[11px] mt-0.5 ${isFocused ? 'text-blue-100/90' : 'text-slate-400'}`}>{stCount} şagird</div>
                        </div>
                        <span className={`px-2.5 py-1 rounded-full text-[11px] font-bold shrink-0 ${
                          isFocused
                            ? 'bg-white/20 text-white'
                            : pairDatesCount > 0
                              ? 'bg-emerald-100 text-[#159B75]'
                              : 'bg-slate-200/70 text-slate-600'
                        }`}>
                          {pairDatesCount} tarix
                        </span>
                      </button>
                    );
                  }) : (
                    <div className="p-6 text-center text-xs text-slate-400 space-y-2">
                      <p>Əvvəlcə "Fənn və sinif seç" bölməsindən siniflərinizi aktiv edin.</p>
                      <button type="button" onClick={() => setActiveTab('classes')} className="px-3 py-1.5 rounded-xl bg-[#3478DB] text-white font-bold">
                        Fənn və sinif seç
                      </button>
                    </div>
                  )}
                </div>
              </div>

              {/* Sağ Sütun: Seçilmiş Sinif və Fənn üzrə KSQ 1 – KSQ 8 Tarixləri */}
              <div className="lg:col-span-8 bg-white p-5 sm:p-6 rounded-2xl border border-slate-200 space-y-4 shadow-sm">
                {(() => {
                  const targetCard = focusedClassCard || myClasses[0];
                  if (!targetCard) {
                    return <div className="py-12 text-center text-xs text-slate-400">Tarix təyin etmək üçün soldan sinif və fənn seçin.</div>;
                  }
                  const todayIso = new Date().toISOString().slice(0, 10);
                  const pairPeriods = getIsolatedKsqPeriods(targetCard.class_name, targetCard.subject);

                  return (
                    <>
                      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-3">
                        <div>
                          <h3 className="text-base font-bold text-[#172B4D]">
                            {targetCard.class_name} sinfi ({targetCard.subject}) — KSQ Tarixləri (KSQ 1 – KSQ 8)
                          </h3>
                          <p className="text-xs text-slate-500 mt-0.5">
                            Tarixi seçdiyiniz anda avtomatik yadda saxlanılır (yalnız {targetCard.class_name} sinfi • {targetCard.subject} fənninə aid olur; BSQ tarixləri yalnız rəhbərlik tərəfindən əlavə edilir)
                          </p>
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            setEntrySubject(targetCard.subject);
                            setEntryClass(targetCard.class_name);
                            setActiveTab('ksq_entry');
                          }}
                          className="px-3.5 py-2 rounded-xl bg-[#159B75] text-white text-xs font-bold hover:opacity-90 shrink-0"
                        >
                          Bal daxil et →
                        </button>
                      </div>

                      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                        {[1, 2, 3, 4, 5, 6, 7, 8].map((num) => {
                          const slotTitle = `KSQ ${num}`;
                          const existing = pairPeriods.find((p) => p.title.toLowerCase() === slotTitle.toLowerCase());
                          const slotKey = `${targetCard.id}__${num}`;
                          const slotVal = ksqSlotDates[slotKey] ?? existing?.ksq_date ?? '';
                          return (
                            <div
                              key={slotKey}
                              className={`p-3.5 rounded-2xl border flex flex-wrap items-center justify-between gap-2 ${
                                existing ? 'bg-emerald-50/60 border-emerald-300' : 'bg-[#F4F7FB]/50 border-slate-200'
                              }`}
                            >
                              <div>
                                <div className="flex items-center gap-2">
                                  <span className="font-bold text-sm text-[#172B4D]">{slotTitle}</span>
                                  {existing ? (
                                    <span className="px-2 py-0.5 rounded-full bg-emerald-100 text-[#159B75] text-[10px] font-bold">Yadda saxlanılıb</span>
                                  ) : (
                                    <span className="px-2 py-0.5 rounded-full bg-slate-200/70 text-slate-600 text-[10px] font-semibold">Tarix seçin</span>
                                  )}
                                </div>
                                <div className="text-[11px] text-slate-500 mt-0.5">
                                  {existing ? `Tarix: ${existing.ksq_date}` : 'Tarix seçilməyib'}
                                </div>
                              </div>
                              <div className="flex items-center gap-1.5">
                                <input
                                  type="date"
                                  value={slotVal}
                                  onChange={(e) => {
                                    const newDate = e.target.value;
                                    setKsqSlotDates((prev) => ({ ...prev, [slotKey]: newDate }));
                                    if (newDate) saveOrUpdateKsqSlot(num, newDate, targetCard.class_name, targetCard.subject);
                                  }}
                                  className="px-2.5 py-1.5 rounded-xl border border-slate-200 bg-white text-xs"
                                />
                                {existing && (
                                  <button
                                    type="button"
                                    onClick={() => deleteKsqPeriod(existing.id)}
                                    className="px-2.5 py-1.5 rounded-xl bg-rose-50 text-rose-600 text-xs font-bold border border-rose-200 hover:bg-rose-100"
                                  >
                                    Sil
                                  </button>
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>

                      {/* Əlavə KSQ Tarixi Qeyd Et */}
                      <form onSubmit={(e) => addTeacherKsqDate(e, targetCard.class_name, targetCard.subject)} className="grid grid-cols-1 sm:grid-cols-3 gap-3 pt-3 border-t border-slate-100 items-end">
                        <div>
                          <label className="block text-[11px] font-semibold text-slate-500 mb-1">Əlavə KSQ Adı</label>
                          <input type="text" placeholder="KSQ 9" value={tKsqTitle} onChange={(e) => setTKsqTitle(e.target.value)} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                        </div>
                        <div>
                          <label className="block text-[11px] font-semibold text-slate-500 mb-1">Tarix (seçildikdə avtomatik saxlanır)</label>
                          <input
                            type="date"
                            value={tKsqDate}
                            onChange={(e) => {
                              const d = e.target.value;
                              setTKsqDate(d);
                              if (d && tKsqTitle.trim()) addTeacherKsqDate(null, targetCard.class_name, targetCard.subject, d);
                            }}
                            className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs"
                          />
                        </div>
                        <button type="submit" className="w-full py-2.5 px-4 rounded-xl bg-[#159B75] text-white text-xs font-bold hover:opacity-90">
                          + Əlavə KSQ Tarixi Qeyd Et
                        </button>
                      </form>
                    </>
                  );
                })()}
              </div>
            </div>
          )}

          {/* 3. KSQ / BSQ DAXİL ET */}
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
                  <div className="lg:col-span-4 bg-white p-4 rounded-2xl border border-slate-200 space-y-3 shadow-sm">
                    <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                      <div>
                        <h2 className="text-sm font-bold text-[#172B4D]">Siniflər və Fənlər</h2>
                        <p className="text-[11px] text-slate-400">{myClassNames.length} sinif • seçim sağda açılır</p>
                      </div>
                      <button type="button" onClick={() => setActiveTab('classes')} className="text-xs font-bold text-[#3478DB] hover:underline shrink-0">
                        + Düzəlt
                      </button>
                    </div>
                    <div className="space-y-3 max-h-[680px] overflow-y-auto pr-1">
                      {myClassNames.map((clsName) => {
                        const clsSubjects = myClasses.filter((tc) => tc.class_name === clsName).map((tc) => tc.subject);
                        const clsStudCount = students.filter((s) => normClass(s.class_name) === normClass(clsName)).length;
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
                                  const filled = sub.id === currentSubmission?.id && isActivePair
                                    ? gradedEntryList.length + absentEntryList.length
                                    : myScores.filter((sc) => sc.submission_id === sub.id && (sc.is_absent || (sc.score !== null && sc.score !== ''))).length;
                                  return !sub.confirmed_at || filled < clsStudCount;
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

                  {/* SAĞ PANEL: ERP Başlıq + Üst Seçicilər + Yarımçıq Qırmızı + Cədvəl */}
                  <div className="lg:col-span-8 space-y-4">
                    <div className="bg-white p-4 sm:p-5 rounded-2xl border border-slate-200 space-y-4 shadow-sm">
                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <div>
                          <div className="text-[11px] font-semibold uppercase tracking-wider text-[#3478DB]">KSQ / BSQ Ballarının Daxil Edilməsi</div>
                          <h2 className="text-base sm:text-lg font-bold text-[#172B4D]">{entryClass} sinfi — {entrySubject}</h2>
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

                      {/* Sağ menyu üstü: Sinif, Fənn, KSQ/BSQ + Tarix */}
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 bg-[#F4F7FB] p-3 rounded-xl border border-slate-200">
                        <div>
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">Fənn</label>
                          <select
                            value={entrySubject}
                            onChange={(e) => {
                              const nextSubj = e.target.value;
                              setEntrySubject(nextSubj);
                              const validCls = myClasses.filter((c) => c.subject === nextSubj).map((c) => c.class_name);
                              if (!validCls.includes(entryClass)) setEntryClass(validCls[0] || '');
                            }}
                            className="w-full px-3 py-2 rounded-lg border border-slate-200 bg-white text-xs font-semibold"
                          >
                            {mySubjects.map((s) => <option key={s} value={s}>{s}</option>)}
                          </select>
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">Sinif</label>
                          <select value={entryClass} onChange={(e) => setEntryClass(e.target.value)} className="w-full px-3 py-2 rounded-lg border border-slate-200 bg-white text-xs font-semibold">
                            {allowedEntryClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                          </select>
                        </div>
                        <div>
                          <div className="flex items-center justify-between gap-2 mb-1">
                            <label className="text-[11px] font-bold text-slate-600">KSQ / BSQ Tarixi</label>
                            <div className="flex items-center gap-2 text-[10px] font-bold">
                              <button type="button" onClick={() => setShowKsqForm(!showKsqForm)} className="text-[#3478DB] hover:underline">+ Yeni Tarix</button>
                              {selectedPeriodObj?.eval_type !== 'BSQ' && (
                                <>
                                  <button type="button" onClick={() => setShowEditDateBox(!showEditDateBox)} className="text-amber-600 hover:underline">Tarixi Dəyiş</button>
                                  {selectedPeriodObj && (
                                    <button type="button" onClick={() => deleteKsqPeriod(selectedPeriodObj.id)} className="text-rose-600 hover:underline">Tarixi Sil</button>
                                  )}
                                </>
                              )}
                            </div>
                          </div>
                          <select value={entryPeriodId} onChange={(e) => setEntryPeriodId(e.target.value)} className="w-full px-3 py-2 rounded-lg border border-slate-200 bg-white text-xs font-semibold">
                            {visiblePeriodsForEntryClass.map((p) => <option key={p.id} value={p.id}>[{p.eval_type || 'KSQ'}] {p.title} ({p.ksq_date})</option>)}
                          </select>
                        </div>
                      </div>

                      {showKsqForm && (
                        <form onSubmit={addTeacherKsqDate} className="p-3 bg-[#F4F7FB] rounded-xl flex flex-wrap gap-2 items-end">
                          <input type="text" placeholder="Məs: KSQ 3" value={tKsqTitle} onChange={(e) => setTKsqTitle(e.target.value)} className="px-3 py-2 rounded-lg border border-slate-200 text-xs" />
                          <input
                            type="date"
                            value={tKsqDate}
                            onChange={(e) => {
                              const d = e.target.value;
                              setTKsqDate(d);
                              if (d && tKsqTitle.trim()) addTeacherKsqDate(null, undefined, undefined, d);
                            }}
                            className="px-3 py-2 rounded-lg border border-slate-200 text-xs"
                          />
                          <button type="submit" className="px-3 py-2 rounded-lg bg-[#159B75] text-white text-xs font-semibold">Əlavə Et</button>
                        </form>
                      )}

                      {showEditDateBox && selectedPeriodObj && (
                        <div className="p-3 bg-amber-50/70 rounded-xl flex flex-wrap items-center gap-3 text-xs">
                          <span className="font-semibold text-amber-900">{selectedPeriodObj.title} tarixini dəyiş:</span>
                          <input
                            type="date"
                            value={selectedPeriodObj.ksq_date || ''}
                            onChange={(e) => updatePeriodDate(selectedPeriodObj.id, e.target.value)}
                            className="px-3 py-1.5 rounded-lg border border-amber-200 bg-white text-xs"
                          />
                        </div>
                      )}

                      {/* KSQ/BSQ Pill düymələri (Yarımçıq = Qırmızı) */}
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between text-[11px] font-semibold">
                          <span className="text-slate-500">KSQ / BSQ Seçimi</span>
                          <span className="text-rose-600">Qırmızı = Yarımçıq qalan KSQ</span>
                        </div>
                        <div className="flex flex-wrap gap-2">
                          {visiblePeriodsForEntryClass.map((p) => {
                            const sub = submissions.find((s) => s.subject === entrySubject && s.class_name === entryClass && s.ksq_period_id === p.id);
                            const totalSt = entryStudents.length;
                            const filledSt = sub
                              ? (sub.id === currentSubmission?.id
                                  ? gradedEntryList.length + absentEntryList.length
                                  : myScores.filter((sc) => sc.submission_id === sub.id && (sc.is_absent || (sc.score !== null && sc.score !== ''))).length)
                              : 0;
                            const isIncomplete = Boolean(sub) && (!sub.confirmed_at || filledSt < totalSt);
                            const isComplete = Boolean(sub?.confirmed_at) && filledSt >= totalSt && totalSt > 0;
                            const isActive = p.id === entryPeriodId;

                            let btnCls = 'bg-[#F4F7FB] border-slate-200 text-slate-700 hover:bg-[#EAF2FF]';
                            if (isIncomplete) btnCls = 'bg-rose-50 border-rose-500 text-rose-700';
                            else if (isComplete) btnCls = 'bg-emerald-50 border-emerald-400 text-[#159B75]';

                            return (
                              <button
                                key={p.id}
                                type="button"
                                onClick={() => setEntryPeriodId(p.id)}
                                className={`px-3 py-1.5 rounded-xl border text-xs font-bold transition flex items-center gap-1.5 ${btnCls} ${isActive ? 'ring-2 ring-[#3478DB] ring-offset-1' : ''}`}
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
                      </div>

                      {isSplitAllowedSubject(entrySubject) ? (
                        <div className="bg-blue-50 border border-blue-200 px-3.5 py-2 rounded-xl text-xs font-semibold text-[#172B4D]">
                          Bölünmüş qrup ({entrySubject}): {gradedEntryList.length + absentEntryList.length} / {entryStudents.length} şagird doldurulub. Öz qrupunuzu yazıb birbaşa təsdiq edə bilərsiniz; digər müəllim də təsdiq etdikdə nəticələr avtomatik birləşdiriləcək.
                        </div>
                      ) : currentSubmission && (!currentSubmission.confirmed_at || (gradedEntryList.length + absentEntryList.length) < entryStudents.length) && (
                        <div className="bg-rose-50 border border-rose-200 px-3.5 py-2 rounded-xl text-xs font-semibold text-rose-700">
                          Diqqət: Bu KSQ yarımçıq qalıb ({gradedEntryList.length + absentEntryList.length} / {entryStudents.length} şagird doldurulub). Bütün şagirdləri tamamlayıb təsdiq edin.
                        </div>
                      )}

                      <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100 text-xs">
                        <div className="flex flex-wrap items-center gap-3">
                          <span>Sinif üzrə orta bal: <strong className="text-[#3478DB]">{entryAvg}</strong></span>
                          <span className="text-slate-500">Yazılıb: <strong>{gradedEntryList.length + absentEntryList.length}/{entryStudents.length}</strong></span>
                          {currentSubmission?.confirmed_at ? (
                            locked ? (
                              <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-red-50 text-red-700 font-semibold"><Lock className="w-3 h-3" /> Kilidlənib</span>
                            ) : (
                              <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-amber-50 text-amber-700 font-semibold"><Unlock className="w-3 h-3" /> Redaktə müddəti: {formatDuration(remainingMs)}</span>
                            )
                          ) : (
                            <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-[#EAF2FF] text-[#172B4D] font-semibold"><Lock className="w-3 h-3 text-[#3478DB]" /> Təsdiqdən sonra 24 saat düzəliş</span>
                          )}
                        </div>
                        <div className="flex flex-wrap items-center gap-2 print:hidden">
                          {currentSubmission && !locked && (
                            <button type="button" onClick={deleteDraftSubmission} className="px-3 py-1.5 rounded-xl bg-rose-50 text-rose-600 border border-rose-200 font-bold inline-flex items-center gap-1 hover:bg-rose-100">
                              <Trash2 className="w-3.5 h-3.5" /> Səhv KSQ-ni Sil
                            </button>
                          )}
                          <button type="button" onClick={() => printCleanHtml(buildDocumentTableHtml({
      title: `${entryClass || 'Sinif'} — ${entrySubject || 'Fənn'} Nəticə Cədvəli`,
      subtitle: `${profile?.full_name || 'Müəllim'} • ${selectedPeriodObj?.title || ''}`,
      schoolName: school?.name,
      headers: ['№', 'UTİS', 'Şagird', 'Bal', 'Qiymət'],
      rows: entryClassStudents.map((st, i) => {
        const val = scoreMap[st.id];
        const isAbs = val?.is_absent;
        const sc = isAbs ? 'İ.E' : (val?.score ?? '—');
        const gr = isAbs ? 'Qaib' : (val?.score !== undefined && val?.score !== '' && val?.score !== null ? calculateGradeWithRules(Number(val.score), rules) : '—');
        return [i + 1, st.utis_code || '—', st.full_name, sc, gr];
      }),
      landscape: false,
    }))} className="px-3 py-1.5 rounded-xl border border-slate-200 text-slate-700 font-bold inline-flex items-center gap-1 hover:bg-slate-50">
                            <Printer className="w-3.5 h-3.5" /> Çap / PDF
                          </button>
                          {!locked && (
                            <>
                              <button type="button" onClick={() => persistScores(scoresMap, false)} className="px-3.5 py-1.5 rounded-xl bg-[#3478DB] text-white font-bold hover:opacity-90">
                                Yadda Saxla (Qaralama)
                              </button>
                              <button type="button" onClick={() => setShowConfirmModal(true)} className="px-3.5 py-1.5 rounded-xl bg-[#159B75] text-white font-bold inline-flex items-center gap-1 hover:opacity-90">
                                <CheckCircle2 className="w-3.5 h-3.5" /> Təsdiq Et (24 saat)
                              </button>
                            </>
                          )}
                        </div>
                      </div>
                    </div>

                    <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto shadow-sm">
                      <table className="w-full text-xs text-left">
                        <thead className="bg-[#F4F7FB] text-slate-600 font-semibold border-b border-slate-200">
                          <tr>
                            <th className="p-3 w-12">№</th>
                            <th className="p-3">UTİS kodu</th>
                            <th className="p-3">Şagirdin Adı, Soyadı</th>
                            <th className="p-3 text-center w-20">Qaib (İ.E)</th>
                            <th className="p-3 w-32">Bal (0–100)</th>
                            <th className="p-3 text-center w-28">Qiymət</th>
                            <th className="p-3 text-center w-32">{Number(selectedPeriodObj?.semester || 1)}-ci Yarımil</th>
                            <th className="p-3 text-center w-32">İllik (Anlıq)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {entryStudents.map((st, idx) => {
                            const item = scoresMap[st.id] || { score: '', is_absent: false };
                            const g = !item.is_absent && item.score !== '' ? calculateGradeWithRules(item.score, rules) : null;
                            return (
                              <tr key={st.id} className="hover:bg-slate-50">
                                <td className="p-3 text-slate-400">{idx + 1}</td>
                                <td className="p-3 text-slate-500 font-mono text-[11px]">{st.utis_code || '—'}</td>
                                <td className="p-3 font-medium text-[#172B4D]">{st.full_name}</td>
                                <td className="p-3 text-center">
                                  <input
                                    type="checkbox"
                                    disabled={locked}
                                    checked={Boolean(item.is_absent)}
                                    onChange={(e) => updateStudentScore(st.id, 'is_absent', e.target.checked)}
                                    className="w-4 h-4 accent-[#3478DB]"
                                  />
                                </td>
                                <td className="p-3">
                                  <input
                                    type="number"
                                    min={0}
                                    max={100}
                                    placeholder="0–100"
                                    disabled={locked || item.is_absent}
                                    value={item.score}
                                    onChange={(e) => updateStudentScore(st.id, 'score', e.target.value)}
                                    className="w-24 px-2.5 py-1.5 rounded-lg border border-slate-200 text-xs disabled:bg-slate-100"
                                  />
                                </td>
                                <td className="p-3 text-center">
                                  {(() => {
                                    const gm = g ? getGradeMeta(g) : null;
                                    return gm ? (
                                      <span className={`inline-block px-2 py-0.5 rounded-lg border text-[11px] font-bold whitespace-nowrap ${gm.cls}`}>{gm.text}</span>
                                    ) : <span className="text-slate-400 font-bold">—</span>;
                                  })()}
                                </td>
                                {(() => {
                                  const activeSemNum = Number(selectedPeriodObj?.semester || 1);
                                  const liveCurSem = getLiveStudentSemesterData(st.id, entrySubject, entryClass, activeSemNum);
                                  const s1 = activeSemNum === 1 ? liveCurSem : getLiveStudentSemesterData(st.id, entrySubject, entryClass, 1);
                                  const s2 = activeSemNum === 2 ? liveCurSem : getLiveStudentSemesterData(st.id, entrySubject, entryClass, 2);
                                  const annScore = s1.semScore !== null && s2.semScore !== null
                                    ? Math.round((s1.semScore + s2.semScore) / 2)
                                    : (s1.semScore ?? s2.semScore);
                                  const annGrade = annScore !== null ? calculateGradeWithRules(annScore, rules) : null;
                                  const semMeta = liveCurSem.semGrade ? getGradeMeta(liveCurSem.semGrade) : null;
                                  const annMeta = annGrade ? getGradeMeta(annGrade) : null;
                                  return (
                                    <>
                                      <td className="p-3 text-center">
                                        {liveCurSem.semScore !== null ? (
                                          <span className={`inline-block px-2 py-0.5 rounded-lg border text-[11px] font-bold whitespace-nowrap ${semMeta?.cls || 'bg-slate-50 text-slate-700 border-slate-200'}`}>
                                            {liveCurSem.semScore} • {semMeta?.text || liveCurSem.semGrade}
                                          </span>
                                        ) : <span className="text-slate-300">—</span>}
                                      </td>
                                      <td className="p-3 text-center">
                                        {annScore !== null ? (
                                          <span className={`inline-block px-2 py-0.5 rounded-lg border text-[11px] font-bold whitespace-nowrap ${annMeta?.cls || 'bg-slate-50 text-slate-700 border-slate-200'}`}>
                                            {annScore} • {annMeta?.text || annGrade}
                                          </span>
                                        ) : <span className="text-slate-300">—</span>}
                                      </td>
                                    </>
                                  );
                                })()}
                              </tr>
                            );
                          })}
                          {entryStudents.length === 0 && (
                            <tr><td colSpan={8} className="p-6 text-center text-slate-400">Bu sinifdə şagird tapılmadı.</td></tr>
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
                <button onClick={() => printCleanHtml(buildDocumentTableHtml({
      title: `${entryClass || 'Sinif'} — ${entrySubject || 'Fənn'} Nəticə Cədvəli`,
      subtitle: `${profile?.full_name || 'Müəllim'} • ${selectedPeriodObj?.title || ''}`,
      schoolName: school?.name,
      headers: ['№', 'UTİS', 'Şagird', 'Bal', 'Qiymət'],
      rows: entryClassStudents.map((st, i) => {
        const val = scoreMap[st.id];
        const isAbs = val?.is_absent;
        const sc = isAbs ? 'İ.E' : (val?.score ?? '—');
        const gr = isAbs ? 'Qaib' : (val?.score !== undefined && val?.score !== '' && val?.score !== null ? calculateGradeWithRules(Number(val.score), rules) : '—');
        return [i + 1, st.utis_code || '—', st.full_name, sc, gr];
      }),
      landscape: false,
    }))} className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#172B4D] text-white text-xs font-semibold">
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
                            <td className="p-3">{(() => { const gm = res.semGrade ? getGradeMeta(res.semGrade) : null; return gm ? <span className={`inline-block px-2 py-0.5 rounded-lg border text-[11px] font-bold whitespace-nowrap ${gm.cls}`}>{gm.text}</span> : '—'; })()}</td>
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
                          <td className="p-3">{(() => { const gm = annGrade ? getGradeMeta(annGrade) : null; return gm ? <span className={`inline-block px-2 py-0.5 rounded-lg border text-[11px] font-bold whitespace-nowrap ${gm.cls}`}>{gm.text}</span> : '—'; })()}</td>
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

                <div className="flex flex-wrap items-center justify-between gap-2 pt-4">
                  <h2 className="text-sm font-bold">Mənə Aid Dərs Müşahidələri ({observations.length})</h2>
                  {observations.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5 text-xs">
                      <button type="button" onClick={() => printCleanHtml(buildObservationsSummaryHtml(observations, school?.name))} className="px-2.5 py-1.5 rounded-lg bg-[#172B4D] text-white font-semibold inline-flex items-center gap-1">
                        <Printer className="w-3.5 h-3.5" /> Hamısını Çap et
                      </button>
                      <button type="button" onClick={() => downloadWordHtml(buildObservationsSummaryHtml(observations, school?.name), 'Ders_Musahidelerim.doc')} className="px-2.5 py-1.5 rounded-lg bg-[#159B75] text-white font-semibold">
                        Word
                      </button>
                      <button type="button" onClick={() => downloadPdfFromHtml(buildObservationsSummaryHtml(observations, school?.name), 'Ders_Musahidelerim.pdf', true)} className="px-2.5 py-1.5 rounded-lg bg-rose-600 text-white font-semibold">
                        PDF
                      </button>
                    </div>
                  )}
                </div>
                {observations.map((o) => {
                  const obsForPrint = { ...o, teacher: { full_name: profile?.full_name } };
                  return (
                    <div key={o.id} className="bg-white p-4 rounded-2xl border border-slate-200 space-y-2">
                      <div className="flex flex-wrap justify-between items-center gap-2 text-xs font-bold">
                        <span>{o.class_name} • {o.subject}</span>
                        <div className="flex items-center gap-1.5">
                          <span className="text-[#3478DB] mr-2">{o.rating}/5 • {o.observation_date}</span>
                          <button type="button" onClick={() => printCleanHtml(buildObservationLandscapeHtml(obsForPrint, school?.name))} className="px-2.5 py-1 rounded-lg bg-[#172B4D] text-white font-semibold inline-flex items-center gap-1">
                            <Printer className="w-3 h-3" /> Çap et
                          </button>
                          <button type="button" onClick={() => downloadWordHtml(buildObservationLandscapeHtml(obsForPrint, school?.name), `Ders_Musahidesi_${o.class_name}_${o.observation_date}.doc`)} className="px-2.5 py-1 rounded-lg bg-[#159B75] text-white font-semibold">
                            Word
                          </button>
                          <button type="button" onClick={() => downloadPdfFromHtml(buildObservationLandscapeHtml(obsForPrint, school?.name), `Ders_Musahidesi_${o.class_name}_${o.observation_date}.pdf`, true)} className="px-2.5 py-1 rounded-lg bg-rose-600 text-white font-semibold">
                            PDF
                          </button>
                        </div>
                      </div>
                      {o.recommendations && <p className="text-xs text-slate-700"><strong>Tövsiyə:</strong> {o.recommendations}</p>}
                    </div>
                  );
                })}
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
