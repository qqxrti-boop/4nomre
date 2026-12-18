'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase, formatDuration } from '../../lib/supabase';
import { isBsqGradeAllowed, calculateGradeWithRules, computeSemesterResult, DEFAULT_RULES, mergeSubgroupSubmissions, isSplitAllowedSubject } from '../../lib/analytics';
import {
  ShieldCheck, LogOut, LockKeyhole, CalendarDays, Users,
  UploadCloud, Download, History, Settings, MessageSquare,
  BarChart3, ArrowLeft, Pencil, Trash2, CheckCircle2, Printer,
  Layers, Plus, ExternalLink, Share2, X, GraduationCap, Award, Menu,
  Search, RefreshCw, TrendingUp, BookOpen, Eye, EyeOff, Sliders, Database, Upload,
  Lock, Unlock, AlertTriangle, ClipboardList
} from 'lucide-react';

export default function DedicatedAdminPanel() {
  const router = useRouter();
  const [profile, setProfile] = useState(null);
  const [tab, setTab] = useState('stats'); // stats | quality | locks | messages | classes | ksq | audit | users | services | settings
  const tabRestoredRef = useRef(false);
  useEffect(() => {
    if (typeof window !== 'undefined') {
      const savedTab = sessionStorage.getItem('quba04_tab_admin');
      if (savedTab) setTab(savedTab);
      tabRestoredRef.current = true;
    }
  }, []);
  useEffect(() => {
    if (tabRestoredRef.current && typeof window !== 'undefined') {
      sessionStorage.setItem('quba04_tab_admin', tab);
    }
  }, [tab]);
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [refreshing, setRefreshing] = useState(false);

  const [schools, setSchools] = useState([]);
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
  const [academicYears, setAcademicYears] = useState([]);
  const [loginHistory, setLoginHistory] = useState([]);
  const [sysRules, setSysRules] = useState({
    ksq_weight: 0.4, bsq_weight: 0.6,
    grade_2_max: 30, grade_3_max: 60, grade_4_max: 80,
    priority_red_avg: 50, priority_yellow_avg: 65, priority_green_avg: 75,
  });
  const [newYearName, setNewYearName] = useState('2026-2027');
  const [classAssignEdits, setClassAssignEdits] = useState({});

  const [replyMap, setReplyMap] = useState({});
  const [newSubjectName, setNewSubjectName] = useState('');
  const [bsqTitle, setBsqTitle] = useState('');
  const [bsqDate, setBsqDate] = useState('');
  const [bsqSem, setBsqSem] = useState('1');
  const [bsqTargetClasses, setBsqTargetClasses] = useState([]);
  const [unlockHours, setUnlockHours] = useState({});

  // Filters & Searches
  const [qClass, setQClass] = useState('ALL');
  const [qSubject, setQSubject] = useState('ALL');
  const [lockStatusFilter, setLockStatusFilter] = useState('ALL'); // ALL | LOCKED | OPEN
  const [lockSearch, setLockSearch] = useState('');
  const [userSearch, setUserSearch] = useState('');
  const [userRoleFilter, setUserRoleFilter] = useState('ALL');
  const [selectedUserId, setSelectedUserId] = useState('');
  const [blurStudents, setBlurStudents] = useState(false);
  useEffect(() => {
    if (typeof window !== 'undefined') {
      setBlurStudents(localStorage.getItem('quba04_blur_students') === '1');
    }
  }, []);
  function toggleBlurStudents() {
    setBlurStudents((prev) => {
      const next = !prev;
      if (typeof window !== 'undefined') localStorage.setItem('quba04_blur_students', next ? '1' : '0');
      return next;
    });
  }
  const [studSearch, setStudSearch] = useState('');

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
  const [selectedClassIds, setSelectedClassIds] = useState([]);
  const [selectedStudentIds, setSelectedStudentIds] = useState([]);
  const [expandedKsqTeacher, setExpandedKsqTeacher] = useState(null);
  const [expandedKsqPair, setExpandedKsqPair] = useState(null);
  const [teacherClasses, setTeacherClasses] = useState([]);
  const [classLockSearch, setClassLockSearch] = useState('');
  const [classLockFilter, setClassLockFilter] = useState('ALL');
  const [selectedClassLockTeacherId, setSelectedClassLockTeacherId] = useState(null);
  const [bsqSingleClass, setBsqSingleClass] = useState('');
  const [bsqSubject, setBsqSubject] = useState('');
  const [selectedKsqOwnerId, setSelectedKsqOwnerId] = useState('ADMIN_BSQ');
  const [selectedSubClass, setSelectedSubClass] = useState('');
  const [subSubjectFilter, setSubSubjectFilter] = useState('ALL');

  // Class Results Modal
  const [resClass, setResClass] = useState('5a');
  const [resSubject, setResSubject] = useState('ALL');
  const [resKsqId, setResKsqId] = useState('ALL');
  const [showResultsModal, setShowResultsModal] = useState(false);

  const [siteSettings, setSiteSettings] = useState({
    hero_badge: 'Məktəbin idarəetməsi bir mərkəzdə',
    hero_title_1: 'Şəffaf Qiymətləndirmə,',
    hero_title_2: 'Güclü Gələcək!',
    hero_subtitle: 'Məktəbinizin şagird, müəllim, sinif və qiymətləndirmə məlumatlarını vahid platformada idarə edin.',
    card1_title: 'Ümumi məktəb bazası',
    card2_title: 'KSQ və BSQ qiymətləndirməsi',
    card3_title: 'Avtomatik hesabat və analitika',
    menu_stats: 'Statistika',
    menu_my_info: 'Məlumatlarım',
    menu_ksq: 'Təsdiq edilmiş KSQ-lər',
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
    if (!prof || prof.is_active === false) {
      await supabase.auth.signOut();
      return router.push('/');
    }
    if (prof.role === 'director') return router.replace('/director');
    if (prof.role === 'deputy') return router.replace('/deputy');
    if (prof.role !== 'administrator') return router.replace('/dashboard');
    setProfile(prof);
    await refreshAll();
  }

  async function refreshAll() {
    setRefreshing(true);
    try {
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
        { data: yrData },
        { data: rulesRow },
        { data: loginData },
        { data: tcData },
      ] = await Promise.all([
        supabase.from('schools').select('*').order('name'),
        supabase.from('ksq_submissions').select('*, ksq_periods(title, ksq_date, eval_type, semester), schools(name)').order('confirmed_at', { ascending: false }),
        supabase.from('students').select('*, schools(name)').order('class_name').order('full_name').range(0, 4999),
        supabase.from('ksq_periods').select('*, schools(name)').order('ksq_date'),
        supabase.from('subjects').select('*').order('name'),
        supabase.from('profiles').select('*, schools(name)').order('full_name'),
        supabase.from('ksq_scores').select('score, grade, is_absent, student_id, students(full_name, utis_code, class_name, school_id), ksq_submissions(subject, class_name, school_id, ksq_period_id, ksq_periods(title, eval_type))'),
        supabase.from('score_audit_logs').select('*, profiles(full_name), students(full_name, class_name)').order('created_at', { ascending: false }).limit(50),
        supabase.from('support_messages').select('*, profiles(full_name, phone), schools(name)').order('created_at', { ascending: false }),
        supabase.from('site_settings').select('*').eq('id', 1).maybeSingle(),
        supabase.from('services').select('*').order('created_at', { ascending: false }),
        supabase.from('school_classes').select('*, schools(name)').order('grade_level').order('section_index'),
        supabase.from('academic_years').select('*').order('name', { ascending: false }),
        supabase.from('system_rules').select('*').limit(1).maybeSingle(),
        supabase.from('login_history').select('*, profiles(full_name, role)').order('created_at', { ascending: false }).limit(50),
        supabase.from('teacher_classes').select('*'),
      ]);

      setSchools(schData || []);
      const profMap = Object.fromEntries((profData || []).map((p) => [p.id, p]));
      setSubmissions((subData || []).map((s) => ({ ...s, profiles: profMap[s.teacher_id] ? { full_name: profMap[s.teacher_id].full_name } : null })));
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
      setAcademicYears(yrData || []);
      if (rulesRow) setSysRules((p) => ({ ...p, ...rulesRow }));
      setLoginHistory(loginData || []);
      setTeacherClasses(tcData || []);
    } finally {
      setRefreshing(false);
    }
  }

  const isSuper = profile?.role === 'administrator';
  const singleSchoolId = schools[0]?.id || profile?.school_id || null;
  const singleSchoolName = schools[0]?.name || 'Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-lisey';
  const filterBySchool = (arr) => arr;
  const targetSchoolForCreate = singleSchoolId;

  // Global stats
  const visibleStudents = filterBySchool(students);
  const visibleSubmissions = filterBySchool(submissions);
  const visibleProfiles = filterBySchool(profiles);
  const visibleMessages = filterBySchool(messages);
  const openMsgCount = visibleMessages.filter((m) => m.status === 'open').length;
  const lockedSubCount = visibleSubmissions.filter((s) => s.confirmed_at && nowMs > (s.unlocked_until ? new Date(s.unlocked_until).getTime() : 0)).length;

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
  const globalQuantity = totalGraded ? (((gCounts[3] + gCounts[4] + gCounts[5]) / totalGraded) * 100).toFixed(1) : '0.0';
  const globalQuality = totalGraded ? (((gCounts[4] + gCounts[5]) / totalGraded) * 100).toFixed(1) : '0.0';

  const classChartRows = Object.entries(classAvgMap).sort().slice(0, 12).map(([cls, d]) => ({
    cls,
    avg: Number((d.sum / d.count).toFixed(1)),
  }));

  // Quality & Quantity filtered calculations
  const qFilteredScores = allScores.filter((sc) => {
    if (sc.is_absent || !sc.grade) return false;
    const schId = sc.ksq_submissions?.school_id || sc.students?.school_id;
    if (!isSuper && profile?.school_id && schId && schId !== profile.school_id) return false;
    const c = sc.ksq_submissions?.class_name || sc.students?.class_name;
    if (qClass !== 'ALL' && c !== qClass) return false;
    if (qSubject !== 'ALL' && sc.ksq_submissions?.subject !== qSubject) return false;
    return true;
  });

  // Aggregate per unique student within each (class, subject) so multiple KSQ tests don't multiply student counts
  const qStudentBuckets = {};
  qFilteredScores.forEach((s) => {
    const cls = s.ksq_submissions?.class_name || s.students?.class_name || 'Digər';
    const subj = s.ksq_submissions?.subject || 'Ümumi';
    const studId = s.student_id || s.students?.id || s.id;
    const stKey = `${cls}__${subj}__${studId}`;
    if (!qStudentBuckets[stKey]) {
      qStudentBuckets[stKey] = { cls, subj, studId, ksqVals: [], bsqVals: [] };
    }
    const evalType = s.ksq_submissions?.ksq_periods?.eval_type || 'KSQ';
    if (evalType === 'BSQ') {
      qStudentBuckets[stKey].bsqVals.push(Number(s.score));
    } else {
      qStudentBuckets[stKey].ksqVals.push(Number(s.score));
    }
  });

  const qStudentResults = Object.values(qStudentBuckets).map((b) => {
    const bsqVal = b.bsqVals.length ? b.bsqVals[b.bsqVals.length - 1] : null;
    const res = computeSemesterResult(b.ksqVals, bsqVal, DEFAULT_RULES);
    const finalScore = res.semScore ?? 0;
    const finalGrade = res.semGrade ?? calculateGradeWithRules(finalScore, DEFAULT_RULES) ?? 2;
    return { cls: b.cls, subj: b.subj, score: finalScore, grade: finalGrade };
  });

  const qMap = {};
  qStudentResults.forEach((r) => {
    const key = `${r.cls}__${r.subj}`;
    if (!qMap[key]) qMap[key] = { cls: r.cls, subj: r.subj, total: 0, g2: 0, g3: 0, g4: 0, g5: 0, sum: 0 };
    qMap[key].total++;
    qMap[key]['g' + r.grade]++;
    qMap[key].sum += Number(r.score);
  });
  const qRows = Object.values(qMap).sort((a, b) => a.cls.localeCompare(b.cls)).map((d) => ({
    ...d,
    avg: (d.sum / d.total).toFixed(1),
    quantity: (((d.g3 + d.g4 + d.g5) / d.total) * 100).toFixed(1),
    quality: (((d.g4 + d.g5) / d.total) * 100).toFixed(1),
  }));

  const qTotal = qStudentResults.length;
  const qAvgAll = qTotal ? (qStudentResults.reduce((a, b) => a + Number(b.score), 0) / qTotal).toFixed(1) : '0.0';
  const qQuantityAll = qTotal ? ((qStudentResults.filter((s) => s.grade >= 3).length / qTotal) * 100).toFixed(1) : '0.0';
  const qQualityAll = qTotal ? ((qStudentResults.filter((s) => s.grade >= 4).length / qTotal) * 100).toFixed(1) : '0.0';

  // Actions
  async function unlockSubmission(id) {
    const hours = Number(unlockHours[id] || 24);
    const reason = typeof window !== 'undefined' ? window.prompt('Kilidin açılma səbəbini qeyd edin (istəyə bağlı):', 'Müəllimin müraciəti əsasında') : '';
    if (reason === null) return;
    const { error } = await supabase.from('ksq_submissions').update({
      unlocked_until: new Date(Date.now() + hours * 3600 * 1000).toISOString(),
      unlock_reason: reason || 'Rəhbər tərəfindən açıldı',
      unlocked_by: profile?.id || null,
    }).eq('id', id);
    if (error) return setStatusMsg('Xəta: ' + error.message);
    await supabase.from('score_audit_logs').insert({
      submission_id: id,
      changed_by: profile?.id,
      action_type: 'unlock',
      note: reason || `Super Admin tərəfindən ${hours} saatlıq kilid açıldı`,
    });
    setStatusMsg(`Kilid ${hours} saat müddətinə açıldı və tarixçəyə yazıldı.`);
    await refreshAll();
  }

  async function toggleTeacherClassLock(targetProfile, shouldLock) {
    if (!targetProfile?.id) return;
    const nextPermissions = { ...(targetProfile.permissions || {}), classes_locked: shouldLock, classes_locked_at: shouldLock ? new Date().toISOString().slice(0, 10) : null };
    const { error } = await supabase
      .from('profiles')
      .update({ permissions: nextPermissions })
      .eq('id', targetProfile.id);
    if (error) return setStatusMsg('Xəta: ' + error.message);
    await supabase.from('score_audit_logs').insert({
      changed_by: profile?.id,
      action_type: shouldLock ? 'lock_teacher_classes' : 'unlock_teacher_classes',
      note: `${targetProfile.full_name} — sinif və fənn seçimi ${shouldLock ? 'kilidləndi' : 'açıldı'}`,
    });
    setStatusMsg(`${targetProfile.full_name} müəllimin sinif və fənn seçimi ${shouldLock ? 'kilidləndi' : 'açıldı'}.`);
    await refreshAll();
  }

  async function enterViewAsMode(targetRole, path, targetUserId = null) {
    if (profile?.id) {
      await supabase.from('score_audit_logs').insert({
        changed_by: profile.id,
        action_type: 'view_as_mode',
        note: `Super Admin "${targetRole}" kabinetinə idarəetmə baxışı ilə daxil oldu${targetUserId ? ` (ID: ${targetUserId})` : ''}`,
      });
    }
    const qs = targetUserId ? `?viewAs=${targetRole}&teacherId=${targetUserId}` : `?viewAs=${targetRole}`;
    router.push(`${path}${qs}`);
  }

  async function toggleUserActive(userId, currentVal) {
    const nextVal = currentVal === false ? true : false;
    const { error } = await supabase.from('profiles').update({ is_active: nextVal }).eq('id', userId);
    if (error) return setStatusMsg('Xəta: ' + error.message);
    setStatusMsg(nextVal ? 'İstifadəçi aktivləşdirildi.' : 'İstifadəçi bloklandı.');
    refreshAll();
  }

  async function deleteUserAccount(userObj) {
    if (!userObj || userObj.id === profile?.id) return;
    if (!confirm(`"${userObj.full_name}" (${userObj.email}) hesabını sistemdən birdəfəlik silmək istədiyinizə əminsiniz?`)) return;
    const { error: rpcErr } = await supabase.rpc('admin_delete_user', { target_user_id: userObj.id });
    if (rpcErr) {
      const { error: profErr } = await supabase.from('profiles').delete().eq('id', userObj.id);
      if (profErr) return setStatusMsg('Silmə xətası: ' + profErr.message);
    }
    setSelectedUserId('');
    setStatusMsg(`"${userObj.full_name}" hesabı silindi.`);
    await refreshAll();
  }

  async function saveAssignedClasses(userId) {
    const raw = classAssignEdits[userId] ?? '';
    const arr = raw.split(',').map((x) => x.trim()).filter(Boolean);
    const { error } = await supabase.from('profiles').update({ assigned_classes: arr }).eq('id', userId);
    if (error) return setStatusMsg('Xəta: ' + error.message);
    setStatusMsg('Həvalə olunmuş siniflər yadda saxlanıldı.');
    refreshAll();
  }

  async function addAcademicYear(e) {
    e.preventDefault();
    if (!newYearName.trim()) return;
    const { error } = await supabase.from('academic_years').insert({ name: newYearName.trim(), is_active: false, is_closed: false });
    if (error) return setStatusMsg('Xəta: ' + error.message);
    setNewYearName('');
    setStatusMsg('Yeni tədris ili əlavə edildi.');
    refreshAll();
  }

  async function setActiveAcademicYear(yearId) {
    await supabase.from('academic_years').update({ is_active: false }).neq('id', yearId);
    const { error } = await supabase.from('academic_years').update({ is_active: true, is_closed: false }).eq('id', yearId);
    if (error) return setStatusMsg('Xəta: ' + error.message);
    setStatusMsg('Aktiv tədris ili yeniləndi.');
    refreshAll();
  }

  async function saveSystemRules(e) {
    e.preventDefault();
    const payload = {
      school_id: targetSchoolForCreate,
      ksq_weight: Number(sysRules.ksq_weight),
      bsq_weight: Number(sysRules.bsq_weight),
      grade_2_max: Number(sysRules.grade_2_max),
      grade_3_max: Number(sysRules.grade_3_max),
      grade_4_max: Number(sysRules.grade_4_max),
      priority_red_avg: Number(sysRules.priority_red_avg),
      priority_yellow_avg: Number(sysRules.priority_yellow_avg),
      priority_green_avg: Number(sysRules.priority_green_avg),
      updated_by: profile?.id,
      updated_at: new Date().toISOString(),
    };
    const { error } = await supabase.from('system_rules').upsert(payload, { onConflict: 'school_id' });
    if (error) return setStatusMsg('Xəta: ' + error.message);
    setStatusMsg('Sistem qaydaları və çəki əmsalları yadda saxlanıldı!');
    refreshAll();
  }

  function exportJsonBackup() {
    const backup = {
      exported_at: new Date().toISOString(),
      school_name: singleSchoolName,
      schools,
      academic_years: academicYears,
      system_rules: sysRules,
      school_classes: schoolClasses,
      subjects,
      students,
      ksq_periods: ksqPeriods,
      ksq_submissions: submissions,
      ksq_scores: allScores,
    };
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `QUBA04_Backup_${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
    URL.revokeObjectURL(url);
    setStatusMsg('Tam JSON ehtiyat nüsxəsi endirildi.');
  }

  async function handleJsonRestore(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const data = JSON.parse(text);
      if (!data || !Array.isArray(data.students)) {
        setStatusMsg('Xəta: Etibarlı ehtiyat nüsxə faylı deyil.');
        return;
      }
      if (data.subjects?.length) {
        await supabase.from('subjects').upsert(data.subjects.map((s) => ({ id: s.id, name: s.name })), { onConflict: 'name' });
      }
      if (data.students?.length) {
        await supabase.from('students').upsert(data.students.map(({ schools: _s, ...rest }) => rest), { onConflict: 'id' });
      }
      if (data.ksq_periods?.length) {
        await supabase.from('ksq_periods').upsert(data.ksq_periods.map(({ schools: _s, ...rest }) => rest), { onConflict: 'id' });
      }
      await supabase.from('score_audit_logs').insert({
        changed_by: profile?.id,
        action_type: 'backup_restore',
        note: `JSON ehtiyat nüsxəsindən bərpa edildi (${data.students.length} şagird)`,
      });
      setStatusMsg(`Ehtiyat nüsxə bərpa edildi (${data.students.length} şagird).`);
      refreshAll();
    } catch (err) {
      setStatusMsg('Bərpa xətası: ' + err.message);
    }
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

  function exportQualityExcel() {
    if (!qRows.length) return setStatusMsg('İxrac üçün nəticə tapılmadı.');
    const rows = qRows.map((r) => ({
      'Sinif': r.cls,
      'Fənn': r.subj,
      '5': r.g5,
      '4': r.g4,
      '3': r.g3,
      '2': r.g2,
      'Orta Bal': r.avg,
      'Kəmiyyət %': r.quantity,
      'Keyfiyyət %': r.quality,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Keyfiyyet_Kemiyyet');
    XLSX.writeFile(wb, 'QUBA04_Keyfiyyet_Kemiyyet.xlsx');
  }

  async function addBsqPeriod(e) {
    e.preventDefault();
    if (!targetSchoolForCreate) return setStatusMsg('Məktəb məlumatı tapılmadı (QUBA-04).');
    const monthNum = Number((bsqDate || '').slice(5, 7));
    const autoSem = (monthNum >= 2 && monthNum <= 8) ? 2 : 1;
    const targets = bsqSingleClass ? [bsqSingleClass] : bsqTargetClasses;
    const { error } = await supabase.from('ksq_periods').insert({
      title: bsqTitle.trim(),
      ksq_date: bsqDate,
      eval_type: 'BSQ',
      semester: autoSem || Number(bsqSem) || 1,
      school_id: targetSchoolForCreate,
      target_classes: targets,
      class_name: bsqSingleClass || null,
      subject: bsqSubject || null,
    });
    if (error) return setStatusMsg(error.message);
    setBsqTitle(''); setBsqDate(''); setBsqTargetClasses([]); setBsqSingleClass(''); setBsqSubject('');
    setStatusMsg('BSQ tarixi aktiv edildi!');
    await refreshAll();
  }

  async function deleteKsqPeriod(id) {
    await supabase.from('ksq_periods').delete().eq('id', id);
    setStatusMsg('Qiymətləndirmə tarixi silindi.');
    await refreshAll();
  }

  async function addSubject(e) {
    e.preventDefault();
    if (!newSubjectName.trim()) return;
    const { error } = await supabase.from('subjects').insert({ name: newSubjectName.trim() });
    if (error) return setStatusMsg(error.message);
    setNewSubjectName('');
    setStatusMsg('Yeni fənn əlavə edildi.');
    await refreshAll();
  }

  async function deleteSubject(id) {
    await supabase.from('subjects').delete().eq('id', id);
    setStatusMsg('Fənn silindi.');
    await refreshAll();
  }

  async function updateUserRole(userId, role) {
    await supabase.from('profiles').update({ role }).eq('id', userId);
    setStatusMsg('İstifadəçi rolu yeniləndi.');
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
    setStatusMsg('Xidmət silindi.');
    await refreshAll();
  }

  async function saveSchoolClass(e) {
    e.preventDefault();
    if (!targetSchoolForCreate) return setStatusMsg('Məktəb məlumatı tapılmadı (QUBA-04).');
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
    if (!targetSchoolForCreate) return setStatusMsg('Məktəb məlumatı tapılmadı (QUBA-04).');
    const rows = [];
    for (let g = 2; g <= 11; g++) {
      for (const idx of ['a', 'b']) {
        rows.push({ school_id: targetSchoolForCreate, grade_level: g, section_index: idx });
      }
    }
    const { error } = await supabase.from('school_classes').upsert(rows, { onConflict: 'school_id,grade_level,section_index' });
    if (error) return setStatusMsg(error.message);
    setStatusMsg('2–11-ci siniflər (a, b indeksləri ilə) məktəbə əlavə edildi!');
    await refreshAll();
  }

  async function deleteSchoolClass(id) {
    await supabase.from('school_classes').delete().eq('id', id);
    await refreshAll();
  }

  async function saveStudent(e) {
    e.preventDefault();
    if (!targetSchoolForCreate) return setStatusMsg('Məktəb məlumatı tapılmadı (QUBA-04).');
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
    setSelectedStudentIds((prev) => prev.filter((x) => x !== id));
    await refreshAll();
  }

  async function deleteSelectedClasses(classNamesToDelete) {
    const cleanNames = Array.from(new Set((classNamesToDelete || []).filter(Boolean)));
    if (!cleanNames.length) return;
    if (!confirm(`${cleanNames.length} sinfi (və həmin siniflərə bağlı şagird qeydlərini) silmək istədiyinizə əminsiniz?`)) return;
    const dbIds = schoolClasses.filter((c) => cleanNames.includes(c.class_name)).map((c) => c.id).filter(Boolean);
    for (let i = 0; i < dbIds.length; i += 200) {
      await supabase.from('school_classes').delete().in('id', dbIds.slice(i, i + 200));
    }
    for (let i = 0; i < cleanNames.length; i += 100) {
      await supabase.from('students').delete().in('class_name', cleanNames.slice(i, i + 100));
    }
    setSelectedClassIds([]);
    setStatusMsg(`${cleanNames.length} sinif silindi.`);
    await refreshAll();
  }

  async function deleteSelectedStudents(idsToDelete) {
    const cleanIds = (idsToDelete || []).filter(Boolean);
    if (!cleanIds.length) return;
    if (!confirm(`${cleanIds.length} şagirdi silmək istədiyinizə əminsiniz?`)) return;
    for (let i = 0; i < cleanIds.length; i += 200) {
      await supabase.from('students').delete().in('id', cleanIds.slice(i, i + 200));
    }
    setSelectedStudentIds([]);
    setStatusMsg(`${cleanIds.length} şagird silindi.`);
    await refreshAll();
  }

  async function deleteSubmissionRecord(subId) {
    if (!confirm('Bu KSQ/BSQ qeydini və ona bağlı balları silmək istədiyinizə əminsiniz?')) return;
    await supabase.from('ksq_submissions').delete().eq('id', subId);
    setStatusMsg('KSQ/BSQ qeydi silindi.');
    await refreshAll();
  }

  function getModalResults() {
    const rawMatches = visibleScores.filter((sc) => {
      const c = sc.ksq_submissions?.class_name || sc.students?.class_name;
      if (c !== resClass) return false;
      if (resSubject !== 'ALL' && sc.ksq_submissions?.subject !== resSubject) return false;
      if (resKsqId !== 'ALL') {
        if (resKsqId.startsWith('MULTI:::')) {
          const idPart = resKsqId.slice('MULTI:::'.length).split(':::')[0];
          const idSet = new Set(idPart.split(',').filter(Boolean));
          if (!idSet.has(sc.ksq_submissions?.ksq_period_id)) return false;
        } else if (resKsqId.includes(':::')) {
          const [pId, pSubj] = resKsqId.split(':::');
          if (sc.ksq_submissions?.ksq_period_id !== pId) return false;
          if (pSubj && sc.ksq_submissions?.subject !== pSubj) return false;
        } else if (sc.ksq_submissions?.ksq_period_id !== resKsqId) {
          return false;
        }
      }
      return true;
    });
    // Deduplicate by student_id when viewing a merged split-subject KSQ
    let matchingScores = rawMatches;
    if (resKsqId !== 'ALL' && resKsqId.startsWith('MULTI:::')) {
      const byStud = new Map();
      rawMatches.forEach((sc) => {
        const k = sc.student_id || sc.students?.id || sc.id;
        const ex = byStud.get(k);
        if (!ex) byStud.set(k, sc);
        else {
          const exG = !ex.is_absent && ex.score !== null && ex.score !== undefined;
          const curG = !sc.is_absent && sc.score !== null && sc.score !== undefined;
          if (!exG && curG) byStud.set(k, sc);
        }
      });
      matchingScores = Array.from(byStud.values());
    }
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

  const roleTitle = profile?.role === 'administrator' ? 'Super Admin Paneli' : profile?.role === 'director' ? 'Direktor Paneli' : 'Müavin Paneli';
  const allKnownClasses = Array.from(new Set([...filterBySchool(schoolClasses).map(c => c.class_name), ...visibleStudents.map(s => s.class_name)])).sort();

  const filteredStudentsList = visibleStudents.filter((s) => {
    if (studClassFilter && s.class_name !== studClassFilter) return false;
    if (studSearch.trim()) {
      const q = studSearch.trim().toLowerCase();
      return (s.full_name || '').toLowerCase().includes(q) || (s.utis_code || '').toLowerCase().includes(q);
    }
    return true;
  });

  const filteredLocks = visibleSubmissions.filter((s) => {
    const untilMs = s.unlocked_until ? new Date(s.unlocked_until).getTime() : 0;
    const locked = Boolean(s.confirmed_at && nowMs > untilMs);
    if (lockStatusFilter === 'LOCKED' && !locked) return false;
    if (lockStatusFilter === 'OPEN' && locked) return false;
    if (lockSearch.trim()) {
      const q = lockSearch.trim().toLowerCase();
      return (
        (s.profiles?.full_name || '').toLowerCase().includes(q) ||
        (s.subject || '').toLowerCase().includes(q) ||
        (s.class_name || '').toLowerCase().includes(q)
      );
    }
    return true;
  });

  const filteredUsers = visibleProfiles.filter((p) => {
    if (userRoleFilter !== 'ALL' && p.role !== userRoleFilter) return false;
    if (userSearch.trim()) {
      const q = userSearch.trim().toLowerCase();
      return (p.full_name || '').toLowerCase().includes(q) || (p.email || '').toLowerCase().includes(q);
    }
    return true;
  });

  const sideBtn = (id, label, Icon, badge = 0) => (
    <button
      onClick={() => { setTab(id); setSidebarOpen(false); }}
      className={`w-full flex items-center justify-between gap-2 px-3.5 py-2.5 rounded-xl text-xs sm:text-sm transition ${
        tab === id
          ? 'bg-[#3478DB] text-white font-bold shadow-md shadow-[#3478DB]/25'
          : 'text-[#EAF2FF]/80 hover:bg-white/10 hover:text-white'
      }`}
    >
      <span className="flex items-center gap-2.5 min-w-0">
        <Icon className="w-4 h-4 shrink-0" />
        <span className="truncate">{label}</span>
      </span>
      {badge > 0 && (
        <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold shrink-0 ${tab === id ? 'bg-white text-[#172B4D]' : 'bg-[#159B75] text-white'}`}>
          {badge}
        </span>
      )}
    </button>
  );

  return (
    <div className="min-h-screen bg-[#F4F7FB] flex flex-col font-sans">
      {/* Top Executive Header */}
      <header className="no-print bg-[#172B4D] text-white px-3 sm:px-6 py-3 sticky top-0 z-30 shadow-lg border-b border-white/10">
        <div className="max-w-7xl mx-auto flex items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <button onClick={() => setSidebarOpen(!sidebarOpen)} className="lg:hidden p-2 rounded-xl text-[#EAF2FF] hover:bg-white/10 shrink-0">
              {sidebarOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
            </button>
            <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-gradient-to-br from-[#3478DB] to-[#159B75] text-white flex items-center justify-center font-bold shrink-0 shadow-md">
              <ShieldCheck className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <h1 className="font-extrabold text-sm sm:text-base truncate tracking-tight">{roleTitle}</h1>
                <span className="hidden sm:inline-block px-2 py-0.5 rounded-full bg-[#3478DB]/30 border border-[#3478DB]/50 text-[#EAF2FF] text-[10px] font-bold">
                  QUBA-04 ERP
                </span>
              </div>
              <p className="text-[11px] sm:text-xs text-[#EAF2FF]/75 truncate">
                {profile?.full_name} • {singleSchoolName}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {isSuper && (
              <div className="hidden md:flex items-center gap-1 bg-white/10 px-2 py-1 rounded-xl border border-white/15">
                <span className="text-[10px] font-bold text-[#EAF2FF]/75 px-1.5 flex items-center gap-1"><Eye className="w-3 h-3 text-[#4ADE80]" /> Baxış:</span>
                <button onClick={() => enterViewAsMode('director', '/director')} className="px-2 py-1 rounded-lg text-[11px] font-semibold hover:bg-white/15 transition">Direktor</button>
                <button onClick={() => enterViewAsMode('deputy', '/deputy')} className="px-2 py-1 rounded-lg text-[11px] font-semibold hover:bg-white/15 transition">Müavin</button>
                <button onClick={() => enterViewAsMode('teacher', '/dashboard')} className="px-2 py-1 rounded-lg text-[11px] font-semibold hover:bg-white/15 transition">Müəllim</button>
              </div>
            )}
            <button
              onClick={refreshAll}
              disabled={refreshing}
              title="Məlumatları yenilə"
              className="p-2 sm:px-3 sm:py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-[#EAF2FF] text-xs font-semibold flex items-center gap-1.5 transition"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${refreshing ? 'animate-spin' : ''}`} />
              <span className="hidden md:inline">Yenilə</span>
            </button>
            {!isSuper && (
              <button onClick={() => router.push('/dashboard')} className="px-2.5 sm:px-3 py-1.5 rounded-xl bg-[#3478DB] hover:bg-[#2968C8] text-xs font-semibold flex items-center gap-1.5 transition">
                <ArrowLeft className="w-3.5 h-3.5" /> <span className="hidden sm:inline">Dərs Paneli</span>
              </button>
            )}
            <button onClick={logout} className="px-2.5 sm:px-3 py-1.5 rounded-xl bg-rose-500/20 hover:bg-rose-500/30 border border-rose-400/30 text-rose-100 text-xs font-semibold flex items-center gap-1.5 transition">
              <LogOut className="w-3.5 h-3.5" /> <span className="hidden sm:inline">Çıxış</span>
            </button>
          </div>
        </div>
        {isSuper && (
          <div className="md:hidden mt-2 pt-2 border-t border-white/10 flex items-center justify-between gap-1.5">
            <span className="text-[11px] font-bold text-[#EAF2FF]/80 flex items-center gap-1 shrink-0"><Eye className="w-3.5 h-3.5 text-[#4ADE80]" /> Baxış:</span>
            <div className="flex items-center gap-1.5 flex-1 justify-end">
              <button onClick={() => enterViewAsMode('director', '/director')} className="px-2.5 py-1 rounded-lg bg-white/10 hover:bg-white/20 text-[11px] font-semibold transition">Direktor</button>
              <button onClick={() => enterViewAsMode('deputy', '/deputy')} className="px-2.5 py-1 rounded-lg bg-white/10 hover:bg-white/20 text-[11px] font-semibold transition">Müavin</button>
              <button onClick={() => enterViewAsMode('teacher', '/dashboard')} className="px-2.5 py-1 rounded-lg bg-white/10 hover:bg-white/20 text-[11px] font-semibold transition">Müəllim</button>
            </div>
          </div>
        )}
      </header>

      <div className="flex-1 flex max-w-7xl w-full mx-auto">
        {/* Left Executive Sidebar */}
        <aside className={`no-print ${sidebarOpen ? 'fixed top-[61px] bottom-0 left-0 z-40 block' : 'hidden'} lg:block w-64 shrink-0 bg-[#172B4D] text-white p-4 space-y-1.5 overflow-y-auto border-r border-white/10`}>
          <p className="px-3 pt-1 pb-1.5 text-[10px] font-bold uppercase tracking-wider text-[#EAF2FF]/50">Analitika və Tədris</p>
          {sideBtn('stats', 'Ümumi Baxış & Diaqramlar', BarChart3)}
          {sideBtn('quality', 'Keyfiyyət, Kəmiyyət, Orta Bal', Award)}
          {sideBtn('classes', 'Siniflər & Şagirdlər', GraduationCap)}
          {sideBtn('ksq', 'KSQ / BSQ & Fənlər', CalendarDays)}
          {sideBtn('class_submissions', 'Sinif üzrə Yazılmış KSQ-lər', ClipboardList)}
          {sideBtn('class_locks', 'Müəllim Sinif & Fənn Kilidləri', Lock)}

          <p className="px-3 pt-4 pb-1.5 text-[10px] font-bold uppercase tracking-wider text-[#EAF2FF]/50">Nəzarət və İdarəetmə</p>
          {sideBtn('locks', 'Kilid İdarəetməsi', LockKeyhole, lockedSubCount)}
          {sideBtn('messages', 'Müəllim Mesajları', MessageSquare, openMsgCount)}
          {sideBtn('audit', 'Tarixçə (Audit Log)', History)}
          {sideBtn('users', 'İstifadəçilər', Users)}
          {sideBtn('services', 'Xidmətlər', Layers)}
          {isSuper && sideBtn('settings', 'Sayt & Menyu Ayarları', Settings)}
          {isSuper && sideBtn('rules', 'Tədris İli & Qaydalar', Sliders)}
          {isSuper && sideBtn('backup', 'Ehtiyat Nüsxə (Backup)', Database)}
        </aside>

        <main className="flex-1 p-4 sm:p-6 space-y-6 overflow-x-hidden">
          {statusMsg && (
            <div className="no-print p-3.5 rounded-2xl bg-[#159B75]/10 border border-[#159B75]/30 text-[#159B75] text-sm font-semibold flex justify-between items-center shadow-sm">
              <span>{statusMsg}</span>
              <button onClick={() => setStatusMsg('')} className="text-xs font-bold px-2 py-1 rounded-lg hover:bg-[#159B75]/15">Bağla</button>
            </div>
          )}

          {/* TAB: OVERVIEW & OFFICIAL STATISTIKA */}
          {tab === 'stats' && (
            <div className="space-y-6">
              {/* Executive Banner */}
              <div className="bg-gradient-to-r from-[#172B4D] via-[#1E3A6D] to-[#3478DB] rounded-3xl p-6 text-white shadow-lg flex flex-wrap items-center justify-between gap-4">
                <div>
                  <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-white/15 text-[11px] font-bold text-[#EAF2FF]">
                    <TrendingUp className="w-3.5 h-3.5 text-[#4ADE80]" /> Məktəb İdarəetmə Mərkəzi
                  </span>
                  <h2 className="text-xl sm:text-2xl font-extrabold mt-2 tracking-tight">Rəsmi Statistika və Göstəricilər</h2>
                  <p className="text-xs sm:text-sm text-[#EAF2FF]/80 mt-0.5">{singleSchoolName}</p>
                </div>
                <div className="flex flex-wrap gap-2">
                  <button onClick={() => setShowResultsModal(true)} className="no-print px-4 py-2.5 rounded-xl bg-[#159B75] hover:bg-[#118262] text-white text-xs font-bold shadow-md transition">
                    Sinif KSQ Nəticələrinə Bax
                  </button>
                  <button onClick={() => setTab('classes')} className="no-print px-4 py-2.5 rounded-xl bg-white/15 hover:bg-white/25 text-white text-xs font-bold transition">
                    UTİS & Şagird Bazası
                  </button>
                </div>
              </div>

              {/* Primary KPI Cards */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase tracking-wide">Qeydiyyatlı Şagird</p>
                  <p className="text-3xl font-extrabold text-[#172B4D] mt-1.5">{visibleStudents.length}</p>
                  <p className="text-[11px] text-[#3478DB] font-semibold mt-1">{allKnownClasses.length} aktiv sinif</p>
                </div>
                <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase tracking-wide">Yazılmış Summativ</p>
                  <p className="text-3xl font-extrabold text-[#3478DB] mt-1.5">{visibleSubmissions.length}</p>
                  <p className="text-[11px] text-slate-500 mt-1">{lockedSubCount} kilidli cədvəl</p>
                </div>
                <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase tracking-wide">Aktiv Müəllim</p>
                  <p className="text-3xl font-extrabold text-[#159B75] mt-1.5">{visibleProfiles.filter((p) => p.role === 'teacher').length}</p>
                  <p className="text-[11px] text-slate-500 mt-1">Cəmi {visibleProfiles.length} hesab</p>
                </div>
                <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
                  <p className="text-[11px] font-bold text-slate-500 uppercase tracking-wide">Ümumi Orta Bal</p>
                  <p className="text-3xl font-extrabold text-amber-600 mt-1.5">{avgVal}</p>
                  <p className="text-[11px] text-[#159B75] font-semibold mt-1">Keyfiyyət: {globalQuality}% • Kəmiyyət: {globalQuantity}%</p>
                </div>
              </div>

              {/* Official Visual Charts */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-4">
                  <h3 className="font-bold text-[#172B4D] text-sm">Qiymətlərin Rəsmi Paylanma Diaqramı</h3>
                  <div className="space-y-3">
                    {[
                      { g: 5, label: 'Qiymət 5 (Əla)', color: 'bg-[#159B75]', count: gCounts[5] },
                      { g: 4, label: 'Qiymət 4 (Yaxşı)', color: 'bg-[#3478DB]', count: gCounts[4] },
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
                          <div className="w-full h-3 bg-[#F4F7FB] rounded-full overflow-hidden">
                            <div className={`h-full ${item.color} rounded-full transition-all`} style={{ width: `${pct}%` }} />
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-4">
                  <h3 className="font-bold text-[#172B4D] text-sm">Siniflər üzrə Orta Bal Diaqramı</h3>
                  {classChartRows.length ? (
                    <div className="h-48 flex items-end gap-3 pt-4 border-b border-slate-200">
                      {classChartRows.map((c) => (
                        <div key={c.cls} className="flex-1 flex flex-col items-center gap-1.5 h-full justify-end">
                          <span className="text-[11px] font-bold text-[#172B4D]">{c.avg}</span>
                          <div className="w-full max-w-[36px] bg-gradient-to-t from-[#172B4D] to-[#3478DB] rounded-t-lg transition-all" style={{ height: `${Math.max(8, c.avg)}%` }} />
                          <span className="text-xs font-semibold text-slate-600 pb-1">{c.cls}</span>
                        </div>
                      ))}
                    </div>
                  ) : (
                    <p className="text-sm text-slate-400 py-12 text-center">Diaqram üçün hələ qiymət daxil edilməyib.</p>
                  )}
                </div>
              </div>

              {/* Recent Submissions Quick Table */}
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-3">
                <div className="flex items-center justify-between">
                  <h3 className="font-bold text-[#172B4D] text-sm">Son Summativ Təsdiqləri</h3>
                  <button onClick={() => setTab('locks')} className="text-xs font-bold text-[#3478DB] hover:underline">Hamısına bax →</button>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-xs">
                    <thead>
                      <tr className="bg-[#F4F7FB] text-slate-600 uppercase">
                        <th className="py-2.5 px-3 rounded-l-lg">Müəllim</th>
                        <th className="py-2.5 px-3">Fənn / Sinif</th>
                        <th className="py-2.5 px-3">Qiymətləndirmə</th>
                        <th className="py-2.5 px-3 rounded-r-lg">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y">
                      {visibleSubmissions.slice(0, 5).map((s) => {
                        const untilMs = s.unlocked_until ? new Date(s.unlocked_until).getTime() : 0;
                        const locked = s.confirmed_at && nowMs > untilMs;
                        return (
                          <tr key={s.id}>
                            <td className="py-2.5 px-3 font-semibold text-[#172B4D]">{s.profiles?.full_name || '—'}</td>
                            <td className="py-2.5 px-3">{s.subject} • <strong>{s.class_name}</strong></td>
                            <td className="py-2.5 px-3">[{s.ksq_periods?.eval_type || 'KSQ'}] {s.ksq_periods?.title}</td>
                            <td className="py-2.5 px-3">
                              {locked
                                ? <span className="px-2 py-0.5 rounded-full bg-rose-100 text-rose-700 font-semibold">Kilidli</span>
                                : <span className="px-2 py-0.5 rounded-full bg-[#159B75]/15 text-[#159B75] font-semibold">Açıq</span>}
                            </td>
                          </tr>
                        );
                      })}
                      {!visibleSubmissions.length && (
                        <tr><td colSpan="4" className="py-6 text-center text-slate-400">Hələ summativ qeydi yoxdur.</td></tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* TAB: KEYFİYYƏT, KƏMİYYƏT VƏ ORTA BAL */}
          {tab === 'quality' && (
            <div className="space-y-5">
              <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-lg font-bold text-[#172B4D]">Keyfiyyət, Kəmiyyət və Orta Bal</h2>
                    <p className="text-xs text-slate-500">Sinif və fənn üzrə filtr seçərək rəsmi göstəricilərə baxın</p>
                  </div>
                  <div className="no-print flex gap-2">
                    <button onClick={exportQualityExcel} className="px-3 py-1.5 rounded-xl bg-[#159B75] text-white text-xs font-semibold flex items-center gap-1.5">
                      <Download className="w-4 h-4" /> Excel
                    </button>
                    <button onClick={() => window.print()} className="px-3 py-1.5 rounded-xl border border-slate-200 text-xs font-semibold flex items-center gap-1.5 hover:bg-[#F4F7FB]">
                      <Printer className="w-4 h-4" /> Çap / PDF
                    </button>
                  </div>
                </div>

                <div className="no-print grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <select value={qClass} onChange={(e) => setQClass(e.target.value)} className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-[#F4F7FB]/60 font-semibold text-[#172B4D]">
                    <option value="ALL">Bütün siniflər</option>
                    {allKnownClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                  </select>
                  <select value={qSubject} onChange={(e) => setQSubject(e.target.value)} className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-[#F4F7FB]/60 font-semibold text-[#172B4D]">
                    <option value="ALL">Bütün fənlər</option>
                    {subjects.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
                  </select>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                  <div className="p-4 rounded-xl bg-amber-50 text-amber-900 border border-amber-100">
                    <p className="text-xs font-semibold">Orta Bal</p>
                    <p className="text-2xl font-extrabold mt-1">{qAvgAll}</p>
                  </div>
                  <div className="p-4 rounded-xl bg-[#EAF2FF] text-[#172B4D] border border-[#3478DB]/20">
                    <p className="text-xs font-semibold">Kəmiyyət Faizi</p>
                    <p className="text-2xl font-extrabold mt-1 text-[#3478DB]">{qQuantityAll}%</p>
                  </div>
                  <div className="p-4 rounded-xl bg-[#159B75]/10 text-[#159B75] border border-[#159B75]/20">
                    <p className="text-xs font-semibold">Keyfiyyət Faizi</p>
                    <p className="text-2xl font-extrabold mt-1">{qQualityAll}%</p>
                  </div>
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/80 overflow-x-auto shadow-sm">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-[#F4F7FB] border-b text-xs text-slate-600 uppercase">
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
                      <tr key={i} className="hover:bg-[#F4F7FB]/50">
                        <td className="py-2.5 px-4 font-bold text-[#172B4D]">{r.cls}</td>
                        <td className="py-2.5 px-4">{r.subj}</td>
                        <td className="py-2.5 px-4 font-mono text-xs">{r.g5} / {r.g4} / {r.g3} / {r.g2}</td>
                        <td className="py-2.5 px-4 font-semibold">{r.avg}</td>
                        <td className="py-2.5 px-4 text-[#3478DB] font-bold">{r.quantity}%</td>
                        <td className="py-2.5 px-4 text-[#159B75] font-bold">{r.quality}%</td>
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
                <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200/80 p-6 space-y-4 shadow-sm">
                  <div className="flex items-center justify-between gap-2">
                    <h2 className="font-bold text-[#172B4D]">Mövcud Siniflər ({mergedClasses.length})</h2>
                    {targetSchoolForCreate && (
                      <button type="button" onClick={seedStandardClassesForSchool} className="px-2.5 py-1 rounded-lg bg-[#EAF2FF] hover:bg-[#3478DB]/20 text-[#3478DB] text-[11px] font-bold">
                        + 2–11 Sinifləri Yarat
                      </button>
                    )}
                  </div>
                  <form onSubmit={saveSchoolClass} className="flex flex-wrap gap-2 bg-[#F4F7FB] p-3 rounded-xl border border-slate-200/70">
                    <select value={clsGrade} onChange={(e) => setClsGrade(e.target.value)} className="border rounded-xl px-2.5 py-2 text-sm bg-white">
                      {[2,3,4,5,6,7,8,9,10,11].map((g) => <option key={g} value={g}>{g}-ci sinif</option>)}
                    </select>
                    <input required maxLength={3} value={clsIndex} onChange={(e) => setClsIndex(e.target.value)} placeholder="İndeks" className="border rounded-xl px-3 py-2 text-sm w-24 bg-white" />
                    <button type="submit" className="px-3.5 py-2 rounded-xl bg-[#3478DB] text-white text-xs font-bold">{clsEditId ? 'Saxla' : 'Əlavə et'}</button>
                    {clsEditId && <button type="button" onClick={() => { setClsEditId(null); setClsIndex('a'); }} className="px-2.5 py-2 rounded-xl border text-xs">Ləğv</button>}
                  </form>
                  {(() => {
                    const allClassNames = mergedClasses.map((c) => c.class_name).filter(Boolean);
                    const allClsSelected = allClassNames.length > 0 && allClassNames.every((name) => selectedClassIds.includes(name));
                    return (
                      <div className="flex flex-wrap items-center justify-between gap-2 bg-[#F4F7FB] px-3 py-2 rounded-xl border border-slate-200/70 text-xs">
                        <label className="inline-flex items-center gap-2 font-semibold text-[#172B4D] cursor-pointer">
                          <input
                            type="checkbox"
                            checked={allClsSelected}
                            onChange={(e) => setSelectedClassIds(e.target.checked ? allClassNames : [])}
                            className="rounded border-slate-300 cursor-pointer"
                          />
                          Hamısını seç ({allClassNames.length})
                        </label>
                        <div className="flex items-center gap-2">
                          {selectedClassIds.length > 0 && (
                            <button
                              type="button"
                              onClick={() => deleteSelectedClasses(selectedClassIds)}
                              className="px-2.5 py-1 rounded-lg bg-rose-600 text-white font-bold hover:bg-rose-700"
                            >
                              Seçilənləri sil ({selectedClassIds.length})
                            </button>
                          )}
                          {allClassNames.length > 0 && (
                            <button
                              type="button"
                              onClick={() => deleteSelectedClasses(allClassNames)}
                              className="px-2.5 py-1 rounded-lg border border-rose-200 text-rose-600 font-bold hover:bg-rose-50"
                            >
                              Hamısını sil
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })()}
                  <div className="divide-y max-h-[420px] overflow-y-auto">
                    {mergedClasses.map((c) => (
                      <div key={c.id || c.class_name} className="py-2.5 flex items-center justify-between text-sm">
                        <div className="flex items-center gap-2">
                          <input
                            type="checkbox"
                            checked={selectedClassIds.includes(c.class_name)}
                            onChange={(e) => {
                              setSelectedClassIds((prev) => e.target.checked ? [...prev, c.class_name] : prev.filter((x) => x !== c.class_name));
                            }}
                            className="rounded border-slate-300 cursor-pointer"
                          />
                          <span className="px-2 py-0.5 rounded bg-[#EAF2FF] text-[#3478DB] font-bold text-xs">{c.grade_level}</span>
                          <span className="px-2 py-0.5 rounded bg-amber-50 text-amber-800 font-semibold text-xs">{c.section_index}</span>
                          <span className="font-bold text-[#172B4D]">{c.class_name} sinfi</span>
                        </div>
                        <div className="flex gap-2">
                          <button onClick={() => { setClsEditId(c.id || null); setClsGrade(String(c.grade_level)); setClsIndex(c.section_index); }} className="px-2 py-1 rounded-lg border text-xs text-[#3478DB] flex items-center gap-1"><Pencil className="w-3 h-3" /> Redaktə</button>
                          <button onClick={() => c.id ? deleteSchoolClass(c.id) : deleteSelectedClasses([c.class_name])} className="px-2 py-1 rounded-lg border border-rose-200 text-xs text-rose-600 flex items-center gap-1"><Trash2 className="w-3 h-3" /> Sil</button>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="lg:col-span-7 bg-white rounded-2xl border border-slate-200/80 p-6 space-y-4 shadow-sm">
                  <div className="bg-[#EAF2FF]/60 border border-dashed border-[#3478DB]/40 rounded-2xl p-4 flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="font-bold text-[#172B4D] text-sm">UTİS Excel-dən Kütləvi İmport</h3>
                      <p className="text-xs text-slate-500">Sinif, UTİS kodu, Ad Soyad, Bölmə</p>
                    </div>
                    <div className="flex gap-2">
                      <button onClick={downloadSampleExcel} className="px-3 py-1.5 rounded-xl border bg-white text-xs font-semibold flex items-center gap-1.5"><Download className="w-3.5 h-3.5" /> Nümunə</button>
                      <label className="px-3 py-1.5 rounded-xl bg-[#3478DB] text-white text-xs font-bold flex items-center gap-1.5 cursor-pointer">
                        <UploadCloud className="w-3.5 h-3.5" /> Excel Yüklə
                        <input type="file" accept=".xlsx,.xls,.csv" onChange={handleExcelUpload} className="hidden" />
                      </label>
                    </div>
                  </div>

                  <div className="flex flex-wrap justify-between items-center gap-2">
                    <h2 className="font-bold text-[#172B4D]">Şagirdlər ({filteredStudentsList.length} / {visibleStudents.length})</h2>
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={toggleBlurStudents}
                        className={`px-2.5 py-1.5 rounded-xl border text-xs font-semibold inline-flex items-center gap-1.5 transition ${
                          blurStudents ? 'bg-amber-50 border-amber-300 text-amber-800' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                        }`}
                      >
                        {blurStudents ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
                        {blurStudents ? 'Adları Göstər' : 'Adları Bulanıqlaşdır'}
                      </button>
                      <div className="relative">
                        <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-2" />
                        <input
                          value={studSearch}
                          onChange={(e) => setStudSearch(e.target.value)}
                          placeholder="Ad və ya UTİS axtar..."
                          className="border rounded-xl pl-8 pr-2.5 py-1.5 text-xs bg-white w-44"
                        />
                      </div>
                      <select value={studClassFilter} onChange={(e) => setStudClassFilter(e.target.value)} className="border rounded-xl px-2.5 py-1.5 text-xs bg-white">
                        <option value="">Bütün siniflər</option>
                        {allKnownClasses.map((c) => <option key={c} value={c}>{c}</option>)}
                      </select>
                    </div>
                  </div>
                  <form onSubmit={saveStudent} className="grid grid-cols-2 sm:grid-cols-5 gap-2 bg-[#F4F7FB] p-3 rounded-xl border border-slate-200/70">
                    <input required value={studUtis} onChange={(e) => setStudUtis(e.target.value)} placeholder="UTİS kodu" className="border rounded-xl px-2.5 py-2 text-xs bg-white" />
                    <input required value={studName} onChange={(e) => setStudName(e.target.value)} placeholder="Ad Soyad" className="border rounded-xl px-2.5 py-2 text-xs bg-white sm:col-span-2" />
                    <input required value={studClass} onChange={(e) => setStudClass(e.target.value)} placeholder="Sinif (5a)" className="border rounded-xl px-2.5 py-2 text-xs bg-white" />
                    <button type="submit" className="px-3 py-2 rounded-xl bg-[#159B75] text-white text-xs font-bold">{studFormId ? 'Yenilə' : 'Əlavə et'}</button>
                  </form>
                  {(() => {
                    const filteredIds = filteredStudentsList.map((s) => s.id).filter(Boolean);
                    const allStudSelected = filteredIds.length > 0 && filteredIds.every((id) => selectedStudentIds.includes(id));
                    return (
                      <div className="flex flex-wrap items-center justify-between gap-2 bg-[#F4F7FB] px-3 py-2 rounded-xl border border-slate-200/70 text-xs">
                        <label className="inline-flex items-center gap-2 font-semibold text-[#172B4D] cursor-pointer">
                          <input
                            type="checkbox"
                            checked={allStudSelected}
                            onChange={(e) => setSelectedStudentIds(e.target.checked ? filteredIds : [])}
                            className="rounded border-slate-300"
                          />
                          Hamısını seç ({filteredIds.length})
                        </label>
                        <div className="flex items-center gap-2">
                          {selectedStudentIds.length > 0 && (
                            <button
                              type="button"
                              onClick={() => deleteSelectedStudents(selectedStudentIds)}
                              className="px-2.5 py-1 rounded-lg bg-rose-600 text-white font-bold hover:bg-rose-700"
                            >
                              Seçilənləri sil ({selectedStudentIds.length})
                            </button>
                          )}
                          {filteredIds.length > 0 && (
                            <button
                              type="button"
                              onClick={() => deleteSelectedStudents(filteredIds)}
                              className="px-2.5 py-1 rounded-lg border border-rose-200 text-rose-600 font-bold hover:bg-rose-50"
                            >
                              Hamısını sil
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })()}
                  <div className="overflow-x-auto max-h-96">
                    <table className="w-full text-left text-xs">
                      <thead>
                        <tr className="bg-[#F4F7FB] border-b text-slate-600 uppercase">
                          <th className="py-2 px-2 w-8"></th>
                          <th className="py-2 px-3">Sinif</th>
                          <th className="py-2 px-3">UTİS</th>
                          <th className="py-2 px-3">Ad Soyad</th>
                          <th className="py-2 px-3 text-right">Əməliyyat</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y">
                        {filteredStudentsList.map((s) => (
                          <tr key={s.id} className="hover:bg-[#F4F7FB]/60">
                            <td className="py-2 px-2">
                              <input
                                type="checkbox"
                                checked={selectedStudentIds.includes(s.id)}
                                onChange={(e) => setSelectedStudentIds((prev) => e.target.checked ? [...prev, s.id] : prev.filter((x) => x !== s.id))}
                                className="rounded border-slate-300"
                              />
                            </td>
                            <td className="py-2 px-3 font-bold text-[#172B4D]">{s.class_name}</td>
                            <td className="py-2 px-3 font-mono">{s.utis_code}</td>
                            <td className={`py-2 px-3 font-medium ${blurStudents ? 'blur-sm select-none' : ''}`}>{s.full_name}</td>
                            <td className="py-2 px-3 text-right space-x-2">
                              <button onClick={() => { setStudFormId(s.id); setStudUtis(s.utis_code); setStudName(s.full_name); setStudClass(s.class_name); }} className="text-[#3478DB] hover:underline font-semibold">Redaktə</button>
                              <button onClick={() => deleteStudent(s.id)} className="text-rose-600 hover:underline font-semibold">Sil</button>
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

          {/* TAB: CLASS_LOCKS (Müəllim Sinif & Fənn Kilidləri) */}
          {tab === 'class_locks' && (() => {
            const allTeachersList = visibleProfiles.filter((u) => {
              const hasTc = teacherClasses.some((tc) => tc.teacher_id === u.id);
              const isLocked = u.permissions?.classes_locked === true;
              return u.role === 'teacher' || hasTc || isLocked;
            });

            const teacherRows = allTeachersList.map((u) => {
              const pairs = teacherClasses.filter((tc) => tc.teacher_id === u.id);
              const isLocked = u.permissions?.classes_locked === true;
              const status = isLocked ? 'LOCKED' : pairs.length === 0 ? 'EMPTY' : 'OPEN';
              return { user: u, pairs, isLocked, status };
            });

            const totalCnt = teacherRows.length;
            const lockedCnt = teacherRows.filter((r) => r.status === 'LOCKED').length;
            const openCnt = teacherRows.filter((r) => r.status === 'OPEN').length;
            const emptyCnt = teacherRows.filter((r) => r.status === 'EMPTY').length;

            const filteredRows = teacherRows.filter((r) => {
              if (classLockFilter !== 'ALL' && r.status !== classLockFilter) return false;
              if (classLockSearch.trim()) {
                const q = classLockSearch.toLowerCase();
                return (r.user.full_name || '').toLowerCase().includes(q) || (r.user.email || '').toLowerCase().includes(q);
              }
              return true;
            });

            const activeRow = filteredRows.find((r) => r.user.id === selectedClassLockTeacherId) || filteredRows[0] || null;
            const subjectMap = {};
            if (activeRow) {
              activeRow.pairs.forEach((p) => {
                const subj = p.subject || 'Digər';
                if (!subjectMap[subj]) subjectMap[subj] = [];
                if (!subjectMap[subj].includes(p.class_name)) subjectMap[subj].push(p.class_name);
              });
            }
            const groupedSubjects = Object.entries(subjectMap)
              .sort(([a], [b]) => a.localeCompare(b, 'az'))
              .map(([subj, clsList]) => ({
                subject: subj,
                classes: [...clsList].sort((a, b) => a.localeCompare(b, 'az', { numeric: true })),
              }));

            return (
              <div className="space-y-4">
                {/* Top 4 KPI cards */}
                <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                  <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-sm">
                    <div className="text-[11px] font-bold text-slate-400 uppercase tracking-wider">Ümumi Müəllim</div>
                    <div className="text-2xl font-extrabold text-[#172B4D] mt-1">{totalCnt}</div>
                  </div>
                  <div className="bg-amber-50/60 rounded-2xl border border-amber-200 p-4 shadow-sm">
                    <div className="flex items-center gap-1.5 text-[11px] font-bold text-amber-700 uppercase tracking-wider">
                      <Lock className="w-3.5 h-3.5" /> Kilidlənib
                    </div>
                    <div className="text-2xl font-extrabold text-amber-800 mt-1">{lockedCnt}</div>
                  </div>
                  <div className="bg-emerald-50/60 rounded-2xl border border-emerald-200 p-4 shadow-sm">
                    <div className="flex items-center gap-1.5 text-[11px] font-bold text-[#159B75] uppercase tracking-wider">
                      <Unlock className="w-3.5 h-3.5" /> Açıqdır
                    </div>
                    <div className="text-2xl font-extrabold text-[#159B75] mt-1">{openCnt}</div>
                  </div>
                  <div className="bg-slate-50 rounded-2xl border border-slate-200/80 p-4 shadow-sm">
                    <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                      <AlertTriangle className="w-3.5 h-3.5 text-amber-500" /> Seçimsiz
                    </div>
                    <div className="text-2xl font-extrabold text-slate-700 mt-1">{emptyCnt}</div>
                  </div>
                </div>

                {/* Filter bar */}
                <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-sm flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-base font-bold text-[#172B4D]">Müəllim Sinif & Fənn Kilidləri ({filteredRows.length})</h2>
                    <p className="text-xs text-slate-500 mt-0.5">Soldan müəllimi seçin; sağda onun fənləri, sinifləri və kilid açma düyməsi açılacaq.</p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <input
                      type="text"
                      value={classLockSearch}
                      onChange={(e) => setClassLockSearch(e.target.value)}
                      placeholder="Müəllim axtar..."
                      className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-[#F4F7FB]/60 w-48"
                    />
                    <select
                      value={classLockFilter}
                      onChange={(e) => setClassLockFilter(e.target.value)}
                      className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white font-semibold"
                    >
                      <option value="ALL">Hamısı ({totalCnt})</option>
                      <option value="LOCKED">Kilidlənib ({lockedCnt})</option>
                      <option value="OPEN">Açıqdır ({openCnt})</option>
                      <option value="EMPTY">Seçimsiz ({emptyCnt})</option>
                    </select>
                  </div>
                </div>

                {/* Master-Detail Split */}
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                  {/* Left: Teacher list */}
                  <div className="lg:col-span-4 bg-white rounded-2xl border border-slate-200/80 p-3 shadow-sm">
                    <div className="text-[11px] font-bold text-slate-400 uppercase px-2 pb-2">Müəllimlər ({filteredRows.length})</div>
                    <div className="space-y-1.5 max-h-[520px] overflow-y-auto pr-1">
                      {filteredRows.length ? filteredRows.map((r) => {
                        const isSelected = activeRow?.user.id === r.user.id;
                        return (
                          <button
                            key={r.user.id}
                            type="button"
                            onClick={() => setSelectedClassLockTeacherId(r.user.id)}
                            className={`w-full flex items-center justify-between gap-2 px-3 py-2.5 rounded-xl text-left text-xs font-semibold transition ${
                              isSelected
                                ? 'bg-indigo-600 text-white shadow-sm'
                                : 'bg-[#F4F7FB]/70 text-[#172B4D] hover:bg-[#EAF2FF]'
                            }`}
                          >
                            <span className="truncate">{r.user.full_name}</span>
                            <span className="flex items-center gap-1.5 shrink-0">
                              {r.status === 'LOCKED' ? (
                                <Lock className={`w-3.5 h-3.5 ${isSelected ? 'text-amber-300' : 'text-amber-500'}`} />
                              ) : r.status === 'OPEN' ? (
                                <Unlock className={`w-3.5 h-3.5 ${isSelected ? 'text-emerald-200' : 'text-[#159B75]'}`} />
                              ) : (
                                <AlertTriangle className={`w-3.5 h-3.5 ${isSelected ? 'text-slate-200' : 'text-slate-400'}`} />
                              )}
                              <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold ${
                                isSelected ? 'bg-white/20 text-white' : 'bg-white text-slate-700 border border-slate-200'
                              }`}>
                                {r.pairs.length}
                              </span>
                            </span>
                          </button>
                        );
                      }) : (
                        <div className="py-8 text-center text-xs text-slate-400">Uyğun müəllim tapılmadı.</div>
                      )}
                    </div>
                  </div>

                  {/* Right: Selected teacher details */}
                  <div className="lg:col-span-8 bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-4">
                    {activeRow ? (
                      <>
                        <div className="flex flex-wrap items-start justify-between gap-3 border-b border-slate-100 pb-4">
                          <div>
                            <div className="flex flex-wrap items-center gap-2">
                              <h3 className="text-base font-bold text-[#172B4D]">{activeRow.user.full_name}</h3>
                              {activeRow.isLocked ? (
                                <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-amber-100 text-amber-800 text-[11px] font-bold">
                                  <Lock className="w-3 h-3" />
                                  Kilidlənib {activeRow.user.permissions?.classes_locked_at ? `(${activeRow.user.permissions.classes_locked_at})` : ''}
                                </span>
                              ) : activeRow.pairs.length > 0 ? (
                                <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-emerald-100 text-[#159B75] text-[11px] font-bold">
                                  <Unlock className="w-3 h-3" /> Açıqdır
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-600 text-[11px] font-bold">
                                  Seçimsiz
                                </span>
                              )}
                            </div>
                            <p className="text-xs text-slate-500 mt-1">
                              {activeRow.user.email || '—'} • 🏫 {activeRow.user.schools?.name || singleSchoolName}
                            </p>
                          </div>
                          <div className="flex flex-wrap items-center gap-2">
                            {activeRow.isLocked ? (
                              <button
                                type="button"
                                onClick={() => toggleTeacherClassLock(activeRow.user, false)}
                                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-amber-500 hover:bg-amber-600 text-white text-xs font-bold shadow-sm transition"
                              >
                                <Unlock className="w-3.5 h-3.5" /> Sinif Kilidini Aç
                              </button>
                            ) : (
                              <button
                                type="button"
                                onClick={() => toggleTeacherClassLock(activeRow.user, true)}
                                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-slate-200 hover:bg-amber-500 hover:text-white text-slate-700 text-xs font-bold transition"
                              >
                                <Lock className="w-3.5 h-3.5" /> Sinifləri Kilidlə
                              </button>
                            )}
                            <button
                              type="button"
                              onClick={() => enterViewAsMode('teacher', '/dashboard', activeRow.user.id)}
                              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-50 hover:bg-emerald-100 text-[#159B75] border border-emerald-200 text-xs font-bold transition"
                            >
                              Kabinetə Keç
                            </button>
                          </div>
                        </div>

                        <div className="overflow-x-auto">
                          <table className="w-full text-left text-xs">
                            <thead>
                              <tr className="bg-[#F4F7FB] border-b text-[11px] text-slate-500 uppercase">
                                <th className="py-2.5 px-3">Fənn</th>
                                <th className="py-2.5 px-3">Seçilmiş Siniflər</th>
                                <th className="py-2.5 px-3 text-right">Say</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y">
                              {groupedSubjects.length ? groupedSubjects.map((g) => (
                                <tr key={g.subject} className="hover:bg-[#F4F7FB]/50">
                                  <td className="py-3 px-3 font-bold text-indigo-600 align-top whitespace-nowrap">{g.subject}</td>
                                  <td className="py-3 px-3">
                                    <div className="flex flex-wrap gap-1.5">
                                      {g.classes.map((cls) => (
                                        <span key={cls} className="px-2.5 py-0.5 rounded-lg bg-indigo-50 text-indigo-700 border border-indigo-200 text-[11px] font-bold">
                                          {cls}
                                        </span>
                                      ))}
                                    </div>
                                  </td>
                                  <td className="py-3 px-3 text-right font-bold text-[#172B4D] align-top">{g.classes.length}</td>
                                </tr>
                              )) : (
                                <tr>
                                  <td colSpan="3" className="py-8 text-center text-slate-400">
                                    Bu müəllim hələ heç bir fənn və sinif seçməyib.
                                  </td>
                                </tr>
                              )}
                            </tbody>
                          </table>
                        </div>
                      </>
                    ) : (
                      <div className="py-12 text-center text-slate-400 text-sm">Soldan müəllim seçin.</div>
                    )}
                  </div>
                </div>
              </div>
            );
          })()}

          {/* TAB: LOCKS (KSQ / BSQ 24 saatlıq kilidləri) */}
          {tab === 'locks' && (
            <div className="space-y-4">
              <div className="bg-white rounded-2xl border border-slate-200/80 p-4 shadow-sm flex flex-wrap items-center justify-between gap-3">
                <div className="relative flex-1 min-w-[200px]">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                  <input
                    value={lockSearch}
                    onChange={(e) => setLockSearch(e.target.value)}
                    placeholder="Müəllim, fənn və ya sinif axtar..."
                    className="w-full border border-slate-200 rounded-xl pl-9 pr-3 py-2 text-xs bg-[#F4F7FB]/60"
                  />
                </div>
                <select value={lockStatusFilter} onChange={(e) => setLockStatusFilter(e.target.value)} className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white font-semibold">
                  <option value="ALL">Bütün statuslar ({visibleSubmissions.length})</option>
                  <option value="LOCKED">Yalnız kilidlilər ({lockedSubCount})</option>
                  <option value="OPEN">Açıq olanlar</option>
                </select>
              </div>
              <div className="bg-white rounded-2xl border border-slate-200/80 overflow-x-auto shadow-sm">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-[#F4F7FB] border-b text-xs text-slate-600 uppercase">
                      <th className="py-3 px-4">Müəllim</th>
                      <th className="py-3 px-4">Fənn / Sinif</th>
                      <th className="py-3 px-4">Qiymətləndirmə</th>
                      <th className="py-3 px-4">Status</th>
                      <th className="py-3 px-4 text-right">Kilidi Aç</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {filteredLocks.length ? filteredLocks.map((s) => {
                      const untilMs = s.unlocked_until ? new Date(s.unlocked_until).getTime() : 0;
                      const locked = s.confirmed_at && nowMs > untilMs;
                      return (
                        <tr key={s.id} className="hover:bg-[#F4F7FB]/50">
                          <td className="py-3 px-4 font-semibold text-[#172B4D]">{s.profiles?.full_name}</td>
                          <td className="py-3 px-4">{s.subject} • <strong>{s.class_name}</strong></td>
                          <td className="py-3 px-4">[{s.ksq_periods?.eval_type || 'KSQ'}] {s.ksq_periods?.title}</td>
                          <td className="py-3 px-4">
                            {locked
                              ? <span className="px-2.5 py-1 rounded-full bg-rose-100 text-rose-700 text-xs font-semibold">Kilidli</span>
                              : <span className="px-2.5 py-1 rounded-full bg-[#159B75]/15 text-[#159B75] text-xs font-semibold">Açıq ({formatDuration(untilMs - nowMs)})</span>}
                          </td>
                          <td className="py-3 px-4 text-right flex justify-end gap-2">
                            <select value={unlockHours[s.id] || 24} onChange={(e) => setUnlockHours({ ...unlockHours, [s.id]: e.target.value })} className="border rounded-lg px-2 py-1 text-xs">
                              <option value="1">1 saat</option>
                              <option value="6">6 saat</option>
                              <option value="24">24 saat</option>
                              <option value="48">48 saat</option>
                            </select>
                            <button onClick={() => unlockSubmission(s.id)} className="px-3 py-1 rounded-lg bg-[#3478DB] hover:bg-[#172B4D] text-white text-xs font-bold transition">Aç</button>
                          </td>
                        </tr>
                      );
                    }) : <tr><td colSpan="5" className="py-8 text-center text-slate-400">Uyğun qeyd tapılmadı.</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* TAB: MESSAGES */}
          {tab === 'messages' && (
            <div className="bg-white rounded-2xl border border-slate-200/80 p-6 space-y-4 shadow-sm">
              <h2 className="font-bold text-[#172B4D]">Müəllimlərdən Gələn Bildiriş və Problemlər</h2>
              <div className="space-y-3">
                {visibleMessages.length ? visibleMessages.map((m) => (
                  <div key={m.id} className="p-4 rounded-2xl border border-slate-200 bg-[#F4F7FB]/50 space-y-2">
                    <div className="flex flex-wrap justify-between gap-2">
                      <div>
                        <span className="font-bold text-sm text-[#172B4D]">{m.title}</span>
                        <span className="ml-2 text-xs text-slate-500">— {m.profiles?.full_name} ({m.profiles?.phone || '—'})</span>
                      </div>
                      <span className={`px-2.5 py-0.5 rounded-full text-xs font-semibold ${m.status === 'resolved' ? 'bg-[#159B75]/15 text-[#159B75]' : 'bg-amber-100 text-amber-800'}`}>
                        {m.status === 'resolved' ? 'Həll edildi' : 'Gözləyir'}
                      </span>
                    </div>
                    <p className="text-sm text-slate-700">{m.message}</p>
                    {m.admin_reply && <div className="p-2.5 rounded-xl bg-[#EAF2FF] text-[#172B4D] text-xs"><strong>Cavab:</strong> {m.admin_reply}</div>}
                    <div className="flex gap-2">
                      <input value={replyMap[m.id] || ''} onChange={(e) => setReplyMap({ ...replyMap, [m.id]: e.target.value })} placeholder="Cavab yazın..." className="flex-1 border rounded-xl px-3 py-1.5 text-xs bg-white" />
                      <button onClick={() => replyMessage(m.id)} className="px-3.5 py-1.5 rounded-xl bg-[#159B75] text-white text-xs font-bold flex items-center gap-1"><CheckCircle2 className="w-3.5 h-3.5" /> Cavabla</button>
                    </div>
                  </div>
                )) : <p className="text-sm text-slate-400">Hələ mesaj yoxdur.</p>}
              </div>
            </div>
          )}

          {/* TAB: KSQ & SUBJECTS */}
          {tab === 'ksq' && (() => {
            const bsqEligibleClasses = [...new Set([...schoolClasses.map((sc) => sc.class_name), ...students.map((st) => st.class_name)].filter((c) => c && isBsqGradeAllowed(c)))]
              .sort((a, b) => a.localeCompare(b, 'az', { numeric: true }));
            const selGradeNum = Number((bsqSingleClass.match(/^\d+/) || [0])[0]);
            const isFullBsqGrade = [4, 9, 11].includes(selGradeNum);
            const examSubjects = ['Azərbaycan dili', 'Riyaziyyat', 'İngilis dili', 'Rus dili', 'Fransız dili', 'Alman dili', 'Xarici dil'];
            const bsqEligibleSubjects = !bsqSingleClass
              ? []
              : isFullBsqGrade
                ? subjects.map((s) => s.name)
                : subjects.map((s) => s.name).filter((n) => examSubjects.some((ex) => n.toLowerCase().includes(ex.toLowerCase()) || ex.toLowerCase().includes(n.toLowerCase())));

            // Resolve exact teacher / creator for every KSQ & BSQ period (no generic "Ümumi" bucket)
            const schoolPeriods = filterBySchool(ksqPeriods);
            const normCls = (v = '') => String(v || '').trim().toLowerCase().replace(/\s+/g, '');
            const periodOwnerMap = {};
            schoolPeriods.forEach((k) => {
              let resolvedTeacherId = k.teacher_id || null;
              if (!resolvedTeacherId) {
                const subMatch = submissions.find((s) => s.ksq_period_id === k.id && s.teacher_id);
                if (subMatch) resolvedTeacherId = subMatch.teacher_id;
              }
              if (!resolvedTeacherId && k.class_name && k.subject) {
                const tcMatch = teacherClasses.find(
                  (tc) => normCls(tc.class_name) === normCls(k.class_name) && tc.subject === k.subject
                );
                if (tcMatch) resolvedTeacherId = tcMatch.teacher_id;
              }
              const tProf = resolvedTeacherId ? profiles.find((p) => p.id === resolvedTeacherId) : null;
              const cProf = k.created_by ? profiles.find((p) => p.id === k.created_by) : null;
              const roleLabel = (r) => (r === 'administrator' ? 'Admin' : r === 'director' ? 'Direktor' : r === 'deputy' ? 'Müavin' : 'Müəllim');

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
              if (!periodOwnerMap[ownerId]) {
                periodOwnerMap[ownerId] = { id: ownerId, name: ownerName, items: [] };
              }
              periodOwnerMap[ownerId].items.push({ ...k, _resolvedOwnerName: rowTeacherName });
            });
            const ownerList = Object.values(periodOwnerMap).sort((a, b) => a.name.localeCompare(b.name, 'az'));
            const activeOwner = ownerList.find((o) => o.id === selectedKsqOwnerId) || ownerList[0];

            // Group activeOwner.items by subject
            const ownerSubjMap = {};
            (activeOwner?.items || []).forEach((k) => {
              const subj = k.subject || (k.eval_type === 'BSQ' ? 'Ümumi BSQ' : 'Digər');
              if (!ownerSubjMap[subj]) ownerSubjMap[subj] = [];
              ownerSubjMap[subj].push(k);
            });
            const ownerSubjGroups = Object.entries(ownerSubjMap)
              .sort(([a], [b]) => a.localeCompare(b, 'az'))
              .map(([subj, items]) => ({
                subject: subj,
                items: [...items].sort((a, b) => (a.ksq_date || '').localeCompare(b.ksq_date || '')),
              }));

            return (
              <div className="space-y-6">
                {/* Top Row: BSQ Aktivləşdirmə + Fənlər */}
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
                  <div className="lg:col-span-7 bg-white rounded-2xl border border-slate-200/80 p-5 space-y-3.5 shadow-sm">
                    <div>
                      <h3 className="font-bold text-[#172B4D]">BSQ Aktivləşdirmə (Yalnız Rəhbərlik)</h3>
                      <p className="text-xs text-slate-500 mt-0.5">BSQ tarixini yalnız məktəb rəhbərliyi əlavə edib aktiv edir; KSQ tarixlərini müəllimlər özləri daxil edir.</p>
                    </div>
                    <form onSubmit={addBsqPeriod} className="p-4 rounded-2xl bg-amber-50/50 border border-amber-200 space-y-3">
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
                        <input
                          required
                          value={bsqTitle}
                          onChange={(e) => setBsqTitle(e.target.value)}
                          placeholder="BSQ-1"
                          className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white"
                        />
                        <select
                          value={bsqSingleClass}
                          onChange={(e) => { setBsqSingleClass(e.target.value); setBsqSubject(''); }}
                          className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white font-semibold"
                        >
                          <option value="">Sinif seçin (IV–XI)...</option>
                          {bsqEligibleClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                        </select>
                        <select
                          value={bsqSubject}
                          onChange={(e) => setBsqSubject(e.target.value)}
                          disabled={!bsqSingleClass}
                          className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white disabled:bg-slate-100 disabled:text-slate-400"
                        >
                          <option value="">{bsqSingleClass ? 'Bütün uyğun fənlər' : 'Əvvəlcə sinif seçin'}</option>
                          {bsqEligibleSubjects.map((s) => <option key={s} value={s}>{s}</option>)}
                        </select>
                      </div>
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                        <input
                          required
                          type="date"
                          value={bsqDate}
                          onChange={(e) => setBsqDate(e.target.value)}
                          className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white"
                        />
                        <button type="submit" className="px-4 py-2 rounded-xl bg-amber-600 hover:bg-amber-700 text-white text-xs font-bold shadow-sm transition">
                          BSQ Aktiv Et
                        </button>
                      </div>
                    </form>
                    <div className="p-3 rounded-xl bg-amber-50/70 border border-amber-200/80 text-[11px] text-amber-900">
                      <strong>BSQ Qaydası:</strong> I–III siniflərdə BSQ keçirilmir • <strong>IV, IX, XI siniflər:</strong> Bütün fənlər • <strong>V–VIII və X siniflər:</strong> Buraxılış fənləri (Azərbaycan dili, Riyaziyyat, Xarici dil).
                    </div>
                  </div>

                  <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200/80 p-5 space-y-4 shadow-sm">
                    <h3 className="font-bold text-[#172B4D]">Fənlər ({subjects.length})</h3>
                    <form onSubmit={addSubject} className="flex gap-2">
                      <input required value={newSubjectName} onChange={(e) => setNewSubjectName(e.target.value)} placeholder="Yeni fənn" className="border border-slate-200 rounded-xl px-3 py-2 text-xs flex-1 bg-[#F4F7FB]/50" />
                      <button type="submit" className="px-4 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold transition">Əlavə et</button>
                    </form>
                    <div className="flex flex-wrap gap-2">
                      {subjects.map((s) => (
                        <span key={s.id} className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-[#EAF2FF] text-indigo-700 text-xs font-semibold border border-indigo-200/60">
                          {s.name}
                          <button onClick={() => deleteSubject(s.id)} className="text-indigo-400 hover:text-rose-600" title="Sil">
                            <X className="w-3 h-3" />
                          </button>
                        </span>
                      ))}
                    </div>
                  </div>
                </div>

                {/* Bottom Section: Mövcud KSQ və BSQ Tarixləri */}
                <div className="bg-white rounded-2xl border border-slate-200/80 p-5 space-y-4 shadow-sm">
                  <div>
                    <h3 className="font-bold text-[#172B4D]">Mövcud KSQ və BSQ Tarixləri</h3>
                    <p className="text-xs text-slate-500 mt-0.5">Soldan müəllimi və ya qeyd edən rəhbər şəxsi seçin; sağda fənlər üzrə tarix cədvəli açılacaq.</p>
                  </div>
                  <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                    <div className="lg:col-span-4 border border-slate-200/80 rounded-2xl p-3 bg-[#F4F7FB]/40">
                      <div className="text-[11px] font-bold text-slate-400 uppercase px-2 pb-2">Müəllimlər ({ownerList.length})</div>
                      <div className="space-y-1.5 max-h-96 overflow-y-auto pr-1">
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
                              }`}>
                                {o.items.length}
                              </span>
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    <div className="lg:col-span-8 space-y-4">
                      {ownerSubjGroups.length ? ownerSubjGroups.map((g) => (
                        <div key={g.subject} className="border border-slate-200/80 rounded-2xl overflow-hidden shadow-sm">
                          <div className="px-4 py-3 bg-[#F4F7FB]/70 border-b border-slate-100 flex items-center justify-between">
                            <span className="font-bold text-sm text-[#172B4D]">{g.subject}</span>
                            <span className="px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200 text-[11px] font-bold">
                              {g.items.length} tarix
                            </span>
                          </div>
                          <div className="overflow-x-auto">
                            <table className="w-full text-left text-xs">
                              <thead>
                                <tr className="border-b text-[10px] text-slate-400 uppercase bg-white">
                                  <th className="py-2 px-4">Summativ</th>
                                  <th className="py-2 px-4">Sinif</th>
                                  <th className="py-2 px-4">Müəllim / Qeyd edən</th>
                                  <th className="py-2 px-4">Tarix</th>
                                  <th className="py-2 px-4 text-right">Əməliyyat</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y bg-white">
                                {g.items.map((k) => {
                                  const clsLabel = k.class_name || (Array.isArray(k.target_classes) && k.target_classes.length ? k.target_classes.join(', ') : 'Ümumi');
                                  return (
                                    <tr key={k.id} className="hover:bg-[#F4F7FB]/50">
                                      <td className="py-2.5 px-4">
                                        <span className={`inline-block px-2 py-0.5 rounded text-[10px] font-bold mr-2 ${
                                          (k.eval_type || 'KSQ') === 'BSQ' ? 'bg-amber-100 text-amber-800' : 'bg-indigo-50 text-indigo-700'
                                        }`}>
                                          {k.eval_type || 'KSQ'}
                                        </span>
                                        <span className="font-bold text-[#172B4D]">{k.title}</span>
                                      </td>
                                      <td className="py-2.5 px-4 font-bold text-indigo-600">{clsLabel}</td>
                                      <td className="py-2.5 px-4 text-slate-700 font-medium">{k._resolvedOwnerName || activeOwner?.name || '—'}</td>
                                      <td className="py-2.5 px-4 font-mono text-slate-600">{k.ksq_date}</td>
                                      <td className="py-2.5 px-4 text-right">
                                        <button
                                          type="button"
                                          onClick={() => deleteKsqPeriod(k.id)}
                                          className="px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-600 text-[11px] font-bold border border-rose-200 transition"
                                        >
                                          Sil
                                        </button>
                                      </td>
                                    </tr>
                                  );
                                })}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      )) : (
                        <div className="border border-slate-200/80 rounded-2xl p-10 text-center text-xs text-slate-400">
                          Bu seçim üzrə qeyd edilmiş KSQ və ya BSQ tarixi yoxdur.
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              </div>
            );
          })()}

          {/* TAB: CLASS_SUBMISSIONS (Sinif üzrə Yazılmış KSQ və BSQ-lər) */}
          {tab === 'class_submissions' && (() => {
            const availSubjList = [...new Set(visibleSubmissions.map((s) => s.subject).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'az'));
            const filteredSubs = visibleSubmissions.filter((s) => subSubjectFilter === 'ALL' || s.subject === subSubjectFilter);

            const classMap = {};
            filteredSubs.forEach((s) => {
              const cls = s.class_name || 'Digər';
              if (!classMap[cls]) classMap[cls] = [];
              classMap[cls].push(s);
            });
            const classGroups = Object.entries(classMap)
              .sort(([a], [b]) => a.localeCompare(b, 'az', { numeric: true }))
              .map(([cls, items]) => ({ className: cls, items }));

            const activeClsGroup = classGroups.find((g) => g.className === selectedSubClass) || classGroups[0] || null;

            // Group active class submissions by subject & merge split-group KSQs (e.g. Xarici dil)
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
                mergedItems: mergeSubgroupSubmissions(sg.items, allScores),
              }))
              .sort((a, b) => a.subject.localeCompare(b.subject, 'az'));

            return (
              <div className="space-y-4">
                <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-base font-bold text-[#172B4D]">Sinif üzrə Yazılmış KSQ və BSQ-lər ({filteredSubs.length})</h2>
                    <p className="text-xs text-slate-500 mt-0.5">Soldan sinif seçin; sağda fənlər üzrə qruplaşdırılmış yığcam cədvəl açılacaq.</p>
                  </div>
                  <select
                    value={subSubjectFilter}
                    onChange={(e) => setSubSubjectFilter(e.target.value)}
                    className="border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white font-semibold"
                  >
                    <option value="ALL">Bütün fənlər ({availSubjList.length})</option>
                    {availSubjList.map((subj) => <option key={subj} value={subj}>{subj}</option>)}
                  </select>
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                  {/* Left: Siniflər */}
                  <div className="lg:col-span-3 bg-white rounded-2xl border border-slate-200/80 p-3 shadow-sm">
                    <div className="text-[11px] font-bold text-slate-400 uppercase px-2 pb-2">Siniflər ({classGroups.length})</div>
                    <div className="space-y-1.5 max-h-[520px] overflow-y-auto pr-1">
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
                            <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold shrink-0 ${
                              isSel ? 'bg-white/20 text-white' : 'bg-white text-slate-700 border border-slate-200'
                            }`}>
                              {g.items.length}
                            </span>
                          </button>
                        );
                      }) : (
                        <div className="py-8 text-center text-xs text-slate-400">Yazılmış KSQ/BSQ tapılmadı.</div>
                      )}
                    </div>
                  </div>

                  {/* Right: Subject-grouped tables */}
                  <div className="lg:col-span-9 space-y-4">
                    {subjGroups.length ? subjGroups.map((sg) => (
                      <div key={sg.subject} className="bg-white rounded-2xl border border-slate-200/80 overflow-hidden shadow-sm">
                        <div className="px-4 py-3 bg-[#F4F7FB]/60 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2">
                            <span className="px-2 py-0.5 rounded-lg bg-indigo-600 text-white text-[11px] font-bold">{activeClsGroup.className}</span>
                            <span className="font-bold text-sm text-[#172B4D]">{sg.subject}</span>
                            <span className="text-xs text-slate-500">• {sg.teacherName}</span>
                          </div>
                          <span className="px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200 text-[11px] font-bold">
                            {sg.mergedItems.length} summativ
                          </span>
                        </div>
                        <div className="overflow-x-auto">
                          <table className="w-full text-left text-xs">
                            <thead>
                              <tr className="border-b text-[10px] text-slate-400 uppercase bg-white">
                                <th className="py-2.5 px-4">Summativ</th>
                                <th className="py-2.5 px-3">Yarımil</th>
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
                                  const untilMs = sub.unlocked_until ? new Date(sub.unlocked_until).getTime() : 0;
                                  const isSubLocked = sub._groupSubs.every((gs) => gs.confirmed_at && nowMs > (gs.unlocked_until ? new Date(gs.unlocked_until).getTime() : 0));
                                  const evalType = sub.ksq_periods?.eval_type || 'KSQ';
                                  const semLabel = `${sub.ksq_periods?.semester || 1}-ci yarımil`;
                                  return (
                                    <tr key={sub._mergedSubIds.join('_')} className="hover:bg-[#F4F7FB]/50">
                                      <td className="py-2.5 px-4">
                                        <span className={`inline-block px-2 py-0.5 rounded text-[10px] font-bold mr-2 ${
                                          evalType === 'BSQ' ? 'bg-amber-100 text-amber-800' : 'bg-indigo-50 text-indigo-700'
                                        }`}>
                                          {evalType}
                                        </span>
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
                                      <td className="py-2.5 px-3 text-slate-600">{semLabel}</td>
                                      <td className="py-2.5 px-3 font-mono text-slate-600">{sub._displayDate || '—'}</td>
                                      <td className="py-2.5 px-3 text-center font-bold text-[#172B4D]">{subScores.length}</td>
                                      <td className="py-2.5 px-3 text-center font-bold text-indigo-600">{avg}</td>
                                      <td className="py-2.5 px-3 text-center">
                                        {isSubLocked ? (
                                          <span className="px-2.5 py-0.5 rounded-full bg-rose-100 text-rose-700 text-[10px] font-bold">Kilidli</span>
                                        ) : (
                                          <span className="px-2.5 py-0.5 rounded-full bg-emerald-100 text-[#159B75] text-[10px] font-bold">Açıq</span>
                                        )}
                                      </td>
                                      <td className="py-2.5 px-4 text-right space-x-1.5 whitespace-nowrap">
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setResClass(sub.class_name);
                                            setResSubject(sub.subject);
                                            setResKsqId(sub._mergedPeriodIds.length > 1 ? `MULTI:::${sub._mergedPeriodIds.join(',')}:::${sub.subject}` : (sub.ksq_period_id || 'ALL'));
                                            setShowResultsModal(true);
                                          }}
                                          className="px-2.5 py-1 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-[11px] font-bold border border-indigo-200 transition"
                                        >
                                          Bax
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => deleteSubmissionRecord(sub.id)}
                                          className="px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-600 text-[11px] font-bold border border-rose-200 transition"
                                        >
                                          Sil
                                        </button>
                                      </td>
                                    </tr>
                                  );
                                })}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )) : (
                      <div className="bg-white rounded-2xl border border-slate-200/80 p-10 text-center text-xs text-slate-400">
                        Bu sinif üzrə yazılmış KSQ və ya BSQ tapılmadı.
                      </div>
                    )}
                  </div>
                </div>
              </div>
            );
          })()}

          {/* TAB: AUDIT */}
          {tab === 'audit' && (
            <div className="bg-white rounded-2xl border border-slate-200/80 overflow-x-auto shadow-sm">
              <table className="w-full text-left text-sm">
                <thead>
                  <tr className="bg-[#F4F7FB] border-b text-xs text-slate-600 uppercase">
                    <th className="py-3 px-4">Tarix</th>
                    <th className="py-3 px-4">Dəyişən</th>
                    <th className="py-3 px-4">Şagird</th>
                    <th className="py-3 px-4">Köhnə → Yeni</th>
                    <th className="py-3 px-4">Qeyd</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {filterBySchool(auditLogs).length ? filterBySchool(auditLogs).map((l) => (
                    <tr key={l.id} className="hover:bg-[#F4F7FB]/50">
                      <td className="py-2.5 px-4 text-xs text-slate-500">{new Date(l.created_at).toLocaleString('az-AZ')}</td>
                      <td className="py-2.5 px-4 font-medium text-[#172B4D]">{l.profiles?.full_name || '—'}</td>
                      <td className="py-2.5 px-4"><span className={blurStudents ? 'blur-sm select-none inline-block' : ''}>{l.students?.full_name}</span> ({l.students?.class_name})</td>
                      <td className="py-2.5 px-4 font-mono text-xs">{l.old_score ?? '—'} → <strong>{l.new_score ?? 'Qaib'}</strong></td>
                      <td className="py-2.5 px-4 text-xs text-slate-500">{l.note}</td>
                    </tr>
                  )) : <tr><td colSpan="5" className="py-8 text-center text-slate-400">Hələ dəyişiklik tarixçəsi yoxdur.</td></tr>}
                </tbody>
              </table>
              <div className="border-t border-slate-200 p-4 bg-[#F4F7FB]">
                <h3 className="text-xs font-bold uppercase text-slate-600 mb-3">Sistemə Giriş Tarixçəsi (Son 50)</h3>
                <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
                  <table className="w-full text-left text-xs">
                    <thead>
                      <tr className="bg-[#F4F7FB] border-b text-slate-600 uppercase">
                        <th className="py-2.5 px-3">Tarix</th>
                        <th className="py-2.5 px-3">İstifadəçi</th>
                        <th className="py-2.5 px-3">Rol</th>
                        <th className="py-2.5 px-3">E-poçt</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y">
                      {loginHistory.map((lh) => (
                        <tr key={lh.id}>
                          <td className="py-2 px-3 text-slate-500">{new Date(lh.created_at).toLocaleString('az-AZ')}</td>
                          <td className="py-2 px-3 font-semibold">{lh.profiles?.full_name || '—'}</td>
                          <td className="py-2 px-3">{lh.profiles?.role || '—'}</td>
                          <td className="py-2 px-3 text-slate-500">{lh.email}</td>
                        </tr>
                      ))}
                      {loginHistory.length === 0 && (
                        <tr><td colSpan="4" className="py-4 text-center text-slate-400">Hələ giriş tarixçəsi yoxdur.</td></tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* TAB: USERS */}
          {tab === 'users' && (() => {
            const selectedUser = filteredUsers.find((u) => u.id === selectedUserId) || filteredUsers[0] || null;
            const roleLabelMap = { teacher: 'Müəllim', deputy: 'Müavin', director: 'Direktor', administrator: 'Rəhbər' };
            return (
              <div className="space-y-4">
                <div className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm space-y-4">
                  <div>
                    <h2 className="font-bold text-[#172B4D]">İstifadəçilərin İdarəedilməsi</h2>
                    <p className="text-xs text-slate-500">Axtarış və ya seçim qutusu vasitəsilə istədiyiniz müəllimi və ya rəhbər şəxsi seçib tənzimləyin.</p>
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-12 gap-3">
                    <div className="relative md:col-span-4">
                      <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                      <input
                        value={userSearch}
                        onChange={(e) => setUserSearch(e.target.value)}
                        placeholder="Ad, soyad və ya e-poçt..."
                        className="w-full border border-slate-200 rounded-xl pl-9 pr-3 py-2 text-xs bg-[#F4F7FB]/60"
                      />
                    </div>
                    <select
                      value={userRoleFilter}
                      onChange={(e) => setUserRoleFilter(e.target.value)}
                      className="md:col-span-3 border border-slate-200 rounded-xl px-3 py-2 text-xs bg-white font-semibold"
                    >
                      <option value="ALL">Bütün rollar ({visibleProfiles.length})</option>
                      <option value="teacher">Müəllimlər</option>
                      <option value="deputy">Müavinlər</option>
                      <option value="director">Direktor</option>
                      <option value="administrator">Rəhbər</option>
                    </select>
                    <select
                      value={selectedUser?.id || ''}
                      onChange={(e) => setSelectedUserId(e.target.value)}
                      className="md:col-span-5 border border-[#3478DB]/40 rounded-xl px-3 py-2 text-xs bg-[#EAF2FF]/40 font-bold text-[#172B4D]"
                    >
                      {filteredUsers.length ? filteredUsers.map((u) => (
                        <option key={u.id} value={u.id}>
                          {u.full_name} — {roleLabelMap[u.role] || u.role} {u.is_active === false ? '(Bloklanıb)' : ''}
                        </option>
                      )) : <option value="">İstifadəçi tapılmadı</option>}
                    </select>
                  </div>
                </div>

                {selectedUser ? (
                  <div className="bg-white rounded-2xl border border-slate-200/80 p-6 shadow-sm space-y-5">
                    <div className="flex flex-wrap items-center justify-between gap-3 border-b pb-4">
                      <div>
                        <h3 className="text-lg font-extrabold text-[#172B4D]">{selectedUser.full_name}</h3>
                        <p className="text-xs text-slate-500">{selectedUser.email} • Mobil: {selectedUser.phone || '—'}</p>
                      </div>
                      <div className="flex items-center gap-2">
                        <span className={`px-3 py-1 rounded-full text-xs font-bold ${selectedUser.is_active === false ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-[#159B75]'}`}>
                          {selectedUser.is_active === false ? 'Bloklanıb' : 'Aktiv'}
                        </span>
                        {selectedUser.id !== profile?.id && (
                          <>
                            <button
                              onClick={() => toggleUserActive(selectedUser.id, selectedUser.is_active)}
                              className={`px-3.5 py-1.5 rounded-xl text-xs font-bold transition ${selectedUser.is_active === false ? 'bg-[#159B75] text-white' : 'bg-amber-600 text-white hover:bg-amber-700'}`}
                            >
                              {selectedUser.is_active === false ? 'Bloku Aç' : 'Hesabı Blokla'}
                            </button>
                            <button
                              onClick={() => deleteUserAccount(selectedUser)}
                              className="px-3.5 py-1.5 rounded-xl text-xs font-bold bg-rose-600 text-white hover:bg-rose-700 inline-flex items-center gap-1 transition"
                            >
                              <Trash2 className="w-3.5 h-3.5" /> İstifadəçini Sil
                            </button>
                          </>
                        )}
                      </div>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      <div className="p-4 rounded-xl bg-[#F4F7FB] border border-slate-200/80 space-y-2">
                        <label className="block text-xs font-bold text-slate-600">Sistem Rolu</label>
                        <select
                          value={selectedUser.role}
                          disabled={!isSuper}
                          onChange={(e) => updateUserRole(selectedUser.id, e.target.value)}
                          className="w-full border border-slate-200 rounded-xl px-3 py-2 text-sm font-semibold bg-white"
                        >
                          <option value="teacher">Müəllim</option>
                          <option value="deputy">Müavin</option>
                          <option value="director">Direktor</option>
                          {isSuper && <option value="administrator">Rəhbər</option>}
                        </select>
                      </div>

                      <div className="p-4 rounded-xl bg-[#F4F7FB] border border-slate-200/80 space-y-2">
                        <label className="block text-xs font-bold text-slate-600">Həvalə olunmuş siniflər</label>
                        <div className="flex items-center gap-2">
                          <input
                            type="text"
                            placeholder="məs: 5a, 5b"
                            value={classAssignEdits[selectedUser.id] ?? (Array.isArray(selectedUser.assigned_classes) ? selectedUser.assigned_classes.join(', ') : '')}
                            onChange={(e) => setClassAssignEdits({ ...classAssignEdits, [selectedUser.id]: e.target.value })}
                            className="flex-1 border border-slate-200 rounded-xl px-3 py-2 text-sm bg-white"
                          />
                          <button
                            onClick={() => saveAssignedClasses(selectedUser.id)}
                            className="px-4 py-2 rounded-xl bg-[#3478DB] hover:bg-[#172B4D] text-white text-xs font-bold transition"
                          >
                            Saxla
                          </button>
                        </div>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="bg-white rounded-2xl border border-slate-200/80 p-8 text-center text-sm text-slate-400">
                    Filtrə uyğun istifadəçi tapılmadı.
                  </div>
                )}
              </div>
            );
          })()}

          {/* TAB: SERVICES */}
          {tab === 'services' && (
            <div className="space-y-5">
              <form onSubmit={addService} className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm grid grid-cols-1 sm:grid-cols-5 gap-3">
                <input required value={svcTitle} onChange={(e) => setSvcTitle(e.target.value)} placeholder="Xidmət adı" className="border rounded-xl px-3 py-2 text-sm" />
                <input value={svcDesc} onChange={(e) => setSvcDesc(e.target.value)} placeholder="Qısa təsvir" className="border rounded-xl px-3 py-2 text-sm" />
                <input value={svcUrl} onChange={(e) => setSvcUrl(e.target.value)} placeholder="Link (istəyə bağlı)" className="border rounded-xl px-3 py-2 text-sm" />
                <select value={svcVisibility} onChange={(e) => setSvcVisibility(e.target.value)} className="border rounded-xl px-3 py-2 text-sm bg-white">
                  <option value="all">Hamıya görünsün</option>
                  <option value="admin_only">Yalnız Rəhbər/Admin</option>
                </select>
                <button type="submit" className="px-4 py-2 rounded-xl bg-[#159B75] text-white text-sm font-bold flex items-center justify-center gap-1.5"><Plus className="w-4 h-4" /> Əlavə Et</button>
              </form>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                {servicesList.map((sv) => (
                  <div key={sv.id} className="bg-white rounded-2xl border border-slate-200/80 p-5 shadow-sm flex flex-col justify-between gap-3">
                    <div>
                      <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-[#EAF2FF] text-[#3478DB]">{sv.visibility === 'admin_only' ? 'Yalnız Admin' : 'Hamıya açıq'}</span>
                      <h3 className="font-bold text-[#172B4D] mt-2">{sv.title}</h3>
                      <p className="text-xs text-slate-500 mt-1">{sv.description}</p>
                    </div>
                    <div className="flex justify-between pt-2 border-t text-xs">
                      {sv.url ? <a href={sv.url} target="_blank" rel="noreferrer" className="text-[#3478DB] font-semibold flex items-center gap-1">Keçid <ExternalLink className="w-3.5 h-3.5" /></a> : <span className="text-slate-400">Daxili</span>}
                      <button onClick={() => deleteService(sv.id)} className="text-rose-600 font-semibold">Sil</button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* TAB: SETTINGS */}
          {tab === 'settings' && isSuper && (
            <div className="bg-white rounded-2xl border border-slate-200/80 p-6 space-y-5 shadow-sm max-w-3xl">
              <div>
                <h2 className="text-lg font-bold text-[#172B4D]">Giriş Ekranı və Menyu Ayarları</h2>
                <p className="text-xs text-slate-500">Giriş səhifəsindəki başlıqları və sol menyu adlarını buradan idarə edə bilərsiniz.</p>
              </div>
              <form onSubmit={saveSiteSettings} className="space-y-4">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div>
                    <label className="block text-xs font-bold text-slate-600 mb-1">Üst Nişan</label>
                    <input value={siteSettings.hero_badge} onChange={(e) => setSiteSettings({ ...siteSettings, hero_badge: e.target.value })} className="w-full border rounded-xl px-3 py-2 text-sm" />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-600 mb-1">Şüar (1-ci sətir)</label>
                    <input value={siteSettings.hero_title_1} onChange={(e) => setSiteSettings({ ...siteSettings, hero_title_1: e.target.value })} className="w-full border rounded-xl px-3 py-2 text-sm" />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-600 mb-1">Şüar (2-ci sətir - yaşıl)</label>
                    <input value={siteSettings.hero_title_2} onChange={(e) => setSiteSettings({ ...siteSettings, hero_title_2: e.target.value })} className="w-full border rounded-xl px-3 py-2 text-sm" />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-600 mb-1">3 Üstünlük Kartı</label>
                    <div className="grid grid-cols-3 gap-2">
                      <input value={siteSettings.card1_title} onChange={(e) => setSiteSettings({ ...siteSettings, card1_title: e.target.value })} className="border rounded-xl px-2 py-2 text-xs" />
                      <input value={siteSettings.card2_title} onChange={(e) => setSiteSettings({ ...siteSettings, card2_title: e.target.value })} className="border rounded-xl px-2 py-2 text-xs" />
                      <input value={siteSettings.card3_title} onChange={(e) => setSiteSettings({ ...siteSettings, card3_title: e.target.value })} className="border rounded-xl px-2 py-2 text-xs" />
                    </div>
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-600 mb-1">Giriş Alt Açıqlaması</label>
                  <textarea rows={2} value={siteSettings.hero_subtitle} onChange={(e) => setSiteSettings({ ...siteSettings, hero_subtitle: e.target.value })} className="w-full border rounded-xl px-3 py-2 text-sm" />
                </div>
                <div className="pt-3 border-t">
                  <p className="text-xs font-bold text-[#172B4D] mb-2">Menyu Adları</p>
                  <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
                    <div>
                      <label className="block text-[11px] text-slate-500 mb-1">Statistika</label>
                      <input value={siteSettings.menu_stats} onChange={(e) => setSiteSettings({ ...siteSettings, menu_stats: e.target.value })} className="w-full border rounded-xl px-2.5 py-2 text-xs" />
                    </div>
                    <div>
                      <label className="block text-[11px] text-slate-500 mb-1">Məlumatlarım</label>
                      <input value={siteSettings.menu_my_info} onChange={(e) => setSiteSettings({ ...siteSettings, menu_my_info: e.target.value })} className="w-full border rounded-xl px-2.5 py-2 text-xs" />
                    </div>
                    <div>
                      <label className="block text-[11px] text-slate-500 mb-1">KSQ</label>
                      <input value={siteSettings.menu_ksq} onChange={(e) => setSiteSettings({ ...siteSettings, menu_ksq: e.target.value })} className="w-full border rounded-xl px-2.5 py-2 text-xs" />
                    </div>
                    <div>
                      <label className="block text-[11px] text-slate-500 mb-1">Xidmətlər</label>
                      <input value={siteSettings.menu_services} onChange={(e) => setSiteSettings({ ...siteSettings, menu_services: e.target.value })} className="w-full border rounded-xl px-2.5 py-2 text-xs" />
                    </div>
                    <div>
                      <label className="block text-[11px] text-slate-500 mb-1">Admin Panel</label>
                      <input value={siteSettings.menu_admin} onChange={(e) => setSiteSettings({ ...siteSettings, menu_admin: e.target.value })} className="w-full border rounded-xl px-2.5 py-2 text-xs" />
                    </div>
                  </div>
                </div>
                <button type="submit" className="px-5 py-2.5 rounded-xl bg-[#3478DB] hover:bg-[#172B4D] text-white text-sm font-bold transition">Yadda Saxla</button>
              </form>
            </div>
          )}

          {/* TAB: ACADEMIC YEARS & SYSTEM RULES */}
          {tab === 'rules' && isSuper && (
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              <div className="bg-white rounded-2xl border border-slate-200/80 p-6 space-y-4 shadow-sm">
                <h2 className="text-base font-bold text-[#172B4D]">Tədris İlləri İdarəetməsi</h2>
                <form onSubmit={addAcademicYear} className="flex gap-2">
                  <input value={newYearName} onChange={(e) => setNewYearName(e.target.value)} placeholder="məs: 2026-2027" className="border rounded-xl px-3 py-2 text-sm flex-1" />
                  <button type="submit" className="px-4 py-2 rounded-xl bg-[#3478DB] text-white text-xs font-bold">Əlavə Et</button>
                </form>
                <div className="divide-y">
                  {academicYears.map((y) => (
                    <div key={y.id} className="py-2.5 flex items-center justify-between text-sm">
                      <span className="font-semibold">{y.name}</span>
                      <div className="flex items-center gap-2">
                        {y.is_active ? (
                          <span className="px-2.5 py-0.5 rounded-full bg-emerald-100 text-[#159B75] text-xs font-bold">Aktiv</span>
                        ) : (
                          <button onClick={() => setActiveAcademicYear(y.id)} className="px-2.5 py-1 rounded-lg bg-[#EAF2FF] text-[#3478DB] text-xs font-semibold">Aktiv Et</button>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <form onSubmit={saveSystemRules} className="bg-white rounded-2xl border border-slate-200/80 p-6 space-y-4 shadow-sm">
                <h2 className="text-base font-bold text-[#172B4D]">Qiymətləndirmə və Prioritet Qaydaları</h2>
                <div className="grid grid-cols-2 gap-3 text-xs">
                  <div>
                    <label className="block font-semibold mb-1">KSQ Çəkisi (məs: 0.4)</label>
                    <input type="number" step="0.05" value={sysRules.ksq_weight} onChange={(e) => setSysRules({ ...sysRules, ksq_weight: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">BSQ Çəkisi (məs: 0.6)</label>
                    <input type="number" step="0.05" value={sysRules.bsq_weight} onChange={(e) => setSysRules({ ...sysRules, bsq_weight: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">"2" qiymət maks. bal</label>
                    <input type="number" value={sysRules.grade_2_max} onChange={(e) => setSysRules({ ...sysRules, grade_2_max: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">"3" qiymət maks. bal</label>
                    <input type="number" value={sysRules.grade_3_max} onChange={(e) => setSysRules({ ...sysRules, grade_3_max: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">"4" qiymət maks. bal</label>
                    <input type="number" value={sysRules.grade_4_max} onChange={(e) => setSysRules({ ...sysRules, grade_4_max: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Qırmızı prioritet (&lt; bal)</label>
                    <input type="number" value={sysRules.priority_red_avg} onChange={(e) => setSysRules({ ...sysRules, priority_red_avg: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Sarı prioritet (&lt; bal)</label>
                    <input type="number" value={sysRules.priority_yellow_avg} onChange={(e) => setSysRules({ ...sysRules, priority_yellow_avg: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Yaşıl hədəf (≥ bal)</label>
                    <input type="number" value={sysRules.priority_green_avg} onChange={(e) => setSysRules({ ...sysRules, priority_green_avg: e.target.value })} className="w-full border rounded-xl px-3 py-2" />
                  </div>
                </div>
                <button type="submit" className="px-5 py-2.5 rounded-xl bg-[#159B75] text-white text-xs font-bold">Qaydaları Yadda Saxla</button>
              </form>
            </div>
          )}

          {/* TAB: BACKUP & RESTORE */}
          {tab === 'backup' && isSuper && (
            <div className="bg-white rounded-2xl border border-slate-200/80 p-6 space-y-5 shadow-sm max-w-2xl">
              <div>
                <h2 className="text-lg font-bold text-[#172B4D]">Məlumatların Ehtiyat Nüsxəsi və Bərpası</h2>
                <p className="text-xs text-slate-500 mt-1">Bütün şagird, sinif, fənn, KSQ/BSQ və qiymət məlumatlarını JSON formatında endirin və ya bərpa edin.</p>
              </div>
              <div className="flex flex-wrap gap-3">
                <button onClick={exportJsonBackup} className="px-4 py-2.5 rounded-xl bg-[#3478DB] text-white text-xs font-bold inline-flex items-center gap-2">
                  <Download className="w-4 h-4" /> Tam Ehtiyat Nüsxəni Endir (.json)
                </button>
                <label className="px-4 py-2.5 rounded-xl bg-[#EAF2FF] text-[#172B4D] text-xs font-bold inline-flex items-center gap-2 cursor-pointer hover:bg-blue-100">
                  <Upload className="w-4 h-4" /> JSON Nüsxədən Bərpa Et
                  <input type="file" accept=".json" onChange={handleJsonRestore} className="hidden" />
                </label>
              </div>
            </div>
          )}

          {/* POPUP MODAL: CLASS KSQ RESULTS */}
          {showResultsModal && (() => {
            const { matchingScores } = getModalResults();
            const classScores = visibleScores.filter((sc) => (sc.ksq_submissions?.class_name || sc.students?.class_name) === resClass);
            const classSubjects = Array.from(new Set(classScores.map((sc) => sc.ksq_submissions?.subject).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'az'));
            const periodOptionMap = new Map();
            classScores.forEach((sc) => {
              const subj = sc.ksq_submissions?.subject || 'Fənn';
              if (resSubject !== 'ALL' && subj !== resSubject) return;
              const pId = sc.ksq_submissions?.ksq_period_id;
              const pTitle = sc.ksq_submissions?.ksq_periods?.title || 'KSQ';
              if (!pId) return;
              const key = `${pId}:::${subj}`;
              if (!periodOptionMap.has(key)) {
                periodOptionMap.set(key, { key, pId, subj, title: pTitle, count: 0 });
              }
              periodOptionMap.get(key).count += 1;
            });
            const classPeriodOptions = Array.from(periodOptionMap.values()).sort((a, b) => {
              const sCmp = a.subj.localeCompare(b.subj, 'az');
              return sCmp !== 0 ? sCmp : a.title.localeCompare(b.title, 'az');
            });
            return (
              <div className="fixed inset-0 z-50 bg-[#172B4D]/60 backdrop-blur-sm flex items-center justify-center p-4">
                <div className="bg-white rounded-3xl max-w-4xl w-full max-h-[90vh] flex flex-col shadow-2xl border overflow-hidden">
                  <div className="no-print p-5 border-b flex items-center justify-between bg-[#F4F7FB]">
                    <div>
                      <h3 className="font-bold text-[#172B4D]">{resClass} sinfi — KSQ / BSQ Nəticələri</h3>
                      <p className="text-xs text-slate-500">Excel, Çap və WhatsApp paylaşımı</p>
                    </div>
                    <button onClick={() => setShowResultsModal(false)} className="p-2 rounded-xl hover:bg-slate-200"><X className="w-5 h-5" /></button>
                  </div>
                  <div className="no-print p-4 border-b flex flex-wrap items-center justify-between gap-3">
                    <div className="flex flex-wrap gap-2">
                      <select
                        value={resClass}
                        onChange={(e) => {
                          setResClass(e.target.value);
                          setResSubject('ALL');
                          setResKsqId('ALL');
                        }}
                        className="border rounded-xl px-3 py-1.5 text-xs bg-white font-semibold"
                      >
                        {allKnownClasses.map((c) => <option key={c} value={c}>{c} sinfi</option>)}
                      </select>
                      <select
                        value={resSubject}
                        onChange={(e) => {
                          setResSubject(e.target.value);
                          setResKsqId('ALL');
                        }}
                        className="border rounded-xl px-3 py-1.5 text-xs bg-white"
                      >
                        <option value="ALL">Bütün fənlər ({classSubjects.length})</option>
                        {classSubjects.map((sName) => <option key={sName} value={sName}>{sName}</option>)}
                      </select>
                      <select
                        value={resKsqId}
                        onChange={(e) => setResKsqId(e.target.value)}
                        className="border rounded-xl px-3 py-1.5 text-xs bg-white font-medium"
                      >
                        <option value="ALL">Bütün KSQ/BSQ ({classPeriodOptions.length})</option>
                        {classPeriodOptions.map((opt) => (
                          <option key={opt.key} value={opt.key}>
                            {opt.subj} — {opt.title} ({opt.count} şagird)
                          </option>
                        ))}
                      </select>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button onClick={exportClassResultsExcel} className="px-3 py-1.5 rounded-xl bg-[#159B75] text-white text-xs font-bold flex items-center gap-1.5"><Download className="w-3.5 h-3.5" /> Excel</button>
                      <button onClick={() => window.print()} className="px-3 py-1.5 rounded-xl border text-xs font-semibold flex items-center gap-1.5"><Printer className="w-3.5 h-3.5" /> Çap Et</button>
                      <button onClick={shareClassResultsWhatsApp} className="px-3 py-1.5 rounded-xl bg-green-600 text-white text-xs font-bold flex items-center gap-1.5"><Share2 className="w-3.5 h-3.5" /> WhatsApp</button>
                    </div>
                  </div>
                  <div className="flex-1 overflow-auto p-4 sm:p-5">
                    <table className="w-full text-left text-sm">
                      <thead>
                        <tr className="bg-[#F4F7FB] border-b text-xs text-slate-600 uppercase">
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
                            <td className={`py-2 px-3 font-medium ${blurStudents ? 'blur-sm select-none' : ''}`}>{sc.students?.full_name}</td>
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
