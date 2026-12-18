'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { supabase } from '../../lib/supabase';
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
  computeClassPriorities,
  computeDailyDirectorAlerts,
  computeUnifiedClassMatrix,
  isBsqGradeAllowed,
  mergeSubgroupSubmissions,
} from '../../lib/analytics';
import {
  LayoutDashboard, Layers, Users, BarChart3, BookOpen, Eye, Award,
  Target, FileSpreadsheet, Bell, LogOut, RefreshCw, Plus, CheckCircle2,
  Printer, Download, AlertTriangle, ArrowLeft, Shield, Check, Clock, Menu, X, CalendarDays, ClipboardList,
} from 'lucide-react';

const MENU_ITEMS = [
  { id: 'overview', label: 'Ana səhifə', icon: LayoutDashboard },
  { id: 'classes', label: 'Həvalə olunmuş siniflər', icon: Layers },
  { id: 'teachers', label: 'Müəllimlərin monitorinqi', icon: Users },
  { id: 'ksq_bsq', label: 'KSQ və BSQ analitikası', icon: BarChart3 },
  { id: 'ksq_dates', label: 'KSQ / BSQ Tarixləri', icon: CalendarDays },
  { id: 'class_submissions', label: 'Sinif üzrə Yazılmış KSQ-lər', icon: ClipboardList },
  { id: 'subjects', label: 'Fənlər üzrə nəticələr', icon: BookOpen },
  { id: 'observations', label: 'Dərs müşahidələri', icon: Eye },
  { id: 'practices', label: 'Metodik inkişaf', icon: Award },
  { id: 'plans', label: 'İnkişaf tədbirləri', icon: Target },
  { id: 'reports', label: 'Hesabatlar', icon: FileSpreadsheet },
  { id: 'notifications', label: 'Bildirişlər', icon: Bell },
];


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
  { id: 11, title: 'Resurslardan səmərəli istifadə', hint: 'Resursun mövzuya köməyi və şagirdlərin ondan istifadə etməsi' },
];

const emptyRubricItems = () => RUBRIK_CRITERIA.map((c) => ({ id: c.id, title: c.title, level: 3, note: '', direction: '' }));

export default function DeputyPage() {
  const router = useRouter();
  const [loading, setLoading] = useState(true);
  const [refreshing, setRefreshing] = useState(false);
  const [profile, setProfile] = useState(null);
  const [isViewAs, setIsViewAs] = useState(false);
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [activeTab, setActiveTab] = useState('overview');
  const tabRestoredRef = useRef(false);
  useEffect(() => {
    if (typeof window !== 'undefined') {
      const savedTab = sessionStorage.getItem('quba04_tab_deputy');
      if (savedTab) setActiveTab(savedTab);
      tabRestoredRef.current = true;
    }
  }, []);
  useEffect(() => {
    if (tabRestoredRef.current && typeof window !== 'undefined') {
      sessionStorage.setItem('quba04_tab_deputy', activeTab);
    }
  }, [activeTab]);

  const [school, setSchool] = useState(null);
  const [rules, setRules] = useState(DEFAULT_RULES);
  const [students, setStudents] = useState([]);
  const [teachers, setTeachers] = useState([]);
  const [allProfiles, setAllProfiles] = useState([]);
  const [selectedKsqOwnerId, setSelectedKsqOwnerId] = useState('ADMIN_BSQ');
  const [selectedSubClass, setSelectedSubClass] = useState('');
  const [subSubjectFilter, setSubSubjectFilter] = useState('ALL');
  const [viewSubModal, setViewSubModal] = useState(null);
  const [periods, setPeriods] = useState([]);
  const [submissions, setSubmissions] = useState([]);
  const [scores, setScores] = useState([]);
  const [plans, setPlans] = useState([]);
  const [observations, setObservations] = useState([]);
  const [practices, setPractices] = useState([]);
  const [notifications, setNotifications] = useState([]);

  // Filters
  const [selectedClass, setSelectedClass] = useState('');
  const [bsqForm, setBsqForm] = useState({ title: 'BSQ 1', ksq_date: new Date().toISOString().slice(0, 10), semester: '1', target_classes: [] });
  const [selectedSubject, setSelectedSubject] = useState('all');

  // Forms
  const [obsForm, setObsForm] = useState({
    teacher_id: '',
    class_name: '',
    subject: '',
    lesson_topic: '',
    learning_outcome: '',
    presented_criteria: '',
    observation_date: new Date().toISOString().split('T')[0],
    rating: 4,
    strengths: '',
    needs: '',
    recommendations: '',
    discussion_note: '',
    follow_up_date: '',
    rubric_items: emptyRubricItems(),
  });
  const [selectedObs, setSelectedObs] = useState(null);
  const [planForm, setPlanForm] = useState({
    title: '',
    class_name: '',
    subject: '',
    priority: 'medium',
    responsible_role: 'deputy',
    target_metric: '',
    deadline: '',
    actions_text: '',
  });
  const [practiceForm, setPracticeForm] = useState({
    title: '',
    subject: '',
    class_name: '',
    description: '',
    impact_summary: '',
  });
  const [notifForm, setNotifForm] = useState({
    recipient_id: '',
    title: '',
    body: '',
  });
  const [toast, setToast] = useState(null);

  const showToast = (msg, type = 'success') => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3500);
  };

  useEffect(() => {
    init();
  }, []);

  async function init() {
    const { data: { session } } = await supabase.auth.getSession();
    if (!session) { router.push('/'); return; }

    const { data: prof } = await supabase
      .from('profiles')
      .select('*, schools(*)')
      .eq('id', session.user.id)
      .single();

    if (!prof || prof.is_active === false) {
      await supabase.auth.signOut();
      router.push('/');
      return;
    }

    const params = typeof window !== 'undefined' ? new URLSearchParams(window.location.search) : null;
    const viewAsParam = params?.get('viewAs') === 'deputy';

    if (prof.role === 'administrator' && viewAsParam) {
      setIsViewAs(true);
    } else if (prof.role === 'deputy') {
      setIsViewAs(false);
    } else if (prof.role === 'administrator') {
      router.push('/admin');
      return;
    } else if (prof.role === 'director') {
      router.push('/director');
      return;
    } else {
      router.push('/dashboard');
      return;
    }

    setProfile(prof);
    setSchool(prof.schools);
    await fetchAll(prof);
    setLoading(false);
  }

  async function fetchAll(profObj = profile) {
    if (!profObj) return;
    setRefreshing(true);
    const sid = profObj.school_id;

    const [
      { data: rulesData },
      { data: studData },
      { data: profData },
      { data: periodData },
      { data: subData },
      { data: scoreData },
      { data: planData },
      { data: obsData },
      { data: pracData },
      { data: notifData },
    ] = await Promise.all([
      supabase.from('system_rules').select('*').eq('school_id', sid).maybeSingle(),
      supabase.from('students').select('*').order('class_name').order('full_name').range(0, 4999),
      supabase.from('profiles').select('*').eq('school_id', sid).order('full_name'),
      supabase.from('ksq_periods').select('*').eq('school_id', sid).order('ksq_date', { ascending: false }),
      supabase.from('ksq_submissions').select('*, ksq_periods(title, ksq_date, eval_type, semester)').eq('school_id', sid).order('confirmed_at', { ascending: false }),
      supabase.from('ksq_scores').select('*, students(full_name, class_name), ksq_submissions!inner(school_id, subject, class_name, teacher_id, confirmed_at, unlocked_until, ksq_period_id, ksq_periods(title, ksq_date, eval_type, semester))').eq('ksq_submissions.school_id', sid),
      supabase.from('development_plans').select('*').eq('school_id', sid).order('created_at', { ascending: false }),
      supabase.from('lesson_observations').select('*, teacher:profiles!lesson_observations_teacher_id_fkey(full_name), observer:profiles!lesson_observations_observer_id_fkey(full_name)').eq('school_id', sid).order('observation_date', { ascending: false }),
      supabase.from('successful_practices').select('*, author:profiles!successful_practices_author_id_fkey(full_name)').eq('school_id', sid).order('created_at', { ascending: false }),
      supabase.from('notifications').select('*').eq('school_id', sid).order('created_at', { ascending: false }).limit(60),
    ]);

    if (rulesData) setRules({ ...DEFAULT_RULES, ...rulesData });
    setStudents(studData || []);
    setAllProfiles(profData || []);
    setTeachers((profData || []).filter((p) => p.role === 'teacher'));
    setPeriods(periodData || []);
    const profMap = Object.fromEntries((profData || []).map((p) => [p.id, p]));
    setSubmissions((subData || []).map((s) => ({ ...s, profiles: profMap[s.teacher_id] ? { full_name: profMap[s.teacher_id].full_name } : null })));
    setScores(scoreData || []);
    setPlans(planData || []);
    setObservations(obsData || []);
    setPractices(pracData || []);
    setNotifications((notifData || []).filter((n) => !n.recipient_id || n.recipient_id === profObj.id || n.recipient_role === 'deputy' || n.sender_id === profObj.id));
    setRefreshing(false);
  }

  // Scoped classes for Deputy
  const allSchoolClasses = [...new Set(students.map((s) => s.class_name))].sort((a, b) => a.localeCompare(b, 'az', { numeric: true }));
  const assignedList = Array.isArray(profile?.assigned_classes) && profile.assigned_classes.length > 0
    ? profile.assigned_classes
    : [];
  const hasExplicitScope = assignedList.length > 0;
  const scopedClasses = hasExplicitScope
    ? allSchoolClasses.filter((c) => assignedList.includes(c))
    : allSchoolClasses;

  const scopedStudents = students.filter((s) => scopedClasses.includes(s.class_name));
  const scopedSubmissions = submissions.filter((s) => scopedClasses.includes(s.class_name));
  const scopedScores = scores.filter((sc) => scopedClasses.includes(sc.ksq_submissions?.class_name || sc.students?.class_name));
  const scopedPlans = plans.filter((p) => !p.class_name || scopedClasses.includes(p.class_name));
  const scopedObservations = observations.filter((o) => !o.class_name || scopedClasses.includes(o.class_name));

  // Teacher monitoring scoped to assigned classes
  const scopedTeachers = teachers.filter((t) => {
    if (!hasExplicitScope) return true;
    const tClasses = Array.isArray(t.classes) ? t.classes : [];
    return tClasses.some((c) => scopedClasses.includes(c));
  });

  const classPriorities = computeClassPriorities(scopedClasses, scopedStudents, scopedSubmissions, scopedScores, rules);
  const dailyAlerts = computeDailyDirectorAlerts(classPriorities, scopedSubmissions, scopedScores, scopedPlans);
  const allSubjects = [...new Set(scopedSubmissions.map((s) => s.subject).filter(Boolean))].sort();

  const gradedScores = scopedScores.filter((s) => !s.is_absent && s.score !== null && s.score !== undefined);
  const avgScore = gradedScores.length
    ? (gradedScores.reduce((a, b) => a + Number(b.score), 0) / gradedScores.length).toFixed(1)
    : '—';
  const qualityPct = gradedScores.length
    ? ((gradedScores.filter((s) => (s.grade || calculateGradeWithRules(s.score, rules)) >= 4).length / gradedScores.length) * 100).toFixed(1)
    : '—';

  const activeClass = selectedClass || scopedClasses[0] || '';
  const classMatrix = activeClass ? computeUnifiedClassMatrix(activeClass, scopedSubmissions, scopedScores) : { periodHeaders: [], rows: [] };

  // Actions
  async function handleDeputyAddBsq(e) {
    e.preventDefault();
    if (!bsqForm.title.trim() || !bsqForm.ksq_date) return;
    const { error } = await supabase.from('ksq_periods').insert({
      school_id: profile.school_id,
      title: bsqForm.title.trim(),
      ksq_date: bsqForm.ksq_date,
      eval_type: 'BSQ',
      semester: Number(bsqForm.semester || 1),
      target_classes: bsqForm.target_classes,
    });
    if (error) { showToast(error.message, 'error'); return; }
    showToast('BSQ tarixi aktiv edildi');
    setBsqForm({ title: 'BSQ 1', ksq_date: new Date().toISOString().slice(0, 10), semester: '1', target_classes: [] });
    fetchAll();
  }

  async function handleDeputyDeletePeriod(id) {
    await supabase.from('ksq_periods').delete().eq('id', id);
    showToast('BSQ tarixi silindi');
    fetchAll();
  }

  async function handleSaveObservation(e) {
    e.preventDefault();
    if (!obsForm.teacher_id || !obsForm.class_name || !obsForm.subject) {
      showToast('Müəllim, sinif və fənni seçin', 'error');
      return;
    }
    const avgLvl = obsForm.rubric_items?.length
      ? Math.round(obsForm.rubric_items.reduce((a, b) => a + Number(b.level || 3), 0) / obsForm.rubric_items.length)
      : Number(obsForm.rating) || 4;
    const { error } = await supabase.from('lesson_observations').insert({
      school_id: profile.school_id,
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
    if (error) { showToast(error.message, 'error'); return; }
    showToast('RUBRİK – MÜŞAHİDƏ FORMASI qeydə alındı');
    setObsForm({
      teacher_id: '', class_name: '', subject: '', lesson_topic: '',
      learning_outcome: '', presented_criteria: '',
      observation_date: new Date().toISOString().split('T')[0],
      rating: 4, strengths: '', needs: '', recommendations: '',
      discussion_note: '', follow_up_date: '', rubric_items: emptyRubricItems(),
    });
    fetchAll();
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
              <td><strong>Məktəb:</strong> ${escHtml(school?.name || 'Quba 4 №-li məktəb-lisey')}</td>
              <td><strong>Tarix:</strong> ${escHtml(obs.observation_date || '—')}</td>
              <td><strong>Sinif / Fənn:</strong> ${escHtml(obs.class_name || '—')} • ${escHtml(obs.subject || '—')}</td>
            </tr>
            <tr>
              <td><strong>Müəllim:</strong> ${escHtml(obs.teacher?.full_name || '—')}</td>
              <td><strong>Müşahidəçi:</strong> ${escHtml(obs.observer?.full_name || profile?.full_name || '—')}</td>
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

  async function handleSavePlan(e) {
    e.preventDefault();
    if (!planForm.title.trim()) { showToast('Tədbirin adını daxil edin', 'error'); return; }
    const { error } = await supabase.from('development_plans').insert({
      school_id: profile.school_id,
      created_by: profile.id,
      title: planForm.title.trim(),
      class_name: planForm.class_name || null,
      subject: planForm.subject || null,
      priority: planForm.priority,
      responsible_role: planForm.responsible_role,
      target_metric: planForm.target_metric,
      deadline: planForm.deadline || null,
      actions_text: planForm.actions_text,
      status: 'in_progress',
    });
    if (error) { showToast(error.message, 'error'); return; }
    showToast('İnkişaf tədbiri əlavə edildi');
    setPlanForm({ title: '', class_name: '', subject: '', priority: 'medium', responsible_role: 'deputy', target_metric: '', deadline: '', actions_text: '' });
    fetchAll();
  }

  async function handlePlanStatus(planId, status) {
    const { error } = await supabase.from('development_plans').update({ status, updated_at: new Date().toISOString() }).eq('id', planId);
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Tədbir statusu yeniləndi');
    fetchAll();
  }

  async function handleSavePractice(e) {
    e.preventDefault();
    if (!practiceForm.title.trim()) { showToast('Təcrübə başlığını yazın', 'error'); return; }
    const { error } = await supabase.from('successful_practices').insert({
      school_id: profile.school_id,
      author_id: profile.id,
      title: practiceForm.title.trim(),
      subject: practiceForm.subject || null,
      class_name: practiceForm.class_name || null,
      description: practiceForm.description,
      impact_summary: practiceForm.impact_summary,
      status: 'pending',
    });
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Metodik təcrübə təqdim edildi');
    setPracticeForm({ title: '', subject: '', class_name: '', description: '', impact_summary: '' });
    fetchAll();
  }

  async function handleSendNotification(e) {
    e.preventDefault();
    if (!notifForm.title.trim() || !notifForm.body.trim()) {
      showToast('Başlıq və mətn daxil edin', 'error');
      return;
    }
    const { error } = await supabase.from('notifications').insert({
      school_id: profile.school_id,
      sender_id: profile.id,
      recipient_id: notifForm.recipient_id || null,
      recipient_role: notifForm.recipient_id ? 'teacher' : 'all',
      title: notifForm.title.trim(),
      body: notifForm.body.trim(),
    });
    if (error) { showToast(error.message, 'error'); return; }
    showToast('Bildiriş göndərildi');
    setNotifForm({ recipient_id: '', title: '', body: '' });
    fetchAll();
  }

  function exportDeputyExcel() {
    const wb = XLSX.utils.book_new();
    const clsRows = classPriorities.map((c) => ({
      'Sinif': c.className,
      'Şagird sayı': c.studentCount,
      'Qiymətləndirilmiş': c.totalGraded,
      'Orta bal': c.avg ?? '—',
      'Zəif nəticə % (2)': c.lowShare,
      'Status': c.label,
      'Səbəblər': c.reasons.join(' | '),
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(clsRows), 'Sinif Prioritetləri');

    const obsRows = scopedObservations.map((o) => ({
      'Tarix': o.observation_date,
      'Müəllim': o.teacher?.full_name || '—',
      'Sinif': o.class_name,
      'Fənn': o.subject,
      'Mövzu': o.lesson_topic || '—',
      'Qiymət (1-5)': o.rating,
      'Güclü tərəflər': o.strengths || '',
      'Tövsiyələr': o.recommendations || '',
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(obsRows), 'Dərs Müşahidələri');

    XLSX.writeFile(wb, `Muavin_Hesabat_${new Date().toISOString().slice(0, 10)}.xlsx`);
    showToast('Excel hesabatı endirildi');
  }

  if (loading) {
    return (
      <div className="min-h-screen bg-[#F4F7FB] flex items-center justify-center">
        <div className="text-center space-y-3">
          <div className="w-10 h-10 border-4 border-[#3478DB] border-t-transparent rounded-full animate-spin mx-auto" />
          <p className="text-sm font-medium text-[#172B4D]">Direktor Müavini kabineti yüklənir...</p>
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
            <span>İdarəetmə Baxışı Aktivdir: Hazırda <strong>Direktor Müavini Kabineti</strong>nə Rəhbər səlahiyyəti ilə baxırsınız.</span>
          </div>
          <button
            onClick={() => router.push('/admin')}
            className="inline-flex items-center gap-1.5 bg-white/15 hover:bg-white/25 px-3 py-1 rounded-lg transition"
          >
            <ArrowLeft className="w-3.5 h-3.5" /> Rəhbər Panelinə Qayıt
          </button>
        </div>
      )}

      {toast && (
        <div className={`fixed top-5 right-5 z-50 px-4 py-3 rounded-xl shadow-lg text-sm font-medium text-white ${toast.type === 'error' ? 'bg-red-600' : 'bg-[#159B75]'}`}>
          {toast.msg}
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
                <span className="font-bold text-sm sm:text-base tracking-tight truncate">Direktor Müavini Paneli</span>
                <span className="hidden sm:inline-block text-[10px] font-semibold px-2 py-0.5 rounded-full bg-[#3478DB]/30 text-[#EAF2FF] border border-[#3478DB]/40">QUBA-04</span>
              </div>
              <p className="text-[11px] text-[#EAF2FF]/70 truncate">{profile?.full_name} • {school?.name || 'Quba 4 №-li məktəb-lisey'}</p>
            </div>
          </div>
          <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
            <button onClick={() => fetchAll()} disabled={refreshing} className="inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-xs font-semibold transition">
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
            <div className="text-xs font-semibold uppercase tracking-wider text-[#3478DB]">Direktor Müavini</div>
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
            <div className="pt-3 mt-3 border-t border-slate-100">
              <button
                onClick={() => { router.push('/dashboard?viewAs=teacher'); setSidebarOpen(false); }}
                className="w-full flex items-center gap-2.5 px-3 py-2.5 rounded-xl text-xs font-bold bg-[#159B75] text-white hover:bg-[#128665] shadow-sm transition"
              >
                <BookOpen className="w-4 h-4 shrink-0" />
                <span className="truncate">Öz Siniflərim & KSQ</span>
              </button>
            </div>
          </nav>

          <div className="p-3 border-t border-slate-100 space-y-2">
            <button
              onClick={() => fetchAll()}
              disabled={refreshing}
              className="w-full flex items-center justify-center gap-2 px-3 py-2 rounded-xl text-xs font-semibold bg-[#EAF2FF] text-[#3478DB] hover:bg-blue-100 transition"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${refreshing ? 'animate-spin' : ''}`} /> Yenilə
            </button>
            <button
              onClick={async () => { await supabase.auth.signOut(); router.push('/'); }}
              className="w-full flex items-center justify-center gap-2 px-3 py-2 rounded-xl text-xs font-semibold bg-slate-100 text-slate-700 hover:bg-red-50 hover:text-red-600 transition"
            >
              <LogOut className="w-3.5 h-3.5" /> Çıxış
            </button>
          </div>
        </aside>

        {/* Main Content */}
        <main className="flex-1 p-4 sm:p-6 overflow-x-hidden space-y-6">
          {/* Header */}
          <div className="flex flex-wrap items-center justify-between gap-3 bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
            <div>
              <h1 className="text-xl font-bold text-[#172B4D]">{MENU_ITEMS.find((m) => m.id === activeTab)?.label}</h1>
              <p className="text-xs text-slate-500 mt-0.5">
                {hasExplicitScope
                  ? `Həvalə olunmuş siniflər: ${scopedClasses.join(', ')}`
                  : 'Bütün məktəb sinifləri (xüsusi sinif məhdudiyyəti təyin edilməyib)'}
              </p>
            </div>
            <div className="flex items-center gap-2 print:hidden">
              <button onClick={exportDeputyExcel} className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#159B75] text-white hover:opacity-90 transition">
                <Download className="w-3.5 h-3.5" /> Excel İxrac
              </button>
              <button onClick={() => printCleanHtml(buildDocumentTableHtml({
      title: 'Müavin Hesabatı — Sinif Prioritetləri',
      subtitle: school?.name || 'Quba 4 №-li məktəb-lisey',
      schoolName: school?.name,
      headers: ['Sinif', 'Şagird', 'Orta Bal', 'Keyfiyyət %', 'Müvəffəqiyyət %', 'Status'],
      rows: classPriorities.map((c) => [c.className, c.studentCount, c.avg ?? '—', `${c.quality ?? 0}%`, `${c.quantity ?? 0}%`, c.statusLabel || c.status]),
    }))} className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#172B4D] text-white hover:opacity-90 transition">
                <Printer className="w-3.5 h-3.5" /> Çap / PDF
              </button>
            </div>
          </div>

          {/* 1. OVERVIEW */}
          {activeTab === 'overview' && (
            <div className="space-y-6">
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-medium">Siniflər / Şagirdlər</div>
                  <div className="text-2xl font-bold text-[#172B4D] mt-1">{scopedClasses.length} / {scopedStudents.length}</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-medium">Orta Bal / Keyfiyyət %</div>
                  <div className="text-2xl font-bold text-[#3478DB] mt-1">{avgScore} / {qualityPct}%</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-medium">Dərs Müşahidələri</div>
                  <div className="text-2xl font-bold text-[#159B75] mt-1">{scopedObservations.length}</div>
                </div>
                <div className="bg-white p-4 rounded-2xl border border-slate-200">
                  <div className="text-xs text-slate-500 font-medium">Aktiv İnkişaf Tədbiri</div>
                  <div className="text-2xl font-bold text-amber-600 mt-1">{scopedPlans.filter((p) => p.status !== 'completed').length}</div>
                </div>
              </div>

              {/* Alerts */}
              <div className="bg-white p-5 rounded-2xl border border-slate-200">
                <h2 className="text-sm font-bold text-[#172B4D] mb-3 flex items-center gap-2">
                  <AlertTriangle className="w-4 h-4 text-amber-500" /> Günün Monitorinq Siqnalları
                </h2>
                {dailyAlerts.length === 0 ? (
                  <p className="text-xs text-slate-500">Hazırda kritik monitorinq siqnalı yoxdur.</p>
                ) : (
                  <div className="space-y-2">
                    {dailyAlerts.map((al, i) => (
                      <div key={al.id || i} className={`p-3 rounded-xl border text-xs flex items-start gap-2.5 ${
                        al.severity === 'urgent' ? 'bg-red-50 border-red-200 text-red-800'
                          : al.severity === 'warning' ? 'bg-amber-50 border-amber-200 text-amber-800'
                          : al.severity === 'success' ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                          : 'bg-[#EAF2FF] border-blue-200 text-[#172B4D]'
                      }`}>
                        <span>{al.text}</span>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>
          )}

          {/* 2. ASSIGNED CLASSES */}
          {activeTab === 'classes' && (
            <div className="grid md:grid-cols-2 lg:grid-cols-3 gap-4">
              {classPriorities.map((c) => (
                <div key={c.className} className="bg-white p-5 rounded-2xl border border-slate-200 space-y-3">
                  <div className="flex items-center justify-between">
                    <span className="text-lg font-bold text-[#172B4D]">{c.className}</span>
                    <span className={`text-[11px] font-bold px-2.5 py-1 rounded-full border ${c.badgeClass}`}>{c.label}</span>
                  </div>
                  <div className="grid grid-cols-3 gap-2 text-center bg-[#F4F7FB] p-2.5 rounded-xl text-xs">
                    <div><div className="text-slate-500">Şagird</div><div className="font-bold">{c.studentCount}</div></div>
                    <div><div className="text-slate-500">Orta bal</div><div className="font-bold text-[#3478DB]">{c.avg ?? '—'}</div></div>
                    <div><div className="text-slate-500">Zəif %</div><div className="font-bold text-red-600">{c.lowShare}%</div></div>
                  </div>
                  <ul className="text-xs text-slate-600 space-y-1 list-disc list-inside">
                    {c.reasons.map((r, idx) => <li key={idx}>{r}</li>)}
                  </ul>
                </div>
              ))}
            </div>
          )}

          {/* 3. TEACHERS MONITORING */}
          {activeTab === 'teachers' && (
            <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto">
              <table className="w-full text-xs text-left">
                <thead className="bg-[#F4F7FB] text-slate-600 font-semibold border-b border-slate-200">
                  <tr>
                    <th className="p-3.5">Müəllim</th>
                    <th className="p-3.5">Fənn(lər)</th>
                    <th className="p-3.5">Siniflər</th>
                    <th className="p-3.5">Təqdim edilən KSQ/BSQ</th>
                    <th className="p-3.5">Orta bal</th>
                    <th className="p-3.5">Dərs müşahidəsi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {scopedTeachers.map((t) => {
                    const tSubs = scopedSubmissions.filter((s) => s.teacher_id === t.id);
                    const tScores = gradedScores.filter((sc) => sc.ksq_submissions?.teacher_id === t.id);
                    const tAvg = tScores.length ? (tScores.reduce((a, b) => a + Number(b.score), 0) / tScores.length).toFixed(1) : '—';
                    const tObs = scopedObservations.filter((o) => o.teacher_id === t.id).length;
                    const subjs = Array.isArray(t.subjects) && t.subjects.length ? t.subjects.join(', ') : (t.subject || '—');
                    return (
                      <tr key={t.id} className="hover:bg-slate-50">
                        <td className="p-3.5 font-semibold">{t.full_name}</td>
                        <td className="p-3.5">{subjs}</td>
                        <td className="p-3.5">{Array.isArray(t.classes) ? t.classes.join(', ') : '—'}</td>
                        <td className="p-3.5">{tSubs.length}</td>
                        <td className="p-3.5 font-bold text-[#3478DB]">{tAvg}</td>
                        <td className="p-3.5">{tObs}</td>
                      </tr>
                    );
                  })}
                  {scopedTeachers.length === 0 && (
                    <tr><td colSpan={6} className="p-6 text-center text-slate-400">Müəllim tapılmadı.</td></tr>
                  )}
                </tbody>
              </table>
            </div>
          )}

          {/* 4. KSQ / BSQ MATRIX */}
          {activeTab === 'ksq_bsq' && (
            <div className="space-y-4">
              {/* BSQ Tarixlərini Aç (Müavin / Rəhbərlik) */}
              <div className="bg-white p-4 sm:p-5 rounded-2xl border border-slate-200 space-y-3">
                <div>
                  <h3 className="text-sm font-bold text-[#172B4D]">BSQ Tarixlərini Aç və Sinifləri Təyin Et</h3>
                  <p className="text-xs text-slate-500">Seçdiyiniz siniflərin müəllimləri yalnız həmin siniflər üzrə açılmış BSQ-ni görəcək.</p>
                </div>
                <form onSubmit={handleDeputyAddBsq} className="space-y-3 bg-[#EAF2FF]/50 p-3.5 rounded-xl border border-[#3478DB]/20">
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
                      {scopedClasses.filter((c) => isBsqGradeAllowed(c)).map((c) => {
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
                        <button type="button" onClick={() => handleDeputyDeletePeriod(p.id)} className="text-rose-600 font-bold hover:underline">Sil</button>
                      </div>
                    ))}
                  </div>
                )}
              </div>
              <div className="bg-white p-4 rounded-2xl border border-slate-200 flex items-center gap-3">
                <label className="text-xs font-semibold">Sinif seçin:</label>
                <select
                  value={activeClass}
                  onChange={(e) => setSelectedClass(e.target.value)}
                  className="px-3 py-2 rounded-xl border border-slate-200 text-xs font-medium"
                >
                  {scopedClasses.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
                <span className="text-xs text-slate-500 ml-auto">Qeyd: Müəllimlərin təsdiqlədiyi ballar yalnız oxuma rejimindədir.</span>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto">
                <table className="w-full text-xs text-left">
                  <thead className="bg-[#F4F7FB] text-slate-600 font-semibold border-b border-slate-200">
                    <tr>
                      <th className="p-3">Fənn</th>
                      <th className="p-3">Müəllim</th>
                      {(classMatrix.periodHeaders || []).map((ph) => <th key={ph} className="p-3">{ph}</th>)}
                      <th className="p-3">Orta bal</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {(classMatrix.rows || []).map((r, idx) => (
                      <tr key={idx} className="hover:bg-slate-50">
                        <td className="p-3 font-semibold">{r.subject}</td>
                        <td className="p-3 text-slate-600">{r.teacher}</td>
                        {(classMatrix.periodHeaders || []).map((ph) => {
                          const cell = r.periods?.[ph];
                          return (
                            <td key={ph} className="p-3">
                              {cell ? (
                                <span className={`px-2 py-0.5 rounded-md font-semibold ${cell.confirmed ? 'bg-emerald-50 text-[#159B75]' : 'bg-amber-50 text-amber-700'}`}>
                                  {cell.avg ?? '—'}
                                </span>
                              ) : '—'}
                            </td>
                          );
                        })}
                        <td className="p-3 font-bold text-[#3478DB]">{r.allAvg ?? '—'}</td>
                      </tr>
                    ))}
                    {(classMatrix.rows || []).length === 0 && (
                      <tr><td colSpan={(classMatrix.periodHeaders?.length || 0) + 3} className="p-6 text-center text-slate-400">Bu sinif üzrə KSQ/BSQ məlumatı yoxdur.</td></tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* 4B. KSQ / BSQ TARİXLƏRİ */}
          {activeTab === 'ksq_dates' && (() => {
            const scopedPeriods = periods.filter((k) => {
              if (!hasExplicitScope) return true;
              if (k.class_name && scopedClasses.includes(k.class_name)) return true;
              if (Array.isArray(k.target_classes) && k.target_classes.some((c) => scopedClasses.includes(c))) return true;
              if (!k.class_name && (!Array.isArray(k.target_classes) || k.target_classes.length === 0)) return true;
              return false;
            });
            const periodOwnerMap = {};
            const roleLabel = (r) => (r === 'administrator' ? 'Admin' : r === 'director' ? 'Direktor' : r === 'deputy' ? 'Müavin' : 'Müəllim');
            scopedPeriods.forEach((k) => {
              let resolvedTeacherId = k.teacher_id || null;
              if (!resolvedTeacherId) {
                const subMatch = submissions.find((s) => s.ksq_period_id === k.id && s.teacher_id);
                if (subMatch) resolvedTeacherId = subMatch.teacher_id;
              }
              const tProf = resolvedTeacherId ? allProfiles.find((p) => p.id === resolvedTeacherId) : null;
              const cProf = k.created_by ? allProfiles.find((p) => p.id === k.created_by) : null;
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
              <div className="bg-white rounded-2xl border border-slate-200 p-5 space-y-4">
                <div>
                  <h2 className="text-base font-bold text-[#172B4D]">Mövcud KSQ və BSQ Tarixləri ({scopedPeriods.length})</h2>
                  <p className="text-xs text-slate-500 mt-0.5">Soldan müəllim və ya Rəhbərlik (BSQ) seçin; sağda fənlər üzrə tarix cədvəli açılacaq.</p>
                </div>
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                  <div className="lg:col-span-4 border border-slate-200 rounded-2xl p-3 bg-[#F4F7FB]/50">
                    <div className="text-[11px] font-bold text-slate-400 uppercase px-2 pb-2">Müəllimlər ({ownerList.length})</div>
                    <div className="space-y-1.5 max-h-[460px] overflow-y-auto pr-1">
                      {ownerList.map((o) => {
                        const isSel = activeOwner?.id === o.id;
                        return (
                          <button
                            key={o.id}
                            type="button"
                            onClick={() => setSelectedKsqOwnerId(o.id)}
                            className={`w-full flex items-center justify-between gap-2 px-3 py-2.5 rounded-xl text-left text-xs font-semibold transition ${
                              isSel ? 'bg-[#3478DB] text-white shadow-sm' : 'bg-white text-[#172B4D] border border-slate-200 hover:bg-[#EAF2FF]'
                            }`}
                          >
                            <span className="truncate">{o.name}</span>
                            <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold shrink-0 ${isSel ? 'bg-white/20 text-white' : 'bg-slate-100 text-slate-700'}`}>{o.items.length}</span>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                  <div className="lg:col-span-8 space-y-4">
                    {subjGroups.length ? subjGroups.map((g) => (
                      <div key={g.subject} className="border border-slate-200 rounded-2xl overflow-hidden">
                        <div className="px-4 py-3 bg-[#F4F7FB] border-b border-slate-100 flex items-center justify-between">
                          <span className="font-bold text-sm text-[#172B4D]">{g.subject}</span>
                          <span className="px-2.5 py-0.5 rounded-full bg-blue-50 text-[#3478DB] border border-blue-200 text-[11px] font-bold">{g.items.length} tarix</span>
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
                                    <span className={`inline-block px-2 py-0.5 rounded text-[10px] font-bold mr-2 ${(k.eval_type || 'KSQ') === 'BSQ' ? 'bg-amber-100 text-amber-800' : 'bg-blue-50 text-[#3478DB]'}`}>{k.eval_type || 'KSQ'}</span>
                                    <span className="font-bold text-[#172B4D]">{k.title}</span>
                                  </td>
                                  <td className="py-2.5 px-4 font-bold text-[#3478DB]">{clsLabel}</td>
                                  <td className="py-2.5 px-4 text-slate-700 font-medium">{k._resolvedOwnerName || activeOwner?.name || '—'}</td>
                                  <td className="py-2.5 px-4 font-mono text-slate-600">{k.ksq_date}</td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    )) : <div className="border border-slate-200 rounded-2xl p-10 text-center text-xs text-slate-400">Bu seçim üzrə KSQ və ya BSQ tarixi yoxdur.</div>}
                  </div>
                </div>
              </div>
            );
          })()}

          {/* 4C. SİNİF ÜZRƏ YAZILMIŞ KSQ-LƏR */}
          {activeTab === 'class_submissions' && (() => {
            const availSubjList = [...new Set(scopedSubmissions.map((s) => s.subject).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'az'));
            const filteredSubs = scopedSubmissions.filter((s) => subSubjectFilter === 'ALL' || s.subject === subSubjectFilter);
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
                mergedItems: mergeSubgroupSubmissions(sg.items, scopedScores),
              }))
              .sort((a, b) => a.subject.localeCompare(b.subject, 'az'));

            return (
              <div className="space-y-4">
                <div className="bg-white rounded-2xl border border-slate-200 p-5 flex flex-wrap items-center justify-between gap-3">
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
                  <div className="lg:col-span-3 bg-white rounded-2xl border border-slate-200 p-3">
                    <div className="text-[11px] font-bold text-slate-400 uppercase px-2 pb-2">Siniflər ({classGroups.length})</div>
                    <div className="space-y-1.5 max-h-[480px] overflow-y-auto pr-1">
                      {classGroups.length ? classGroups.map((g) => {
                        const isSel = activeClsGroup?.className === g.className;
                        return (
                          <button
                            key={g.className}
                            type="button"
                            onClick={() => setSelectedSubClass(g.className)}
                            className={`w-full flex items-center justify-between gap-2 px-3 py-2.5 rounded-xl text-left text-xs font-semibold transition ${
                              isSel ? 'bg-[#3478DB] text-white shadow-sm' : 'bg-[#F4F7FB] text-[#172B4D] hover:bg-[#EAF2FF]'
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
                      <div key={sg.subject} className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
                        <div className="px-4 py-3 bg-[#F4F7FB] border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2">
                            <span className="px-2 py-0.5 rounded-lg bg-[#3478DB] text-white text-[11px] font-bold">{activeClsGroup.className}</span>
                            <span className="font-bold text-sm text-[#172B4D]">{sg.subject}</span>
                            <span className="text-xs text-slate-500">• {sg.teacherName}</span>
                          </div>
                          <span className="px-2.5 py-0.5 rounded-full bg-blue-50 text-[#3478DB] border border-blue-200 text-[11px] font-bold">{sg.mergedItems.length} summativ</span>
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
                                      <span className={`inline-block px-2 py-0.5 rounded text-[10px] font-bold mr-2 ${evalType === 'BSQ' ? 'bg-amber-100 text-amber-800' : 'bg-blue-50 text-[#3478DB]'}`}>{evalType}</span>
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
                                    <td className="py-2.5 px-3 text-center font-bold text-[#3478DB]">{avg}</td>
                                    <td className="py-2.5 px-3 text-center">
                                      {isSubLocked
                                        ? <span className="px-2.5 py-0.5 rounded-full bg-rose-100 text-rose-700 text-[10px] font-bold">Kilidli</span>
                                        : <span className="px-2.5 py-0.5 rounded-full bg-emerald-100 text-[#159B75] text-[10px] font-bold">Açıq</span>}
                                    </td>
                                    <td className="py-2.5 px-4 text-right">
                                      <button
                                        type="button"
                                        onClick={() => setViewSubModal({ sub, subScores })}
                                        className="px-3 py-1 rounded-lg bg-blue-50 hover:bg-blue-100 text-[#3478DB] text-[11px] font-bold border border-blue-200 transition"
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
                    )) : <div className="bg-white rounded-2xl border border-slate-200 p-10 text-center text-xs text-slate-400">Bu sinif üzrə yazılmış KSQ/BSQ tapılmadı.</div>}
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

          {/* 5. SUBJECT ANALYTICS */}
          {activeTab === 'subjects' && (
            <div className="bg-white rounded-2xl border border-slate-200 overflow-x-auto">
              <table className="w-full text-xs text-left">
                <thead className="bg-[#F4F7FB] text-slate-600 font-semibold border-b border-slate-200">
                  <tr>
                    <th className="p-3.5">Fənn</th>
                    <th className="p-3.5">Qiymətləndirmə sayı</th>
                    <th className="p-3.5">Orta bal</th>
                    <th className="p-3.5">Keyfiyyət % (4-5)</th>
                    <th className="p-3.5">Kəmiyyət % (3-5)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {allSubjects.map((sub) => {
                    const subScores = gradedScores.filter((s) => s.ksq_submissions?.subject === sub);
                    const avg = subScores.length ? (subScores.reduce((a, b) => a + Number(b.score), 0) / subScores.length).toFixed(1) : '—';
                    const qual = subScores.length ? ((subScores.filter((s) => (s.grade || calculateGradeWithRules(s.score, rules)) >= 4).length / subScores.length) * 100).toFixed(1) : '—';
                    const quant = subScores.length ? ((subScores.filter((s) => (s.grade || calculateGradeWithRules(s.score, rules)) >= 3).length / subScores.length) * 100).toFixed(1) : '—';
                    return (
                      <tr key={sub} className="hover:bg-slate-50">
                        <td className="p-3.5 font-semibold">{sub}</td>
                        <td className="p-3.5">{subScores.length}</td>
                        <td className="p-3.5 font-bold text-[#3478DB]">{avg}</td>
                        <td className="p-3.5 text-[#159B75] font-semibold">{qual}%</td>
                        <td className="p-3.5">{quant}%</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}

          {/* 6. LESSON OBSERVATIONS (DƏRSİM AI / ARTİ 11-MEYARLI RUBRİK – MÜŞAHİDƏ FORMASI) */}
          {activeTab === 'observations' && (
            <div className="space-y-6">
              <form onSubmit={handleSaveObservation} className="bg-white p-6 rounded-2xl border border-slate-200 space-y-5 shadow-sm">
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-4">
                  <div>
                    <span className="text-[11px] font-bold uppercase tracking-wider text-[#3478DB]">Dərs müşahidəsi və inkişaf istiqamətləri üzrə</span>
                    <h2 className="text-lg font-extrabold text-[#172B4D]">RUBRİK – MÜŞAHİDƏ FORMASI (11 Meyar)</h2>
                  </div>
                  <span className="px-3 py-1 rounded-full bg-[#EAF2FF] text-[#3478DB] text-xs font-bold">Meyar əsaslı müşahidə</span>
                </div>

                {/* Form Header Fields */}
                <div className="grid md:grid-cols-4 gap-3">
                  <div>
                    <label className="block text-xs font-semibold mb-1">Müəllimin adı</label>
                    <select value={obsForm.teacher_id} onChange={(e) => setObsForm({ ...obsForm, teacher_id: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs">
                      <option value="">Müəllim seçin...</option>
                      {teachers.map((t) => <option key={t.id} value={t.id}>{t.full_name}</option>)}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-semibold mb-1">Sinif</label>
                    <select value={obsForm.class_name} onChange={(e) => setObsForm({ ...obsForm, class_name: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs">
                      <option value="">Sinif...</option>
                      {scopedClasses.map((c) => <option key={c} value={c}>{c}</option>)}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-semibold mb-1">Fənn</label>
                    <input type="text" placeholder="məs: Riyaziyyat" value={obsForm.subject} onChange={(e) => setObsForm({ ...obsForm, subject: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold mb-1">Tarix</label>
                    <input type="date" value={obsForm.observation_date} onChange={(e) => setObsForm({ ...obsForm, observation_date: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  </div>
                </div>

                <div className="grid md:grid-cols-3 gap-3">
                  <input type="text" placeholder="Dərsin mövzusu" value={obsForm.lesson_topic} onChange={(e) => setObsForm({ ...obsForm, lesson_topic: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  <input type="text" placeholder="Təlim nəticəsi" value={obsForm.learning_outcome} onChange={(e) => setObsForm({ ...obsForm, learning_outcome: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  <input type="text" placeholder="Şagirdlərə təqdim edilən meyarlar" value={obsForm.presented_criteria} onChange={(e) => setObsForm({ ...obsForm, presented_criteria: e.target.value })} className="px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                </div>

                {/* 11 Criteria Table */}
                <div className="overflow-x-auto border border-slate-200 rounded-2xl">
                  <table className="w-full text-xs text-left">
                    <thead className="bg-[#F4F7FB] text-slate-700 font-bold border-b border-slate-200">
                      <tr>
                        <th className="p-3 w-64">№ / Meyar</th>
                        <th className="p-3 w-36 text-center">Seçim (1–4)</th>
                        <th className="p-3">Müşahidə qeydi / Konkret nümunə</th>
                        <th className="p-3">Güclü tərəf / İnkişaf istiqaməti</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {obsForm.rubric_items.map((item, idx) => {
                        const meta = RUBRIK_CRITERIA[idx];
                        return (
                          <tr key={item.id} className="align-top hover:bg-slate-50/60">
                            <td className="p-3">
                              <div className="font-bold text-[#172B4D]">{item.id}. {item.title}</div>
                              <div className="text-[11px] text-slate-400 mt-0.5">{meta?.hint}</div>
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
                                    className={`w-7 h-7 rounded-lg font-bold text-xs transition ${
                                      item.level === lv ? 'bg-[#3478DB] text-white shadow-sm' : 'bg-slate-100 text-slate-600 hover:bg-[#EAF2FF]'
                                    }`}
                                  >
                                    {lv}
                                  </button>
                                ))}
                              </div>
                            </td>
                            <td className="p-3">
                              <textarea
                                rows={2}
                                placeholder="Konkret müşahidə faktı..."
                                value={item.note}
                                onChange={(e) => {
                                  const next = [...obsForm.rubric_items];
                                  next[idx] = { ...next[idx], note: e.target.value };
                                  setObsForm({ ...obsForm, rubric_items: next });
                                }}
                                className="w-full px-2.5 py-1.5 rounded-lg border border-slate-200 text-xs"
                              />
                            </td>
                            <td className="p-3">
                              <textarea
                                rows={2}
                                placeholder="İnkişaf etdirilməlidir / güclü tərəf..."
                                value={item.direction}
                                onChange={(e) => {
                                  const next = [...obsForm.rubric_items];
                                  next[idx] = { ...next[idx], direction: e.target.value };
                                  setObsForm({ ...obsForm, rubric_items: next });
                                }}
                                className="w-full px-2.5 py-1.5 rounded-lg border border-slate-200 text-xs"
                              />
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>

                {/* Yekun Rəy */}
                <div className="grid md:grid-cols-2 gap-3">
                  <textarea rows={2} placeholder="Ümumi güclü tərəflər" value={obsForm.strengths} onChange={(e) => setObsForm({ ...obsForm, strengths: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  <textarea rows={2} placeholder="İnkişaf etdirilməsi tövsiyə olunan istiqamətlər" value={obsForm.needs} onChange={(e) => setObsForm({ ...obsForm, needs: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  <textarea rows={2} placeholder="Növbəti müşahidə üçün əsas diqqət nöqtəsi" value={obsForm.recommendations} onChange={(e) => setObsForm({ ...obsForm, recommendations: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  <div className="space-y-2">
                    <textarea rows={1} placeholder="Müəllimlə nəticələrin müzakirəsinə dair qeyd" value={obsForm.discussion_note} onChange={(e) => setObsForm({ ...obsForm, discussion_note: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                    <div className="flex items-center gap-2">
                      <label className="text-xs font-semibold text-slate-500 shrink-0">Növbəti müşahidə:</label>
                      <input type="date" value={obsForm.follow_up_date} onChange={(e) => setObsForm({ ...obsForm, follow_up_date: e.target.value })} className="flex-1 px-3 py-1.5 rounded-xl border border-slate-200 text-xs" />
                    </div>
                  </div>
                </div>

                <div className="flex justify-end">
                  <button type="submit" className="px-6 py-2.5 rounded-xl bg-[#159B75] text-white text-xs font-bold hover:opacity-90 transition">
                    RUBRİK – MÜŞAHİDƏ FORMASINI Yadda Saxla
                  </button>
                </div>
              </form>

              {/* Saved Observations List */}
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <h3 className="text-sm font-bold text-[#172B4D]">Qeydə Alınmış Dərs Müşahidələri ({scopedObservations.length})</h3>
                  {scopedObservations.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5 text-xs">
                      <button type="button" onClick={() => printCleanHtml(buildObservationsSummaryHtml(scopedObservations, school?.name))} className="px-2.5 py-1.5 rounded-lg bg-[#172B4D] text-white font-semibold inline-flex items-center gap-1">
                        <Printer className="w-3.5 h-3.5" /> Hamısını Çap et
                      </button>
                      <button type="button" onClick={() => downloadWordHtml(buildObservationsSummaryHtml(scopedObservations, school?.name), 'Ders_Musahideleri_Muavin.doc')} className="px-2.5 py-1.5 rounded-lg bg-[#159B75] text-white font-semibold">
                        Word
                      </button>
                      <button type="button" onClick={() => downloadPdfFromHtml(buildObservationsSummaryHtml(scopedObservations, school?.name), 'Ders_Musahideleri_Muavin.pdf', true)} className="px-2.5 py-1.5 rounded-lg bg-rose-600 text-white font-semibold">
                        PDF
                      </button>
                    </div>
                  )}
                </div>
                {scopedObservations.map((o) => {
                  const cs = o.criteria_scores || {};
                  const critCount = Array.isArray(cs.criteria) ? cs.criteria.length : 0;
                  return (
                    <div key={o.id} className="bg-white p-4 rounded-2xl border border-slate-200 space-y-2">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div>
                          <div className="font-bold text-sm">{o.teacher?.full_name || 'Müəllim'} — {o.class_name} ({o.subject})</div>
                          <div className="text-xs text-slate-500">{o.observation_date} {o.lesson_topic ? `• Mövzu: ${o.lesson_topic}` : ''} {critCount ? `• ${critCount} meyar` : ''}</div>
                        </div>
                        <div className="flex items-center gap-2">
                          <button onClick={() => setSelectedObs(selectedObs?.id === o.id ? null : o)} className="px-3 py-1.5 rounded-lg bg-[#EAF2FF] text-[#3478DB] text-xs font-semibold">
                            {selectedObs?.id === o.id ? 'Bağla' : 'Rubrikə Bax'}
                          </button>
                          <button onClick={() => printObservationLandscape(o)} className="px-3 py-1.5 rounded-lg bg-[#172B4D] text-white text-xs font-semibold inline-flex items-center gap-1">
                            <Printer className="w-3 h-3" /> Çap et
                          </button>
                          <button onClick={() => exportObservationWord(o)} className="px-3 py-1.5 rounded-lg bg-[#159B75] text-white text-xs font-semibold">
                            Word
                          </button>
                          <button onClick={() => exportObservationPdf(o)} className="px-3 py-1.5 rounded-lg bg-rose-600 text-white text-xs font-semibold">
                            PDF
                          </button>
                        </div>
                      </div>
                      {selectedObs?.id === o.id && (
                        <div className="pt-3 border-t border-slate-100 space-y-2 text-xs">
                          {cs.learning_outcome && <div><strong>Təlim nəticəsi:</strong> {cs.learning_outcome}</div>}
                          {Array.isArray(cs.criteria) && (
                            <div className="grid md:grid-cols-2 gap-2">
                              {cs.criteria.map((c) => (
                                <div key={c.id} className="p-2.5 rounded-xl bg-[#F4F7FB] border border-slate-200">
                                  <div className="font-bold text-[#172B4D]">{c.id}. {c.title} — <span className="text-[#3478DB]">Seçim: {c.level}</span></div>
                                  {c.note && <div className="text-slate-600 mt-0.5">{c.note}</div>}
                                  {c.direction && <div className="text-emerald-700 mt-0.5">{c.direction}</div>}
                                </div>
                              ))}
                            </div>
                          )}
                          {o.strengths && <div className="text-emerald-700"><strong>Ümumi güclü tərəflər:</strong> {o.strengths}</div>}
                          {o.needs && <div className="text-amber-700"><strong>İnkişaf istiqamətləri:</strong> {o.needs}</div>}
                          {o.recommendations && <div className="text-slate-700"><strong>Növbəti diqqət nöqtəsi:</strong> {o.recommendations}</div>}
                        </div>
                      )}
                    </div>
                  );
                })}
                {scopedObservations.length === 0 && (
                  <div className="bg-white p-8 rounded-2xl border border-slate-200 text-center text-xs text-slate-400">Hələ dərs müşahidəsi qeydə alınmayıb.</div>
                )}
              </div>
            </div>
          )}

          {/* 7. METHODOLOGICAL DEVELOPMENT / PRACTICES */}
          {activeTab === 'practices' && (
            <div className="grid lg:grid-cols-3 gap-6">
              <form onSubmit={handleSavePractice} className="bg-white p-5 rounded-2xl border border-slate-200 space-y-3 h-fit">
                <h2 className="text-sm font-bold text-[#172B4D]">Metodik Təcrübə Təqdim Et</h2>
                <input type="text" placeholder="Başlıq" value={practiceForm.title} onChange={(e) => setPracticeForm({ ...practiceForm, title: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <div className="grid grid-cols-2 gap-2">
                  <input type="text" placeholder="Fənn" value={practiceForm.subject} onChange={(e) => setPracticeForm({ ...practiceForm, subject: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                  <input type="text" placeholder="Sinif" value={practiceForm.class_name} onChange={(e) => setPracticeForm({ ...practiceForm, class_name: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                </div>
                <textarea rows={3} placeholder="Metodik yanaşmanın təsviri" value={practiceForm.description} onChange={(e) => setPracticeForm({ ...practiceForm, description: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <input type="text" placeholder="Ölçülən təsir (məs. +12% artım)" value={practiceForm.impact_summary} onChange={(e) => setPracticeForm({ ...practiceForm, impact_summary: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <button type="submit" className="w-full py-2.5 rounded-xl bg-[#159B75] text-white text-xs font-semibold hover:opacity-90 transition">Təqdim Et</button>
              </form>

              <div className="lg:col-span-2 space-y-3">
                {practices.map((pr) => (
                  <div key={pr.id} className="bg-white p-4 rounded-2xl border border-slate-200 space-y-1.5">
                    <div className="flex items-center justify-between">
                      <div className="font-bold text-sm">{pr.title}</div>
                      <span className={`text-[11px] font-bold px-2.5 py-0.5 rounded-full ${
                        pr.status === 'approved' ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-700'
                      }`}>{pr.status === 'approved' ? 'Təsdiqlənib' : 'Direktor təsdiqi gözləyir'}</span>
                    </div>
                    <div className="text-xs text-slate-500">{pr.author?.full_name} • {pr.subject || 'Ümumi'} {pr.class_name ? `(${pr.class_name})` : ''}</div>
                    <p className="text-xs text-slate-700">{pr.description}</p>
                    {pr.impact_summary && <div className="text-xs font-semibold text-[#159B75]">Təsir: {pr.impact_summary}</div>}
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* 8. DEVELOPMENT PLANS */}
          {activeTab === 'plans' && (
            <div className="grid lg:grid-cols-3 gap-6">
              <form onSubmit={handleSavePlan} className="bg-white p-5 rounded-2xl border border-slate-200 space-y-3 h-fit">
                <h2 className="text-sm font-bold text-[#172B4D]">Yeni İnkişaf Tədbiri</h2>
                <input type="text" placeholder="Tədbirin adı" value={planForm.title} onChange={(e) => setPlanForm({ ...planForm, title: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <div className="grid grid-cols-2 gap-2">
                  <select value={planForm.class_name} onChange={(e) => setPlanForm({ ...planForm, class_name: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs">
                    <option value="">Ümumi / Bütün</option>
                    {scopedClasses.map((c) => <option key={c} value={c}>{c}</option>)}
                  </select>
                  <input type="text" placeholder="Fənn" value={planForm.subject} onChange={(e) => setPlanForm({ ...planForm, subject: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <select value={planForm.priority} onChange={(e) => setPlanForm({ ...planForm, priority: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs">
                    <option value="high">Yüksək prioritet</option>
                    <option value="medium">Orta prioritet</option>
                    <option value="low">Aşağı prioritet</option>
                  </select>
                  <input type="date" value={planForm.deadline} onChange={(e) => setPlanForm({ ...planForm, deadline: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                </div>
                <input type="text" placeholder="Hədəf göstərici (məs. Orta bal ≥ 65)" value={planForm.target_metric} onChange={(e) => setPlanForm({ ...planForm, target_metric: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <textarea rows={3} placeholder="Görüləcək işlər" value={planForm.actions_text} onChange={(e) => setPlanForm({ ...planForm, actions_text: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <button type="submit" className="w-full py-2.5 rounded-xl bg-[#3478DB] text-white text-xs font-semibold hover:opacity-90 transition">Tədbir Yarat</button>
              </form>

              <div className="lg:col-span-2 space-y-3">
                {scopedPlans.map((pl) => (
                  <div key={pl.id} className="bg-white p-4 rounded-2xl border border-slate-200 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="font-bold text-sm">{pl.title}</div>
                      <div className="flex items-center gap-2">
                        <span className="text-[11px] px-2.5 py-0.5 rounded-full bg-[#EAF2FF] text-[#3478DB] font-semibold">
                          {pl.status === 'completed' ? 'Tamamlandı' : pl.status === 'approved' ? 'Təsdiqlənib' : 'İcrada'}
                        </span>
                        {pl.status !== 'completed' && (
                          <button onClick={() => handlePlanStatus(pl.id, 'completed')} className="text-[11px] px-2.5 py-1 rounded-lg bg-[#159B75] text-white font-semibold hover:opacity-90">
                            Tamamla
                          </button>
                        )}
                      </div>
                    </div>
                    <div className="text-xs text-slate-500">{pl.class_name || 'Ümumi'} • {pl.subject || 'Bütün fənlər'} • Son tarix: {pl.deadline || '—'}</div>
                    {pl.actions_text && <p className="text-xs text-slate-700">{pl.actions_text}</p>}
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* 9. REPORTS */}
          {activeTab === 'reports' && (
            <div className="bg-white p-6 rounded-2xl border border-slate-200 space-y-4">
              <h2 className="text-base font-bold">Direktor üçün Monitorinq Hesabatı</h2>
              <p className="text-xs text-slate-600">
                Həvalə olunmuş {scopedClasses.length} sinif, {scopedStudents.length} şagird, {scopedObservations.length} dərs müşahidəsi və {scopedPlans.length} inkişaf tədbiri üzrə real göstəricilər.
              </p>
              <div className="flex gap-3">
                <button onClick={exportDeputyExcel} className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-[#159B75] text-white text-xs font-semibold">
                  <Download className="w-4 h-4" /> Excel Hesabatını Endir (.xlsx)
                </button>
                <button onClick={() => printCleanHtml(buildDocumentTableHtml({
      title: 'Müavin Hesabatı — Sinif Prioritetləri',
      subtitle: school?.name || 'Quba 4 №-li məktəb-lisey',
      schoolName: school?.name,
      headers: ['Sinif', 'Şagird', 'Orta Bal', 'Keyfiyyət %', 'Müvəffəqiyyət %', 'Status'],
      rows: classPriorities.map((c) => [c.className, c.studentCount, c.avg ?? '—', `${c.quality ?? 0}%`, `${c.quantity ?? 0}%`, c.statusLabel || c.status]),
    }))} className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-[#172B4D] text-white text-xs font-semibold">
                  <Printer className="w-4 h-4" /> Çap Et / PDF Saxla
                </button>
              </div>
            </div>
          )}

          {/* 10. NOTIFICATIONS */}
          {activeTab === 'notifications' && (
            <div className="grid lg:grid-cols-3 gap-6">
              <form onSubmit={handleSendNotification} className="bg-white p-5 rounded-2xl border border-slate-200 space-y-3 h-fit">
                <h2 className="text-sm font-bold text-[#172B4D]">Müəllimlərə Bildiriş Göndər</h2>
                <select value={notifForm.recipient_id} onChange={(e) => setNotifForm({ ...notifForm, recipient_id: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs">
                  <option value="">Bütün müəllimlər</option>
                  {teachers.map((t) => <option key={t.id} value={t.id}>{t.full_name}</option>)}
                </select>
                <input type="text" placeholder="Başlıq" value={notifForm.title} onChange={(e) => setNotifForm({ ...notifForm, title: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <textarea rows={3} placeholder="Mesaj mətni" value={notifForm.body} onChange={(e) => setNotifForm({ ...notifForm, body: e.target.value })} className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs" />
                <button type="submit" className="w-full py-2.5 rounded-xl bg-[#3478DB] text-white text-xs font-semibold">Göndər</button>
              </form>

              <div className="lg:col-span-2 space-y-3">
                {notifications.map((n) => (
                  <div key={n.id} className="bg-white p-4 rounded-2xl border border-slate-200">
                    <div className="flex items-center justify-between">
                      <span className="font-bold text-sm">{n.title}</span>
                      <span className="text-[11px] text-slate-400">{new Date(n.created_at).toLocaleString('az-AZ')}</span>
                    </div>
                    <p className="text-xs text-slate-600 mt-1">{n.body}</p>
                  </div>
                ))}
                {notifications.length === 0 && (
                  <div className="bg-white p-8 rounded-2xl border border-slate-200 text-center text-xs text-slate-400">Bildiriş yoxdur.</div>
                )}
              </div>
            </div>
          )}
        </main>
      </div>
    </div>
  );
}
