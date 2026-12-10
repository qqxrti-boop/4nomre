import { calculateGrade } from './supabase';

export const DEFAULT_RULES = {
  ksq_weight: 0.4,
  bsq_weight: 0.6,
  grade_2_max: 30,
  grade_3_max: 60,
  grade_4_max: 80,
  priority_red_avg: 50,
  priority_yellow_avg: 65,
  priority_green_avg: 75,
};

export function calculateGradeWithRules(score, rules = DEFAULT_RULES) {
  if (score === '' || score === null || score === undefined || isNaN(score)) return null;
  const n = Number(score);
  if (n < 0 || n > 100) return null;
  const r = { ...DEFAULT_RULES, ...(rules || {}) };
  if (n <= Number(r.grade_2_max)) return 2;
  if (n <= Number(r.grade_3_max)) return 3;
  if (n <= Number(r.grade_4_max)) return 4;
  return 5;
}

export function computeSemesterResult(ksqVals = [], bsqVal = null, rules = DEFAULT_RULES) {
  const r = { ...DEFAULT_RULES, ...(rules || {}) };
  const kw = Number(r.ksq_weight ?? 0.4);
  const bw = Number(r.bsq_weight ?? 0.6);
  const ksqAvg = ksqVals.length ? ksqVals.reduce((a, b) => a + Number(b), 0) / ksqVals.length : null;
  const hasBsq = bsqVal !== null && bsqVal !== undefined && !isNaN(bsqVal);

  let semScore = null;
  let formulaText = 'Məlumat natamamdır';
  let isComplete = false;

  if (ksqAvg !== null && hasBsq) {
    semScore = Math.round(ksqAvg * kw + Number(bsqVal) * bw);
    formulaText = `KSQ orta × ${kw} + BSQ × ${bw}`;
    isComplete = true;
  } else if (ksqAvg !== null) {
    semScore = Math.round(ksqAvg);
    formulaText = 'Yalnız KSQ orta balı (BSQ yoxdur)';
    isComplete = true;
  } else if (hasBsq) {
    semScore = Math.round(Number(bsqVal));
    formulaText = 'Yalnız BSQ balı (KSQ natamamdır)';
    isComplete = false;
  }

  return {
    ksqAvg: ksqAvg !== null ? Number(ksqAvg.toFixed(1)) : null,
    bsqVal: hasBsq ? Number(bsqVal) : null,
    semScore,
    semGrade: semScore !== null ? calculateGradeWithRules(semScore, r) : null,
    formulaText,
    isComplete,
  };
}

export function computeClassPriorities(classNames = [], students = [], submissions = [], scores = [], rules = DEFAULT_RULES) {
  const r = { ...DEFAULT_RULES, ...(rules || {}) };
  const redAvg = Number(r.priority_red_avg ?? 50);
  const yellowAvg = Number(r.priority_yellow_avg ?? 65);
  const greenAvg = Number(r.priority_green_avg ?? 75);

  return classNames.map((cls) => {
    const clsStudents = students.filter((s) => s.class_name === cls);
    const clsScores = scores.filter((sc) => {
      if (sc.is_absent || sc.score === null || sc.score === undefined) return false;
      const c = sc.ksq_submissions?.class_name || sc.students?.class_name;
      return c === cls;
    });

    if (clsScores.length < 3) {
      return {
        className: cls,
        studentCount: clsStudents.length,
        totalGraded: clsScores.length,
        avg: null,
        lowShare: 0,
        delta: null,
        subjectGap: 0,
        status: 'insufficient',
        label: 'Məlumat kifayət deyil',
        badgeClass: 'bg-slate-100 text-slate-600 border-slate-200',
        reasons: ['Prioritet statusu üçün ən azı 3 qiymətləndirilmiş nəticə tələb olunur.'],
      };
    }

    const totalGraded = clsScores.length;
    const avg = clsScores.reduce((a, b) => a + Number(b.score), 0) / totalGraded;
    const lowCount = clsScores.filter((s) => (s.grade || calculateGrade(s.score)) <= 2).length;
    const lowShare = (lowCount / totalGraded) * 100;

    // Subject averages & gap
    const subjMap = {};
    const periodMap = {};
    clsScores.forEach((s) => {
      const subj = s.ksq_submissions?.subject || 'Ümumi';
      if (!subjMap[subj]) subjMap[subj] = { sum: 0, count: 0 };
      subjMap[subj].sum += Number(s.score);
      subjMap[subj].count++;

      const pDate = s.ksq_submissions?.ksq_periods?.ksq_date || '0000-00-00';
      const pKey = `${pDate}__${s.ksq_submissions?.ksq_period_id || ''}`;
      if (!periodMap[pKey]) periodMap[pKey] = { sum: 0, count: 0, date: pDate };
      periodMap[pKey].sum += Number(s.score);
      periodMap[pKey].count++;
    });

    const subjAvgs = Object.entries(subjMap).map(([subj, d]) => ({ subj, avg: d.sum / d.count }));
    const maxSubj = subjAvgs.length ? Math.max(...subjAvgs.map((x) => x.avg)) : avg;
    const minSubj = subjAvgs.length ? Math.min(...subjAvgs.map((x) => x.avg)) : avg;
    const subjectGap = maxSubj - minSubj;
    const weakSubjects = subjAvgs.filter((x) => x.avg < yellowAvg).map((x) => x.subj);

    // Period dynamics (latest vs previous)
    const sortedPeriods = Object.values(periodMap).sort((a, b) => a.date.localeCompare(b.date));
    let delta = null;
    if (sortedPeriods.length >= 2) {
      const prev = sortedPeriods[sortedPeriods.length - 2];
      const curr = sortedPeriods[sortedPeriods.length - 1];
      delta = Number(((curr.sum / curr.count) - (prev.sum / prev.count)).toFixed(1));
    }

    const reasons = [];
    let status = 'yellow';
    let label = 'İzlənilməli';
    let badgeClass = 'bg-amber-100 text-amber-800 border-amber-300';

    if (avg < redAvg || lowShare >= 30 || (delta !== null && delta <= -10 && avg < yellowAvg)) {
      status = 'red';
      label = 'Təcili inkişaf tələb edən';
      badgeClass = 'bg-rose-100 text-rose-800 border-rose-300';
      if (avg < redAvg) reasons.push(`Orta bal (${avg.toFixed(1)}) həddindən (${redAvg}) aşağıdır.`);
      if (lowShare >= 30) reasons.push(`Qeyri-kafi qiymətlərin payı yüksəkdir (${lowShare.toFixed(0)}%).`);
      if (delta !== null && delta <= -10) reasons.push(`Əvvəlki dövrlə müqayisədə ${delta} bal geriləmə var.`);
      if (weakSubjects.length) reasons.push(`Zəif fənlər: ${weakSubjects.slice(0, 3).join(', ')}.`);
    } else if (avg >= yellowAvg && ((delta !== null && delta <= -5) || subjectGap >= 25)) {
      status = 'blue';
      label = 'Xüsusi diqqət';
      badgeClass = 'bg-sky-100 text-sky-800 border-sky-300';
      if (delta !== null && delta <= -5) reasons.push(`Orta bal yüksək olsa da (${avg.toFixed(1)}), əvvəlki dövrə nisbətən ${delta} bal geriləmə var.`);
      if (subjectGap >= 25) reasons.push(`Fənlər arasında ciddi fərq mövcuddur (${subjectGap.toFixed(1)} bal).`);
    } else if (avg >= greenAvg && (delta === null || delta >= 0)) {
      status = 'green';
      label = 'Yaxşı nəticə və müsbət inkişaf';
      badgeClass = 'bg-emerald-100 text-emerald-800 border-emerald-300';
      reasons.push(`Orta bal yüksəkdir (${avg.toFixed(1)}).`);
      if (delta !== null && delta > 0) reasons.push(`Əvvəlki qiymətləndirməyə nisbətən +${delta} bal irəliləyiş var.`);
    } else {
      status = 'yellow';
      label = 'İzlənilməli';
      badgeClass = 'bg-amber-100 text-amber-800 border-amber-300';
      reasons.push(`Orta bal orta səviyyədədir (${avg.toFixed(1)}).`);
      if (weakSubjects.length) reasons.push(`Dəstək tələb edən fənlər: ${weakSubjects.slice(0, 3).join(', ')}.`);
    }

    return {
      className: cls,
      studentCount: clsStudents.length,
      totalGraded,
      avg: Number(avg.toFixed(1)),
      lowShare: Number(lowShare.toFixed(1)),
      delta,
      subjectGap: Number(subjectGap.toFixed(1)),
      weakSubjects,
      status,
      label,
      badgeClass,
      reasons,
    };
  });
}

export function computeDailyDirectorAlerts(classPriorities = [], submissions = [], scores = [], devPlans = [], nowMs = Date.now()) {
  const alerts = [];
  const redClasses = classPriorities.filter((c) => c.status === 'red');
  if (redClasses.length) {
    alerts.push({
      id: 'red-classes',
      severity: 'urgent',
      text: `${redClasses.length} sinif təcili inkişaf tələb edir (${redClasses.slice(0, 3).map((c) => c.className).join(', ')})`,
      targetTab: 'priority',
    });
  }

  const unconfirmed = submissions.filter((s) => !s.confirmed_at);
  if (unconfirmed.length) {
    alerts.push({
      id: 'unconfirmed-subs',
      severity: 'warning',
      text: `${unconfirmed.length} KSQ/BSQ cədvəli hələ təsdiqlənməyib`,
      targetTab: 'unified',
    });
  }

  const todayStr = new Date(nowMs).toISOString().slice(0, 10);
  const overduePlans = devPlans.filter((p) => p.status !== 'completed' && p.due_date && p.due_date < todayStr);
  if (overduePlans.length) {
    alerts.push({
      id: 'overdue-plans',
      severity: 'urgent',
      text: `${overduePlans.length} inkişaf tədbirinin icra müddəti bitib`,
      targetTab: 'development',
    });
  }

  const positiveClasses = classPriorities.filter((c) => c.status === 'green' && c.delta !== null && c.delta > 0);
  if (positiveClasses.length) {
    alerts.push({
      id: 'positive-classes',
      severity: 'success',
      text: `${positiveClasses.length} sinifdə müsbət dinamika müşahidə olunur`,
      targetTab: 'priority',
    });
  }

  // KSQ vs BSQ gap per class
  const gapClasses = [];
  const clsEvalMap = {};
  scores.forEach((sc) => {
    if (sc.is_absent || sc.score === null) return;
    const c = sc.ksq_submissions?.class_name || sc.students?.class_name;
    const t = sc.ksq_submissions?.ksq_periods?.eval_type || 'KSQ';
    if (!c) return;
    if (!clsEvalMap[c]) clsEvalMap[c] = { KSQ: [], BSQ: [] };
    clsEvalMap[c][t === 'BSQ' ? 'BSQ' : 'KSQ'].push(Number(sc.score));
  });
  Object.entries(clsEvalMap).forEach(([c, d]) => {
    if (d.KSQ.length && d.BSQ.length) {
      const ka = d.KSQ.reduce((a, b) => a + b, 0) / d.KSQ.length;
      const ba = d.BSQ.reduce((a, b) => a + b, 0) / d.BSQ.length;
      if (Math.abs(ka - ba) >= 15) gapClasses.push(c);
    }
  });
  if (gapClasses.length) {
    alerts.push({
      id: 'ksq-bsq-gap',
      severity: 'info',
      text: `${gapClasses.length} sinifdə KSQ və BSQ nəticələri arasında ciddi fərq mövcuddur (${gapClasses.join(', ')})`,
      targetTab: 'subjects',
    });
  }

  return alerts;
}

export function computeUnifiedClassMatrix(className, submissions = [], scores = []) {
  const clsSubs = submissions.filter((s) => s.class_name === className);
  const rowMap = {};

  clsSubs.forEach((sub) => {
    const subj = sub.subject || 'Ümumi';
    const teacher = sub.profiles?.full_name || 'Təyin edilməyib';
    const key = `${subj}__${sub.teacher_id}`;
    if (!rowMap[key]) {
      rowMap[key] = { subject: subj, teacher, teacherId: sub.teacher_id, periods: {}, allAvg: null };
    }
    const subScores = scores.filter((sc) => sc.submission_id === sub.id && !sc.is_absent && sc.score !== null);
    const avg = subScores.length
      ? Number((subScores.reduce((a, b) => a + Number(b.score), 0) / subScores.length).toFixed(1))
      : null;
    const pTitle = sub.ksq_periods?.title || 'KSQ';
    const pType = sub.ksq_periods?.eval_type || 'KSQ';
    rowMap[key].periods[`[${pType}] ${pTitle}`] = {
      submissionId: sub.id,
      confirmed: Boolean(sub.confirmed_at),
      avg,
      count: subScores.length,
      date: sub.ksq_periods?.ksq_date || '',
    };
  });

  const periodHeaders = Array.from(
    new Set(clsSubs.map((s) => `[${s.ksq_periods?.eval_type || 'KSQ'}] ${s.ksq_periods?.title || 'KSQ'}`))
  ).sort();

  const rows = Object.values(rowMap).map((r) => {
    const avgs = Object.values(r.periods).map((p) => p.avg).filter((v) => v !== null);
    r.allAvg = avgs.length ? Number((avgs.reduce((a, b) => a + b, 0) / avgs.length).toFixed(1)) : null;
    return r;
  }).sort((a, b) => a.subject.localeCompare(b.subject));

  return { periodHeaders, rows };
}

export function computeStudentDevelopmentMap(student, scores = [], rules = DEFAULT_RULES) {
  const stScores = scores.filter((sc) => sc.student_id === student.id && !sc.is_absent && sc.score !== null);
  const bySubject = {};

  stScores.forEach((sc) => {
    const subj = sc.ksq_submissions?.subject || 'Ümumi';
    const evalType = sc.ksq_submissions?.ksq_periods?.eval_type || 'KSQ';
    const title = sc.ksq_submissions?.ksq_periods?.title || evalType;
    const date = sc.ksq_submissions?.ksq_periods?.ksq_date || '';
    if (!bySubject[subj]) bySubject[subj] = { subject: subj, ksq: [], bsq: [], timeline: [] };
    if (evalType === 'BSQ') bySubject[subj].bsq.push(Number(sc.score));
    else bySubject[subj].ksq.push(Number(sc.score));
    bySubject[subj].timeline.push({ title, evalType, date, score: Number(sc.score) });
  });

  const subjectRows = Object.values(bySubject).map((d) => {
    d.timeline.sort((a, b) => a.date.localeCompare(b.date));
    const bsqVal = d.bsq.length ? d.bsq[d.bsq.length - 1] : null;
    const sem = computeSemesterResult(d.ksq, bsqVal, rules);
    const allVals = d.timeline.map((t) => t.score);
    const avg = allVals.length ? Number((allVals.reduce((a, b) => a + b, 0) / allVals.length).toFixed(1)) : null;
    const delta = d.timeline.length >= 2
      ? Number((d.timeline[d.timeline.length - 1].score - d.timeline[d.timeline.length - 2].score).toFixed(1))
      : null;
    return { ...d, avg, delta, sem };
  }).sort((a, b) => a.subject.localeCompare(b.subject));

  const strongSubjects = subjectRows.filter((r) => r.avg !== null && r.avg >= Number(rules.priority_green_avg ?? 75));
  const needsSupportSubjects = subjectRows.filter((r) => r.avg !== null && r.avg < Number(rules.priority_red_avg ?? 50));

  return {
    subjectRows,
    strongSubjects,
    needsSupportSubjects,
    needsSupportNotice: needsSupportSubjects.length >= 2,
  };
}
