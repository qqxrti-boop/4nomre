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
  const r = { ...DEFAULT_RULES, ...(rules || {}) };
  const redAvg = Number(r.priority_red_avg ?? 50);
  const yellowAvg = Number(r.priority_yellow_avg ?? 65);
  const greenAvg = Number(r.priority_green_avg ?? 75);

  // Class-wide subject averages for benchmark comparison
  const classBench = {};
  scores.forEach((sc) => {
    if (sc.is_absent || sc.score === null || sc.score === undefined) return;
    const cls = sc.ksq_submissions?.class_name || sc.students?.class_name;
    if (student?.class_name && cls !== student.class_name) return;
    const subj = sc.ksq_submissions?.subject || 'Ümumi';
    if (!classBench[subj]) classBench[subj] = { sum: 0, count: 0 };
    classBench[subj].sum += Number(sc.score);
    classBench[subj].count += 1;
  });

  const allStudentRows = scores.filter((sc) => sc.student_id === student.id);
  const absentTotal = allStudentRows.filter((sc) => sc.is_absent).length;
  const stScores = allStudentRows.filter((sc) => !sc.is_absent && sc.score !== null && sc.score !== undefined);
  const bySubject = {};

  allStudentRows.forEach((sc) => {
    const subj = sc.ksq_submissions?.subject || 'Ümumi';
    if (!bySubject[subj]) {
      bySubject[subj] = {
        subject: subj,
        ksq: [],
        bsq: [],
        sem1Ksq: [],
        sem1Bsq: [],
        sem2Ksq: [],
        sem2Bsq: [],
        absentCount: 0,
        timeline: [],
      };
    }
    if (sc.is_absent) {
      bySubject[subj].absentCount += 1;
      return;
    }
    if (sc.score === null || sc.score === undefined) return;

    const val = Number(sc.score);
    const evalType = sc.ksq_submissions?.ksq_periods?.eval_type || 'KSQ';
    const title = sc.ksq_submissions?.ksq_periods?.title || evalType;
    const date = sc.ksq_submissions?.ksq_periods?.ksq_date || '';
    const semester = Number(sc.ksq_submissions?.ksq_periods?.semester || 1);

    if (evalType === 'BSQ') {
      bySubject[subj].bsq.push(val);
      if (semester === 2) bySubject[subj].sem2Bsq.push(val);
      else bySubject[subj].sem1Bsq.push(val);
    } else {
      bySubject[subj].ksq.push(val);
      if (semester === 2) bySubject[subj].sem2Ksq.push(val);
      else bySubject[subj].sem1Ksq.push(val);
    }
    bySubject[subj].timeline.push({ title, evalType, date, semester, score: val });
  });

  const subjectRows = Object.values(bySubject).map((d) => {
    d.timeline.sort((a, b) => a.date.localeCompare(b.date));
    const bsqVal = d.bsq.length ? d.bsq[d.bsq.length - 1] : null;
    const sem1BsqVal = d.sem1Bsq.length ? d.sem1Bsq[d.sem1Bsq.length - 1] : null;
    const sem2BsqVal = d.sem2Bsq.length ? d.sem2Bsq[d.sem2Bsq.length - 1] : null;

    const sem1 = computeSemesterResult(d.sem1Ksq, sem1BsqVal, r);
    const sem2 = computeSemesterResult(d.sem2Ksq, sem2BsqVal, r);
    const sem = sem2.semScore !== null ? sem2 : (sem1.semScore !== null ? sem1 : computeSemesterResult(d.ksq, bsqVal, r));
    const annualScore = sem1.semScore !== null && sem2.semScore !== null
      ? Math.round((sem1.semScore + sem2.semScore) / 2)
      : null;
    const annualGrade = annualScore !== null ? calculateGradeWithRules(annualScore, r) : null;

    const allVals = d.timeline.map((t) => t.score);
    const avg = allVals.length ? Number((allVals.reduce((a, b) => a + b, 0) / allVals.length).toFixed(1)) : null;
    const ksqAvg = d.ksq.length ? Number((d.ksq.reduce((a, b) => a + b, 0) / d.ksq.length).toFixed(1)) : null;
    const bsqAvg = d.bsq.length ? Number((d.bsq.reduce((a, b) => a + b, 0) / d.bsq.length).toFixed(1)) : null;
    const delta = d.timeline.length >= 2
      ? Number((d.timeline[d.timeline.length - 1].score - d.timeline[d.timeline.length - 2].score).toFixed(1))
      : null;

    const bench = classBench[d.subject];
    const classSubjectAvg = bench && bench.count ? Number((bench.sum / bench.count).toFixed(1)) : null;
    const diffFromClass = avg !== null && classSubjectAvg !== null ? Number((avg - classSubjectAvg).toFixed(1)) : null;

    let recommendation = 'Mövzu üzrə sabit nəticə — davamlı izləmə tövsiyə olunur.';
    if (d.absentCount >= 2) {
      recommendation = `${d.absentCount} qaib qeydə alınıb — davamiyyət və buraxılmış mövzuların bərpası vacibdir.`;
    } else if (avg !== null && avg < redAvg) {
      recommendation = 'Təcili fərdi dəstək, əlavə məşğələ və təkrar KSQ monitorinqi tələb olunur.';
    } else if (ksqAvg !== null && bsqAvg !== null && ksqAvg - bsqAvg >= 15) {
      recommendation = 'KSQ-dən BSQ-yə kəskin eniş var — bölmələrarası ümumiləşdirici təkrar aparılmalıdır.';
    } else if (delta !== null && delta <= -10) {
      recommendation = 'Son qiymətləndirmədə eniş müşahidə olunur — çətin mövzular yenidən işlənməlidir.';
    } else if (delta !== null && delta >= 10) {
      recommendation = 'Müsbət dinamika var — mövcud öyrənmə tempini qorumaq tövsiyə olunur.';
    } else if (avg !== null && avg >= greenAvg) {
      recommendation = 'Yüksək nailiyyət — yaradıcı tapşırıqlar və olimpiada hazırlığı üçün uyğundur.';
    } else if (avg !== null && avg < yellowAvg) {
      recommendation = 'Orta nəticə — zəif qalan mövzular üzrə hədəfli tapşırıqlar verilməlidir.';
    }

    return {
      ...d,
      avg,
      ksqAvg,
      bsqAvg,
      delta,
      sem,
      sem1,
      sem2,
      annualScore,
      annualGrade,
      classSubjectAvg,
      diffFromClass,
      recommendation,
    };
  }).sort((a, b) => a.subject.localeCompare(b.subject));

  const gradedVals = stScores.map((s) => Number(s.score));
  const overallAvg = gradedVals.length ? Number((gradedVals.reduce((a, b) => a + b, 0) / gradedVals.length).toFixed(1)) : null;
  const overallGrade = overallAvg !== null ? calculateGradeWithRules(overallAvg, r) : null;
  const ksqAll = stScores.filter((s) => (s.ksq_submissions?.ksq_periods?.eval_type || 'KSQ') !== 'BSQ').map((s) => Number(s.score));
  const bsqAll = stScores.filter((s) => s.ksq_submissions?.ksq_periods?.eval_type === 'BSQ').map((s) => Number(s.score));
  const ksqOverallAvg = ksqAll.length ? Number((ksqAll.reduce((a, b) => a + b, 0) / ksqAll.length).toFixed(1)) : null;
  const bsqOverallAvg = bsqAll.length ? Number((bsqAll.reduce((a, b) => a + b, 0) / bsqAll.length).toFixed(1)) : null;

  const strongSubjects = subjectRows.filter((rRow) => rRow.avg !== null && rRow.avg >= greenAvg);
  const middleSubjects = subjectRows.filter((rRow) => rRow.avg !== null && rRow.avg >= redAvg && rRow.avg < greenAvg);
  const needsSupportSubjects = subjectRows.filter((rRow) => rRow.avg !== null && rRow.avg < redAvg);

  let riskLevel = 'none';
  if (overallAvg !== null) {
    if (overallAvg < redAvg || needsSupportSubjects.length >= 2) riskLevel = 'high';
    else if (overallAvg < yellowAvg || needsSupportSubjects.length === 1 || absentTotal >= 3) riskLevel = 'medium';
    else riskLevel = 'low';
  }

  const topRecommendations = [];
  if (needsSupportSubjects.length) {
    topRecommendations.push(`Dəstək prioriteti: ${needsSupportSubjects.map((s) => `${s.subject} (${s.avg} bal)`).join(', ')} fənləri üzrə fərdi məşğələ planı.`);
  }
  if (absentTotal >= 2) {
    topRecommendations.push(`Ümumi ${absentTotal} qaib qeydə alınıb — sinif rəhbəri və valideynlə davamiyyət əlaqəsi qurulmalıdır.`);
  }
  if (ksqOverallAvg !== null && bsqOverallAvg !== null && ksqOverallAvg - bsqOverallAvg >= 12) {
    topRecommendations.push(`KSQ (${ksqOverallAvg}) və BSQ (${bsqOverallAvg}) arasında fərq var — yekun qiymətləndirməyə hazırlıq gücləndirilməlidir.`);
  }
  if (strongSubjects.length) {
    topRecommendations.push(`Güclü sahələr (${strongSubjects.map((s) => s.subject).join(', ')}) üzrə layihə və olimpiada yönləndirməsi tövsiyə olunur.`);
  }

  return {
    overallAvg,
    overallGrade,
    ksqOverallAvg,
    bsqOverallAvg,
    totalAssessments: stScores.length,
    absentTotal,
    riskLevel,
    subjectRows,
    strongSubjects,
    middleSubjects,
    needsSupportSubjects,
    topRecommendations,
    needsSupportNotice: needsSupportSubjects.length >= 2,
  };
}

export function isBsqGradeAllowed(className) {
  const m = String(className || '').trim().match(/^(\d+)/);
  if (!m) return true;
  const grade = Number(m[1]);
  return grade >= 4 && grade <= 11;
}

export function isBsqAllowedForClassAndSubject(className, subject) {
  const m = String(className || '').trim().match(/^(\d+)/);
  if (!m) return true;
  const grade = Number(m[1]);
  if (grade < 4 || grade > 11) return false; // I–III siniflərdə BSQ aparılmır
  if ([4, 9, 11].includes(grade)) return true; // IV, IX, XI: bütün fənlər üzrə
  // V, VI, VII, VIII və X siniflər: yalnız buraxılış imtahanı fənləri üzrə
  const s = String(subject || '').toLowerCase();
  return (
    s.includes('azərbaycan dili') ||
    s.includes('riyaziyyat') ||
    s.includes('xarici dil') ||
    s.includes('ingilis') ||
    s.includes('rus dili') ||
    s.includes('alman') ||
    s.includes('fransız')
  );
}


export function isSplitAllowedSubject(subjectName = '') {
  return /(xarici dil|ingilis|rus dili|alman|frans|ərəb|fars|ispan|fiziki tərbiyə|bədən tərbiyəsi)/i.test(String(subjectName || ''));
}

export function normalizeEvalTitle(title = '') {
  return String(title || '').trim().toUpperCase().replace(/[-_]+/g, ' ').replace(/\s+/g, ' ');
}

export function mergeSubgroupSubmissions(subs = [], allScores = []) {
  const normCls = (v = '') => String(v || '').trim().toLowerCase().replace(/\s+/g, '');
  const groups = new Map();

  subs.forEach((sub) => {
    const subj = sub.subject || '';
    const isSplit = isSplitAllowedSubject(subj);
    const normTitle = normalizeEvalTitle(sub.ksq_periods?.title || 'KSQ');
    const sem = Number(sub.ksq_periods?.semester || 1);
    const evalType = sub.ksq_periods?.eval_type || 'KSQ';
    const key = isSplit
      ? `SPLIT__${normCls(sub.class_name)}__${subj}__${evalType}__${normTitle}__${sem}`
      : `SINGLE__${sub.id}`;

    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(sub);
  });

  const mergedRows = [];
  for (const [, groupSubs] of groups.entries()) {
    const primary = groupSubs[0];
    const isSplit = isSplitAllowedSubject(primary.subject || '');
    const subIdSet = new Set(groupSubs.map((s) => s.id));
    const teacherNames = [...new Set(groupSubs.map((s) => s.profiles?.full_name).filter(Boolean))];
    const confirmedSubs = groupSubs.filter((s) => Boolean(s.confirmed_at));
    const allConfirmed = confirmedSubs.length === groupSubs.length && groupSubs.length > 0;
    const isMerged = isSplit && groupSubs.length >= 2 && allConfirmed;

    // Collect scores from all submissions in this group, deduplicating by student_id
    const rawScores = allScores.filter(
      (sc) =>
        subIdSet.has(sc.submission_id) ||
        groupSubs.some(
          (s) =>
            normCls(sc.ksq_submissions?.class_name) === normCls(s.class_name) &&
            sc.ksq_submissions?.subject === s.subject &&
            sc.ksq_submissions?.ksq_period_id === s.ksq_period_id
        )
    );

    const byStudent = new Map();
    rawScores.forEach((sc) => {
      const stKey = sc.student_id || sc.students?.id || sc.id;
      const existing = byStudent.get(stKey);
      if (!existing) {
        byStudent.set(stKey, sc);
      } else {
        // Prefer graded score over absent/empty, or newer confirmation
        const exGraded = !existing.is_absent && existing.score !== null && existing.score !== undefined;
        const curGraded = !sc.is_absent && sc.score !== null && sc.score !== undefined;
        if (!exGraded && curGraded) byStudent.set(stKey, sc);
      }
    });
    const mergedScores = Array.from(byStudent.values());
    const dates = groupSubs.map((s) => s.ksq_periods?.ksq_date).filter(Boolean).sort();

    mergedRows.push({
      ...primary,
      _groupSubs: groupSubs,
      _mergedSubIds: Array.from(subIdSet),
      _mergedPeriodIds: [...new Set(groupSubs.map((s) => s.ksq_period_id).filter(Boolean))],
      _mergedScores: mergedScores,
      _teacherNames: teacherNames,
      _isSplit: isSplit,
      _isMerged: isMerged,
      _groupCount: groupSubs.length,
      _confirmedCount: confirmedSubs.length,
      _displayDate: dates[dates.length - 1] || primary.ksq_periods?.ksq_date || '—',
    });
  }

  return mergedRows.sort((a, b) => (a._displayDate || '').localeCompare(b._displayDate || ''));
}
