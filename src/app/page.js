'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useState } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '../lib/supabase';
import {
  GraduationCap, LogIn, UserPlus, Database, ClipboardCheck, BarChart3,
  ShieldCheck, Phone, Mail, Lock, Eye, EyeOff, ArrowRight, ArrowLeft,
  Building2, User, CheckCircle2, KeyRound, X
} from 'lucide-react';

const SINGLE_SCHOOL_NAME = 'Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-lisey';

const DEFAULT_SETTINGS = {
  hero_badge: 'Məktəbin idarəetməsi bir mərkəzdə',
  hero_title_1: 'Şəffaf Qiymətləndirmə,',
  hero_title_2: 'Güclü Gələcək!',
  hero_subtitle: 'Məktəbinizin şagird, müəllim, sinif və qiymətləndirmə məlumatlarını vahid platformada idarə edin.',
  card1_title: 'Ümumi məktəb bazası',
  card2_title: 'KSQ və BSQ qiymətləndirməsi',
  card3_title: 'Avtomatik hesabat və analitika',
};

const INFO_MODALS = {
  protection: {
    title: 'Məlumatların qorunması',
    body: 'Bütün şagird, müəllim və qiymətləndirmə məlumatları müasir şifrələmə (TLS/SSL) və Supabase Row Level Security (RLS) siyasətləri ilə qorunur. Hər bir istifadəçi yalnız öz səlahiyyəti daxilindəki məlumatlara çıxış əldə edir.',
  },
  privacy: {
    title: 'Məxfilik siyasəti',
    body: 'Portalda toplanan şəxsi məlumatlar (ad, soyad, e-poçt, əlaqə nömrəsi və UTİS göstəriciləri) yalnız məktəbdaxili tədris və summativ qiymətləndirmə proseslərinin idarə olunması məqsədilə istifadə edilir və üçüncü tərəflərə ötürülmür.',
  },
  terms: {
    title: 'İstifadə qaydaları',
    body: 'Sistemdən yalnız Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-liseyin rəhbərliyi və pedaqoji heyəti istifadə edə bilər. Təsdiqlənmiş KSQ/BSQ nəticələrinə 24 saatdan sonra yalnız rəhbərliyin icazəsi ilə düzəliş edilə bilər.',
  },
  contact: {
    title: 'Əlaqə və Texniki Dəstək',
    body: 'Qeydiyyat, rol təyinatı, şifrə bərpası və ya texniki dəstək üçün məktəb rəhbərliyi ilə əlaqə saxlaya bilərsiniz.',
  },
};

const ROLE_LABELS = {
  teacher: 'Müəllim',
  deputy: 'Direktor müavini',
  director: 'Direktor',
};

export default function AuthPage() {
  const router = useRouter();
  const [mode, setMode] = useState('login'); // 'login' | 'register' | 'forgot'
  const [regStep, setRegStep] = useState(1); // 1 | 2

  const [fullName, setFullName] = useState('');
  const [phone, setPhone] = useState('+994 ');
  const [role, setRole] = useState('teacher');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);

  const [schoolId, setSchoolId] = useState('');
  const [schoolName, setSchoolName] = useState(SINGLE_SCHOOL_NAME);
  const [settings, setSettings] = useState(DEFAULT_SETTINGS);

  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');
  const [activeInfoModal, setActiveInfoModal] = useState(null);

  useEffect(() => {
    loadInitial();
    checkExistingSession();
  }, []);

  async function loadInitial() {
    const [{ data: schData }, { data: setData }] = await Promise.all([
      supabase.from('schools').select('id, name, code').order('created_at').limit(1),
      supabase.from('site_settings').select('*').eq('id', 1).maybeSingle(),
    ]);
    if (schData?.length) {
      setSchoolId(schData[0].id);
      if (schData[0].name) setSchoolName(schData[0].name);
    }
    if (setData) {
      setSettings({
        ...DEFAULT_SETTINGS,
        hero_title_1: setData.hero_title_1 || DEFAULT_SETTINGS.hero_title_1,
        hero_title_2: setData.hero_title_2 || DEFAULT_SETTINGS.hero_title_2,
      });
    }
  }

  async function redirectByRole(userId, recordLogin = false) {
    if (!userId) return router.push('/dashboard');
    const { data: prof } = await supabase.from('profiles').select('role, is_active, email').eq('id', userId).maybeSingle();
    if (prof && prof.is_active === false) {
      await supabase.auth.signOut();
      setError('Hesabınız rəhbərlik tərəfindən deaktiv edilib.');
      return;
    }
    if (recordLogin && prof) {
      await supabase.from('profiles').update({ last_login_at: new Date().toISOString() }).eq('id', userId);
      await supabase.from('login_history').insert({
        user_id: userId,
        email: prof.email || email.trim(),
        role: prof.role,
        event_type: 'login',
      });
    }
    if (prof?.role === 'administrator') router.replace('/admin');
    else if (prof?.role === 'director') router.replace('/director');
    else if (prof?.role === 'deputy') router.replace('/deputy');
    else router.replace('/dashboard');
  }

  async function checkExistingSession() {
    const { data: { session } } = await supabase.auth.getSession();
    if (session?.user) await redirectByRole(session.user.id);
  }

  function switchMode(nextMode) {
    setMode(nextMode);
    setRegStep(1);
    setError('');
    setMessage('');
  }

  function handleNextStep(e) {
    e.preventDefault();
    setError('');
    const phoneDigits = phone.replace(/^\+994/, '').replace(/\D/g, '');
    if (!fullName.trim() || phoneDigits.length < 7) {
      setError('Zəhmət olmasa ad, soyad və mobil nömrəni tam daxil edin (+994 XX XXX XX XX).');
      return;
    }
    setRegStep(2);
  }

  async function handleSubmit(e) {
    e.preventDefault();
    setError('');
    setMessage('');
    setLoading(true);

    try {
      if (mode === 'forgot') {
        const { error: resetErr } = await supabase.auth.resetPasswordForEmail(email.trim(), {
          redirectTo: typeof window !== 'undefined' ? window.location.origin : undefined,
        });
        if (resetErr) throw resetErr;
        setMessage('Şifrə bərpa linki e-poçt ünvanınıza göndərildi. Zəhmət olmasa gələnlər qutusunu yoxlayın.');
      } else if (mode === 'register') {
        const userMeta = {
          full_name: fullName.trim(),
          phone: phone.trim(),
          role,
        };
        if (schoolId) userMeta.school_id = schoolId;

        const { data, error: signUpErr } = await supabase.auth.signUp({
          email: email.trim(),
          password,
          options: { data: userMeta },
        });
        if (signUpErr) throw signUpErr;
        if (data.session) {
          await redirectByRole(data.session.user?.id);
        } else {
          setMessage('Qeydiyyat tamamlandı! İndi hesabınızla daxil ola bilərsiniz.');
          setMode('login');
          setRegStep(1);
        }
      } else {
        const { data: signInData, error: signInErr } = await supabase.auth.signInWithPassword({
          email: email.trim(),
          password,
        });
        if (signInErr) throw signInErr;
        await redirectByRole(signInData?.user?.id, true);
      }
    } catch (err) {
      setError(err.message || 'Xəta baş verdi.');
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="min-h-screen bg-[#F4F7FB] flex items-center justify-center p-3 sm:p-6 lg:p-8 font-sans">
      <div className="max-w-6xl w-full bg-white rounded-3xl border border-slate-200/80 shadow-[0_24px_64px_-16px_rgba(23,43,77,0.16)] overflow-hidden grid grid-cols-1 lg:grid-cols-12">

        {/* SOL TƏRƏF – Məktəb və platforma təqdimatı */}
        <div className="order-2 lg:order-1 lg:col-span-7 bg-gradient-to-br from-[#172B4D] via-[#1C3D73] to-[#3478DB] text-white p-6 sm:p-9 lg:p-10 flex flex-col justify-between relative overflow-hidden">
          <div className="pointer-events-none absolute -top-24 -right-24 w-72 h-72 rounded-full bg-[#3478DB]/30 blur-3xl" />
          <div className="pointer-events-none absolute -bottom-24 -left-24 w-72 h-72 rounded-full bg-[#159B75]/20 blur-3xl" />

          {/* Yuxarı loqo və başlıq */}
          <div className="space-y-4 relative z-10">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="inline-flex items-center gap-2.5 bg-white/10 backdrop-blur-md px-3.5 py-2 rounded-2xl border border-white/15">
                <div className="w-7 h-7 rounded-xl bg-[#159B75] flex items-center justify-center shadow-sm">
                  <GraduationCap className="w-4 h-4 text-white" />
                </div>
                <span className="text-xs font-semibold tracking-wide text-[#EAF2FF]">
                  {settings.hero_badge}
                </span>
              </div>
              <span className="text-[11px] font-bold tracking-wider uppercase px-3 py-1 rounded-full bg-[#EAF2FF]/15 text-[#EAF2FF] border border-white/15">
                QUBA-04 ERP
              </span>
            </div>

            <div className="space-y-2.5 pt-1">
              <h1 className="text-2xl sm:text-3xl lg:text-[34px] font-extrabold leading-tight tracking-tight">
                {settings.hero_title_1} <br />
                <span className="text-[#4ADE80]">{settings.hero_title_2}</span>
              </h1>
              <p className="text-[#EAF2FF]/90 text-xs sm:text-sm leading-relaxed max-w-lg">
                {settings.hero_subtitle}
              </p>
            </div>
          </div>

          {/* Mərkəz: Müasir məktəb binası illüstrasiyası */}
          <div className="my-5 lg:my-6 relative z-10 rounded-2xl overflow-hidden border border-white/20 shadow-2xl bg-[#EAF2FF]">
            <img
              src="/school-erp-hero.jpg"
              alt="Müasir məktəb binası, müəllimlər, şagirdlər və analitika"
              className="w-full h-40 sm:h-52 lg:h-64 object-cover"
            />
            <div className="px-4 py-2 bg-[#172B4D]/90 backdrop-blur-sm text-[11px] text-[#EAF2FF] flex items-center justify-between gap-2">
              <span className="truncate font-medium">{schoolName}</span>
              <span className="shrink-0 inline-flex items-center gap-1 text-[#4ADE80] font-semibold">
                <CheckCircle2 className="w-3.5 h-3.5" /> Aktiv Sistem
              </span>
            </div>
          </div>

          {/* Aşağı: 3 üstünlük kartı */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 relative z-10">
            <div className="bg-white/10 hover:bg-white/15 transition backdrop-blur-md rounded-2xl p-3.5 border border-white/15">
              <div className="w-8 h-8 rounded-xl bg-[#3478DB]/40 flex items-center justify-center mb-2">
                <Database className="w-4 h-4 text-[#EAF2FF]" />
              </div>
              <p className="font-bold text-xs sm:text-[13px] leading-snug">{settings.card1_title}</p>
              <p className="text-[#EAF2FF]/75 text-[11px] mt-0.5">2–11 sinif və UTİS uçotu</p>
            </div>

            <div className="bg-white/10 hover:bg-white/15 transition backdrop-blur-md rounded-2xl p-3.5 border border-white/15">
              <div className="w-8 h-8 rounded-xl bg-[#159B75]/40 flex items-center justify-center mb-2">
                <ClipboardCheck className="w-4 h-4 text-[#4ADE80]" />
              </div>
              <p className="font-bold text-xs sm:text-[13px] leading-snug">{settings.card2_title}</p>
              <p className="text-[#EAF2FF]/75 text-[11px] mt-0.5">24 saatlıq nəzarət və kilid</p>
            </div>

            <div className="bg-white/10 hover:bg-white/15 transition backdrop-blur-md rounded-2xl p-3.5 border border-white/15">
              <div className="w-8 h-8 rounded-xl bg-[#3478DB]/40 flex items-center justify-center mb-2">
                <BarChart3 className="w-4 h-4 text-[#EAF2FF]" />
              </div>
              <p className="font-bold text-xs sm:text-[13px] leading-snug">{settings.card3_title}</p>
              <p className="text-[#EAF2FF]/75 text-[11px] mt-0.5">Keyfiyyət, kəmiyyət, orta bal</p>
            </div>
          </div>
        </div>

        {/* SAĞ TƏRƏF – Giriş və qeydiyyat */}
        <div className="order-1 lg:order-2 lg:col-span-5 p-6 sm:p-9 lg:p-10 flex flex-col justify-between bg-white">
          <div className="space-y-5">
            {/* Başlıq */}
            <div>
              <div className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-[#EAF2FF] text-[#3478DB] text-[11px] font-bold mb-2">
                <Building2 className="w-3.5 h-3.5" /> 4 Nömrəli Məktəb-Lisey
              </div>
              <h2 className="text-2xl font-extrabold text-[#172B4D] tracking-tight">
                {mode === 'login'
                  ? 'Sistemə xoş gəlmisiniz'
                  : mode === 'register'
                  ? 'Yeni Hesab Qeydiyyatı'
                  : 'Şifrənin Bərpası'}
              </h2>
              <p className="text-xs sm:text-sm text-slate-500 mt-1">
                {mode === 'login'
                  ? 'Hesabınıza daxil olaraq məktəbinizin idarəetmə panelinə keçin.'
                  : mode === 'register'
                  ? 'Məktəb, şəxsi və hesab məlumatlarınızı mərhələli şəkildə daxil edin.'
                  : 'Qeydiyyatda istifadə etdiyiniz e-poçt ünvanını yazın.'}
              </p>
            </div>

            {/* Giriş / Qeydiyyat keçid düymələri */}
            {mode !== 'forgot' && (
              <div className="grid grid-cols-2 bg-[#F4F7FB] p-1 rounded-2xl border border-slate-200/70">
                <button
                  type="button"
                  onClick={() => switchMode('login')}
                  className={`py-2.5 rounded-xl text-xs sm:text-sm font-bold transition flex items-center justify-center gap-1.5 ${
                    mode === 'login'
                      ? 'bg-white text-[#172B4D] shadow-sm border border-slate-200/60'
                      : 'text-slate-500 hover:text-[#172B4D]'
                  }`}
                >
                  <LogIn className="w-4 h-4 text-[#3478DB]" /> Daxil ol
                </button>
                <button
                  type="button"
                  onClick={() => switchMode('register')}
                  className={`py-2.5 rounded-xl text-xs sm:text-sm font-bold transition flex items-center justify-center gap-1.5 ${
                    mode === 'register'
                      ? 'bg-white text-[#172B4D] shadow-sm border border-slate-200/60'
                      : 'text-slate-500 hover:text-[#172B4D]'
                  }`}
                >
                  <UserPlus className="w-4 h-4 text-[#159B75]" /> Qeydiyyat
                </button>
              </div>
            )}

            {error && (
              <div className="p-3.5 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 text-xs font-medium">
                {error}
              </div>
            )}
            {message && (
              <div className="p-3.5 rounded-xl bg-[#159B75]/10 border border-[#159B75]/30 text-[#159B75] text-xs font-semibold">
                {message}
              </div>
            )}

            {/* GİRİŞ FORMASI */}
            {mode === 'login' && (
              <form onSubmit={handleSubmit} className="space-y-4">
                <div>
                  <label className="block text-xs font-bold text-[#172B4D] mb-1.5">E-poçt</label>
                  <div className="relative">
                    <Mail className="w-4 h-4 text-slate-400 absolute left-3.5 top-3" />
                    <input
                      type="email"
                      required
                      value={email}
                      onChange={(e) => setEmail(e.target.value)}
                      placeholder="ad@mekteb.az"
                      className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl pl-10 pr-3.5 py-2.5 text-[#172B4D] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB] focus:border-[#3478DB] transition"
                    />
                  </div>
                </div>

                <div>
                  <div className="flex items-center justify-between mb-1.5">
                    <label className="block text-xs font-bold text-[#172B4D]">Şifrə</label>
                    <button
                      type="button"
                      onClick={() => switchMode('forgot')}
                      className="text-xs font-semibold text-[#3478DB] hover:text-[#172B4D] transition"
                    >
                      Şifrəni unutdum
                    </button>
                  </div>
                  <div className="relative">
                    <Lock className="w-4 h-4 text-slate-400 absolute left-3.5 top-3" />
                    <input
                      type={showPassword ? 'text' : 'password'}
                      required
                      minLength={6}
                      value={password}
                      onChange={(e) => setPassword(e.target.value)}
                      placeholder="••••••••"
                      className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl pl-10 pr-10 py-2.5 text-[#172B4D] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB] focus:border-[#3478DB] transition"
                    />
                    <button
                      type="button"
                      onClick={() => setShowPassword(!showPassword)}
                      aria-label={showPassword ? 'Şifrəni gizlət' : 'Şifrəni göstər'}
                      className="absolute right-3 top-2.5 text-slate-400 hover:text-[#172B4D] transition"
                    >
                      {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                    </button>
                  </div>
                </div>

                <button
                  type="submit"
                  disabled={loading}
                  className="w-full py-3 rounded-xl bg-[#3478DB] hover:bg-[#172B4D] text-white text-sm font-bold transition shadow-md shadow-[#3478DB]/25 disabled:opacity-50 flex items-center justify-center gap-2"
                >
                  {loading ? 'Gözləyin...' : (
                    <>
                      <span>Daxil ol</span>
                      <ArrowRight className="w-4 h-4" />
                    </>
                  )}
                </button>

                <p className="text-center text-xs text-slate-500 pt-1">
                  Yeni istifadəçisiniz?{' '}
                  <button
                    type="button"
                    onClick={() => switchMode('register')}
                    className="font-bold text-[#159B75] hover:underline"
                  >
                    Qeydiyyat bölməsinə keçin
                  </button>
                </p>
              </form>
            )}

            {/* ŞİFRƏNİ UNUTDUM FORMASI */}
            {mode === 'forgot' && (
              <form onSubmit={handleSubmit} className="space-y-4">
                <div>
                  <label className="block text-xs font-bold text-[#172B4D] mb-1.5">E-poçt ünvanınız</label>
                  <div className="relative">
                    <KeyRound className="w-4 h-4 text-slate-400 absolute left-3.5 top-3" />
                    <input
                      type="email"
                      required
                      value={email}
                      onChange={(e) => setEmail(e.target.value)}
                      placeholder="ad@mekteb.az"
                      className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl pl-10 pr-3.5 py-2.5 text-[#172B4D] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB] transition"
                    />
                  </div>
                </div>
                <button
                  type="submit"
                  disabled={loading}
                  className="w-full py-3 rounded-xl bg-[#3478DB] hover:bg-[#172B4D] text-white text-sm font-bold transition shadow-md disabled:opacity-50"
                >
                  {loading ? 'Göndərilir...' : 'Bərpa Linki Göndər'}
                </button>
                <button
                  type="button"
                  onClick={() => switchMode('login')}
                  className="w-full py-2.5 rounded-xl border border-slate-200 text-xs font-bold text-[#172B4D] hover:bg-[#F4F7FB] transition flex items-center justify-center gap-1.5"
                >
                  <ArrowLeft className="w-3.5 h-3.5" /> Girişə qayıt
                </button>
              </form>
            )}

            {/* QEYDİYYAT FORMASI (MƏRHƏLƏLİ) */}
            {mode === 'register' && (
              <div className="space-y-4">
                {/* Mərhələ göstəricisi */}
                <div className="flex items-center gap-2 text-[11px] font-bold">
                  <div className={`flex-1 flex items-center gap-1.5 px-3 py-2 rounded-xl border ${regStep === 1 ? 'bg-[#EAF2FF] border-[#3478DB]/40 text-[#172B4D]' : 'bg-[#159B75]/10 border-[#159B75]/30 text-[#159B75]'}`}>
                    <span className={`w-5 h-5 rounded-full flex items-center justify-center text-[10px] text-white ${regStep === 1 ? 'bg-[#3478DB]' : 'bg-[#159B75]'}`}>1</span>
                    <span>Məktəb və Əlaqə</span>
                  </div>
                  <div className={`flex-1 flex items-center gap-1.5 px-3 py-2 rounded-xl border ${regStep === 2 ? 'bg-[#EAF2FF] border-[#3478DB]/40 text-[#172B4D]' : 'bg-[#F4F7FB] border-slate-200 text-slate-400'}`}>
                    <span className={`w-5 h-5 rounded-full flex items-center justify-center text-[10px] ${regStep === 2 ? 'bg-[#3478DB] text-white' : 'bg-slate-300 text-white'}`}>2</span>
                    <span>Hesab Məlumatları</span>
                  </div>
                </div>

                {regStep === 1 ? (
                  <form onSubmit={handleNextStep} className="space-y-3.5">
                    {/* Məktəb məlumatları */}
                    <div className="p-3 rounded-xl bg-[#EAF2FF]/70 border border-[#3478DB]/20">
                      <label className="block text-[11px] font-bold text-[#3478DB] uppercase tracking-wide mb-1">
                        Məktəb məlumatları
                      </label>
                      <p className="text-xs font-bold text-[#172B4D] leading-snug">{schoolName}</p>
                    </div>

                    {/* Şəxsi & Vəzifə məlumatları */}
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <div>
                        <label className="block text-xs font-bold text-[#172B4D] mb-1">Ad və Soyad</label>
                        <div className="relative">
                          <User className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                          <input
                            type="text"
                            required
                            value={fullName}
                            onChange={(e) => setFullName(e.target.value)}
                            placeholder="Aynur Əliyeva"
                            className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl pl-9 pr-3 py-2 text-[#172B4D] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB]"
                          />
                        </div>
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-[#172B4D] mb-1">Vəzifə</label>
                        <select
                          value={role}
                          onChange={(e) => setRole(e.target.value)}
                          className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl px-3 py-2 text-[#172B4D] font-medium focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB]"
                        >
                          <option value="teacher">Müəllim</option>
                          <option value="deputy">Direktor müavini</option>
                          <option value="director">Direktor</option>
                        </select>
                      </div>
                    </div>

                    {/* Əlaqə məlumatları */}
                    <div>
                      <label className="block text-xs font-bold text-[#172B4D] mb-1">Əlaqə (Mobil nömrə)</label>
                      <div className="relative">
                        <Phone className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                        <input
                          type="tel"
                          required
                          value={phone}
                          onChange={(e) => {
                            let v = e.target.value;
                            if (!v.startsWith('+994')) {
                              v = '+994 ' + v.replace(/^\+?994\s*/, '');
                            }
                            setPhone(v);
                          }}
                          placeholder="+994 50 123 45 67"
                          className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl pl-9 pr-3 py-2 text-[#172B4D] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB]"
                        />
                      </div>
                    </div>

                    <button
                      type="submit"
                      className="w-full py-3 rounded-xl bg-[#3478DB] hover:bg-[#172B4D] text-white text-sm font-bold transition shadow-md shadow-[#3478DB]/20 flex items-center justify-center gap-2"
                    >
                      <span>Növbəti mərhələ</span>
                      <ArrowRight className="w-4 h-4" />
                    </button>
                  </form>
                ) : (
                  <form onSubmit={handleSubmit} className="space-y-3.5">
                    <div className="p-2.5 rounded-xl bg-[#F4F7FB] border border-slate-200 flex items-center justify-between text-xs">
                      <span className="font-bold text-[#172B4D] truncate">{fullName}</span>
                      <span className="px-2 py-0.5 rounded-lg bg-[#EAF2FF] text-[#3478DB] font-bold shrink-0">
                        {ROLE_LABELS[role] || 'Müəllim'}
                      </span>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-[#172B4D] mb-1">E-poçt</label>
                      <div className="relative">
                        <Mail className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                        <input
                          type="email"
                          required
                          value={email}
                          onChange={(e) => setEmail(e.target.value)}
                          placeholder="ad@mekteb.az"
                          className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl pl-9 pr-3 py-2 text-[#172B4D] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB]"
                        />
                      </div>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-[#172B4D] mb-1">Şifrə (ən azı 6 simvol)</label>
                      <div className="relative">
                        <Lock className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                        <input
                          type={showPassword ? 'text' : 'password'}
                          required
                          minLength={6}
                          value={password}
                          onChange={(e) => setPassword(e.target.value)}
                          placeholder="••••••••"
                          className="w-full text-sm border border-slate-200 bg-[#F4F7FB]/60 rounded-xl pl-9 pr-10 py-2 text-[#172B4D] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#3478DB]"
                        />
                        <button
                          type="button"
                          onClick={() => setShowPassword(!showPassword)}
                          aria-label={showPassword ? 'Şifrəni gizlət' : 'Şifrəni göstər'}
                          className="absolute right-3 top-2.5 text-slate-400 hover:text-[#172B4D]"
                        >
                          {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                        </button>
                      </div>
                    </div>

                    <div className="grid grid-cols-3 gap-2.5 pt-1">
                      <button
                        type="button"
                        onClick={() => setRegStep(1)}
                        className="col-span-1 py-2.5 rounded-xl border border-slate-200 text-xs font-bold text-[#172B4D] hover:bg-[#F4F7FB] transition flex items-center justify-center gap-1"
                      >
                        <ArrowLeft className="w-3.5 h-3.5" /> Geri
                      </button>
                      <button
                        type="submit"
                        disabled={loading}
                        className="col-span-2 py-2.5 rounded-xl bg-[#159B75] hover:bg-[#118262] text-white text-sm font-bold transition shadow-md shadow-[#159B75]/25 disabled:opacity-50"
                      >
                        {loading ? 'Gözləyin...' : 'Qeydiyyatdan Keç'}
                      </button>
                    </div>
                  </form>
                )}
              </div>
            )}
          </div>

          {/* Etibar və təhlükəsizlik alt bloku */}
          <div className="pt-5 mt-6 border-t border-slate-100 space-y-3">
            <div className="flex items-start gap-2.5 p-3 rounded-xl bg-[#F4F7FB] border border-slate-200/60">
              <ShieldCheck className="w-4 h-4 text-[#159B75] shrink-0 mt-0.5" />
              <p className="text-[11px] sm:text-xs text-[#172B4D]/80 font-medium leading-relaxed">
                Rəhbər, direktor müavini və müəllim hesabları üçün təhlükəsiz idarəetmə sistemi.
              </p>
            </div>
            <div className="flex flex-wrap items-center justify-center sm:justify-between gap-x-3 gap-y-1 text-[11px] font-medium text-slate-500">
              <button type="button" onClick={() => setActiveInfoModal('protection')} className="hover:text-[#3478DB] transition">
                Məlumatların qorunması
              </button>
              <button type="button" onClick={() => setActiveInfoModal('privacy')} className="hover:text-[#3478DB] transition">
                Məxfilik siyasəti
              </button>
              <button type="button" onClick={() => setActiveInfoModal('terms')} className="hover:text-[#3478DB] transition">
                İstifadə qaydaları
              </button>
              <button type="button" onClick={() => setActiveInfoModal('contact')} className="hover:text-[#3478DB] transition">
                Əlaqə
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* Məlumat Modalı */}
      {activeInfoModal && INFO_MODALS[activeInfoModal] && (
        <div className="fixed inset-0 z-50 bg-[#172B4D]/60 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl border border-slate-200 space-y-3">
            <div className="flex items-center justify-between">
              <h3 className="font-bold text-base text-[#172B4D]">{INFO_MODALS[activeInfoModal].title}</h3>
              <button
                type="button"
                onClick={() => setActiveInfoModal(null)}
                className="p-1.5 rounded-lg text-slate-400 hover:bg-[#F4F7FB] hover:text-[#172B4D]"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
              {INFO_MODALS[activeInfoModal].body}
            </p>
            <div className="pt-2 flex justify-end">
              <button
                type="button"
                onClick={() => setActiveInfoModal(null)}
                className="px-4 py-2 rounded-xl bg-[#172B4D] text-white text-xs font-bold hover:bg-[#3478DB] transition"
              >
                Bağla
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
