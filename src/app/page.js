'use client';
export const dynamic = 'force-dynamic';
import { useEffect, useState } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '../lib/supabase';
import { GraduationCap, LogIn, UserPlus, CheckCircle2, FileSpreadsheet, Clock, ShieldCheck, Phone } from 'lucide-react';

const DEFAULT_SETTINGS = {
  hero_badge: '4 Nömrəli Məktəb-Lisey Qiymətləndirmə Portalı',
  hero_title_1: 'Şəffaf Qiymətləndirmə,',
  hero_title_2: 'Güclü Gələcək!',
  hero_subtitle: 'Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-lisey üzrə 2–11-ci siniflərin KSQ və BSQ ballarının elektron daxil edilməsi və analitikası.',
  card1_title: 'UTİS Excel',
  card2_title: 'KSQ & BSQ',
  card3_title: '24 Saat Nəzarət',
};

export default function AuthPage() {
  const router = useRouter();
  const [mode, setMode] = useState('login');
  const [fullName, setFullName] = useState('');
  const [phone, setPhone] = useState('');
  const [role, setRole] = useState('teacher');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [schoolId, setSchoolId] = useState('');
  const [schools, setSchools] = useState([]);
  const [settings, setSettings] = useState(DEFAULT_SETTINGS);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');

  useEffect(() => {
    loadInitial();
    checkExistingSession();
  }, []);

  async function loadInitial() {
    const [{ data: schData }, { data: setData }] = await Promise.all([
      supabase.from('schools').select('id, name, show_in_registration').order('name'),
      supabase.from('site_settings').select('*').eq('id', 1).maybeSingle(),
    ]);
    const visibleSchools = (schData || []).filter((s) => s.show_in_registration !== false);
    setSchools(visibleSchools);
    if (visibleSchools.length) setSchoolId(visibleSchools[0].id);
    if (setData) setSettings({ ...DEFAULT_SETTINGS, ...setData });
  }

  async function checkExistingSession() {
    const { data: { session } } = await supabase.auth.getSession();
    if (session?.user) router.push('/dashboard');
  }

  async function handleSubmit(e) {
    e.preventDefault();
    setError('');
    setMessage('');
    setLoading(true);

    try {
      if (mode === 'register') {
        const { data, error: signUpErr } = await supabase.auth.signUp({
          email,
          password,
          options: {
            data: {
              full_name: fullName,
              phone: phone,
              role: role,
              school_id: schoolId,
            },
          },
        });
        if (signUpErr) throw signUpErr;
        if (data.session) {
          router.push('/dashboard');
        } else {
          setMessage('Qeydiyyat tamamlandı! İndi daxil ola bilərsiniz.');
          setMode('login');
        }
      } else {
        const { error: signInErr } = await supabase.auth.signInWithPassword({ email, password });
        if (signInErr) throw signInErr;
        router.push('/dashboard');
      }
    } catch (err) {
      setError(err.message || 'Xəta baş verdi.');
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-indigo-50 via-slate-50 to-emerald-50 flex items-center justify-center p-4 sm:p-8">
      <div className="max-w-5xl w-full bg-white rounded-3xl border border-slate-200/80 shadow-xl overflow-hidden grid grid-cols-1 lg:grid-cols-12">

        <div className="order-2 lg:order-1 lg:col-span-7 bg-gradient-to-br from-indigo-600 via-indigo-700 to-slate-900 text-white p-7 sm:p-10 flex flex-col justify-between relative overflow-hidden">
          <div className="space-y-4 relative z-10">
            <div className="inline-flex items-center gap-2.5 bg-white/15 backdrop-blur-sm px-3.5 py-1.5 rounded-full text-xs font-semibold tracking-wide">
              <GraduationCap className="w-4 h-4 text-amber-300" />
              <span>{settings.hero_badge}</span>
            </div>
            <h1 className="text-2xl sm:text-3xl font-extrabold leading-tight">
              {settings.hero_title_1} <br />
              <span className="text-emerald-300">{settings.hero_title_2}</span>
            </h1>
            <p className="text-indigo-100 text-sm leading-relaxed max-w-md">
              {settings.hero_subtitle}
            </p>
          </div>

          <div className="my-4 lg:my-6 relative z-10 rounded-2xl overflow-hidden border border-white/20 shadow-lg bg-white/95">
            <img src="/hero-school.jpg" alt="Məktəb, şagirdlər və nəticələr" className="w-full h-36 sm:h-48 lg:h-60 object-cover" />
          </div>

          <div className="grid grid-cols-3 gap-3 relative z-10 text-xs">
            <div className="bg-white/10 backdrop-blur-sm rounded-xl p-3 border border-white/15">
              <FileSpreadsheet className="w-4 h-4 text-emerald-300 mb-1" />
              <p className="font-semibold">{settings.card1_title}</p>
              <p className="text-indigo-200 text-[11px]">2–11 sinif bölgüsü</p>
            </div>
            <div className="bg-white/10 backdrop-blur-sm rounded-xl p-3 border border-white/15">
              <CheckCircle2 className="w-4 h-4 text-amber-300 mb-1" />
              <p className="font-semibold">{settings.card2_title}</p>
              <p className="text-indigo-200 text-[11px]">Avtomatik yarımillik</p>
            </div>
            <div className="bg-white/10 backdrop-blur-sm rounded-xl p-3 border border-white/15">
              <Clock className="w-4 h-4 text-sky-300 mb-1" />
              <p className="font-semibold">{settings.card3_title}</p>
              <p className="text-indigo-200 text-[11px]">Kilid və Tarixçə</p>
            </div>
          </div>
        </div>

        <div className="order-1 lg:order-2 lg:col-span-5 p-6 sm:p-10 flex flex-col justify-center space-y-5 bg-white">
          <div>
            <h2 className="text-xl font-bold text-slate-900">
              {mode === 'login' ? 'Sistemə Giriş' : 'Yeni Qeydiyyat'}
            </h2>
            <p className="text-xs text-slate-500 mt-1">
              {mode === 'login' ? 'Hesabınızla daxil olub əsas menyuya keçin' : 'Vəzifənizi, mobil nömrənizi və məktəbinizi daxil edin'}
            </p>
          </div>

          <div className="grid grid-cols-2 bg-slate-100 p-1 rounded-xl">
            <button type="button" onClick={() => setMode('login')} className={`py-2 rounded-lg text-sm font-semibold transition flex items-center justify-center gap-1.5 ${mode === 'login' ? 'bg-white text-indigo-700 shadow-sm' : 'text-slate-600'}`}>
              <LogIn className="w-4 h-4" /> Daxil ol
            </button>
            <button type="button" onClick={() => setMode('register')} className={`py-2 rounded-lg text-sm font-semibold transition flex items-center justify-center gap-1.5 ${mode === 'register' ? 'bg-white text-indigo-700 shadow-sm' : 'text-slate-600'}`}>
              <UserPlus className="w-4 h-4" /> Qeydiyyat
            </button>
          </div>

          {error && <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 text-xs font-medium">{error}</div>}
          {message && <div className="p-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-700 text-xs font-medium">{message}</div>}

          <form onSubmit={handleSubmit} className="space-y-3.5">
            {mode === 'register' && (
              <>
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">Ad və Soyad</label>
                    <input type="text" required value={fullName} onChange={(e) => setFullName(e.target.value)} placeholder="Aynur Əliyeva" className="w-full text-sm border border-slate-300 rounded-xl px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">Vəzifə</label>
                    <select value={role} onChange={(e) => setRole(e.target.value)} className="w-full text-sm border border-slate-300 rounded-xl px-3 py-2 bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500">
                      <option value="teacher">Müəllim</option>
                      <option value="deputy">Müavin</option>
                      <option value="director">Direktor</option>
                    </select>
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Mobil nömrə</label>
                  <div className="relative">
                    <Phone className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                    <input type="tel" required value={phone} onChange={(e) => setPhone(e.target.value)} placeholder="+994 50 123 45 67" className="w-full text-sm border border-slate-300 rounded-xl pl-9 pr-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Məktəb</label>
                  <input disabled value="Quba şəhər Hikmət Hüseynov adına 4 nömrəli humanitar fənnlər təmayüllü məktəb-lisey" className="w-full text-xs border border-slate-200 bg-slate-50 text-slate-700 font-semibold rounded-xl px-3 py-2" />
                </div>
              </>
            )}

            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">E-poçt</label>
              <input type="email" required value={email} onChange={(e) => setEmail(e.target.value)} placeholder="ad@mekteb.az" className="w-full text-sm border border-slate-300 rounded-xl px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Şifrə</label>
              <input type="password" required minLength={6} value={password} onChange={(e) => setPassword(e.target.value)} placeholder="••••••••" className="w-full text-sm border border-slate-300 rounded-xl px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
            </div>

            <button type="submit" disabled={loading} className="w-full py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition shadow-sm disabled:opacity-50">
              {loading ? 'Gözləyin...' : mode === 'login' ? 'Sistemə Daxil Ol' : 'Qeydiyyatdan Keç'}
            </button>
          </form>

          <div className="pt-2 border-t border-slate-100 flex items-center gap-2 text-xs text-slate-500">
            <ShieldCheck className="w-4 h-4 text-emerald-600 shrink-0" />
            <span>Rəhbər, Direktor, Müavin və Müəllim girişləri tam qorunur.</span>
          </div>
        </div>
      </div>
    </div>
  );
}
