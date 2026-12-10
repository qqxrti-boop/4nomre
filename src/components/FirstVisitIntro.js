'use client';
import { useEffect, useState } from 'react';
import { BookOpen, Globe, Ruler, FlaskConical } from 'lucide-react';

export default function FirstVisitIntro() {
  const [show, setShow] = useState(false);
  const [fadeOut, setFadeOut] = useState(false);

  useEffect(() => {
    try {
      if (sessionStorage.getItem('ksq_intro_shown')) return;
      sessionStorage.setItem('ksq_intro_shown', '1');
    } catch (e) {}

    setShow(true);
    const t1 = setTimeout(() => setFadeOut(true), 1500);
    const t2 = setTimeout(() => setShow(false), 2000);
    return () => {
      clearTimeout(t1);
      clearTimeout(t2);
    };
  }, []);

  if (!show) return null;

  return (
    <div
      className={`fixed inset-0 z-50 flex flex-col items-center justify-center bg-gradient-to-br from-slate-50 via-indigo-50 to-emerald-50 transition-opacity duration-500 ${
        fadeOut ? 'opacity-0 pointer-events-none' : 'opacity-100'
      }`}
    >
      <style>{`
        @keyframes waveFloat {
          0%, 100% { transform: scale(0.88); opacity: 0.8; }
          50% { transform: scale(1.18); opacity: 1; }
        }
        .wave-item { animation: waveFloat 1.6s ease-in-out infinite; }
      `}</style>

      <div className="relative w-44 h-44 flex items-center justify-center">
        {/* Orbiting ring with 4 pulsing/waving school equipment icons */}
        <div className="absolute inset-0 rounded-full border-2 border-dashed border-indigo-200 animate-[spin_5s_linear_infinite]">
          {/* Top: Kimya qabı */}
          <div className="absolute -top-4 left-1/2 -translate-x-1/2 bg-white p-2 rounded-full shadow-md border border-emerald-200 text-emerald-600 wave-item">
            <FlaskConical className="w-5 h-5" />
          </div>
          {/* Right: Qlobus */}
          <div className="absolute top-1/2 -right-4 -translate-y-1/2 bg-white p-2 rounded-full shadow-md border border-sky-200 text-sky-600 wave-item" style={{ animationDelay: '0.4s' }}>
            <Globe className="w-5 h-5" />
          </div>
          {/* Bottom: Kitab */}
          <div className="absolute -bottom-4 left-1/2 -translate-x-1/2 bg-white p-2 rounded-full shadow-md border border-indigo-200 text-indigo-600 wave-item" style={{ animationDelay: '0.8s' }}>
            <BookOpen className="w-5 h-5" />
          </div>
          {/* Left: Xətkeş */}
          <div className="absolute top-1/2 -left-4 -translate-y-1/2 bg-white p-2 rounded-full shadow-md border border-amber-200 text-amber-600 wave-item" style={{ animationDelay: '1.2s' }}>
            <Ruler className="w-5 h-5" />
          </div>
        </div>

        {/* Center School Logo */}
        <div className="w-20 h-20 rounded-2xl bg-gradient-to-br from-indigo-600 to-slate-900 flex items-center justify-center shadow-xl border border-indigo-400/30">
          <svg viewBox="0 0 64 64" className="w-12 h-12" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M32 10L8 21L32 32L56 21L32 10Z" fill="#FBBF24" />
            <path d="M16 26V40C16 44.5 23 50 32 50C41 50 48 44.5 48 40V26L32 34L16 26Z" fill="#34D399" />
            <path d="M26 39L30 43L39 34" stroke="#0F172A" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </div>
      </div>

      <div className="mt-6 text-center">
        <h2 className="text-lg font-extrabold text-slate-900">Məktəb Qiymətləndirmə Portalı</h2>
        <p className="text-xs text-slate-500 mt-0.5">Şəffaf Qiymətləndirmə Sistemi</p>
      </div>
    </div>
  );
}
