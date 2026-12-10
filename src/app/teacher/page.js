'use client';
export const dynamic = 'force-dynamic';
import { useEffect } from 'react';
import { useRouter } from 'next/navigation';
export default function RedirectToDashboard() {
  const router = useRouter();
  useEffect(() => { router.replace('/dashboard'); }, []);
  return <div className="min-h-screen flex items-center justify-center text-sm text-slate-500">Yönləndirilir...</div>;
}
