'use client';

import React, { useState, useEffect } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabase';
import {
  Lock,
  Mail,
  Eye,
  EyeOff,
  Loader2,
  Calendar,
  ShieldCheck,
  AlertCircle,
} from 'lucide-react';

export default function LoginPage() {
  const router = useRouter();
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [loading, setLoading] = useState(false);
  const [checkingSession, setCheckingSession] = useState(true);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    const checkUser = async () => {
      const { data } = await supabase.auth.getSession();
      if (data.session) {
        router.replace('/');
      } else {
        setCheckingSession(false);
      }
    };
    checkUser();
  }, [router]);

  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);
    setLoading(true);

    const { error } = await supabase.auth.signInWithPassword({
      email: email.trim(),
      password,
    });

    if (error) {
      setErrorMsg('Email atau password tidak valid. Periksa kembali akun panitia.');
      setLoading(false);
      return;
    }

    router.replace('/');
    router.refresh();
  };

  if (checkingSession) {
    return (
      <div className="min-h-screen flex flex-col items-center justify-center bg-[#FFF8FA] gap-3 px-4">
        <Loader2 className="w-8 h-8 animate-spin text-[#7F1D1D]" />
        <p className="text-xs font-semibold tracking-widest uppercase text-[#7F1D1D]/75">
          Memeriksa Sesi Panitia...
        </p>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-[#FFF6F8] via-white to-[#FFF0F5] text-stone-800 selection:bg-[#F4A8BD]/40 selection:text-[#4A0404] flex flex-col justify-between relative overflow-x-clip">
      {/* Ornamen Grafis Latar Belakang */}
      <div
        aria-hidden="true"
        className="pointer-events-none fixed inset-0 overflow-hidden z-0"
      >
        <div
          className="absolute inset-0 opacity-45"
          style={{
            backgroundImage:
              'radial-gradient(#E11D48 1.15px, transparent 1.15px), radial-gradient(#F4A8BD 1px, transparent 1px)',
            backgroundSize: '28px 28px',
            backgroundPosition: '0 0, 14px 14px',
            maskImage:
              'radial-gradient(ellipse 80% 75% at 50% 50%, black 35%, transparent 100%)',
            WebkitMaskImage:
              'radial-gradient(ellipse 80% 75% at 50% 50%, black 35%, transparent 100%)',
          }}
        />

        <div className="absolute -top-28 -right-28 w-80 h-80 rounded-full bg-[#F4A8BD]/30 blur-3xl" />
        <div className="absolute -bottom-32 -left-24 w-80 h-80 rounded-full bg-[#E11D48]/12 blur-3xl" />

        <svg
          className="hidden sm:block absolute -top-12 -left-12 w-72 h-72 text-[#E11D48]/12"
          viewBox="0 0 240 240"
          fill="none"
        >
          <circle cx="90" cy="90" r="88" stroke="currentColor" strokeWidth="1.2" />
          <circle
            cx="90"
            cy="90"
            r="68"
            stroke="currentColor"
            strokeWidth="1"
            strokeDasharray="5 5"
          />
          <circle cx="90" cy="90" r="46" stroke="currentColor" strokeWidth="1.2" />
          <line x1="0" y1="90" x2="190" y2="90" stroke="currentColor" strokeWidth="0.9" />
          <line x1="90" y1="0" x2="90" y2="190" stroke="currentColor" strokeWidth="0.9" />
        </svg>

        <svg
          className="hidden sm:block absolute -bottom-14 -right-14 w-80 h-80 text-[#7F1D1D]/12"
          viewBox="0 0 260 260"
          fill="none"
        >
          <rect
            x="65"
            y="65"
            width="130"
            height="130"
            rx="24"
            transform="rotate(45 130 130)"
            stroke="currentColor"
            strokeWidth="1.2"
          />
          <rect
            x="83"
            y="83"
            width="94"
            height="94"
            rx="16"
            transform="rotate(45 130 130)"
            stroke="currentColor"
            strokeWidth="1"
            strokeDasharray="6 6"
          />
          <circle cx="130" cy="130" r="26" stroke="currentColor" strokeWidth="1.2" />
        </svg>
      </div>

      {/* Garis Aksen Atas */}
      <div className="h-1.5 w-full bg-gradient-to-r from-[#4A0404] via-[#7F1D1D] via-[#B82548] to-[#F4A8BD] relative z-10" />

      <main className="flex-1 flex items-center justify-center px-4 py-8 sm:py-12 relative z-10">
        {/* Card Utama dengan Efek Kedalaman & Kilau Halus */}
        <div className="group/card w-full max-w-4xl grid grid-cols-1 lg:grid-cols-12 rounded-3xl bg-white/95 backdrop-blur-md border border-[#F4A8BD]/90 ring-1 ring-[#4A0404]/10 shadow-[0_24px_60px_-15px_rgba(74,4,4,0.16)] hover:shadow-[0_28px_70px_-14px_rgba(159,18,57,0.22)] hover:border-[#B82548]/70 transition-all duration-300 overflow-hidden relative">
          <div
            aria-hidden="true"
            className="pointer-events-none absolute inset-x-0 top-0 h-1 bg-gradient-to-r from-[#4A0404] via-[#E11D48] to-[#F4A8BD] z-20"
          />

          {/* Panel Kiri: Identitas Acara */}
          <div className="hidden lg:flex lg:col-span-6 flex-col justify-between p-8 xl:p-10 bg-gradient-to-br from-[#4A0404] via-[#6B0F1A] to-[#881337] text-white relative overflow-hidden">
            {/* Ornamen Geometris Halus pada Panel */}
            <div
              aria-hidden="true"
              className="pointer-events-none absolute -right-16 -top-16 w-56 h-56 rounded-full border border-white/15 bg-white/5 transition-transform duration-500 group-hover/card:scale-105"
            />
            <div
              aria-hidden="true"
              className="pointer-events-none absolute -right-8 -top-8 w-40 h-40 rounded-full border border-[#F4A8BD]/25"
            />
            <div
              aria-hidden="true"
              className="pointer-events-none absolute -left-20 -bottom-20 w-64 h-64 rounded-full border border-[#F4A8BD]/20 bg-[#F4A8BD]/5 transition-transform duration-500 group-hover/card:scale-105"
            />

            <div className="relative z-10 space-y-5">
              <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-white/10 border border-white/20 text-[11px] font-semibold tracking-wider uppercase text-[#FDE0E8]">
                <span>Buku Tamu Digital</span>
              </div>

              <div className="space-y-2">
                <p className="text-xs uppercase tracking-[0.22em] text-[#F4A8BD] font-semibold">
                  The Wedding Of
                </p>
                <h2 className="text-3xl font-bold leading-tight tracking-tight">
                  Lucky Tiyas Nugroho
                  <span className="block text-xl font-normal text-[#F4A8BD] my-1">&</span>
                  Ananda Martha Aulia
                </h2>
              </div>

              <div className="w-14 h-0.5 bg-gradient-to-r from-[#F4A8BD] to-transparent rounded-full" />
            </div>

            <div className="relative z-10 space-y-3 pt-8 border-t border-white/15 text-xs text-rose-100">
              <div className="flex items-center gap-2.5">
                <Calendar className="w-4 h-4 text-[#F4A8BD] shrink-0" />
                <span>Minggu, 6 Desember 2026</span>
              </div>
              <div className="flex items-center gap-2.5">
                <span className="w-2 h-2 rounded-full bg-[#22C55E] animate-pulse ml-1 mr-0.5 shrink-0" />
                <span>Status kehadiran realtime aktif</span>
              </div>
            </div>
          </div>

          {/* Panel Kanan: Form Login Panitia */}
          <div className="lg:col-span-6 p-6 sm:p-8 xl:p-10 flex flex-col justify-center bg-gradient-to-b from-white via-white to-[#FFF9FB]/80">
            {/* Header Acara Versi Mobile / Tablet */}
            <div className="lg:hidden text-center mb-6 pb-5 border-b border-[#F4A8BD]/70">
              <p className="text-[11px] font-bold uppercase tracking-[0.2em] text-[#B82548]">
                Buku Tamu Digital
              </p>
              <h1 className="text-xl sm:text-2xl font-bold text-[#4A0404] mt-1 leading-snug">
                Lucky Tiyas Nugroho & Ananda Martha Aulia
              </h1>
              <div className="inline-flex items-center gap-1.5 mt-2.5 px-3 py-1 rounded-full bg-[#FFF5F8] border border-[#F4A8BD] text-xs font-medium text-[#7F1D1D] shadow-2xs">
                <Calendar className="w-3.5 h-3.5 text-[#E11D48]" />
                <span>6 Desember 2026</span>
              </div>
            </div>

            {/* Judul Form */}
            <div className="mb-6">
              <p className="text-[11px] font-bold uppercase tracking-[0.18em] text-[#B82548] mb-1">
                Akses Panitia
              </p>
              <h2 className="text-xl sm:text-2xl font-bold text-[#4A0404]">
                Masuk ke Dashboard
              </h2>
              <p className="text-xs sm:text-sm text-stone-500 mt-1">
                Gunakan email dan password akun panitia terdaftar.
              </p>
            </div>

            {/* Pesan Error */}
            {errorMsg && (
              <div
                role="alert"
                className="mb-5 p-3.5 rounded-xl bg-red-50 border border-red-200 text-xs sm:text-sm text-red-700 flex items-start gap-2.5 shadow-2xs"
              >
                <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                <span className="leading-snug">{errorMsg}</span>
              </div>
            )}

            {/* Form Login */}
            <form onSubmit={handleLogin} className="space-y-4">
              <div>
                <label
                  htmlFor="login-email"
                  className="block text-xs font-semibold uppercase tracking-wider text-[#4A0404] mb-1.5"
                >
                  Email Panitia
                </label>
                <div className="relative">
                  <Mail className="w-4 h-4 text-[#B82548]/80 absolute left-3.5 top-1/2 -translate-y-1/2" />
                  <input
                    id="login-email"
                    type="email"
                    autoComplete="email"
                    required
                    value={email}
                    onChange={(e) => setEmail(e.target.value)}
                    placeholder="Masukkan email panitia"
                    className="w-full pl-10 pr-4 py-2.5 text-sm bg-white border border-[#F4A8BD] rounded-xl shadow-2xs focus:outline-none focus:ring-2 focus:ring-[#F43F5E] focus:border-[#E11D48] text-stone-800 placeholder:text-stone-400 transition"
                  />
                </div>
              </div>

              <div>
                <label
                  htmlFor="login-password"
                  className="block text-xs font-semibold uppercase tracking-wider text-[#4A0404] mb-1.5"
                >
                  Password
                </label>
                <div className="relative">
                  <Lock className="w-4 h-4 text-[#B82548]/80 absolute left-3.5 top-1/2 -translate-y-1/2" />
                  <input
                    id="login-password"
                    type={showPassword ? 'text' : 'password'}
                    autoComplete="current-password"
                    required
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder="Masukkan password"
                    className="w-full pl-10 pr-11 py-2.5 text-sm bg-white border border-[#F4A8BD] rounded-xl shadow-2xs focus:outline-none focus:ring-2 focus:ring-[#F43F5E] focus:border-[#E11D48] text-stone-800 placeholder:text-stone-400 transition"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword(!showPassword)}
                    className="text-[#7F1D1D]/70 hover:text-[#4A0404] absolute right-3 top-1/2 -translate-y-1/2 p-1 rounded-lg transition cursor-pointer"
                    aria-label="Tampilkan atau sembunyikan password"
                  >
                    {showPassword ? (
                      <EyeOff className="w-4 h-4" />
                    ) : (
                      <Eye className="w-4 h-4" />
                    )}
                  </button>
                </div>
              </div>

              <button
                type="submit"
                disabled={loading}
                className="w-full mt-2 py-3 px-4 bg-[#E11D48] hover:bg-[#BE123C] disabled:bg-[#E11D48]/60 text-white font-semibold rounded-xl text-sm shadow-md shadow-[#E11D48]/20 hover:shadow-lg hover:shadow-[#BE123C]/25 active:scale-[0.99] transition-all flex items-center justify-center gap-2 cursor-pointer"
              >
                {loading ? (
                  <>
                    <Loader2 className="w-4 h-4 animate-spin" />
                    <span>Memproses masuk...</span>
                  </>
                ) : (
                  <span>Masuk ke Dashboard</span>
                )}
              </button>
            </form>

            <div className="mt-6 pt-4 border-t border-[#F4A8BD]/65 flex items-center justify-center gap-2 text-[11px] text-[#7F1D1D]/80">
              <ShieldCheck className="w-4 h-4 text-[#00A859] shrink-0" />
              <span>Khusus panitia registrasi acara</span>
            </div>
          </div>
        </div>
      </main>

      <footer className="py-3.5 px-4 text-center text-[11px] text-[#7F1D1D]/75 relative z-10">
        Lucky Tiyas Nugroho & Ananda Martha Aulia • 6 Desember 2026
      </footer>
    </div>
  );
}