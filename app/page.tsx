'use client';

import React, { useState, useEffect, useMemo, useRef } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import { supabase, Guest } from '@/lib/supabase';
import {
  Search,
  UserPlus,
  FileSpreadsheet,
  Download,
  LogOut,
  CheckCircle2,
  Clock,
  Edit3,
  Trash2,
  X,
  Users,
  Loader2,
  AlertCircle,
  Sparkles,
  Check,
  Filter,
  RotateCcw,
  ChevronDown,
  FileText,
} from 'lucide-react';

const DEFAULT_RELASI_OPTIONS = [
  'Keluarga wanita',
  'Keluarga pria',
  'Teman lucky',
  'Teman nanda',
];

const SOUVENIR_CODES = ['Kode A', 'Kode B'] as const;

function formatSouvenirValue(raw: string): string {
  const clean = raw.trim();
  if (!clean || clean === '-') return '';

  const normalized = clean.toLowerCase();
  if (
    normalized === 'a' ||
    normalized === 'kode a' ||
    normalized.startsWith('kode a ') ||
    normalized.startsWith('kode a(') ||
    normalized.includes('botol')
  ) {
    return 'Kode A';
  }

  if (
    normalized === 'b' ||
    normalized === 'kode b' ||
    normalized.startsWith('kode b ') ||
    normalized.startsWith('kode b(') ||
    normalized.includes('parutan') ||
    normalized.includes('kelapa')
  ) {
    return 'Kode B';
  }

  return clean;
}

function formatRelasiValue(raw: string): string {
  const clean = raw.trim().replace(/\s+/g, ' ');
  if (!clean || clean === '-') return '';

  const normalized = clean.toLowerCase();
  if (normalized === 'temen lucky') {
    return 'Teman lucky';
  }

  const matchedDefault = DEFAULT_RELASI_OPTIONS.find(
    (opt) => opt.toLowerCase() === normalized
  );
  return matchedDefault || clean;
}

function formatInfoVipValue(raw: string): string {
  const clean = raw.trim();
  if (!clean || clean === '-') return '';

  const upper = clean.toUpperCase();
  if (['VIP', 'YA', 'YES', 'TRUE', '1', 'V'].includes(upper)) {
    return 'VIP';
  }
  if (['NON', 'NO', 'FALSE', '0', 'TIDAK'].includes(upper)) {
    return 'NON';
  }
  return clean;
}

interface GuestFormState {
  nama: string;
  souvenir: string;
  info: string;
  relasi: string;
  keterangan: boolean;
}

const emptyForm: GuestFormState = {
  nama: '',
  souvenir: '',
  info: '',
  relasi: '',
  keterangan: false,
};

function pickColumnValue(row: Record<string, unknown>, candidates: string[]): string {
  const normalizedEntries = Object.entries(row).map(([k, v]) => [
    k.trim().toLowerCase(),
    v,
  ]);

  for (const candidate of candidates) {
    const target = candidate.trim().toLowerCase();
    const found = normalizedEntries.find(([key]) => key === target);
    if (found && found[1] !== undefined && found[1] !== null) {
      const strVal = String(found[1]).trim();
      if (strVal !== '') return strVal;
    }
  }
  return '';
}

function parseChecklistStatus(raw: string): boolean {
  const clean = raw.trim().toLowerCase();
  return ['1', 'true', 'ya', 'yes', 'hadir', 'v', '✓', '✔', 'check', 'checked', 'x'].includes(
    clean
  );
}

export default function BukuTamuPage() {
  const router = useRouter();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const exportMenuRef = useRef<HTMLDivElement | null>(null);

  const [userEmail, setUserEmail] = useState<string | null>(null);
  const [checkingAuth, setCheckingAuth] = useState(true);
  const [guests, setGuests] = useState<Guest[]>([]);
  const [loadingGuests, setLoadingGuests] = useState(false);

  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | 'hadir' | 'belum'>('all');
  const [relasiFilter, setRelasiFilter] = useState<string>('all');
  const [infoFilter, setInfoFilter] = useState<string>('all');
  const [souvenirFilter, setSouvenirFilter] = useState<string>('all');

  const [confirmGuest, setConfirmGuest] = useState<Guest | null>(null);
  const [confirmLoading, setConfirmLoading] = useState(false);

  const [isFormModalOpen, setIsFormModalOpen] = useState(false);
  const [editingGuest, setEditingGuest] = useState<Guest | null>(null);
  const [formState, setFormState] = useState<GuestFormState>(emptyForm);
  const [savingForm, setSavingForm] = useState(false);

  const [deletingGuest, setDeletingGuest] = useState<Guest | null>(null);
  const [deletingLoading, setDeletingLoading] = useState(false);

  const [importing, setImporting] = useState(false);
  const [exportMenuOpen, setExportMenuOpen] = useState(false);
  const [toast, setToast] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  const showToast = (type: 'success' | 'error', text: string) => {
    setToast({ type, text });
    setTimeout(() => {
      setToast((prev) => (prev?.text === text ? null : prev));
    }, 4000);
  };

  useEffect(() => {
    const handleOutsideClick = (event: MouseEvent) => {
      if (exportMenuRef.current && !exportMenuRef.current.contains(event.target as Node)) {
        setExportMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  const ensureAuthenticated = async (): Promise<boolean> => {
    const { data, error } = await supabase.auth.getSession();
    if (error || !data.session) {
      showToast(
        'error',
        'Sesi login berakhir atau belum terbaca. Mengarahkan ke halaman login...'
      );
      router.replace('/login');
      return false;
    }
    return true;
  };

  const fetchGuests = async () => {
    setLoadingGuests(true);
    const { data, error } = await supabase
      .from('guests')
      .select('*')
      .order('created_at', { ascending: false })
      .order('id', { ascending: false });

    if (error) {
      showToast('error', `Gagal memuat data tamu: ${error.message}`);
    } else if (data) {
      setGuests(data as Guest[]);
    }
    setLoadingGuests(false);
  };

  useEffect(() => {
    let isMounted = true;
    let channel: ReturnType<typeof supabase.channel> | null = null;

    const init = async () => {
      const { data } = await supabase.auth.getSession();
      if (!isMounted) return;

      if (!data.session) {
        router.replace('/login');
        return;
      }

      setUserEmail(data.session.user.email ?? 'Panitia');
      setCheckingAuth(false);
      await fetchGuests();

      channel = supabase
        .channel('guests-realtime-channel')
        .on(
          'postgres_changes',
          { event: '*', schema: 'public', table: 'guests' },
          (payload) => {
            if (!isMounted) return;
            if (payload.eventType === 'UPDATE' && payload.new) {
              const updated = payload.new as Guest;
              setGuests((prev) =>
                prev.map((g) => (g.id === updated.id ? { ...g, ...updated } : g))
              );
            } else if (payload.eventType === 'INSERT' && payload.new) {
              const inserted = payload.new as Guest;
              setGuests((prev) => {
                if (prev.some((g) => g.id === inserted.id)) return prev;
                return [inserted, ...prev];
              });
            } else if (payload.eventType === 'DELETE' && payload.old) {
              const deleted = payload.old as { id: string | number };
              setGuests((prev) => prev.filter((g) => g.id !== deleted.id));
            }
          }
        )
        .subscribe();
    };

    init();

    return () => {
      isMounted = false;
      if (channel) {
        supabase.removeChannel(channel);
      }
    };
  }, [router]);

  const handleLogout = async () => {
    await supabase.auth.signOut();
    router.replace('/login');
  };

  const uniqueRelasi = useMemo(() => {
    const map = new Map<string, string>();
    DEFAULT_RELASI_OPTIONS.forEach((opt) => {
      map.set(opt.toLowerCase(), opt);
    });
    guests.forEach((g) => {
      const formatted = formatRelasiValue(g.relasi || '');
      if (formatted) {
        const key = formatted.toLowerCase();
        if (!map.has(key)) {
          map.set(key, formatted);
        }
      }
    });
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b, 'id'));
  }, [guests]);

  const uniqueInfo = useMemo(() => {
    const map = new Map<string, string>([
      ['vip', 'VIP'],
      ['non', 'NON'],
    ]);
    guests.forEach((g) => {
      const formatted = formatInfoVipValue(g.info || '');
      if (formatted) {
        const key = formatted.toLowerCase();
        if (!map.has(key)) {
          map.set(key, formatted);
        }
      }
    });
    return Array.from(map.values());
  }, [guests]);

  const uniqueSouvenir = useMemo(() => {
    const map = new Map<string, string>();
    SOUVENIR_CODES.forEach((s) => {
      map.set(s.toLowerCase(), s);
    });
    guests.forEach((g) => {
      const formatted = formatSouvenirValue(g.souvenir || '');
      if (formatted) {
        const key = formatted.toLowerCase();
        if (!map.has(key)) {
          map.set(key, formatted);
        }
      }
    });
    return Array.from(map.values());
  }, [guests]);

  const stats = useMemo(() => {
    const total = guests.length;
    const hadir = guests.filter((g) => Boolean(g.keterangan)).length;
    const belum = total - hadir;
    const persentase = total > 0 ? Math.round((hadir / total) * 100) : 0;
    return { total, hadir, belum, persentase };
  }, [guests]);

  const hasActiveFilter =
    searchQuery.trim() !== '' ||
    statusFilter !== 'all' ||
    relasiFilter !== 'all' ||
    infoFilter !== 'all' ||
    souvenirFilter !== 'all';

  const resetFilters = () => {
    setSearchQuery('');
    setStatusFilter('all');
    setRelasiFilter('all');
    setInfoFilter('all');
    setSouvenirFilter('all');
  };

  const filteredGuests = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return guests.filter((g) => {
      const infoLabel = formatInfoVipValue(g.info || '');
      const souvenirLabel = formatSouvenirValue(g.souvenir || '');
      const relasiLabel = formatRelasiValue(g.relasi || '');
      const isHadir = Boolean(g.keterangan);

      const matchSearch =
        !q ||
        (g.nama || '').toLowerCase().includes(q) ||
        relasiLabel.toLowerCase().includes(q) ||
        souvenirLabel.toLowerCase().includes(q) ||
        infoLabel.toLowerCase().includes(q);

      const matchStatus =
        statusFilter === 'all' ||
        (statusFilter === 'hadir' && isHadir) ||
        (statusFilter === 'belum' && !isHadir);

      const matchRelasi =
        relasiFilter === 'all' ||
        relasiLabel.toLowerCase() === relasiFilter.toLowerCase();

      const matchInfo =
        infoFilter === 'all' || infoLabel.toLowerCase() === infoFilter.toLowerCase();

      const matchSouvenir =
        souvenirFilter === 'all' ||
        souvenirLabel.toLowerCase() === souvenirFilter.toLowerCase();

      return matchSearch && matchStatus && matchRelasi && matchInfo && matchSouvenir;
    });
  }, [guests, searchQuery, statusFilter, relasiFilter, infoFilter, souvenirFilter]);

  const handleConfirmAttendance = async (targetKeterangan: boolean) => {
    if (!confirmGuest) return;
    setConfirmLoading(true);

    const ok = await ensureAuthenticated();
    if (!ok) {
      setConfirmLoading(false);
      return;
    }

    const payload = {
      keterangan: targetKeterangan,
      waktu: targetKeterangan ? new Date().toISOString() : null,
    };

    const { error } = await supabase
      .from('guests')
      .update(payload)
      .eq('id', confirmGuest.id);

    setConfirmLoading(false);

    if (error) {
      showToast('error', `Gagal memperbarui kehadiran: ${error.message}`);
      return;
    }

    setGuests((prev) =>
      prev.map((item) =>
        item.id === confirmGuest.id
          ? { ...item, keterangan: payload.keterangan, waktu: payload.waktu }
          : item
      )
    );

    showToast(
      'success',
      targetKeterangan
        ? `${confirmGuest.nama} dikonfirmasi HADIR.`
        : `Status hadir ${confirmGuest.nama} dibatalkan.`
    );
    setConfirmGuest(null);
  };

  const openAddModal = () => {
    setEditingGuest(null);
    setFormState({
      ...emptyForm,
      relasi: relasiFilter !== 'all' ? formatRelasiValue(relasiFilter) : '',
      info: infoFilter !== 'all' ? formatInfoVipValue(infoFilter) : '',
      souvenir: souvenirFilter !== 'all' ? formatSouvenirValue(souvenirFilter) : '',
    });
    setIsFormModalOpen(true);
  };

  const openEditModal = (guest: Guest) => {
    setEditingGuest(guest);
    setFormState({
      nama: guest.nama || '',
      souvenir: formatSouvenirValue(guest.souvenir || ''),
      info: formatInfoVipValue(guest.info || ''),
      relasi: formatRelasiValue(guest.relasi || ''),
      keterangan: Boolean(guest.keterangan),
    });
    setIsFormModalOpen(true);
  };

  const handleSaveForm = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanNama = formState.nama.trim();
    if (!cleanNama) {
      showToast('error', 'Nama tamu wajib diisi.');
      return;
    }

    setSavingForm(true);

    const ok = await ensureAuthenticated();
    if (!ok) {
      setSavingForm(false);
      return;
    }

    const cleanSouvenir = formatSouvenirValue(formState.souvenir);
    const cleanInfo = formatInfoVipValue(formState.info);
    const cleanRelasi = formatRelasiValue(formState.relasi);

    if (editingGuest) {
      const nextWaktu = formState.keterangan
        ? editingGuest.waktu || new Date().toISOString()
        : null;

      const { error } = await supabase
        .from('guests')
        .update({
          nama: cleanNama,
          souvenir: cleanSouvenir,
          info: cleanInfo,
          relasi: cleanRelasi,
          keterangan: formState.keterangan,
          waktu: nextWaktu,
        })
        .eq('id', editingGuest.id);

      setSavingForm(false);

      if (error) {
        showToast('error', `Gagal mengedit tamu: ${error.message}`);
        return;
      }

      setGuests((prev) =>
        prev.map((item) =>
          item.id === editingGuest.id
            ? {
                ...item,
                nama: cleanNama,
                souvenir: cleanSouvenir,
                info: cleanInfo,
                relasi: cleanRelasi,
                keterangan: formState.keterangan,
                waktu: nextWaktu,
              }
            : item
        )
      );
      showToast('success', `Data tamu "${cleanNama}" berhasil diperbarui.`);
      setIsFormModalOpen(false);
    } else {
      const { data: insertedRows, error } = await supabase
        .from('guests')
        .insert({
          nama: cleanNama,
          souvenir: cleanSouvenir,
          info: cleanInfo,
          relasi: cleanRelasi,
          keterangan: formState.keterangan,
          waktu: formState.keterangan ? new Date().toISOString() : null,
        })
        .select();

      setSavingForm(false);

      if (error) {
        showToast('error', `Gagal menambah tamu: ${error.message}`);
        return;
      }

      if (insertedRows && insertedRows.length > 0) {
        const created = insertedRows[0] as Guest;
        setGuests((prev) => {
          if (prev.some((g) => g.id === created.id)) return prev;
          return [created, ...prev];
        });
      } else {
        await fetchGuests();
      }

      showToast('success', `Tamu "${cleanNama}" berhasil ditambahkan.`);
      setIsFormModalOpen(false);
    }
  };

  const handleDeleteGuest = async () => {
    if (!deletingGuest) return;
    setDeletingLoading(true);

    const ok = await ensureAuthenticated();
    if (!ok) {
      setDeletingLoading(false);
      return;
    }

    const { error } = await supabase
      .from('guests')
      .delete()
      .eq('id', deletingGuest.id);

    setDeletingLoading(false);

    if (error) {
      showToast('error', `Gagal menghapus tamu: ${error.message}`);
      return;
    }

    setGuests((prev) => prev.filter((g) => g.id !== deletingGuest.id));
    showToast('success', `Tamu "${deletingGuest.nama}" telah dihapus.`);
    setDeletingGuest(null);
  };

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setImporting(true);
    try {
      const ok = await ensureAuthenticated();
      if (!ok) {
        setImporting(false);
        e.target.value = '';
        return;
      }

      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(worksheet, {
        defval: '',
      });

      const preparedRows = rows
        .map((row) => {
          const nama = pickColumnValue(row, ['nama', 'nama tamu', 'guest', 'name']);
          if (!nama) return null;

          const checklistRaw = pickColumnValue(row, [
            'keterangan',
            'checklist',
            'status',
            'hadir',
            'kehadiran',
            'check',
          ]);
          const isHadir = parseChecklistStatus(checklistRaw);

          const souvenirRaw = pickColumnValue(row, [
            'souvenir',
            'suvenir',
            'kode souvenir',
            'merchandise',
            'gift',
          ]);
          const souvenir = formatSouvenirValue(souvenirRaw);

          const infoRaw = pickColumnValue(row, [
            'info',
            'vip',
            'vip / non',
            'undangan',
            'jenis undangan',
          ]);
          const info = formatInfoVipValue(infoRaw);

          const relasiRaw = pickColumnValue(row, [
            'relasi',
            'kategori',
            'pihak',
            'hubungan',
            'group',
          ]);
          const relasi = formatRelasiValue(relasiRaw);

          return {
            nama,
            souvenir,
            info,
            relasi,
            keterangan: isHadir,
            waktu: isHadir ? new Date().toISOString() : null,
          };
        })
        .filter((item): item is NonNullable<typeof item> => item !== null);

      if (preparedRows.length === 0) {
        showToast(
          'error',
          'Tidak ada baris data tamu valid ditemukan. Pastikan ada kolom "Nama".'
        );
        setImporting(false);
        e.target.value = '';
        return;
      }

      const batchSize = 200;
      for (let i = 0; i < preparedRows.length; i += batchSize) {
        const chunk = preparedRows.slice(i, i + batchSize);
        const { error } = await supabase.from('guests').insert(chunk);
        if (error) {
          throw new Error(error.message);
        }
      }

      showToast(
        'success',
        `Berhasil mengimpor ${preparedRows.length} data tamu ke database.`
      );
      await fetchGuests();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Terjadi kesalahan saat membaca file.';
      showToast('error', `Import gagal: ${msg}`);
    } finally {
      setImporting(false);
      e.target.value = '';
    }
  };

  const rowsToExport = useMemo(() => {
    return (hasActiveFilter ? filteredGuests : guests).map((g, index) => {
      const isHadir = Boolean(g.keterangan);
      return {
        no: index + 1,
        nama: (g.nama || '').trim() || '-',
        relasi: formatRelasiValue(g.relasi || '') || '-',
        info: formatInfoVipValue(g.info || '') || '-',
        souvenir: formatSouvenirValue(g.souvenir || '') || '-',
        keterangan: isHadir ? 'Hadir' : 'Belum Hadir',
        waktuHadir: g.waktu
          ? new Date(g.waktu).toLocaleString('id-ID', {
              dateStyle: 'medium',
              timeStyle: 'short',
            })
          : '-',
      };
    });
  }, [filteredGuests, guests, hasActiveFilter]);

  const exportStats = useMemo(() => {
    const total = rowsToExport.length;
    const hadir = rowsToExport.filter((r) => r.keterangan === 'Hadir').length;
    const belum = total - hadir;
    const persen = total > 0 ? Math.round((hadir / total) * 100) : 0;
    return { total, hadir, belum, persen };
  }, [rowsToExport]);

  const handleExportExcel = () => {
    setExportMenuOpen(false);
    if (rowsToExport.length === 0) {
      showToast('error', 'Belum ada data tamu untuk di-export.');
      return;
    }

    const nowLabel = new Date().toLocaleString('id-ID', {
      dateStyle: 'full',
      timeStyle: 'short',
    });

    const sheetRows: (string | number)[][] = [
      ['LAPORAN BUKU TAMU PERNIKAHAN'],
      ['Lucky Tiyas Nugroho & Ananda Martha Aulia'],
      [`Dicetak pada: ${nowLabel}`],
      [],
      ['Ringkasan', 'Jumlah'],
      ['Total Data Dilaporkan', exportStats.total],
      ['Sudah Hadir', `${exportStats.hadir} (${exportStats.persen}%)`],
      ['Belum Hadir', exportStats.belum],
      [],
      ['No', 'Nama', 'Relasi', 'Info', 'Souvenir', 'Keterangan', 'Waktu Hadir'],
      ...rowsToExport.map((r) => [
        r.no,
        r.nama,
        r.relasi,
        r.info,
        r.souvenir,
        r.keterangan,
        r.waktuHadir,
      ]),
    ];

    const worksheet = XLSX.utils.aoa_to_sheet(sheetRows);
    worksheet['!cols'] = [
      { wch: 6 },
      { wch: 28 },
      { wch: 22 },
      { wch: 12 },
      { wch: 16 },
      { wch: 16 },
      { wch: 24 },
    ];
    worksheet['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 6 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 6 } },
      { s: { r: 2, c: 0 }, e: { r: 2, c: 6 } },
    ];

    const todayStr = new Date().toISOString().slice(0, 10);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Laporan Buku Tamu');
    XLSX.writeFile(workbook, `Laporan_Buku_Tamu_Lucky_Ananda_${todayStr}.xlsx`);
    showToast('success', 'Laporan Excel (.xlsx) berhasil diunduh.');
  };

  const handleExportPdf = () => {
    setExportMenuOpen(false);
    if (rowsToExport.length === 0) {
      showToast('error', 'Belum ada data tamu untuk di-export ke PDF.');
      return;
    }

    const doc = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'a4',
    });

    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const marginX = 14;
    const contentWidth = pageWidth - marginX * 2;

    const now = new Date();
    const nowLabel = now.toLocaleString('id-ID', {
      dateStyle: 'full',
      timeStyle: 'short',
    });
    const dateStamp = now.toLocaleDateString('id-ID', {
      day: '2-digit',
      month: 'long',
      year: 'numeric',
    });

    const vipCount = rowsToExport.filter((r) => r.info === 'VIP').length;
    const scopeLabel = hasActiveFilter
      ? 'Data Terfilter (Sesuai Pencarian / Filter Aktif)'
      : 'Seluruh Daftar Tamu Terdaftar';

    doc.setFillColor(59, 10, 18);
    doc.rect(0, 0, pageWidth, 36, 'F');

    doc.setFillColor(225, 29, 72);
    doc.rect(0, 36, pageWidth, 1.6, 'F');
    doc.setFillColor(244, 168, 189);
    doc.rect(0, 37.6, pageWidth, 0.7, 'F');

    doc.setFillColor(92, 18, 30);
    doc.roundedRect(pageWidth - marginX - 58, 8, 58, 6.5, 1.5, 1.5, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(254, 205, 211);
    doc.text('LAPORAN RESMI BUKU TAMU', pageWidth - marginX - 29, 12.2, {
      align: 'center',
    });

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(15.5);
    doc.setTextColor(255, 255, 255);
    doc.text('Lucky Tiyas Nugroho & Ananda Martha Aulia', marginX, 14.5);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    doc.setTextColor(253, 224, 232);
    doc.text(`Cakupan: ${scopeLabel}`, marginX, 22);

    doc.setFontSize(8.2);
    doc.setTextColor(249, 168, 212);
    doc.text(`Dicetak pada: ${nowLabel}`, marginX, 28.5);
    doc.text(`VIP: ${vipCount} Tamu`, pageWidth - marginX, 28.5, { align: 'right' });

    const cardY = 43;
    const cardH = 19;
    const gap = 3.5;
    const cardW = (contentWidth - gap * 2) / 3;

    doc.setFillColor(255, 247, 250);
    doc.setDrawColor(244, 168, 189);
    doc.setLineWidth(0.35);
    doc.roundedRect(marginX, cardY, cardW, cardH, 2.5, 2.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(136, 19, 55);
    doc.text('TOTAL UNDANGAN', marginX + 4, cardY + 5.5);

    doc.setFontSize(13);
    doc.setTextColor(59, 10, 18);
    doc.text(`${exportStats.total}`, marginX + 4, cardY + 13.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(127, 29, 29);
    doc.text('tamu tercatat', marginX + 17, cardY + 13.2);

    const c2X = marginX + cardW + gap;
    doc.setFillColor(240, 253, 244);
    doc.setDrawColor(134, 239, 172);
    doc.roundedRect(c2X, cardY, cardW, cardH, 2.5, 2.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(21, 128, 61);
    doc.text('SUDAH HADIR', c2X + 4, cardY + 5.5);
    doc.text(`${exportStats.persen}%`, c2X + cardW - 4, cardY + 5.5, { align: 'right' });

    doc.setFontSize(13);
    doc.setTextColor(20, 83, 45);
    doc.text(`${exportStats.hadir}`, c2X + 4, cardY + 12.2);

    const barX = c2X + 4;
    const barY = cardY + 14.8;
    const barW = cardW - 8;
    const barH = 1.8;
    doc.setFillColor(220, 252, 231);
    doc.roundedRect(barX, barY, barW, barH, 0.9, 0.9, 'F');
    const fillW = Math.max(0, Math.min(barW, (barW * exportStats.persen) / 100));
    if (fillW > 0) {
      doc.setFillColor(22, 163, 74);
      doc.roundedRect(barX, barY, fillW, barH, 0.9, 0.9, 'F');
    }

    const c3X = marginX + (cardW + gap) * 2;
    doc.setFillColor(255, 251, 235);
    doc.setDrawColor(252, 211, 77);
    doc.roundedRect(c3X, cardY, cardW, cardH, 2.5, 2.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(146, 64, 14);
    doc.text('BELUM HADIR', c3X + 4, cardY + 5.5);

    doc.setFontSize(13);
    doc.setTextColor(120, 53, 15);
    doc.text(`${exportStats.belum}`, c3X + 4, cardY + 13.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(146, 64, 14);
    doc.text('menunggu konfirmasi', c3X + 17, cardY + 13.2);

    const tableTitleY = cardY + cardH + 6.5;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(59, 10, 18);
    doc.text('Rincian Daftar Tamu & Status Kehadiran', marginX, tableTitleY);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(120, 113, 108);
    doc.text(`Total baris: ${rowsToExport.length}`, pageWidth - marginX, tableTitleY, {
      align: 'right',
    });

    const tableBody = rowsToExport.map((r) => [
      String(r.no),
      r.nama,
      r.relasi,
      r.info,
      r.souvenir,
      r.keterangan,
      r.waktuHadir,
    ]);

    autoTable(doc, {
      startY: tableTitleY + 2.5,
      head: [['No', 'Nama Tamu', 'Relasi', 'Info', 'Souvenir', 'Keterangan', 'Waktu Hadir']],
      body: tableBody,
      theme: 'grid',
      margin: { left: marginX, right: marginX, top: 18, bottom: 16 },
      styles: {
        font: 'helvetica',
        fontSize: 8.3,
        cellPadding: { top: 2.6, bottom: 2.6, left: 2.5, right: 2.5 },
        textColor: [41, 37, 36],
        lineColor: [249, 204, 218],
        lineWidth: 0.2,
        valign: 'middle',
        overflow: 'linebreak',
      },
      headStyles: {
        fillColor: [136, 19, 55],
        textColor: [255, 255, 255],
        fontStyle: 'bold',
        fontSize: 7.8,
        halign: 'center',
        cellPadding: { top: 3, bottom: 3, left: 2, right: 2 },
      },
      alternateRowStyles: {
        fillColor: [255, 248, 250],
      },
      columnStyles: {
        0: { halign: 'center', cellWidth: 10, textColor: [136, 19, 55], fontStyle: 'bold' },
        1: { fontStyle: 'bold', textColor: [59, 10, 18], cellWidth: 44 },
        2: { cellWidth: 34, textColor: [68, 64, 60] },
        3: { halign: 'center', cellWidth: 15 },
        4: { halign: 'center', cellWidth: 21 },
        5: { halign: 'center', cellWidth: 25 },
        6: { halign: 'center', cellWidth: 33, fontSize: 7.8, textColor: [87, 83, 78] },
      },
      didParseCell: (data) => {
        if (data.section === 'body') {
          if (data.column.index === 5) {
            const val = String(data.cell.raw || '');
            if (val === 'Hadir') {
              data.cell.styles.fillColor = [220, 252, 231];
              data.cell.styles.textColor = [21, 128, 61];
              data.cell.styles.fontStyle = 'bold';
            } else {
              data.cell.styles.fillColor = [254, 249, 195];
              data.cell.styles.textColor = [146, 64, 14];
              data.cell.styles.fontStyle = 'bold';
            }
          }
          if (data.column.index === 3) {
            const infoVal = String(data.cell.raw || '');
            if (infoVal === 'VIP') {
              data.cell.styles.fillColor = [59, 10, 18];
              data.cell.styles.textColor = [255, 255, 255];
              data.cell.styles.fontStyle = 'bold';
            } else if (infoVal === 'NON') {
              data.cell.styles.textColor = [87, 83, 78];
            }
          }
        }
      },
    });

    const lastTableY =
      (doc as unknown as { lastAutoTable?: { finalY?: number } }).lastAutoTable?.finalY ?? 120;
    const signatureBlockHeight = 36;
    let sigY = lastTableY + 8;

    if (sigY + signatureBlockHeight > pageHeight - 14) {
      doc.addPage();
      sigY = 22;
    }

    doc.setDrawColor(244, 168, 189);
    doc.setLineWidth(0.3);
    doc.line(marginX, sigY - 3, pageWidth - marginX, sigY - 3);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.2);
    doc.setTextColor(120, 113, 108);
    doc.text(
      'Dokumen ini dihasilkan secara otomatis dari sistem Buku Tamu Digital.',
      marginX,
      sigY + 3
    );

    const signColX = pageWidth - marginX - 62;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(68, 64, 60);
    doc.text(`Depok, ${dateStamp}`, signColX + 31, sigY + 3, { align: 'center' });
    doc.setFont('helvetica', 'bold');
    doc.text('Koordinator / Panitia Buku Tamu', signColX + 31, sigY + 8, {
      align: 'center',
    });

    doc.setDrawColor(120, 113, 108);
    doc.setLineWidth(0.25);
    doc.line(signColX + 5, sigY + 24, signColX + 57, sigY + 24);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(87, 83, 78);
    doc.text('( _________________________ )', signColX + 31, sigY + 28.5, {
      align: 'center',
    });

    const totalPages = doc.getNumberOfPages();
    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);

      if (p > 1) {
        doc.setFont('helvetica', 'italic');
        doc.setFontSize(7.5);
        doc.setTextColor(136, 19, 55);
        doc.text(
          'Laporan Buku Tamu • Lucky Tiyas Nugroho & Ananda Martha Aulia',
          marginX,
          10
        );
        doc.text(`Hal. ${p} / ${totalPages}`, pageWidth - marginX, 10, {
          align: 'right',
        });
        doc.setDrawColor(244, 168, 189);
        doc.setLineWidth(0.2);
        doc.line(marginX, 12, pageWidth - marginX, 12);
      }

      const footerY = pageHeight - 8;
      doc.setDrawColor(231, 229, 228);
      doc.setLineWidth(0.2);
      doc.line(marginX, footerY - 3.5, pageWidth - marginX, footerY - 3.5);

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.5);
      doc.setTextColor(120, 113, 108);
      doc.text(
        'Lucky Tiyas Nugroho & Ananda Martha Aulia • Rekap Buku Tamu',
        marginX,
        footerY
      );
      doc.setFont('helvetica', 'bold');
      doc.text(`Halaman ${p} dari ${totalPages}`, pageWidth - marginX, footerY, {
        align: 'right',
      });
    }

    const todayStr = now.toISOString().slice(0, 10);
    doc.save(`Laporan_Buku_Tamu_Lucky_Ananda_${todayStr}.pdf`);
    showToast('success', 'Laporan PDF (.pdf) berhasil diunduh.');
  };

  if (checkingAuth) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#fff8fa] text-rose-950">
        <div className="flex items-center gap-3 rounded-2xl bg-white px-6 py-4 shadow-sm border border-rose-100">
          <Loader2 className="h-5 w-5 animate-spin text-rose-600" />
          <span className="text-sm font-medium">Memeriksa sesi panitia...</span>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gradient-to-b from-[#fff5f7] via-[#fffafc] to-[#fdf6f8] text-stone-800 pb-14">
      {toast && (
        <div className="fixed top-4 right-4 z-50 max-w-sm">
          <div
            className={`flex items-start gap-2.5 rounded-2xl px-4 py-3 text-sm font-medium shadow-lg border ${
              toast.type === 'success'
                ? 'bg-emerald-950 text-emerald-50 border-emerald-800'
                : 'bg-rose-950 text-rose-50 border-rose-800'
            }`}
          >
            {toast.type === 'success' ? (
              <CheckCircle2 className="h-4 w-4 mt-0.5 shrink-0 text-emerald-400" />
            ) : (
              <AlertCircle className="h-4 w-4 mt-0.5 shrink-0 text-rose-400" />
            )}
            <span>{toast.text}</span>
          </div>
        </div>
      )}

      <header className="bg-[#3b0a12] text-white border-b border-rose-900/60 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <div className="inline-flex items-center gap-1.5 rounded-full bg-rose-900/70 border border-rose-700/50 px-3 py-0.5 text-[11px] font-semibold tracking-wider uppercase text-rose-200 mb-1">
              <Sparkles className="h-3 w-3 text-rose-300" />
              Buku Tamu Digital • 6 Desember 2026
            </div>
            <h1 className="text-lg sm:text-xl font-bold tracking-tight text-white">
              Lucky Tiyas Nugroho & Ananda Martha Aulia
            </h1>
            {userEmail && (
              <p className="text-xs text-rose-200/80 mt-0.5">
                Panitia aktif: <span className="font-medium text-white">{userEmail}</span>
              </p>
            )}
          </div>

          <div className="flex items-center gap-2 self-start sm:self-auto">
            <button
              type="button"
              onClick={handleLogout}
              className="inline-flex items-center gap-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-white px-3.5 py-2 text-xs font-semibold transition cursor-pointer"
            >
              <LogOut className="h-3.5 w-3.5" />
              Keluar
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 pt-6 space-y-6">
        <section className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div className="rounded-2xl bg-white border border-rose-100 p-4 shadow-xs flex items-center justify-between">
            <div>
              <p className="text-xs font-semibold uppercase tracking-wider text-rose-900/70">
                Total Tamu
              </p>
              <p className="text-2xl font-bold text-rose-950 mt-1">{stats.total}</p>
              <p className="text-xs text-stone-500 mt-0.5">Seluruh data terdaftar</p>
            </div>
            <div className="h-11 w-11 rounded-2xl bg-rose-50 text-rose-700 flex items-center justify-center">
              <Users className="h-5 w-5" />
            </div>
          </div>

          <div className="rounded-2xl bg-white border border-emerald-100 p-4 shadow-xs flex items-center justify-between">
            <div>
              <p className="text-xs font-semibold uppercase tracking-wider text-emerald-800/80">
                Sudah Hadir
              </p>
              <p className="text-2xl font-bold text-emerald-700 mt-1">{stats.hadir}</p>
              <p className="text-xs text-emerald-700/80 mt-0.5">
                {stats.persentase}% tingkat kehadiran
              </p>
            </div>
            <div className="h-11 w-11 rounded-2xl bg-emerald-50 text-emerald-600 flex items-center justify-center">
              <CheckCircle2 className="h-5 w-5" />
            </div>
          </div>

          <div className="rounded-2xl bg-white border border-amber-100 p-4 shadow-xs flex items-center justify-between">
            <div>
              <p className="text-xs font-semibold uppercase tracking-wider text-amber-800/80">
                Belum Hadir
              </p>
              <p className="text-2xl font-bold text-amber-700 mt-1">{stats.belum}</p>
              <p className="text-xs text-stone-500 mt-0.5">Menunggu check-in</p>
            </div>
            <div className="h-11 w-11 rounded-2xl bg-amber-50 text-amber-600 flex items-center justify-center">
              <Clock className="h-5 w-5" />
            </div>
          </div>
        </section>

        <section className="rounded-2xl bg-white border border-rose-100 p-4 sm:p-5 shadow-xs space-y-4">
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
            <div className="relative flex-1">
              <Search className="h-4 w-4 text-stone-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari nama tamu, relasi, VIP/NON, atau souvenir..."
                className="w-full rounded-xl border border-stone-200 bg-stone-50/60 focus:bg-white focus:border-rose-400 focus:ring-2 focus:ring-rose-100 pl-10 pr-4 py-2.5 text-sm outline-none transition"
              />
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={openAddModal}
                className="inline-flex items-center gap-1.5 rounded-xl bg-rose-700 hover:bg-rose-800 text-white px-4 py-2.5 text-xs sm:text-sm font-semibold shadow-xs transition cursor-pointer"
              >
                <UserPlus className="h-4 w-4" />
                Tambah Tamu
              </button>

              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportExcel}
                className="hidden"
              />
              <button
                type="button"
                disabled={importing}
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-xl border border-stone-200 bg-white hover:bg-stone-50 text-stone-700 px-3.5 py-2.5 text-xs sm:text-sm font-semibold transition cursor-pointer disabled:opacity-60"
              >
                {importing ? (
                  <Loader2 className="h-4 w-4 animate-spin text-rose-600" />
                ) : (
                  <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                )}
                {importing ? 'Mengimpor...' : 'Import Excel'}
              </button>

              <div className="relative" ref={exportMenuRef}>
                <button
                  type="button"
                  onClick={() => setExportMenuOpen((prev) => !prev)}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-rose-200 bg-rose-50/70 hover:bg-rose-100/70 text-rose-900 px-3.5 py-2.5 text-xs sm:text-sm font-semibold transition cursor-pointer"
                >
                  <Download className="h-4 w-4" />
                  Export
                  <ChevronDown className="h-3.5 w-3.5" />
                </button>

                {exportMenuOpen && (
                  <div className="absolute right-0 mt-1.5 w-48 rounded-xl bg-white border border-stone-200 shadow-lg py-1.5 z-30">
                    <button
                      type="button"
                      onClick={handleExportExcel}
                      className="w-full flex items-center gap-2 px-3.5 py-2 text-left text-xs sm:text-sm text-stone-700 hover:bg-rose-50 transition cursor-pointer"
                    >
                      <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                      Export Excel (.xlsx)
                    </button>
                    <button
                      type="button"
                      onClick={handleExportPdf}
                      className="w-full flex items-center gap-2 px-3.5 py-2 text-left text-xs sm:text-sm text-stone-700 hover:bg-rose-50 transition cursor-pointer"
                    >
                      <FileText className="h-4 w-4 text-rose-600" />
                      Export PDF (.pdf)
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 pt-1 border-t border-stone-100">
            <span className="inline-flex items-center gap-1 text-xs font-semibold text-stone-500 mr-1">
              <Filter className="h-3.5 w-3.5" />
              Filter:
            </span>

            <select
              value={statusFilter}
              onChange={(e) =>
                setStatusFilter(e.target.value as 'all' | 'hadir' | 'belum')
              }
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Kehadiran</option>
              <option value="hadir">Sudah Hadir</option>
              <option value="belum">Belum Hadir</option>
            </select>

            <select
              value={relasiFilter}
              onChange={(e) => setRelasiFilter(e.target.value)}
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Relasi</option>
              {uniqueRelasi.map((rel) => (
                <option key={rel} value={rel}>
                  {rel}
                </option>
              ))}
            </select>

            <select
              value={infoFilter}
              onChange={(e) => setInfoFilter(e.target.value)}
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Info (VIP/NON)</option>
              {uniqueInfo.map((inf) => (
                <option key={inf} value={inf}>
                  {inf}
                </option>
              ))}
            </select>

            <select
              value={souvenirFilter}
              onChange={(e) => setSouvenirFilter(e.target.value)}
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Souvenir</option>
              {uniqueSouvenir.map((souv) => (
                <option key={souv} value={souv}>
                  {souv}
                </option>
              ))}
            </select>

            {hasActiveFilter && (
              <button
                type="button"
                onClick={resetFilters}
                className="inline-flex items-center gap-1 rounded-xl bg-stone-100 hover:bg-stone-200 text-stone-700 px-3 py-1.5 text-xs font-semibold transition cursor-pointer"
              >
                <RotateCcw className="h-3 w-3" />
                Reset
              </button>
            )}

            <span className="ml-auto text-xs text-stone-500">
              Menampilkan <strong className="text-stone-800">{filteredGuests.length}</strong> dari{' '}
              <strong className="text-stone-800">{guests.length}</strong> tamu
            </span>
          </div>
        </section>

        <section className="space-y-3">
          {loadingGuests ? (
            <div className="rounded-2xl bg-white border border-rose-100 p-10 text-center text-stone-500 flex flex-col items-center justify-center gap-2">
              <Loader2 className="h-6 w-6 animate-spin text-rose-600" />
              <span className="text-sm">Memuat daftar tamu...</span>
            </div>
          ) : filteredGuests.length === 0 ? (
            <div className="rounded-2xl bg-white border border-rose-100 p-10 text-center space-y-2">
              <p className="text-sm font-semibold text-stone-700">
                Tidak ada data tamu yang cocok dengan filter saat ini.
              </p>
              {hasActiveFilter && (
                <button
                  type="button"
                  onClick={resetFilters}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-800 px-3.5 py-1.5 text-xs font-semibold transition cursor-pointer"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  Reset Semua Filter
                </button>
              )}
            </div>
          ) : (
            <>
              <div className="hidden md:block rounded-2xl bg-white border border-rose-100 shadow-xs overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-rose-950 text-rose-50 text-xs uppercase tracking-wider">
                        <th className="py-3.5 px-3 text-center w-14">No</th>
                        <th className="py-3.5 px-4">Nama Tamu</th>
                        <th className="py-3.5 px-3">Relasi</th>
                        <th className="py-3.5 px-3 text-center w-24">Info</th>
                        <th className="py-3.5 px-3 text-center w-28">Souvenir</th>
                        <th className="py-3.5 px-3 text-center w-36">Kehadiran</th>
                        <th className="py-3.5 px-3 text-center w-40">Waktu Hadir</th>
                        <th className="py-3.5 px-4 text-right w-28">Aksi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-stone-100 text-sm">
                      {filteredGuests.map((guest, idx) => {
                        const isHadir = Boolean(guest.keterangan);
                        const infoLabel = formatInfoVipValue(guest.info || '') || '-';
                        const souvenirLabel =
                          formatSouvenirValue(guest.souvenir || '') || '-';
                        const relasiLabel = formatRelasiValue(guest.relasi || '') || '-';

                        return (
                          <tr
                            key={guest.id}
                            className={`transition ${
                              isHadir ? 'bg-emerald-50/35 hover:bg-emerald-50/60' : 'hover:bg-rose-50/30'
                            }`}
                          >
                            <td className="py-3 px-3 text-center font-semibold text-stone-500">
                              {idx + 1}
                            </td>
                            <td className="py-3 px-4 font-semibold text-stone-900">
                              {guest.nama}
                            </td>
                            <td className="py-3 px-3 text-stone-600">{relasiLabel}</td>
                            <td className="py-3 px-3 text-center">
                              {infoLabel === 'VIP' ? (
                                <span className="inline-flex items-center rounded-full bg-rose-950 text-white px-2.5 py-0.5 text-xs font-bold">
                                  VIP
                                </span>
                              ) : (
                                <span className="inline-flex items-center rounded-full bg-stone-100 text-stone-600 px-2.5 py-0.5 text-xs font-medium">
                                  {infoLabel}
                                </span>
                              )}
                            </td>
                            <td className="py-3 px-3 text-center">
                              <span className="inline-flex items-center rounded-lg bg-rose-50 text-rose-900 border border-rose-100 px-2.5 py-0.5 text-xs font-semibold">
                                {souvenirLabel}
                              </span>
                            </td>
                            <td className="py-3 px-3 text-center">
                              <button
                                type="button"
                                onClick={() => setConfirmGuest(guest)}
                                className={`inline-flex items-center gap-1.5 rounded-full px-3 py-1 text-xs font-semibold transition cursor-pointer ${
                                  isHadir
                                    ? 'bg-emerald-100 text-emerald-800 hover:bg-emerald-200'
                                    : 'bg-amber-100 text-amber-800 hover:bg-amber-200'
                                }`}
                              >
                                <span
                                  className={`h-4 w-4 rounded-full flex items-center justify-center ${
                                    isHadir
                                      ? 'bg-emerald-600 text-white'
                                      : 'border border-amber-500 bg-white'
                                  }`}
                                >
                                  {isHadir && <Check className="h-2.5 w-2.5 stroke-[3]" />}
                                </span>
                                {isHadir ? 'Hadir' : 'Belum Hadir'}
                              </button>
                            </td>
                            <td className="py-3 px-3 text-center text-xs text-stone-500">
                              {guest.waktu
                                ? new Date(guest.waktu).toLocaleString('id-ID', {
                                    dateStyle: 'medium',
                                    timeStyle: 'short',
                                  })
                                : '-'}
                            </td>
                            <td className="py-3 px-4 text-right">
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => openEditModal(guest)}
                                  title="Edit tamu"
                                  className="p-1.5 rounded-lg text-stone-500 hover:text-rose-700 hover:bg-rose-50 transition cursor-pointer"
                                >
                                  <Edit3 className="h-4 w-4" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setDeletingGuest(guest)}
                                  title="Hapus tamu"
                                  className="p-1.5 rounded-lg text-stone-500 hover:text-red-700 hover:bg-red-50 transition cursor-pointer"
                                >
                                  <Trash2 className="h-4 w-4" />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="grid grid-cols-1 gap-3 md:hidden">
                {filteredGuests.map((guest, idx) => {
                  const isHadir = Boolean(guest.keterangan);
                  const infoLabel = formatInfoVipValue(guest.info || '') || '-';
                  const souvenirLabel = formatSouvenirValue(guest.souvenir || '') || '-';
                  const relasiLabel = formatRelasiValue(guest.relasi || '') || '-';

                  return (
                    <div
                      key={guest.id}
                      className={`rounded-2xl border p-4 shadow-xs space-y-3 ${
                        isHadir
                          ? 'bg-emerald-50/40 border-emerald-200/80'
                          : 'bg-white border-rose-100'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div>
                          <span className="text-[11px] font-bold text-rose-800/70">
                            #{idx + 1}
                          </span>
                          <h3 className="text-base font-bold text-stone-900">
                            {guest.nama}
                          </h3>
                          <p className="text-xs text-stone-500">{relasiLabel}</p>
                        </div>

                        <div className="flex items-center gap-1">
                          {infoLabel === 'VIP' && (
                            <span className="rounded-full bg-rose-950 text-white px-2.5 py-0.5 text-[11px] font-bold">
                              VIP
                            </span>
                          )}
                          <button
                            type="button"
                            onClick={() => openEditModal(guest)}
                            className="p-2 rounded-xl text-stone-500 hover:bg-stone-100 cursor-pointer"
                          >
                            <Edit3 className="h-4 w-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setDeletingGuest(guest)}
                            className="p-2 rounded-xl text-stone-500 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </div>
                      </div>

                      <div className="flex items-center justify-between gap-2 pt-2 border-t border-stone-100">
                        <div className="text-xs text-stone-600 space-y-0.5">
                          <div>
                            Souvenir:{' '}
                            <strong className="text-rose-900">{souvenirLabel}</strong>
                          </div>
                          {guest.waktu && (
                            <div className="text-[11px] text-stone-400">
                              {new Date(guest.waktu).toLocaleString('id-ID', {
                                dateStyle: 'medium',
                                timeStyle: 'short',
                              })}
                            </div>
                          )}
                        </div>

                        <button
                          type="button"
                          onClick={() => setConfirmGuest(guest)}
                          className={`inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-semibold transition cursor-pointer ${
                            isHadir
                              ? 'bg-emerald-600 text-white hover:bg-emerald-700'
                              : 'bg-amber-100 text-amber-900 hover:bg-amber-200'
                          }`}
                        >
                          {isHadir ? (
                            <>
                              <Check className="h-3.5 w-3.5 stroke-[3]" />
                              Hadir
                            </>
                          ) : (
                            'Konfirmasi Hadir'
                          )}
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </section>
      </main>

      {confirmGuest && (
        <div className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="w-full max-w-md rounded-2xl bg-white p-5 shadow-xl border border-rose-100 space-y-4">
            <div className="flex items-start justify-between">
              <div>
                <h3 className="text-base font-bold text-stone-900">
                  Konfirmasi Kehadiran Tamu
                </h3>
                <p className="text-xs text-stone-500 mt-0.5">
                  Perbarui status check-in tamu di buku tamu digital
                </p>
              </div>
              <button
                type="button"
                onClick={() => setConfirmGuest(null)}
                className="p-1 rounded-lg text-stone-400 hover:text-stone-700 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="rounded-xl bg-rose-50/70 border border-rose-100 p-3.5 text-sm">
              <p className="font-bold text-rose-950">{confirmGuest.nama}</p>
              <p className="text-xs text-stone-600 mt-0.5">
                {formatRelasiValue(confirmGuest.relasi || '') || 'Tanpa relasi'} • Souvenir:{' '}
                <strong>{formatSouvenirValue(confirmGuest.souvenir || '') || '-'}</strong>
              </p>
            </div>

            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                disabled={confirmLoading}
                onClick={() => setConfirmGuest(null)}
                className="rounded-xl border border-stone-200 px-4 py-2 text-xs font-semibold text-stone-700 hover:bg-stone-50 cursor-pointer"
              >
                Batal
              </button>

              {confirmGuest.keterangan ? (
                <button
                  type="button"
                  disabled={confirmLoading}
                  onClick={() => handleConfirmAttendance(false)}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-amber-600 hover:bg-amber-700 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
                >
                  {confirmLoading && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                  Batalkan Status Hadir
                </button>
              ) : (
                <button
                  type="button"
                  disabled={confirmLoading}
                  onClick={() => handleConfirmAttendance(true)}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
                >
                  {confirmLoading && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                  Tandai Hadir Sekarang
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {isFormModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-4">
          <form
            onSubmit={handleSaveForm}
            className="w-full max-w-lg rounded-2xl bg-white p-5 sm:p-6 shadow-xl border border-rose-100 space-y-4"
          >
            <div className="flex items-start justify-between">
              <div>
                <h3 className="text-base font-bold text-stone-900">
                  {editingGuest ? 'Edit Data Tamu' : 'Tambah Tamu Baru'}
                </h3>
                <p className="text-xs text-stone-500 mt-0.5">
                  Lengkapi informasi tamu undangan pernikahan
                </p>
              </div>
              <button
                type="button"
                onClick={() => setIsFormModalOpen(false)}
                className="p-1 rounded-lg text-stone-400 hover:text-stone-700 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="space-y-3">
              <div>
                <label className="block text-xs font-semibold text-stone-700 mb-1">
                  Nama Tamu *
                </label>
                <input
                  type="text"
                  required
                  value={formState.nama}
                  onChange={(e) =>
                    setFormState((prev) => ({ ...prev, nama: e.target.value }))
                  }
                  placeholder="Contoh: Budi Santoso & Keluarga"
                  className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-stone-700 mb-1">
                    Relasi
                  </label>
                  <input
                    type="text"
                    list="relasi-options"
                    value={formState.relasi}
                    onChange={(e) =>
                      setFormState((prev) => ({ ...prev, relasi: e.target.value }))
                    }
                    placeholder="Pilih atau ketik relasi"
                    className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400"
                  />
                  <datalist id="relasi-options">
                    {uniqueRelasi.map((rel) => (
                      <option key={rel} value={rel} />
                    ))}
                  </datalist>
                </div>

                <div>
                  <label className="block text-xs font-semibold text-stone-700 mb-1">
                    Info (VIP / NON)
                  </label>
                  <select
                    value={formState.info}
                    onChange={(e) =>
                      setFormState((prev) => ({ ...prev, info: e.target.value }))
                    }
                    className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400 bg-white"
                  >
                    <option value="">- Kosong -</option>
                    <option value="VIP">VIP</option>
                    <option value="NON">NON</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-stone-700 mb-1">
                  Souvenir
                </label>
                <select
                  value={formState.souvenir}
                  onChange={(e) =>
                    setFormState((prev) => ({ ...prev, souvenir: e.target.value }))
                  }
                  className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400 bg-white"
                >
                  <option value="">- Kosong -</option>
                  {SOUVENIR_CODES.map((code) => (
                    <option key={code} value={code}>
                      {code}
                    </option>
                  ))}
                </select>
              </div>

              <label className="flex items-center gap-2.5 pt-1 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={formState.keterangan}
                  onChange={(e) =>
                    setFormState((prev) => ({ ...prev, keterangan: e.target.checked }))
                  }
                  className="h-4 w-4 rounded border-stone-300 text-rose-700 focus:ring-rose-500"
                />
                <span className="text-xs sm:text-sm font-medium text-stone-700">
                  Tandai sudah hadir
                </span>
              </label>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-stone-100">
              <button
                type="button"
                disabled={savingForm}
                onClick={() => setIsFormModalOpen(false)}
                className="rounded-xl border border-stone-200 px-4 py-2 text-xs font-semibold text-stone-700 hover:bg-stone-50 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="submit"
                disabled={savingForm}
                className="inline-flex items-center gap-1.5 rounded-xl bg-rose-700 hover:bg-rose-800 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
              >
                {savingForm && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                {editingGuest ? 'Simpan Perubahan' : 'Simpan Tamu'}
              </button>
            </div>
          </form>
        </div>
      )}

      {deletingGuest && (
        <div className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="w-full max-w-sm rounded-2xl bg-white p-5 shadow-xl border border-rose-100 space-y-4">
            <div>
              <h3 className="text-base font-bold text-stone-900">Hapus Data Tamu?</h3>
              <p className="text-xs text-stone-600 mt-1">
                Tamu <strong className="text-stone-900">{deletingGuest.nama}</strong> akan
                dihapus permanen dari daftar.
              </p>
            </div>

            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                disabled={deletingLoading}
                onClick={() => setDeletingGuest(null)}
                className="rounded-xl border border-stone-200 px-4 py-2 text-xs font-semibold text-stone-700 hover:bg-stone-50 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={deletingLoading}
                onClick={handleDeleteGuest}
                className="inline-flex items-center gap-1.5 rounded-xl bg-red-600 hover:bg-red-700 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
              >
                {deletingLoading && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                Hapus
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}'use client';

import React, { useState, useEffect, useMemo, useRef } from 'react';
import { useRouter } from 'next/navigation';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import { supabase, Guest } from '@/lib/supabase';
import {
  Search,
  UserPlus,
  FileSpreadsheet,
  Download,
  LogOut,
  CheckCircle2,
  Clock,
  Edit3,
  Trash2,
  X,
  Users,
  Loader2,
  AlertCircle,
  Sparkles,
  Check,
  Filter,
  RotateCcw,
  ChevronDown,
  FileText,
} from 'lucide-react';

const DEFAULT_RELASI_OPTIONS = [
  'Keluarga wanita',
  'Keluarga pria',
  'Teman lucky',
  'Teman nanda',
];

const SOUVENIR_CODES = ['Kode A', 'Kode B'] as const;

function formatSouvenirValue(raw: string): string {
  const clean = raw.trim();
  if (!clean || clean === '-') return '';

  const normalized = clean.toLowerCase();
  if (
    normalized === 'a' ||
    normalized === 'kode a' ||
    normalized.startsWith('kode a ') ||
    normalized.startsWith('kode a(') ||
    normalized.includes('botol')
  ) {
    return 'Kode A';
  }

  if (
    normalized === 'b' ||
    normalized === 'kode b' ||
    normalized.startsWith('kode b ') ||
    normalized.startsWith('kode b(') ||
    normalized.includes('parutan') ||
    normalized.includes('kelapa')
  ) {
    return 'Kode B';
  }

  return clean;
}

function formatRelasiValue(raw: string): string {
  const clean = raw.trim().replace(/\s+/g, ' ');
  if (!clean || clean === '-') return '';

  const normalized = clean.toLowerCase();
  if (normalized === 'temen lucky') {
    return 'Teman lucky';
  }

  const matchedDefault = DEFAULT_RELASI_OPTIONS.find(
    (opt) => opt.toLowerCase() === normalized
  );
  return matchedDefault || clean;
}

function formatInfoVipValue(raw: string): string {
  const clean = raw.trim();
  if (!clean || clean === '-') return '';

  const upper = clean.toUpperCase();
  if (['VIP', 'YA', 'YES', 'TRUE', '1', 'V'].includes(upper)) {
    return 'VIP';
  }
  if (['NON', 'NO', 'FALSE', '0', 'TIDAK'].includes(upper)) {
    return 'NON';
  }
  return clean;
}

interface GuestFormState {
  nama: string;
  souvenir: string;
  info: string;
  relasi: string;
  keterangan: boolean;
}

const emptyForm: GuestFormState = {
  nama: '',
  souvenir: '',
  info: '',
  relasi: '',
  keterangan: false,
};

function pickColumnValue(row: Record<string, unknown>, candidates: string[]): string {
  const normalizedEntries = Object.entries(row).map(([k, v]) => [
    k.trim().toLowerCase(),
    v,
  ]);

  for (const candidate of candidates) {
    const target = candidate.trim().toLowerCase();
    const found = normalizedEntries.find(([key]) => key === target);
    if (found && found[1] !== undefined && found[1] !== null) {
      const strVal = String(found[1]).trim();
      if (strVal !== '') return strVal;
    }
  }
  return '';
}

function parseChecklistStatus(raw: string): boolean {
  const clean = raw.trim().toLowerCase();
  return ['1', 'true', 'ya', 'yes', 'hadir', 'v', '✓', '✔', 'check', 'checked', 'x'].includes(
    clean
  );
}

export default function BukuTamuPage() {
  const router = useRouter();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const exportMenuRef = useRef<HTMLDivElement | null>(null);

  const [userEmail, setUserEmail] = useState<string | null>(null);
  const [checkingAuth, setCheckingAuth] = useState(true);
  const [guests, setGuests] = useState<Guest[]>([]);
  const [loadingGuests, setLoadingGuests] = useState(false);

  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | 'hadir' | 'belum'>('all');
  const [relasiFilter, setRelasiFilter] = useState<string>('all');
  const [infoFilter, setInfoFilter] = useState<string>('all');
  const [souvenirFilter, setSouvenirFilter] = useState<string>('all');

  const [confirmGuest, setConfirmGuest] = useState<Guest | null>(null);
  const [confirmLoading, setConfirmLoading] = useState(false);

  const [isFormModalOpen, setIsFormModalOpen] = useState(false);
  const [editingGuest, setEditingGuest] = useState<Guest | null>(null);
  const [formState, setFormState] = useState<GuestFormState>(emptyForm);
  const [savingForm, setSavingForm] = useState(false);

  const [deletingGuest, setDeletingGuest] = useState<Guest | null>(null);
  const [deletingLoading, setDeletingLoading] = useState(false);

  const [importing, setImporting] = useState(false);
  const [exportMenuOpen, setExportMenuOpen] = useState(false);
  const [toast, setToast] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  const showToast = (type: 'success' | 'error', text: string) => {
    setToast({ type, text });
    setTimeout(() => {
      setToast((prev) => (prev?.text === text ? null : prev));
    }, 4000);
  };

  useEffect(() => {
    const handleOutsideClick = (event: MouseEvent) => {
      if (exportMenuRef.current && !exportMenuRef.current.contains(event.target as Node)) {
        setExportMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  const ensureAuthenticated = async (): Promise<boolean> => {
    const { data, error } = await supabase.auth.getSession();
    if (error || !data.session) {
      showToast(
        'error',
        'Sesi login berakhir atau belum terbaca. Mengarahkan ke halaman login...'
      );
      router.replace('/login');
      return false;
    }
    return true;
  };

  const fetchGuests = async () => {
    setLoadingGuests(true);
    const { data, error } = await supabase
      .from('guests')
      .select('*')
      .order('created_at', { ascending: false })
      .order('id', { ascending: false });

    if (error) {
      showToast('error', `Gagal memuat data tamu: ${error.message}`);
    } else if (data) {
      setGuests(data as Guest[]);
    }
    setLoadingGuests(false);
  };

  useEffect(() => {
    let isMounted = true;
    let channel: ReturnType<typeof supabase.channel> | null = null;

    const init = async () => {
      const { data } = await supabase.auth.getSession();
      if (!isMounted) return;

      if (!data.session) {
        router.replace('/login');
        return;
      }

      setUserEmail(data.session.user.email ?? 'Panitia');
      setCheckingAuth(false);
      await fetchGuests();

      channel = supabase
        .channel('guests-realtime-channel')
        .on(
          'postgres_changes',
          { event: '*', schema: 'public', table: 'guests' },
          (payload) => {
            if (!isMounted) return;
            if (payload.eventType === 'UPDATE' && payload.new) {
              const updated = payload.new as Guest;
              setGuests((prev) =>
                prev.map((g) => (g.id === updated.id ? { ...g, ...updated } : g))
              );
            } else if (payload.eventType === 'INSERT' && payload.new) {
              const inserted = payload.new as Guest;
              setGuests((prev) => {
                if (prev.some((g) => g.id === inserted.id)) return prev;
                return [inserted, ...prev];
              });
            } else if (payload.eventType === 'DELETE' && payload.old) {
              const deleted = payload.old as { id: string | number };
              setGuests((prev) => prev.filter((g) => g.id !== deleted.id));
            }
          }
        )
        .subscribe();
    };

    init();

    return () => {
      isMounted = false;
      if (channel) {
        supabase.removeChannel(channel);
      }
    };
  }, [router]);

  const handleLogout = async () => {
    await supabase.auth.signOut();
    router.replace('/login');
  };

  const uniqueRelasi = useMemo(() => {
    const map = new Map<string, string>();
    DEFAULT_RELASI_OPTIONS.forEach((opt) => {
      map.set(opt.toLowerCase(), opt);
    });
    guests.forEach((g) => {
      const formatted = formatRelasiValue(g.relasi || '');
      if (formatted) {
        const key = formatted.toLowerCase();
        if (!map.has(key)) {
          map.set(key, formatted);
        }
      }
    });
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b, 'id'));
  }, [guests]);

  const uniqueInfo = useMemo(() => {
    const map = new Map<string, string>([
      ['vip', 'VIP'],
      ['non', 'NON'],
    ]);
    guests.forEach((g) => {
      const formatted = formatInfoVipValue(g.info || '');
      if (formatted) {
        const key = formatted.toLowerCase();
        if (!map.has(key)) {
          map.set(key, formatted);
        }
      }
    });
    return Array.from(map.values());
  }, [guests]);

  const uniqueSouvenir = useMemo(() => {
    const map = new Map<string, string>();
    SOUVENIR_CODES.forEach((s) => {
      map.set(s.toLowerCase(), s);
    });
    guests.forEach((g) => {
      const formatted = formatSouvenirValue(g.souvenir || '');
      if (formatted) {
        const key = formatted.toLowerCase();
        if (!map.has(key)) {
          map.set(key, formatted);
        }
      }
    });
    return Array.from(map.values());
  }, [guests]);

  const stats = useMemo(() => {
    const total = guests.length;
    const hadir = guests.filter((g) => Boolean(g.keterangan)).length;
    const belum = total - hadir;
    const persentase = total > 0 ? Math.round((hadir / total) * 100) : 0;
    return { total, hadir, belum, persentase };
  }, [guests]);

  const hasActiveFilter =
    searchQuery.trim() !== '' ||
    statusFilter !== 'all' ||
    relasiFilter !== 'all' ||
    infoFilter !== 'all' ||
    souvenirFilter !== 'all';

  const resetFilters = () => {
    setSearchQuery('');
    setStatusFilter('all');
    setRelasiFilter('all');
    setInfoFilter('all');
    setSouvenirFilter('all');
  };

  const filteredGuests = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return guests.filter((g) => {
      const infoLabel = formatInfoVipValue(g.info || '');
      const souvenirLabel = formatSouvenirValue(g.souvenir || '');
      const relasiLabel = formatRelasiValue(g.relasi || '');
      const isHadir = Boolean(g.keterangan);

      const matchSearch =
        !q ||
        (g.nama || '').toLowerCase().includes(q) ||
        relasiLabel.toLowerCase().includes(q) ||
        souvenirLabel.toLowerCase().includes(q) ||
        infoLabel.toLowerCase().includes(q);

      const matchStatus =
        statusFilter === 'all' ||
        (statusFilter === 'hadir' && isHadir) ||
        (statusFilter === 'belum' && !isHadir);

      const matchRelasi =
        relasiFilter === 'all' ||
        relasiLabel.toLowerCase() === relasiFilter.toLowerCase();

      const matchInfo =
        infoFilter === 'all' || infoLabel.toLowerCase() === infoFilter.toLowerCase();

      const matchSouvenir =
        souvenirFilter === 'all' ||
        souvenirLabel.toLowerCase() === souvenirFilter.toLowerCase();

      return matchSearch && matchStatus && matchRelasi && matchInfo && matchSouvenir;
    });
  }, [guests, searchQuery, statusFilter, relasiFilter, infoFilter, souvenirFilter]);

  const handleConfirmAttendance = async (targetKeterangan: boolean) => {
    if (!confirmGuest) return;
    setConfirmLoading(true);

    const ok = await ensureAuthenticated();
    if (!ok) {
      setConfirmLoading(false);
      return;
    }

    const payload = {
      keterangan: targetKeterangan,
      waktu: targetKeterangan ? new Date().toISOString() : null,
    };

    const { error } = await supabase
      .from('guests')
      .update(payload)
      .eq('id', confirmGuest.id);

    setConfirmLoading(false);

    if (error) {
      showToast('error', `Gagal memperbarui kehadiran: ${error.message}`);
      return;
    }

    setGuests((prev) =>
      prev.map((item) =>
        item.id === confirmGuest.id
          ? { ...item, keterangan: payload.keterangan, waktu: payload.waktu }
          : item
      )
    );

    showToast(
      'success',
      targetKeterangan
        ? `${confirmGuest.nama} dikonfirmasi HADIR.`
        : `Status hadir ${confirmGuest.nama} dibatalkan.`
    );
    setConfirmGuest(null);
  };

  const openAddModal = () => {
    setEditingGuest(null);
    setFormState({
      ...emptyForm,
      relasi: relasiFilter !== 'all' ? formatRelasiValue(relasiFilter) : '',
      info: infoFilter !== 'all' ? formatInfoVipValue(infoFilter) : '',
      souvenir: souvenirFilter !== 'all' ? formatSouvenirValue(souvenirFilter) : '',
    });
    setIsFormModalOpen(true);
  };

  const openEditModal = (guest: Guest) => {
    setEditingGuest(guest);
    setFormState({
      nama: guest.nama || '',
      souvenir: formatSouvenirValue(guest.souvenir || ''),
      info: formatInfoVipValue(guest.info || ''),
      relasi: formatRelasiValue(guest.relasi || ''),
      keterangan: Boolean(guest.keterangan),
    });
    setIsFormModalOpen(true);
  };

  const handleSaveForm = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanNama = formState.nama.trim();
    if (!cleanNama) {
      showToast('error', 'Nama tamu wajib diisi.');
      return;
    }

    setSavingForm(true);

    const ok = await ensureAuthenticated();
    if (!ok) {
      setSavingForm(false);
      return;
    }

    const cleanSouvenir = formatSouvenirValue(formState.souvenir);
    const cleanInfo = formatInfoVipValue(formState.info);
    const cleanRelasi = formatRelasiValue(formState.relasi);

    if (editingGuest) {
      const nextWaktu = formState.keterangan
        ? editingGuest.waktu || new Date().toISOString()
        : null;

      const { error } = await supabase
        .from('guests')
        .update({
          nama: cleanNama,
          souvenir: cleanSouvenir,
          info: cleanInfo,
          relasi: cleanRelasi,
          keterangan: formState.keterangan,
          waktu: nextWaktu,
        })
        .eq('id', editingGuest.id);

      setSavingForm(false);

      if (error) {
        showToast('error', `Gagal mengedit tamu: ${error.message}`);
        return;
      }

      setGuests((prev) =>
        prev.map((item) =>
          item.id === editingGuest.id
            ? {
                ...item,
                nama: cleanNama,
                souvenir: cleanSouvenir,
                info: cleanInfo,
                relasi: cleanRelasi,
                keterangan: formState.keterangan,
                waktu: nextWaktu,
              }
            : item
        )
      );
      showToast('success', `Data tamu "${cleanNama}" berhasil diperbarui.`);
      setIsFormModalOpen(false);
    } else {
      const { data: insertedRows, error } = await supabase
        .from('guests')
        .insert({
          nama: cleanNama,
          souvenir: cleanSouvenir,
          info: cleanInfo,
          relasi: cleanRelasi,
          keterangan: formState.keterangan,
          waktu: formState.keterangan ? new Date().toISOString() : null,
        })
        .select();

      setSavingForm(false);

      if (error) {
        showToast('error', `Gagal menambah tamu: ${error.message}`);
        return;
      }

      if (insertedRows && insertedRows.length > 0) {
        const created = insertedRows[0] as Guest;
        setGuests((prev) => {
          if (prev.some((g) => g.id === created.id)) return prev;
          return [created, ...prev];
        });
      } else {
        await fetchGuests();
      }

      showToast('success', `Tamu "${cleanNama}" berhasil ditambahkan.`);
      setIsFormModalOpen(false);
    }
  };

  const handleDeleteGuest = async () => {
    if (!deletingGuest) return;
    setDeletingLoading(true);

    const ok = await ensureAuthenticated();
    if (!ok) {
      setDeletingLoading(false);
      return;
    }

    const { error } = await supabase
      .from('guests')
      .delete()
      .eq('id', deletingGuest.id);

    setDeletingLoading(false);

    if (error) {
      showToast('error', `Gagal menghapus tamu: ${error.message}`);
      return;
    }

    setGuests((prev) => prev.filter((g) => g.id !== deletingGuest.id));
    showToast('success', `Tamu "${deletingGuest.nama}" telah dihapus.`);
    setDeletingGuest(null);
  };

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setImporting(true);
    try {
      const ok = await ensureAuthenticated();
      if (!ok) {
        setImporting(false);
        e.target.value = '';
        return;
      }

      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(worksheet, {
        defval: '',
      });

      const preparedRows = rows
        .map((row) => {
          const nama = pickColumnValue(row, ['nama', 'nama tamu', 'guest', 'name']);
          if (!nama) return null;

          const checklistRaw = pickColumnValue(row, [
            'keterangan',
            'checklist',
            'status',
            'hadir',
            'kehadiran',
            'check',
          ]);
          const isHadir = parseChecklistStatus(checklistRaw);

          const souvenirRaw = pickColumnValue(row, [
            'souvenir',
            'suvenir',
            'kode souvenir',
            'merchandise',
            'gift',
          ]);
          const souvenir = formatSouvenirValue(souvenirRaw);

          const infoRaw = pickColumnValue(row, [
            'info',
            'vip',
            'vip / non',
            'undangan',
            'jenis undangan',
          ]);
          const info = formatInfoVipValue(infoRaw);

          const relasiRaw = pickColumnValue(row, [
            'relasi',
            'kategori',
            'pihak',
            'hubungan',
            'group',
          ]);
          const relasi = formatRelasiValue(relasiRaw);

          return {
            nama,
            souvenir,
            info,
            relasi,
            keterangan: isHadir,
            waktu: isHadir ? new Date().toISOString() : null,
          };
        })
        .filter((item): item is NonNullable<typeof item> => item !== null);

      if (preparedRows.length === 0) {
        showToast(
          'error',
          'Tidak ada baris data tamu valid ditemukan. Pastikan ada kolom "Nama".'
        );
        setImporting(false);
        e.target.value = '';
        return;
      }

      const batchSize = 200;
      for (let i = 0; i < preparedRows.length; i += batchSize) {
        const chunk = preparedRows.slice(i, i + batchSize);
        const { error } = await supabase.from('guests').insert(chunk);
        if (error) {
          throw new Error(error.message);
        }
      }

      showToast(
        'success',
        `Berhasil mengimpor ${preparedRows.length} data tamu ke database.`
      );
      await fetchGuests();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Terjadi kesalahan saat membaca file.';
      showToast('error', `Import gagal: ${msg}`);
    } finally {
      setImporting(false);
      e.target.value = '';
    }
  };

  const rowsToExport = useMemo(() => {
    return (hasActiveFilter ? filteredGuests : guests).map((g, index) => {
      const isHadir = Boolean(g.keterangan);
      return {
        no: index + 1,
        nama: (g.nama || '').trim() || '-',
        relasi: formatRelasiValue(g.relasi || '') || '-',
        info: formatInfoVipValue(g.info || '') || '-',
        souvenir: formatSouvenirValue(g.souvenir || '') || '-',
        keterangan: isHadir ? 'Hadir' : 'Belum Hadir',
        waktuHadir: g.waktu
          ? new Date(g.waktu).toLocaleString('id-ID', {
              dateStyle: 'medium',
              timeStyle: 'short',
            })
          : '-',
      };
    });
  }, [filteredGuests, guests, hasActiveFilter]);

  const exportStats = useMemo(() => {
    const total = rowsToExport.length;
    const hadir = rowsToExport.filter((r) => r.keterangan === 'Hadir').length;
    const belum = total - hadir;
    const persen = total > 0 ? Math.round((hadir / total) * 100) : 0;
    return { total, hadir, belum, persen };
  }, [rowsToExport]);

  const handleExportExcel = () => {
    setExportMenuOpen(false);
    if (rowsToExport.length === 0) {
      showToast('error', 'Belum ada data tamu untuk di-export.');
      return;
    }

    const nowLabel = new Date().toLocaleString('id-ID', {
      dateStyle: 'full',
      timeStyle: 'short',
    });

    const sheetRows: (string | number)[][] = [
      ['LAPORAN BUKU TAMU PERNIKAHAN'],
      ['Lucky Tiyas Nugroho & Ananda Martha Aulia'],
      [`Dicetak pada: ${nowLabel}`],
      [],
      ['Ringkasan', 'Jumlah'],
      ['Total Data Dilaporkan', exportStats.total],
      ['Sudah Hadir', `${exportStats.hadir} (${exportStats.persen}%)`],
      ['Belum Hadir', exportStats.belum],
      [],
      ['No', 'Nama', 'Relasi', 'Info', 'Souvenir', 'Keterangan', 'Waktu Hadir'],
      ...rowsToExport.map((r) => [
        r.no,
        r.nama,
        r.relasi,
        r.info,
        r.souvenir,
        r.keterangan,
        r.waktuHadir,
      ]),
    ];

    const worksheet = XLSX.utils.aoa_to_sheet(sheetRows);
    worksheet['!cols'] = [
      { wch: 6 },
      { wch: 28 },
      { wch: 22 },
      { wch: 12 },
      { wch: 16 },
      { wch: 16 },
      { wch: 24 },
    ];
    worksheet['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 6 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 6 } },
      { s: { r: 2, c: 0 }, e: { r: 2, c: 6 } },
    ];

    const todayStr = new Date().toISOString().slice(0, 10);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Laporan Buku Tamu');
    XLSX.writeFile(workbook, `Laporan_Buku_Tamu_Lucky_Ananda_${todayStr}.xlsx`);
    showToast('success', 'Laporan Excel (.xlsx) berhasil diunduh.');
  };

  const handleExportPdf = () => {
    setExportMenuOpen(false);
    if (rowsToExport.length === 0) {
      showToast('error', 'Belum ada data tamu untuk di-export ke PDF.');
      return;
    }

    const doc = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'a4',
    });

    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const marginX = 14;
    const contentWidth = pageWidth - marginX * 2;

    const now = new Date();
    const nowLabel = now.toLocaleString('id-ID', {
      dateStyle: 'full',
      timeStyle: 'short',
    });
    const dateStamp = now.toLocaleDateString('id-ID', {
      day: '2-digit',
      month: 'long',
      year: 'numeric',
    });

    const vipCount = rowsToExport.filter((r) => r.info === 'VIP').length;
    const scopeLabel = hasActiveFilter
      ? 'Data Terfilter (Sesuai Pencarian / Filter Aktif)'
      : 'Seluruh Daftar Tamu Terdaftar';

    doc.setFillColor(59, 10, 18);
    doc.rect(0, 0, pageWidth, 36, 'F');

    doc.setFillColor(225, 29, 72);
    doc.rect(0, 36, pageWidth, 1.6, 'F');
    doc.setFillColor(244, 168, 189);
    doc.rect(0, 37.6, pageWidth, 0.7, 'F');

    doc.setFillColor(92, 18, 30);
    doc.roundedRect(pageWidth - marginX - 58, 8, 58, 6.5, 1.5, 1.5, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(254, 205, 211);
    doc.text('LAPORAN RESMI BUKU TAMU', pageWidth - marginX - 29, 12.2, {
      align: 'center',
    });

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(15.5);
    doc.setTextColor(255, 255, 255);
    doc.text('Lucky Tiyas Nugroho & Ananda Martha Aulia', marginX, 14.5);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    doc.setTextColor(253, 224, 232);
    doc.text(`Cakupan: ${scopeLabel}`, marginX, 22);

    doc.setFontSize(8.2);
    doc.setTextColor(249, 168, 212);
    doc.text(`Dicetak pada: ${nowLabel}`, marginX, 28.5);
    doc.text(`VIP: ${vipCount} Tamu`, pageWidth - marginX, 28.5, { align: 'right' });

    const cardY = 43;
    const cardH = 19;
    const gap = 3.5;
    const cardW = (contentWidth - gap * 2) / 3;

    doc.setFillColor(255, 247, 250);
    doc.setDrawColor(244, 168, 189);
    doc.setLineWidth(0.35);
    doc.roundedRect(marginX, cardY, cardW, cardH, 2.5, 2.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(136, 19, 55);
    doc.text('TOTAL UNDANGAN', marginX + 4, cardY + 5.5);

    doc.setFontSize(13);
    doc.setTextColor(59, 10, 18);
    doc.text(`${exportStats.total}`, marginX + 4, cardY + 13.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(127, 29, 29);
    doc.text('tamu tercatat', marginX + 17, cardY + 13.2);

    const c2X = marginX + cardW + gap;
    doc.setFillColor(240, 253, 244);
    doc.setDrawColor(134, 239, 172);
    doc.roundedRect(c2X, cardY, cardW, cardH, 2.5, 2.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(21, 128, 61);
    doc.text('SUDAH HADIR', c2X + 4, cardY + 5.5);
    doc.text(`${exportStats.persen}%`, c2X + cardW - 4, cardY + 5.5, { align: 'right' });

    doc.setFontSize(13);
    doc.setTextColor(20, 83, 45);
    doc.text(`${exportStats.hadir}`, c2X + 4, cardY + 12.2);

    const barX = c2X + 4;
    const barY = cardY + 14.8;
    const barW = cardW - 8;
    const barH = 1.8;
    doc.setFillColor(220, 252, 231);
    doc.roundedRect(barX, barY, barW, barH, 0.9, 0.9, 'F');
    const fillW = Math.max(0, Math.min(barW, (barW * exportStats.persen) / 100));
    if (fillW > 0) {
      doc.setFillColor(22, 163, 74);
      doc.roundedRect(barX, barY, fillW, barH, 0.9, 0.9, 'F');
    }

    const c3X = marginX + (cardW + gap) * 2;
    doc.setFillColor(255, 251, 235);
    doc.setDrawColor(252, 211, 77);
    doc.roundedRect(c3X, cardY, cardW, cardH, 2.5, 2.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(146, 64, 14);
    doc.text('BELUM HADIR', c3X + 4, cardY + 5.5);

    doc.setFontSize(13);
    doc.setTextColor(120, 53, 15);
    doc.text(`${exportStats.belum}`, c3X + 4, cardY + 13.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(146, 64, 14);
    doc.text('menunggu konfirmasi', c3X + 17, cardY + 13.2);

    const tableTitleY = cardY + cardH + 6.5;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(59, 10, 18);
    doc.text('Rincian Daftar Tamu & Status Kehadiran', marginX, tableTitleY);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(120, 113, 108);
    doc.text(`Total baris: ${rowsToExport.length}`, pageWidth - marginX, tableTitleY, {
      align: 'right',
    });

    const tableBody = rowsToExport.map((r) => [
      String(r.no),
      r.nama,
      r.relasi,
      r.info,
      r.souvenir,
      r.keterangan,
      r.waktuHadir,
    ]);

    autoTable(doc, {
      startY: tableTitleY + 2.5,
      head: [['No', 'Nama Tamu', 'Relasi', 'Info', 'Souvenir', 'Keterangan', 'Waktu Hadir']],
      body: tableBody,
      theme: 'grid',
      margin: { left: marginX, right: marginX, top: 18, bottom: 16 },
      styles: {
        font: 'helvetica',
        fontSize: 8.3,
        cellPadding: { top: 2.6, bottom: 2.6, left: 2.5, right: 2.5 },
        textColor: [41, 37, 36],
        lineColor: [249, 204, 218],
        lineWidth: 0.2,
        valign: 'middle',
        overflow: 'linebreak',
      },
      headStyles: {
        fillColor: [136, 19, 55],
        textColor: [255, 255, 255],
        fontStyle: 'bold',
        fontSize: 7.8,
        halign: 'center',
        cellPadding: { top: 3, bottom: 3, left: 2, right: 2 },
      },
      alternateRowStyles: {
        fillColor: [255, 248, 250],
      },
      columnStyles: {
        0: { halign: 'center', cellWidth: 10, textColor: [136, 19, 55], fontStyle: 'bold' },
        1: { fontStyle: 'bold', textColor: [59, 10, 18], cellWidth: 44 },
        2: { cellWidth: 34, textColor: [68, 64, 60] },
        3: { halign: 'center', cellWidth: 15 },
        4: { halign: 'center', cellWidth: 21 },
        5: { halign: 'center', cellWidth: 25 },
        6: { halign: 'center', cellWidth: 33, fontSize: 7.8, textColor: [87, 83, 78] },
      },
      didParseCell: (data) => {
        if (data.section === 'body') {
          if (data.column.index === 5) {
            const val = String(data.cell.raw || '');
            if (val === 'Hadir') {
              data.cell.styles.fillColor = [220, 252, 231];
              data.cell.styles.textColor = [21, 128, 61];
              data.cell.styles.fontStyle = 'bold';
            } else {
              data.cell.styles.fillColor = [254, 249, 195];
              data.cell.styles.textColor = [146, 64, 14];
              data.cell.styles.fontStyle = 'bold';
            }
          }
          if (data.column.index === 3) {
            const infoVal = String(data.cell.raw || '');
            if (infoVal === 'VIP') {
              data.cell.styles.fillColor = [59, 10, 18];
              data.cell.styles.textColor = [255, 255, 255];
              data.cell.styles.fontStyle = 'bold';
            } else if (infoVal === 'NON') {
              data.cell.styles.textColor = [87, 83, 78];
            }
          }
        }
      },
    });

    const lastTableY =
      (doc as unknown as { lastAutoTable?: { finalY?: number } }).lastAutoTable?.finalY ?? 120;
    const signatureBlockHeight = 36;
    let sigY = lastTableY + 8;

    if (sigY + signatureBlockHeight > pageHeight - 14) {
      doc.addPage();
      sigY = 22;
    }

    doc.setDrawColor(244, 168, 189);
    doc.setLineWidth(0.3);
    doc.line(marginX, sigY - 3, pageWidth - marginX, sigY - 3);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.2);
    doc.setTextColor(120, 113, 108);
    doc.text(
      'Dokumen ini dihasilkan secara otomatis dari sistem Buku Tamu Digital.',
      marginX,
      sigY + 3
    );

    const signColX = pageWidth - marginX - 62;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(68, 64, 60);
    doc.text(`Depok, ${dateStamp}`, signColX + 31, sigY + 3, { align: 'center' });
    doc.setFont('helvetica', 'bold');
    doc.text('Koordinator / Panitia Buku Tamu', signColX + 31, sigY + 8, {
      align: 'center',
    });

    doc.setDrawColor(120, 113, 108);
    doc.setLineWidth(0.25);
    doc.line(signColX + 5, sigY + 24, signColX + 57, sigY + 24);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(87, 83, 78);
    doc.text('( _________________________ )', signColX + 31, sigY + 28.5, {
      align: 'center',
    });

    const totalPages = doc.getNumberOfPages();
    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);

      if (p > 1) {
        doc.setFont('helvetica', 'italic');
        doc.setFontSize(7.5);
        doc.setTextColor(136, 19, 55);
        doc.text(
          'Laporan Buku Tamu • Lucky Tiyas Nugroho & Ananda Martha Aulia',
          marginX,
          10
        );
        doc.text(`Hal. ${p} / ${totalPages}`, pageWidth - marginX, 10, {
          align: 'right',
        });
        doc.setDrawColor(244, 168, 189);
        doc.setLineWidth(0.2);
        doc.line(marginX, 12, pageWidth - marginX, 12);
      }

      const footerY = pageHeight - 8;
      doc.setDrawColor(231, 229, 228);
      doc.setLineWidth(0.2);
      doc.line(marginX, footerY - 3.5, pageWidth - marginX, footerY - 3.5);

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.5);
      doc.setTextColor(120, 113, 108);
      doc.text(
        'Lucky Tiyas Nugroho & Ananda Martha Aulia • Rekap Buku Tamu',
        marginX,
        footerY
      );
      doc.setFont('helvetica', 'bold');
      doc.text(`Halaman ${p} dari ${totalPages}`, pageWidth - marginX, footerY, {
        align: 'right',
      });
    }

    const todayStr = now.toISOString().slice(0, 10);
    doc.save(`Laporan_Buku_Tamu_Lucky_Ananda_${todayStr}.pdf`);
    showToast('success', 'Laporan PDF (.pdf) berhasil diunduh.');
  };

  if (checkingAuth) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#fff8fa] text-rose-950">
        <div className="flex items-center gap-3 rounded-2xl bg-white px-6 py-4 shadow-sm border border-rose-100">
          <Loader2 className="h-5 w-5 animate-spin text-rose-600" />
          <span className="text-sm font-medium">Memeriksa sesi panitia...</span>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gradient-to-b from-[#fff5f7] via-[#fffafc] to-[#fdf6f8] text-stone-800 pb-14">
      {toast && (
        <div className="fixed top-4 right-4 z-50 max-w-sm">
          <div
            className={`flex items-start gap-2.5 rounded-2xl px-4 py-3 text-sm font-medium shadow-lg border ${
              toast.type === 'success'
                ? 'bg-emerald-950 text-emerald-50 border-emerald-800'
                : 'bg-rose-950 text-rose-50 border-rose-800'
            }`}
          >
            {toast.type === 'success' ? (
              <CheckCircle2 className="h-4 w-4 mt-0.5 shrink-0 text-emerald-400" />
            ) : (
              <AlertCircle className="h-4 w-4 mt-0.5 shrink-0 text-rose-400" />
            )}
            <span>{toast.text}</span>
          </div>
        </div>
      )}

      <header className="bg-[#3b0a12] text-white border-b border-rose-900/60 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <div className="inline-flex items-center gap-1.5 rounded-full bg-rose-900/70 border border-rose-700/50 px-3 py-0.5 text-[11px] font-semibold tracking-wider uppercase text-rose-200 mb-1">
              <Sparkles className="h-3 w-3 text-rose-300" />
              Buku Tamu Digital • 6 Desember 2026
            </div>
            <h1 className="text-lg sm:text-xl font-bold tracking-tight text-white">
              Lucky Tiyas Nugroho & Ananda Martha Aulia
            </h1>
            {userEmail && (
              <p className="text-xs text-rose-200/80 mt-0.5">
                Panitia aktif: <span className="font-medium text-white">{userEmail}</span>
              </p>
            )}
          </div>

          <div className="flex items-center gap-2 self-start sm:self-auto">
            <button
              type="button"
              onClick={handleLogout}
              className="inline-flex items-center gap-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-white px-3.5 py-2 text-xs font-semibold transition cursor-pointer"
            >
              <LogOut className="h-3.5 w-3.5" />
              Keluar
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 pt-6 space-y-6">
        <section className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div className="rounded-2xl bg-white border border-rose-100 p-4 shadow-xs flex items-center justify-between">
            <div>
              <p className="text-xs font-semibold uppercase tracking-wider text-rose-900/70">
                Total Tamu
              </p>
              <p className="text-2xl font-bold text-rose-950 mt-1">{stats.total}</p>
              <p className="text-xs text-stone-500 mt-0.5">Seluruh data terdaftar</p>
            </div>
            <div className="h-11 w-11 rounded-2xl bg-rose-50 text-rose-700 flex items-center justify-center">
              <Users className="h-5 w-5" />
            </div>
          </div>

          <div className="rounded-2xl bg-white border border-emerald-100 p-4 shadow-xs flex items-center justify-between">
            <div>
              <p className="text-xs font-semibold uppercase tracking-wider text-emerald-800/80">
                Sudah Hadir
              </p>
              <p className="text-2xl font-bold text-emerald-700 mt-1">{stats.hadir}</p>
              <p className="text-xs text-emerald-700/80 mt-0.5">
                {stats.persentase}% tingkat kehadiran
              </p>
            </div>
            <div className="h-11 w-11 rounded-2xl bg-emerald-50 text-emerald-600 flex items-center justify-center">
              <CheckCircle2 className="h-5 w-5" />
            </div>
          </div>

          <div className="rounded-2xl bg-white border border-amber-100 p-4 shadow-xs flex items-center justify-between">
            <div>
              <p className="text-xs font-semibold uppercase tracking-wider text-amber-800/80">
                Belum Hadir
              </p>
              <p className="text-2xl font-bold text-amber-700 mt-1">{stats.belum}</p>
              <p className="text-xs text-stone-500 mt-0.5">Menunggu check-in</p>
            </div>
            <div className="h-11 w-11 rounded-2xl bg-amber-50 text-amber-600 flex items-center justify-center">
              <Clock className="h-5 w-5" />
            </div>
          </div>
        </section>

        <section className="rounded-2xl bg-white border border-rose-100 p-4 sm:p-5 shadow-xs space-y-4">
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
            <div className="relative flex-1">
              <Search className="h-4 w-4 text-stone-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari nama tamu, relasi, VIP/NON, atau souvenir..."
                className="w-full rounded-xl border border-stone-200 bg-stone-50/60 focus:bg-white focus:border-rose-400 focus:ring-2 focus:ring-rose-100 pl-10 pr-4 py-2.5 text-sm outline-none transition"
              />
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={openAddModal}
                className="inline-flex items-center gap-1.5 rounded-xl bg-rose-700 hover:bg-rose-800 text-white px-4 py-2.5 text-xs sm:text-sm font-semibold shadow-xs transition cursor-pointer"
              >
                <UserPlus className="h-4 w-4" />
                Tambah Tamu
              </button>

              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportExcel}
                className="hidden"
              />
              <button
                type="button"
                disabled={importing}
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-xl border border-stone-200 bg-white hover:bg-stone-50 text-stone-700 px-3.5 py-2.5 text-xs sm:text-sm font-semibold transition cursor-pointer disabled:opacity-60"
              >
                {importing ? (
                  <Loader2 className="h-4 w-4 animate-spin text-rose-600" />
                ) : (
                  <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                )}
                {importing ? 'Mengimpor...' : 'Import Excel'}
              </button>

              <div className="relative" ref={exportMenuRef}>
                <button
                  type="button"
                  onClick={() => setExportMenuOpen((prev) => !prev)}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-rose-200 bg-rose-50/70 hover:bg-rose-100/70 text-rose-900 px-3.5 py-2.5 text-xs sm:text-sm font-semibold transition cursor-pointer"
                >
                  <Download className="h-4 w-4" />
                  Export
                  <ChevronDown className="h-3.5 w-3.5" />
                </button>

                {exportMenuOpen && (
                  <div className="absolute right-0 mt-1.5 w-48 rounded-xl bg-white border border-stone-200 shadow-lg py-1.5 z-30">
                    <button
                      type="button"
                      onClick={handleExportExcel}
                      className="w-full flex items-center gap-2 px-3.5 py-2 text-left text-xs sm:text-sm text-stone-700 hover:bg-rose-50 transition cursor-pointer"
                    >
                      <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                      Export Excel (.xlsx)
                    </button>
                    <button
                      type="button"
                      onClick={handleExportPdf}
                      className="w-full flex items-center gap-2 px-3.5 py-2 text-left text-xs sm:text-sm text-stone-700 hover:bg-rose-50 transition cursor-pointer"
                    >
                      <FileText className="h-4 w-4 text-rose-600" />
                      Export PDF (.pdf)
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 pt-1 border-t border-stone-100">
            <span className="inline-flex items-center gap-1 text-xs font-semibold text-stone-500 mr-1">
              <Filter className="h-3.5 w-3.5" />
              Filter:
            </span>

            <select
              value={statusFilter}
              onChange={(e) =>
                setStatusFilter(e.target.value as 'all' | 'hadir' | 'belum')
              }
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Kehadiran</option>
              <option value="hadir">Sudah Hadir</option>
              <option value="belum">Belum Hadir</option>
            </select>

            <select
              value={relasiFilter}
              onChange={(e) => setRelasiFilter(e.target.value)}
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Relasi</option>
              {uniqueRelasi.map((rel) => (
                <option key={rel} value={rel}>
                  {rel}
                </option>
              ))}
            </select>

            <select
              value={infoFilter}
              onChange={(e) => setInfoFilter(e.target.value)}
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Info (VIP/NON)</option>
              {uniqueInfo.map((inf) => (
                <option key={inf} value={inf}>
                  {inf}
                </option>
              ))}
            </select>

            <select
              value={souvenirFilter}
              onChange={(e) => setSouvenirFilter(e.target.value)}
              className="rounded-xl border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 outline-none focus:border-rose-400"
            >
              <option value="all">Semua Souvenir</option>
              {uniqueSouvenir.map((souv) => (
                <option key={souv} value={souv}>
                  {souv}
                </option>
              ))}
            </select>

            {hasActiveFilter && (
              <button
                type="button"
                onClick={resetFilters}
                className="inline-flex items-center gap-1 rounded-xl bg-stone-100 hover:bg-stone-200 text-stone-700 px-3 py-1.5 text-xs font-semibold transition cursor-pointer"
              >
                <RotateCcw className="h-3 w-3" />
                Reset
              </button>
            )}

            <span className="ml-auto text-xs text-stone-500">
              Menampilkan <strong className="text-stone-800">{filteredGuests.length}</strong> dari{' '}
              <strong className="text-stone-800">{guests.length}</strong> tamu
            </span>
          </div>
        </section>

        <section className="space-y-3">
          {loadingGuests ? (
            <div className="rounded-2xl bg-white border border-rose-100 p-10 text-center text-stone-500 flex flex-col items-center justify-center gap-2">
              <Loader2 className="h-6 w-6 animate-spin text-rose-600" />
              <span className="text-sm">Memuat daftar tamu...</span>
            </div>
          ) : filteredGuests.length === 0 ? (
            <div className="rounded-2xl bg-white border border-rose-100 p-10 text-center space-y-2">
              <p className="text-sm font-semibold text-stone-700">
                Tidak ada data tamu yang cocok dengan filter saat ini.
              </p>
              {hasActiveFilter && (
                <button
                  type="button"
                  onClick={resetFilters}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-800 px-3.5 py-1.5 text-xs font-semibold transition cursor-pointer"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  Reset Semua Filter
                </button>
              )}
            </div>
          ) : (
            <>
              <div className="hidden md:block rounded-2xl bg-white border border-rose-100 shadow-xs overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-rose-950 text-rose-50 text-xs uppercase tracking-wider">
                        <th className="py-3.5 px-3 text-center w-14">No</th>
                        <th className="py-3.5 px-4">Nama Tamu</th>
                        <th className="py-3.5 px-3">Relasi</th>
                        <th className="py-3.5 px-3 text-center w-24">Info</th>
                        <th className="py-3.5 px-3 text-center w-28">Souvenir</th>
                        <th className="py-3.5 px-3 text-center w-36">Kehadiran</th>
                        <th className="py-3.5 px-3 text-center w-40">Waktu Hadir</th>
                        <th className="py-3.5 px-4 text-right w-28">Aksi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-stone-100 text-sm">
                      {filteredGuests.map((guest, idx) => {
                        const isHadir = Boolean(guest.keterangan);
                        const infoLabel = formatInfoVipValue(guest.info || '') || '-';
                        const souvenirLabel =
                          formatSouvenirValue(guest.souvenir || '') || '-';
                        const relasiLabel = formatRelasiValue(guest.relasi || '') || '-';

                        return (
                          <tr
                            key={guest.id}
                            className={`transition ${
                              isHadir ? 'bg-emerald-50/35 hover:bg-emerald-50/60' : 'hover:bg-rose-50/30'
                            }`}
                          >
                            <td className="py-3 px-3 text-center font-semibold text-stone-500">
                              {idx + 1}
                            </td>
                            <td className="py-3 px-4 font-semibold text-stone-900">
                              {guest.nama}
                            </td>
                            <td className="py-3 px-3 text-stone-600">{relasiLabel}</td>
                            <td className="py-3 px-3 text-center">
                              {infoLabel === 'VIP' ? (
                                <span className="inline-flex items-center rounded-full bg-rose-950 text-white px-2.5 py-0.5 text-xs font-bold">
                                  VIP
                                </span>
                              ) : (
                                <span className="inline-flex items-center rounded-full bg-stone-100 text-stone-600 px-2.5 py-0.5 text-xs font-medium">
                                  {infoLabel}
                                </span>
                              )}
                            </td>
                            <td className="py-3 px-3 text-center">
                              <span className="inline-flex items-center rounded-lg bg-rose-50 text-rose-900 border border-rose-100 px-2.5 py-0.5 text-xs font-semibold">
                                {souvenirLabel}
                              </span>
                            </td>
                            <td className="py-3 px-3 text-center">
                              <button
                                type="button"
                                onClick={() => setConfirmGuest(guest)}
                                className={`inline-flex items-center gap-1.5 rounded-full px-3 py-1 text-xs font-semibold transition cursor-pointer ${
                                  isHadir
                                    ? 'bg-emerald-100 text-emerald-800 hover:bg-emerald-200'
                                    : 'bg-amber-100 text-amber-800 hover:bg-amber-200'
                                }`}
                              >
                                <span
                                  className={`h-4 w-4 rounded-full flex items-center justify-center ${
                                    isHadir
                                      ? 'bg-emerald-600 text-white'
                                      : 'border border-amber-500 bg-white'
                                  }`}
                                >
                                  {isHadir && <Check className="h-2.5 w-2.5 stroke-[3]" />}
                                </span>
                                {isHadir ? 'Hadir' : 'Belum Hadir'}
                              </button>
                            </td>
                            <td className="py-3 px-3 text-center text-xs text-stone-500">
                              {guest.waktu
                                ? new Date(guest.waktu).toLocaleString('id-ID', {
                                    dateStyle: 'medium',
                                    timeStyle: 'short',
                                  })
                                : '-'}
                            </td>
                            <td className="py-3 px-4 text-right">
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => openEditModal(guest)}
                                  title="Edit tamu"
                                  className="p-1.5 rounded-lg text-stone-500 hover:text-rose-700 hover:bg-rose-50 transition cursor-pointer"
                                >
                                  <Edit3 className="h-4 w-4" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setDeletingGuest(guest)}
                                  title="Hapus tamu"
                                  className="p-1.5 rounded-lg text-stone-500 hover:text-red-700 hover:bg-red-50 transition cursor-pointer"
                                >
                                  <Trash2 className="h-4 w-4" />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="grid grid-cols-1 gap-3 md:hidden">
                {filteredGuests.map((guest, idx) => {
                  const isHadir = Boolean(guest.keterangan);
                  const infoLabel = formatInfoVipValue(guest.info || '') || '-';
                  const souvenirLabel = formatSouvenirValue(guest.souvenir || '') || '-';
                  const relasiLabel = formatRelasiValue(guest.relasi || '') || '-';

                  return (
                    <div
                      key={guest.id}
                      className={`rounded-2xl border p-4 shadow-xs space-y-3 ${
                        isHadir
                          ? 'bg-emerald-50/40 border-emerald-200/80'
                          : 'bg-white border-rose-100'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div>
                          <span className="text-[11px] font-bold text-rose-800/70">
                            #{idx + 1}
                          </span>
                          <h3 className="text-base font-bold text-stone-900">
                            {guest.nama}
                          </h3>
                          <p className="text-xs text-stone-500">{relasiLabel}</p>
                        </div>

                        <div className="flex items-center gap-1">
                          {infoLabel === 'VIP' && (
                            <span className="rounded-full bg-rose-950 text-white px-2.5 py-0.5 text-[11px] font-bold">
                              VIP
                            </span>
                          )}
                          <button
                            type="button"
                            onClick={() => openEditModal(guest)}
                            className="p-2 rounded-xl text-stone-500 hover:bg-stone-100 cursor-pointer"
                          >
                            <Edit3 className="h-4 w-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setDeletingGuest(guest)}
                            className="p-2 rounded-xl text-stone-500 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </div>
                      </div>

                      <div className="flex items-center justify-between gap-2 pt-2 border-t border-stone-100">
                        <div className="text-xs text-stone-600 space-y-0.5">
                          <div>
                            Souvenir:{' '}
                            <strong className="text-rose-900">{souvenirLabel}</strong>
                          </div>
                          {guest.waktu && (
                            <div className="text-[11px] text-stone-400">
                              {new Date(guest.waktu).toLocaleString('id-ID', {
                                dateStyle: 'medium',
                                timeStyle: 'short',
                              })}
                            </div>
                          )}
                        </div>

                        <button
                          type="button"
                          onClick={() => setConfirmGuest(guest)}
                          className={`inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-semibold transition cursor-pointer ${
                            isHadir
                              ? 'bg-emerald-600 text-white hover:bg-emerald-700'
                              : 'bg-amber-100 text-amber-900 hover:bg-amber-200'
                          }`}
                        >
                          {isHadir ? (
                            <>
                              <Check className="h-3.5 w-3.5 stroke-[3]" />
                              Hadir
                            </>
                          ) : (
                            'Konfirmasi Hadir'
                          )}
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </section>
      </main>

      {confirmGuest && (
        <div className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="w-full max-w-md rounded-2xl bg-white p-5 shadow-xl border border-rose-100 space-y-4">
            <div className="flex items-start justify-between">
              <div>
                <h3 className="text-base font-bold text-stone-900">
                  Konfirmasi Kehadiran Tamu
                </h3>
                <p className="text-xs text-stone-500 mt-0.5">
                  Perbarui status check-in tamu di buku tamu digital
                </p>
              </div>
              <button
                type="button"
                onClick={() => setConfirmGuest(null)}
                className="p-1 rounded-lg text-stone-400 hover:text-stone-700 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="rounded-xl bg-rose-50/70 border border-rose-100 p-3.5 text-sm">
              <p className="font-bold text-rose-950">{confirmGuest.nama}</p>
              <p className="text-xs text-stone-600 mt-0.5">
                {formatRelasiValue(confirmGuest.relasi || '') || 'Tanpa relasi'} • Souvenir:{' '}
                <strong>{formatSouvenirValue(confirmGuest.souvenir || '') || '-'}</strong>
              </p>
            </div>

            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                disabled={confirmLoading}
                onClick={() => setConfirmGuest(null)}
                className="rounded-xl border border-stone-200 px-4 py-2 text-xs font-semibold text-stone-700 hover:bg-stone-50 cursor-pointer"
              >
                Batal
              </button>

              {confirmGuest.keterangan ? (
                <button
                  type="button"
                  disabled={confirmLoading}
                  onClick={() => handleConfirmAttendance(false)}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-amber-600 hover:bg-amber-700 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
                >
                  {confirmLoading && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                  Batalkan Status Hadir
                </button>
              ) : (
                <button
                  type="button"
                  disabled={confirmLoading}
                  onClick={() => handleConfirmAttendance(true)}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
                >
                  {confirmLoading && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                  Tandai Hadir Sekarang
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {isFormModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-4">
          <form
            onSubmit={handleSaveForm}
            className="w-full max-w-lg rounded-2xl bg-white p-5 sm:p-6 shadow-xl border border-rose-100 space-y-4"
          >
            <div className="flex items-start justify-between">
              <div>
                <h3 className="text-base font-bold text-stone-900">
                  {editingGuest ? 'Edit Data Tamu' : 'Tambah Tamu Baru'}
                </h3>
                <p className="text-xs text-stone-500 mt-0.5">
                  Lengkapi informasi tamu undangan pernikahan
                </p>
              </div>
              <button
                type="button"
                onClick={() => setIsFormModalOpen(false)}
                className="p-1 rounded-lg text-stone-400 hover:text-stone-700 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="space-y-3">
              <div>
                <label className="block text-xs font-semibold text-stone-700 mb-1">
                  Nama Tamu *
                </label>
                <input
                  type="text"
                  required
                  value={formState.nama}
                  onChange={(e) =>
                    setFormState((prev) => ({ ...prev, nama: e.target.value }))
                  }
                  placeholder="Contoh: Budi Santoso & Keluarga"
                  className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-stone-700 mb-1">
                    Relasi
                  </label>
                  <input
                    type="text"
                    list="relasi-options"
                    value={formState.relasi}
                    onChange={(e) =>
                      setFormState((prev) => ({ ...prev, relasi: e.target.value }))
                    }
                    placeholder="Pilih atau ketik relasi"
                    className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400"
                  />
                  <datalist id="relasi-options">
                    {uniqueRelasi.map((rel) => (
                      <option key={rel} value={rel} />
                    ))}
                  </datalist>
                </div>

                <div>
                  <label className="block text-xs font-semibold text-stone-700 mb-1">
                    Info (VIP / NON)
                  </label>
                  <select
                    value={formState.info}
                    onChange={(e) =>
                      setFormState((prev) => ({ ...prev, info: e.target.value }))
                    }
                    className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400 bg-white"
                  >
                    <option value="">- Kosong -</option>
                    <option value="VIP">VIP</option>
                    <option value="NON">NON</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-stone-700 mb-1">
                  Souvenir
                </label>
                <select
                  value={formState.souvenir}
                  onChange={(e) =>
                    setFormState((prev) => ({ ...prev, souvenir: e.target.value }))
                  }
                  className="w-full rounded-xl border border-stone-200 px-3.5 py-2 text-sm outline-none focus:border-rose-400 bg-white"
                >
                  <option value="">- Kosong -</option>
                  {SOUVENIR_CODES.map((code) => (
                    <option key={code} value={code}>
                      {code}
                    </option>
                  ))}
                </select>
              </div>

              <label className="flex items-center gap-2.5 pt-1 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={formState.keterangan}
                  onChange={(e) =>
                    setFormState((prev) => ({ ...prev, keterangan: e.target.checked }))
                  }
                  className="h-4 w-4 rounded border-stone-300 text-rose-700 focus:ring-rose-500"
                />
                <span className="text-xs sm:text-sm font-medium text-stone-700">
                  Tandai sudah hadir
                </span>
              </label>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-stone-100">
              <button
                type="button"
                disabled={savingForm}
                onClick={() => setIsFormModalOpen(false)}
                className="rounded-xl border border-stone-200 px-4 py-2 text-xs font-semibold text-stone-700 hover:bg-stone-50 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="submit"
                disabled={savingForm}
                className="inline-flex items-center gap-1.5 rounded-xl bg-rose-700 hover:bg-rose-800 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
              >
                {savingForm && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                {editingGuest ? 'Simpan Perubahan' : 'Simpan Tamu'}
              </button>
            </div>
          </form>
        </div>
      )}

      {deletingGuest && (
        <div className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="w-full max-w-sm rounded-2xl bg-white p-5 shadow-xl border border-rose-100 space-y-4">
            <div>
              <h3 className="text-base font-bold text-stone-900">Hapus Data Tamu?</h3>
              <p className="text-xs text-stone-600 mt-1">
                Tamu <strong className="text-stone-900">{deletingGuest.nama}</strong> akan
                dihapus permanen dari daftar.
              </p>
            </div>

            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                disabled={deletingLoading}
                onClick={() => setDeletingGuest(null)}
                className="rounded-xl border border-stone-200 px-4 py-2 text-xs font-semibold text-stone-700 hover:bg-stone-50 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={deletingLoading}
                onClick={handleDeleteGuest}
                className="inline-flex items-center gap-1.5 rounded-xl bg-red-600 hover:bg-red-700 text-white px-4 py-2 text-xs font-semibold cursor-pointer disabled:opacity-60"
              >
                {deletingLoading && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                Hapus
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}