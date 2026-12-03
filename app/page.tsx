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
  List,
  Rows,
} from 'lucide-react';

const TABLE_ROW_LIMIT = 5;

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
    normalized.startsWith('kode b') ||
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
  return [
    '1',
    'true',
    'ya',
    'yes',
    'hadir',
    'v',
    '✓',
    '✔',
    'check',
    'checked',
    'x',
  ].includes(clean);
}

export default function BukuTamuPage() {
  const router = useRouter();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const exportMenuRef = useRef<HTMLDivElement | null>(null);

  const [userEmail, setUserEmail] = useState<string | null>(null);
  const [checkingAuth, setCheckingAuth] = useState(true);
  const [guests, setGuests] = useState<Guest[]>([]);
  const [loadingGuests, setLoadingGuests] = useState(false);

  // Menyimpan timestamp interaksi terbaru per guest.id saat dikonfirmasi hadir atau diedit
  const [recentPriorityMap, setRecentPriorityMap] = useState<Record<string | number, number>>({});
  const [showAllRows, setShowAllRows] = useState(false);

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

  const bumpGuestToTop = (guestId: string | number) => {
    setRecentPriorityMap((prev) => ({
      ...prev,
      [guestId]: Date.now(),
    }));
  };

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
              bumpGuestToTop(updated.id);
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

  // Urutkan tamu yang baru diubah/dikonfirmasi hadir ke paling atas, tanpa menghilangkan urutan bawaan lainnya
  const prioritizedGuests = useMemo(() => {
    return guests
      .map((guest, originalIndex) => ({
        guest,
        originalIndex,
        priorityTs: recentPriorityMap[guest.id] ?? 0,
      }))
      .sort((a, b) => {
        if (a.priorityTs > 0 || b.priorityTs > 0) {
          if (a.priorityTs !== b.priorityTs) {
            return b.priorityTs - a.priorityTs;
          }
        }
        return a.originalIndex - b.originalIndex;
      })
      .map((item) => item.guest);
  }, [guests, recentPriorityMap]);

  const filteredGuests = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return prioritizedGuests.filter((g) => {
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
  }, [
    prioritizedGuests,
    searchQuery,
    statusFilter,
    relasiFilter,
    infoFilter,
    souvenirFilter,
  ]);

  // Batasi maksimal 5 baris secara default; tampilkan semua saat filter/search aktif atau tombol "Tampilkan Semua" ditekan
  const shouldShowAll = hasActiveFilter || showAllRows;
  const displayedGuests = useMemo(() => {
    if (shouldShowAll) return filteredGuests;
    return filteredGuests.slice(0, TABLE_ROW_LIMIT);
  }, [filteredGuests, shouldShowAll]);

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
    bumpGuestToTop(confirmGuest.id);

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
      bumpGuestToTop(editingGuest.id);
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
    setRecentPriorityMap((prev) => {
      const next = { ...prev };
      delete next[deletingGuest.id];
      return next;
    });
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
            'vip/ non',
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
      const msg =
        err instanceof Error ? err.message : 'Terjadi kesalahan saat membaca file.';
      showToast('error', `Import gagal: ${msg}`);
    } finally {
      setImporting(false);
      e.target.value = '';
    }
  };

  // Export tetap menggunakan seluruh data (bukan hanya 5 baris tampilan tabel)
  const rowsToExport = useMemo(() => {
    const sourceList = hasActiveFilter ? filteredGuests : guests;
    return sourceList.map((g, index) => {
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
              data.cell.fillColor = [220, 252, 231];
              data.cell.textColor = [21, 128, 61];
              data.cell.fontStyle = 'bold';
            } else {
              data.cell.fillColor = [254, 249, 195];
              data.cell.textColor = [146, 64, 14];
              data.cell.fontStyle = 'bold';
            }
          }
          if (data.column.index === 3) {
            const infoVal = String(data.cell.raw || '');
            if (infoVal === 'VIP') {
              data.cell.fillColor = [59, 10, 18];
              data.cell.textColor = [255, 255, 255];
              data.cell.fontStyle = 'bold';
            } else if (infoVal === 'NON') {
              data.cell.textColor = [87, 83, 78];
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
    doc.text('( ______________________ )', signColX + 31, sigY + 28.5, {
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
          'Laporan Buku Tamu Lucky Tiyas Nugroho & Ananda Martha Aulia',
          marginX,
          10
        );
        doc.text(`Hal. ${p}/${totalPages}`, pageWidth - marginX, 10, {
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
    showToast('success', 'Laporan PDF (.pdf) profesional berhasil diunduh.');
  };

  const formatWaktu = (isoString: string | null) => {
    if (!isoString) return '-';
    return new Date(isoString).toLocaleTimeString('id-ID', {
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    });
  };

  if (checkingAuth) {
    return (
      <div className="min-h-screen flex flex-col items-center justify-center bg-white gap-3 px-4">
        <Loader2 className="w-8 h-8 animate-spin text-[#7F1D1D]" />
        <p className="text-xs font-medium tracking-widest uppercase text-[#7F1D1D]/70 text-center">
          Memuat Buku Tamu...
        </p>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-white text-stone-800 selection:bg-[#F4A8BD]/40 selection:text-[#4A0404] overflow-x-clip">
      {toast && (
        <div
          className={`fixed bottom-4 left-4 right-4 sm:left-auto sm:right-6 sm:bottom-6 z-50 flex items-center gap-3 px-4 py-3 rounded-2xl shadow-xl text-xs sm:text-sm font-medium border transition-all ${
            toast.type === 'success'
              ? 'bg-[#00A859] text-white border-[#22C55E]'
              : 'bg-red-600 text-white border-red-500'
          }`}
        >
          {toast.type === 'success' ? (
            <span className="w-5 h-5 rounded-full bg-white/20 text-white flex items-center justify-center shrink-0">
              <Check className="w-3.5 h-3.5" />
            </span>
          ) : (
            <AlertCircle className="w-4 h-4 shrink-0" />
          )}
          <span className="leading-snug">{toast.text}</span>
        </div>
      )}

      <header className="bg-white/95 backdrop-blur-xs border-b border-[#F4A8BD]/60 sticky top-0 z-20 shadow-2xs">
        <div className="h-1.5 w-full bg-gradient-to-r from-[#4A0404] via-[#7F1D1D] via-[#B82548] to-[#F4A8BD]" />
        <div className="max-w-7xl mx-auto px-3.5 sm:px-6 lg:px-8 py-2.5 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <h1 className="text-[11px] sm:text-sm font-semibold uppercase tracking-[0.1em] sm:tracking-[0.14em] text-[#4A0404] truncate">
              Lucky Tiyas Nugroho <span className="text-[#B82548] font-normal">&</span>{' '}
              <span className="text-[#7F1D1D]">Ananda Martha Aulia</span>
            </h1>
            <span className="hidden sm:inline-flex items-center gap-1 text-[10px] text-[#007A40] bg-[#E8FBF1] border border-[#22C55E]/40 px-2 py-0.5 rounded-full font-medium shrink-0">
              <span className="w-1.5 h-1.5 rounded-full bg-[#00A859] animate-pulse" />
              Realtime
            </span>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <span className="hidden lg:inline text-xs font-medium text-[#7F1D1D]/80 pr-2.5 border-r border-[#F4A8BD]/70">
              {userEmail}
            </span>
            <button
              onClick={handleLogout}
              className="inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1.5 text-xs font-semibold text-[#4A0404] bg-[#FFF2F6] hover:bg-[#FDE0E8] border border-[#F4A8BD] rounded-lg transition cursor-pointer"
            >
              <LogOut className="w-3.5 h-3.5 text-[#7F1D1D]" />
              <span>Keluar</span>
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-3.5 sm:px-6 lg:px-8 py-5 sm:py-7 space-y-5 sm:space-y-6">
        <section className="grid grid-cols-1 sm:grid-cols-3 gap-3 sm:gap-4">
          <div className="group rounded-2xl p-4 sm:p-5 bg-[#FFF2F6] border border-[#F4A8BD]/80 shadow-xs hover:shadow-md hover:border-[#B82548]/65 hover:ring-1 hover:ring-[#9F1239]/15 hover:-translate-y-0.5 transition-all duration-200 relative overflow-hidden">
            <div className="absolute top-0 left-0 right-0 h-1.5 bg-gradient-to-r from-[#4A0404] via-[#7F1D1D] via-[#B82548] to-[#F4A8BD]" />
            <div className="flex items-center justify-between gap-3">
              <div>
                <p className="text-[11px] sm:text-xs font-bold text-[#7F1D1D] uppercase tracking-wider">
                  Total Undangan
                </p>
                <div className="flex items-baseline gap-2 mt-1">
                  <p className="text-2xl sm:text-3xl font-bold text-[#4A0404]">{stats.total}</p>
                  <span className="text-xs text-[#7F1D1D]/75 font-medium">tamu</span>
                </div>
              </div>
              <div className="w-11 h-11 sm:w-12 sm:h-12 rounded-2xl bg-white text-[#7F1D1D] border border-[#F4A8BD] shadow-2xs flex items-center justify-center transition-transform duration-200 group-hover:scale-105 shrink-0">
                <Users className="w-5 h-5 sm:w-6 sm:h-6" />
              </div>
            </div>
          </div>

          <div className="group rounded-2xl p-4 sm:p-5 bg-gradient-to-br from-[#E8FBF1] via-[#D1F7E3] to-[#B7F0D2] border border-[#22C55E]/50 shadow-xs hover:shadow-md hover:border-[#00A859]/75 hover:ring-1 hover:ring-[#007A40]/15 hover:-translate-y-0.5 transition-all duration-200 relative overflow-hidden">
            <div className="absolute top-0 left-0 right-0 h-1.5 bg-gradient-to-r from-[#007A40] via-[#00A859] to-[#22C55E]" />
            <div className="flex items-center justify-between gap-3">
              <div>
                <p className="text-[11px] sm:text-xs font-bold text-[#007A40] uppercase tracking-wider">
                  Sudah Hadir
                </p>
                <div className="flex items-baseline gap-2 mt-1">
                  <p className="text-2xl sm:text-3xl font-bold text-[#006837]">{stats.hadir}</p>
                  <span className="text-xs font-semibold px-2.5 py-0.5 rounded-full bg-[#00A859] text-white border border-[#22C55E]/60 shadow-2xs">
                    {stats.persentase}%
                  </span>
                </div>
              </div>
              <div className="w-11 h-11 sm:w-12 sm:h-12 rounded-2xl bg-[#00A859] text-white border border-[#22C55E]/60 shadow-2xs flex items-center justify-center transition-transform duration-200 group-hover:scale-105 shrink-0">
                <CheckCircle2 className="w-5 h-5 sm:w-6 sm:h-6" />
              </div>
            </div>
            <div className="mt-2.5 h-1.5 w-full rounded-full bg-white/80 overflow-hidden border border-[#22C55E]/30">
              <div
                className="h-full bg-[#00A859] rounded-full transition-all duration-300"
                style={{ width: `${stats.persentase}%` }}
              />
            </div>
          </div>

          <div className="group rounded-2xl p-4 sm:p-5 bg-gradient-to-br from-amber-50 via-[#FEF3C7] to-yellow-100/90 border border-amber-300/90 shadow-xs hover:shadow-md hover:border-amber-500/75 hover:ring-1 hover:ring-amber-700/15 hover:-translate-y-0.5 transition-all duration-200 relative overflow-hidden">
            <div className="absolute top-0 left-0 right-0 h-1.5 bg-gradient-to-r from-amber-600 via-amber-400 to-yellow-300" />
            <div className="flex items-center justify-between gap-3">
              <div>
                <p className="text-[11px] sm:text-xs font-bold text-amber-900 uppercase tracking-wider">
                  Belum Hadir
                </p>
                <div className="flex items-baseline gap-2 mt-1">
                  <p className="text-2xl sm:text-3xl font-bold text-amber-950">{stats.belum}</p>
                  <span className="text-xs text-amber-900/80 font-semibold">menunggu</span>
                </div>
              </div>
              <div className="w-11 h-11 sm:w-12 sm:h-12 rounded-2xl bg-gradient-to-br from-amber-500 to-yellow-400 text-amber-950 border border-amber-300 shadow-2xs flex items-center justify-center transition-transform duration-200 group-hover:scale-105 shrink-0">
                <Clock className="w-5 h-5 sm:w-6 sm:h-6" />
              </div>
            </div>
          </div>
        </section>

        <section className="rounded-2xl p-3.5 sm:p-5 bg-white border border-[#9F1239]/55 ring-1 ring-[#4A0404]/10 shadow-2xs hover:shadow-md hover:border-[#7F1D1D]/80 hover:ring-2 hover:ring-[#9F1239]/15 transition-all duration-200 space-y-3.5 sm:space-y-4">
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div className="relative flex-1">
              <Search className="w-4 h-4 text-[#E11D48]/80 absolute left-3.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Ketik nama tamu, relasi, info, atau souvenir..."
                className="w-full pl-10 pr-9 py-2.5 text-sm bg-white border border-[#F4A8BD] rounded-xl shadow-2xs focus:outline-none focus:ring-2 focus:ring-[#F43F5E] focus:border-[#E11D48] transition"
              />
              {searchQuery && (
                <button
                  onClick={() => setSearchQuery('')}
                  className="text-[#E11D48]/70 hover:text-[#9F1239] absolute right-3 top-1/2 -translate-y-1/2 cursor-pointer"
                  aria-label="Hapus pencarian"
                >
                  <X className="w-4 h-4" />
                </button>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2 sm:gap-2.5">
              <button
                onClick={openAddModal}
                className="flex-1 sm:flex-initial inline-flex items-center justify-center gap-2 px-3.5 sm:px-4 py-2.5 bg-[#E11D48] hover:bg-[#BE123C] text-white text-xs sm:text-sm font-semibold rounded-xl shadow-xs hover:shadow transition cursor-pointer"
              >
                <UserPlus className="w-4 h-4 shrink-0" />
                <span>Tambah Tamu</span>
              </button>

              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx, .xls, .csv"
                onChange={handleImportExcel}
                className="hidden"
              />
              <button
                onClick={() => fileInputRef.current?.click()}
                disabled={importing}
                className="flex-1 sm:flex-initial inline-flex items-center justify-center gap-2 px-3.5 py-2.5 bg-[#00A859] hover:bg-[#008F4C] disabled:opacity-60 text-white border border-[#22C55E] text-xs sm:text-sm font-semibold rounded-xl shadow-xs hover:shadow transition cursor-pointer"
              >
                {importing ? (
                  <Loader2 className="w-4 h-4 animate-spin shrink-0" />
                ) : (
                  <FileSpreadsheet className="w-4 h-4 shrink-0" />
                )}
                <span>{importing ? 'Mengimpor...' : 'Import Excel'}</span>
              </button>

              <div className="relative w-full sm:w-auto" ref={exportMenuRef}>
                <button
                  type="button"
                  onClick={() => setExportMenuOpen((prev) => !prev)}
                  className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-3.5 py-2.5 bg-white hover:bg-[#FFF2F6] text-[#9F1239] border border-[#F4A8BD] text-xs sm:text-sm font-semibold rounded-xl shadow-2xs transition cursor-pointer"
                >
                  <Download className="w-4 h-4 text-[#E11D48] shrink-0" />
                  <span>Export Laporan</span>
                  <ChevronDown
                    className={`w-3.5 h-3.5 text-[#7F1D1D] transition-transform duration-150 ${
                      exportMenuOpen ? 'rotate-180' : ''
                    }`}
                  />
                </button>
                {exportMenuOpen && (
                  <div className="absolute left-0 right-0 sm:left-auto sm:right-0 mt-2 sm:w-56 rounded-2xl bg-white border border-[#F4A8BD] shadow-xl py-1.5 z-30">
                    <button
                      type="button"
                      onClick={handleExportExcel}
                      className="w-full px-3.5 py-2.5 text-left text-xs font-semibold text-[#4A0404] hover:bg-[#FFF2F6] flex items-center gap-2.5 transition cursor-pointer"
                    >
                      <span className="w-7 h-7 rounded-lg bg-[#E8FBF1] text-[#007A40] border border-[#22C55E]/40 flex items-center justify-center shrink-0">
                        <FileSpreadsheet className="w-4 h-4" />
                      </span>
                      <div>
                        <p>Export Excel (.xlsx)</p>
                        <p className="text-[11px] font-normal text-stone-500">
                          Format spreadsheet rapi
                        </p>
                      </div>
                    </button>
                    <button
                      type="button"
                      onClick={handleExportPdf}
                      className="w-full px-3.5 py-2.5 text-left text-xs font-semibold text-[#4A0404] hover:bg-[#FFF2F6] flex items-center gap-2.5 transition cursor-pointer"
                    >
                      <span className="w-7 h-7 rounded-lg bg-[#FFF0F4] text-[#E11D48] border border-[#F4A8BD] flex items-center justify-center shrink-0">
                        <FileText className="w-4 h-4" />
                      </span>
                      <div>
                        <p>Export PDF (.pdf)</p>
                        <p className="text-[11px] font-normal text-stone-500">
                          Siap cetak & arsip resmi
                        </p>
                      </div>
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>

          <div className="flex flex-col md:flex-row md:items-center justify-between gap-3 pt-3 border-t border-[#F4A8BD]/70">
            <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
              <span className="text-[11px] sm:text-xs font-semibold text-[#BE123C] uppercase tracking-wider mr-1">
                Keterangan:
              </span>
              {(
                [
                  { id: 'all', label: `Semua (${stats.total})` },
                  { id: 'hadir', label: `Hadir (${stats.hadir})` },
                  { id: 'belum', label: `Belum (${stats.belum})` },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  onClick={() => setStatusFilter(tab.id)}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition cursor-pointer ${
                    statusFilter === tab.id
                      ? 'bg-[#E11D48] text-white shadow-xs'
                      : 'bg-white text-[#9F1239] border border-[#F4A8BD] hover:bg-[#FFF2F6]'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>

            <div className="grid grid-cols-2 sm:flex sm:flex-wrap items-center gap-2">
              <Filter className="hidden sm:block w-3.5 h-3.5 text-[#E11D48]" />
              <select
                aria-label="Filter Relasi"
                value={relasiFilter}
                onChange={(e) => setRelasiFilter(e.target.value)}
                className="text-xs font-semibold border border-[#F4A8BD] rounded-xl px-2.5 py-1.5 bg-white text-[#9F1239] shadow-2xs focus:outline-none focus:ring-2 focus:ring-[#F43F5E]"
              >
                <option value="all">Semua Relasi</option>
                {uniqueRelasi.map((rel) => (
                  <option key={rel} value={rel}>
                    {rel}
                  </option>
                ))}
              </select>

              <select
                aria-label="Filter Info"
                value={infoFilter}
                onChange={(e) => setInfoFilter(e.target.value)}
                className="text-xs font-semibold border border-[#F4A8BD] rounded-xl px-2.5 py-1.5 bg-white text-[#9F1239] shadow-2xs focus:outline-none focus:ring-2 focus:ring-[#F43F5E]"
              >
                <option value="all">Semua Info</option>
                {uniqueInfo.map((inf) => (
                  <option key={inf} value={inf}>
                    {inf}
                  </option>
                ))}
              </select>

              <select
                aria-label="Filter Souvenir"
                value={souvenirFilter}
                onChange={(e) => setSouvenirFilter(e.target.value)}
                className="text-xs font-semibold border border-[#F4A8BD] rounded-xl px-2.5 py-1.5 bg-white text-[#9F1239] shadow-2xs focus:outline-none focus:ring-2 focus:ring-[#F43F5E]"
              >
                <option value="all">Semua Souvenir</option>
                {uniqueSouvenir.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>

              {hasActiveFilter && (
                <button
                  onClick={resetFilters}
                  className="inline-flex items-center justify-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-semibold text-[#7F1D1D] bg-white hover:bg-[#FFF2F6] border border-[#F4A8BD] transition cursor-pointer"
                >
                  <RotateCcw className="w-3 h-3" />
                  <span>Reset</span>
                </button>
              )}
            </div>
          </div>
        </section>

        <section className="rounded-2xl bg-white border border-[#F4A8BD]/80 shadow-sm hover:shadow-md hover:border-[#B82548]/65 hover:ring-1 hover:ring-[#9F1239]/15 transition-all duration-200 overflow-hidden">
          <div className="px-4 sm:px-5 py-3 bg-[#FFF5F8] border-b border-[#F4A8BD]/70 flex items-center justify-between gap-3 text-xs text-[#7F1D1D]">
            <div className="min-w-0">
              <span>
                Menampilkan <strong className="text-[#4A0404]">{displayedGuests.length}</strong>{' '}
                dari <strong className="text-[#4A0404]">{filteredGuests.length}</strong> hasil
                {hasActiveFilter ? ` (${stats.total} total tamu)` : ' tamu'}
              </span>
            </div>

            {filteredGuests.length > TABLE_ROW_LIMIT && !hasActiveFilter && (
              <button
                type="button"
                onClick={() => setShowAllRows((prev) => !prev)}
                className="inline-flex items-center gap-1.5 px-3 py-1 rounded-lg bg-white hover:bg-[#FFF2F6] text-[#9F1239] border border-[#F4A8BD] text-xs font-semibold transition cursor-pointer shadow-2xs shrink-0"
              >
                {showAllRows ? (
                  <>
                    <Rows className="w-3.5 h-3.5 text-[#E11D48]" />
                    <span>Batasi {TABLE_ROW_LIMIT} Baris</span>
                  </>
                ) : (
                  <>
                    <List className="w-3.5 h-3.5 text-[#E11D48]" />
                    <span>Tampilkan Semua ({filteredGuests.length})</span>
                  </>
                )}
              </button>
            )}
          </div>

          {/* Tampilan Kartu Khusus HP / Mobile */}
          <div className="md:hidden divide-y divide-[#F4A8BD]/50">
            {loadingGuests && guests.length === 0 ? (
              <div className="py-12 px-4 text-center text-xs text-[#7F1D1D]">
                <Loader2 className="w-6 h-6 animate-spin mx-auto mb-2 text-[#B82548]" />
                Memuat daftar tamu...
              </div>
            ) : displayedGuests.length === 0 ? (
              <div className="py-12 px-4 text-center text-xs text-[#7F1D1D]">
                {guests.length === 0
                  ? 'Belum ada data tamu. Klik "Import Excel" atau "Tambah Tamu" untuk memulai.'
                  : 'Tidak ada data tamu yang cocok dengan pencarian atau filter.'}
              </div>
            ) : (
              displayedGuests.map((guest, index) => {
                const infoBadge = formatInfoVipValue(guest.info || '');
                const souvenirLabel = formatSouvenirValue(guest.souvenir || '');
                const relasiLabel = formatRelasiValue(guest.relasi || '');
                const isHadir = Boolean(guest.keterangan);

                return (
                  <div
                    key={guest.id}
                    className={`p-3.5 space-y-2.5 ${
                      isHadir ? 'bg-[#F6FEF9] border-l-4 border-l-[#00A859]' : 'bg-white'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5 flex-wrap">
                          <span className="text-[11px] font-bold text-[#B82548]">
                            #{index + 1}
                          </span>
                          <p className="font-bold text-[#4A0404] text-[15px] leading-snug break-words">
                            {guest.nama}
                          </p>
                          {infoBadge && (
                            <span
                              className={`inline-flex items-center px-2 py-0.5 rounded-md text-[10px] font-bold tracking-wide border ${
                                infoBadge === 'VIP'
                                  ? 'bg-[#4A0404] text-white border-[#7F1D1D]'
                                  : 'bg-stone-100 text-stone-700 border-stone-300'
                              }`}
                            >
                              {infoBadge}
                            </span>
                          )}
                        </div>
                        <div className="flex flex-wrap items-center gap-1.5 mt-1.5 text-xs">
                          {relasiLabel && (
                            <span className="inline-flex items-center px-2 py-0.5 rounded-md bg-[#FFF5F8] border border-[#F4A8BD] text-[#7F1D1D] text-[11px] font-medium">
                              {relasiLabel}
                            </span>
                          )}
                          {souvenirLabel && (
                            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-[#FFF0F4] border border-[#F4A8BD] text-[#7F1D1D] text-[11px] font-medium">
                              <Sparkles className="w-3 h-3 text-[#B82548]" />
                              {souvenirLabel}
                            </span>
                          )}
                          <span className="text-[11px] text-stone-500 font-mono">
                            {isHadir ? `Hadir ${formatWaktu(guest.waktu)}` : 'Belum hadir'}
                          </span>
                        </div>
                      </div>

                      <div className="flex items-center gap-0.5 shrink-0">
                        <button
                          onClick={() => openEditModal(guest)}
                          className="p-2 text-[#7F1D1D] hover:bg-[#FFF2F6] rounded-lg transition cursor-pointer"
                          title="Edit data tamu"
                          aria-label={`Edit ${guest.nama}`}
                        >
                          <Edit3 className="w-4 h-4" />
                        </button>
                        <button
                          onClick={() => setDeletingGuest(guest)}
                          className="p-2 text-[#7F1D1D] hover:text-red-600 hover:bg-red-50 rounded-lg transition cursor-pointer"
                          title="Hapus data tamu"
                          aria-label={`Hapus ${guest.nama}`}
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </div>

                    <button
                      onClick={() => setConfirmGuest(guest)}
                      className={`w-full inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold transition cursor-pointer shadow-2xs ${
                        isHadir
                          ? 'bg-[#00A859] text-white border border-[#22C55E] hover:bg-[#008F4C]'
                          : 'bg-[#FFF5F8] text-[#7F1D1D] border border-[#F4A8BD] hover:bg-[#FFE4E6]'
                      }`}
                    >
                      {isHadir ? (
                        <>
                          <CheckCircle2 className="w-4 h-4 shrink-0" />
                          <span>Sudah Hadir • Ketuk untuk ubah</span>
                        </>
                      ) : (
                        <>
                          <Clock className="w-4 h-4 text-[#B82548] shrink-0" />
                          <span>Konfirmasi Kehadiran</span>
                        </>
                      )}
                    </button>
                  </div>
                );
              })
            )}
          </div>

          {/* Tampilan Tabel Tablet & Desktop */}
          <div className="hidden md:block overflow-x-auto max-h-[68vh]">
            <table className="w-full min-w-[820px] text-left border-collapse">
              <thead className="sticky top-0 z-10 shadow-2xs">
                <tr className="bg-[#E11D48] text-white border-b border-[#BE123C] text-[11px] font-semibold uppercase tracking-wider">
                  <th className="py-3.5 px-3 w-12 text-center whitespace-nowrap">No</th>
                  <th className="py-3.5 px-4 min-w-[230px]">Nama Tamu</th>
                  <th className="py-3.5 px-4 min-w-[170px]">Relasi</th>
                  <th className="py-3.5 px-3 w-20 whitespace-nowrap">Info</th>
                  <th className="py-3.5 px-3 min-w-[115px] whitespace-nowrap">Souvenir</th>
                  <th className="py-3.5 px-3 w-32 whitespace-nowrap">Keterangan</th>
                  <th className="py-3.5 px-3 w-28 whitespace-nowrap">Waktu Hadir</th>
                  <th className="py-3.5 px-3 w-24 text-right whitespace-nowrap">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F4A8BD]/45 text-sm">
                {loadingGuests && guests.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-14 text-center text-[#7F1D1D] bg-white">
                      <Loader2 className="w-6 h-6 animate-spin mx-auto mb-2 text-[#B82548]" />
                      Memuat daftar tamu...
                    </td>
                  </tr>
                ) : displayedGuests.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-14 text-center text-[#7F1D1D] bg-white">
                      {guests.length === 0
                        ? 'Belum ada data tamu. Klik "Import Excel" atau "Tambah Tamu" untuk memulai.'
                        : 'Tidak ada data tamu yang cocok dengan pencarian atau filter.'}
                    </td>
                  </tr>
                ) : (
                  displayedGuests.map((guest, index) => {
                    const isEven = index % 2 === 1;
                    const infoBadge = formatInfoVipValue(guest.info || '');
                    const souvenirLabel = formatSouvenirValue(guest.souvenir || '');
                    const relasiLabel = formatRelasiValue(guest.relasi || '');
                    const isHadir = Boolean(guest.keterangan);

                    return (
                      <tr
                        key={guest.id}
                        className={`group/row transition-colors duration-150 ${
                          isEven ? 'bg-[#FFF3F6]' : 'bg-white'
                        } hover:bg-[#FFE4E6]/75 ${
                          isHadir
                            ? 'border-l-4 border-l-[#00A859]'
                            : 'border-l-4 border-l-transparent hover:border-l-[#B82548]'
                        }`}
                      >
                        <td className="py-3.5 px-3 text-center text-xs font-semibold text-[#B82548] whitespace-nowrap">
                          {index + 1}
                        </td>
                        <td className="py-3.5 px-4 min-w-[230px]">
                          <span className="font-semibold text-[#4A0404] text-[15px] group-hover/row:text-[#9F1239] transition-colors">
                            {guest.nama}
                          </span>
                        </td>
                        <td className="py-3.5 px-4 min-w-[170px]">
                          {relasiLabel ? (
                            <span className="inline-flex items-center px-2.5 py-1 rounded-lg bg-white border border-[#F4A8BD] group-hover/row:border-[#B82548]/60 text-[#7F1D1D] text-xs font-medium shadow-2xs transition-colors whitespace-nowrap">
                              {relasiLabel}
                            </span>
                          ) : (
                            <span className="text-stone-400">-</span>
                          )}
                        </td>
                        <td className="py-3.5 px-3 whitespace-nowrap">
                          {infoBadge ? (
                            <span
                              className={`inline-flex items-center px-2.5 py-1 rounded-lg text-xs font-bold tracking-wide border shadow-2xs ${
                                infoBadge === 'VIP'
                                  ? 'bg-[#4A0404] text-white border-[#7F1D1D]'
                                  : 'bg-stone-100 text-stone-700 border-stone-300'
                              }`}
                            >
                              {infoBadge}
                            </span>
                          ) : (
                            <span className="text-stone-400">-</span>
                          )}
                        </td>
                        <td className="py-3.5 px-3 text-stone-700 whitespace-nowrap">
                          {souvenirLabel ? (
                            <span className="inline-flex items-center gap-1.5 text-xs font-medium text-[#7F1D1D] bg-[#FFF0F4] border border-[#F4A8BD] group-hover/row:border-[#B82548]/60 px-2.5 py-1 rounded-lg shadow-2xs transition-colors">
                              <Sparkles className="w-3 h-3 text-[#B82548]" />
                              {souvenirLabel}
                            </span>
                          ) : (
                            <span className="text-stone-400">-</span>
                          )}
                        </td>
                        <td className="py-3.5 px-3 whitespace-nowrap">
                          <button
                            onClick={() => setConfirmGuest(guest)}
                            className={`w-28 inline-flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-semibold transition cursor-pointer shadow-2xs ${
                              isHadir
                                ? 'bg-[#00A859] text-white border border-[#22C55E] hover:bg-[#008F4C]'
                                : 'bg-white text-[#7F1D1D] border border-[#F4A8BD] hover:bg-[#FFF0F4]'
                            }`}
                          >
                            {isHadir ? (
                              <>
                                <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                                <span>Hadir</span>
                              </>
                            ) : (
                              <>
                                <Clock className="w-3.5 h-3.5 text-[#B82548] shrink-0" />
                                <span>Konfirmasi</span>
                              </>
                            )}
                          </button>
                        </td>
                        <td className="py-3.5 px-3 text-xs text-stone-600 font-mono whitespace-nowrap">
                          {formatWaktu(guest.waktu)}
                        </td>
                        <td className="py-3.5 px-3 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1">
                            <button
                              onClick={() => openEditModal(guest)}
                              className="p-2 text-[#7F1D1D]/75 hover:text-[#4A0404] hover:bg-white rounded-lg transition cursor-pointer"
                              title="Edit data tamu"
                            >
                              <Edit3 className="w-4 h-4" />
                            </button>
                            <button
                              onClick={() => setDeletingGuest(guest)}
                              className="p-2 text-[#7F1D1D]/75 hover:text-red-600 hover:bg-white rounded-lg transition cursor-pointer"
                              title="Hapus data tamu"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </section>
      </main>

      {confirmGuest && (
        <div className="fixed inset-0 z-40 bg-[#4A0404]/40 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-md w-full p-5 sm:p-6 shadow-2xl border border-[#F4A8BD] space-y-5">
            <div className="flex items-start justify-between">
              <div>
                <span className="text-[11px] font-bold uppercase tracking-widest text-[#B82548]">
                  Verifikasi Kehadiran
                </span>
                <h2 className="text-lg font-bold text-[#4A0404] mt-0.5">
                  Konfirmasi Kehadiran Tamu
                </h2>
              </div>
              <button
                onClick={() => setConfirmGuest(null)}
                className="text-stone-400 hover:text-[#4A0404] cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="bg-[#FFF5F8] rounded-xl p-4 space-y-2.5 text-sm border border-[#F4A8BD]/80">
              <div className="flex justify-between gap-4">
                <span className="text-stone-500">Nama Tamu</span>
                <span className="font-bold text-[#4A0404] text-right">{confirmGuest.nama}</span>
              </div>
              <div className="flex justify-between gap-4">
                <span className="text-stone-500">Relasi</span>
                <span className="font-medium text-stone-800 text-right">
                  {formatRelasiValue(confirmGuest.relasi || '') || '-'}
                </span>
              </div>
              <div className="flex justify-between gap-4">
                <span className="text-stone-500">Info</span>
                <span className="font-bold text-[#4A0404]">
                  {formatInfoVipValue(confirmGuest.info || '') || '-'}
                </span>
              </div>
              <div className="flex justify-between gap-4">
                <span className="text-stone-500">Souvenir</span>
                <span className="font-medium text-stone-800">
                  {formatSouvenirValue(confirmGuest.souvenir || '') || '-'}
                </span>
              </div>
              <div className="flex justify-between gap-4 pt-2 border-t border-[#F4A8BD]/70">
                <span className="text-stone-500">Keterangan Saat Ini</span>
                <span
                  className={`font-semibold ${
                    confirmGuest.keterangan ? 'text-[#007A40]' : 'text-[#7F1D1D]'
                  }`}
                >
                  {confirmGuest.keterangan ? 'Sudah Hadir' : 'Belum Hadir'}
                </span>
              </div>
            </div>

            <div className="flex flex-col-reverse sm:flex-row gap-2.5 justify-end">
              <button
                onClick={() => setConfirmGuest(null)}
                disabled={confirmLoading}
                className="px-4 py-2.5 text-sm font-semibold text-stone-700 bg-white hover:bg-stone-50 border border-stone-300 rounded-xl transition cursor-pointer"
              >
                Batal
              </button>
              {confirmGuest.keterangan ? (
                <button
                  onClick={() => handleConfirmAttendance(false)}
                  disabled={confirmLoading}
                  className="px-4 py-2.5 text-sm font-semibold text-white bg-[#E11D48] hover:bg-[#BE123C] rounded-xl transition flex items-center justify-center gap-1.5 cursor-pointer shadow-xs hover:shadow"
                >
                  {confirmLoading && <Loader2 className="w-4 h-4 animate-spin" />}
                  <span>Batalkan Status Hadir</span>
                </button>
              ) : (
                <button
                  onClick={() => handleConfirmAttendance(true)}
                  disabled={confirmLoading}
                  className="px-4 py-2.5 text-sm font-semibold text-white bg-[#00A859] hover:bg-[#008F4C] border border-[#22C55E] rounded-xl transition flex items-center justify-center gap-1.5 cursor-pointer"
                >
                  {confirmLoading && <Loader2 className="w-4 h-4 animate-spin" />}
                  <span>Konfirmasi Hadir Sekarang</span>
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {isFormModalOpen && (
        <div className="fixed inset-0 z-40 bg-[#4A0404]/40 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-lg w-full p-5 sm:p-6 shadow-2xl border border-[#F4A8BD] space-y-5 max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between">
              <div>
                <span className="text-[11px] font-bold uppercase tracking-widest text-[#B82548]">
                  Data Undangan
                </span>
                <h2 className="text-lg font-bold text-[#4A0404]">
                  {editingGuest ? 'Edit Data Tamu' : 'Tambah Tamu Manual'}
                </h2>
              </div>
              <button
                onClick={() => setIsFormModalOpen(false)}
                className="text-stone-400 hover:text-[#4A0404] cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveForm} className="space-y-4">
              <div>
                <label className="block text-xs font-semibold text-[#4A0404] mb-1.5">
                  Nama Tamu *
                </label>
                <input
                  type="text"
                  required
                  value={formState.nama}
                  onChange={(e) => setFormState({ ...formState, nama: e.target.value })}
                  placeholder="Contoh: Budi Santoso & Keluarga"
                  className="w-full px-3.5 py-2.5 text-sm bg-white border border-[#F4A8BD] rounded-xl focus:outline-none focus:ring-2 focus:ring-[#B82548]"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-semibold text-[#4A0404] mb-1.5">
                    Relasi
                  </label>
                  <input
                    type="text"
                    list="relasi-form-options"
                    value={formState.relasi}
                    onChange={(e) => setFormState({ ...formState, relasi: e.target.value })}
                    placeholder="Pilih atau ketik relasi (boleh kosong)"
                    className="w-full px-3.5 py-2.5 text-sm bg-white border border-[#F4A8BD] rounded-xl focus:outline-none focus:ring-2 focus:ring-[#B82548]"
                  />
                  <datalist id="relasi-form-options">
                    {uniqueRelasi.map((rel) => (
                      <option key={rel} value={rel} />
                    ))}
                  </datalist>
                </div>

                <div>
                  <label className="block text-xs font-semibold text-[#4A0404] mb-1.5">
                    Info
                  </label>
                  <input
                    type="text"
                    list="info-form-options"
                    value={formState.info}
                    onChange={(e) => setFormState({ ...formState, info: e.target.value })}
                    placeholder="VIP atau NON (boleh kosong)"
                    className="w-full px-3.5 py-2.5 text-sm bg-white border border-[#F4A8BD] rounded-xl focus:outline-none focus:ring-2 focus:ring-[#B82548]"
                  />
                  <datalist id="info-form-options">
                    {uniqueInfo.map((inf) => (
                      <option key={inf} value={inf} />
                    ))}
                  </datalist>
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-[#4A0404] mb-1.5">
                  Souvenir
                </label>
                <input
                  type="text"
                  list="souvenir-form-options"
                  value={formState.souvenir}
                  onChange={(e) => setFormState({ ...formState, souvenir: e.target.value })}
                  placeholder="Kode A atau Kode B (boleh kosong)"
                  className="w-full px-3.5 py-2.5 text-sm bg-white border border-[#F4A8BD] rounded-xl focus:outline-none focus:ring-2 focus:ring-[#B82548]"
                />
                <datalist id="souvenir-form-options">
                  {uniqueSouvenir.map((s) => (
                    <option key={s} value={s} />
                  ))}
                </datalist>
              </div>

              <div className="flex items-center gap-2.5 pt-1">
                <input
                  id="status-hadir-checkbox"
                  type="checkbox"
                  checked={formState.keterangan}
                  onChange={(e) =>
                    setFormState({ ...formState, keterangan: e.target.checked })
                  }
                  className="w-4 h-4 rounded border-[#F4A8BD] text-[#7F1D1D] focus:ring-[#B82548]"
                />
                <label
                  htmlFor="status-hadir-checkbox"
                  className="text-sm font-medium text-stone-700 cursor-pointer"
                >
                  Tandai langsung sebagai Sudah Hadir
                </label>
              </div>

              <div className="flex flex-col-reverse sm:flex-row justify-end gap-2.5 pt-3 border-t border-[#F4A8BD]/50">
                <button
                  type="button"
                  onClick={() => setIsFormModalOpen(false)}
                  className="px-4 py-2.5 text-sm font-semibold text-stone-700 bg-white hover:bg-stone-50 border border-stone-300 rounded-xl transition cursor-pointer"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={savingForm}
                  className="px-4 py-2.5 text-sm font-semibold text-white bg-[#00A859] hover:bg-[#008F4C] border border-[#22C55E] rounded-xl transition flex items-center justify-center gap-1.5 cursor-pointer shadow-2xs"
                >
                  {savingForm && <Loader2 className="w-4 h-4 animate-spin" />}
                  <span>{editingGuest ? 'Simpan Perubahan' : 'Simpan Tamu'}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {deletingGuest && (
        <div className="fixed inset-0 z-40 bg-[#4A0404]/40 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-sm w-full p-5 sm:p-6 shadow-2xl border border-[#F4A8BD] space-y-4">
            <h2 className="text-lg font-bold text-[#4A0404]">Hapus Data Tamu?</h2>
            <p className="text-sm text-stone-600">
              Apakah Anda yakin ingin menghapus{' '}
              <span className="font-semibold text-[#4A0404]">{deletingGuest.nama}</span> dari
              daftar tamu? Tindakan ini tidak bisa dibatalkan.
            </p>
            <div className="flex flex-col-reverse sm:flex-row justify-end gap-2.5 pt-2">
              <button
                onClick={() => setDeletingGuest(null)}
                disabled={deletingLoading}
                className="px-4 py-2 text-sm font-semibold text-stone-700 bg-white hover:bg-stone-50 border border-stone-300 rounded-xl transition cursor-pointer"
              >
                Batal
              </button>
              <button
                onClick={handleDeleteGuest}
                disabled={deletingLoading}
                className="px-4 py-2 text-sm font-semibold text-white bg-red-600 hover:bg-red-700 rounded-xl transition flex items-center justify-center gap-1.5 cursor-pointer"
              >
                {deletingLoading && <Loader2 className="w-4 h-4 animate-spin" />}
                <span>Ya, Hapus</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}