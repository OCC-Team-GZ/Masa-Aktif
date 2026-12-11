import React, { useState, useEffect, useMemo } from 'react';
import { 
  Plus, Search, Trash2, Edit3, ExternalLink, MessageCircle, 
  CheckSquare, Square, Calendar, Clock, AlertTriangle, CheckCircle2, 
  Settings, RefreshCw, Database, Copy, Check, X, Filter, Users, ShieldAlert
} from 'lucide-react';

// --- KONFIGURASI DATA AWAL KOSONG ---
const INITIAL_DATA = [];

// --- TEMPLATE GOOGLE APPS SCRIPT UNTUK DISALIN USER ---
const APPS_SCRIPT_CODE = `// 1. Buka Google Sheets baru -> Ekstensi -> Apps Script
// 2. Hapus semua kode bawaan, tempel kode ini, lalu klik Simpan (Ctrl+S)
// 3. Klik Terapkan (Deploy) -> Deployment Baru -> Jenis: Aplikasi Web
// 4. Jalankan sebagai: Saya | Yang memiliki akses: Siapa saja (Anyone)
// 5. Salin URL Web App yang muncul dan tempel di Pengaturan Aplikasi!

const SHEET_NAME = 'DataMasaAktif';

function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = ['ID', 'Nama', 'Nomor Hp', 'Foto', 'Video', 'Tanggal Masuk', 'Mulai Aktif', 'Expired', 'Hitung Mundur', 'Link'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e2e8f0');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doGet(e) {
  const sheet = setupSheet();
  const data = sheet.getDataRange().getValues();
  const rows = [];
  
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    rows.push({
      id: String(data[i][0]),
      nama: String(data[i][1]),
      noHp: String(data[i][2]),
      foto: data[i][3] === true || data[i][3] === 'TRUE' || data[i][3] === 'Sudah',
      video: data[i][4] === true || data[i][4] === 'TRUE' || data[i][4] === 'Sudah',
      tanggalMasuk: formatDate(data[i][5]),
      mulaiAktif: formatDate(data[i][6]),
      expired: formatDate(data[i][7]),
      link: String(data[i][9] || '')
    });
  }
  
  return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: rows }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const sheet = setupSheet();
    const payload = JSON.parse(e.postData.contents);
    
    if (payload.action === 'SYNC_ALL') {
      const items = payload.data || [];
      // Bersihkan isi lama kecuali header
      if (sheet.getLastRow() > 1) {
        sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).clearContent();
      }
      
      if (items.length > 0) {
        const values = items.map(item => [
          item.id,
          item.nama,
          "'" + item.noHp, // Tanda petik agar angka 0 di depan tidak hilang
          item.foto ? 'Sudah' : 'Belum',
          item.video ? 'Sudah' : 'Belum',
          item.tanggalMasuk || '',
          item.mulaiAktif,
          item.expired,
          item.statusText || '',
          item.link
        ]);
        sheet.getRange(2, 1, values.length, 10).setValues(values);
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'success', message: 'Data tersinkronisasi' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function formatDate(dateVal) {
  if (!dateVal) return '';
  if (typeof dateVal === 'string') return dateVal.split('T')[0];
  const d = new Date(dateVal);
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return \`\${year}-\${month}-\${day}\`;
}`;

export default function App() {
  // --- STATE UTAMA ---
  const [items, setItems] = useState(() => {
    try {
      // Menggunakan kunci penyimpanan baru (v2) agar data contoh lama otomatis bersih
      const saved = localStorage.getItem('masa_aktif_data_v2');
      return saved ? JSON.parse(saved) : INITIAL_DATA;
    } catch {
      return INITIAL_DATA;
    }
  });

  const [gasUrl, setGasUrl] = useState(() => localStorage.getItem('masa_aktif_gas_url') || '');
  const [waTemplate, setWaTemplate] = useState(() => 
    localStorage.getItem('masa_aktif_wa_tpl') || 
    'Halo Kak *{nama}*, masa aktif layanan Anda akan berakhir pada *{expired}* ({sisa}). Mohon konfirmasi jika ingin melakukan perpanjangan ya. Terima kasih!'
  );

  // --- STATE UI & FILTER ---
  const [searchQuery, setSearchQuery] = useState('');
  const [filterStatus, setFilterStatus] = useState('ALL'); // ALL, ACTIVE, WARNING, EXPIRED
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isSettingsOpen, setIsSettingsOpen] = useState(false);
  const [editingItem, setEditingItem] = useState(null);
  const [deleteConfirmId, setDeleteConfirmId] = useState(null);
  const [syncStatus, setSyncStatus] = useState({ loading: false, message: '', type: '' });
  const [copiedScript, setCopiedScript] = useState(false);

  // --- FORM STATE ---
  const [formData, setFormData] = useState({
    nama: '',
    noHp: '',
    foto: false,
    video: false,
    tanggalMasuk: new Date().toISOString().split('T')[0],
    mulaiAktif: new Date().toISOString().split('T')[0],
    expired: new Date(Date.now() + 30 * 86400000).toISOString().split('T')[0],
    link: ''
  });

  // Fungsi bantu menghitung tanggal expired berdasarkan durasi dari Mulai Aktif
  const addDurationToDate = (startDateStr, monthsToAdd) => {
    const baseDate = startDateStr ? new Date(startDateStr) : new Date();
    const resultDate = new Date(baseDate);
    resultDate.setMonth(resultDate.getMonth() + monthsToAdd);
    return resultDate.toISOString().split('T')[0];
  };

  // Simpan otomatis ke LocalStorage
  useEffect(() => {
    localStorage.setItem('masa_aktif_data_v2', JSON.stringify(items));
  }, [items]);

  // --- FUNGSI PERHITUNGAN MASA AKTIF ---
  const calculateCountdown = (expiredDateStr) => {
    if (!expiredDateStr) return { days: 0, label: '-', status: 'UNKNOWN', badgeClass: 'bg-slate-100 text-slate-600' };
    
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    const expDate = new Date(expiredDateStr);
    expDate.setHours(0, 0, 0, 0);
    
    const diffTime = expDate.getTime() - today.getTime();
    const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));

    if (diffDays <= 0) {
      return {
        days: 0,
        label: 'Expired',
        status: 'EXPIRED',
        badgeClass: 'bg-red-100 text-red-700 border-red-200'
      };
    } else if (diffDays <= 7) {
      return {
        days: diffDays,
        label: `Sisa ${diffDays} Hari`,
        status: 'WARNING',
        badgeClass: 'bg-amber-100 text-amber-700 border-amber-200'
      };
    } else {
      return {
        days: diffDays,
        label: `Sisa ${diffDays} Hari`,
        status: 'ACTIVE',
        badgeClass: 'bg-emerald-100 text-emerald-700 border-emerald-200'
      };
    }
  };

  // --- KONEKSI GOOGLE SHEETS (SYNC) ---
  const syncToGoogleSheet = async (dataToSync = items) => {
    if (!gasUrl) {
      setSyncStatus({ loading: false, message: 'URL Apps Script belum diatur di Pengaturan.', type: 'error' });
      setTimeout(() => setSyncStatus({ loading: false, message: '', type: '' }), 4000);
      return;
    }

    setSyncStatus({ loading: true, message: 'Menyimpan ke Google Sheet...', type: 'info' });
    try {
      const enrichedData = dataToSync.map(item => ({
        ...item,
        statusText: calculateCountdown(item.expired).label
      }));

      // Menggunakan text/plain untuk menghindari preflight CORS pada Google Apps Script
      const response = await fetch(gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'SYNC_ALL', data: enrichedData })
      });

      const result = await response.json();
      if (result.status === 'success') {
        setSyncStatus({ loading: false, message: 'Berhasil tersinkron ke Google Sheet!', type: 'success' });
      } else {
        throw new Error(result.message || 'Gagal sinkronisasi');
      }
    } catch (error) {
      setSyncStatus({ loading: false, message: 'Gagal terhubung ke Sheet. Cek URL / Izin Deploy.', type: 'error' });
    }
    setTimeout(() => setSyncStatus({ loading: false, message: '', type: '' }), 4000);
  };

  const fetchFromGoogleSheet = async () => {
    if (!gasUrl) {
      setSyncStatus({ loading: false, message: 'Masukkan URL Apps Script terlebih dahulu.', type: 'error' });
      return;
    }

    setSyncStatus({ loading: true, message: 'Mengambil data dari Google Sheet...', type: 'info' });
    try {
      const response = await fetch(gasUrl);
      const result = await response.json();
      if (result.status === 'success' && Array.isArray(result.data)) {
        setItems(result.data);
        setSyncStatus({ loading: false, message: `Berhasil memuat ${result.data.length} data dari Sheet!`, type: 'success' });
      } else {
        throw new Error('Format data tidak valid');
      }
    } catch (error) {
      setSyncStatus({ loading: false, message: 'Gagal mengambil data. Pastikan akses Web App: Anyone.', type: 'error' });
    }
    setTimeout(() => setSyncStatus({ loading: false, message: '', type: '' }), 4000);
  };

  // --- HANDLER CRUD & INTERAKSI ---
  const handleOpenAdd = () => {
    const todayStr = new Date().toISOString().split('T')[0];
    setEditingItem(null);
    setFormData({
      nama: '',
      noHp: '',
      foto: false,
      video: false,
      tanggalMasuk: todayStr, // Otomatis terisi tanggal hari ini
      mulaiAktif: todayStr,
      expired: addDurationToDate(todayStr, 12), // Default 1 tahun dari hari ini
      link: ''
    });
    setIsModalOpen(true);
  };

  const handleOpenEdit = (item) => {
    setEditingItem(item);
    setFormData({ 
      ...item,
      tanggalMasuk: item.tanggalMasuk || new Date().toISOString().split('T')[0]
    });
    setIsModalOpen(true);
  };

  const handleSaveItem = (e) => {
    e.preventDefault();
    let updatedItems;
    if (editingItem) {
      updatedItems = items.map(item => item.id === editingItem.id ? { ...formData, id: editingItem.id } : item);
    } else {
      const newItem = { ...formData, id: Date.now().toString() };
      updatedItems = [newItem, ...items];
    }
    setItems(updatedItems);
    setIsModalOpen(false);
    if (gasUrl) syncToGoogleSheet(updatedItems);
  };

  const handleDelete = (id) => {
    const updatedItems = items.filter(item => item.id !== id);
    setItems(updatedItems);
    setDeleteConfirmId(null);
    if (gasUrl) syncToGoogleSheet(updatedItems);
  };

  // --- FORMAT WHATSAPP REMINDER ---
  const openWhatsApp = (item) => {
    if (!item.noHp) return;
    let cleanPhone = item.noHp.replace(/[^0-9]/g, '');
    if (cleanPhone.startsWith('0')) {
      cleanPhone = '62' + cleanPhone.slice(1);
    }
    const countdown = calculateCountdown(item.expired);
    const formattedExp = new Date(item.expired).toLocaleDateString('id-ID', {
      day: 'numeric', month: 'long', year: 'numeric'
    });

    const text = waTemplate
      .replace(/{nama}/g, item.nama)
      .replace(/{expired}/g, formattedExp)
      .replace(/{sisa}/g, countdown.label)
      .replace(/{link}/g, item.link || '-');

    window.open(`https://wa.me/${cleanPhone}?text=${encodeURIComponent(text)}`, '_blank');
  };

  // --- FILTER & STATISTIK ---
  const processedItems = useMemo(() => {
    return items
      .map(item => ({ ...item, countdown: calculateCountdown(item.expired) }))
      .filter(item => {
        const matchesSearch = 
          item.nama.toLowerCase().includes(searchQuery.toLowerCase()) ||
          item.noHp.includes(searchQuery);
        if (!matchesSearch) return false;
        if (filterStatus === 'ALL') return true;
        return item.countdown.status === filterStatus;
      })
      .sort((a, b) => a.countdown.days - b.countdown.days); // Urutkan dari yang paling cepat expired
  }, [items, searchQuery, filterStatus]);

  const stats = useMemo(() => {
    let active = 0, warning = 0, expired = 0;
    items.forEach(item => {
      const st = calculateCountdown(item.expired).status;
      if (st === 'ACTIVE') active++;
      else if (st === 'WARNING') warning++;
      else if (st === 'EXPIRED') expired++;
    });
    return { total: items.length, active, warning, expired };
  }, [items]);

  const copyScriptToClipboard = () => {
    navigator.clipboard.writeText(APPS_SCRIPT_CODE);
    setCopiedScript(true);
    setTimeout(() => setCopiedScript(false), 2500);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans pb-12">
      {/* HEADER NAVBAR */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="bg-indigo-600 text-white p-2.5 rounded-xl shadow-md shadow-indigo-200">
              <Clock className="w-6 h-6" />
            </div>
            <div>
              <h1 className="text-xl font-bold text-slate-900 tracking-tight">Manajer Masa Aktif</h1>
              <p className="text-xs text-slate-500 flex items-center gap-1.5">
                <span className={`inline-block w-2 h-2 rounded-full ${gasUrl ? 'bg-emerald-500' : 'bg-amber-400'}`}></span>
                {gasUrl ? 'Terhubung ke Google Sheets' : 'Mode Penyimpanan Lokal (Belum konek Sheet)'}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {gasUrl && (
              <button
                onClick={fetchFromGoogleSheet}
                disabled={syncStatus.loading}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition"
                title="Tarik data terbaru dari Google Sheet"
              >
                <RefreshCw className={`w-4 h-4 ${syncStatus.loading ? 'animate-spin text-indigo-600' : ''}`} />
                <span className="hidden md:inline">Tarik Sheet</span>
              </button>
            )}
            <button
              onClick={() => setIsSettingsOpen(true)}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-sm font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition"
            >
              <Database className="w-4 h-4 text-indigo-600" />
              <span>Koneksi Sheet & WA</span>
            </button>
            <button
              onClick={handleOpenAdd}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-sm font-semibold text-white bg-indigo-600 hover:bg-indigo-700 rounded-lg shadow-sm transition"
            >
              <Plus className="w-4 h-4" />
              <span>Tambah Data</span>
            </button>
          </div>
        </div>

        {/* NOTIFIKASI STATUS SINKRONISASI */}
        {syncStatus.message && (
          <div className={`px-4 py-2 text-xs font-medium text-center transition-all ${
            syncStatus.type === 'success' ? 'bg-emerald-600 text-white' :
            syncStatus.type === 'error' ? 'bg-red-600 text-white' : 'bg-indigo-600 text-white'
          }`}>
            {syncStatus.message}
          </div>
        )}
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 mt-6 space-y-6">
        {/* KARTU STATISTIK RINGKAS */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
          <div 
            onClick={() => setFilterStatus('ALL')}
            className={`cursor-pointer bg-white p-4 rounded-xl border transition shadow-sm ${filterStatus === 'ALL' ? 'border-indigo-500 ring-2 ring-indigo-100' : 'border-slate-200 hover:border-slate-300'}`}
          >
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold uppercase tracking-wider text-slate-500">Total Data</span>
              <Users className="w-5 h-5 text-indigo-500" />
            </div>
            <p className="text-2xl font-bold text-slate-900 mt-2">{stats.total}</p>
          </div>

          <div 
            onClick={() => setFilterStatus('ACTIVE')}
            className={`cursor-pointer bg-white p-4 rounded-xl border transition shadow-sm ${filterStatus === 'ACTIVE' ? 'border-emerald-500 ring-2 ring-emerald-100' : 'border-slate-200 hover:border-slate-300'}`}
          >
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold uppercase tracking-wider text-emerald-600">Aktif (&gt;7 Hr)</span>
              <CheckCircle2 className="w-5 h-5 text-emerald-500" />
            </div>
            <p className="text-2xl font-bold text-slate-900 mt-2">{stats.active}</p>
          </div>

          <div 
            onClick={() => setFilterStatus('WARNING')}
            className={`cursor-pointer bg-white p-4 rounded-xl border transition shadow-sm ${filterStatus === 'WARNING' ? 'border-amber-500 ring-2 ring-amber-100' : 'border-slate-200 hover:border-slate-300'}`}
          >
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold uppercase tracking-wider text-amber-600">Segera Habis</span>
              <AlertTriangle className="w-5 h-5 text-amber-500" />
            </div>
            <p className="text-2xl font-bold text-slate-900 mt-2">{stats.warning}</p>
          </div>

          <div 
            onClick={() => setFilterStatus('EXPIRED')}
            className={`cursor-pointer bg-white p-4 rounded-xl border transition shadow-sm ${filterStatus === 'EXPIRED' ? 'border-red-500 ring-2 ring-red-100' : 'border-slate-200 hover:border-slate-300'}`}
          >
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold uppercase tracking-wider text-red-600">Expired</span>
              <ShieldAlert className="w-5 h-5 text-red-500" />
            </div>
            <p className="text-2xl font-bold text-slate-900 mt-2">{stats.expired}</p>
          </div>
        </div>

        {/* BAR PENCARIAN & FILTER */}
        <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm flex flex-col sm:flex-row gap-3 justify-between items-center">
          <div className="relative w-full sm:w-80">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              placeholder="Cari nama atau nomor HP..."
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              className="w-full pl-9 pr-4 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500"
            />
          </div>

          <div className="flex items-center gap-2 w-full sm:w-auto overflow-x-auto pb-1 sm:pb-0">
            <Filter className="w-4 h-4 text-slate-400 shrink-0" />
            {['ALL', 'ACTIVE', 'WARNING', 'EXPIRED'].map((st) => (
              <button
                key={st}
                onClick={() => setFilterStatus(st)}
                className={`px-3 py-1.5 rounded-lg text-xs font-medium whitespace-nowrap transition ${
                  filterStatus === st
                    ? 'bg-indigo-600 text-white'
                    : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                }`}
              >
                {st === 'ALL' ? 'Semua' : st === 'ACTIVE' ? 'Aktif' : st === 'WARNING' ? 'Hampir Habis' : 'Expired'}
              </button>
            ))}
          </div>
        </div>

        {/* TABEL DATA UTAMA */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="bg-slate-100/80 border-b border-slate-200 text-xs font-semibold text-slate-600 uppercase tracking-wider">
                  <th className="py-3.5 px-4">Nama</th>
                  <th className="py-3.5 px-4">Nomor HP</th>
                  <th className="py-3.5 px-3 text-center">Foto</th>
                  <th className="py-3.5 px-3 text-center">Video</th>
                  <th className="py-3.5 px-4">Tgl Masuk</th>
                  <th className="py-3.5 px-4">Mulai Aktif</th>
                  <th className="py-3.5 px-4">Expired</th>
                  <th className="py-3.5 px-4">Hitung Mundur</th>
                  <th className="py-3.5 px-3 text-center">Link</th>
                  <th className="py-3.5 px-4 text-right">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 text-sm">
                {processedItems.length === 0 ? (
                  <tr>
                    <td colSpan="10" className="py-12 text-center text-slate-500">
                      {items.length === 0 
                        ? 'Belum ada data tersimpan. Klik "+ Tambah Data" untuk mulai menambahkan.' 
                        : 'Tidak ada data yang sesuai dengan filter/pencarian.'}
                    </td>
                  </tr>
                ) : (
                  processedItems.map((item) => (
                    <tr key={item.id} className="hover:bg-slate-50/90 transition">
                      {/* 1. NAMA */}
                      <td className="py-3.5 px-4 font-semibold text-slate-900 whitespace-nowrap">
                        {item.nama}
                      </td>

                      {/* 2. NOMOR HP + TOMBOL WA */}
                      <td className="py-3.5 px-4 whitespace-nowrap">
                        <div className="flex items-center gap-2">
                          <span className="text-slate-600 font-mono text-xs">{item.noHp || '-'}</span>
                          {item.noHp && (
                            <button
                              onClick={() => openWhatsApp(item)}
                              className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-emerald-700 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-md transition"
                              title="Kirim Pengingat WhatsApp"
                            >
                              <MessageCircle className="w-3.5 h-3.5" />
                              <span>WA</span>
                            </button>
                          )}
                        </div>
                      </td>

                      {/* 3. FOTO (INDIKATOR STATUS - TIDAK BISA DIKLIK) */}
                      <td className="py-3.5 px-3 text-center">
                        <span
                          className={`p-1.5 rounded-lg inline-flex items-center justify-center cursor-default ${
                            item.foto ? 'text-emerald-600 bg-emerald-50' : 'text-slate-400 bg-slate-50'
                          }`}
                          title={item.foto ? 'Foto: Sudah' : 'Foto: Belum'}
                        >
                          {item.foto ? <CheckSquare className="w-5 h-5" /> : <Square className="w-5 h-5" />}
                        </span>
                      </td>

                      {/* 4. VIDEO (INDIKATOR STATUS - TIDAK BISA DIKLIK) */}
                      <td className="py-3.5 px-3 text-center">
                        <span
                          className={`p-1.5 rounded-lg inline-flex items-center justify-center cursor-default ${
                            item.video ? 'text-emerald-600 bg-emerald-50' : 'text-slate-400 bg-slate-50'
                          }`}
                          title={item.video ? 'Video: Sudah' : 'Video: Belum'}
                        >
                          {item.video ? <CheckSquare className="w-5 h-5" /> : <Square className="w-5 h-5" />}
                        </span>
                      </td>

                      {/* 5. TANGGAL MASUK DATA */}
                      <td className="py-3.5 px-4 text-slate-500 whitespace-nowrap text-xs">
                        {item.tanggalMasuk ? new Date(item.tanggalMasuk).toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' }) : '-'}
                      </td>

                      {/* 6. MULAI AKTIF */}
                      <td className="py-3.5 px-4 text-slate-600 whitespace-nowrap text-xs">
                        {item.mulaiAktif ? new Date(item.mulaiAktif).toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' }) : '-'}
                      </td>

                      {/* 7. EXPIRED */}
                      <td className="py-3.5 px-4 text-slate-800 font-medium whitespace-nowrap text-xs">
                        {item.expired ? new Date(item.expired).toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' }) : '-'}
                      </td>

                      {/* 8. HITUNG MUNDUR */}
                      <td className="py-3.5 px-4 whitespace-nowrap">
                        <span className={`inline-flex items-center px-2.5 py-1 rounded-full text-xs font-semibold border ${item.countdown.badgeClass}`}>
                          {item.countdown.label}
                        </span>
                      </td>

                      {/* 9. LINK */}
                      <td className="py-3.5 px-3 text-center">
                        {item.link ? (
                          <a
                            href={item.link.startsWith('http') ? item.link : `https://${item.link}`}
                            target="_blank"
                            rel="noopener noreferrer"
                            className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-indigo-600 bg-indigo-50 hover:bg-indigo-100 rounded-md transition"
                          >
                            <span>Buka</span>
                            <ExternalLink className="w-3 h-3" />
                          </a>
                        ) : (
                          <span className="text-slate-400 text-xs">-</span>
                        )}
                      </td>

                      {/* 10. AKSI EDIT & HAPUS */}
                      <td className="py-3.5 px-4 text-right whitespace-nowrap">
                        {deleteConfirmId === item.id ? (
                          <div className="inline-flex items-center gap-1">
                            <button
                              onClick={() => handleDelete(item.id)}
                              className="px-2 py-1 text-xs font-semibold bg-red-600 text-white rounded hover:bg-red-700"
                            >
                              Ya
                            </button>
                            <button
                              onClick={() => setDeleteConfirmId(null)}
                              className="px-2 py-1 text-xs font-medium bg-slate-200 text-slate-700 rounded hover:bg-slate-300"
                            >
                              Batal
                            </button>
                          </div>
                        ) : (
                          <div className="inline-flex items-center gap-1">
                            <button
                              onClick={() => handleOpenEdit(item)}
                              className="p-1.5 text-slate-500 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg transition"
                              title="Edit Data"
                            >
                              <Edit3 className="w-4 h-4" />
                            </button>
                            <button
                              onClick={() => setDeleteConfirmId(item.id)}
                              className="p-1.5 text-slate-500 hover:text-red-600 hover:bg-red-50 rounded-lg transition"
                              title="Hapus Data"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        )}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      </main>

      {/* MODAL TAMBAH / EDIT DATA */}
      {isModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white rounded-2xl shadow-xl max-w-md w-full overflow-hidden animate-in fade-in zoom-in-95 duration-150">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <h2 className="text-lg font-bold text-slate-900">
                {editingItem ? 'Edit Data Masa Aktif' : 'Tambah Data Baru'}
              </h2>
              <button onClick={() => setIsModalOpen(false)} className="text-slate-400 hover:text-slate-600">
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveItem} className="p-6 space-y-4">
              <div>
                <label className="block text-xs font-semibold text-slate-700 uppercase mb-1">Nama Pelanggan / Layanan *</label>
                <input
                  type="text"
                  required
                  placeholder="Contoh: Budi Santoso"
                  value={formData.nama}
                  onChange={(e) => setFormData({ ...formData, nama: e.target.value })}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 uppercase mb-1">Nomor HP (WhatsApp) *</label>
                <input
                  type="tel"
                  required
                  placeholder="Contoh: 081234567890"
                  value={formData.noHp}
                  onChange={(e) => setFormData({ ...formData, noHp: e.target.value })}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                />
              </div>

              {/* CHECKLIST MEDIA */}
              <div className="grid grid-cols-2 gap-3 pt-1">
                <label className={`flex items-center gap-2.5 p-3 rounded-xl border cursor-pointer transition ${formData.foto ? 'bg-emerald-50 border-emerald-300 text-emerald-800' : 'bg-slate-50 border-slate-200 text-slate-600'}`}>
                  <input
                    type="checkbox"
                    checked={formData.foto}
                    onChange={(e) => setFormData({ ...formData, foto: e.target.checked })}
                    className="w-4 h-4 text-emerald-600 rounded focus:ring-emerald-500"
                  />
                  <span className="text-sm font-medium">Foto Lengkap</span>
                </label>

                <label className={`flex items-center gap-2.5 p-3 rounded-xl border cursor-pointer transition ${formData.video ? 'bg-emerald-50 border-emerald-300 text-emerald-800' : 'bg-slate-50 border-slate-200 text-slate-600'}`}>
                  <input
                    type="checkbox"
                    checked={formData.video}
                    onChange={(e) => setFormData({ ...formData, video: e.target.checked })}
                    className="w-4 h-4 text-emerald-600 rounded focus:ring-emerald-500"
                  />
                  <span className="text-sm font-medium">Video Lengkap</span>
                </label>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 uppercase mb-1">Tanggal Masuk Data *</label>
                <input
                  type="date"
                  required
                  value={formData.tanggalMasuk}
                  onChange={(e) => setFormData({ ...formData, tanggalMasuk: e.target.value })}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 uppercase mb-1">Mulai Aktif *</label>
                  <input
                    type="date"
                    required
                    value={formData.mulaiAktif}
                    onChange={(e) => setFormData({ ...formData, mulaiAktif: e.target.value })}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 uppercase mb-1">Expired *</label>
                  <input
                    type="date"
                    required
                    value={formData.expired}
                    onChange={(e) => setFormData({ ...formData, expired: e.target.value })}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                  />
                </div>
              </div>

              {/* PILIHAN CEPAT DURASI EXPIRED (8 BULAN / 1 TAHUN) */}
              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1.5">
                  Pilih Cepat Durasi (dari Tanggal Mulai Aktif):
                </label>
                <div className="grid grid-cols-2 gap-2">
                  <button
                    type="button"
                    onClick={() => setFormData({ ...formData, expired: addDurationToDate(formData.mulaiAktif, 8) })}
                    className={`py-2 px-3 text-xs font-semibold rounded-lg border transition flex items-center justify-center gap-1.5 ${
                      formData.expired === addDurationToDate(formData.mulaiAktif, 8)
                        ? 'bg-indigo-600 text-white border-indigo-600 shadow-xs'
                        : 'bg-indigo-50 text-indigo-700 border-indigo-200 hover:bg-indigo-100'
                    }`}
                  >
                    <Calendar className="w-3.5 h-3.5" />
                    <span>+8 Bulan</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setFormData({ ...formData, expired: addDurationToDate(formData.mulaiAktif, 12) })}
                    className={`py-2 px-3 text-xs font-semibold rounded-lg border transition flex items-center justify-center gap-1.5 ${
                      formData.expired === addDurationToDate(formData.mulaiAktif, 12)
                        ? 'bg-indigo-600 text-white border-indigo-600 shadow-xs'
                        : 'bg-indigo-50 text-indigo-700 border-indigo-200 hover:bg-indigo-100'
                    }`}
                  >
                    <Calendar className="w-3.5 h-3.5" />
                    <span>+1 Tahun (12 Bln)</span>
                  </button>
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 uppercase mb-1">Link / Tautan</label>
                <input
                  type="url"
                  placeholder="https://drive.google.com/..."
                  value={formData.link}
                  onChange={(e) => setFormData({ ...formData, link: e.target.value })}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                />
              </div>

              <div className="pt-3 flex items-center justify-end gap-2 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setIsModalOpen(false)}
                  className="px-4 py-2 text-sm font-medium text-slate-600 hover:bg-slate-100 rounded-lg transition"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 text-sm font-semibold text-white bg-indigo-600 hover:bg-indigo-700 rounded-lg shadow-sm transition"
                >
                  Simpan Data
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* MODAL PENGATURAN GOOGLE APPS SCRIPT & TEMPLATE WA */}
      {isSettingsOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white rounded-2xl shadow-xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div className="flex items-center gap-2">
                <Settings className="w-5 h-5 text-indigo-600" />
                <h2 className="text-lg font-bold text-slate-900">Koneksi Google Sheets & Template WA</h2>
              </div>
              <button onClick={() => setIsSettingsOpen(false)} className="text-slate-400 hover:text-slate-600">
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-6 overflow-y-auto space-y-6">
              {/* BAGIAN 1: URL WEB APP */}
              <div className="space-y-2">
                <label className="block text-sm font-bold text-slate-800">
                  1. URL Web App Google Apps Script
                </label>
                <p className="text-xs text-slate-500">
                  Tempelkan URL hasil deploy Apps Script Anda di bawah ini agar setiap perubahan otomatis tersimpan ke Google Sheets.
                </p>
                <div className="flex gap-2">
                  <input
                    type="url"
                    placeholder="https://script.google.com/macros/s/AKfycb.../exec"
                    value={gasUrl}
                    onChange={(e) => {
                      setGasUrl(e.target.value);
                      localStorage.setItem('masa_aktif_gas_url', e.target.value);
                    }}
                    className="flex-1 px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                  />
                  <button
                    onClick={() => syncToGoogleSheet()}
                    className="px-4 py-2 text-sm font-semibold bg-emerald-600 text-white rounded-lg hover:bg-emerald-700 transition whitespace-nowrap"
                  >
                    Tes & Sinkron
                  </button>
                </div>
              </div>

              {/* BAGIAN 2: KODE APPS SCRIPT SIAP SALIN */}
              <div className="space-y-2">
                <div className="flex items-center justify-between">
                  <label className="block text-sm font-bold text-slate-800">
                    2. Kode Google Apps Script (Salin ke Google Sheets Anda)
                  </label>
                  <button
                    onClick={copyScriptToClipboard}
                    className="inline-flex items-center gap-1.5 px-3 py-1 text-xs font-semibold bg-indigo-50 text-indigo-700 hover:bg-indigo-100 rounded-md transition"
                  >
                    {copiedScript ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
                    <span>{copiedScript ? 'Tersalin!' : 'Salin Kode Script'}</span>
                  </button>
                </div>
                <pre className="bg-slate-900 text-slate-100 p-3.5 rounded-xl text-xs overflow-x-auto max-h-48 font-mono leading-relaxed">
                  {APPS_SCRIPT_CODE}
                </pre>
              </div>

              {/* BAGIAN 3: TEMPLATE PESAN WHATSAPP */}
              <div className="space-y-2">
                <label className="block text-sm font-bold text-slate-800">
                  3. Template Pesan Pengingat WhatsApp
                </label>
                <p className="text-xs text-slate-500">
                  Gunakan variabel <code className="bg-slate-100 px-1 rounded">{'{nama}'}</code>, <code className="bg-slate-100 px-1 rounded">{'{expired}'}</code>, <code className="bg-slate-100 px-1 rounded">{'{sisa}'}</code>, dan <code className="bg-slate-100 px-1 rounded">{'{link}'}</code>.
                </p>
                <textarea
                  rows="3"
                  value={waTemplate}
                  onChange={(e) => {
                    setWaTemplate(e.target.value);
                    localStorage.setItem('masa_aktif_wa_tpl', e.target.value);
                  }}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:outline-none"
                />
              </div>
            </div>

            <div className="px-6 py-3.5 bg-slate-50 border-t border-slate-200 flex justify-end">
              <button
                onClick={() => setIsSettingsOpen(false)}
                className="px-5 py-2 text-sm font-semibold text-white bg-indigo-600 hover:bg-indigo-700 rounded-lg transition"
              >
                Selesai
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}