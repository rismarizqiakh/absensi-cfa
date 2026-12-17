<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ABSENSI KEHADIRAN CFA</title>
    <!-- Tailwind CSS CDN -->
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- SheetJS (XLSX) CDN untuk ekspor Excel asli (.xlsx) -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <!-- Google Fonts: Inter -->
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
    <!-- Font Awesome untuk Ikon -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <style>
        body {
            font-family: 'Inter', sans-serif;
            background-color: #0b4a33;
            background-image:
                radial-gradient(circle at 20% 20%, rgba(16, 185, 129, 0.25), transparent 50%),
                radial-gradient(circle at 80% 10%, rgba(251, 191, 36, 0.14), transparent 45%),
                linear-gradient(135deg, #063324 0%, #0d543a 50%, #072f21 100%);
            background-attachment: fixed;
            min-height: 100vh;
        }
        .pitch-lines {
            background-image:
                linear-gradient(to right, rgba(255,255,255,0.06) 1px, transparent 1px),
                linear-gradient(to bottom, rgba(255,255,255,0.06) 1px, transparent 1px);
            background-size: 56px 56px;
        }
    </style>
</head>
<body class="bg-[#0b4a33] text-slate-800 antialiased pitch-lines">

    <!-- Toast Notification -->
        }
    </style>
</head>
<body class="bg-green-600 text-slate-800 antialiased pitch-lines">
        <div class="max-w-6xl mx-auto flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
            <div class="flex items-center gap-3">
                <div class="w-12 h-12 rounded-2xl bg-gradient-to-br from-amber-400 to-emerald-600 flex items-center justify-center shadow-lg shadow-green-900/30 border-2 border-white">
                    <i class="fa-solid fa-futbol text-white text-2xl"></i>
                </div>
                <div>
                    <h1 class="text-xl sm:text-2xl font-black text-white tracking-tight drop-shadow-md">ABSENSI KEHADIRAN CFA</h1>
                    <p class="text-xs sm:text-sm text-green-50 font-bold drop-shadow-sm">Sistem Absensi Terpusat Real-Time (VPS)</p>
                </div>
            </div>
            <div class="flex flex-wrap items-center gap-2">
                <div id="syncStatusBadge" class="inline-flex items-center gap-2 px-3 py-1.5 rounded-full text-xs font-bold bg-white text-amber-800 border border-amber-300 shadow-md">
                    <span class="w-2 h-2 rounded-full bg-amber-500"></span>
                    <span>Menghubungkan ke Server...</span>
                </div>
                <div id="liveClock" class="px-3 py-1.5 rounded-full text-xs font-mono font-extrabold bg-white text-green-900 border border-green-200 shadow-md">
                    --:--:--
                </div>
                <button type="button" onclick="openOfficialModal()" title="Kelola Nomor HP Official"
                    class="p-2 rounded-xl bg-white hover:bg-green-50 text-green-900 border border-green-200 shadow-md transition">
                    <i class="fa-solid fa-user-gear"></i>
                </button>
            </div>
        </div>
    </header>

    <!-- Main Content -->
    <main class="max-w-6xl mx-auto px-4 pb-12">
        <div class="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">

            <!-- Panel Kiri: Role Switcher + Form Anggota / Login Official -->
            <section class="lg:col-span-5 bg-white/95 backdrop-blur-xl rounded-3xl p-5 sm:p-6 shadow-2xl border border-white/40">
                <p class="text-[11px] font-bold uppercase tracking-wider text-emerald-700 mb-2">Pilih Status Pengguna</p>
                <div class="grid grid-cols-2 gap-2 p-1.5 bg-slate-100 rounded-2xl mb-5">
                    <button id="roleTabAnggota" type="button" onclick="switchRole('anggota')"
                        class="py-2.5 px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-all bg-gradient-to-r from-emerald-600 to-teal-600 text-white shadow-md">
                        <i class="fa-solid fa-futbol"></i> Anggota
                    </button>
                    <button id="roleTabOfficial" type="button" onclick="switchRole('official')"
                        class="py-2.5 px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-all text-slate-600 hover:text-slate-900">
                        <i class="fa-solid fa-user-shield"></i> Official
                    </button>
                </div>

                <!-- FORM ANGGOTA -->
                <div id="anggotaFormContainer">
                    <div class="mb-4">
                        <h2 class="text-lg font-extrabold text-slate-800">Isi Kehadiran Anggota</h2>
                        <p class="text-xs text-slate-600 font-medium">Data langsung terkirim ke server pusat VPS CFA.</p>
                    </div>

                    <form id="attendanceForm" class="space-y-4">
                        <div>
                            <label for="phoneInput" class="block text-xs font-bold text-slate-700 mb-1.5">Nomor HP / WhatsApp <span class="text-rose-500">*</span></label>
                            <div class="relative">
                                <span class="absolute inset-y-0 left-0 flex items-center pl-3.5 text-slate-400">
                                    <i class="fa-solid fa-phone"></i>
                                </span>
                                <input id="phoneInput" type="tel" required placeholder="Contoh: 081234567890"
                                    class="w-full pl-10 pr-4 py-2.5 rounded-xl border border-slate-200 focus:border-emerald-500 focus:ring-2 focus:ring-emerald-200 outline-none text-sm transition">
                            </div>
                        </div>

                        <div>
                            <label for="nameInput" class="block text-xs font-bold text-slate-700 mb-1.5">Nama Lengkap Anggota <span class="text-rose-500">*</span></label>
                            <div class="relative">
                                <span class="absolute inset-y-0 left-0 flex items-center pl-3.5 text-slate-400">
                                    <i class="fa-solid fa-user"></i>
                                </span>
                                <input id="nameInput" type="text" required placeholder="Masukkan nama lengkap pemain"
                                    class="w-full pl-10 pr-4 py-2.5 rounded-xl border border-slate-200 focus:border-emerald-500 focus:ring-2 focus:ring-emerald-200 outline-none text-sm transition">
                            </div>
                        </div>

                        <div class="grid grid-cols-2 gap-3">
                            <div>
                                <label for="birthYearSelect" class="block text-xs font-bold text-slate-700 mb-1.5">Tahun Kelahiran <span class="text-rose-500">*</span></label>
                                <select id="birthYearSelect" required
                                    class="w-full px-3 py-2.5 rounded-xl border border-slate-200 focus:border-emerald-500 focus:ring-2 focus:ring-emerald-200 outline-none text-sm bg-white transition">
                                    <option value="">-- Pilih Tahun --</option>
                                </select>
                            </div>
                            <div>
                                <label class="block text-xs font-bold text-slate-700 mb-1.5">Usia / Kelompok Umur</label>
                                <div id="agePreview" class="w-full px-3 py-2.5 rounded-xl bg-slate-50 border border-slate-200 text-xs font-bold text-emerald-700 flex items-center justify-center min-h-[42px]">
                                    Otomatis
                                </div>
                            </div>
                        </div>

                        <div>
                            <label class="block text-xs font-bold text-slate-700 mb-2">Status Absensi <span class="text-rose-500">*</span></label>
                            <div class="grid grid-cols-3 gap-2">
                                <label class="cursor-pointer">
                                    <input type="radio" name="status" value="Hadir" class="peer sr-only" checked>
                                    <div class="p-2.5 rounded-xl border-2 border-slate-200 text-center text-xs font-bold text-slate-600 peer-checked:border-emerald-500 peer-checked:bg-emerald-50 peer-checked:text-emerald-700 transition">
                                        <i class="fa-solid fa-circle-check block text-base mb-1"></i> Hadir
                                    </div>
                                </label>
                                <label class="cursor-pointer">
                                    <input type="radio" name="status" value="Sakit" class="peer sr-only">
                                    <div class="p-2.5 rounded-xl border-2 border-slate-200 text-center text-xs font-bold text-slate-600 peer-checked:border-amber-500 peer-checked:bg-amber-50 peer-checked:text-amber-700 transition">
                                        <i class="fa-solid fa-briefcase-medical block text-base mb-1"></i> Sakit
                                    </div>
                                </label>
                                <label class="cursor-pointer">
                                    <input type="radio" name="status" value="Izin" class="peer sr-only">
                                    <div class="p-2.5 rounded-xl border-2 border-slate-200 text-center text-xs font-bold text-slate-600 peer-checked:border-sky-500 peer-checked:bg-sky-50 peer-checked:text-sky-700 transition">
                                        <i class="fa-solid fa-envelope-open-text block text-base mb-1"></i> Izin
                                    </div>
                                </label>
                            </div>
                        </div>

                        <button id="submitBtn" type="submit"
                            class="w-full py-3 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-700 hover:to-teal-700 text-white font-bold text-sm shadow-lg shadow-emerald-600/30 transition flex items-center justify-center gap-2">
                            <i class="fa-solid fa-paper-plane"></i>
                            <span>Simpan / Kirim Absensi</span>
                        </button>
                    </form>
                </div>

                <!-- VERIFIKASI OFFICIAL -->
                <div id="officialAuthContainer" class="hidden">
                    <div class="flex items-center gap-3 mb-4">
                        <div class="w-10 h-10 rounded-xl bg-gradient-to-br from-amber-400 to-emerald-600 flex items-center justify-center text-white shadow">
                            <i class="fa-solid fa-shield-halved"></i>
                        </div>
                        <div>
                            <h2 class="text-lg font-extrabold text-slate-800">Verifikasi Official CFA</h2>
                            <p class="text-xs text-slate-500">Masukkan Nomor HP Official yang terdaftar untuk membuka rekap</p>
                        </div>
                    </div>

                    <form id="officialVerifyForm" class="space-y-3">
                        <div>
                            <label for="officialPhoneInput" class="block text-xs font-bold text-slate-700 mb-1.5">Nomor HP Official Terdaftar</label>
                            <input id="officialPhoneInput" type="tel" required placeholder="Contoh: 081234567890"
                                class="w-full px-4 py-2.5 rounded-xl border border-slate-200 focus:border-amber-500 focus:ring-2 focus:ring-amber-200 outline-none text-sm font-mono">
                        </div>
                        <div>
                            <label for="officialPasswordInput" class="block text-xs font-bold text-slate-700 mb-1.5">Password Official</label>
                            <input id="officialPasswordInput" type="password" required placeholder="Masukkan password official"
                                class="w-full px-4 py-2.5 rounded-xl border border-slate-200 focus:border-amber-500 focus:ring-2 focus:ring-amber-200 outline-none text-sm">
                        </div>
                        <p id="officialVerifyError" class="hidden text-xs font-semibold text-rose-600 bg-rose-50 border border-rose-200 rounded-xl p-2.5"></p>
                        <button type="submit"
                            class="w-full py-3 rounded-xl bg-gradient-to-r from-amber-500 to-emerald-600 text-white font-bold text-sm shadow-lg transition flex items-center justify-center gap-2">
                            <i class="fa-solid fa-unlock-keyhole"></i> Buka Dashboard Rekap
                        </button>
                    </form>

                    <div id="officialActiveCard" class="hidden space-y-4">
                        <div class="p-4 rounded-2xl bg-emerald-50 border border-emerald-200 flex items-center gap-3">
                            <div class="w-10 h-10 rounded-xl bg-emerald-600 text-white flex items-center justify-center">
                                <i class="fa-solid fa-user-check"></i>
                            </div>
                            <div>
                                <p class="text-[10px] font-extrabold uppercase tracking-wider text-emerald-700">Akses Official Terverifikasi</p>
                                <p id="verifiedOfficialName" class="text-sm font-extrabold text-slate-800">-</p>
                                <p id="verifiedOfficialPhone" class="text-xs font-mono text-emerald-800">-</p>
                            </div>
                        </div>
                        <p class="text-xs text-slate-600 leading-relaxed">
                            Seluruh status kehadiran anggota (<strong>Hadir, Sakit, Izin</strong>) dari semua HP/komputer yang tersimpan di server VPS telah terbuka di panel rekap.
                        </p>
                        <div class="grid grid-cols-2 gap-2">
                            <button type="button" onclick="openOfficialModal()"
                                class="py-2.5 px-3 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold flex items-center justify-center gap-1.5 transition">
                                <i class="fa-solid fa-users-gear"></i> Kelola HP Official
                            </button>
                            <button type="button" onclick="logoutOfficial()"
                                class="py-2.5 px-3 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-xs font-bold flex items-center justify-center gap-1.5 transition">
                                <i class="fa-solid fa-lock"></i> Kunci & Keluar
                            </button>
                        </div>
                    </div>
                </div>
            </section>

            <!-- Panel Kanan -->
            <section class="lg:col-span-7 space-y-5">

                <!-- Panel Riwayat Pribadi (Mode Anggota) -->
                <div id="anggotaPersonalPanel" class="bg-white/95 backdrop-blur-xl rounded-3xl p-5 sm:p-6 shadow-2xl border border-white/40">
                    <div class="flex items-center justify-between mb-4">
                        <div>
                            <h3 class="text-base sm:text-lg font-extrabold text-slate-800">Riwayat Absensi dari Perangkat Ini</h3>
                            <p class="text-xs text-slate-600 font-medium">Rekap keseluruhan anggota hanya bisa dibuka pada mode Official.</p>
                        </div>
                        <span class="px-2.5 py-1 rounded-full text-[11px] font-bold bg-emerald-100 text-emerald-800">Tersimpan ke VPS</span>
                    </div>
                    <div id="personalHistoryList" class="space-y-2.5">
                        <p class="text-xs text-slate-600 font-medium text-center py-6">Belum ada absensi dikirim dari perangkat ini.</p>
                    </div>
                </div>

                <!-- Panel Dashboard Rekap (Mode Official) -->
                <div id="officialDashboardPanel" class="hidden space-y-4">
                    <!-- Kartu Statistik -->
                    <div class="grid grid-cols-2 sm:grid-cols-4 gap-3">
                        <div class="bg-white rounded-2xl p-4 shadow-md border-2 border-slate-200">
                            <p class="text-[11px] font-extrabold text-slate-600 uppercase flex items-center justify-between">Total <i class="fa-solid fa-users text-emerald-700 text-sm"></i></p>
                            <p id="statTotal" class="text-3xl font-black text-slate-900 mt-1">0</p>
                        </div>
                        <div class="bg-emerald-50 rounded-2xl p-4 shadow-md border-2 border-emerald-300">
                            <p class="text-[11px] font-extrabold text-emerald-800 uppercase flex items-center justify-between">Hadir <i class="fa-solid fa-circle-check text-emerald-600 text-sm"></i></p>
                            <p id="statHadir" class="text-3xl font-black text-emerald-700 mt-1">0</p>
                        </div>
                        <div class="bg-amber-50 rounded-2xl p-4 shadow-md border-2 border-amber-300">
                            <p class="text-[11px] font-extrabold text-amber-800 uppercase flex items-center justify-between">Sakit <i class="fa-solid fa-briefcase-medical text-amber-600 text-sm"></i></p>
                            <p id="statSakit" class="text-3xl font-black text-amber-700 mt-1">0</p>
                        </div>
                        <div class="bg-sky-50 rounded-2xl p-4 shadow-md border-2 border-sky-300">
                            <p class="text-[11px] font-extrabold text-sky-800 uppercase flex items-center justify-between">Izin <i class="fa-solid fa-envelope-open-text text-sky-600 text-sm"></i></p>
                            <p id="statIzin" class="text-3xl font-black text-sky-700 mt-1">0</p>
                        </div>
                    </div>

                    <!-- Tabel Rekap -->
                    <div class="bg-white rounded-3xl p-5 sm:p-6 shadow-2xl border border-slate-200">
                        <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 mb-4">
                            <div>
                                <span class="inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-[11px] font-extrabold bg-amber-100 text-amber-900 border border-amber-300 mb-1.5">
                                    <i class="fa-solid fa-shield-halved"></i> Mode Official Aktif
                                </span>
                                <h3 class="text-lg sm:text-xl font-black text-slate-900">Daftar Kehadiran Seluruh Anggota</h3>
                                <p class="text-xs font-medium text-slate-600">Data tersinkron otomatis dari server VPS setiap 15 detik</p>
                            </div>
                            <div class="flex flex-wrap gap-2">
                                <button type="button" onclick="syncFromVPS(true)"
                                    class="px-3.5 py-2 rounded-xl bg-sky-600 hover:bg-sky-700 text-white text-xs font-bold flex items-center gap-1.5 shadow transition">
                                    <i class="fa-solid fa-rotate"></i> Refresh Server
                                </button>
                                <button type="button" onclick="downloadCSV()"
                                    class="px-3.5 py-2 rounded-xl bg-teal-600 hover:bg-teal-700 text-white text-xs font-bold flex items-center gap-1.5 shadow transition">
                                    <i class="fa-solid fa-file-csv"></i> Spreadsheet
                                </button>
                                <button type="button" onclick="downloadExcel()"
                                    class="px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold flex items-center gap-1.5 shadow transition">
                                    <i class="fa-solid fa-file-excel"></i> Excel
                                </button>
                            </div>
                        </div>

                        <!-- Filter Status -->
                        <div class="flex flex-wrap items-center gap-2 mb-3">
                            <span class="text-xs font-semibold text-slate-500 mr-1">Filter Status:</span>
                            <button id="filterPillALL" type="button" onclick="setStatusFilter('ALL')" class="px-3 py-1.5 rounded-xl text-xs font-bold bg-slate-900 text-white shadow-sm transition">Semua</button>
                            <button id="filterPillHadir" type="button" onclick="setStatusFilter('Hadir')" class="px-3 py-1.5 rounded-xl text-xs font-bold bg-emerald-50 text-emerald-700 border border-emerald-200 hover:bg-emerald-100 transition">Hadir</button>
                            <button id="filterPillSakit" type="button" onclick="setStatusFilter('Sakit')" class="px-3 py-1.5 rounded-xl text-xs font-bold bg-amber-50 text-amber-700 border border-amber-200 hover:bg-amber-100 transition">Sakit</button>
                            <button id="filterPillIzin" type="button" onclick="setStatusFilter('Izin')" class="px-3 py-1.5 rounded-xl text-xs font-bold bg-sky-50 text-sky-700 border border-sky-200 hover:bg-sky-100 transition">Izin</button>
                        </div>

                        <!-- Statistik Persentase Kehadiran di dalam Rekap -->
                        <div class="mb-4 p-3.5 rounded-2xl bg-slate-50 border border-slate-200">
                            <div class="flex flex-wrap items-center justify-between gap-2 mb-2">
                                <span class="text-xs font-extrabold text-slate-800 flex items-center gap-1.5">
                                    <i class="fa-solid fa-chart-pie text-emerald-600"></i> Statistik Kehadiran
                                </span>
                                <div class="flex flex-wrap items-center gap-3 text-[11px] font-bold">
                                    <span class="text-emerald-700">Hadir: <span id="pctHadir">0%</span></span>
                                    <span class="text-amber-700">Sakit: <span id="pctSakit">0%</span></span>
                                    <span class="text-sky-700">Izin: <span id="pctIzin">0%</span></span>
                                </div>
                            </div>
                            <div class="w-full h-3 rounded-full bg-slate-200 overflow-hidden flex">
                                <div id="barHadir" class="h-full bg-emerald-500 transition-all duration-300" style="width: 0%"></div>
                                <div id="barSakit" class="h-full bg-amber-400 transition-all duration-300" style="width: 0%"></div>
                                <div id="barIzin" class="h-full bg-sky-500 transition-all duration-300" style="width: 0%"></div>
                            </div>
                        </div>

                        <!-- Search & Reset -->
                        <div class="flex flex-col sm:flex-row gap-2 mb-4">
                            <div class="relative flex-1">
                                <span class="absolute inset-y-0 left-0 flex items-center pl-3.5 text-slate-400">
                                    <i class="fa-solid fa-magnifying-glass"></i>
                                </span>
                                <input id="searchInput" type="text" oninput="renderTable()" placeholder="Cari nama, nomor HP, atau tahun lahir..."
                                    class="w-full pl-10 pr-4 py-2 rounded-xl border border-slate-200 focus:border-emerald-500 outline-none text-xs sm:text-sm">
                            </div>
                            <button type="button" onclick="confirmResetAll()"
                                class="px-3.5 py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-600 border border-rose-200 text-xs font-bold flex items-center justify-center gap-1.5 transition">
                                <i class="fa-solid fa-trash-can"></i> Reset Semua Data
                            </button>
                        </div>

                        <div class="overflow-x-auto rounded-2xl border-2 border-slate-200 bg-white">
                            <table class="w-full text-left border-collapse">
                                <thead>
                                    <tr class="bg-slate-800 text-[11px] uppercase tracking-wider text-white font-extrabold border-b border-slate-700">
                                        <th class="py-3.5 px-3">No</th>
                                        <th class="py-3.5 px-3">Anggota & HP</th>
                                        <th class="py-3.5 px-3">Waktu Absen (Tanggal & Jam)</th>
                                        <th class="py-3.5 px-3">Tahun Lahir / Usia</th>
                                        <th class="py-3.5 px-3">Status</th>
                                        <th class="py-3.5 px-3 text-center">Aksi</th>
                                    </tr>
                                </thead>
                                <tbody id="attendanceTableBody" class="divide-y divide-slate-200 text-xs sm:text-sm bg-white">
                                    <tr>
                                        <td colspan="6" class="text-center py-8 text-slate-600 font-semibold">Memuat data dari server VPS...</td>
                                    </tr>
                                </tbody>
                            </table>
                        </div>
                    </div>
                </div>
            </section>
        </div>
    </main>

    <!-- Footer -->
    <footer class="text-center pb-6 px-4 text-xs text-white font-bold drop-shadow-sm">
        &copy; <span id="footerYear"></span> ABSENSI KEHADIRAN CFA — Terintegrasi Server VPS Real-Time
    </footer>

    <!-- Modal Kelola Official -->
    <div id="officialModal" class="hidden fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4">
        <div class="bg-white rounded-3xl max-w-md w-full p-5 sm:p-6 shadow-2xl">
            <div class="flex items-center justify-between mb-4">
                <div class="flex items-center gap-2.5">
                    <div class="w-9 h-9 rounded-xl bg-amber-100 text-amber-700 flex items-center justify-center">
                        <i class="fa-solid fa-user-shield"></i>
                    </div>
                    <div>
                        <h3 class="font-extrabold text-slate-800 text-sm sm:text-base">Kelola HP Official CFA</h3>
                        <p class="text-[11px] text-slate-500">Tersimpan permanen di Server VPS</p>
                    </div>
                </div>
                <button type="button" onclick="closeOfficialModal()" class="p-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-600">
                    <i class="fa-solid fa-xmark"></i>
                </button>
            </div>

            <div class="bg-amber-50/70 border border-amber-200 rounded-2xl p-3.5 mb-4">
                <div class="flex items-center justify-between mb-2">
                    <span class="text-xs font-bold text-amber-900">Daftar Official Terdaftar</span>
                    <span id="officialCountBadge" class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-amber-200 text-amber-900">0 Official</span>
                </div>
                <div id="officialListContainer" class="space-y-2 max-h-44 overflow-y-auto pr-1"></div>
            </div>

            <div class="space-y-2.5">
                <input id="newOfficialName" type="text" placeholder="Nama / Jabatan (mis. Coach Budi)"
                    class="w-full px-3.5 py-2 rounded-xl border border-slate-200 text-xs outline-none focus:border-amber-500">
                <input id="newOfficialPhone" type="tel" placeholder="Nomor HP (mis. 081298765432)"
                    class="w-full px-3.5 py-2 rounded-xl border border-slate-200 text-xs font-mono outline-none focus:border-amber-500">
                <div class="flex gap-2">
                    <input id="newOfficialPassword" type="password" placeholder="Password (default: cfa123)"
                        class="flex-1 px-3.5 py-2 rounded-xl border border-slate-200 text-xs outline-none focus:border-amber-500">
                    <button id="saveOfficialBtn" type="button" onclick="saveOfficialNumber()"
                        class="px-4 py-2 rounded-xl bg-amber-500 hover:bg-amber-600 text-white text-xs font-bold shadow transition">
                        Save
                    </button>
                </div>
                <button id="cancelEditOfficialBtn" type="button" onclick="cancelEditOfficial()"
                    class="hidden w-full py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-600 text-[11px] font-bold transition">
                    Batal Edit
                </button>
            </div>
        </div>
    </div>

    <script>
        const API_BASE_URL = '/api';
        const STORAGE_KEY = 'cfa_attendance_records_vps_v1';
        const PERSONAL_STORAGE_KEY = 'cfa_personal_attendance_vps_v1';
        const OFFICIAL_SESSION_KEY = 'cfa_official_session_vps_v1';

        const DEFAULT_OFFICIALS = [
            { name: 'Admin / Head Coach CFA', phone: '081234567890', password: 'cfa123' },
            { name: 'Admin CFA', phone: '085624743291', password: 'cfa123' },
            { name: 'Coach Budi', phone: '08216102400', password: 'cfa123' },
            { name: 'Coach Kiper Marcell Akmal', phone: '082293241338', password: 'cfa123' },
            { name: 'Coach Ilham', phone: '083863288424', password: 'cfa123' },
            { name: 'Coach Dedi', phone: '0881022700140', password: 'cfa123' },
            { name: 'Dharmawan', phone: '088706347271', password: 'cfa123' }
        ];

        let attendanceRecords = [];
        let personalRecords = [];
        let registeredOfficials = [...DEFAULT_OFFICIALS];
        let verifiedOfficial = null;
        let currentStatusFilter = 'ALL';
        let editingOfficialPhone = null;

        document.addEventListener('DOMContentLoaded', async () => {
            const yearEl = document.getElementById('footerYear');
            if (yearEl) yearEl.textContent = new Date().getFullYear();

            initBirthYearDropdown();
            updateClock();
            setInterval(updateClock, 1000);

            loadFromLocalCache();
            renderOfficialListInModal();
            restoreOfficialSession();
            renderPersonalHistory();
            renderTable();

            await syncFromVPS(false);
            setInterval(() => syncFromVPS(false), 15000);
        });

        function initBirthYearDropdown() {
            const select = document.getElementById('birthYearSelect');
            for (let y = 2010; y <= 2021; y++) {
                const opt = document.createElement('option');
                opt.value = y;
                opt.textContent = y;
                select.appendChild(opt);
            }
            select.addEventListener('change', () => {
                const val = parseInt(select.value, 10);
                const preview = document.getElementById('agePreview');
                if (!val) {
                    preview.textContent = 'Otomatis';
                    return;
                }
                const age = new Date().getFullYear() - val;
                preview.textContent = `${age} Tahun (KU-${age})`;
            });
        }

        function updateClock() {
            const now = new Date();
            const el = document.getElementById('liveClock');
            if (el) el.textContent = now.toLocaleTimeString('id-ID', { hour12: false });
        }

        function showToast(message, type = 'info') {
            const container = document.getElementById('toastContainer');
            const colors = {
                success: 'bg-emerald-600 text-white border-emerald-400',
                error: 'bg-rose-600 text-white border-rose-400',
                info: 'bg-slate-800 text-white border-slate-600'
            };
            const el = document.createElement('div');
            el.className = `pointer-events-auto px-4 py-3 rounded-2xl border shadow-xl text-xs font-semibold transition-all ${colors[type] || colors.info}`;
            el.textContent = message;
            container.appendChild(el);
            setTimeout(() => {
                el.style.opacity = '0';
                setTimeout(() => el.remove(), 300);
            }, 3500);
        }

        function escapeHTML(str) {
            return String(str || '').replace(/[&<>"']/g, s => ({
                '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
            })[s]);
        }

        function normalizePhone(phoneStr) {
            let digits = String(phoneStr || '').replace(/\D/g, '');
            if (digits.startsWith('62')) digits = '0' + digits.slice(2);
            return digits;
        }

        function loadFromLocalCache() {
            try {
                const raw = localStorage.getItem(STORAGE_KEY);
                if (raw) attendanceRecords = JSON.parse(raw) || [];
                const rawP = localStorage.getItem(PERSONAL_STORAGE_KEY);
                if (rawP) personalRecords = JSON.parse(rawP) || [];
            } catch (e) {
                attendanceRecords = [];
                personalRecords = [];
            }
        }

        async function syncFromVPS(showNotif = false) {
            try {
                const res = await fetch(`${API_BASE_URL}/data?_t=${Date.now()}`, { cache: 'no-store' });
                if (!res.ok) throw new Error('HTTP ' + res.status);
                const data = await res.json();

                if (Array.isArray(data.records)) {
                    attendanceRecords = data.records;
                    localStorage.setItem(STORAGE_KEY, JSON.stringify(attendanceRecords));
                }
                if (Array.isArray(data.officials) && data.officials.length > 0) {
                    const mergedMap = new Map();
                    DEFAULT_OFFICIALS.forEach(o => mergedMap.set(normalizePhone(o.phone), o));
                    data.officials.forEach(o => mergedMap.set(normalizePhone(o.phone), o));
                    registeredOfficials = Array.from(mergedMap.values());
                    renderOfficialListInModal();
                }

                updateSyncBadge(true);
                renderTable();
                if (showNotif) showToast(`Data server diperbarui (${attendanceRecords.length} absensi).`, 'success');
            } catch (err) {
                updateSyncBadge(false);
                if (showNotif) showToast('Gagal terhubung ke server VPS.', 'error');
            }
        }

        function updateSyncBadge(connected) {
            const badge = document.getElementById('syncStatusBadge');
            if (!badge) return;
            if (connected) {
                badge.className = 'inline-flex items-center gap-2 px-3 py-1.5 rounded-full text-xs font-bold bg-white text-emerald-800 border border-emerald-300 shadow-md';
                badge.innerHTML = '<span class="w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span><span>Terhubung ke Server VPS (Live)</span>';
            } else {
                badge.className = 'inline-flex items-center gap-2 px-3 py-1.5 rounded-full text-xs font-bold bg-white text-amber-800 border border-amber-300 shadow-md';
                badge.innerHTML = '<span class="w-2 h-2 rounded-full bg-amber-500"></span><span>Menghubungkan ke Server...</span>';
            }
        }

        // Kirim Absensi ke Server VPS
        document.getElementById('attendanceForm').addEventListener('submit', async function (e) {
            e.preventDefault();
            const hp = normalizePhone(document.getElementById('phoneInput').value);
            const nama = document.getElementById('nameInput').value.trim();
            const tahunLahir = parseInt(document.getElementById('birthYearSelect').value, 10);
            const status = document.querySelector('input[name="status"]:checked')?.value || 'Hadir';

            if (!hp || !nama || !tahunLahir) {
                showToast('Harap lengkapi semua kolom wajib!', 'error');
                return;
            }

            const btn = document.getElementById('submitBtn');
            btn.disabled = true;
            btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Memeriksa Data...';

            // Sinkronkan data terbaru dari server VPS sebelum cek duplikat
            await syncFromVPS(false);

            const todayDateStr = new Date().toLocaleDateString('id-ID');
            const normalizedName = nama.toLowerCase().replace(/\s+/g, ' ');

            // Cek apakah sudah ada absensi di hari yang sama dengan No HP ATAU Nama yang sama
            const duplicateRecord = attendanceRecords.find(r => {
                const recordDateStr = r.dateKey || String(r.timestamp || '').split(',')[0].trim();
                const isSameDay = recordDateStr === todayDateStr;
                if (!isSameDay) return false;

                const isSamePhone = normalizePhone(r.hp) === hp;
                const isSameName = String(r.nama || '').trim().toLowerCase().replace(/\s+/g, ' ') === normalizedName;
                return isSamePhone || isSameName;
            });

            if (duplicateRecord) {
                const alasan = normalizePhone(duplicateRecord.hp) === hp ? `Nomor HP ${hp}` : `Nama "${nama}"`;
                showToast(`Gagal! ${alasan} sudah absen hari ini (${duplicateRecord.status}).`, 'error');
                btn.disabled = false;
                btn.innerHTML = '<i class="fa-solid fa-paper-plane"></i><span>Simpan / Kirim Absensi</span>';
                return;
            }

            const usia = new Date().getFullYear() - tahunLahir;
            const now = new Date();
            const fullTimestamp = now.toLocaleString('id-ID', {
                weekday: 'long',
                day: '2-digit',
                month: 'long',
                year: 'numeric',
                hour: '2-digit',
                minute: '2-digit',
                second: '2-digit',
                hour12: false
            }) + ' WIB';
            const record = {
                id: Date.now().toString(),
                timestamp: fullTimestamp,
                dateKey: todayDateStr,
                hp,
                nama,
                tahunLahir,
                usia,
                status
            };

            try {
                const res = await fetch(`${API_BASE_URL}/attendance`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(record)
                });
                if (!res.ok) throw new Error('Gagal menyimpan ke server');

                personalRecords.unshift(record);
                localStorage.setItem(PERSONAL_STORAGE_KEY, JSON.stringify(personalRecords.slice(0, 20)));
                renderPersonalHistory();

                await syncFromVPS(false);
                this.reset();
                document.getElementById('agePreview').textContent = 'Otomatis';
                showToast(`Absensi ${nama} (${status}) berhasil masuk ke Server VPS!`, 'success');
            } catch (err) {
                showToast('Gagal mengirim ke server VPS. Coba lagi.', 'error');
            } finally {
                btn.disabled = false;
                btn.innerHTML = '<i class="fa-solid fa-paper-plane"></i><span>Simpan / Kirim Absensi</span>';
            }
        });

        function renderPersonalHistory() {
            const container = document.getElementById('personalHistoryList');
            if (!personalRecords.length) {
                container.innerHTML = '<p class="text-xs text-slate-400 text-center py-6">Belum ada absensi dikirim dari perangkat ini.</p>';
                return;
            }
            const badgeColor = {
                Hadir: 'bg-emerald-100 text-emerald-800',
                Sakit: 'bg-amber-100 text-amber-800',
                Izin: 'bg-sky-100 text-sky-800'
            };
            container.innerHTML = personalRecords.map(r => `
                <div class="flex items-center justify-between p-3 rounded-2xl bg-slate-50 border border-slate-200/80">
                    <div>
                        <p class="text-xs font-extrabold text-slate-800">${escapeHTML(r.nama)}</p>
                        <p class="text-[11px] text-slate-500">${escapeHTML(r.hp)} • Lahir ${escapeHTML(r.tahunLahir)} (${escapeHTML(r.usia)} th)</p>
                        <p class="text-[10px] text-slate-400">${escapeHTML(r.timestamp)}</p>
                    </div>
                    <span class="px-2.5 py-1 rounded-full text-[11px] font-bold ${badgeColor[r.status] || 'bg-slate-200'}">${escapeHTML(r.status)}</span>
                </div>
            `).join('');
        }

        function switchRole(role) {
            const tabA = document.getElementById('roleTabAnggota');
            const tabO = document.getElementById('roleTabOfficial');
            const formA = document.getElementById('anggotaFormContainer');
            const authO = document.getElementById('officialAuthContainer');
            const panelA = document.getElementById('anggotaPersonalPanel');
            const panelO = document.getElementById('officialDashboardPanel');

            if (role === 'anggota') {
                tabA.className = 'py-2.5 px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-all bg-gradient-to-r from-emerald-600 to-teal-600 text-white shadow-md';
                tabO.className = 'py-2.5 px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-all text-slate-600 hover:text-slate-900';
                formA.classList.remove('hidden');
                authO.classList.add('hidden');
                panelA.classList.remove('hidden');
                panelO.classList.add('hidden');
            } else {
                tabO.className = 'py-2.5 px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-all bg-gradient-to-r from-amber-500 to-emerald-600 text-white shadow-md';
                tabA.className = 'py-2.5 px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-all text-slate-600 hover:text-slate-900';
                formA.classList.add('hidden');
                authO.classList.remove('hidden');
                updateOfficialViewState();
            }
        }

        document.getElementById('officialVerifyForm').addEventListener('submit', async function (e) {
            e.preventDefault();
            const input = document.getElementById('officialPhoneInput');
            const passInput = document.getElementById('officialPasswordInput');
            const errEl = document.getElementById('officialVerifyError');
            const norm = normalizePhone(input.value);
            const pass = passInput.value.trim();

            await syncFromVPS(false);
            const matched = registeredOfficials.find(o => normalizePhone(o.phone) === norm);
            if (!matched) {
                errEl.textContent = `Nomor HP ${input.value} tidak terdaftar sebagai Official CFA!`;
                errEl.classList.remove('hidden');
                return;
            }
            const expectedPass = matched.password || 'cfa123';
            if (pass !== expectedPass) {
                errEl.textContent = 'Password Official salah! Silakan coba lagi.';
                errEl.classList.remove('hidden');
                return;
            }
            errEl.classList.add('hidden');
            verifiedOfficial = matched;
            sessionStorage.setItem(OFFICIAL_SESSION_KEY, JSON.stringify(matched));
            input.value = '';
            passInput.value = '';
            updateOfficialViewState();
            showToast(`Selamat datang, ${matched.name}!`, 'success');
        });

        function restoreOfficialSession() {
            try {
                const raw = sessionStorage.getItem(OFFICIAL_SESSION_KEY);
                if (raw) {
                    const parsed = JSON.parse(raw);
                    if (registeredOfficials.some(o => normalizePhone(o.phone) === normalizePhone(parsed.phone))) {
                        verifiedOfficial = parsed;
                    }
                }
            } catch (e) {}
        }

        function updateOfficialViewState() {
            const form = document.getElementById('officialVerifyForm');
            const active = document.getElementById('officialActiveCard');
            const panelA = document.getElementById('anggotaPersonalPanel');
            const panelO = document.getElementById('officialDashboardPanel');

            if (verifiedOfficial) {
                form.classList.add('hidden');
                active.classList.remove('hidden');
                document.getElementById('verifiedOfficialName').textContent = verifiedOfficial.name;
                document.getElementById('verifiedOfficialPhone').textContent = verifiedOfficial.phone;
                panelA.classList.add('hidden');
                panelO.classList.remove('hidden');
                renderTable();
            } else {
                form.classList.remove('hidden');
                active.classList.add('hidden');
                panelA.classList.remove('hidden');
                panelO.classList.add('hidden');
            }
        }

        function logoutOfficial() {
            verifiedOfficial = null;
            sessionStorage.removeItem(OFFICIAL_SESSION_KEY);
            updateOfficialViewState();
        }

        function setStatusFilter(status) {
            currentStatusFilter = status;
            const styles = {
                ALL: ['bg-slate-900 text-white shadow-sm', 'bg-slate-100 text-slate-600 border border-slate-200'],
                Hadir: ['bg-emerald-600 text-white shadow-sm', 'bg-emerald-50 text-emerald-700 border border-emerald-200'],
                Sakit: ['bg-amber-500 text-white shadow-sm', 'bg-amber-50 text-amber-700 border border-amber-200'],
                Izin: ['bg-sky-600 text-white shadow-sm', 'bg-sky-50 text-sky-700 border border-sky-200']
            };
            Object.keys(styles).forEach(k => {
                const el = document.getElementById('filterPill' + k);
                if (el) el.className = `px-3 py-1.5 rounded-xl text-xs font-bold transition ${k === status ? styles[k][0] : styles[k][1]}`;
            });
            renderTable();
        }

        function renderTable() {
            const total = attendanceRecords.length;
            const hadir = attendanceRecords.filter(r => r.status === 'Hadir').length;
            const sakit = attendanceRecords.filter(r => r.status === 'Sakit').length;
            const izin = attendanceRecords.filter(r => r.status === 'Izin').length;

            document.getElementById('statTotal').textContent = total;
            document.getElementById('statHadir').textContent = hadir;
            document.getElementById('statSakit').textContent = sakit;
            document.getElementById('statIzin').textContent = izin;

            // Update statistik persentase & progress bar di dalam rekap
            const pHadir = total ? Math.round((hadir / total) * 100) : 0;
            const pSakit = total ? Math.round((sakit / total) * 100) : 0;
            const pIzin = total ? Math.round((izin / total) * 100) : 0;
            const elPctH = document.getElementById('pctHadir');
            const elPctS = document.getElementById('pctSakit');
            const elPctI = document.getElementById('pctIzin');
            const elBarH = document.getElementById('barHadir');
            const elBarS = document.getElementById('barSakit');
            const elBarI = document.getElementById('barIzin');
            if (elPctH) elPctH.textContent = `${pHadir}%`;
            if (elPctS) elPctS.textContent = `${pSakit}%`;
            if (elPctI) elPctI.textContent = `${pIzin}%`;
            if (elBarH) elBarH.style.width = `${pHadir}%`;
            if (elBarS) elBarS.style.width = `${pSakit}%`;
            if (elBarI) elBarI.style.width = `${pIzin}%`;

            const query = (document.getElementById('searchInput')?.value || '').toLowerCase();
            const filtered = attendanceRecords.filter(r => {
                const matchStatus = currentStatusFilter === 'ALL' || r.status === currentStatusFilter;
                const matchQuery = !query ||
                    String(r.nama || '').toLowerCase().includes(query) ||
                    String(r.hp || '').toLowerCase().includes(query) ||
                    String(r.tahunLahir || '').includes(query);
                return matchStatus && matchQuery;
            });

            const tbody = document.getElementById('attendanceTableBody');
            if (!filtered.length) {
                tbody.innerHTML = '<tr><td colspan="6" class="text-center py-8 text-slate-400">Belum ada data absensi yang sesuai.</td></tr>';
                return;
            }

            const badgeColor = {
                Hadir: 'bg-emerald-100 text-emerald-800',
                Sakit: 'bg-amber-100 text-amber-800',
                Izin: 'bg-sky-100 text-sky-800'
            };
            tbody.innerHTML = filtered.map((r, i) => `
                <tr class="hover:bg-slate-50 transition">
                    <td class="py-3 px-3 text-slate-400 font-mono text-xs">${i + 1}</td>
                    <td class="py-3 px-3">
                        <p class="font-bold text-slate-800">${escapeHTML(r.nama)}</p>
                        <p class="text-[11px] text-slate-500 font-mono">${escapeHTML(r.hp)}</p>
                    </td>
                    <td class="py-3 px-3">
                        <p class="text-[11px] font-semibold text-slate-700 whitespace-nowrap">${escapeHTML(r.timestamp)}</p>
                    </td>
                    <td class="py-3 px-3">
                        <p class="font-semibold text-slate-700">Tahun ${escapeHTML(r.tahunLahir)}</p>
                        <p class="text-[11px] text-emerald-700 font-bold">${escapeHTML(r.usia)} Tahun (KU-${escapeHTML(r.usia)})</p>
                    </td>
                    <td class="py-3 px-3">
                        <span class="px-2.5 py-1 rounded-full text-[11px] font-bold ${badgeColor[r.status] || 'bg-slate-200'}">${escapeHTML(r.status)}</span>
                    </td>
                    <td class="py-3 px-3 text-center">
                        <button type="button" onclick="deleteRecord('${escapeHTML(r.id)}')" class="p-1.5 text-slate-400 hover:text-rose-600 rounded-lg transition" title="Hapus">
                            <i class="fa-solid fa-trash-can"></i>
                        </button>
                    </td>
                </tr>
            `).join('');
        }

        async function deleteRecord(id) {
            try {
                await fetch(`${API_BASE_URL}/attendance/${encodeURIComponent(id)}`, { method: 'DELETE' });
                await syncFromVPS(false);
                showToast('1 data absensi dihapus dari server.', 'info');
            } catch (e) {
                showToast('Gagal menghapus data.', 'error');
            }
        }

        async function confirmResetAll() {
            try {
                await fetch(`${API_BASE_URL}/attendance`, { method: 'DELETE' });
                await syncFromVPS(false);
                showToast('Seluruh data absensi di server telah direset.', 'info');
            } catch (e) {
                showToast('Gagal mereset data.', 'error');
            }
        }

        function openOfficialModal() {
            document.getElementById('officialModal').classList.remove('hidden');
            renderOfficialListInModal();
        }
        function closeOfficialModal() {
            document.getElementById('officialModal').classList.add('hidden');
        }
        function renderOfficialListInModal() {
            const container = document.getElementById('officialListContainer');
            const badge = document.getElementById('officialCountBadge');
            if (!container || !badge) return;
            badge.textContent = `${registeredOfficials.length} Official`;
            container.innerHTML = registeredOfficials.map(o => `
                <div class="flex items-center justify-between px-3 py-2 bg-white border border-amber-200 rounded-xl text-xs">
                    <div>
                        <p class="font-bold text-slate-800">${escapeHTML(o.name)}</p>
                        <p class="text-[11px] font-mono text-amber-800">${escapeHTML(o.phone)}</p>
                    </div>
                    <div class="flex items-center gap-1">
                        <button type="button" onclick="editOfficialNumber('${escapeHTML(o.phone)}')" class="p-1.5 text-slate-400 hover:text-amber-600" title="Edit Official">
                            <i class="fa-solid fa-pen-to-square"></i>
                        </button>
                        ${registeredOfficials.length > 1 ? `
                            <button type="button" onclick="removeOfficialNumber('${escapeHTML(o.phone)}')" class="p-1.5 text-slate-400 hover:text-rose-600" title="Hapus Official">
                                <i class="fa-solid fa-trash-can"></i>
                            </button>` : '<span class="text-[10px] text-slate-400 italic">Utama</span>'}
                    </div>
                </div>
            `).join('');
        }
        function editOfficialNumber(phone) {
            const target = registeredOfficials.find(o => normalizePhone(o.phone) === normalizePhone(phone));
            if (!target) return;
            editingOfficialPhone = target.phone;
            document.getElementById('newOfficialName').value = target.name || '';
            document.getElementById('newOfficialPhone').value = target.phone || '';
            document.getElementById('newOfficialPassword').value = target.password || 'cfa123';
            document.getElementById('saveOfficialBtn').textContent = 'Save';
            document.getElementById('cancelEditOfficialBtn').classList.remove('hidden');
        }
        function cancelEditOfficial() {
            editingOfficialPhone = null;
            document.getElementById('newOfficialName').value = '';
            document.getElementById('newOfficialPhone').value = '';
            document.getElementById('newOfficialPassword').value = '';
            document.getElementById('saveOfficialBtn').textContent = 'Save';
            document.getElementById('cancelEditOfficialBtn').classList.add('hidden');
        }
        async function saveOfficialNumber() {
            const name = document.getElementById('newOfficialName').value.trim() || 'Official CFA';
            const phone = normalizePhone(document.getElementById('newOfficialPhone').value);
            const password = document.getElementById('newOfficialPassword').value.trim() || 'cfa123';
            if (phone.length < 9) return showToast('Nomor HP minimal 9 digit.', 'error');

            // Jika sedang mode edit, hapus data lama terlebih dahulu lalu simpan data baru ke VPS
            if (editingOfficialPhone) {
                await fetch(`${API_BASE_URL}/officials/${encodeURIComponent(editingOfficialPhone)}`, { method: 'DELETE' });
            }

            const res = await fetch(`${API_BASE_URL}/officials`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ name, phone, password })
            });
            const data = await res.json();
            if (!res.ok) return showToast(data.error || 'Gagal menyimpan', 'error');
            registeredOfficials = data.officials;
            renderOfficialListInModal();
            cancelEditOfficial();
            showToast('Data Official & password disimpan ke Server VPS!', 'success');
        }
        async function addOfficialNumber() {
            const name = document.getElementById('newOfficialName').value.trim() || 'Official CFA';
            const phone = normalizePhone(document.getElementById('newOfficialPhone').value);
            if (phone.length < 9) return showToast('Nomor HP minimal 9 digit.', 'error');
            const res = await fetch(`${API_BASE_URL}/officials`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ name, phone })
            });
            const data = await res.json();
            if (!res.ok) return showToast(data.error || 'Gagal menambah', 'error');
            registeredOfficials = data.officials;
            renderOfficialListInModal();
            document.getElementById('newOfficialName').value = '';
            document.getElementById('newOfficialPhone').value = '';
            showToast('Official disimpan ke Server VPS!', 'success');
        }
        async function removeOfficialNumber(phone) {
            const res = await fetch(`${API_BASE_URL}/officials/${encodeURIComponent(phone)}`, { method: 'DELETE' });
            const data = await res.json();
            if (res.ok && data.officials) {
                registeredOfficials = data.officials;
                renderOfficialListInModal();
                showToast('Official dihapus dari Server VPS.', 'info');
            }
        }

        function downloadCSV() {
            if (!attendanceRecords.length) return showToast('Tidak ada data untuk diunduh.', 'error');
            const header = ['No', 'Waktu', 'Nomor HP', 'Nama Anggota', 'Tahun Lahir', 'Usia', 'Status'];
            const rows = attendanceRecords.map((r, i) => [
                i + 1, `"${r.timestamp}"`, `'${r.hp}`, `"${r.nama}"`, r.tahunLahir, r.usia, r.status
            ].join(','));
            const blob = new Blob([header.join(',') + '\n' + rows.join('\n')], { type: 'text/csv;charset=utf-8;' });
            const a = document.createElement('a');
            a.href = URL.createObjectURL(blob);
            a.download = `Rekap_Absensi_CFA_${new Date().toISOString().slice(0,10)}.csv`;
            a.click();
        }

        function downloadExcel() {
            if (!attendanceRecords.length) return showToast('Tidak ada data untuk diunduh.', 'error');
            const wsData = attendanceRecords.map((r, i) => ({
                No: i + 1,
                Waktu: r.timestamp,
                'Nomor HP': r.hp,
                'Nama Anggota': r.nama,
                'Tahun Lahir': r.tahunLahir,
                Usia: r.usia,
                Status: r.status
            }));
            const ws = XLSX.utils.json_to_sheet(wsData);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, 'Rekap CFA');
            XLSX.writeFile(wb, `Rekap_Absensi_CFA_${new Date().toISOString().slice(0,10)}.xlsx`);
        }
    </script>
</body>
</html>
