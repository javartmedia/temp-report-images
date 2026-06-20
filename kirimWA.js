// ============================================================
//   kirimWA.js — Kirim Laporan Performance ke WA Kepala Cabang
//   Fix: Error 515 (WA version outdated) + reconnect loop
//   Jalankan: node kirimWA.js
// ============================================================

const XLSX  = require('xlsx');
const path  = require('path');
const fs    = require('fs');
const { createCanvas } = require('@napi-rs/canvas');

// ─────────────────────────────────────────────────────────────
//  ⚙️  KONFIGURASI
// ─────────────────────────────────────────────────────────────
const FILE_EXCEL  = path.join(__dirname, '5__Monitoring_AC_-_Car_Care_2026-5__1_.xlsx');
const SHEET_AC    = 'AC';
const SHEET_CC    = 'Car Care';
const AUTH_FOLDER = path.join(__dirname, 'auth_info_baileys');
const TEMP_FOLDER = path.join(__dirname, 'temp_report_images');
const KONEKSI_TIMEOUT_MS = 180_000; // 3 menit timeout global koneksi WA

// ─────────────────────────────────────────────────────────────
//  📱 NOMOR WA KEPALA CABANG
// ─────────────────────────────────────────────────────────────
const WA_KEPALA_CABANG = {
    'Pecenongan':     { nama: 'KC Pecenongan',     wa: '6287882518654' },
    'Tangerang':      { nama: 'KC Tangerang',      wa: '6289534704850' },
    'Kebayoran Lama': { nama: 'KC Kebayoran Lama', wa: '' },
    'Ciputat':        { nama: 'KC Ciputat',        wa: '' },
    'Latumenten':     { nama: 'KC Latumenten',     wa: '' },
    'Balaraja':       { nama: 'KC Balaraja',       wa: '' },
    'Jatinegara':     { nama: 'KC Jatinegara',     wa: '' },
    'Jatiwaringin':   { nama: 'KC Jatiwaringin',   wa: '' },
    'Raden Inten':    { nama: 'KC Raden Inten',    wa: '' },
    'Bekasi':         { nama: 'KC Bekasi',         wa: '' },
    'Lebak':          { nama: 'KC Lebak',          wa: '' },
    'Kiara Condong':  { nama: 'KC Kiara Condong',  wa: '' },
    'Dewi Sartika':   { nama: 'KC Dewi Sartika',   wa: '' },
    'Pasar Minggu':   { nama: 'KC Pasar Minggu',   wa: '' },
    'Mampang':        { nama: 'KC Mampang',        wa: '' },
    'Bintaro':        { nama: 'KC Bintaro',        wa: '' },
    'Cinere':         { nama: 'KC Cinere',         wa: '' },
    'Cipondoh':       { nama: 'KC Cipondoh',       wa: '' },
    'Cilegon':        { nama: 'KC Cilegon',        wa: '' },
    'Cimindi':        { nama: 'KC Cimindi',        wa: '' },
    'Gatot Subroto':  { nama: 'KC Gatot Subroto',  wa: '' },
    'Serang':         { nama: 'KC Serang',         wa: '' },
    'Bandar Jaya':    { nama: 'KC Bandar Jaya',    wa: '' },
};

// ─────────────────────────────────────────────────────────────
//  🛠️  HELPER
// ─────────────────────────────────────────────────────────────
const idr   = n => 'Rp ' + Math.round(n || 0).toLocaleString('id-ID');
const sleep = ms => new Promise(r => setTimeout(r, ms));

function normText(v) {
    return String(v || '')
        .normalize('NFKC')
        .replace(/\u00A0/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();
}

function normBranchName(v) {
    return normText(v)
        .replace(/\b(cabang|branch)\b/g, '')
        .replace(/[^\p{L}\p{N}\s]/gu, '')
        .replace(/\s+/g, ' ')
        .trim();
}

function normalizePhone(wa) {
    if (wa === null || wa === undefined) return '';
    let s = String(wa).replace(/[^\d+]/g, '').trim();
    if (!s) return '';
    if (s.startsWith('+')) s = s.slice(1);
    if (s.startsWith('00')) s = s.slice(2);
    if (s.startsWith('0')) s = '62' + s.slice(1);
    if (!s.startsWith('62') && s.length >= 9) s = '62' + s;
    return s.replace(/[^\d]/g, '');
}

const WA_BY_BRANCH_NORM = Object.entries(WA_KEPALA_CABANG).reduce((acc, [branch, info]) => {
    const key = normBranchName(branch);
    acc[key] = { ...info, wa: normalizePhone(info?.wa) };
    return acc;
}, {});

function ensureTempFolder() {
    if (!fs.existsSync(TEMP_FOLDER)) fs.mkdirSync(TEMP_FOLDER, { recursive: true });
}

function hapusSesi() {
    if (fs.existsSync(AUTH_FOLDER)) {
        try {
            fs.rmSync(AUTH_FOLDER, { recursive: true, force: true });
            console.log('  🗑️  Sesi lama dihapus.');
        } catch (e) {
            console.log(`  ⚠️  Gagal hapus sesi otomatis: ${e.message}`);
        }
    }
}

function cleanupTempImages() {
    if (!fs.existsSync(TEMP_FOLDER)) return;
    try {
        const files = fs.readdirSync(TEMP_FOLDER).filter(f => f.endsWith('.png'));
        for (const f of files) {
            fs.unlinkSync(path.join(TEMP_FOLDER, f));
        }
        if (files.length > 0) {
            console.log(`  🧹 ${files.length} gambar lama dihapus dari temp_report_images/`);
        }
    } catch (e) {
        console.log(`  ⚠️  Gagal bersihkan gambar lama: ${e.message}`);
    }
}

// ─────────────────────────────────────────────────────────────
//  📊  BACA DATA EXCEL
// ─────────────────────────────────────────────────────────────
function bacaDataExcel() {
    console.log('\n  📂 Membaca file Excel...');
    if (!fs.existsSync(FILE_EXCEL))
        throw new Error(`File tidak ditemukan: ${FILE_EXCEL}`);

    const wb    = XLSX.readFile(FILE_EXCEL);
    const rawAC = XLSX.utils.sheet_to_json(wb.Sheets[SHEET_AC], { header: 1, defval: null });
    const rawCC = XLSX.utils.sheet_to_json(wb.Sheets[SHEET_CC], { header: 1, defval: null });

    const mapAC = {};
    for (let i = 0; i < rawAC.length; i++) {
        const row = rawAC[i];
        if (!row) continue;

        const branchRaw = row[1];
        if (!branchRaw) continue;
        const branch = String(branchRaw).trim();
        if (!branch) continue;

        const branchLc = branch.toLowerCase();
        if (
            branchLc.includes('branch') ||
            branchLc.includes('cabang') ||
            branchLc.includes('performance') ||
            branchLc === 'total'
        ) continue;

        const branchNorm = normBranchName(branch);

        // Struktur terbaru:
        // B: Nama Cabang, C: Nomor WA, D: Branch, E: Vendor, F: Unit, G: Target, H: Ach, I: %
        const nomorExcel = normalizePhone(row[2]);
        const vendor     = String(row[4] || row[2] || 'N/A').trim();
        const unit       = Number(row[5]) || 0;
        const target     = Number(row[6]) || 0;
        const ach        = Number(row[7]) || 0;

        let pct = 0;
        if (typeof row[8] === 'number') pct = row[8] < 2 ? Math.round(row[8] * 100) : Math.round(row[8]);
        else if (target > 0 && ach >= 0) pct = Math.round((ach / target) * 100);

        // Skip header/noise, tapi tetap toleran
        if (target <= 0 && ach <= 0 && !nomorExcel) continue;

        const waFromMap = normalizePhone(WA_BY_BRANCH_NORM[branchNorm]?.wa);
        const waFinal = nomorExcel || waFromMap;

        mapAC[branch] = {
            branchNorm,
            vendor,
            unit,
            target: Math.round(target),
            ach,
            pct,
            wa: waFinal
        };
    }

    const mapCC = {};
    for (let i = 0; i < rawCC.length; i++) {
        const row = rawCC[i];
        if (!row) continue;
        const b = row[1];
        if (!b || typeof b !== 'string') continue;
        const branch = b.trim();
        const branchNorm = normBranchName(branch);
        if (!branch || branch.toLowerCase() === 'total') continue;
        if (branch.toLowerCase().includes('branch') || branch.toLowerCase().includes('cabang')) continue;
        mapCC[branch] = {
            branchNorm,
            vendor: String(row[2] || 'N/A').trim(),
            unit: row[3] || 0,
            revenue: row[4] || 0
        };
    }

    const mapCCNorm = Object.entries(mapCC).reduce((acc, [branch, cc]) => {
        const key = cc.branchNorm || normBranchName(branch);
        acc[key] = cc;
        return acc;
    }, {});

    const hasil = Object.entries(mapAC).map(([branch, ac]) => {
        const key = ac.branchNorm || normBranchName(branch);
        const waMap = WA_BY_BRANCH_NORM[key] || null;
        const waFinal = normalizePhone(ac.wa || waMap?.wa);
        return {
            branch,
            ac,
            cc: mapCCNorm[key] || { vendor: 'N/A', unit: 0, revenue: 0 },
            waInfo: {
                nama: waMap?.nama || `KC ${branch}`,
                wa: waFinal
            }
        };
    });

    hasil.sort((a, b) => b.ac.pct - a.ac.pct);
    console.log(`  ✅ ${hasil.length} cabang AC | ${Object.keys(mapCC).length} cabang Car Care`);
    return hasil;
}

// ─────────────────────────────────────────────────────────────
//  📝  BUAT PESAN WA
// ─────────────────────────────────────────────────────────────
async function buatGambarReportCabang(data) {
    ensureTempFolder();

    const { branch, ac, cc } = data;
    const nomorWA = data.waInfo?.wa || '-';
    const safeName = String(branch).replace(/[^\w\d]+/g, '_');

    const columnsDetail = [
        { label: 'Nama Cabang', value: branch, width: 270, align: 'left', headerBg: '#1F4E78', headerColor: '#FFFFFF' },
        { label: 'Nomor WA', value: nomorWA, width: 230, align: 'left', headerBg: '#1F4E78', headerColor: '#FFFFFF' },
        { label: 'Branch', value: branch, width: 220, align: 'left', headerBg: '#1F4E78', headerColor: '#FFFFFF' },
        { label: 'Vendor', value: String(ac.vendor || '-'), width: 170, align: 'left', headerBg: '#1F4E78', headerColor: '#FFFFFF' },
        { label: 'Unit', value: String(ac.unit || 0), width: 120, align: 'center', headerBg: '#FFF200', headerColor: '#000000' },
        { label: 'Target Revenue', value: Math.round(ac.target || 0).toLocaleString('id-ID'), width: 220, align: 'right', headerBg: '#FFF200', headerColor: '#000000' },
        { label: 'Achievement', value: Math.round(ac.ach || 0).toLocaleString('id-ID'), width: 200, align: 'right', headerBg: '#FFF200', headerColor: '#000000' },
        { label: '%', value: `${ac.pct || 0}%`, width: 90, align: 'center', headerBg: '#FFF200', headerColor: '#000000' },
    ];

    const columnsRingkas = [
        { label: 'Branch', value: branch, width: 320, align: 'left', headerBg: '#1F4E78', headerColor: '#FFFFFF' },
        { label: 'Vendor', value: String(cc?.vendor || '-'), width: 180, align: 'center', headerBg: '#1F4E78', headerColor: '#FFFFFF' },
        { label: 'Unit', value: String(cc?.unit || 0), width: 120, align: 'center', headerBg: '#FFF200', headerColor: '#000000' },
        { label: 'Revenue', value: Math.round(cc?.revenue || 0).toLocaleString('id-ID'), width: 180, align: 'right', headerBg: '#FFF200', headerColor: '#000000' },
    ];

    const margin = 16;
    const titleH = 48;
    const sectionGap = 20;
    const headerH = 58;
    const rowH = 62;

    const widthDetail = columnsDetail.reduce((s, c) => s + c.width, 0);
    const widthRingkas = columnsRingkas.reduce((s, c) => s + c.width, 0);
    const contentWidth = Math.max(widthDetail, widthRingkas);
    const width = contentWidth + margin * 2;

    const sectionHeight = titleH + headerH + rowH;
    const height = margin * 2 + sectionHeight + sectionGap + sectionHeight;

    const canvas = createCanvas(width, height);
    const ctx = canvas.getContext('2d');

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, width, height);

    const drawSection = (startY, title, columns) => {
        ctx.fillStyle = '#0B3D91';
        ctx.font = 'bold 30px Arial';
        ctx.textAlign = 'left';
        ctx.textBaseline = 'middle';
        ctx.fillText(title, margin, startY + titleH / 2);

        let x = margin;
        const tableY = startY + titleH;

        for (const col of columns) {
            ctx.fillStyle = col.headerBg;
            ctx.fillRect(x, tableY, col.width, headerH);
            ctx.strokeStyle = '#000000';
            ctx.lineWidth = 1;
            ctx.strokeRect(x, tableY, col.width, headerH);

            ctx.fillStyle = col.headerColor;
            ctx.font = 'bold 24px Arial';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText(col.label, x + col.width / 2, tableY + headerH / 2);
            x += col.width;
        }

        x = margin;
        for (const col of columns) {
            ctx.fillStyle = '#FFFFFF';
            ctx.fillRect(x, tableY + headerH, col.width, rowH);
            ctx.strokeStyle = '#000000';
            ctx.lineWidth = 1;
            ctx.strokeRect(x, tableY + headerH, col.width, rowH);

            ctx.fillStyle = col.label === '%' ? '#C00000' : '#000000';
            ctx.font = '26px Arial';
            ctx.textBaseline = 'middle';
            const valueText = String(col.value ?? '-');

            if (col.align === 'right') {
                ctx.textAlign = 'right';
                ctx.fillText(valueText, x + col.width - 10, tableY + headerH + rowH / 2);
            } else if (col.align === 'center') {
                ctx.textAlign = 'center';
                ctx.fillText(valueText, x + col.width / 2, tableY + headerH + rowH / 2);
            } else {
                ctx.textAlign = 'left';
                ctx.fillText(valueText, x + 10, tableY + headerH + rowH / 2);
            }

            x += col.width;
        }
    };

    const y1 = margin;
    const y2 = margin + sectionHeight + sectionGap;

    drawSection(y1, 'PERFORMA AC', columnsDetail);
    drawSection(y2, 'PERFORMA CAR CARE', columnsRingkas);

    const outputPath = path.join(TEMP_FOLDER, `report_gabungan_${safeName}.png`);
    const pngBuffer = await canvas.encode('png');
    fs.writeFileSync(outputPath, pngBuffer);

    return { fileGabungan: outputPath };
}

function buatPesan(data, rank, total, tanggal) {
    const { branch, ac, cc, waInfo } = data;
    const gap    = ac.target - ac.ach;
    const namaKC = waInfo?.nama || `KC ${branch}`;

    let statusEmoji, statusTeks, motivasi;
    if (ac.pct >= 100) {
        statusEmoji = '🏆'; statusTeks = 'OVER TARGET!';
        motivasi = `🎉 *Luar biasa!* Cabang ${branch} berhasil melampaui target! Pertahankan momentum ini!`;
    } else if (ac.pct >= 90) {
        statusEmoji = '✅'; statusTeks = 'Mendekati Target';
        motivasi = `💪 Hampir sampai! Sisa gap hanya *${idr(gap)}*. Satu dorongan lagi!`;
    } else if (ac.pct >= 80) {
        statusEmoji = '🔵'; statusTeks = 'Perlu Ditingkatkan';
        motivasi = `📌 Gap *${idr(gap)}* masih bisa dikejar. Fokuskan pada pipeline potensial!`;
    } else if (ac.pct >= 70) {
        statusEmoji = '⚠️'; statusTeks = 'Perhatian Khusus';
        motivasi = `⚡ *Perhatian!* Gap *${idr(gap)}* perlu segera diatasi. Eskalasi bila perlu!`;
    } else {
        statusEmoji = '🚨'; statusTeks = 'ALERT MERAH!';
        motivasi = `🚨 *ALERT!* Pencapaian ${ac.pct}%, gap *${idr(gap)}*. Kirim rencana recovery ke atasan hari ini!`;
    }

    return `━━━━━━━━━━━━━━━━━━━━━━━━
📊 *DAILY PERFORMANCE REPORT*
📅 ${tanggal}
🏢 Cabang *${branch.toUpperCase()}*
━━━━━━━━━━━━━━━━━━━━━━━━

Yth. ${namaKC},

*🔵 PERFORMA AC*
• Vendor      : ${ac.vendor}
• Rank        : ${rank} dari ${total} Cabang
• Unit        : ${ac.unit} unit
• Target      : ${idr(ac.target)}
• Achievement : ${idr(ac.ach)}
• Gap         : ${gap > 0 ? '-' : '+'}${idr(Math.abs(gap))}
• Pencapaian  : *${ac.pct}%* ${statusEmoji} ${statusTeks}

*🔧 PERFORMA CAR CARE*
• Vendor      : ${cc.vendor}
• Unit        : ${cc.unit} unit
• Revenue     : ${idr(cc.revenue)}

─────────────────────────
${motivasi}
─────────────────────────
_Dashboard SMM Otomatis_
_${new Date().toLocaleString('id-ID')}_
━━━━━━━━━━━━━━━━━━━━━━━━`;
}

// ─────────────────────────────────────────────────────────────
//  📤  KIRIM WA VIA BAILEYS
// ─────────────────────────────────────────────────────────────
async function kirimSemuaWA(klasemen, tanggal) {
    let makeWASocket, useMultiFileAuthState, DisconnectReason, fetchLatestBaileysVersion;
    try {
        const baileys         = require('@whiskeysockets/baileys');
        makeWASocket          = baileys.makeWASocket || baileys.default;
        useMultiFileAuthState = baileys.useMultiFileAuthState;
        DisconnectReason      = baileys.DisconnectReason;
        fetchLatestBaileysVersion = baileys.fetchLatestBaileysVersion;
    } catch (e) {
        throw new Error('Baileys belum terinstall! Jalankan: npm install @whiskeysockets/baileys @hapi/boom pino qrcode-terminal');
    }

    let qrcode;
    try { qrcode = require('qrcode-terminal'); } catch(e) { qrcode = null; }

    if (!fs.existsSync(AUTH_FOLDER)) fs.mkdirSync(AUTH_FOLDER, { recursive: true });

    console.log('\n  🔄 Mengambil versi WhatsApp terbaru...');
    let version = [2, 2413, 51];
    try {
        const result = await fetchLatestBaileysVersion();
        version = result.version;
        console.log(`  ✅ Versi WA: ${version.join('.')}`);
    } catch (e) {
        console.log(`  ⚠️  Tidak bisa fetch versi terbaru, pakai default stabil: ${version.join('.')}`);
    }

    const { state, saveCreds } = await useMultiFileAuthState(AUTH_FOLDER);

    console.log('\n=========================================================================');
    console.log('  📱 MENGHUBUNGKAN KE WHATSAPP...');
    console.log('=========================================================================\n');

    return new Promise((resolve, reject) => {
        const { Browsers } = require('@whiskeysockets/baileys');

        const sock = makeWASocket({
            version,
            auth: state,
            printQRInTerminal: false,
            logger: require('pino')({ level: 'silent' }),
            browser: Browsers.ubuntu('Chrome'),
            connectTimeoutMs: 120000,
            defaultQueryTimeoutMs: 60000,
            keepAliveIntervalMs: 15000,
            retryRequestDelayMs: 2000,
            markOnlineOnConnect: false,
            syncFullHistory: false,
            fireInitQueries: false,
            generateHighQualityLinkPreview: false,
            emitOwnEvents: false,
        });

        sock.ev.on('creds.update', saveCreds);

        let sudahKirim  = false;
        let reconnectCount = 0;
        let qrCount = 0;

        const globalTimer = setTimeout(() => {
            if (!sudahKirim) {
                reject(new Error(`Timeout koneksi WhatsApp (${KONEKSI_TIMEOUT_MS / 1000} detik). Cek jaringan dan coba lagi.`));
            }
        }, KONEKSI_TIMEOUT_MS);

        sock.ev.on('connection.update', async ({ connection, lastDisconnect, qr }) => {

            if (qr) {
                qrCount++;
                const sisaPercobaan = 10 - qrCount;
                console.log('┌' + '─'.repeat(58) + '┐');
                console.log('│       SCAN QR CODE INI DENGAN WHATSAPP KAMU          │');
                console.log('│  WA → Titik 3 → Perangkat Tertaut → Tautkan → Scan  │');
                console.log('└' + '─'.repeat(58) + '┘\n');
                if (qrcode) {
                    qrcode.generate(qr, { small: true });
                }
                console.log(`\n  ⏳ Scan dalam ~20 detik sebelum QR refresh (${qrCount}/10, sisa ${sisaPercobaan} percobaan)`);
                console.log('  ℹ️  Tips jika QR terus timeout:');
                console.log('     - Tutup WhatsApp Web/Desktop lain yang sedang aktif');
                console.log('     - Pastikan internet stabil');
                console.log('     - WA HP > Pengaturan > Perangkat Tertaut > Tautkan perangkat');
                console.log('     - HP tidak mode hemat baterai\n');

                if (qrCount >= 10) {
                    clearTimeout(globalTimer);
                    reject(new Error('QR timeout berulang (10x). Tutup WA Web lain, lalu jalankan ulang.'));
                }
            }

            if (connection === 'open' && !sudahKirim) {
                sudahKirim = true;
                clearTimeout(globalTimer);
                console.log('  ✅ WhatsApp TERHUBUNG!\n');

                const cabangAktif = klasemen.filter(d => normalizePhone(d.waInfo?.wa).length >= 10);
                const cabangSkip  = klasemen.filter(d => normalizePhone(d.waInfo?.wa).length < 10);

                console.log(`  Kirim ke ${cabangAktif.length} cabang, skip ${cabangSkip.length} cabang (nomor kosong)\n`);

                let berhasil = 0, gagal = 0;

                for (const [idx, data] of klasemen.entries()) {
                    const rank = idx + 1;

                    const nomorWA = normalizePhone(data.waInfo?.wa);
                    if (!nomorWA || nomorWA.length < 10) {
                        console.log(`  ⚠️  [${String(rank).padStart(2)}] ${data.branch.padEnd(18)} → nomor belum diisi/invalid, skip`);
                        continue;
                    }

                    const pesan = buatPesan(data, rank, klasemen.length, tanggal);
                    const jid   = `${nomorWA}@s.whatsapp.net`;

                    try {
                        const reports = await buatGambarReportCabang(data);

                        await sock.sendMessage(jid, { text: pesan });
                        await sleep(1000);

                        await sock.sendMessage(jid, {
                            image: fs.readFileSync(reports.fileGabungan),
                            caption: '📌 Lampiran gabungan: Performa AC + Performa Car Care'
                        });

                        console.log(`  ✅ [${String(rank).padStart(2)}] ${data.branch.padEnd(18)} → ${nomorWA} (${data.ac.pct}%) + teks + 1 PNG gabungan`);
                        berhasil++;
                        await sleep(2500);
                    } catch (err) {
                        console.error(`  ❌ [${String(rank).padStart(2)}] ${data.branch.padEnd(18)} → GAGAL: ${err.message}`);
                        gagal++;
                        await sleep(1000);
                    }
                }

                console.log('\n=========================================================================');
                console.log(`  🎉 SELESAI: ✅ ${berhasil} terkirim | ❌ ${gagal} gagal | ⚠️ ${cabangSkip.length} skip`);
                console.log('=========================================================================\n');

                resolve({ berhasil, gagal, skip: cabangSkip.length });
            }

            if (connection === 'close') {
                const statusCode = lastDisconnect?.error?.output?.statusCode;
                const errMsg     = lastDisconnect?.error?.message || '';

                console.log(`\n  ⚠️  Koneksi terputus — code: ${statusCode} | ${errMsg}`);

                if (statusCode === 401 || statusCode === 403 || statusCode === 440 || errMsg.includes('logged out')) {
                    clearTimeout(globalTimer);
                    console.log('  🗑️  Sesi expired, menghapus sesi lama...');
                    hapusSesi();
                    reject(new Error('Sesi WhatsApp expired/Logout. Hapus auth_info_baileys lalu scan ulang.'));
                    return;
                }

                if (sudahKirim) {
                    clearTimeout(globalTimer);
                    resolve({ berhasil: 0, gagal: 0, skip: 0, catatan: 'Koneksi putus setelah selesai kirim' });
                    return;
                }

                if (statusCode === 408) {
                    reconnectCount++;
                    if (reconnectCount >= 10) {
                        clearTimeout(globalTimer);
                        reject(new Error('QR timeout berulang (10x). Tutup WA Web lain, lalu jalankan ulang.'));
                        return;
                    }
                    const qrBackoffMs = 1000;
                    console.log(`  🔄 QR timeout, generate ulang... (${reconnectCount}/10)`);
                    await sleep(qrBackoffMs);
                    return;
                }

                reconnectCount++;
                if (reconnectCount >= 5) {
                    clearTimeout(globalTimer);
                    reject(new Error('Gagal konek setelah 5x percobaan. Hapus sesi lama dan coba lagi.'));
                    return;
                }

                const backoffMs = Math.min(10000, reconnectCount * 2000);
                console.log(`  🔄 Mencoba reconnect... (${reconnectCount}/5), tunggu ${backoffMs}ms`);
                await sleep(backoffMs);
            }
        });
    });
}

// ─────────────────────────────────────────────────────────────
//  🚀  MAIN
// ─────────────────────────────────────────────────────────────
async function main() {
    console.log('\n=========================================================================');
    console.log('  📱 KIRIM LAPORAN PERFORMANCE KE WA KEPALA CABANG');
    console.log('=========================================================================');

    cleanupTempImages();

    const tanggal  = new Date().toLocaleDateString('id-ID',
        { weekday: 'long', day: '2-digit', month: 'long', year: 'numeric' });
    const klasemen = bacaDataExcel();

    const totalAch  = klasemen.reduce((s, d) => s + d.ac.ach, 0);
    const totalTgt  = klasemen.reduce((s, d) => s + d.ac.target, 0);
    const totalPct  = Math.round((totalAch / totalTgt) * 100);
    const siapKirim = klasemen.filter(d => normalizePhone(d.waInfo?.wa).length >= 10).length;

    console.log(`\n  📊 Total AC  : ${idr(totalAch)} / ${idr(totalTgt)} (${totalPct}%)`);
    console.log(`  📅 Tanggal   : ${tanggal}`);
    console.log(`  📤 Siap kirim: ${siapKirim} cabang | Skip: ${klasemen.length - siapKirim} cabang\n`);

    try {
        const hasil = await kirimSemuaWA(klasemen, tanggal);
        console.log(`  ✅ Proses selesai: ${hasil.berhasil} terkirim, ${hasil.gagal} gagal, ${hasil.skip} skip`);
        process.exit(0);
    } catch (err) {
        console.error(`\n  ❌ ${err.message}`);
        process.exit(1);
    }
}

main().catch(err => {
    console.error('\n❌ ERROR:', err.message);
    process.exit(1);
});