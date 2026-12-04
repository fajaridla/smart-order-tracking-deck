/* =====================================================================
   Smart Order Tracking — Project Recovery Plan  ·  editable PPTX
   Native text boxes, tables, shapes and a line chart; speaker notes.
   Run:  node build.js  (needs pptxgenjs; see README)
   ===================================================================== */
const path = require('path');
const pptxgen = require(process.env.PPTXGEN || 'pptxgenjs');
const SKILL = process.env.PPTX_SKILL;
const OUT = path.join(__dirname, '..', 'smart-order-tracking-deck.pptx');
const A = (f) => path.join(__dirname, 'assets', f);
const CV_URL = 'https://fajaridla.github.io/smart-order-tracking-deck/cv.html';

/* ---------- Palette (same as the HTML deck) ---------- */
const INK = '0F1C2E', INK2 = '33414F', MUTED = '6B7686', LINE = 'E2DFD7', PAPER = 'F6F5F1', WHITE = 'FFFFFF';
const NAVY = '13365E', NAVY2 = '1F5390', NAVYS = 'E7EEF6', GREEN = '1E8556', GREENS = 'E1F2E8', GREEND = '155C3C';
const RED = 'B5483B', REDS = 'F7E1DD', AMB = '8E6406', AMBS = 'F8EDCC', MINT = '7FD3A8', ICE = '9FC3EA', DARK = '0C1F36';
const FONT = 'Calibri';

const THEME = {
    name: 'Smart Order Tracking',
    headFontFace: FONT, bodyFontFace: FONT,
    colors: { dk1: INK, lt1: WHITE, dk2: NAVY, lt2: PAPER, accent1: NAVY, accent2: GREEN, accent3: NAVY2, accent4: RED, accent5: AMB, accent6: MINT, hlink: NAVY2, folHlink: NAVY2 },
};

const pres = new pptxgen();
pres.layout = 'LAYOUT_WIDE'; // 13.333 x 7.5 in
pres.title = 'Smart Order Tracking — Project Recovery Plan';
pres.author = 'M Nurfajar Ridla';
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
const S = pres.shapes;

/* ---------- Layouts ---------- */
const X0 = 0.667, W = 12.0;
pres.defineSlideMaster({
    title: 'Content', background: { color: PAPER },
    objects: [
        { image: { path: A('dots_light.png'), x: 8.33, y: 0, w: 5.0, h: 3.19 } },
        { placeholder: { options: { name: 'title', type: 'title', x: X0, y: 0.78, w: W, h: 0.95, fontFace: FONT, fontSize: 26, bold: true, color: INK, valign: 'top', align: 'left', margin: 0 }, text: '' } },
        { text: { text: 'Smart Order Tracking — Project Recovery Plan', options: { x: X0, y: 7.0, w: 6, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTED, margin: 0 } } },
    ],
    slideNumber: { x: 12.17, y: 7.0, w: 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: NAVY, bold: true, align: 'right', margin: 0 },
});
pres.defineSlideMaster({
    title: 'Title Dark', background: { path: A('bg_title.png') },
    objects: [
        { placeholder: { options: { name: 'title', type: 'title', x: 0.83, y: 1.3, w: 8.8, h: 1.9, fontFace: FONT, fontSize: 54, bold: true, color: WHITE, valign: 'top', align: 'left', margin: 0 }, text: '' } },
        { placeholder: { options: { name: 'sub', type: 'body', x: 0.83, y: 3.45, w: 7.2, h: 0.9, fontFace: FONT, fontSize: 20, color: 'D5DDE6', valign: 'top', align: 'left', margin: 0 }, text: '' } },
    ],
});

/* ---------- Helpers ---------- */
const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, fontFace: FONT, fontSize: 13, color: INK2, valign: 'top' }, o));
const box = (s, x, y, w, h, o = {}) => s.addShape(o.round === false ? S.RECTANGLE : S.ROUNDED_RECTANGLE, Object.assign({ x, y, w, h, rectRadius: 0.1, fill: { color: o.fill || WHITE }, line: o.line === null ? { type: 'none' } : { color: o.line || LINE, width: o.lineW || 0.75, dashType: o.dash || 'solid' } }, o.extra || {}));
const kick = (s, num, label, opt = {}) => {
    const badgeW = opt.badgeW || 0.42;
    box(s, X0, 0.36, badgeW, 0.28, { fill: opt.badgeFill || NAVY, line: null, extra: { rectRadius: 0.05 } });
    T(s, num, { x: X0, y: 0.36, w: badgeW, h: 0.28, fontSize: 11, bold: true, color: opt.badgeColor || WHITE, align: 'center', valign: 'middle', charSpacing: 1 });
    T(s, label.toUpperCase(), { x: X0 + badgeW + 0.14, y: 0.36, w: 8, h: 0.28, fontSize: 11, bold: true, color: NAVY2, valign: 'middle', charSpacing: 3 });
};
const title = (s, t) => s.addText(t, { placeholder: 'title' });
const back = (s) => T(s, [{ text: '← Peta usulan', options: { hyperlink: { slide: 5, tooltip: 'Kembali ke slide 5' }, color: NAVY } }], { x: 11.17, y: 0.33, w: 1.5, h: 0.32, fontSize: 11, bold: true, align: 'right', valign: 'middle' });
const label = (s, t, x, y, w = 4, color = MUTED) => T(s, t.toUpperCase(), { x, y, w, h: 0.25, fontSize: 10, bold: true, color, charSpacing: 3 });
const bullets = (items, o = {}) => items.map((t, i) => ({ text: t, options: Object.assign({ bullet: { indent: 12 }, breakLine: i < items.length - 1, paraSpaceAfter: o.gap ?? 5 }, o.run || {}) }));
const pill = (s, text, x, y, w, fill, color, o = {}) => { box(s, x, y, w, o.h || 0.3, { fill, line: o.line || null, extra: { rectRadius: (o.h || 0.3) / 2 } }); T(s, text, { x, y, w, h: o.h || 0.3, fontSize: o.fs || 11.5, bold: o.bold !== false, color, align: 'center', valign: 'middle' }); };
const NO_BORDER = { type: 'none' };
const cellB = (bottom = LINE, pt = 0.75) => [NO_BORDER, NO_BORDER, { type: 'solid', pt, color: bottom }, NO_BORDER];
const head = (t, o = {}) => ({ text: t.toUpperCase(), options: Object.assign({ bold: true, fontSize: 9.5, color: MUTED, charSpacing: 0.5, border: cellB(INK, 1.5), valign: 'bottom' }, o) });
const cell = (t, o = {}) => ({ text: t, options: Object.assign({ border: cellB() }, o) });
const table = (s, rows, o) => s.addTable(rows, Object.assign({ fontFace: FONT, fontSize: 12, color: INK2, valign: 'middle', margin: [0.05, 0.08, 0.05, 0.08], autoPage: false }, o));
const notes = (s, min, text) => s.addNotes(`${min ? `Alokasi waktu: ${min} menit.\n\n` : ''}${text || ''}`.trim());
const slide = (section, layout = 'Content') => pres.addSlide({ masterName: layout, sectionTitle: section });

/* =====================================================================
   SLIDE 1 — TITLE
   ===================================================================== */
pres.addSection({ title: 'Pembuka' });
{
    const s = slide('Pembuka', 'Title Dark');
    s.addShape(S.LINE, { x: 0.83, y: 0.98, w: 0.3, h: 0, line: { color: GREEN, width: 1.5 } });
    T(s, 'SHOPEZ  ·  PROJECT RECOVERY PLAN', { x: 1.25, y: 0.85, w: 6, h: 0.28, fontSize: 12, bold: true, color: '8FB6E0', charSpacing: 4, valign: 'middle' });
    s.addText([{ text: 'Smart Order Tracking', options: { breakLine: true } }, { text: '— Project Recovery Plan', options: { color: MINT, fontSize: 44 } }], { placeholder: 'title' });
    s.addText('Mengambil kendali, merapikan rencana, dan memastikan launch sesuai campaign', { placeholder: 'sub' });
    s.addImage({ path: A('photo_round.png'), x: 0.83, y: 5.5, w: 0.8, h: 0.8, altText: 'Foto Ridla' });
    T(s, 'Ridla', { x: 1.83, y: 5.55, w: 5, h: 0.4, fontSize: 20, bold: true, color: WHITE });
    T(s, 'Take Home Test Project Manager 2026 · ShopEZ', { x: 1.83, y: 5.95, w: 6, h: 0.32, fontSize: 14, color: 'B9C6D4' });
    s.addImage({ path: A('route.png'), x: 7.29, y: 4.17, w: 5.28, h: 2.08, altText: 'Rute: ambil kendali, re-plan, jalankan, launch' });
    const rl = { fontSize: 12, bold: true, color: 'D5DDE6' };
    T(s, 'Ambil kendali', Object.assign({ x: 7.15, y: 6.05, w: 1.4, h: 0.25 }, rl));
    T(s, 'Re-plan', Object.assign({ x: 9.2, y: 4.82, w: 1.0, h: 0.25 }, rl));
    T(s, 'Jalankan', Object.assign({ x: 11.5, y: 5.1, w: 1.0, h: 0.25 }, rl));
    T(s, 'Launch · campaign', Object.assign({ x: 10.9, y: 3.85, w: 1.7, h: 0.25, align: 'right' }, rl, { color: MINT }));
    notes(s, 0.5, 'Buka dengan satu kalimat: "Saya akan menunjukkan kondisi project, akar masalahnya, rekomendasi saya, dan rencana 30 hari pertama."');
}

/* =====================================================================
   SLIDE 2 — SITUASI
   ===================================================================== */
pres.addSection({ title: 'Situasi & rekomendasi' });
{
    const s = slide('Situasi & rekomendasi');
    kick(s, '02', 'Situasi & pain points');
    title(s, 'Setelah 4 minggu, project berjalan tanpa arah yang disepakati');
    const facts = [['±4', 'minggu berjalan'], ['±20%', 'progress'], ['±3', 'bulan ke campaign']];
    facts.forEach(([n, l], i) => {
        const x = X0 + i * 4.067;
        box(s, x, 1.62, 3.87, 1.0);
        T(s, n, { x: x + 0.3, y: 1.62, w: 1.6, h: 1.0, fontSize: 40, bold: true, color: NAVY, valign: 'middle' });
        T(s, l, { x: x + 1.95, y: 1.62, w: 1.8, h: 1.0, fontSize: 16, bold: true, color: INK2, valign: 'middle' });
        if (i === 1) { s.addShape(S.RECTANGLE, { x: x + 0.1, y: 2.5, w: 3.67, h: 0.06, fill: { color: NAVYS }, line: { type: 'none' } }); s.addShape(S.RECTANGLE, { x: x + 0.1, y: 2.5, w: 0.73, h: 0.06, fill: { color: AMB }, line: { type: 'none' } }); }
    });
    const pains = [
        ['Engineering', ['Requirement belum jelas & sering berubah', 'Dependency API logistic partner belum stabil', 'Beberapa task sudah delay']],
        ['QA', ['Tidak dilibatkan sejak awal', 'Waktu testing berisiko sangat mepet']],
        ['Business', ['Ingin launch sesuai campaign', 'Terus menambah request baru', 'Prioritas belum disepakati']],
        ['Stakeholder', ['CEO aware & ekspektasi tinggi', 'Marketing menyiapkan campaign dengan asumsi launch tepat waktu']],
    ];
    pains.forEach(([h, items], i) => {
        const x = X0 + i * 3.05, w = 2.85;
        box(s, x, 2.82, w, 2.45);
        s.addShape(S.OVAL, { x: x + 0.22, y: 3.0, w: 0.3, h: 0.3, fill: { color: NAVYS }, line: { type: 'none' } });
        T(s, String(i + 1), { x: x + 0.22, y: 3.0, w: 0.3, h: 0.3, fontSize: 11, bold: true, color: NAVY, align: 'center', valign: 'middle' });
        T(s, h, { x: x + 0.62, y: 2.98, w: w - 0.8, h: 0.35, fontSize: 16, bold: true, color: INK, valign: 'middle' });
        T(s, bullets(items, { gap: 6 }), { x: x + 0.22, y: 3.45, w: w - 0.42, h: 1.7, fontSize: 13 });
    });
    box(s, X0, 5.47, W, 0.78, { fill: NAVY, line: null, extra: { rectRadius: 0.1 } });
    T(s, 'KESIMPULAN', { x: X0 + 0.3, y: 5.47, w: 1.4, h: 0.78, fontSize: 10, bold: true, color: ICE, charSpacing: 3, valign: 'middle' });
    ['Timeline tidak realistis jika semua scope dipertahankan', 'Risiko keterlambatan tinggi', 'Alignment antar tim lemah'].forEach((t, i) => {
        const x = X0 + 1.85 + i * 3.4;
        s.addShape(S.OVAL, { x, y: 5.71, w: 0.3, h: 0.3, fill: { color: 'F0B4AA' }, line: { type: 'none' } });
        T(s, '!', { x, y: 5.71, w: 0.3, h: 0.3, fontSize: 12, bold: true, color: NAVY, align: 'center', valign: 'middle' });
        T(s, t, { x: x + 0.42, y: 5.47, w: 2.85, h: 0.78, fontSize: 13.5, bold: true, color: WHITE, valign: 'middle' });
    });
    notes(s, 2, 'Jangan baca semua poin; tekankan bahwa masalah datang dari semua pihak, bukan satu tim.');
}

/* =====================================================================
   SLIDE 3 — DIAGNOSIS
   ===================================================================== */
{
    const s = slide('Situasi & rekomendasi');
    kick(s, '03', 'Diagnosis');
    title(s, 'Gejala yang banyak bermuara ke tiga akar masalah');
    const roots = [
        ['Tidak ada pemegang keputusan & prioritas yang jelas', ['Scope berubah', 'Request terus bertambah', 'Prioritas tidak disepakati', 'Requirement tidak jelas', 'Marketing bekerja dengan asumsi']],
        ['Tidak ada baseline & kendali', ['Timeline tidak terstruktur', 'Progress 20% tidak bisa diverifikasi — "20% dari apa?"', 'Task delay tak terdeteksi', 'Timeline tidak realistis']],
        ['QA & dependency eksternal terlambat ditangani', ['QA tidak dilibatkan', 'Testing berisiko terpangkas', 'API partner belum stabil menghambat development']],
    ];
    roots.forEach(([r, sym], i) => {
        const x = X0 + i * 4.067, w = 3.87;
        box(s, x, 1.62, w, 5.05);
        label(s, 'Gejala', x + 0.25, 1.8);
        T(s, bullets(sym, { gap: 7 }), { x: x + 0.25, y: 2.15, w: w - 0.5, h: 2.4, fontSize: 14 });
        s.addShape(S.LINE, { x: x + 0.25, y: 4.72, w: w - 0.5, h: 0, line: { color: LINE, width: 1, dashType: 'dash' } });
        T(s, '↓  BERMUARA KE', { x: x + 0.25, y: 4.6, w: w - 0.5, h: 0.25, fontSize: 10, bold: true, color: MUTED, align: 'center', charSpacing: 2, fill: { color: WHITE } });
        box(s, x + 0.2, 5.0, w - 0.4, 1.47, { fill: NAVY, line: null });
        T(s, `AKAR MASALAH ${i + 1}`, { x: x + 0.42, y: 5.15, w: w - 0.8, h: 0.25, fontSize: 10, bold: true, color: ICE, charSpacing: 3 });
        T(s, r, { x: x + 0.42, y: 5.45, w: w - 0.8, h: 0.9, fontSize: 17, bold: true, color: WHITE });
    });
    notes(s, 1.5, 'Kalimat kunci: "Kalau hanya mengobati gejala, masalah akan muncul lagi. Usulan saya menyasar ketiga akar ini."');
}

/* =====================================================================
   SLIDE 4 — OPSI & REKOMENDASI
   ===================================================================== */
{
    const s = slide('Situasi & rekomendasi');
    kick(s, '04', 'Opsi & rekomendasi');
    title(s, 'Full scope tidak realistis di tanggal campaign — rekomendasi: launch MVP tepat waktu');
    pill(s, 'Tanggal terkunci oleh campaign', X0, 1.85, 2.45, NAVYS, NAVY);
    pill(s, 'Progress ±20%', X0 + 2.55, 1.85, 1.35, AMBS, AMB);
    pill(s, 'Scope terus bertambah', X0 + 4.0, 1.85, 1.95, REDS, RED);
    T(s, [{ text: '→  salah satu dari ' }, { text: 'scope, waktu, atau kapasitas', options: { bold: true, color: INK } }, { text: ' harus dilepas.' }], { x: X0 + 6.1, y: 1.85, w: 5.9, h: 0.3, fontSize: 13.5, valign: 'middle' });
    const B = { fill: { color: GREENS }, bold: true, color: GREEND };
    const bad = { color: RED, bold: true };
    const rows = [
        [head(''), head('Opsi A\nFull scope, tanggal tetap'), head('Opsi B  ✓ Rekomendasi\nMVP tepat waktu', { color: GREEN, fill: { color: GREENS } }), head('Opsi C\nFull scope, geser tanggal')],
        ['Scope saat launch', 'Semua fitur', 'Status detail + notifikasi', 'Semua fitur'],
        ['Tanggal launch', 'Sesuai campaign', 'Sesuai campaign', ['Mundur', bad]],
        ['Risiko delay', ['Sangat tinggi', bad], 'Terkendali', 'Rendah'],
        ['Kualitas/testing', ['Testing terpangkas', bad], 'Testing cukup', 'Testing cukup'],
        ['Dampak ke campaign', ['Bisa gagal di hari H', bad], 'Pesan campaign disesuaikan', 'Campaign dijadwal ulang'],
        ['Biaya tambahan', 'Lembur / tambah orang', 'Minimal', 'Biaya tim lebih lama'],
    ].map((r, i) => i === 0 ? r : r.map((c, j) => {
        const [t, o] = Array.isArray(c) ? c : [c, {}];
        return cell(t, Object.assign(j === 0 ? { bold: true, color: INK } : {}, j === 2 ? B : {}, o));
    }));
    table(s, rows, { x: X0, y: 2.35, w: 7.9, colW: [1.75, 2.05, 2.05, 2.05], rowH: [0.55, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42], fontSize: 12.5 });
    // Scope layers (Must at the base = MVP floor)
    const PX = 8.85, PW = 3.82;
    box(s, PX + 0.6, 2.35, PW - 1.2, 0.85, { line: 'B8C2CF', dash: 'dash', lineW: 1.25 });
    T(s, [{ text: 'COULD · FASE 2', options: { fontSize: 9.5, bold: true, color: MUTED, charSpacing: 2, breakLine: true } }, { text: 'Request tambahan dari Business', options: { fontSize: 12.5, bold: true, color: INK2 } }], { x: PX + 0.78, y: 2.43, w: PW - 1.56, h: 0.7, valign: 'middle' });
    box(s, PX + 0.3, 3.3, PW - 0.6, 1.0, { fill: NAVYS, line: 'C8D6E8', lineW: 1.25 });
    T(s, [{ text: 'SHOULD · BUFFER', options: { fontSize: 9.5, bold: true, color: NAVY2, charSpacing: 2, breakLine: true } }, { text: 'Estimasi pengiriman lebih akurat (paling bergantung pada API partner)', options: { fontSize: 12.5, bold: true, color: INK2 } }], { x: PX + 0.48, y: 3.36, w: PW - 0.96, h: 0.88, valign: 'middle' });
    box(s, PX, 4.4, PW, 1.12, { fill: NAVY, line: null });
    T(s, [{ text: 'MUST = MVP · TERKUNCI  🔒', options: { fontSize: 9.5, bold: true, color: '9FE0BC', charSpacing: 2, breakLine: true } }, { text: 'Status pesanan detail + notifikasi perubahan status', options: { fontSize: 13.5, bold: true, color: WHITE } }], { x: PX + 0.22, y: 4.45, w: PW - 0.44, h: 1.02, valign: 'middle' });
    box(s, X0, 5.72, W, 0.48, { fill: GREENS, line: null });
    T(s, [{ text: 'Tanggal dikunci → scope jadi variabel. ', options: { bold: true, color: GREEN } }, { text: 'MVP adalah lantai scope yang terkunci; Should/Could adalah buffer yang bisa dilepas tanpa menggeser launch.', options: { color: INK } }], { x: X0 + 0.25, y: 5.72, w: W - 0.5, h: 0.48, fontSize: 13.5, valign: 'middle' });
    label(s, 'Syarat', X0, 6.43, 0.8);
    [['✓  PO & sponsor menyetujui isi MVP', 2.95], ['✓  Must ≤ ±60% kapasitas', 2.2], ['✓  Materi campaign hanya menjanjikan fitur MVP', 3.75]].reduce((x, [t, w]) => { pill(s, t, x, 6.36, w, WHITE, INK2, { line: LINE, bold: false, fs: 12 }); return x + w + 0.15; }, X0 + 0.85);
    notes(s, 3, 'Tabel kualitatif karena case tidak memberi data effort; angka pasti dari re-estimasi di minggu 2. Pembagian Must/Should/Could adalah usulan awal, final di workshop MoSCoW. Jika ditanya: istilah yang lebih presisi adalah Minimum Marketable Release, karena tujuannya launch campaign, bukan validasi hipotesis ala Lean Startup.');
}

/* =====================================================================
   SLIDE 5 — 8 USULAN × 16 PROBLEM (with links to slides 6–13)
   ===================================================================== */
pres.addSection({ title: '8 usulan' });
{
    const s = slide('8 usulan');
    kick(s, '05', '8 usulan perbaikan');
    title(s, 'Delapan usulan, diurutkan sesuai prioritas, menutup seluruh 16 problem');
    const PROPOSALS = [['Organisasi project', [4, 7, 11, 16]], ['Penanganan task delay', [2, 6]], ['Risiko & respons', [5, 14, 15]], ['Stakeholder engagement', [9, 12, 13]], ['Baseline (MoSCoW → MVP → schedule)', [1, 2, 8, 9, 11, 14]], ['Change control & refinement', [3, 4, 7, 10]], ['Cadence koordinasi', [16]], ['Monitoring project health', [2, 6, 15]]];
    const PROBLEMS = ['Timeline tidak jelas', 'Progress 20% setelah 4 minggu', 'Scope sering berubah', 'Requirement belum jelas', 'API partner belum stabil', 'Task sudah delay', 'QA tidak dilibatkan', 'Testing berisiko mepet', 'Business ingin launch tepat target', 'Business terus menambah request', 'Prioritas belum disepakati', 'CEO ekspektasi tinggi', 'Marketing menyiapkan campaign dengan asumsi', 'Timeline tidak realistis jika full scope', 'Risiko keterlambatan tinggi', 'Alignment antar tim lemah'];
    const hdr = [head('Usulan'), ...Array.from({ length: 16 }, (_, i) => head(`P${i + 1}`, { align: 'center', fontSize: 8, charSpacing: 0, margin: [0.04, 0, 0.04, 0] })), head('Detail', { align: 'center' })];
    const body = PROPOSALS.map(([n, ps], i) => [
        cell(`${i + 1}   ${n}`, { bold: true, color: INK }),
        ...Array.from({ length: 16 }, (_, p) => ps.includes(p + 1)
            ? cell('✓', { align: 'center', bold: true, color: WHITE, fill: { color: NAVY }, border: [{ type: 'solid', pt: 2, color: PAPER }, { type: 'solid', pt: 2, color: PAPER }, { type: 'solid', pt: 2, color: PAPER }, { type: 'solid', pt: 2, color: PAPER }] })
            : cell('', {})),
        { text: [{ text: `slide ${i + 6} →`, options: { hyperlink: { slide: i + 6, tooltip: `Buka usulan ${i + 1}` }, color: GREEN, bold: true } }], options: { align: 'center', border: cellB(), fontSize: 10.5, margin: [0.04, 0.02, 0.04, 0.02] } },
    ]);
    table(s, [hdr, ...body], { x: X0 + 1.3, y: 1.78, w: 9.03, colW: [3.03, ...Array(16).fill(0.32), 0.88], rowH: [0.34, ...Array(8).fill(0.36)], fontSize: 11.5 });
    label(s, 'Prioritas', X0, 1.93, 1.2);
    s.addShape(S.LINE, { x: X0, y: 2.12, w: 1.3, h: 0, line: { color: INK, width: 1.5 } });
    [[0, 4, 'Minggu 1', 'Ambil kendali', 'urgen: masalah aktif', NAVYS, NAVY, NAVY2], [4, 2, 'Minggu 2', 'Re-plan', 'butuh hasil 1–2', NAVYS, NAVY, NAVY2], [6, 2, 'Minggu 3–4', 'Jalankan', 'butuh baseline', GREENS, GREEN, GREEN]].forEach(([r, n, wk, t, why, f, bar, c]) => {
        const y = 2.15 + r * 0.36, h = n * 0.36 - 0.05;
        s.addShape(S.RECTANGLE, { x: X0, y, w: 1.18, h, fill: { color: f }, line: { type: 'none' } });
        s.addShape(S.RECTANGLE, { x: X0, y, w: 0.05, h, fill: { color: bar }, line: { type: 'none' } });
        T(s, [{ text: wk.toUpperCase(), options: { fontSize: 8.5, bold: true, color: c, charSpacing: 1, breakLine: true } }, { text: t, options: { fontSize: 11.5, bold: true, color: INK, breakLine: true } }, { text: why, options: { fontSize: 9, color: MUTED } }], { x: X0 + 0.12, y, w: 1.03, h, valign: 'middle' });
    });
    box(s, 11.17, 1.78, 1.5, 1.85, { fill: NAVY, line: null });
    T(s, [{ text: '16', options: { fontSize: 40, bold: true, color: WHITE } }, { text: '/16', options: { fontSize: 20, bold: true, color: ICE } }], { x: 11.17, y: 1.9, w: 1.5, h: 0.75, align: 'center', valign: 'middle' });
    T(s, 'problem tertutup oleh minimal satu usulan', { x: 11.3, y: 2.7, w: 1.24, h: 0.8, fontSize: 11, color: 'D5DDE6', align: 'center' });
    T(s, [{ text: 'Urutan 1–8 = prioritas eksekusi', options: { bold: true, color: INK, breakLine: true } }, { text: 'berdasarkan urgensi & ketergantungan (= roadmap slide 14).', options: { breakLine: true, paraSpaceAfter: 6 } }, { text: 'Klik "slide N →" untuk detail (Slide Show).' }], { x: 11.17, y: 3.75, w: 1.5, h: 1.4, fontSize: 10, color: MUTED });
    PROBLEMS.forEach((t, i) => {
        const col = i % 4, row = Math.floor(i / 4);
        T(s, [{ text: `P${i + 1}  `, options: { bold: true, color: NAVY } }, { text: t }], { x: X0 + col * 3.05, y: 5.4 + row * 0.34, w: 2.95, h: 0.32, fontSize: 11.5, valign: 'middle' });
    });
    notes(s, 1.5, 'Tunjukkan bahwa tidak ada problem yang tertinggal.\n\nUrutan 1–8 adalah prioritas eksekusi: usulan 1–4 di minggu 1 karena urgen (delay dan API partner sedang memburuk, Marketing sedang menyiapkan campaign) dan menjadi prasyarat baseline; usulan 5–6 di minggu 2 karena butuh PO dan hasil triage; usulan 7–8 berjalan penuh setelah baseline ada sebagai acuan.\n\nTransisi dari slide 4: "Opsi B hanya berhasil kalau tiga syaratnya terpenuhi. Delapan usulan berikut adalah cara saya memastikan syarat itu terpenuhi — sekaligus menutup seluruh 16 problem."');
}

/* =====================================================================
   SLIDE 6 — USULAN 1: ORGANISASI
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '06', 'Usulan 1 · Organisasi project'); back(s);
    title(s, 'Satu sponsor, satu Product Owner, dan QA di tim inti');
    // org chart
    const cx = X0 + 1.95;
    const ln = (x, y, w, h, dash) => s.addShape(S.LINE, { x, y, w, h, line: { color: '9AA6B4', width: 1.25, dashType: dash ? 'dash' : 'solid' } });
    box(s, X0, 1.65, 3.9, 1.2, { fill: NAVY, line: null });
    T(s, 'STEERING COMMITTEE', { x: X0 + 0.2, y: 1.75, w: 3.5, h: 0.25, fontSize: 9.5, bold: true, color: ICE, charSpacing: 3 });
    pill(s, 'Sponsor · pimpinan Business pemilik campaign', X0 + 0.2, 2.05, 3.5, MINT, '0C3322', { h: 0.28, fs: 11 });
    T(s, 'CEO · key stakeholder   ·   Head of Engineering   ·   Head of Marketing', { x: X0 + 0.2, y: 2.42, w: 3.5, h: 0.35, fontSize: 11, color: 'D5DDE6' });
    ln(cx, 2.85, 0, 0.3);
    box(s, cx - 1.0, 3.15, 2.0, 0.45, { line: NAVY, lineW: 1.5 });
    T(s, 'Project Manager', { x: cx - 1.0, y: 3.15, w: 2.0, h: 0.45, fontSize: 14, bold: true, color: INK, align: 'center', valign: 'middle' });
    ln(cx, 3.6, 0, 0.3);
    box(s, cx - 1.4, 3.9, 2.8, 0.75, { line: NAVY2, lineW: 1.5 });
    T(s, [{ text: 'PRODUCT OWNER (BUSINESS)', options: { fontSize: 9.5, bold: true, color: NAVY2, charSpacing: 2, breakLine: true } }, { text: 'Satu-satunya pemutus prioritas', options: { fontSize: 13.5, bold: true, color: INK } }], { x: cx - 1.4, y: 3.9, w: 2.8, h: 0.75, align: 'center', valign: 'middle' });
    ln(cx, 4.65, 0, 0.3);
    box(s, X0, 4.95, 3.9, 1.05);
    label(s, 'Tim delivery', X0 + 0.2, 5.03);
    box(s, X0 + 0.2, 5.33, 1.65, 0.5, { fill: PAPER, line: null });
    T(s, 'Tech Lead + Engineers', { x: X0 + 0.2, y: 5.33, w: 1.65, h: 0.5, fontSize: 12, bold: true, color: INK, align: 'center', valign: 'middle' });
    box(s, X0 + 2.05, 5.33, 1.65, 0.5, { fill: GREENS, line: GREEN, lineW: 1.5 });
    T(s, 'QA Lead + QA', { x: X0 + 2.05, y: 5.33, w: 1.65, h: 0.5, fontSize: 12, bold: true, color: GREEND, align: 'center', valign: 'middle' });
    ln(cx + 1.0, 3.375, 1.25, 0, true); ln(cx + 1.4, 4.275, 0.85, 0, true);
    box(s, X0 + 4.2, 3.05, 1.6, 0.65, { fill: PAPER, line: 'B8C2CF', dash: 'dash', lineW: 1.25 });
    T(s, [{ text: 'LIAISON', options: { fontSize: 9, bold: true, color: MUTED, charSpacing: 2, breakLine: true } }, { text: 'Marketing (PIC campaign)', options: { fontSize: 11.5 } }], { x: X0 + 4.3, y: 3.05, w: 1.45, h: 0.65, valign: 'middle' });
    box(s, X0 + 4.2, 3.95, 1.6, 0.65, { fill: PAPER, line: 'B8C2CF', dash: 'dash', lineW: 1.25 });
    T(s, [{ text: 'LIAISON · EKSTERNAL', options: { fontSize: 9, bold: true, color: MUTED, charSpacing: 1, breakLine: true } }, { text: 'PIC Logistic Partner', options: { fontSize: 11.5 } }], { x: X0 + 4.3, y: 3.95, w: 1.45, h: 0.65, valign: 'middle' });
    // RACI
    const A_ = (t) => cell(t, { align: 'center', bold: true, color: WHITE, fill: { color: NAVY } });
    const R_ = (t) => cell(t, { align: 'center', bold: true, color: NAVY, fill: { color: NAVYS } });
    const c_ = (t) => cell(t, { align: 'center', color: MUTED });
    const rows = [
        [head('Keputusan kunci'), ...['Sponsor', 'PO', 'PM', 'Tech Lead', 'QA Lead'].map(h => head(h, { align: 'center' }))],
        [cell('Prioritas & isi MVP', { bold: true, color: INK }), c_('C'), A_('A'), R_('R'), c_('C'), c_('C')],
        [cell('Change request yang mengubah MVP/tanggal', { bold: true, color: INK }), A_('A'), R_('R'), R_('R'), c_('C'), c_('C')],
        [cell('Rencana & schedule', { bold: true, color: INK }), c_('I'), c_('C'), A_('A/R'), c_('C'), c_('C')],
        [cell('Go/No-go launch', { bold: true, color: INK }), A_('A'), R_('R'), R_('R'), c_('C'), c_('C')],
    ];
    table(s, rows, { x: 6.85, y: 1.65, w: 5.82, colW: [2.32, 0.7, 0.7, 0.7, 0.7, 0.7], rowH: [0.4, 0.62, 0.62, 0.62, 0.62], fontSize: 13 });
    T(s, [{ text: 'R ', options: { bold: true, color: NAVY } }, { text: 'Responsible    ' }, { text: 'A ', options: { bold: true, color: NAVY } }, { text: 'Accountable    ' }, { text: 'C ', options: { bold: true, color: NAVY } }, { text: 'Consulted    ' }, { text: 'I ', options: { bold: true, color: NAVY } }, { text: 'Informed' }], { x: 6.85, y: 4.68, w: 5.8, h: 0.3, fontSize: 11, color: MUTED });
    box(s, 6.85, 5.2, 5.82, 0.85);
    T(s, [{ text: '"Siapa yang harus didengar" jadi jelas: ' }, { text: 'prioritas dari PO', options: { bold: true, color: NAVY } }, { text: ', ' }, { text: 'keputusan trade-off besar dari sponsor', options: { bold: true, color: NAVY } }, { text: '.' }], { x: 7.05, y: 5.2, w: 5.45, h: 0.85, fontSize: 14, valign: 'middle' });
    notes(s, 1.75, '"Siapa yang harus didengar" jadi jelas: prioritas dari PO, keputusan trade-off besar dari sponsor.');
}

/* =====================================================================
   SLIDE 7 — USULAN 2: DELAY
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '07', 'Usulan 2 · Penanganan task yang sudah delay'); back(s);
    title(s, 'Pilah dulu, lalu buka blokirnya — jangan kejar semua delay');
    const card = (i, x, y, w, h, head_) => {
        box(s, x, y, w, h);
        T(s, String(i).padStart(2, '0'), { x: x + w - 0.75, y: y + 0.12, w: 0.6, h: 0.4, fontSize: 22, bold: true, color: 'B7C7DB', align: 'right' });
        T(s, head_, { x: x + 0.25, y: y + 0.2, w: w - 1.0, h: 0.4, fontSize: 16, bold: true, color: INK });
    };
    const cw = 3.87, r1 = 1.65, r2 = 3.85;
    card(1, X0, r1, cw, 2.0, 'Delay triage minggu 1');
    T(s, '1–2 jam, PM + Tech Lead + QA: kelompokkan per penyebab.', { x: X0 + 0.25, y: r1 + 0.7, w: cw - 0.5, h: 1.0, fontSize: 14 });
    card(2, X0 + 4.067, r1, cw, 2.0, 'Tangani per penyebab');
    T(s, [['Requirement', 'keputusan PO ≤ 2 hari'], ['API partner', 'lanjut dengan mock/stub'], ['Kapasitas', 're-assign / swarming'], ['Teknis', 'spike maksimal 2 hari']].flatMap(([a, b], i, arr) => [{ text: a + '  ', options: { bold: true, color: NAVY } }, { text: b, options: { breakLine: i < arr.length - 1 } }]), { x: X0 + 4.317, y: r1 + 0.68, w: cw - 0.5, h: 1.2, fontSize: 13, paraSpaceAfter: 4 });
    card(3, X0 + 8.133, r1, cw, 2.0, 'Cek terhadap MVP');
    T(s, 'Bukan Must → tunda.', { x: X0 + 8.383, y: r1 + 0.7, w: cw - 0.5, h: 0.6, fontSize: 14 });
    card(4, X0, r2, cw, 1.75, 'Fokus critical path');
    T(s, 'Delay yang masih punya float tidak dikejar sekarang.', { x: X0 + 0.25, y: r2 + 0.7, w: cw - 0.5, h: 0.9, fontSize: 14 });
    card(5, X0 + 4.067, r2, cw, 1.75, 'Stop starting, start finishing');
    T(s, 'Batasi WIP.', { x: X0 + 4.317, y: r2 + 0.7, w: 1.5, h: 0.4, fontSize: 14 });
    [GREEN, GREEN, NAVYS, 'EEF2F7', 'F4F6F9'].forEach((c, i) => s.addShape(S.ROUNDED_RECTANGLE, { x: X0 + 4.317 + i * 0.38, y: r2 + 1.15, w: 0.3, h: 0.4, rectRadius: 0.05, fill: { color: c }, line: { type: 'none' } }));
    card(6, X0 + 8.133, r2, cw, 1.75, 'Eskalasi blocker berjenjang');
    box(s, X0 + 8.383, r2 + 0.75, 1.6, 0.75, { fill: AMBS, line: null });
    T(s, [{ text: '> 1 hari', options: { bold: true, fontSize: 15, breakLine: true } }, { text: '→ PM' }], { x: X0 + 8.53, y: r2 + 0.75, w: 1.4, h: 0.75, fontSize: 12.5, color: AMB, valign: 'middle' });
    box(s, X0 + 10.08, r2 + 0.75, 1.67, 0.75, { fill: REDS, line: null });
    T(s, [{ text: '> 3 hari', options: { bold: true, fontSize: 15, breakLine: true } }, { text: '→ sponsor' }], { x: X0 + 10.23, y: r2 + 0.75, w: 1.45, h: 0.75, fontSize: 12.5, color: RED, valign: 'middle' });
    box(s, X0, 5.8, W, 0.6, { fill: NAVY, line: null });
    T(s, [{ text: 'OUTPUT     ', options: { fontSize: 10, bold: true, color: ICE, charSpacing: 3 } }, { text: 'Daftar delay ter-triase → masukan re-estimasi baseline', options: { fontSize: 15, color: WHITE } }], { x: X0 + 0.3, y: 5.8, w: W - 0.6, h: 0.6, valign: 'middle' });
    notes(s, 1.75, '');
}

/* =====================================================================
   SLIDE 8 — USULAN 3: RISIKO
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '08', 'Usulan 3 · Risiko & respons'); back(s);
    title(s, 'Risiko terbesar ada di API partner — isolasi, jangan ditunggu');
    const lvl = (t) => cell(t, { align: 'center', bold: true, color: t === 'Tinggi' ? RED : AMB, fill: { color: t === 'Tinggi' ? REDS : AMBS }, border: [{ type: 'solid', pt: 3, color: PAPER }, { type: 'solid', pt: 3, color: PAPER }, { type: 'solid', pt: 3, color: PAPER }, { type: 'solid', pt: 3, color: PAPER }] });
    const resp = (k, t) => ({ text: [{ text: k.toUpperCase() + '  ', options: { bold: true, color: k === 'Mitigate' ? NAVY2 : k === 'Avoid' ? GREEN : AMB, fontSize: 10 } }, { text: t }], options: { border: cellB() } });
    const R = [
        ['API logistic partner tidak stabil', 'Tinggi', 'Tinggi', ['Mitigate', 'Kontrak API sejak awal, mock/stub, contract testing, fallback (status internal, ETA berbasis rule), eskalasi SLA'], 'Tech Lead'],
        ['Scope terus bertambah', 'Tinggi', 'Tinggi', ['Avoid', 'Change control, backlog fase 2'], 'PO / PM'],
        ['Waktu testing terpangkas', 'Sedang', 'Tinggi', ['Mitigate', 'QA shift-left, durasi testing dikunci, regression automation'], 'QA Lead'],
        ['Campaign menjanjikan fitur di luar MVP', 'Sedang', 'Tinggi', ['Avoid', 'Materi campaign dikunci ke MVP'], 'PM + Marketing'],
        ['MVP tidak muat di timeline', 'Sedang', 'Tinggi', ['Escalate', 'Opsi ke sponsor'], 'PM / Sponsor'],
    ];
    const rows = [[head('Risiko (top 5)'), head('Prob.', { align: 'center' }), head('Dampak', { align: 'center' }), head('Respons'), head('Owner')],
        ...R.map((r, i) => [cell(r[0], { bold: true, color: INK, fill: i === 0 ? { color: 'F9EDEA' } : undefined }), lvl(r[1]), lvl(r[2]), resp(...r[3]), cell(r[4])])];
    table(s, rows, { x: X0, y: 1.65, w: W, colW: [2.75, 0.9, 0.9, 6.0, 1.45], rowH: [0.36, 0.62, 0.44, 0.44, 0.44, 0.44], fontSize: 13 });
    box(s, X0, 4.95, 5.9, 1.45);
    T(s, 'Jika MVP tidak muat', { x: X0 + 0.25, y: 5.08, w: 5.4, h: 0.35, fontSize: 15, bold: true, color: INK });
    ['Perkecil MVP', 'Tambah orang secara selektif', 'Geser tanggal + selaraskan Marketing'].forEach((t, i) => {
        const x = X0 + 0.25 + i * 1.83;
        box(s, x, 5.55, 1.73, 0.68, { fill: PAPER, line: null });
        s.addShape(S.OVAL, { x: x + 0.1, y: 5.74, w: 0.3, h: 0.3, fill: { color: NAVY }, line: { type: 'none' } });
        T(s, String(i + 1), { x: x + 0.1, y: 5.74, w: 0.3, h: 0.3, fontSize: 11, bold: true, color: WHITE, align: 'center', valign: 'middle' });
        T(s, t, { x: x + 0.47, y: 5.55, w: 1.2, h: 0.68, fontSize: 11.5, bold: true, color: INK, valign: 'middle' });
    });
    box(s, X0 + 6.1, 4.95, 5.9, 1.45, { fill: AMBS, line: null });
    T(s, [{ text: "Catatan tambah orang — Brooks's Law", options: { bold: true, fontSize: 15, color: AMB, breakLine: true, paraSpaceAfter: 6 } }, { text: 'Menambah orang ke project yang terlambat bisa memperlambat. Hanya untuk pekerjaan yang bisa diparalelkan dan cepat di-onboard (mis. QA automation, integrasi mock).', options: { fontSize: 13, color: '5A4204' } }], { x: X0 + 6.35, y: 5.08, w: 5.4, h: 1.2 });
    notes(s, 1.75, '');
}

/* =====================================================================
   SLIDE 9 — USULAN 4: STAKEHOLDER
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '09', 'Usulan 4 · Stakeholder engagement'); back(s);
    title(s, 'Marketing dan CEO dikelola paling dekat — ekspektasi diselaraskan ke MVP');
    const gx = X0 + 0.35, gy = 1.95, qw = 2.25, qh = 1.85, g = 0.1;
    const quad = (x, y, fill, line, t, sub, who, dark, foot) => {
        box(s, x, y, qw, qh, { fill, line: line || null, dash: line ? 'dash' : 'solid' });
        T(s, t.toUpperCase(), { x: x + 0.15, y: y + 0.13, w: qw - 0.3, h: 0.25, fontSize: 10, bold: true, color: dark ? '9FE0BC' : NAVY, charSpacing: 2 });
        T(s, sub, { x: x + 0.15, y: y + 0.38, w: qw - 0.3, h: 0.25, fontSize: 10, color: dark ? 'B9C6D4' : MUTED });
        T(s, who.map((w_, i) => ({ text: w_, options: { breakLine: i < who.length - 1 } })), { x: x + 0.15, y: y + 0.7, w: qw - 0.3, h: 0.85, fontSize: 14, bold: true, color: dark ? WHITE : INK, paraSpaceAfter: 2 });
        if (foot) T(s, foot, { x: x + 0.15, y: y + qh - 0.35, w: qw - 0.3, h: 0.25, fontSize: 10, color: dark ? 'B9C6D4' : MUTED });
    };
    quad(gx, gy, NAVYS, null, 'Keep satisfied', 'Power tinggi · interest rendah', ['Logistic partner'], false, 'pengaruh besar ke delivery');
    quad(gx + qw + g, gy, NAVY, null, 'Manage closely', 'Power tinggi · interest tinggi', ['Sponsor', 'CEO', 'Marketing'], true);
    quad(gx, gy + qh + g, WHITE, 'C9CDD3', 'Monitor', 'Power rendah · interest rendah', ['Customer Service', 'Operasional'], false, 'tim lain terdampak');
    quad(gx + qw + g, gy + qh + g, 'EDEBE5', null, 'Keep informed', 'Power rendah · interest tinggi', ['Engineering', 'QA'], false);
    T(s, 'POWER →', { x: X0 - 0.55, y: 3.75, w: 1.2, h: 0.25, fontSize: 10, bold: true, color: MUTED, rotate: 270, align: 'center', charSpacing: 2 });
    T(s, 'INTEREST →', { x: gx, y: gy + 2 * qh + g + 0.08, w: 2 * qw + g, h: 0.25, fontSize: 10, bold: true, color: MUTED, align: 'center', charSpacing: 2 });
    const rows = [[head('Stakeholder'), head('Apa'), head('Frekuensi'), head('Kanal')],
        ...[['CEO', 'Ringkasan eksekutif (status RAG, keputusan, risiko top 3)', '2 mingguan', 'Steering / 1 halaman'],
            ['Sponsor', 'Status, keputusan & eskalasi', 'Mingguan + steering', 'Meeting'],
            ['Marketing', 'Isi MVP final, tanggal kunci materi campaign, status launch', 'Mingguan', 'Cross-team sync'],
            ['Logistic partner', 'Stabilitas API, SLA, isu integrasi', 'Mingguan', 'Partner sync'],
            ['Engineering & QA', 'Prioritas, perubahan, blocker', 'Harian / per sprint', 'Stand-up, sprint review']].map(r => [cell(r[0], { bold: true, color: INK }), cell(r[1]), cell(r[2]), cell(r[3])])];
    table(s, rows, { x: 5.85, y: 1.95, w: 6.82, colW: [1.45, 2.67, 1.35, 1.35], rowH: [0.36, 0.62, 0.48, 0.62, 0.48, 0.55], fontSize: 12.5 });
    box(s, X0, 6.12, W, 0.62, { fill: NAVY, line: null });
    T(s, [{ text: 'TINDAKAN SEGERA     ', options: { fontSize: 10, bold: true, color: ICE, charSpacing: 3 } }, { text: 'Heads-up minggu 1 ke sponsor, CEO, Marketing bahwa re-plan berjalan; Marketing menahan detail fitur di materi campaign sampai MVP disepakati.', options: { fontSize: 13, color: WHITE } }], { x: X0 + 0.3, y: 6.12, w: W - 0.6, h: 0.62, valign: 'middle' });
    notes(s, 1.75, '');
}

/* =====================================================================
   SLIDE 10 — USULAN 5: BASELINE
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '10', 'Usulan 5 · Baseline'); back(s);
    title(s, 'Sepakati prioritas dulu, baru baseline dikunci');
    const steps = ['Workshop MoSCoW (PO + Business)', 'Isi MVP disepakati', 'Re-estimasi bersama Engineering & QA', 'Schedule baseline (durasi testing/UAT dikunci)', 'Cost baseline (effort/man-days)', 'Disetujui di steering pertama'];
    const sw = 2.13;
    steps.forEach((t, i) => {
        const key = i === 1 || i === 5;
        s.addShape(i === 0 ? S.PENTAGON : S.CHEVRON, { x: X0 + i * (sw - 0.16), y: 1.65, w: sw, h: 1.55, fill: { color: key ? NAVY : WHITE }, line: { color: key ? NAVY : LINE, width: 0.75 }, adjustments: [0.22] });
        T(s, [{ text: String(i + 1).padStart(2, '0'), options: { fontSize: 10, bold: true, color: key ? '9FE0BC' : NAVY2, breakLine: true, paraSpaceAfter: 4 } }, { text: t, options: { fontSize: 12, bold: true, color: key ? WHITE : INK } }], { x: X0 + i * (sw - 0.16) + (i === 0 ? 0.2 : 0.72), y: 1.75, w: sw - 1.08, h: 1.35, valign: 'middle' });
    });
    box(s, X0, 3.45, 5.9, 1.5);
    label(s, 'Prinsip', X0 + 0.25, 3.6);
    T(s, bullets(['Tanggal terkunci, scope variabel', 'MVP = lantai scope', 'Must ≤ ±60% kapasitas'], { gap: 6 }), { x: X0 + 0.25, y: 3.92, w: 5.4, h: 0.95, fontSize: 15, bold: true, color: INK });
    box(s, X0 + 6.1, 3.45, 5.9, 1.5);
    label(s, 'Kapasitas tim', X0 + 6.35, 3.6);
    const bx = X0 + 6.35, bw = 5.4;
    s.addShape(S.RECTANGLE, { x: bx, y: 3.95, w: bw, h: 0.55, fill: { color: 'EEF1F5' }, line: { color: LINE, width: 0.75 } });
    s.addShape(S.RECTANGLE, { x: bx, y: 3.95, w: bw * 0.6, h: 0.55, fill: { color: NAVY }, line: { type: 'none' } });
    T(s, 'Must ≤ ±60%', { x: bx + 0.15, y: 3.95, w: 2.5, h: 0.55, fontSize: 14, bold: true, color: WHITE, valign: 'middle' });
    T(s, 'buffer (Should / Could)', { x: bx + bw * 0.6, y: 3.95, w: bw * 0.4, h: 0.55, fontSize: 12, color: MUTED, align: 'center', valign: 'middle' });
    T(s, '0%', { x: bx, y: 4.55, w: 0.6, h: 0.22, fontSize: 10, color: MUTED });
    T(s, '±60%', { x: bx + bw * 0.6 - 0.3, y: 4.55, w: 0.6, h: 0.22, fontSize: 10, color: MUTED, align: 'center' });
    T(s, '100%', { x: bx + bw - 0.6, y: 4.55, w: 0.6, h: 0.22, fontSize: 10, color: MUTED, align: 'right' });
    label(s, 'Output', X0, 5.2);
    [['Scope baseline', '(level fitur)'], ['Schedule baseline', 'dengan milestone'], ['Cost baseline', '(effort)']].forEach(([a, b], i) => {
        const x = X0 + i * 4.067;
        box(s, x, 5.5, 3.87, 0.75, { fill: GREENS, line: null });
        T(s, [{ text: a + '  ', options: { bold: true, color: GREEND } }, { text: b, options: { color: '2E6B4D' } }], { x: x + 0.25, y: 5.5, w: 3.4, h: 0.75, fontSize: 15, valign: 'middle' });
    });
    notes(s, 1.75, '');
}

/* =====================================================================
   SLIDE 11 — USULAN 6: CHANGE CONTROL
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '11', 'Usulan 6 · Change control & refinement'); back(s);
    title(s, 'Baseline dijaga change control, detail disiapkan rolling wave');
    const fb = (x, y, w, h, t, o = {}) => { box(s, x, y, w, h, { fill: o.fill || WHITE, line: o.line === undefined ? LINE : o.line }); T(s, t, Object.assign({ x: x + 0.15, y, w: w - 0.3, h, fontSize: 13.5, bold: true, color: o.color || INK, valign: 'middle', align: o.align || 'left' }, o.t || {})); };
    const arr = (x, y, t = '→') => T(s, t, { x, y, w: 0.35, h: 0.35, fontSize: 16, bold: true, color: '9AA6B4', align: 'center', valign: 'middle' });
    const LW = 7.1;
    fb(X0, 1.65, 2.1, 0.7, 'Request masuk');
    arr(X0 + 2.1, 1.82);
    fb(X0 + 2.45, 1.65, 2.1, 0.7, 'Dicatat di change log');
    arr(X0 + 4.55, 1.82);
    fb(X0 + 4.9, 1.65, 2.2, 0.7, [{ text: 'Analisis dampak', options: { breakLine: true } }, { text: 'PM + Tech Lead, ≤ 2 hari', options: { fontSize: 11, bold: false, color: MUTED } }]);
    arr(X0 + LW / 2 - 0.17, 2.42, '↓');
    fb(X0, 2.9, 3.45, 0.85, [{ text: 'TIDAK MENGUBAH MVP/TANGGAL', options: { fontSize: 9.5, color: MUTED, charSpacing: 1, breakLine: true } }, { text: 'Keputusan oleh PO', options: { fontSize: 15 } }], { fill: GREENS, line: GREEN });
    fb(X0 + 3.65, 2.9, 3.45, 0.85, [{ text: 'MENGUBAH MVP/TANGGAL', options: { fontSize: 9.5, color: MUTED, charSpacing: 1, breakLine: true } }, { text: 'Keputusan oleh Sponsor', options: { fontSize: 15 } }], { fill: AMBS, line: 'E2C98A' });
    arr(X0 + LW / 2 - 0.17, 3.82, '↓');
    fb(X0, 4.3, 3.1, 0.6, 'Update baseline');
    T(s, 'ATAU', { x: X0 + 3.1, y: 4.3, w: 0.9, h: 0.6, fontSize: 10, bold: true, color: MUTED, align: 'center', valign: 'middle', charSpacing: 2 });
    fb(X0 + 4.0, 4.3, 3.1, 0.6, 'Masuk backlog fase 2');
    arr(X0 + LW / 2 - 0.17, 4.97, '↓');
    fb(X0, 5.45, LW, 0.6, 'Dikomunikasikan', { fill: NAVY, line: null, color: WHITE, align: 'center' });
    // rolling wave
    const RX = X0 + 7.45, RW = W - 7.45;
    box(s, RX, 1.65, RW, 4.95);
    T(s, 'Refinement rolling wave', { x: RX + 0.25, y: 1.8, w: RW - 0.5, h: 0.4, fontSize: 16, bold: true, color: INK });
    [['Sprint berjalan', NAVY, WHITE], ['+1 detail', NAVYS, NAVY], ['+2 detail', NAVYS, NAVY], ['berikutnya: level fitur', 'F1F3F6', MUTED]].forEach(([t, f, c], i) => {
        const bw = (RW - 0.5 - 0.3) / 4, x = RX + 0.25 + i * (bw + 0.1);
        box(s, x, 2.3, bw, 0.7, { fill: f, line: i === 3 ? 'C9CDD3' : (i ? NAVY2 : null), dash: i === 3 ? 'dash' : 'solid' });
        T(s, t, { x: x + 0.05, y: 2.3, w: bw - 0.1, h: 0.7, fontSize: 10.5, bold: true, color: c, align: 'center', valign: 'middle' });
    });
    T(s, 'Story & acceptance criteria: 2 sprint ke depan · scope dikunci di level fitur', { x: RX + 0.25, y: 3.07, w: RW - 0.5, h: 0.3, fontSize: 10.5, color: MUTED });
    T(s, [
        { text: 'Story wajib memenuhi ', options: { bullet: { indent: 12 } } }, { text: 'Definition of Ready', options: { bold: true, color: INK } }, { text: ' (ada acceptance criteria, sudah di-review QA) sebelum masuk sprint', options: { breakLine: true } },
        { text: 'Pengecualian — didetailkan lebih awal: ', options: { bullet: { indent: 12 }, bold: true, color: INK } }, { text: 'kontrak API partner, fitur yang dijanjikan di campaign, kebutuhan test QA', options: { breakLine: true } },
        { text: 'Pagar: ', options: { bullet: { indent: 12 }, bold: true, color: RED } }, { text: 'detail yang membuat fitur membesar → masuk change control' },
    ], { x: RX + 0.25, y: 3.5, w: RW - 0.5, h: 2.9, fontSize: 13.5, paraSpaceAfter: 10 });
    notes(s, 1.75, 'Alur keputusan: jika request tidak mengubah MVP/tanggal, PO yang memutuskan; jika mengubah, sponsor yang memutuskan.');
}

/* =====================================================================
   SLIDE 12 — USULAN 7: CADENCE
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '12', 'Usulan 7 · Cadence koordinasi'); back(s);
    title(s, 'Ritme koordinasi mengikuti struktur organisasi project');
    const tier = { t1: NAVYS, t2: 'D2DFEF', t3: GREENS };
    const R = [['t1', 'Daily stand-up', 'Tim delivery', 'Harian, 15 menit', 'Progress & blocker'], ['t1', 'Refinement', 'PO, Tech Lead, QA', 'Mingguan', 'Story siap 2 sprint ke depan'], ['t1', 'Sprint planning & review', 'Tim + PO', '2 mingguan', 'Komitmen & demo'], ['t2', 'Cross-team sync', 'PM, PO, Tech Lead, QA Lead, Marketing', 'Mingguan', 'Alignment lintas tim'], ['t2', 'Partner sync', 'PM, Tech Lead, PIC partner', 'Mingguan', 'Integrasi & SLA API'], ['t3', 'Steering Committee', 'Sponsor, CEO (opsional), Heads', '2 mingguan', 'Keputusan & eskalasi']];
    const rows = [[head('Forum'), head('Peserta'), head('Frekuensi'), head('Tujuan')], ...R.map(r => [cell(r[1], { bold: true, color: INK, fill: { color: tier[r[0]] } }), cell(r[2]), cell(r[3], { bold: true, color: NAVY }), cell(r[4])])];
    table(s, rows, { x: X0, y: 1.65, w: W, colW: [2.9, 3.9, 2.3, 2.9], rowH: [0.38, ...Array(6).fill(0.56)], fontSize: 14 });
    [['Tim delivery', NAVYS], ['Lintas tim & partner', 'D2DFEF'], ['Steering', GREENS]].reduce((x, [t, c]) => { box(s, x, 5.5, 0.22, 0.22, { fill: c, line: null, extra: { rectRadius: 0.03 } }); T(s, t, { x: x + 0.3, y: 5.48, w: 1.8, h: 0.26, fontSize: 11, color: MUTED, valign: 'middle' }); return x + 2.2; }, X0);
    box(s, X0, 5.95, W, 0.55, { fill: NAVYS, line: null });
    T(s, [{ text: 'CATATAN   ', options: { bold: true, color: NAVY2, fontSize: 10, charSpacing: 2 } }, { text: 'Stand-up & sync mingguan dimulai minggu 1; steering pertama dipakai untuk menyetujui baseline.' }], { x: X0 + 0.25, y: 5.95, w: W - 0.5, h: 0.55, fontSize: 13.5, valign: 'middle' });
    notes(s, 1.75, '');
}

/* =====================================================================
   SLIDE 13 — USULAN 8: MONITORING
   ===================================================================== */
{
    const s = slide('8 usulan');
    kick(s, '13', 'Usulan 8 · Monitoring project health'); back(s);
    title(s, 'Kesehatan project diukur terhadap baseline, bukan perasaan');
    const g = (t) => cell(t, { align: 'center', bold: true, color: GREEND, fill: { color: 'E8F3EC' } });
    const y = (t) => cell(t, { align: 'center', bold: true, color: AMB, fill: { color: 'F7F0DA' } });
    const r = (t) => cell(t, { align: 'center', bold: true, color: RED, fill: { color: 'F8EAE7' } });
    const M = [['Schedule', 'SPI & status milestone', '≥ 0,95', '0,85–0,95', '< 0,85'], ['Scope', 'Burn-up (Must selesai vs total Must)', 'Sesuai rencana', 'Tertinggal 1 sprint', '> 1 sprint'], ['Kualitas', 'Defect kritis terbuka, test pass rate', '0', '1–2', '> 2'], ['Flow', 'Umur blocker, WIP', '≤ 1 hari', '2–3 hari', '> 3 hari'], ['Dependency', 'Stabilitas API partner (sandbox)', 'Stabil', 'Intermiten', 'Tidak stabil']];
    const rows = [[head('Dimensi'), head('Metric'), head('Hijau', { align: 'center', color: GREEN }), head('Kuning', { align: 'center', color: AMB }), head('Merah', { align: 'center', color: RED })], ...M.map(m => [cell(m[0], { bold: true, color: INK }), cell(m[1]), g(m[2]), y(m[3]), r(m[4])])];
    table(s, rows, { x: X0, y: 1.65, w: 7.55, colW: [1.25, 2.6, 1.23, 1.24, 1.23], rowH: [0.38, ...Array(5).fill(0.68)], fontSize: 13 });
    box(s, X0, 5.95, 7.55, 0.5, { fill: NAVYS, line: null });
    T(s, [{ text: 'CATATAN   ', options: { bold: true, color: NAVY2, fontSize: 10, charSpacing: 2 } }, { text: 'Threshold di atas adalah usulan awal, dikalibrasi setelah baseline.' }], { x: X0 + 0.25, y: 5.95, w: 7.1, h: 0.5, fontSize: 13, valign: 'middle' });
    const GX = X0 + 7.85, GW = W - 7.85;
    box(s, GX, 1.65, GW, 4.8);
    T(s, [{ text: 'Go/No-go criteria', options: { bold: true, fontSize: 16, color: INK, breakLine: true } }, { text: 'H-1 MINGGU', options: { fontSize: 10, bold: true, color: MUTED, charSpacing: 2 } }], { x: GX + 0.25, y: 1.8, w: 2.5, h: 0.6 });
    pill(s, 'GO = 5/5', GX + GW - 1.3, 1.88, 1.05, GREEN, WHITE, { fs: 11 });
    ['Semua Must selesai & lulus UAT', '0 defect kritis', 'API partner stabil atau fallback siap', 'Materi campaign sesuai MVP', 'Feature flag & rollback plan siap'].forEach((t, i) => {
        const yy = 2.6 + i * 0.7;
        box(s, GX + 0.25, yy, GW - 0.5, 0.58, { fill: PAPER, line: null });
        box(s, GX + 0.4, yy + 0.15, 0.28, 0.28, { fill: WHITE, line: 'B8C2CF', lineW: 1.5, extra: { rectRadius: 0.05 } });
        T(s, t, { x: GX + 0.85, y: yy, w: GW - 1.2, h: 0.58, fontSize: 13.5, bold: true, color: INK, valign: 'middle' });
    });
    notes(s, 1.75, 'Status GO hanya jika kelima kriteria terpenuhi.');
}

/* =====================================================================
   SLIDE 14 — ROADMAP
   ===================================================================== */
pres.addSection({ title: 'Rencana & keputusan' });
{
    const s = slide('Rencana & keputusan');
    kick(s, '14', 'Roadmap 30 hari');
    title(s, '30 hari pertama: ambil kendali → re-plan → jalankan');
    s.addShape(S.LINE, { x: X0, y: 2.05, w: W, h: 0, line: { color: NAVY, width: 3 } });
    const P = [
        { x: X0, w: 3.75, wk: 'Minggu 1', ph: 'Fase 1', t: 'Ambil kendali', items: [['1', 'Organisasi project, hari 1–3'], ['2', 'Triage task delay'], ['3', 'Risiko API partner'], ['4', 'Heads-up stakeholder'], ['▸', 'Stand-up & sync mingguan mulai']] },
        { x: X0 + 3.95, w: 3.75, step: 0.95, wk: 'Minggu 2', ph: 'Fase 2', t: 'Re-plan', items: [['5', 'Workshop MoSCoW → MVP → baseline, disetujui di steering pertama'], ['6', 'Change control & refinement berlaku']] },
        { x: X0 + 7.9, w: 4.1, wk: 'Minggu 3–4 dst.', ph: 'Fase 3', t: 'Jalankan & kendalikan', dark: true, items: [['7', 'Cadence penuh'], ['8', 'Monitoring & laporan status']] },
    ];
    P.forEach(p => {
        T(s, p.wk.toUpperCase(), { x: p.x, y: 1.62, w: 2.5, h: 0.28, fontSize: 11, bold: true, color: NAVY2, charSpacing: 3 });
        s.addShape(S.OVAL, { x: p.x, y: 1.95, w: 0.2, h: 0.2, fill: { color: p.dark ? GREEN : PAPER }, line: { color: p.dark ? GREEN : NAVY, width: 2.5 } });
        box(s, p.x, 2.4, p.w, 4.25, p.dark ? { fill: NAVY, line: null } : {});
        T(s, [{ text: p.ph.toUpperCase(), options: { fontSize: 10, bold: true, color: p.dark ? ICE : MUTED, charSpacing: 3, breakLine: true } }, { text: p.t, options: { fontSize: 20, bold: true, color: p.dark ? WHITE : INK } }], { x: p.x + 0.25, y: 2.55, w: p.w - 0.5, h: 0.8 });
        p.items.forEach(([n, t], i) => {
            const yy = 3.5 + i * (p.step || 0.55);
            box(s, p.x + 0.25, yy, 0.32, 0.32, { fill: p.dark ? MINT : (n === '▸' ? NAVYS : NAVY), line: null, extra: { rectRadius: 0.06 } });
            T(s, n, { x: p.x + 0.25, y: yy, w: 0.32, h: 0.32, fontSize: 11, bold: true, color: p.dark ? '0C3322' : (n === '▸' ? NAVY : WHITE), align: 'center', valign: 'middle' });
            T(s, t, { x: p.x + 0.7, y: yy - 0.02, w: p.w - 0.95, h: 0.9, fontSize: 13.5, color: p.dark ? WHITE : INK2, bold: n !== '▸' && i === 0 });
        });
        if (p.dark) { box(s, p.x + 0.25, 5.9, p.w - 0.5, 0.5, { fill: '24476F', line: null }); T(s, '⚑  Go/no-go menjelang launch', { x: p.x + 0.4, y: 5.9, w: p.w - 0.8, h: 0.5, fontSize: 13, bold: true, color: MINT, valign: 'middle' }); }
    });
    notes(s, 1.5, 'Urutan didasarkan pada urgensi (delay & API partner sedang memburuk) dan ketergantungan (baseline butuh organisasi & hasil triage).');
}

/* =====================================================================
   SLIDE 15 — KEPUTUSAN
   ===================================================================== */
{
    const s = slide('Rencana & keputusan');
    kick(s, '15', 'Keputusan yang diminta & next step');
    title(s, 'Yang saya butuhkan untuk memulai minggu ini');
    const asks = [[['Persetujuan ', 0], ['opsi B', 1], [' (MVP tepat waktu) sebagai arah', 0]], [['Konfirmasi ', 0], ['sponsor', 1], [' dan penunjukan ', 0], ['Product Owner', 1], [' dari Business', 0]], [['Jadwal ', 0], ['workshop MoSCoW', 1], [' di minggu ini', 0]], [['Marketing', 1], [' menahan detail fitur di materi campaign sampai MVP disepakati', 0]], [['Dukungan eskalasi ke ', 0], ['logistic partner', 1], [' untuk SLA API', 0]]];
    asks.forEach((a, i) => {
        const y = 1.65 + i * 0.98;
        box(s, X0, y, 7.6, 0.82);
        box(s, X0 + 0.2, y + 0.19, 0.44, 0.44, { fill: NAVYS, line: null, extra: { rectRadius: 0.08 } });
        T(s, String(i + 1), { x: X0 + 0.2, y: y + 0.19, w: 0.44, h: 0.44, fontSize: 14, bold: true, color: NAVY, align: 'center', valign: 'middle' });
        T(s, a.map(([t, b]) => ({ text: t, options: b ? { bold: true, color: NAVY } : {} })), { x: X0 + 0.85, y, w: 6.55, h: 0.82, fontSize: 15.5, color: INK, valign: 'middle' });
    });
    const CX = X0 + 7.9, CW = W - 7.9;
    s.addImage({ path: A('bg_card.png'), x: CX, y: 1.65, w: CW, h: 4.75, sizing: { type: 'cover', w: CW, h: 4.75 } });
    T(s, 'PENUTUP', { x: CX + 0.35, y: 1.95, w: 2, h: 0.25, fontSize: 10, bold: true, color: ICE, charSpacing: 3 });
    T(s, [{ text: 'Terima kasih', options: { fontSize: 36, bold: true, color: WHITE, breakLine: true } }, { text: '— siap untuk diskusi.', options: { fontSize: 22, bold: true, color: MINT } }], { x: CX + 0.35, y: 3.0, w: CW - 0.6, h: 1.4 });
    s.addImage({ path: A('photo_round.png'), x: CX + 0.35, y: 5.3, w: 0.62, h: 0.62, altText: 'Foto Ridla' });
    T(s, [{ text: 'Ridla', options: { bold: true, fontSize: 14, color: WHITE, breakLine: true } }, { text: 'Take Home Test PM 2026 · ShopEZ', options: { fontSize: 10.5, color: 'B9C6D4' } }], { x: CX + 1.1, y: 5.28, w: 2.0, h: 0.66, valign: 'middle' });
    T(s, [{ text: 'Lampiran: CV →', options: { hyperlink: { slide: 20, tooltip: 'Buka lampiran CV' }, color: MINT, bold: true } }], { x: CX + 0.35, y: 6.0, w: 2, h: 0.28, fontSize: 11.5 });
    notes(s, 1, 'Minta lima keputusan ini secara eksplisit sebelum masuk tanya jawab.');
}

/* =====================================================================
   BACKUP B1–B4
   ===================================================================== */
pres.addSection({ title: 'Backup' });
const bkick = (s, code, t) => kick(s, 'BACKUP', `${code} · ${t}`, { badgeW: 0.85, badgeFill: AMBS, badgeColor: AMB });
{
    const s = slide('Backup'); bkick(s, 'B1', 'Asumsi');
    title(s, 'Empat asumsi yang dipakai dalam rencana ini');
    const As = [[['"3 bulan" dihitung dari sekarang sampai tanggal campaign; tanggal campaign ', 0], ['tidak bisa digeser', 1], [' tanpa keputusan sponsor.', 0]], [['Sponsor = pimpinan Business pemilik campaign (perlu divalidasi); ', 0], ['CEO adalah key stakeholder', 1], ['.', 0]], [['Case tidak memberi data effort/biaya, jadi perbandingan opsi bersifat ', 0], ['kualitatif', 1], ['; angka pasti didapat dari re-estimasi saat baseline (minggu ke-2).', 0]], [['Pembagian Must/Should/Could adalah ', 0], ['usulan awal PM', 1], ['; keputusan final di workshop MoSCoW bersama PO.', 0]]];
    As.forEach((a, i) => {
        const x = X0 + (i % 2) * 6.1, y = 1.65 + Math.floor(i / 2) * 2.5;
        box(s, x, y, 5.9, 2.3);
        T(s, String(i + 1), { x: x + 0.3, y: y + 0.25, w: 0.6, h: 0.8, fontSize: 40, bold: true, color: 'B7C7DB' });
        T(s, a.map(([t, b]) => ({ text: t, options: b ? { bold: true, color: INK } : {} })), { x: x + 1.0, y: y + 0.3, w: 4.6, h: 1.8, fontSize: 16 });
    });
    notes(s, null, 'Backup untuk sesi tanya jawab.');
}
{
    const s = slide('Backup'); bkick(s, 'B2', 'Contoh backlog MoSCoW');
    title(s, 'Contoh backlog MoSCoW (ilustratif)');
    const P = (t, f, c) => cell(t, { bold: true, color: c, fill: { color: f }, align: 'center' });
    const rows = [[head('Prioritas', { align: 'center' }), head('Item')],
        [P('Must', NAVYS, NAVY), cell('Halaman status pesanan detail (timeline status)  ·  Adapter status dari logistic partner dengan fallback status internal  ·  Notifikasi saat status berubah  ·  Feature flag & monitoring/logging', { color: NAVY, bold: true })],
        [P('Should', GREENS, GREEN), cell('Estimasi waktu pengiriman lebih akurat  ·  Preferensi/opt-in notifikasi')],
        [P('Could', AMBS, AMB), cell('Request tambahan Business (mis. peta tracking real-time)')],
        [P("Won't (rilis ini)", REDS, RED), cell('Prediksi ETA berbasis machine learning')]];
    table(s, rows, { x: X0, y: 1.65, w: W, colW: [2.0, 10.0], rowH: [0.38, 1.0, 0.7, 0.7, 0.7], fontSize: 15 });
    box(s, X0, 5.35, 6.4, 0.5, { fill: AMBS, line: null });
    T(s, 'Ilustrasi — final ditetapkan di workshop MoSCoW bersama PO.', { x: X0 + 0.25, y: 5.35, w: 6.0, h: 0.5, fontSize: 13.5, bold: true, color: AMB, valign: 'middle' });
    notes(s, null, '');
}
{
    const s = slide('Backup'); bkick(s, 'B3', 'RACI lengkap');
    title(s, 'RACI lengkap untuk keputusan dan aktivitas kunci');
    const A_ = (t) => cell(t, { align: 'center', bold: true, color: WHITE, fill: { color: NAVY } });
    const R_ = (t) => cell(t, { align: 'center', bold: true, color: NAVY, fill: { color: NAVYS } });
    const c_ = (t) => cell(t, { align: 'center', color: MUTED });
    const map = { A: A_, 'A/R': A_, R: R_ };
    const D = [['Prioritas & isi MVP', 'C', 'A', 'R', 'C', 'C', '–'], ['Change request yang mengubah MVP/tanggal', 'A', 'R', 'R', 'C', 'C', '–'], ['Rencana & schedule', 'I', 'C', 'A/R', 'C', 'C', '–'], ['Go/No-go launch', 'A', 'R', 'R', 'C', 'C', '–'], ['Requirement & acceptance criteria', 'I', 'A/R', 'C', 'C', 'C', '–'], ['Test plan & UAT', 'I', 'C', 'C', 'C', 'A/R', '–'], ['Komunikasi campaign', 'C', 'C', 'R', 'I', 'I', 'A'], ['Integrasi API partner', 'I', 'I', 'C', 'A/R', 'C', '–'], ['Laporan status', 'I', 'I', 'A/R', 'C', 'C', 'I']];
    const rows = [[head('Keputusan / aktivitas'), ...['Sponsor', 'PO', 'PM', 'Tech Lead', 'QA Lead', 'Marketing'].map(h => head(h, { align: 'center' }))], ...D.map((d, i) => [cell(d[0], { bold: true, color: INK, fill: i >= 4 ? { color: 'EEF2F7' } : undefined }), ...d.slice(1).map(v => (map[v] || c_)(v))])];
    table(s, rows, { x: X0, y: 1.65, w: W, colW: [4.2, 1.3, 1.3, 1.3, 1.3, 1.3, 1.3], rowH: [0.36, ...Array(9).fill(0.44)], fontSize: 13 });
    T(s, [{ text: 'R ', options: { bold: true, color: NAVY } }, { text: 'Responsible    ' }, { text: 'A ', options: { bold: true, color: NAVY } }, { text: 'Accountable    ' }, { text: 'C ', options: { bold: true, color: NAVY } }, { text: 'Consulted    ' }, { text: 'I ', options: { bold: true, color: NAVY } }, { text: 'Informed' }], { x: X0, y: 6.12, w: 6, h: 0.3, fontSize: 11, color: MUTED });
    T(s, '5 baris terbawah (latar biru muda): usulan perluasan, difinalkan bersama tim', { x: X0 + 6, y: 6.12, w: 6, h: 0.3, fontSize: 11, color: MUTED, align: 'right' });
    notes(s, null, 'Huruf RACI untuk 5 baris tambahan adalah usulan — validasi bersama tim.');
}
{
    const s = slide('Backup'); bkick(s, 'B4', 'Contoh dashboard project health');
    title(s, 'Contoh dashboard project health (data dummy)');
    [['Schedule', 'SPI', 'Hijau', GREEN, GREENS], ['Scope', 'Burn-up', 'Kuning', AMB, AMBS], ['Kualitas', 'Defect kritis', 'Hijau', GREEN, GREENS], ['Flow', 'Umur blocker', 'Hijau', GREEN, GREENS], ['Dependency', 'API partner', 'Merah', RED, REDS]].forEach(([d, v, st, c, f], i) => {
        const x = X0 + i * 2.44, w = 2.28;
        box(s, x, 1.65, w, 1.15);
        s.addShape(S.OVAL, { x: x + w - 0.42, y: 1.82, w: 0.22, h: 0.22, fill: { color: c }, line: { type: 'none' } });
        label(s, d, x + 0.2, 1.8, 1.5);
        T(s, v, { x: x + 0.2, y: 2.08, w: w - 0.4, h: 0.32, fontSize: 16, bold: true, color: INK });
        pill(s, st, x + 0.2, 2.43, 0.85, f, c, { h: 0.26, fs: 10.5 });
    });
    box(s, X0, 3.0, 7.7, 3.6);
    T(s, 'Burn-up Must', { x: X0 + 0.25, y: 3.12, w: 4, h: 0.35, fontSize: 15, bold: true, color: INK });
    pill(s, 'CONTOH', X0 + 6.55, 3.15, 0.9, AMBS, AMB, { h: 0.26, fs: 9.5 });
    const cats = ['S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8'];
    s.addChart(pres.charts.LINE, [
        { name: 'Total Must', labels: cats, values: [100, 100, 100, 100, 100, 100, 100, 100] },
        { name: 'Rencana', labels: cats, values: [12.5, 25, 37.5, 50, 62.5, 75, 87.5, 100] },
        { name: 'Aktual', labels: cats, values: [8, 20, 31, 43, 52, null, null, null] },
    ], { x: X0 + 0.15, y: 3.5, w: 7.4, h: 3.0, chartColors: [GREEN, 'B8C2CF', NAVY], lineSize: 2.5, lineDataSymbol: 'none', showLegend: true, legendPos: 'b', legendFontSize: 10, legendColor: MUTED, legendFontFace: '+mn-lt', catAxisLabelColor: MUTED, valAxisLabelColor: MUTED, catAxisLabelFontSize: 10, valAxisLabelFontSize: 10, catAxisLabelFontFace: '+mn-lt', valAxisLabelFontFace: '+mn-lt', valAxisMaxVal: 100, valAxisMinVal: 0, valAxisMajorUnit: 25, valGridLine: { color: LINE, size: 0.5 }, catGridLine: { style: 'none' }, valAxisTitle: '% Must selesai', showValAxisTitle: true, valAxisTitleFontSize: 10, valAxisTitleColor: MUTED, valAxisTitleFontFace: '+mn-lt', displayBlanksAs: 'gap' });
    box(s, X0 + 7.9, 3.0, 4.1, 3.6);
    T(s, 'Top 3 risiko', { x: X0 + 8.15, y: 3.12, w: 3, h: 0.35, fontSize: 15, bold: true, color: INK });
    [['Tinggi', 'API logistic partner tidak stabil'], ['Tinggi', 'Scope terus bertambah'], ['Sedang', 'Waktu testing terpangkas']].forEach(([l, t], i) => {
        const y = 3.65 + i * 0.85;
        box(s, X0 + 8.15, y, 3.6, 0.7, { fill: PAPER, line: null });
        pill(s, l, X0 + 8.3, y + 0.21, 0.8, l === 'Tinggi' ? REDS : AMBS, l === 'Tinggi' ? RED : AMB, { h: 0.28, fs: 10.5 });
        T(s, t, { x: X0 + 9.2, y, w: 2.45, h: 0.7, fontSize: 13, bold: true, color: INK, valign: 'middle' });
    });
    notes(s, null, 'Semua angka dan status di slide ini adalah contoh (data dummy).');
}

/* =====================================================================
   LAMPIRAN — CV
   ===================================================================== */
pres.addSection({ title: 'Lampiran' });
{
    const s = slide('Lampiran');
    kick(s, 'LAMPIRAN', 'Curriculum Vitae', { badgeW: 1.1, badgeFill: GREENS, badgeColor: GREEN });
    title(s, '12+ tahun mengantar delivery lintas tim — dari Scrum ke PMO');
    const LW = 3.75;
    s.addImage({ path: A('bg_card.png'), x: X0, y: 1.65, w: LW, h: 5.0, sizing: { type: 'cover', w: LW, h: 5.0 } });
    s.addImage({ path: A('photo_round.png'), x: X0 + 0.3, y: 1.9, w: 1.15, h: 1.15, altText: 'Foto M Nurfajar Ridla' });
    T(s, [{ text: 'M Nurfajar Ridla', options: { color: WHITE } }, { text: ', PMP', options: { color: MINT } }], { x: X0 + 0.3, y: 3.2, w: LW - 0.5, h: 0.45, fontSize: 22, bold: true });
    T(s, 'Project Manager · PMO · Agile Delivery', { x: X0 + 0.3, y: 3.65, w: LW - 0.5, h: 0.3, fontSize: 12.5, bold: true, color: 'C6D2DE' });
    [['87,5%', 'waktu aktivasi layanan lebih cepat'], ['IDR 1,85 M', 'estimasi hemat / tahun dari migrasi platform'], ['80%', 'automated provisioning rate (dari < 10%)'], ['12 tribe', 'rollout Legion Design System']].forEach(([n, t], i) => {
        const x = X0 + 0.3 + (i % 2) * 1.62, y = 4.2 + Math.floor(i / 2) * 1.15;
        box(s, x, y, 1.52, 1.05, { fill: '24476F', line: null });
        T(s, [{ text: n, options: { fontSize: 17, bold: true, color: MINT, breakLine: true } }, { text: t, options: { fontSize: 9.5, color: 'C6D2DE' } }], { x: x + 0.12, y: y + 0.08, w: 1.32, h: 0.9 });
    });
    const RX = X0 + 3.95, RW = W - 3.95;
    box(s, RX, 1.65, RW, 1.85);
    label(s, 'Perjalanan karier', RX + 0.25, 1.78);
    const J = [['2013', 'PT Triklin Rekatama', 'Web Developer'], ['2014', 'Tiket.com', 'PMO & IT Business Analyst'], ['2016', 'Berrykitchen', 'IT Business Analyst'], ['2018', 'SIRCLO', 'Lead Scrum Master'], ['2023', 'Telkom Indonesia', 'Scrum Master (acting PM)'], ['2026', 'Telkom Indonesia', 'Scrum Master — PMO']];
    const step = (RW - 0.5) / 6;
    s.addShape(S.LINE, { x: RX + 0.35, y: 2.43, w: RW - 0.75, h: 0, line: { color: NAVY, width: 2.25 } });
    J.forEach(([yr, co, ro], i) => {
        const x = RX + 0.25 + i * step, last = i === J.length - 1;
        T(s, yr, { x, y: 2.05, w: 1, h: 0.25, fontSize: 11.5, bold: true, color: NAVY2 });
        s.addShape(S.OVAL, { x: x + 0.02, y: 2.34, w: 0.18, h: 0.18, fill: { color: last ? GREEN : PAPER }, line: { color: last ? GREEN : NAVY, width: 2.25 } });
        T(s, [{ text: co, options: { bold: true, color: INK, fontSize: 12, breakLine: true } }, { text: ro, options: { color: INK2, fontSize: 10.5 } }], { x, y: 2.62, w: step - 0.08, h: 0.8 });
    });
    [['Autonomous Network', 'Delivery lintas network, IT & operasi — 5 unit, 6 bulan. Provisioning turun ke 3 jam; automated provisioning rate dari < 10% ke 80%; auto-recovery rollback success rate naik 60%.'], ['Migrasi platform', 'Confluence → Outline (estimasi hemat IDR 750 juta/tahun) dan Jira → Taiga (IDR 1,1 miliar/tahun), didorong kepatuhan UU PDP; memimpin change management lintas squad & divisi.'], ['Satgas PMTO', 'Merancang ulang alur Pre-Delivery & Delivery dengan phase gates, RACI, dan handover yang jelas; merancang proses Change Request Management; menilai 5 proyek.']].forEach(([k, t], i) => {
        const cw = (RW - 0.3) / 3, x = RX + i * (cw + 0.15);
        box(s, x, 3.7, cw, 2.3);
        T(s, k.toUpperCase(), { x: x + 0.2, y: 3.85, w: cw - 0.4, h: 0.25, fontSize: 10, bold: true, color: NAVY2, charSpacing: 1 });
        T(s, t, { x: x + 0.2, y: 4.18, w: cw - 0.4, h: 1.75, fontSize: 12.5 });
    });
    [['PMP', GREEN, WHITE], ['PSM II', NAVYS, NAVY], ['ICP-ACC', NAVYS, NAVY], ['PSPO I', NAVYS, NAVY], ['Google PM', NAVYS, NAVY]].reduce((x, [t, f, c]) => { const w = 0.3 + t.length * 0.09; pill(s, t, x, 6.22, w, f, c, { h: 0.34, fs: 11.5 }); return x + w + 0.12; }, RX);
    box(s, RX + RW - 2.3, 6.17, 2.3, 0.45, { fill: NAVY, line: null });
    T(s, [{ text: 'Buka CV lengkap →', options: { hyperlink: { url: CV_URL, tooltip: 'CV lengkap (online)' }, color: WHITE, bold: true } }], { x: RX + RW - 2.3, y: 6.17, w: 2.3, h: 0.45, fontSize: 13, align: 'center', valign: 'middle' });
    notes(s, null, `Lampiran untuk sesi tanya jawab bila panel ingin melihat latar belakang presenter. CV lengkap: ${CV_URL}`);
}

/* ---------- Write + apply theme ---------- */
(async () => {
    await pres.writeFile({ fileName: OUT });
    if (SKILL) { const { applyTheme } = require(path.join(SKILL, 'scripts', 'apply_theme.js')); await applyTheme(OUT, THEME); }
    console.log('wrote', OUT);
})();
