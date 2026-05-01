import {
  createDeck, saveDeck,
  addCoverSlide, addSectionDivider, addAgendaSlide,
  addBulletSlide, addTwoColumnSlide, addParagraphSlide,
  addQuoteSlide, addStatSlide, addTimelineSlide,
  addCodeSlide, addTableSlide,
  addChartBarSlide, addChartLineSlide, addChartPieSlide,
  addComparisonSlide, addTeamSlide, addStepsSlide,
  addIconGridSlide, addSidebarSlide, addClosingSlide,
} from './template.js';

const deck = createDeck({
  title: "Demo Lengkap Template",
  author: "Template Demo",
  theme: "midnight",
});

// 1. Cover
addCoverSlide(deck, {
  title: "Demo Template PPT",
  subtitle: "Semua layout & fitur dalam satu presentasi",
  date: "Mei 2025",
  presenter: "Tim Produk",
});

// 2. Agenda
addAgendaSlide(deck, {
  title: "Agenda",
  sections: [
    { title: "Overview & Statistik",      duration: "5 mnt" },
    { title: "Bullet Points & Konten",    duration: "5 mnt" },
    { title: "Chart & Data Visual",       duration: "5 mnt" },
    { title: "Kode & Teknikal",           duration: "5 mnt" },
    { title: "Tim & Proses",              duration: "5 mnt" },
  ],
});

// 3. Section divider
addSectionDivider(deck, {
  number: "01",
  title: "Statistik & Highlight",
  description: "Angka-angka kunci yang menggambarkan performa.",
});

// 4. Stat
addStatSlide(deck, {
  title: "Metrik Utama 2024",
  tag: "Performance",
  stats: [
    { value: "3.2M",  label: "Pengguna Aktif",   color: "3B5BDB" },
    { value: "99.9%", label: "Uptime",            color: "00C2A8" },
    { value: "4.9★",  label: "Rating",            color: "F59E0B" },
    { value: "+180%", label: "Pertumbuhan YoY",   color: "22C55E" },
  ],
});

// 5. Quote
addQuoteSlide(deck, {
  quote: "Inovasi bukan tentang menciptakan sesuatu dari nol, tapi tentang melihat masalah lama dengan cara yang sama sekali baru.",
  author: "Steve Jobs",
  role: "Co-founder, Apple Inc.",
});

// 6. Section divider
addSectionDivider(deck, {
  number: "02",
  title: "Konten & Narasi",
  description: "Bullet, kolom, dan teks panjang.",
});

// 7. Bullet
addBulletSlide(deck, {
  title: "Keunggulan Platform",
  tag: "Product Features",
  bullets: [
    { text: "Real-time Collaboration",   subText: "Edit bersamaan dengan latensi kurang dari 50ms" },
    { text: "AI-Powered Automation",     subText: "Model terlatih dengan lebih dari 10 juta dataset" },
    { text: "Enterprise-Grade Security", subText: "SOC2 Type II, enkripsi end-to-end, audit log" },
    { text: "200+ Integrasi",            subText: "Slack, Jira, GitHub, Salesforce, dan banyak lagi" },
    { text: "Self-Hosted Available",     subText: "Deploy di infrastruktur sendiri sesuai kebijakan" },
  ],
});

// 8. Two column
addTwoColumnSlide(deck, {
  title: "Perbandingan Paket",
  tag: "Pricing",
  left: {
    heading: "Starter",
    body: [
      "Hingga 5 pengguna",
      "10 GB penyimpanan",
      "Support email 9-5",
      "Update bulanan",
      "API terbatas",
    ],
  },
  right: {
    heading: "Enterprise",
    body: [
      "Pengguna tak terbatas",
      "Storage unlimited",
      "Dedicated CSM 24/7",
      "Update real-time",
      "Full API access + webhooks",
    ],
    color: "EEF2FF",
  },
});

// 9. Paragraph
addParagraphSlide(deck, {
  title: "Latar Belakang Proyek",
  tag: "Background",
  paragraphs: [
    "Proyek ini lahir dari kebutuhan nyata di lapangan. Selama bertahun-tahun, tim kami menemukan bahwa proses kolaborasi dokumen di organisasi skala menengah sangat tidak efisien — rata-rata karyawan menghabiskan 2.5 jam per hari hanya untuk mencari versi dokumen yang benar.",
    "Dengan membangun platform terpadu berbasis cloud-native, kami mampu memangkas waktu tersebut hingga 80%, sekaligus meningkatkan akurasi dan transparansi di seluruh lini operasional.",
  ],
  pullQuote: "Hemat 2 jam kerja per hari per karyawan.",
});

// 10. Section divider
addSectionDivider(deck, {
  number: "03",
  title: "Data & Visualisasi",
  description: "Chart dan tabel untuk presentasi data.",
});

// 11. Bar chart
addChartBarSlide(deck, {
  title: "Revenue per Kuartal (Juta USD)",
  tag: "Financials",
  labels: ["Q1", "Q2", "Q3", "Q4"],
  series: [
    { name: "2023", values: [120, 145, 160, 185] },
    { name: "2024", values: [200, 245, 290, 340] },
  ],
});

// 12. Line chart
addChartLineSlide(deck, {
  title: "Pertumbuhan Pengguna Bulanan",
  tag: "Growth",
  labels: ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun"],
  series: [
    { name: "Registered",  values: [10000, 14000, 19000, 25000, 31000, 40000] },
    { name: "Active",      values: [7000,  10000, 14000, 19000, 24000, 31000] },
  ],
});

// 13. Pie chart
addChartPieSlide(deck, {
  title: "Distribusi Pengguna per Region",
  tag: "Geography",
  labels: ["Asia Tenggara", "Asia Timur", "Eropa", "Amerika", "Lainnya"],
  values: [42, 21, 18, 12, 7],
  type: "doughnut",
});

// 14. Table
addTableSlide(deck, {
  title: "Performa per Tim",
  tag: "HR Analytics",
  headers: ["Tim", "Target", "Realisasi", "Gap", "Status"],
  rows: [
    ["Engineering",  "100 tasks", "98 tasks",  "-2%",   "✅ On Track"],
    ["Design",       "50 assets", "55 assets", "+10%",  "✅ Ahead"],
    ["Marketing",    "20 kampanye","18 kampanye","-10%", "⚠️ At Risk"],
    ["Sales",        "500 leads", "620 leads", "+24%",  "✅ Ahead"],
    ["Support",      "98% CSAT",  "96% CSAT",  "-2%",   "⚠️ At Risk"],
  ],
});

// 15. Section divider
addSectionDivider(deck, {
  number: "04",
  title: "Teknikal & Kode",
  description: "Contoh penggunaan API dan snippet.",
});

// 16. Code
addCodeSlide(deck, {
  title: "Autentikasi dengan SDK",
  language: "Python",
  code: `import platform_sdk as sdk

client = sdk.Client(
    api_key=os.environ["API_KEY"],
    region="ap-southeast-1",
)

# Analisis sentimen
result = client.nlp.sentiment(
    text="Produk ini luar biasa!",
    lang="id",
)

print(result)
# {'score': 0.94, 'label': 'positive', 'confidence': 0.97}`,
  description: "SDK Python tersedia via pip. Mendukung async/await, retry otomatis, dan rate-limit handling bawaan.",
});

// 17. Section divider
addSectionDivider(deck, {
  number: "05",
  title: "Tim & Proses",
  description: "Profil anggota dan alur kerja.",
});

// 18. Team
addTeamSlide(deck, {
  title: "Tim Inti",
  tag: "Team",
  members: [
    { name: "Andi Wijaya",   role: "CEO & Co-founder",       bio: "10 tahun di industri SaaS B2B. Ex-Gojek." },
    { name: "Sari Putri",    role: "CTO",                    bio: "Spesialis distributed systems. Ex-Tokopedia." },
    { name: "Budi Santoso",  role: "Head of Product",        bio: "Product-led growth evangelist. Ex-Traveloka." },
    { name: "Maya Rahayu",   role: "VP Engineering",         bio: "Platform engineer. Open source contributor." },
  ],
});

// 19. Steps
addStepsSlide(deck, {
  title: "Proses Onboarding",
  tag: "Process",
  steps: [
    { title: "Daftar",      description: "Buat akun gratis dalam 30 detik, tanpa kartu kredit." },
    { title: "Setup",       description: "Hubungkan tools yang sudah dipakai tim Anda." },
    { title: "Invite",      description: "Undang anggota tim lewat email atau SSO." },
    { title: "Mulai",       description: "Gunakan template atau mulai dari awal." },
    { title: "Scale",       description: "Upgrade sesuai kebutuhan, kapan saja." },
  ],
});

// 20. Icon grid
addIconGridSlide(deck, {
  title: "Kenapa Memilih Kami",
  tag: "Why Us",
  items: [
    { icon: "⚡", title: "Cepat",          description: "Response time rata-rata < 200ms." },
    { icon: "🔒", title: "Aman",           description: "Zero-knowledge encryption." },
    { icon: "🌍", title: "Global",         description: "CDN di 40+ PoP worldwide." },
    { icon: "🤖", title: "AI Native",      description: "Dibangun dengan AI dari awal." },
    { icon: "📊", title: "Analytics",      description: "Dashboard insight real-time." },
    { icon: "🔗", title: "Open API",       description: "REST & GraphQL, SDK 5 bahasa." },
  ],
});

// 21. Timeline
addTimelineSlide(deck, {
  title: "Perjalanan Produk",
  tag: "Milestones",
  events: [
    { year: "2021", label: "Founding",     description: "Tim inti terbentuk di Bandung" },
    { year: "2022", label: "MVP",          description: "Beta 500 user pertama" },
    { year: "2023", label: "Series A",     description: "$5M seed round" },
    { year: "2024", label: "1M Users",     description: "Milestone pengguna pertama" },
    { year: "2025", label: "IPO Ready",    description: "Target valuasi $100M" },
  ],
});

// 22. Comparison
addComparisonSlide(deck, {
  title: "Kami vs Kompetitor",
  tag: "Competitive Analysis",
  leftLabel: "Platform Kami",
  rightLabel: "Kompetitor",
  leftItems: [
    "Harga mulai $9/user/bulan",
    "Setup < 5 menit",
    "API rate limit tinggi",
    "Free tier selamanya",
    "Support 24/7 Indonesia",
  ],
  rightItems: [
    "Harga $29/user/bulan",
    "Setup butuh tim IT",
    "API dibatasi tier",
    "Trial 14 hari saja",
    "Support hanya bahasa Inggris",
  ],
  leftColor:  "3B5BDB",
  rightColor: "EF4444",
});

// 23. Sidebar
addSidebarSlide(deck, {
  title: "Strategi Go-to-Market",
  tag: "Strategy",
  body: [
    "Fase 1 — Product-Led Growth: Fokus pada konversi freemium ke paid melalui in-app upgrade flow dan usage-based triggers.",
    "Fase 2 — Channel Partner: Rekrut 50 reseller di 5 kota besar Indonesia dengan margin 20%.",
    "Fase 3 — Enterprise Direct: Tim sales dedicated untuk kontrak > $10K ARR.",
  ],
  sidebarTitle: "Target Pasar",
  sidebarItems: [
    "Startup 10-50 karyawan",
    "Agensi digital",
    "Perusahaan mid-size",
    "Korporasi enterprise",
    "Institusi pendidikan",
  ],
});

// 24. Closing
addClosingSlide(deck, {
  title: "Terima Kasih!",
  message: "Ada pertanyaan? Kami siap berdiskusi lebih lanjut.",
  contactItems: [
    { icon: "✉", text: "hello@platform.id" },
    { icon: "🌐", text: "platform.id" },
    { icon: "📞", text: "+62 21 1234-5678" },
  ],
  ctaLabel: "Coba Gratis 30 Hari →",
  ctaUrl: "https://platform.id/trial",
});

await saveDeck(deck, "test.pptx");
