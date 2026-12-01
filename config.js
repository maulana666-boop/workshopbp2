// Isi dengan data dari Supabase > Project Settings > API
// (anon public key aman dipakai di sini; data dilindungi login + Row Level Security)
const CONFIG = {
  SUPABASE_URL: "https://ogcoawcufzstawmbzgvn.supabase.co",
  SUPABASE_ANON_KEY: "sb_publishable_uhgnDqA_jQ2tpAFTTTJU9Q_Q0iIJX9N",
  NAMA_PERUSAHAAN: "Produksi Baut",
  SUBJUDUL: "Sistem Pengawasan Produksi · Bagian Pembuatan Baut",
  // Login memakai ID. ID "budi" otomatis menjadi email "budi@produksi.local" di Supabase Auth.
  DOMAIN_ID: "produksi.local",
  LOGIN_ULANG: "harian",
BATAS_JAM: 24,
};
