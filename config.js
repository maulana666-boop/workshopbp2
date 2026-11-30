// Isi dengan data dari Supabase > Project Settings > API
// (anon public key aman dipakai di sini; data dilindungi login + Row Level Security)
const CONFIG = {
  SUPABASE_URL: "https://XXXXXXXX.supabase.co",
  SUPABASE_ANON_KEY: "ISI_DENGAN_ANON_PUBLIC_KEY",
  NAMA_PERUSAHAAN: "Produksi Baut",
  SUBJUDUL: "Sistem Pengawasan Produksi · Bagian Pembuatan Baut",
  // Login memakai ID. ID "budi" otomatis menjadi email "budi@produksi.local" di Supabase Auth.
  DOMAIN_ID: "produksi.local",
};
