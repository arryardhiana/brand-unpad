# Brand Unpad: skill presentasi untuk Claude

Skill Claude untuk membuat presentasi PowerPoint (.pptx) sesuai identitas visual
**Universitas Padjadjaran**. Skill ini memakai template PowerPoint resmi Unpad,
logo, warna, dan font resmi. Anda cukup menyiapkan isi presentasinya.

## Cara memasang

**Paling mudah (Claude app / claude.ai):** unduh
[`dist/unpad-presentation.skill`](dist/unpad-presentation.skill), buka di Claude,
lalu klik **Save skill**.

**Claude Code:** salin folder `unpad-presentation/` ke `~/.claude/skills/`
(untuk semua proyek) atau ke `.claude/skills/` di dalam proyek Anda.

```bash
git clone https://github.com/arryardhiana/brand-unpad.git
cp -r brand-unpad/unpad-presentation ~/.claude/skills/
```

## Cara memakai

Minta Claude seperti biasa, misalnya:

> Buatkan presentasi 15 menit untuk rapat Forkom IT tentang rencana integrasi
> sistem antar fakultas. Audiensnya kepala unit IT fakultas.

Claude akan:
1. menanyakan hal yang belum jelas (topik, audiens, durasi, bahan),
2. mengusulkan kerangka slide untuk Anda setujui,
3. membuat file .pptx dari template resmi, lengkap dengan catatan pembicara,
4. memeriksa hasilnya secara visual sebelum diserahkan.

## Isi skill

| Folder / file | Isi |
|---|---|
| `SKILL.md` | Instruksi utama untuk Claude |
| `assets/unpad-template.pptx` | Template PowerPoint resmi Unpad (16:9) |
| `assets/logos/` | Wordmark, wordmark reverse, emblem, monogram "P" |
| `references/brand-guidelines.md` | Ringkasan pedoman brand: warna, font, aturan logo, penulisan nama |
| `references/slide-types.md` | 12 jenis slide yang tersedia beserta batas panjang teks |
| `scripts/build_deck.py` | Membuat .pptx dari kerangka JSON (cukup Python 3, tanpa instalasi tambahan) |
| `scripts/render_preview.py` | Merender slide jadi gambar untuk pengecekan (LibreOffice atau Keynote) |

Jenis slide: `cover`, `cover-photo`, `section`, `section-monogram`,
`content-photo`, `content-hero`, `content-visual`, `timeline`, `pillars`,
`cards`, `closing`, `logo`.

## Catatan

- Supaya tampilannya persis, pasang font **Noto Sans** (gratis, Google Fonts) dan
  **Unpad Sans** (dari situs pemasaran Unpad) di laptop yang dipakai presentasi.
- Beberapa layout memakai foto bawaan template. Ganti dengan foto Anda sendiri bila
  memungkinkan.
- Pedoman brand diringkas dari
  [pemasaran.unpad.ac.id/identitasunpad](https://pemasaran.unpad.ac.id/identitasunpad).
  Bila ada perbedaan, situs resmi tersebut yang berlaku.
- Logo, emblem, template, dan foto di dalamnya adalah milik Universitas
  Padjadjaran. Gunakan sesuai pedoman identitas Unpad.
