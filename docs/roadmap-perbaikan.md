# Roadmap Perbaikan AutoCutline

Prioritas awal berasal dari review planner dan pemeriksaan produksi pada 16 Desember 2026. Tiap tahap dapat divalidasi tersendiri. Rincian pengujian dan konfirmasi pengguna dicatat pada bagian AutoCutline di `Development.log` workspace.

Tahap 1–4 sudah diterapkan dan lulus pengujian pada dokumen CorelDRAW melalui adaptor COM.

| Tahap | Masalah | Rencana dan kriteria penerimaan |
| --- | --- | --- |
| **1. Sisipan HiDie pada kolom terputus** | `AttachHiDieSplitEnds` dapat memindahkan kedua segmen kolom yang celahnya sudah ditempati sisipan. Akibatnya `OrderHiDieSweep` melewati kolom dan sisipan yang harus ditulis. | Pertahankan kolom tersebut pada lintasan sweep jika `GapPath` terisi. Pada fixture enam petak, Process harus menulis seluruh 24 curve tanpa error 5610. Arah dan urutan pada fixture HiDie yang sudah disetujui harus tetap cocok. |
| **2. Proteksi cutline yang berada di dalam group lain** | Cutline bertanda yang dibungkus bersama artwork dapat terlewat jika hanya group tingkat atas yang diperiksa. | Telusuri group bertanda secara rekursif. Hasil bertingkat yang cocok, berkonflik dengan kunci target, atau bertumpuk menghentikan Process. Uji reuse group tingkat atas dan group artwork biasa sebagai kontrol. |
| **3. Kebijakan layer non-printable** | Pembuatan cutline draf diizinkan pada layer non-printable, tetapi pemeriksaan status cetak pada reuse membuat hasilnya sulit dipakai ulang. | Izinkan pembuatan dan reuse draf pada layer non-printable yang terlihat dan dapat diedit. Hentikan reuse jika group atau layer tersembunyi atau terkunci. Uji reuse saat layer hasil lama berbeda dari layer aktif. |
| **4. Merge setelah offset pada titik yang seharusnya bertemu** | Toleransi nol dapat memisahkan segmen ketika operasi `Double` meninggalkan selisih sangat kecil. Kasusnya direproduksi dalam unit inci. | Gunakan toleransi pembulatan 0,000001 mm untuk dua ujung segaris yang mencapai panjang offset penuh. Pada Offset 2 mm dan gutter 4 mm segmen menyatu. Celah nyata 0,0005 mm dan celah akibat clipping tetap terpisah. |

## Regresi tahap 1

Buat enam rectangle dengan posisi `X` ke kanan dan `Y` ke bawah dari origin yang sama. Semua ukuran dalam mm. Pilih keenamnya, pilih **HiDie**, lalu jalankan **Process** dengan Offset **2 mm**.

| Petak | X | Y | Lebar | Tinggi |
| --- | ---: | ---: | ---: | ---: |
| 1 | 10 | 25 | 20 | 50 |
| 2 | 50 | 5 | 10 | 20 |
| 3 | 50 | 75 | 15 | 20 |
| 4 | 53 | 35 | 4 | 30 |
| 5 | 80 | 0 | 5 | 3 |
| 6 | 80 | 97 | 5 | 3 |

Hasil yang diharapkan adalah **12 curve horizontal dan 12 curve vertikal**. Segmen vertikal pada `X=53` yang mengisi celah di kolom `X=50` harus muncul satu kali. Sebelum perbaikan, salah satu kandidat vertikal menghentikan Process dengan pesan bahwa hanya 11 dari 12 segmen masuk urutan potong.

## Regresi tahap 2

1. Buat cutline untuk tiga petak `A`, `B`, dan `C` dengan Offset `0` pada layer yang terlihat dan printable. Pilih target yang sama dan jalankan Process ulang. Group Cutline tingkat atas harus dipilih kembali.
2. Gabungkan group Cutline hasil pertama dengan satu objek artwork biasa dalam group pembungkus. Pilih target `A`, `B`, dan `C` tanpa pembungkus, lalu jalankan Process ulang. Hasil yang cocok di dalam pembungkus harus memicu pesan penolakan.
3. Tambahkan petak `D` di samping `C`. Pilih petak `B`, `C`, dan `D` dari susunan yang sama tanpa memilih group pembungkus. Process harus menolak tumpang tindih sebagian jalur. Ulangi dengan satu tingkat pembungkus tambahan dan pembungkus tersembunyi. Periksa bahwa seleksi target, isi pembungkus, dan jumlah group Cutline tetap sama saat Process ditolak.

Pencarian tahap 2 mencakup hierarki group biasa. Dukungan untuk Cutline bertanda di dalam PowerClip sengaja dilewati karena skenario ini hampir tidak mungkin muncul dalam alur kerja AutoCutline.

## Regresi tahap 4

Gunakan dua petak 10 × 10 mm dengan **Offset 2 mm**. Ulangi fixture dengan susunan menyamping dan bertumpuk, masing-masing dalam dokumen mm dan inci.

- Pada gutter **4 mm**, dua pasang ujung segaris bertemu. Hasil terdiri dari **6 curve**.
- Pada gutter **4,0005 mm**, kedua celah tersisa **0,0005 mm**. Hasil terdiri dari **8 curve**.
- Pada gutter **4 mm** dengan bbox ketiga selebar **0,5 mm** yang melintang di tengah gutter, ujung yang mengenai bbox penghalang berhenti pada kedua batasnya.

Jalankan Process ulang pada dua fixture pertama untuk memastikan group yang cocok dipakai ulang.

## Evaluasi lanjutan

### Sesi 17 Desember 2026

Pemisahan pesan reuse dan modul planner sudah diterapkan. Mock pesan dan replay sebelum-sesudah lulus.

1. **Bedakan pesan reuse Cutline.** Tampilkan `vbInformation` untuk hasil di layer printable dan `vbExclamation` untuk draf di layer non-printable. Baca status `Printable` sebelum mengganti seleksi dan tampilkan pesan setelah Cutline terpilih. Uji bahwa kedua jalur memilih group yang sama, mempertahankan jumlah hasil, dan menutup form setelah pesan ditutup.
2. **Pisahkan planner HiDie.** Pindahkan pengurutan lintasan ke standard module `ACLHiDiePlanner.bas`. Entry point planner menerima segmen horizontal dan vertikal, ukuran bbox gabungan, offset, dan toleransi. Seleksi, preflight, dan penulisan hasil menjadi tanggung jawab `ACLCutlines.bas`. Bandingkan geometri, arah node, Z-order, dan jalur error sebelum dan sesudah pemisahan pada fixture enam petak serta susunan referensi 25, 28, dan 36 curve. Compile di VBE dengan kedua modul terpasang.

**Metadata clipping.** `SetSegment` mereset `StartClipped` dan `EndClipped` ketika menulis hasil merge. Pada pipeline saat ini, kedua flag dipakai selama merge akhir. Jika hasil merge akan dipakai kembali untuk keputusan geometri, pertahankan flag pada ujung luar hasil merge, tukar keduanya saat membalik arah path, dan tambah uji merge kedua. Risiko ini masih bersyarat pada perluasan pipeline.

Evaluasi kandidat attachment per lokasi setelah tersedia baseline regresi untuk planner yang sudah dipisah.

Pengembangan mode baru dan Join Line direncanakan di [Roadmap Kiss A](roadmap-kiss-a.md).
