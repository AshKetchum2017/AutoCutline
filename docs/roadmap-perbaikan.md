# Roadmap Perbaikan AutoCutline

Prioritas awal berasal dari review planner dan pemeriksaan produksi pada 16 Desember 2026. Tiap tahap dapat divalidasi tersendiri. Rincian pengujian dan konfirmasi pengguna dicatat pada bagian AutoCutline di `Development.log` workspace.

Tahap 1–3 sudah diterapkan dan lulus pengujian pada dokumen CorelDRAW melalui adaptor COM. Cakupannya meliputi fixture HiDie enam petak, penolakan Cutline bertingkat, serta pembuatan dan reuse cutline draf. Tahap 4 berada di backlog.

| Tahap | Masalah | Rencana dan kriteria penerimaan |
| --- | --- | --- |
| **1. Sisipan HiDie pada kolom terputus** | `AttachHiDieSplitEnds` dapat memindahkan kedua segmen kolom yang celahnya sudah ditempati sisipan. Akibatnya `OrderHiDieSweep` melewati kolom dan sisipan yang harus ditulis. | Pertahankan kolom tersebut pada lintasan sweep jika `GapPath` terisi. Pada fixture enam petak, Process harus menulis seluruh 24 curve tanpa error 5610. Arah dan urutan pada fixture HiDie yang sudah disetujui harus tetap cocok. |
| **2. Proteksi cutline yang berada di dalam group lain** | Cutline bertanda yang dibungkus bersama artwork dapat terlewat jika hanya group tingkat atas yang diperiksa. | Telusuri group bertanda secara rekursif. Hasil bertingkat yang cocok, berkonflik dengan kunci target, atau bertumpuk menghentikan Process. Uji reuse group tingkat atas dan group artwork biasa sebagai kontrol. |
| **3. Kebijakan layer non-printable** | Pembuatan cutline draf diizinkan pada layer non-printable, tetapi pemeriksaan status cetak pada reuse membuat hasilnya sulit dipakai ulang. | Izinkan pembuatan dan reuse draf pada layer non-printable yang terlihat dan dapat diedit. Hentikan reuse jika group atau layer tersembunyi atau terkunci. Uji reuse saat layer hasil lama berbeda dari layer aktif. |
| **4. Merge setelah offset pada titik yang seharusnya bertemu** | Toleransi nol dapat memisahkan segmen ketika operasi `Double` meninggalkan selisih sangat kecil. Kasusnya direproduksi dalam unit inci. | Uji epsilon kecil pada merge akhir, dengan kandidat `tolerance * 0.001`. Pada offset 2 mm dan gutter 4 mm, segmen yang bertemu harus menyatu. Celah nyata 0,0005 mm dan ujung yang berhenti karena clipping harus tetap terpisah. Uji kedua arah sumbu dan unit mm serta inci. |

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

## Evaluasi lanjutan

Gunakan fixture enam petak bersama susunan HiDie yang sudah terverifikasi sebelum menambah kandidat attachment atau memindahkan planner ke `ACLHiDie`. Jika pemisahan modul dilakukan, bandingkan geometri, arah, Z-order, dan error sebelum serta sesudah pemindahan. Evaluasi pencarian attachment per lokasi setelah tersedia suite regresi untuk perilaku tersebut.
