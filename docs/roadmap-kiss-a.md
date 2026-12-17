# Roadmap Kiss A AutoCutline

Kiss A menambahkan pilihan **Join Line** untuk menyambungkan garis potong menjadi lintasan kontinu. Saat Join Line dimatikan, Kiss A menggunakan geometri, Offset, arah path, dan Z-order HiKiss. Reuse tetap memperhitungkan identitas mode.

## Tahap 1 — Grid reguler

Implementasi awal tersedia untuk grid reguler.

- Hubungkan `optKissA` dan `chkJoinLine` ke Process. Checkbox aktif hanya ketika Kiss A dipilih dan kosong saat form dibuka.
- Simpan Offset biasa dan Offset Join Line secara terpisah selama form terbuka. Inisialisasi Offset Join Line ke **0 mm**. Perubahan melalui `txbOffset` berlaku pada nilai yang sedang ditampilkan. Saat checkbox atau mode berubah, tampilkan kembali nilai untuk pilihan yang aktif.
- Deteksi grid persegi panjang yang terisi penuh dari bbox target. Petak berukuran seragam dan saling menempel dalam toleransi geometri yang berlaku. Grid dengan satu baris atau satu kolom tetap valid, termasuk satu petak. Periksa isi setiap posisi grid agar lubang, gutter, dan susunan bergeser tidak dianggap grid penuh.
- Jika susunan berada di luar cakupan grid reguler, tampilkan pesan dan hentikan Process sebelum dokumen berubah. Pertahankan pilihan target dan form agar operator dapat mematikan Join Line untuk memakai perilaku HiKiss.
- Rencanakan dua curve terbuka, masing-masing dengan satu subpath. Lintasan horizontal berada di belakang lintasan vertikal dalam group Cutline. Mulai dari sudut kanan bawah, potong baris pertama dari kanan ke kiri, lalu zigzag ke atas. Mulai lintasan vertikal tepat di ujung lintasan horizontal, dari sisi yang dicapai pada baris terakhir. Potong kolom pertama dari atas ke bawah, lalu zigzag menuju sisi seberang.
- Pada Offset 0 mm, sambungkan garis yang bersebelahan tepat di tepi luar grid dengan belokan 90°. Izinkan potong ulang pada tepi yang dipakai sebagai sambungan. Pola ini mengikuti keluaran S-cut yang digunakan pada mesin tujuan.
- Gunakan geometri dasar dari `ACLCutlines` dan rencanakan arah serta sambungan sebelum dokumen berubah. Pertahankan outline CMYK `0,100,100,0`, grouping yang menjaga Z-order target, satu langkah Undo, seleksi Cutline, dan penutupan form setelah Process berhasil. [Preferensi dan Metode](preferensi-dan-metode.md).

### Geometri untuk Offset positif

Perpanjang kedua ujung setiap garis utama sesuai Offset dan tempatkan sambungan di antara ujung yang sudah diperpanjang. Tambahkan dua segmen lurus berbentuk L pada akhir lintasan horizontal, melalui sudut luar grid menuju titik awal lintasan vertikal. Setiap kaki L sepanjang Offset. Aturan ini menjaga ujung kedua curve tetap bertemu dan menempatkan sambungan di luar area petak.

### Reuse dan proteksi cutline

Reuse memeriksa hasil aktual. Untuk Kiss A dengan Join Line aktif, pemeriksaan mencakup jumlah dan urutan curve, subpath terbuka, urutan simpul dan arah, jenis segmen, serta gaya outline dan fill. Aturan layer dan group pembungkus berlaku juga pada curve gabungan.

Simpan mode dan status Join Line sebagai metadata group Cutline baru di samping kunci target. Reuse mensyaratkan ketiganya dan hasil aktual cocok. Gunakan kunci target yang sama untuk mendeteksi konflik saat mode atau Join Line berubah, termasuk saat geometri hasilnya kebetulan identik. Untuk group lama tanpa metadata mode atau Join Line, pertahankan pemeriksaan geometris yang sudah berlaku pada mode lama.

Selama satu preflight, baca geometri setiap curve majemuk yang diperiksa sekali dari CorelDRAW dan uraikan menjadi segmen numerik. Urutkan interval rencana per sumbu sekali, lalu gunakan pencarian sumbu dan pemeriksaan interval yang sudah ada pada `CutlineOverlapsOnAxis`. Periksa overlap antara garis individual dan curve majemuk dalam kedua arah. Pertahankan toleransi untuk irisan segaris dan izinkan persilangan di satu titik.

### Kriteria penerimaan

- **Fixture S-cut.** Buat 6 kolom × 9 baris petak 50 × 50 mm tanpa gutter. Hasil berisi 19 segmen pada curve horizontal dan 13 pada curve vertikal, dengan 17 garis potong utama dan 15 sambungan. Perpindahan geometris antarlintasan 0 mm. Panjang nominal 6.900 mm, termasuk 750 mm yang dipotong ulang di tepi. Ulangi dalam dokumen mm dan inci. Gunakan jumlah baris genap pada fixture lain untuk memastikan awal vertikal berpindah ke kiri.
- **Grid 1×1, 1×N, dan N×1.** Uji satu petak, satu baris, dan satu kolom. Gunakan N genap dan ganjil serta Offset 0 dan 2 mm. Untuk grid dengan R baris dan C kolom, pastikan ada R + 1 garis utama horizontal dan C + 1 garis utama vertikal, dengan dua curve terbuka dan titik peralihan yang sama. Pada 1×1 dengan Offset 0, masing-masing curve berisi dua garis utama dan satu sambungan.
- **Offset.** Isi Offset biasa dengan 2,5 mm, aktifkan Join Line, lalu ubah Offset Join Line dari 0 ke 2 mm. Aktifkan dan matikan Join Line beberapa kali serta berpindah mode. Pastikan nilai 2,5 mm dan 2 mm kembali pada pilihan masing-masing. Dengan Offset Join Line 2 mm, periksa bahwa setiap garis utama memanjang 2 mm di kedua ujung, sambungan berada 2 mm di luar tepi, dan dua kaki L masing-masing 2 mm membawa ujung curve horizontal tepat ke awal curve vertikal.
- **Cakupan.** Periksa grid dengan petak hilang, ukuran petak berbeda, dan gutter. Pastikan pesan muncul, dokumen tidak berubah, dan seleksi serta form tetap tersedia.
- **Process ulang.** Pilih ulang hasil dengan target, mode, status Join Line, dan geometri yang cocok. Pastikan target yang sama dengan mode atau status Join Line berbeda memicu konflik. Uji Kiss A tanpa Join Line dan HiKiss sebagai contoh mode berbeda dengan geometri identik. Periksa juga kompatibilitas group lama serta perubahan arah, simpul, atau Z-order pada hasil yang diedit.
- **Overlap dan pembacaan curve.** Uji irisan segaris pada target yang sebagian sama dalam kedua arah, antara rencana garis individual dan group curve majemuk dan sebaliknya. Uji pula persilangan di satu titik. Pada grid yang lebih besar, catat jumlah pembacaan geometri per curve dan pastikan setiap curve yang diperiksa diuraikan sekali selama satu preflight.
- **Regresi dan pemulihan.** Bandingkan Kiss A tanpa Join Line dengan HiKiss pada Offset nol dan positif. Jalankan regresi HiDie dan Die A jika penulisan atau preflight bersama berubah. Periksa Undo, kemampuan memulihkan seleksi jika penulisan gagal, seleksi hasil sukses, dan penutupan form.
- **Verifikasi native.** Compile di VBE dengan kontrol baru, lalu jalankan fixture di CorelDRAW untuk membaca arah node dan Z-order, menguji reuse, dan memeriksa state dokumen. Periksa hasil potong ulang pada mesin tujuan sebelum memakai mode ini dalam produksi.

## Tahap 2 — Susunan tidak teratur

Bahas kembali konsep Join Line untuk susunan tidak teratur setelah perilaku grid reguler stabil.
