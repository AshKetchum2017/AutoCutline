# Roadmap Kiss A AutoCutline

Kiss A menambahkan pilihan **Join Line** untuk menyambungkan garis potong menjadi lintasan kontinu. Saat Join Line dimatikan, Kiss A menggunakan perilaku HiKiss, termasuk Offset, arah path, Z-order, dan reuse Cutline.

## Tahap 1 — Grid reguler

- Hubungkan `optKissA` dan `chkJoinLine` ke Process. Checkbox aktif hanya ketika Kiss A dipilih dan kosong saat form dibuka.
- Mulai Join Line dengan Offset **0 mm** dan izinkan operator mengubahnya melalui `txbOffset`. Pulihkan Offset biasa saat operator mematikan Join Line atau berpindah mode.
- Deteksi grid persegi panjang yang terisi penuh dari bbox target. Petak berukuran seragam dan saling menempel dalam toleransi geometri yang berlaku. Periksa isi setiap posisi grid agar lubang, gutter, dan susunan bergeser tidak dianggap grid penuh.
- Jika susunan berada di luar cakupan grid reguler, tampilkan pesan dan hentikan Process sebelum dokumen berubah. Pertahankan pilihan target dan form agar operator dapat mematikan Join Line untuk memakai perilaku HiKiss.
- Rencanakan dua curve terbuka, masing-masing dengan satu subpath. Lintasan horizontal berada di belakang lintasan vertikal dalam group Cutline. Mulai dari sudut kanan bawah, potong baris pertama dari kanan ke kiri, lalu zigzag ke atas. Mulai lintasan vertikal tepat di ujung lintasan horizontal, dari sisi yang dicapai pada baris terakhir. Potong kolom pertama dari atas ke bawah, lalu zigzag menuju sisi seberang.
- Pada Offset 0 mm, sambungkan garis yang bersebelahan tepat di tepi luar grid dengan belokan 90°. Izinkan potong ulang pada tepi yang dipakai sebagai sambungan. Pola ini mengikuti keluaran S-cut yang digunakan pada mesin tujuan.
- Gunakan geometri dasar dari `ACLCutlines` dan rencanakan arah serta sambungan sebelum dokumen berubah. Pertahankan outline CMYK `0,100,100,0`, grouping yang menjaga Z-order target, satu langkah Undo, seleksi Cutline, dan penutupan form setelah Process berhasil. [Preferensi dan Metode](preferensi-dan-metode.md).

### Geometri untuk Offset positif

Perpanjang kedua ujung setiap garis utama sesuai Offset dan tempatkan sambungan di antara ujung yang sudah diperpanjang. Tambahkan dua segmen lurus berbentuk L pada akhir lintasan horizontal, melalui sudut luar grid menuju titik awal lintasan vertikal. Setiap kaki L sepanjang Offset. Aturan ini menjaga ujung kedua curve tetap bertemu dan menempatkan sambungan di luar area petak.

### Reuse dan proteksi cutline

Pemeriksaan reuse saat ini mengharapkan satu segmen lurus per curve. Untuk Kiss A dengan Join Line aktif, periksa jumlah dan urutan curve, subpath terbuka, urutan simpul dan arah, jenis segmen, serta gaya outline dan fill pada hasil aktual. Pertahankan aturan layer dan group pembungkus yang berlaku.

Perluas pemeriksaan overlap antargroup agar membaca setiap segmen lurus pada curve majemuk dan membandingkannya dengan setiap segmen yang direncanakan. Periksa kedua arah kompatibilitas, yaitu Cutline lama berupa garis individual dengan rencana gabungan dan Cutline gabungan lama dengan rencana garis individual. Gunakan aturan konflik target yang sudah ada saat mengganti Join Line pada target yang sama.

### Kriteria penerimaan

- **Fixture S-cut.** Buat 6 kolom × 9 baris petak 50 × 50 mm tanpa gutter. Hasil berisi 19 segmen pada curve horizontal dan 13 pada curve vertikal, dengan 17 garis potong utama dan 15 sambungan. Perpindahan geometris antarlintasan 0 mm. Panjang nominal 6.900 mm, termasuk 750 mm yang dipotong ulang di tepi. Ulangi dalam dokumen mm dan inci. Gunakan jumlah baris genap pada fixture lain untuk memastikan awal vertikal berpindah ke kiri.
- **Offset.** Pastikan `txbOffset` menampilkan 0 mm saat Join Line diaktifkan pertama kali, menerima nilai positif, dan memulihkan Offset biasa saat Join Line dimatikan. Jalankan fixture S-cut dengan Offset 2 mm. Periksa bahwa setiap garis utama memanjang 2 mm di kedua ujung, sambungan berada 2 mm di luar tepi, dan dua kaki L masing-masing 2 mm membawa ujung curve horizontal tepat ke awal curve vertikal.
- **Cakupan.** Periksa grid dengan petak hilang, ukuran petak berbeda, dan gutter. Pastikan pesan muncul, dokumen tidak berubah, dan seleksi serta form tetap tersedia.
- **Process ulang.** Pilih ulang hasil yang identik. Pastikan perubahan arah, simpul, atau Z-order pada hasil lama terdeteksi. Periksa peralihan antara hasil gabungan dan garis individual serta irisan positif pada target yang sebagian sama.
- **Regresi dan pemulihan.** Bandingkan Kiss A tanpa Join Line dengan HiKiss pada Offset nol dan positif. Jalankan regresi HiDie dan Die A jika penulisan atau preflight bersama berubah. Periksa Undo, kemampuan memulihkan seleksi jika penulisan gagal, seleksi hasil sukses, dan penutupan form.
- **Verifikasi native.** Compile di VBE dengan kontrol baru, lalu jalankan fixture di CorelDRAW untuk membaca arah node dan Z-order, menguji reuse, dan memeriksa state dokumen. Periksa hasil potong ulang pada mesin tujuan sebelum memakai mode ini dalam produksi.

## Tahap 2 — Susunan tidak teratur

Bahas kembali konsep Join Line untuk susunan tidak teratur setelah perilaku grid reguler stabil.
