# AutoCutline

AutoCutline adalah macro VBA untuk CorelDRAW 2024 yang membuat garis potong horizontal dan vertikal dari tepi **bounding box** (bbox) petak terpilih. Geometri dasar menggabungkan tepi yang segaris dan tersambung serta memakai satu garis untuk sisi yang dipakai bersama.

> **Status pengembangan dan uji coba.** Die A, HiDie, HiKiss, dan Kiss A tersedia untuk dicoba. Gunakan salinan dokumen untuk memeriksa sambungan T, arah dan urutan potong HiDie, serta hasil Join Line sebelum dipakai di mesin.

## Cara Pakai

1. Buka `AutoCutlineMenu`. Aktifkan layer halaman biasa yang terlihat dan dapat diedit sebagai tujuan garis potong. Layer non-printable juga dapat dipakai untuk draf.
2. Pilih petak yang ingin diproses. Satu objek atau group artwork biasa dihitung sebagai **satu petak**. Untuk menghasilkan garis di antara petak dalam satu group biasa, pilih anggota petaknya secara langsung. Macro membaca petak di dalam group **AutoCutline - Target** dan melewati group **AutoCutline - Cutline**.
3. Pilih mode, lalu isi **Offset** (`txbOffset`) dalam mm. Nilai awal **2 mm**, atau **0 mm** saat **Join Line** diaktifkan pertama kali. Offset harus nonnegatif. Gunakan koma atau titik untuk desimal, misalnya `2,5` atau `2.5`.
4. Klik **Process** (`cmdProcess`). Setelah berhasil, form menutup dan group Cutline terpilih untuk diperiksa. **Close** (`cmdClose`) menutup form secara manual.

Contoh: **grid rapat 6 kolom × 9 baris**, dengan tiap petak dipilih terpisah, menghasilkan **17 garis potong**: 10 horizontal dan 7 vertikal. Die A memakai susunan garis yang sama dan menambahkan dua garis bantu.

## Mode Pemotongan

| Mode | Kontrol | Perilaku |
| --- | --- | --- |
| **Die A** | `optDieA` | Mode awal. Membuat garis potong dan dua garis bantu; **Reverse** tersedia. |
| **HiDie** | `optHiDie` | Membuat garis potong tanpa garis bantu; arah dan Z-order mengikuti lintasan HiDie. |
| **HiKiss** | `optHiKiss` | Membuat garis potong tanpa garis bantu dengan urutan dasar. |
| **Kiss A** | `optKissA` | Memakai geometri dan urutan dasar HiKiss saat **Join Line** dimatikan. Dengan **Join Line**, grid reguler dipotong dalam dua lintasan zigzag. |

Pada Die A dan HiKiss, urutan dasar dari belakang ke depan adalah **horizontal dari atas ke bawah, lalu vertikal dari kiri ke kanan**. Path horizontal bergerak ke kanan dan path vertikal ke bawah. **Reverse** (`chkReverse`) hanya berlaku pada Die A: path vertikal bergerak ke atas dan urutan segmen dalam tiap kolom dibalik. Urutan antarkolom dan arah horizontal tetap.

### Garis Bantu Die A

Kedua garis bantu panjangnya **5 mm** dan memakai bbox gabungan seluruh petak sebagai acuan:

| Garis bantu | Posisi dan arah |
| --- | --- |
| Horizontal | Di atas susunan, mulai **20 mm dari sisi kiri**, mengarah ke kanan. |
| Vertikal | Di kiri susunan, mulai **10 mm dari sisi atas**, mengarah ke bawah. Dengan **Reverse**, mulai **10 mm dari sisi bawah**, mengarah ke atas. |

Jika inset dan garis 5 mm tidak muat sepanjang sisi, garis bantu dipusatkan pada sisi itu. Jarak tegak lurus dari bbox adalah **maksimum dari 3 mm dan (Offset + 1 mm)**: Offset 2 mm memberi jarak 3 mm; Offset 4 mm memberi jarak 5 mm. Tiap garis bantu berada di belakang garis potong yang searah dengannya.

### Lintasan HiDie

HiDie memakai geometri potong yang sama dengan HiKiss. Macro menata ulang curve dan arah path untuk mengurangi jarak perpindahan antargaris:

- Lintasan dimulai dari horizontal paling atas, dari kiri ke kanan. Segmen segaris dengan celah yang cukup pendek dapat dilalui searah. Arah lintasan berikutnya berbalik jika panjang potong searah melampaui **50% lebar bbox gabungan** untuk horizontal atau **50% tingginya** untuk vertikal. Hitungan ini mencakup segmen sisipan dan tidak mencakup perpindahan melintasi celah; perbandingan memakai toleransi 0,001 mm.
- Segmen pendek dapat disisipkan pada celah atau di dekat ujung lintasan tetangga, termasuk pada undakan tepi. Untuk vertikal, dua bagian kolom yang bisa dilalui searah dapat menjadi satu lintasan acuan; segmen pendek yang cocok bisa dipotong sebelum atau sesudahnya. Semua segmen hasil tetap berupa **curve terpisah**.
- Path vertikal pertama mengarah ke atas. Macro mengutamakan sisi ujung horizontal terakhir. Sisi seberang dapat dipilih bila titik masuknya setara atau lebih dekat dan total perpindahan antargaris lebih pendek. Jika skor setara, kandidat yang dinilai lebih dulu dipertahankan.

HiDie memeriksa agar setiap segmen masuk tepat satu kali sebelum menulis hasil. Pemilihan rute membandingkan kandidat terbatas berdasarkan jarak geometris. Periksa apakah alur ekspor dan software cutting mengikuti arah path dan Z-order CorelDRAW seperti yang diharapkan.

### Join Line pada Kiss A

Aktifkan **Join Line** (`chkJoinLine`) untuk grid persegi panjang yang penuh, dengan petak seragam tanpa gutter. Satu petak, satu baris, atau satu kolom juga didukung. Jika susunan berada di luar cakupan, Process menampilkan pesan dan mempertahankan form serta seleksi. Matikan Join Line untuk memprosesnya dengan lintasan dasar.

Curve horizontal mulai dari kanan bawah dan bergerak zigzag ke atas. Curve vertikal mulai dari titik akhir curve horizontal dan bergerak zigzag ke sisi seberang. Pada Offset 0 mm, beberapa bagian tepi dilalui dua kali. Pada Offset positif, perpanjangan garis membawa sambungan ke luar grid dan sambungan berbentuk L mempertemukan kedua curve. Form menyimpan nilai Offset biasa dan Offset Join Line selama form terbuka.

## Bounding Box dan Offset

- **Batas petak** memakai bbox sejajar sumbu halaman tanpa ketebalan outline. Kurva bebas, objek berotasi, dan group artwork tetap dibaca sebagai bbox; macro tidak mengikuti kontur aslinya. Bbox tanpa luas dilewati.
- **Tepi bersama** digabung dengan toleransi **0,001 mm**. Bbox yang berdampingan atau berimpit dalam toleransi boleh diproses. Jika bbox berbeda saling menutupi pada kedua sumbu di luar toleransi, Process ditolak meski kontur artwork terlihat terpisah.
- **Offset** memperpanjang kedua ujung sepanjang arah garis. Pada sambungan T, perpanjangan berhenti di batas bbox petak terpilih terdekat jika jalurnya akan masuk ke dalam petak itu. Perpanjangan yang bergerak di ruang bebas atau sepanjang sisi bbox tetap tersedia. Segmen segaris yang menyentuh atau bertumpuk dapat bergabung setelah perpanjangan. Untuk dua ujung yang mencapai panjang offset penuh, selisih pembulatan hingga **0,000001 mm** juga dianggap menyentuh.

Pembatasan offset memakai bbox petak terpilih. Artwork di luar selection tidak dianggap sebagai penghalang.

## Group Hasil, Process Ulang, dan Undo

Garis potong dan garis bantu Die A adalah **curve terbuka** pada group **AutoCutline - Cutline**. Semuanya memakai outline solid **CMYK `0, 100, 100, 0`**, lebar **0,0762 mm**, ujung datar, tanpa fill dan tanpa arrowhead. Anggota group mempertahankan urutan potong dalam Z-order.

Macro membuat **AutoCutline - Target** bila sedikitnya dua objek tingkat atas yang tidak terkunci membentuk satu blok berurutan di tumpukan layer sumber yang sama, pada halaman tujuan. Layer sumber harus terlihat dan dapat diedit. Group menempati posisi blok asal, termasuk bila layer sumber berbeda dari layer Cutline. Macro mengembalikan layer aktif setelah grouping. Jika syarat tidak terpenuhi, struktur target dipertahankan; memilih group Target bersama petak tambahan juga tidak membungkusnya lagi. Peran Target/Cutline dikenali dari properti objek, sehingga nama tampilan group dapat diganti.

Sebelum menggambar, Process memeriksa group Cutline bertanda pada halaman aktif, termasuk di dalam group biasa. Cutline di dalam PowerClip berada di luar cakupan pemeriksaan ini.

| Kondisi | Perilaku Process |
| --- | --- |
| Satu group tingkat atas cocok, terlihat, dan dapat diedit | Memakai group tersebut. Pesan reuse menunjukkan apakah hasil berada pada layer printable atau layer draf non-printable. Kecocokan mencakup bentuk, arah node, Z-order, fill, dan outline. Group dengan metadata mode juga harus cocok dengan target, mode, dan status Join Line. |
| Group cocok berada di dalam group lain | Berhenti. Periksa group pembungkus sebelum Process ulang. |
| Group atau layer yang cocok tersembunyi atau terkunci, atau terdapat lebih dari satu group yang cocok | Berhenti. Periksa visibilitas, kunci group dan layer, atau duplikasi hasil. |
| Himpunan petak yang sama punya group bertanda dengan hasil berbeda | Berhenti. Periksa group yang terkait, misalnya setelah mengubah Offset, mode, atau curve hasil. Hubungan memakai `StaticID` petak; urutan klik tidak mengubah kuncinya. |
| Rencana garis bertumpuk segaris dengan group Cutline lain di luar toleransi **0,001 mm** | Berhenti, termasuk bila kedua pilihan hanya berbagi sebagian jalur. Pemeriksaan mencakup garis lurus horizontal/vertikal pada group bertanda, termasuk yang tersembunyi atau non-printable. Persilangan atau sambungan T yang bertemu di satu titik tetap boleh. |

Jika Process menulis hasil, pembuatan garis dan grouping berada dalam **satu langkah Undo**. Setelah sukses, hanya group **AutoCutline - Cutline** yang terpilih dan form menutup otomatis. Ini berlaku juga saat group yang cocok dipakai ulang. Penolakan sebelum penulisan mempertahankan seleksi. Jika penulisan gagal, macro mencoba membatalkan perubahan dan memulihkan seleksi. Periksa dokumen bila pesan menyebut pemulihan belum lengkap.

## Pemasangan dari Source

Repo menyediakan tiga standard module dan kode UserForm untuk **CorelDRAW 2024 dengan VBA**. Layout `.frm/.frx`, paket `.gms` siap pakai, dan macro pembuka tidak disertakan.

1. Masukkan kode ketiga standard module ke project yang sama di editor VBA. Samakan nama modul dengan nama file. [ACLCutlines.bas](src/modules/ACLCutlines.bas), [ACLHiDiePlanner.bas](src/modules/ACLHiDiePlanner.bas), dan [ACLKissAPlanner.bas](src/modules/ACLKissAPlanner.bas).
2. Buat atau gunakan UserForm bernama `AutoCutlineMenu`, lalu masukkan kode [AutoCutlineMenu.vba](src/forms/AutoCutlineMenu.vba).
3. Siapkan kontrol berikut. Letakkan keempat OptionButton dalam grup yang sama.

   | Tipe | `(Name)` | Caption atau fungsi |
   | --- | --- | --- |
   | TextBox | `txbOffset` | Offset dalam mm; nilai awal diisi oleh kode. |
   | OptionButton | `optDieA` | Die A |
   | OptionButton | `optHiDie` | HiDie |
   | OptionButton | `optHiKiss` | HiKiss |
   | OptionButton | `optKissA` | Kiss A |
   | CheckBox | `chkReverse` | Reverse |
   | CheckBox | `chkJoinLine` | Join Line |
   | CommandButton | `cmdProcess` | Process |
   | CommandButton | `cmdClose` | Close |

4. Buat prosedur pembuka seperti contoh ini pada standard module agar objek tetap bisa dipilih saat form terbuka:

   ```vb
   Public Sub OpenAutoCutline()
       AutoCutlineMenu.Show vbModeless
   End Sub
   ```

Kompilasi project di editor VBA, lalu jalankan prosedur pembuka tersebut.

Baca [Preferensi dan Metode](docs/preferensi-dan-metode.md) untuk detail planner, grouping, dan validasi. Tahapan perbaikan dan fixture regresi tersedia di [Roadmap Perbaikan](docs/roadmap-perbaikan.md). Riwayat perubahan ada di [Changelog.log](Changelog.log).

## Lisensi dan Masukan

Project ini menggunakan **MIT License**; lihat [LICENSE](LICENSE).

Source boleh dipelajari dan dikembangkan, dan issue/feedback tentang bug, edge case, CorelDRAW API, architecture, atau improvement sangat dihargai.
