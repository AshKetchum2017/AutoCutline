# AutoCutline

AutoCutline adalah macro VBA untuk CorelDRAW 2024 yang membuat garis potong horizontal dan vertikal dari sisi **bounding box (bbox)** petak yang dipilih. Saat beberapa petak berbagi tepi, AutoCutline menggabungkan garis yang segaris dan tersambung agar tepi bersama cukup diwakili satu garis.

> **Status: belum selesai, masih dalam tahap pengembangan dan uji coba.** Die A, HiDie, dan HiKiss tersedia untuk dicoba. Periksa hasil pada salinan dokumen, terutama sambungan T serta urutan dan arah path HiDie, sebelum memakai hasilnya untuk produksi.

## Cara Pakai

1. Buka `AutoCutlineMenu` dan aktifkan layer halaman biasa yang terlihat serta bisa diedit.
2. Pilih setiap petak atau pilih group **AutoCutline - Target** dari proses sebelumnya. Group biasa dihitung sebagai satu petak. Untuk membaca banyak petak di dalam group biasa, pilih anggota petaknya langsung. Group **AutoCutline - Cutline** dilewati saat membaca target.
3. Isi **Offset** (`txbOffset`) dalam mm. Nilai awalnya **2 mm**; isi `0` untuk memakai tepi bbox tanpa perpanjangan. Nilai harus nonnegatif dan boleh memakai koma atau titik desimal, misalnya `2,5` atau `2.5`.
4. Pilih mode dan klik **Process** (`cmdProcess`). Periksa curve yang dibuat pada layer aktif. **Close** (`cmdClose`) menutup form.

## Mode Pemotongan

| Mode | Kontrol | Hasil dan urutan |
| --- | --- | --- |
| **Die A** | `optDieA` | Mode awal. Membuat garis potong dan dua garis bantu. Mendukung **Reverse** untuk jalur vertikal. |
| **HiDie** | `optHiDie` | Membuat garis potong tanpa garis bantu. Arah dan urutan segmen mengikuti aturan lintasan HiDie. |
| **HiKiss** | `optHiKiss` | Membuat garis potong tanpa garis bantu. Dari belakang ke depan, garis horizontal diurutkan dari atas ke bawah, lalu garis vertikal dari kiri ke kanan. |

Pada **Die A** dan **HiKiss**, path horizontal berjalan dari kiri ke kanan dan path vertikal dari atas ke bawah. **Reverse** (`chkReverse`) hanya berlaku pada Die A: arah path vertikal menjadi dari bawah ke atas, dan segmen dalam kolom yang sama diurutkan dari bawah ke atas dalam Z-order belakang ke depan. Urutan antarkolom serta arah horizontal tetap.

### Garis Bantu Die A

Die A membuat dua garis bantu, masing-masing sepanjang **5 mm**, berdasarkan bbox gabungan selection:

| Garis bantu | Posisi |
| --- | --- |
| Horizontal | Di atas susunan, mulai **20 mm dari kiri**. |
| Vertikal | Di kiri susunan, mulai **10 mm dari atas**. Dengan **Reverse**, mulai **10 mm dari bawah** dan mengarah ke atas. |

Jika panjang sisi tidak cukup untuk inset dan garis 5 mm, garis bantu dipusatkan sepanjang sisi tersebut. Jarak garis bantu dari bbox adalah nilai terbesar antara **3 mm** dan **Offset + 1 mm**. Dalam Z-order, tiap garis bantu berada di belakang kelompok garis potong yang searah dengannya.

### Arah Path HiDie

HiDie memakai geometri garis potong yang sama dengan HiKiss. Bedanya ada pada arah path dan urutan curve dalam Z-order:

1. Lintasan horizontal dimulai dari baris paling atas dengan arah kiri ke kanan. Segmen yang segaris dapat diteruskan searah jika celahnya kurang dari separuh lebar bbox gabungan untuk horizontal atau separuh tingginya untuk vertikal.
2. Segmen tunggal dari sumbu tetangga dapat disisipkan jika seluruh segmen muat di celah dan jarak antarsumbunya kurang dari separuh bentang pada arah melintang. Segmen di sumbu terluar tetap pada urutan lintasannya. Jika kedua tetangga sama dekat, HiDie mendahulukan sumbu berikutnya menurut arah sweep. Pada awal sweep horizontal maupun vertikal, dua segmen pendek yang mengikuti undakan tepi dapat disisipkan searah di antara dua bagian garis terluar jika rute lebih pendek. Setiap sisipan tetap berupa curve terpisah.
3. Arah lintasan berikutnya berbalik jika total panjang curve yang dilalui melebihi **50% lebar bbox gabungan** untuk horizontal atau **50% tinggi bbox gabungan** untuk vertikal, dengan toleransi numerik **0,001 mm**. Panjang perpindahan di celah tidak dihitung.
4. Setelah sweep horizontal selesai, HiDie mengutamakan sisi tempat path horizontal terakhir berakhir. Sisi lain dapat dipilih jika titik awalnya sama dekat atau lebih dekat dan total perpindahan lebih pendek. Path vertikal pertama berjalan dari bawah ke atas.
5. Segmen pendek yang berada dekat ujung garis panjang dapat dilalui sebelum atau sesudah garis itu, searah dengan path-nya. Untuk segmen horizontal pendek yang sejajar dengan ujung dua baris panjang, HiDie membandingkan rute yang menyambungkannya ke baris atas atau bawah. Jika kedua baris sama dekat dan menghasilkan jarak perpindahan yang setara, HiDie mengutamakan baris bawah. Segmen pendek juga bisa dipindah sesudah dua potongan searah di baris atau kolom berikutnya jika total perpindahan berkurang. Segmen pendek tetap berupa curve terpisah.
6. Pada sweep vertikal, dua bagian kolom yang diteruskan searah dapat menjadi satu lintasan untuk penempatan sambungan ujung. Jika dua segmen pendek satu kolom sejajar dengan kedua ujung lintasan panjang di sebelahnya, HiDie dapat memotongnya sebelum dan sesudah lintasan tersebut.

Macro menata arah curve dan Z-order di CorelDRAW. Urutan yang dipakai mesin atau software cutting perlu diperiksa pada alur ekspor dan produksi yang digunakan.

Sebelum membuat kurva, HiDie memeriksa bahwa setiap segmen yang direncanakan masuk ke urutan potong tepat satu kali. Jika urutan tidak lengkap atau tidak valid, Process berhenti sebelum membuat hasil.

Jika tersedia dua attachment yang memenuhi syarat, HiDie dapat membandingkan alternatifnya berdasarkan total jarak perpindahan antar-curve. Saat total setara, urutan biasa diutamakan.

## Aturan Garis dan Offset

- **Acuan petak:** bbox sejajar sumbu halaman, tanpa ketebalan outline objek sumber. Macro tidak mengikuti kontur asli atau sudut objek yang diputar. Objek dengan bbox tanpa luas dilewati.
- **Penggabungan:** tepi yang segaris dan bersentuhan atau bertumpuk digabung dengan toleransi **0,001 mm**. Setelah offset diterapkan, segmen segaris yang ujungnya benar-benar bertemu atau bertumpuk dapat bergabung lagi.
- **Perpanjangan:** Offset menambah panjang di kedua ujung sepanjang arah garis. Garis tetap berada pada sumbu tepi bbox; Offset tidak menggeser garis menjauhi petak.
- **Sambungan T:** jika perpanjangan akan masuk ke bagian dalam bbox petak terpilih, ujungnya berhenti di batas terdekat. Pemeriksaan ini hanya membatasi perpanjangan, tidak memperbaiki tumpang tindih pada petak sumber atau menghindari objek yang tidak dipilih.
- **Overlap sumber:** bbox yang berbagi tepi atau berimpit dalam toleransi **0,001 mm** boleh diproses. Tumpang tindih lainnya yang melebihi toleransi pada kedua sumbu menghentikan Process sebelum garis dibuat.

Sebagai contoh, grid rapat **6 kolom × 9 baris** dengan setiap petak dipilih terpisah menghasilkan **17 garis potong**: 10 horizontal dan 7 vertikal. Die A menambahkan dua garis bantu.

## Hasil dan Undo

Garis potong dan garis bantu Die A dibuat sebagai **curve terbuka** pada layer halaman aktif. Semuanya memakai outline **CMYK `0, 100, 100, 0`**, solid **0,0762 mm**, ujung datar, tanpa fill dan tanpa arrowhead. Master layer, layer khusus, dan layer yang tersembunyi atau tidak dapat diedit tidak dipakai sebagai tujuan.

Process membuat group **AutoCutline - Cutline** dengan urutan curve sesuai Z-order potong. Bila target merupakan satu blok objek tingkat atas yang berurutan pada layer yang sama, Process juga membuat group **AutoCutline - Target** di posisi tumpukan yang sama dan memilih group tersebut. Target yang diselingi objek lain, tersebar di beberapa layer, atau berada di dalam group mempertahankan struktur awal. Group Target buatan macro dapat dipilih kembali untuk membaca petak di dalamnya. Jika dipilih bersama petak baru, keduanya diproses tanpa dibungkus lagi dalam group Target baru.

Hasil dan pengelompokan satu Process berada dalam **satu langkah Undo**. Seleksi dikosongkan setelah Process berhasil. Jika halaman sudah memiliki satu group Cutline AutoCutline dengan bentuk, urutan, arah, dan outline yang sesuai, Process memakai hasil itu dan mengosongkan seleksi. Group dan layer-nya harus terlihat, dan layer harus bisa dicetak. Jika hasil yang terkait dengan himpunan target yang sama berbeda atau hasil yang cocok belum tersedia untuk produksi, Process berhenti agar hasil lama bisa diperiksa.

Process juga berhenti jika garis horizontal atau vertikal yang direncanakan bertumpuk sepanjang lebih dari **0,001 mm** dengan garis dari group Cutline AutoCutline lain pada halaman aktif. Ini berlaku untuk pilihan target berbeda yang berbagi sebagian jalur potong. Pertemuan di satu titik seperti persilangan dan sambungan T tetap diizinkan.

Jika penulisan gagal, macro mencoba membatalkan perubahan proses tersebut. Periksa dokumen jika macro melaporkan pembersihan yang belum lengkap. Alasan desain dan batas tiap pemeriksaan dijelaskan di [Preferensi dan Metode](docs/preferensi-dan-metode.md).

## Pemasangan dari Source

Repo menyediakan source modul dan kode UserForm untuk **CorelDRAW 2024 dengan VBA**. Layout `.frm/.frx`, paket `.gms` siap pakai, dan macro pembuka tidak disertakan.

1. Di editor VBA CorelDRAW, masukkan kode [ACLCutlines.bas](src/modules/ACLCutlines.bas) ke standard module bernama `ACLCutlines`.
2. Buat atau gunakan UserForm bernama `AutoCutlineMenu`, lalu masukkan kode [AutoCutlineMenu.vba](src/forms/AutoCutlineMenu.vba) ke modul kode form.
3. Siapkan kontrol berikut. Letakkan ketiga OptionButton dalam grup yang sama agar hanya satu mode dapat dipilih.

| Tipe | `(Name)` | Label atau fungsi |
| --- | --- | --- |
| TextBox | `txbOffset` | Offset dalam mm; nilai awal `2` diisi oleh kode. |
| OptionButton | `optDieA` | Die A |
| OptionButton | `optHiDie` | HiDie |
| OptionButton | `optHiKiss` | HiKiss |
| CheckBox | `chkReverse` | Reverse |
| CommandButton | `cmdProcess` | Process |
| CommandButton | `cmdClose` | Close |

Untuk membuka form sambil tetap bisa memilih objek di dokumen, buat prosedur pembuka seperti contoh berikut pada standard module:

```vb
Public Sub OpenAutoCutline()
    AutoCutlineMenu.Show vbModeless
End Sub
```

Kompilasi project di editor VBA, lalu jalankan prosedur pembuka tersebut. Riwayat pengembangan tersedia di [Changelog.log](Changelog.log).

## Lisensi dan Masukan

Project ini menggunakan **MIT License**; lihat [LICENSE](LICENSE).

Source boleh dipelajari dan dikembangkan, dan issue/feedback tentang bug, edge case, CorelDRAW API, architecture, atau improvement sangat dihargai.
