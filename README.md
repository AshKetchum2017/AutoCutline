# AutoCutline

Macro CorelDRAW VBA untuk membuat garis potong horizontal dan vertikal dari bounding box (bbox) rectangle dan objek petak.

## Cara pakai

1. Jalankan macro `AutoCutline` untuk membuka `AutoCutlineMenu`.
2. Pada halaman aktif, pilih setiap petak yang akan diproses. Jika semua petak dipilih sebagai satu group, macro membaca satu bbox untuk seluruh group.
3. Isi **Offset** dalam mm. Nilai awalnya `2`. Masukkan `0` agar ujung garis berhenti tepat di batas bbox. Pecahan dapat ditulis dengan koma atau titik.
4. Pilih **Die A**, **HiDie**, atau **HiKiss**, lalu klik **Process**. Die A terpilih saat form dibuka. Garis potong dibuat sebagai curve terbuka merah pada layer halaman yang aktif, terlihat, dan bisa diedit. Seleksi objek sumber dipulihkan setelah proses.

Garis mengikuti bbox tanpa ketebalan outline objek. Tepi yang segaris dan bersambung menghasilkan satu curve, termasuk saat perpanjangan ujung saling menyentuh. Offset memperpanjang kedua ujung sepanjang arah garis. Posisi garis horizontal atau vertikal tetap mengikuti sisi bbox.

Jika perpanjangan akan masuk ke bagian dalam bbox petak terpilih, ujung garis berhenti di batas bbox terdekat. Pada sambungan T, ujung berhenti tepat di batas petak yang menghalangi. Perpanjangan di perimeter dan yang berjalan sepanjang sisi bbox tetap berlaku selama jalurnya bebas.

Pada grid rapat 6 kolom × 9 baris, HiKiss menghasilkan 17 curve merah. Dari belakang ke depan, 10 garis horizontal diurutkan dari atas ke bawah, diikuti 7 garis vertikal dari kiri ke kanan. Die A menambahkan dua curve hitam. Seluruh hasil berada dalam satu grup perintah Undo.

HiDie memakai geometri garis potong yang sama dengan HiKiss. Urutan potong dan Z-order berjalan dari baris atas ke bawah, dimulai dari kiri ke kanan. Setelah horizontal terakhir, urutan vertikal mulai dari sisi tempat path itu berakhir dan bergerak ke sisi seberang. Path vertikal pertama berjalan dari bawah ke atas.

Segmen segaris dengan celah kurang dari 50% bentang kelompok dapat dilalui searah. Segmen pendek yang berdiri sendiri pada sumbu tetangga dapat disisipkan jika seluruhnya berada di dalam celah. Jika kedua sumbu sama dekat, HiDie mendahulukan sumbu berikutnya sesuai arah urutan. Setiap segmen tetap berupa curve terpisah.

Arah potong berikutnya berbalik setelah total panjang curve dalam satu lintasan melebihi 50% lebar bbox gabungan untuk horizontal, atau 50% tingginya untuk vertikal. Jarak perpindahan di celah dikecualikan dari total. Pada panjang 50% atau kurang, lintasan berikutnya mulai lagi dengan arah yang sama.

**Reverse** (`chkReverse`) aktif hanya pada Die A. Saat kosong, path vertikal berjalan dari atas ke bawah dan segmen atas di kolom yang sama berada di belakang segmen bawah. Saat dicentang, path vertikal berjalan dari bawah ke atas dan segmen bawah berada di belakang segmen atas. Path horizontal berjalan dari kiri ke kanan.

Die A membuat satu garis bantu horizontal di atas bbox seluruh seleksi dan satu garis bantu vertikal di kiri. Keduanya berwarna hitam dan panjangnya 5 mm. Garis horizontal mulai 20 mm dari kiri. Garis vertikal mulai 10 mm dari atas, atau 10 mm dari bawah saat Reverse aktif. Jika bentang terlalu pendek untuk inset tersebut, garis bantu dipusatkan sepanjang sisi itu.

Jarak awal garis bantu ke bbox adalah 5 mm. Untuk offset yang lebih besar, jarak bertambah agar tersisa minimal 3 mm dari batas perpanjangan garis potong. Setiap garis bantu berada di belakang kelompok garis potong searahnya dalam Z-order.

## Pemasangan

Salin kode `src/modules/ACLCutlines.bas` ke standard module `ACLCutlines`. Gunakan kode `src/forms/AutoCutlineMenu.vba` pada UserForm `AutoCutlineMenu` yang sudah ada. Atur properti `(Name)` OptionButton Die A ke `optDieA` di VBE. Gunakan `src/wizard/AutoCutlineWizard.bas` sebagai sumber macro pembuka.

Uji VBE dan CorelDRAW untuk aturan sambungan dan pergantian arah HiDie masih pending.
