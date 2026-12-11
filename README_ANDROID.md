# Panduan Build Aplikasi Android (Capacitor)
1. Pastikan Node.js dan Android Studio sudah terpasang di PC.
2. Di folder proyek ini, jalankan:
   npm init -y
   npm install @capacitor/core @capacitor/cli @capacitor/android
   npx cap init "SIP-Porprov Sidoarjo" "id.or.konisidoarjo.porprov" --web-dir .
   npx cap add android
3. Sebelum build APK offline penuh, unduh file Tailwind, Chart.js, dan Lucide ke folder assets/ dan ubah tag <script> di index.html agar mengarah ke file lokal tersebut.
4. Jalankan `npx cap open android`, lalu di Android Studio pilih Build > Build APK(s).
