SUPPLY & DEMAND SCANNER - ANDROID APP KIT
=========================================
Do hisse hain:
  backend/  = Python server (notebook v5.63 ka scanner + API). Roz scan yahi karta hai.
  app/      = Flutter Android app (Material 3 dark). Sirf results dikhata hai.

STEP 1 - APK banao (GitHub, PC par kuch install nahi)
  1. github.com par naya repo banao, is poore folder ki files upload karo
     (.github, app, backend - teeno).
  2. Repo > Actions > "Build Android APK" > Run workflow.
  3. 5-8 min baad run khol ke artifact "SD_Scanner_APK" download karo.
  4. app-release.apk ko phone mein install karo (Unknown sources allow).

STEP 2 - Server chalao (backend)
  Option A (recommended): chhota VPS (2 GB RAM) + Docker
     cd backend
     docker-compose.yml mein SD_API_TOKEN ko lamba random text karo
     docker compose up -d --build
     Server URL = http://<VPS-IP>:8000  (HTTPS chahiye to Caddy/Nginx laga lo)
  Option B (sirf test): apne PC par
     pip install -r backend/requirements.txt
     cd backend && uvicorn main:app --host 0.0.0.0 --port 8000
     (phone aur PC same WiFi par; URL = http://<PC-IP>:8000)

STEP 3 - App mein
  Dashboard > Settings (gear) > Server URL + API key daalo > Save & test.
  Dashboard par "Run scan" dabao. Pehli scan (Nifty 500, poori history) lambi ho sakti hai;
  cache ban jane ke baad agli scans tez hongi. Scan band hone ya cancel hone par
  cache bachta hai, dobara run karne par wahin se aage badhta hai.
  Nifty 500 list server khud NSE se download karta hai; na mile to purani/sample list use hoti hai.
  Apni list: POST /universe (CSV, column "Symbol").

APP SCREENS
  Dashboard (last scan time, progress, cancel) | Demand Scanner | Supply Scanner
  Stock Search | Stock Detail (Overview, Multi-TF, Chart) | Zone Details (poora score breakdown)
  Watchlist | Settings.  Filters + sorting scanner screens par (filter icon / sort icon).
  Chart: candles, volume, EMA20/50, CMP line, zone bands - band ke tag par tap = zone details.

KNOWN LIMITS (sach-sach)
  - Scanner logic notebook v5.63 ka hai, bina badle. Backend ka parse/API real flow nsynthetic data par test hua.
    Yahoo ka real data aur Flutter app ka compile/run yahan test nahi ho paya (sandbox mein internet/Flutter nahi).
    Agar GitHub build mein error aaye to log ka text bhejo, fix kar dunga.
  - Demand sheets mein DBR/RBR pattern ka column nahi hai, isliye Demand rows par pattern blank rehta hai
    (Supply rows par RBD/DBD dikhta hai).
  - Grade = notebook ka ERC grade (A+, A Gap-Up, A Single ERC, B). C aur 1H timeframe abhi nahi (pending decisions).
  - Chart mein D/W/M/Q hai; H/Y chart abhi nahi. Zone band left edge se ya leg-out date se shuru hota hai.
  - Yahoo unofficial hai: sirf apne personal use ke liye.
