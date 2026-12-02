STOCK PORTFOLIO TRACKER PRO v2
==============================
Files (keep them in ONE folder, together with your old portfolio.xlsx):
  stock_tracker_pro.py   the app (window)
  tracker_core.py        calculations + Excel storage
  report_pdf.py          PDF statement
  test_core.py           unit tests   (py -m unittest test_core -v)
  make_icon.py / icon.ico / build_exe.bat   desktop icon + .exe

Install once:   py -m pip install customtkinter openpyxl reportlab
Optional:       py -m pip install yfinance      (online prices)
Run:            py stock_tracker_pro.py

Your old portfolio.xlsx works as is. On first start the app adds the new
"Fees" column to Transactions, a "Prices" sheet and a "Gold" sheet. A backup is made every start.

v2.1: Clouds interest now compounds DAILY (a deposit earns from the next day).
      New Gold page (grams, avg cost, price/gram in the page header) and Grand Total / True Profit on the dashboard.
      Tag a Cash Box trade with GOLD in its Notes to count it as Gold in Analytics > Asset allocation.

Desktop icon without VS Code:  double-click build_exe.bat, then send
"dist\Portfolio PRO\Portfolio PRO.exe" to the Desktop as a shortcut.
(Or make a shortcut to  pythonw stock_tracker_pro.py  and pick icon.ico.)

v2.2: ONLINE PRICES  (Settings > Online price source)
  Sources: Yahoo Finance, Stooq, Custom URL, Mubasher, Egyptian Exchange (EGX), THNDR.
  Fetch online (Prices page) updates what you tick: Stocks, Cash Box, Gold.  Gold page has its own Fetch button.
  "If a stock is not found, try ..." = a second source used only for symbols the first one missed.
  Mubasher / EGX / THNDR: paste the address of a page or data feed that shows ONE stock, put {symbol} where
  the symbol goes, type the symbol and the price you see on that page, press Auto-detect, then Test stock and
  Save source.  (If the page builds prices with JavaScript, use the JSON feed address from your browser's
  Network tab instead.)
  GOLD: 24k / 21k / 18k price per gram, each editable on the Gold page. Empty boxes are derived
  (21k = 24k x 21/24). "Karat I hold" picks the price used for market value.

v2.3: every GOLD trade now has a Karat (24 / 21 / 18). Each karat is its own pool: separate average cost,
      separate "can't sell more than you hold" check, separate realized P/L, and each is valued at the price
      of its own karat (Gold page > Holdings by karat). Old gold rows without a karat are set to your
      "Default karat" (Settings or Gold page) the first time the app starts.

v3.0: iPad / phone version - see README_MOBILE.txt  (run_mobile.bat, mobile_server.py, web\ folder).

v4.0: INDEPENDENT iPad APP + SYNC (laptop can be OFF) - see README_IPAD.txt
      ipad_app\ folder (the iPad app), Settings > "iPad sync (Dropbox)" on the laptop,
      sidebar button "Sync with iPad". Same data, same calculations (the iPad runs your own Python code).

v4.1: * PAID FOR HELD: Dashboard, Portfolio (KPIs + TOTAL row), Gold page and iPad show what you paid for the
        shares / fund units / grams you STILL HOLD (stocks, cash box, gold, and the total).
      * FULL NAMES: type COMI -> "Commercial International Bank (CIB)" fills in by itself in the trade form
        (a built-in list of common EGX tickers + your own). Unknown symbol? type the name once, it is remembered
        and synced to the iPad. Sidebar > "Securities list" to add, rename or paste many names at once.
      * NEWS (sidebar): headlines for every stock and Cash Box fund you still hold, limited to the sites in
        Settings > "News sites" (default: mubasher.info, egx.com.eg for stocks; snduk.com, mubasher.info for funds).
        "Open in browser" shows the full news search. On the iPad: More > News.
      * PRICES: Settings > Online price source now has "Cash Box prices from" and "Gold prices from"
        (e.g. Stocks = EGX/Mubasher, Cash Box = your fund page, Gold = Yahoo).
        TABLE PAGES: if a page lists MANY stocks/funds, paste its address WITHOUT {symbol}; the app finds each symbol.
      * ONE CLICK: sidebar "Update all prices" (stocks + cash box + gold, then iPad sync).
        Tick "Update everything automatically when the app starts" in Settings to not press anything.

HOW TO FIND THE PRICE ADDRESS OF A SITE THAT LOADS WITH JAVASCRIPT (Rubix/Mubasher, SNDUK, EGX)
  1. On the laptop open the page that shows the prices in Chrome. Press F12 > Network > "Fetch/XHR". Reload (F5).
  2. Click the entries until the Preview shows a list with your stock/fund names and prices. Right-click it >
     Copy > Copy URL.
  3. In the app: Settings > Online price source > pick Custom (or Mubasher / EGX / THNDR) > paste the URL.
     If the URL is for ONE stock, put {symbol} in it. If it lists many, leave {symbol} out.
  4. Format = json. Leave Path empty (table mode finds the price field) and press "Test stock".
     If the wrong number is picked, type the field name in Path (e.g. lastPrice).
  5. Save source. Repeat with a second source (e.g. Custom for funds) and choose it under "Cash Box prices from".
  If a site refuses automatic reading (login, blocking), type prices by hand or use Yahoo for it.

v4.2: PRICES > "Connect a site" (new button). Pick Rubix / EGX / SNDUK / Mubasher, say Stocks or Cash Box,
      press "Find and connect". The app opens the site, reads the JavaScript the page loads, finds the data
      address that lists YOUR stocks/funds (matching by symbol or by full name), checks the prices and saves it.
      Stocks missing on that site still come from Yahoo (fallback) and Gold stays on Yahoo.
      If it cannot find it, it writes site_report.txt next to the app - send me that file.
      The News page now loads the headlines by itself when you open it.

v4.3: SECURITIES LIST > "All EGX stocks" and "All SNDUK funds" download the full lists into your Securities list
      (your own typed names are never overwritten). They then appear in the trade form's Stock box.
      NEWS now searches by the FULL NAME of each security you hold: first your sites (Mubasher, EGX, SNDUK), then
      other Egyptian finance sites, then the web. A "Latest across everything you hold" card sits on top;
      click a headline to read it inside the app (preview), button to open the full article.
      If a download finds nothing, site_report.txt is written next to the app - send it to me.
