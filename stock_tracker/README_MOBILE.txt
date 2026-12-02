PORTFOLIO PRO - iPAD / PHONE VERSION
====================================
What it is: a small web app that runs on your Windows computer (the one with portfolio.xlsx) and that you
open in Safari on the iPad/iPhone. It uses the SAME Excel file and the SAME calculations as the desktop app,
so the numbers always match. Nothing is uploaded to any company's cloud.

Files (keep in the same folder as the desktop app):  mobile_server.py  web\  run_mobile.bat

1) START IT (on the computer, once per session)
   Double-click run_mobile.bat   (or:  py mobile_server.py)
   First time it asks you to choose a PIN (4+ characters). Change it later with:  py mobile_server.py --set-pin
   It prints an address like  http://192.168.1.20:8765   - Windows may ask to allow it on "Private networks": say Yes.
   No extra installs are needed (Python standard library only).

2) OPEN IT ON THE iPAD  (same Wi-Fi as the computer)
   Safari -> type that address -> enter the PIN -> Share button -> "Add to Home Screen".
   It now opens like an app.

3) WHAT YOU CAN DO
   Home        grand total, true profit, XIRR, gold, clouds, alerts, biggest positions
   Holdings    every open position with value and profit
   Add         stock trade, Cash Box trade, GOLD trade (with karat), Money in/out, Clouds. Fee presets work.
   Prices      edit a price / target / stop, edit 24k-21k-18k gold prices, "Fetch online" (uses the source you
               chose in the desktop Settings: Yahoo / Stooq / Mubasher / EGX / THNDR ...)
   More        gold by karat, clouds, money movements, recent trades (delete), hide-amounts, log out

4) OFFLINE + SYNC
   - The page keeps a copy of your latest numbers, so you can LOOK at them with no internet.
   - New entries made while offline are saved on the iPad ("waiting to sync") and sent automatically when
     the iPad can reach the computer again. Every entry is sent exactly once even if the connection drops.
   - The computer's checks still apply: e.g. selling more than you hold is rejected. The entry stays in the
     "waiting" box with the reason so you can discard it and re-enter it correctly.
   - Deleting entries and "Fetch online" need a connection (they act on the live file).
   - The computer must be ON with the server running for syncing. If you also use the desktop app at the same
     time, press its Refresh button to see entries that came from the iPad. Don't keep portfolio.xlsx open in
     Excel while syncing (the iPad will say so and retry).

5) USING IT AWAY FROM HOME (cellular / other Wi-Fi) - recommended: Tailscale (free)
   a) Install Tailscale on the computer AND on the iPad, sign in to the same account.
   b) On the computer, in Command Prompt:   tailscale serve --bg 8765
      (the command name can differ between Tailscale versions - see Tailscale's "serve" docs; you also need to
      switch on "HTTPS Certificates" once in the Tailscale admin page, DNS section.)
   c) Tailscale prints an address like  https://my-pc.tailnet-name.ts.net  - open THAT on the iPad and Add to
      Home Screen. Only your own devices can reach it, and it is encrypted.
   Why HTTPS matters: iPad Safari only lets the app OPEN while completely offline when the address is https.
   On plain http (home Wi-Fi) everything works online and entries still queue, but a cold start with no
   connection shows nothing.  Alternative to Tailscale: Cloudflare Tunnel.

6) SECURITY
   - Choose a PIN that is not easy. Five wrong tries lock that device for a minute.
   - Do NOT forward a router port to the internet and do not run it without a VPN/tunnel when away from home.
   - "py mobile_server.py --set-pin" logs every device out.
   - Optional own certificate:  py mobile_server.py --cert cert.pem --key key.pem

Tests:  py -m unittest test_mobile -v
