DBS BANK 3-IN-1 DEMO, VERSION 4
Savings account with DBS Bank. Demat and trading accounts with PhillipCapital.

START
1. Double-click start_demo.bat. The demo opens at http://localhost:8773
2. Keep the black window open while you present. Python 3.8 or later is needed. Nothing else is installed.
   Without Python: open Open_Demo.html. The demo works, but the log is kept only in the browser tab.

USE
- Next and Previous (or the arrow keys on the keyboard) move one screen at a time.
  Next fills in sample answers. To type or tap yourself, use the screen itself.
- "Fill this screen" fills in the screen without leaving it.
- A, B, C and D at the top jump to a part of the journey.
- Light and Dark change the look of the client screens.
- "Client view only" hides the side panels for presenting.
- DDPI: "Skip for now" shows what happens without it. Each sale then needs an OTP.

EXCEL LOG
- File: data\PhillipCapital_DBS_3in1_Demo_V4_Log.xlsx (created at the first start)
- It is saved about one second after every event. To trace one visit, filter any sheet by Session_ID.
- If the file is open in Excel, new entries wait and are saved after you close it.
- "Start a new log" on the Activity log page keeps the old file in data\backups.

SHARE A LINK (get approval from IT and Compliance first)
A. Temporary link from this computer: double-click share_demo.bat
   - One time only: winget install --id Cloudflare.cloudflared
   - Enter the email addresses that may open the demo. Each person gets a one-time code by email.
   - Send the https://....trycloudflare.com link. It works while this computer and both windows stay on,
     and it changes each time.
   - All visits are saved in your Excel log. Viewers see only their own log.
B. Link that does not need this computer: put this folder in a private GitHub repository, then open
   render.com, choose New > Blueprint and pick the repository. Set two passwords when asked.
   - Viewers sign in as demo. You sign in as admin to download the full Excel log.
   - On the free plan the first visit takes about one minute after a quiet period, and the log is cleared
     at each restart. Download it from the Activity log page before that.

FILES
01_DBS_3in1_Customer_Journey_Flowcharts_v3.0.docx   Flowcharts, API flow and API list
index.html, assets                                  The demo
server.py, app, vendor                              Local server and Excel log
render.yaml                                         Settings for option B

All customer data, prices and API replies are dummy data. The DBS Bank, DigiLocker and Protean pages are
illustrations. The demo is not connected to any real system.
