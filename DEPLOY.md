# Putting TieOut online

## Main app: Render (server.py)
The web app in `server.py` + `web/` replaces the Streamlit portal. It has its own login page, a results list,
auto-deletion of files after 30 minutes and a "How we handle your files" page.

1. Go to render.com and sign up with GitHub.
2. Click **New > Blueprint**, pick the `tieout` repository. Render reads `render.yaml`.
3. When it asks for `TIEOUT_USERS`, enter the logins, comma-separated: `fk:Long-Password-1,firm2:Long-Password-2`
   (no spaces; passwords can't contain `,` or `:`).
4. Click **Apply**. The first build takes 5-10 minutes. The app is then at `https://tieout-xxxx.onrender.com`.
5. To add a firm later: **Environment** tab > edit `TIEOUT_USERS` > Save (the app restarts by itself).

Free plan: the app sleeps after 15 minutes without visits and takes about a minute to wake. Fine for testing.
Before real firms use it, switch the service to **Starter** ($7/month, always on) under **Settings > Instance type**.
Later: add your own domain under **Settings > Custom domains** (e.g. app.yourbrand.pk).

Speed and plans: the free plan runs on 0.1 CPU, so a big file can take a long time. A normal text PDF of about
60 pages takes a minute or two; a scan or a "Print to PDF" copy (pages read with OCR) is several times slower
and can run 10+ minutes. Use **Starter** or higher for scanned files. The upload itself returns immediately -
the list of parts and the "page x of y" progress appear while the file is being read, so the browser never
sits on a spinner. `MAX_OCR_PAGES` (environment variable, default 30) is the most pages of a single scan TieOut
will read in one run; above that it asks for fewer parts, a split file or the original PDF.

Run it on your own computer: `pip install -r requirements.txt` then `uvicorn server:app --reload`,
open http://localhost:8000 (login demo / demo).

## Old portal: Streamlit (app.py)
Still works and is kept until the Render app is live.


### Option A - free private demo (about 30 minutes)
Good for showing firms the tool with public statements. Not for real client files (see Option B).

1. Create a free GitHub account (github.com) and a new **private** repository called `tieout`.
2. Upload these files to it: `app.py`, `tieout.py`, `requirements.txt`, `.streamlit/config.toml`, `.gitignore`.
   Leave out `samples/`, `output*/` and `usage_log.csv`.
3. Go to share.streamlit.io, sign in with GitHub, click **Create app**, pick the `tieout` repository and `app.py`.
4. Under **Advanced settings > Secrets**, paste the logins (one line per firm):
   ```
   [users]
   firm_one = "a-long-password"
   firm_two = "another-long-password"
   ```
5. Click **Deploy**. You get a web address like `https://tieout.streamlit.app` to share with pilot firms.

### Option B - your own server (for real client files)
Firms will want their data on a server you control, with a contract behind it.
1. Rent a small cloud server (DigitalOcean, Hetzner or AWS, roughly $6-12 a month).
2. Install Python, copy the files, run `pip install -r requirements.txt`.
3. Set logins with `export PORTAL_USERS="firm_one:password1,firm_two:password2"`.
4. Run `streamlit run app.py --server.port 8501` behind a web server with HTTPS (for example Caddy) on your own domain.
A developer can do this in an afternoon; ask them to add automatic restarts and backups of `usage_log.csv`.

## Running it on your own computer
`pip install -r requirements.txt` then `streamlit run app.py` and open http://localhost:8501 (login demo / demo).

## What the basic version does not have yet
Self sign-up, password reset, payments, per-user accounts inside a firm, and scanned-PDF support.
