# LeetCode & GitHub Sync Center

A developer productivity dashboard designed with a minimal, modern aesthetic inspired by Linear, Vercel, and GitHub. It unifies your LeetCode practice tracking, automated GitHub solution syncing, midnight cron polling, and multi-tier consistency analytics in one interface.

---

## Highlights & Features

- **Practice Sheet & Custom Problem Sets**: Track curated problem sheets (e.g. Nelsen DSA Practice Sheet), toggle status between *Solved* and *Remaining* with 1 click, bookmark favorites, and attach notes.
- **Classwork & Assignment Drawer**: Fetch problem metadata (problem number, title, difficulty, full statement HTML, constraints, and tags) directly from LeetCode GraphQL without leaving the dashboard.
- **GitHub Repository Sync**: Automatically verifies solutions against your remote repository (`Tamannamangla/Programming-Abstractions`) and lets you commit missing solutions with 1 click (`{0000-slug}/` directory, formatted `README.md`, and solution file).
- **Practice Velocity & Cadence Hub**:
  - **Rolling 12-Week Velocity Bars**: Dynamic weekly volume pillars displaying problem throughput, active days, and daily pace.
  - **Weekday Habit Rhythm**: Visual distribution across Monday through Sunday with peak focus day identification.
  - **Monthly Milestones**: Cadence tracking across recent months with portfolio share percentages.
  - **30-Day Daily Sprint Timeline**: High-density horizontal sprint strip showing daily solved counts, active streaks, and rest days.
- **Midnight Background Daemon & External Webhook**: Automatic background sync every night at `00:00`, plus external webhook endpoint (`POST /api/webhook/sync?key=...`) and ready-to-use macOS crontab commands.
- **Export & Portability**: Download updated Excel spreadsheets (`.xlsx`) or export a GitHub README Markdown checklist at any time.

---

## Local Setup & Quick Start

### 1. Clone the repository
```bash
git clone https://github.com/Tamannamangla/LeetCode-Sync-Center.git
cd LeetCode-Sync-Center
```

### 2. Set up virtual environment
```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

### 3. Configure Environment Variables
Create a `.env` file in the project root:
```env
LEETCODE_SESSION=your_leetcode_session_cookie
csrftoken=your_leetcode_csrftoken_cookie
GITHUB_TOKEN=your_github_personal_access_token
```

### 4. Run the Dashboard
```bash
python3 app.py
```
Open **[http://127.0.0.1:5050](http://127.0.0.1:5050)** in your browser.

> On macOS, you can also double-click `start_app.command` to launch the server and open the browser in 1 second.

---

## Cloud Deployment (Free 24/7 Hosting)

### Deploy to Render
1. Go to **[Render.com](https://render.com)** and sign in with GitHub.
2. Click **New +** &rarr; **Web Service**.
3. Select this repository: `Tamannamangla/LeetCode-Sync-Center`.
4. Render will automatically detect `render.yaml` or `Procfile`.
5. Under **Environment Variables**, add:
   - `LEETCODE_SESSION`
   - `csrftoken`
   - `GITHUB_TOKEN`
6. Click **Deploy**. Your dashboard will be live 24/7 at `https://<your-service>.onrender.com`.

### Deploy to Railway
1. Go to **[Railway.app](https://railway.app)**.
2. Click **New Project** &rarr; **Deploy from GitHub repo**.
3. Select `LeetCode-Sync-Center`.
4. Add environment variables in the Railway dashboard.

---

## Tech Stack
- **Backend**: Python 3.12, Flask, Gunicorn, `curl_cffi`, `requests`, `openpyxl`
- **Frontend**: Vanilla HTML5, CSS3 Custom Properties, Modern CSS Grid & Flexbox, JavaScript (ES6+)
- **Integration**: LeetCode GraphQL API, GitHub REST API v3
