# Luang Mè Hospital HR system

Staff information system for Luang Mè Hospital, built from the HRMIS presentation. Khmer and English.
Node.js (Express) + MySQL.

## What it does

- **Sign in with roles:** Administrator (everything), HR officer (add and edit staff; no access to the letters page or the letter registers), Approver (approve changes), Viewer (read only), Administration Office (only the letters page and the outgoing and incoming letter registers; no access to HR pages or records).
- **Dashboard (monthly report):** total staff with women and men, new staff, leave without pay, resigned and terminated for the chosen month; staff by type, medical and non-medical, doctor specialty, profession and department. Click a number to see the names, or print it as PDF. Counts come from the start date and the **Status** tab of each record, so record leave, resignation and termination there.
- **Staff search:** filter by name, staff no., ID, phone, sex, type, department, position, approval and birth date. Export to CSV (Excel).
- **Staff profile with 12 tabs:** personal, parents, spouse, children, education, status, rank & grade, position, work experience, awards, discipline, documents (with PDF/JPG/PNG upload).
- **Approval:** every saved change becomes "Pending approval" until an Approver approves it or returns it with a reason.
- **Print CV:** print or save as PDF, or download a file that opens in Word.
- **ជីវប្រវត្តិសង្ខេប (Word):** one click fills the hospital's 2-page biography form as a .docx file (fonts Khmer OS Siemreap and Khmer OS Muol Light).
- **បញ្ជីឯកសារ ១-៩ (Word):** each staff member has a checklist of the 9 documents for the Administration and HR office (have / missing, reason, date to hand in). The dashboard, staff list and profile warn about anyone missing documents, and one click exports the filled list as a .docx in the hospital's layout.
- **Folding menu:** the HR pages are under ផ្នែកបុគ្គលិក and the letter pages under ផ្នែករដ្ឋបាល. Both are closed after signing in and open when clicked.
- **Administration Office letters (Word):** the menu item ផ្នែករដ្ឋបាល opens to the staff letters page and the two letter registers. On the staff letters page, pick a staff member and issue a វិញ្ញាបនបត្ររដ្ឋបាល, a លិខិតបញ្ជាក់ (photo and salary), an English Certification of Administration, a French Certificat d'administration, a លិខិតឧទ្ទេសនាម (nomination letter, for one or more staff members; no expiry), or a លិខិតធ្វើដំណើរ with its លិខិតបញ្ជាបេសកកម្ម (one Word file, two pages, each with its own number) in the hospital's own layout. The app fills in the record, suggests the next letter number for the year (the English and French certificates share one CA.LMH series), and keeps a list of issued letters with their 3-month validity. For Administrator and Administration Office accounts. These letters are in the MySQL database but not in the JSON or Telegram backup, which hold staff records only.
- **Outgoing letter register (តារាងលិខិតចេញ):** every letter sent out, listed by month, for the 16 letter types (លស, វប, លបជ, ...). Each type has its own numbers ០០១ to ១០០០, starting again every year, and a number that is already used is not offered. Certificates (វប), confirmation letters (លបជ), nomination letters (ឧទន), travel letters (លធដ) and mission orders (បបក) made on the staff letters page appear by themselves and share the same numbers. **Numbers already used** marks numbers from an older paper or Excel list. Download it as Word or Excel, or print / save as PDF, in the hospital's layout. For Administrator and Administration Office accounts; only an Administrator can delete. Not included in the JSON or Telegram backup.
- **Incoming letter register (តារាងលិខិតចូល):** letters the hospital receives, with the sender's number (may be empty or repeat), subject, sender and date received. A scan or PDF of the letter (PDF, JPG or PNG up to 10 MB) can be attached and opened from the list. Shown by half year, month or whole year, with Word, Excel and print / PDF in the hospital's layout. Same accounts as the outgoing register, and all of them can delete; not in the JSON or Telegram backup.
- **Backup to Telegram:** on Backup & export, an admin adds a Telegram bot token and chat ID; the system then sends a full JSON backup of every staff record to that chat once a day at the chosen hour (Cambodia time), and "Send backup now" sends one at once. Import restores it.
- **Users** and **Activity log** pages (admin only), plus JSON backup and import.

## Install (Windows, Mac or Linux)

1. Install **Node.js 18 or newer** (https://nodejs.org) and **MySQL 8** or **MariaDB 10.3+**. XAMPP's MySQL works too.
2. Open a terminal in this folder and run:
   ```
   npm install
   ```
3. Copy `.env.example` to `.env`. Then set your MySQL user and password (`DB_USER`, `DB_PASS`), and set `SESSION_SECRET` to a long random text.
4. Create the database, tables and the first admin account (the server also does this by itself on first start):
   ```
   npm run setup-db
   ```
5. Start the system:
   ```
   npm start
   ```
6. Open http://localhost:3000 and sign in as **admin** / **admin123**. You'll be asked to change the password.
   Then open **Users** to add accounts for HR staff and approvers.

Other computers on the hospital network can open `http://<this-computer's-IP>:3000`.

## Deploy on KOOMPI Cloud (or any Docker host)

The repo has a `Dockerfile`, so KOOMPI Cloud can build it straight from GitHub.

1. In KOOMPI Cloud, create a new service from this GitHub repository (it builds the `Dockerfile`, port **3000**).
2. Set these environment variables on the service:
   - `DATABASE_URL` = the MySQL connection string from your KOOMPI Cloud database page, for example `mysql://admin:YOUR_PASSWORD@bdc1.private.koompi.cloud:20034/admin`. If the password has symbols such as `@ # / ?`, write them URL-encoded (`@` → `%40`, `#` → `%23`).
   - `SESSION_SECRET` = a long random text.
   - `COOKIE_SECURE` = `true` (the site is served over HTTPS).
3. Deploy. On first start the server creates all tables in the database and the **admin / admin123** account. Sign in and change the password straight away.
4. Health check URL: `/api/health`.

Uploaded documents are stored inside MySQL, so they survive restarts and redeploys.

## Files

| File | What it is |
|---|---|
| `server.js` | The API and web server |
| `database.sql` | MySQL tables (staff, 9 record lists, users, activity log, sessions are created automatically) |
| `public/index.html` | The app screens |
| `Dockerfile` | Container build for KOOMPI Cloud or any Docker host |
| `lib/db.js` | Database settings and automatic table setup |
| `scripts/setup-db.js` | Creates the database |
| `scripts/reset-admin.js` | `npm run reset-admin` resets the admin password to admin123 if it is lost |

## Running it for real

- Back up every day: `mysqldump -u root -p luangme_hr > backup.sql` (uploaded documents are inside the database).
- To keep it running after the terminal closes, use `npx pm2 start server.js --name luangme-hr`.
- If it is reachable from the internet, put it behind HTTPS (for example Nginx or Caddy) and set `COOKIE_SECURE=true` in `.env`.
- Staff data is personal data. Give each person their own account, and give the Viewer role to anyone who only needs to read.
