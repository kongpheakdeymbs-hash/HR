# Luang Mè Hospital HR system

Staff information system for Luang Mè Hospital, built from the HRMIS presentation. Khmer and English.
Node.js (Express) + MySQL.

## What it does

- **Sign in with roles:** Administrator (everything), HR officer (add and edit staff), Approver (approve changes), Viewer (read only).
- **Dashboard:** staff counts by type, sex, department and profession.
- **Staff search:** filter by name, staff no., ID, phone, sex, type, department, position, approval and birth date. Export to CSV (Excel).
- **Staff profile with 12 tabs:** personal, parents, spouse, children, education, status, rank & grade, position, work experience, awards, discipline, documents (with PDF/JPG/PNG upload).
- **Approval:** every saved change becomes "Pending approval" until an Approver approves it or returns it with a reason.
- **Print CV:** print or save as PDF, or download a file that opens in Word.
- **Users** and **Activity log** pages (admin only), plus JSON backup and import.

## Install (Windows, Mac or Linux)

1. Install **Node.js 18 or newer** (https://nodejs.org) and **MySQL 8** or **MariaDB 10.3+**. XAMPP's MySQL works too.
2. Open a terminal in this folder and run:
   ```
   npm install
   ```
3. Copy `.env.example` to `.env`. Then set your MySQL user and password (`DB_USER`, `DB_PASS`), and set `SESSION_SECRET` to a long random text.
4. Create the database, tables and the first admin account:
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

## Files

| File | What it is |
|---|---|
| `server.js` | The API and web server |
| `database.sql` | MySQL tables (staff, 9 record lists, users, activity log, sessions are created automatically) |
| `public/index.html` | The app screens |
| `uploads/` | Uploaded documents. Back this folder up together with the database |
| `scripts/setup-db.js` | Creates the database |
| `scripts/reset-admin.js` | `npm run reset-admin` resets the admin password to admin123 if it is lost |

## Running it for real

- Back up every day: `mysqldump -u root -p luangme_hr > backup.sql`, and copy the `uploads/` folder too.
- To keep it running after the terminal closes, use `npx pm2 start server.js --name luangme-hr`.
- If it is reachable from the internet, put it behind HTTPS (for example Nginx or Caddy) and set `COOKIE_SECURE=true` in `.env`.
- Staff data is personal data. Give each person their own account, and give the Viewer role to anyone who only needs to read.
