-- Luang Mè Hospital HR system: MySQL / MariaDB schema
-- The server creates these tables by itself on first start if they are missing.
-- You can also import this file by hand into an existing database (phpMyAdmin / MySQL Workbench / mysql CLI).

CREATE TABLE IF NOT EXISTS users (
  id INT AUTO_INCREMENT PRIMARY KEY,
  username VARCHAR(50) NOT NULL UNIQUE,
  password_hash VARCHAR(255) NOT NULL,
  full_name VARCHAR(120) NOT NULL DEFAULT '',
  role ENUM('admin','hr','approver','viewer','office') NOT NULL DEFAULT 'viewer',
  active TINYINT(1) NOT NULL DEFAULT 1,
  must_change_pw TINYINT(1) NOT NULL DEFAULT 0,
  last_login DATETIME NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff (
  id VARCHAR(20) PRIMARY KEY,
  staff_no VARCHAR(30) NOT NULL UNIQUE,
  civil_id VARCHAR(30) NULL, nid VARCHAR(30) NULL,
  last_kh VARCHAR(80) NOT NULL, first_kh VARCHAR(80) NOT NULL,
  last_en VARCHAR(80) NULL, first_en VARCHAR(80) NULL,
  gender ENUM('M','F') NULL, dob DATE NULL, nationality VARCHAR(50) NULL, marital VARCHAR(20) NULL,
  phone VARCHAR(40) NULL, email VARCHAR(120) NULL,
  type VARCHAR(20) NULL, dept VARCHAR(30) NULL, position VARCHAR(30) NULL,
  start_date DATE NULL, license VARCHAR(50) NULL,
  pob TEXT NULL, address TEXT NULL, perm_address TEXT NULL,
  photo MEDIUMTEXT NULL,
  fa_name VARCHAR(120) NULL, fa_name_en VARCHAR(120) NULL, fa_dob DATE NULL, fa_nationality VARCHAR(50) NULL, fa_job VARCHAR(100) NULL, fa_alive VARCHAR(10) NULL, fa_phone VARCHAR(40) NULL, fa_pob TEXT NULL,
  mo_name VARCHAR(120) NULL, mo_name_en VARCHAR(120) NULL, mo_dob DATE NULL, mo_nationality VARCHAR(50) NULL, mo_job VARCHAR(100) NULL, mo_alive VARCHAR(10) NULL, mo_phone VARCHAR(40) NULL, mo_pob TEXT NULL,
  sp_name VARCHAR(120) NULL, sp_name_en VARCHAR(120) NULL, sp_marriage_no VARCHAR(50) NULL, sp_nid VARCHAR(30) NULL, sp_dob DATE NULL, sp_nationality VARCHAR(50) NULL, sp_job VARCHAR(100) NULL, sp_workplace VARCHAR(150) NULL, sp_phone VARCHAR(40) NULL, sp_alive VARCHAR(10) NULL, sp_pob TEXT NULL, sp_address TEXT NULL,
  religion VARCHAR(50) NULL, pob_village VARCHAR(80) NULL, pob_commune VARCHAR(80) NULL, pob_district VARCHAR(80) NULL, pob_province VARCHAR(80) NULL, addr_house VARCHAR(30) NULL, addr_street VARCHAR(50) NULL, addr_village VARCHAR(80) NULL, addr_commune VARCHAR(80) NULL, addr_district VARCHAR(80) NULL, addr_province VARCHAR(80) NULL, nid_expiry DATE NULL, general_edu VARCHAR(100) NULL, tech_level VARCHAR(150) NULL, languages VARCHAR(200) NULL, fa_address TEXT NULL, mo_address TEXT NULL, gu_name VARCHAR(120) NULL, gu_gender VARCHAR(1) NULL, gu_dob DATE NULL, gu_pob VARCHAR(120) NULL, gu_job VARCHAR(100) NULL, gu_phone VARCHAR(40) NULL, gu_relation VARCHAR(60) NULL, gu_address TEXT NULL, doc_check TEXT NULL, doc_year VARCHAR(4) NULL, profession VARCHAR(30) NULL, specialty VARCHAR(30) NULL,
  approval ENUM('draft','pending','approved','returned') NOT NULL DEFAULT 'pending',
  changed VARCHAR(255) NULL, return_note TEXT NULL,
  approved_at DATETIME NULL, approved_by INT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  updated_by INT NULL,
  INDEX (dept), INDEX (type), INDEX (approval)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_children (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  name VARCHAR(120) NOT NULL, name_en VARCHAR(120) NULL, birth_cert VARCHAR(50) NULL, nid VARCHAR(30) NULL,
  gender ENUM('M','F') NULL, dob DATE NULL, job VARCHAR(100) NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_education (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  level VARCHAR(20) NOT NULL, cert VARCHAR(20) NULL, major VARCHAR(150) NOT NULL, institution VARCHAR(200) NOT NULL,
  country VARCHAR(80) NULL, start_date DATE NULL, end_date DATE NULL, duration VARCHAR(50) NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_status (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  ref_no VARCHAR(60) NOT NULL, ref_date DATE NULL, ref_type VARCHAR(20) NULL,
  status VARCHAR(20) NOT NULL, unit VARCHAR(150) NULL, note TEXT NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_ranks (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  ref_no VARCHAR(60) NOT NULL, ref_date DATE NULL, ref_type VARCHAR(20) NULL,
  `rank` VARCHAR(10) NOT NULL, grade VARCHAR(10) NULL, unit VARCHAR(150) NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_positions (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  ref_no VARCHAR(60) NOT NULL, ref_date DATE NULL, ref_type VARCHAR(20) NULL,
  position VARCHAR(30) NOT NULL, dept VARCHAR(30) NULL, unit VARCHAR(150) NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_experience (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  org VARCHAR(200) NOT NULL, role VARCHAR(150) NOT NULL, start_date DATE NULL, end_date DATE NULL, skills TEXT NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_awards (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  ref_no VARCHAR(60) NOT NULL, ref_date DATE NULL, ref_type VARCHAR(20) NULL,
  award VARCHAR(20) NOT NULL, unit VARCHAR(150) NULL, reason TEXT NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_discipline (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  ref_no VARCHAR(60) NOT NULL, ref_date DATE NULL, ref_type VARCHAR(20) NULL,
  penalty VARCHAR(20) NOT NULL, unit VARCHAR(150) NULL, reason TEXT NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS staff_documents (
  id INT AUTO_INCREMENT PRIMARY KEY, staff_id VARCHAR(20) NOT NULL, sort_order INT NOT NULL DEFAULT 0,
  code VARCHAR(60) NULL, doc_type VARCHAR(20) NOT NULL, ref_no VARCHAR(60) NULL, ref_date DATE NULL,
  name VARCHAR(200) NOT NULL, link VARCHAR(500) NULL,
  file_path VARCHAR(255) NULL, file_name VARCHAR(255) NULL,
  FOREIGN KEY (staff_id) REFERENCES staff(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS stored_files (
  id VARCHAR(40) PRIMARY KEY,
  mime VARCHAR(60) NOT NULL,
  size INT NOT NULL,
  data LONGBLOB NOT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS sessions (
  session_id VARCHAR(128) COLLATE utf8mb4_bin NOT NULL PRIMARY KEY,
  expires INT UNSIGNED NOT NULL,
  data MEDIUMTEXT COLLATE utf8mb4_bin
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS audit_log (
  id INT AUTO_INCREMENT PRIMARY KEY,
  user_id INT NULL, staff_id VARCHAR(20) NULL,
  action VARCHAR(30) NOT NULL, detail VARCHAR(255) NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  INDEX (staff_id), INDEX (created_at)
) ENGINE=InnoDB;

-- First login: username admin, password admin123 (npm run setup-db fills in the hash; you are asked to change it after signing in)
-- If you import this file by hand, run: npm run reset-admin   afterwards to set the admin password.
INSERT IGNORE INTO users (username, password_hash, full_name, role, must_change_pw)
VALUES ('admin', '__ADMIN_HASH__', 'System administrator', 'admin', 1);

CREATE TABLE IF NOT EXISTS app_settings (
  k VARCHAR(50) NOT NULL PRIMARY KEY,
  v TEXT NULL
) DEFAULT CHARSET=utf8mb4;

-- Letters issued by the Administration Office (certificates and confirmation letters), with their numbers.
-- seq2 is the number of the second letter in the same file (the mission order that goes with a travel letter).
-- A letter keeps its own copy of what was printed and stays on the list if the staff record is deleted.
CREATE TABLE IF NOT EXISTS letters (
  id INT AUTO_INCREMENT PRIMARY KEY,
  kind VARCHAR(20) NOT NULL, year SMALLINT NOT NULL, seq INT NULL, seq2 INT NULL,
  staff_id VARCHAR(20) NULL, staff_no VARCHAR(30) NULL, staff_name VARCHAR(170) NOT NULL DEFAULT '',
  sign_date DATE NULL, with_photo TINYINT(1) NOT NULL DEFAULT 0, data TEXT NOT NULL,
  created_by INT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  UNIQUE KEY letter_no (kind, year, seq), INDEX (staff_id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- Register of outgoing letters (តារាងលិខិតចេញ). Each letter type has its own numbers, starting again at 1 every year.
-- reserved=1 only marks a number as already used in the old paper or Excel list; it is not a letter on the register.
CREATE TABLE IF NOT EXISTS outgoing_letters (
  id INT AUTO_INCREMENT PRIMARY KEY,
  type VARCHAR(20) CHARACTER SET utf8mb4 COLLATE utf8mb4_bin NOT NULL,
  year SMALLINT NOT NULL, seq SMALLINT NOT NULL,
  reserved TINYINT(1) NOT NULL DEFAULT 0,
  letter_date DATE NULL, subject TEXT NULL, recipient VARCHAR(255) NULL, copies SMALLINT NOT NULL DEFAULT 1,
  created_by INT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  UNIQUE KEY outgoing_no (type, year, seq), INDEX (letter_date)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- Register of incoming letters (តារាងលិខិតចូល). The number belongs to the sender: it may be empty or appear on several letters.
CREATE TABLE IF NOT EXISTS incoming_letters (
  id INT AUTO_INCREMENT PRIMARY KEY,
  received_date DATE NOT NULL, letter_no VARCHAR(100) NOT NULL DEFAULT '',
  subject TEXT NOT NULL, sender VARCHAR(255) NOT NULL,
  file_id VARCHAR(40) NULL, file_name VARCHAR(255) NULL,
  created_by INT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  INDEX (received_date)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
