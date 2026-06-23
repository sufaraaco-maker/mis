import express from 'express';
import cors from 'cors';
import sqlite3 from 'sqlite3';
import { fileURLToPath } from 'url';
import path from 'path';
import { v4 as uuidv4 } from 'uuid';
import fs from 'fs';
import ExcelJS from 'exceljs';
import PDFDocument from 'pdfkit';
import multer from 'multer';
import AdmZip from 'adm-zip';
import crypto from 'crypto';
import { buildFormDoc } from './formdoc.js';

// ---- Password hashing (scrypt, no extra dependency) ----
function hashPassword(password) {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(String(password), salt, 64).toString('hex');
  return `${salt}:${hash}`;
}

function verifyPassword(password, stored) {
  if (!stored || !stored.includes(':')) return false;
  const [salt, hash] = stored.split(':');
  const candidate = crypto.scryptSync(String(password), salt, 64).toString('hex');
  const a = Buffer.from(hash, 'hex');
  const b = Buffer.from(candidate, 'hex');
  return a.length === b.length && crypto.timingSafeEqual(a, b);
}

// ---- Simple in-memory token store (resets on restart) ----
const sessions = new Map(); // token -> { userId, name, email }

function requireAuth(req, res, next) {
  const header = req.headers['authorization'] || '';
  const token = header.startsWith('Bearer ') ? header.slice(7) : null;
  if (token && sessions.has(token)) {
    req.user = sessions.get(token);
    return next();
  }
  return res.status(401).json({ success: false, error: 'Unauthorized' });
}

// Role-based access. admin > editor > viewer.
function requireRole(...roles) {
  return (req, res, next) => {
    if (req.user && roles.includes(req.user.role)) return next();
    return res.status(403).json({ success: false, error: 'Forbidden' });
  };
}

// Lazy-load sharp; if unavailable, thumbnails are simply skipped.
// sharpLib: undefined = not tried yet, null = unavailable, object = loaded.
let sharpLib;
async function getSharp() {
  if (sharpLib === null) return null;      // already determined unavailable
  if (sharpLib) return sharpLib;           // already loaded
  try {
    const mod = await import('sharp');
    sharpLib = mod.default || mod;
    return sharpLib;
  } catch {
    sharpLib = null;
    return null;
  }
}

// Generate a small thumbnail for image files. Returns the thumb's web path or null.
async function generateThumbnail(absFilePath, relPath, mime) {
  if (!mime || !mime.startsWith('image/') || mime === 'image/svg+xml') return null;
  const sharp = await getSharp();
  if (!sharp) return null;
  try {
    const thumbRel = `.thumbs/${relPath}.jpg`;
    const thumbAbs = `${DATA_DIR}/uploads/${thumbRel}`;
    fs.mkdirSync(path.dirname(thumbAbs), { recursive: true });
    await sharp(absFilePath).resize(320, 320, { fit: 'inside', withoutEnlargement: true }).jpeg({ quality: 72 }).toFile(thumbAbs);
    return `/uploads/${thumbRel}`;
  } catch {
    return null;
  }
}

// Write an entry to the audit log (best-effort, never blocks the response).
function logAction(req, action, entityType, entityId, details) {
  try {
    const u = req.user || {};
    db.run('INSERT INTO audit_log (id, user_id, user_name, action, entity_type, entity_id, details) VALUES (?, ?, ?, ?, ?, ?, ?)',
      [uuidv4(), u.id || null, u.name || null, action, entityType || null, entityId || null, details || null]);
  } catch { /* ignore */ }
}

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 3000;

// On Vercel use /tmp (writable), locally use ./data
const DATA_DIR = process.env.VERCEL === '1' ? '/tmp/data' : path.join(__dirname, 'data');

// Ensure data directory exists
if (!fs.existsSync(DATA_DIR)) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
}

if (!fs.existsSync(`${DATA_DIR}/uploads`)) {
  fs.mkdirSync(`${DATA_DIR}/uploads`, { recursive: true });
}

// Sanitize a name so it is safe to use as a filesystem folder/file name.
function sanitizeName(name) {
  return String(name == null ? '' : name)
    .replace(/[\/\\:*?"<>|]/g, '_')
    .replace(/\s+/g, ' ')
    .trim() || 'unnamed';
}

// Configure multer for file uploads.
// Files are stored under: data/uploads/<projectName>/[<folderName>/]<fileName>
// NOTE: the frontend sends text fields BEFORE the file part, so req.body
// is populated by the time these callbacks run.
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const projectId = req.body.projectId;
    const folderId = req.body.folderId;
    const dbLookup = new sqlite3.Database(`${DATA_DIR}/app.db`);

    const finish = (relPath) => {
      const folderPath = `${DATA_DIR}/uploads/${relPath}`;
      fs.mkdirSync(folderPath, { recursive: true });
      req.uploadRelPath = relPath;
      cb(null, folderPath);
      dbLookup.close();
    };

    dbLookup.get('SELECT name FROM projects WHERE id = ?', [projectId], (e1, project) => {
      const projectFolder = sanitizeName(project ? project.name : 'project');

      if (!folderId || folderId === 'root' || folderId === 'null') {
        return finish(projectFolder);
      }

      dbLookup.get('SELECT name FROM folders WHERE id = ?', [folderId], (e2, folder) => {
        if (folder && folder.name) {
          finish(`${projectFolder}/${sanitizeName(folder.name)}`);
        } else {
          finish(projectFolder);
        }
      });
    });
  },
  filename: (req, file, cb) => {
    // Keep readable original names; avoid silent overwrites by adding a counter.
    const dir = `${DATA_DIR}/uploads/${req.uploadRelPath}`;
    const ext = path.extname(file.originalname);
    const base = path.basename(file.originalname, ext);
    let candidate = file.originalname;
    let i = 1;
    while (fs.existsSync(path.join(dir, candidate))) {
      candidate = `${base} (${i})${ext}`;
      i++;
    }
    cb(null, candidate);
  }
});

const upload = multer({
  storage: storage,
  limits: { fileSize: 100 * 1024 * 1024 }, // 100MB limit
  fileFilter: (req, file, cb) => {
    cb(null, true);
  }
});

app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));
app.use(express.static(path.join(__dirname, 'public')));
app.use('/uploads', express.static(`${DATA_DIR}/uploads`));

const db = new sqlite3.Database(`${DATA_DIR}/app.db`, (err) => {
  if (err) {
    console.error('❌ Database connection error:', err);
  } else {
    console.log('✅ Database connected');
    initializeDatabase();
  }
});

function initializeDatabase() {
  db.serialize(() => {
    db.run(`CREATE TABLE IF NOT EXISTS users (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      email TEXT UNIQUE NOT NULL,
      password TEXT NOT NULL,
      role TEXT DEFAULT 'user',
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS organizations (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      type TEXT DEFAULT 'donor',
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS locations (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS managers (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      phone TEXT,
      email TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS projects (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      donor_org_id TEXT,
      executor_org_id TEXT,
      intermediary_org_id TEXT,
      location_id TEXT,
      manager_id TEXT,
      status TEXT DEFAULT 'قيد التحضير',
      execution_year INTEGER,
      user_id TEXT NOT NULL,
      deleted_at DATETIME,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (user_id) REFERENCES users(id),
      FOREIGN KEY (donor_org_id) REFERENCES organizations(id),
      FOREIGN KEY (executor_org_id) REFERENCES organizations(id),
      FOREIGN KEY (location_id) REFERENCES locations(id),
      FOREIGN KEY (manager_id) REFERENCES managers(id)
    )`);

    // Migration: add manager_id to projects if upgrading from an older DB.
    db.run('ALTER TABLE projects ADD COLUMN manager_id TEXT', () => { /* ignore "duplicate column" */ });

    db.run(`CREATE TABLE IF NOT EXISTS folders (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      project_id TEXT NOT NULL,
      parent_folder_id TEXT,
      user_id TEXT NOT NULL,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (project_id) REFERENCES projects(id),
      FOREIGN KEY (user_id) REFERENCES users(id),
      FOREIGN KEY (parent_folder_id) REFERENCES folders(id)
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS files (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      original_name TEXT NOT NULL,
      project_id TEXT NOT NULL,
      folder_id TEXT,
      user_id TEXT NOT NULL,
      file_path TEXT NOT NULL,
      thumb_path TEXT,
      file_type TEXT,
      size INTEGER,
      description TEXT,
      tags TEXT,
      deleted_at DATETIME,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (project_id) REFERENCES projects(id),
      FOREIGN KEY (folder_id) REFERENCES folders(id),
      FOREIGN KEY (user_id) REFERENCES users(id)
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS audit_log (
      id TEXT PRIMARY KEY,
      user_id TEXT,
      user_name TEXT,
      action TEXT,
      entity_type TEXT,
      entity_id TEXT,
      details TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS project_forms (
      id TEXT PRIMARY KEY,
      project_id TEXT NOT NULL,
      name TEXT,
      data TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    // Migrations for upgrading older databases (errors ignored if column exists).
    db.run('ALTER TABLE projects ADD COLUMN deleted_at DATETIME', () => {});
    db.run('ALTER TABLE projects ADD COLUMN intermediary_org_id TEXT', () => {});
    db.run('ALTER TABLE files ADD COLUMN thumb_path TEXT', () => {});
    db.run('ALTER TABLE files ADD COLUMN description TEXT', () => {});
    db.run('ALTER TABLE files ADD COLUMN tags TEXT', () => {});
    db.run('ALTER TABLE files ADD COLUMN deleted_at DATETIME', () => {});

    db.get('SELECT * FROM users WHERE email = ?', ['admin@example.com'], (err, row) => {
      if (!row) {
        const adminId = uuidv4();
        db.run('INSERT INTO users (id, name, email, password, role) VALUES (?, ?, ?, ?, ?)',
          [adminId, 'Admin', 'admin@example.com', hashPassword('admin123'), 'admin'],
          () => console.log('✅ Admin user created'));
      }
    });

    db.get('SELECT COUNT(*) as count FROM organizations', (err, row) => {
      if (row && row.count === 0) {
        const orgs = [
          { id: uuidv4(), name: 'وزارة التطوير', type: 'donor' },
          { id: uuidv4(), name: 'وزارة الصحة', type: 'executor' },
          { id: uuidv4(), name: 'الهلال الأحمر', type: 'donor' }
        ];
        orgs.forEach(org => {
          db.run('INSERT INTO organizations (id, name, type) VALUES (?, ?, ?)',
            [org.id, org.name, org.type]);
        });
      }
    });

    db.get('SELECT COUNT(*) as count FROM locations', (err, row) => {
      if (row && row.count === 0) {
        const locs = [
          { id: uuidv4(), name: 'الرياض' },
          { id: uuidv4(), name: 'جدة' },
          { id: uuidv4(), name: 'الدمام' }
        ];
        locs.forEach(loc => {
          db.run('INSERT INTO locations (id, name) VALUES (?, ?)',
            [loc.id, loc.name]);
        });
      }
    });

    db.get('SELECT COUNT(*) as count FROM managers', (err, row) => {
      if (row && row.count === 0) {
        const mgrs = [
          { id: uuidv4(), name: 'أحمد محمد' },
          { id: uuidv4(), name: 'سارة علي' }
        ];
        mgrs.forEach(m => {
          db.run('INSERT INTO managers (id, name) VALUES (?, ?)', [m.id, m.name]);
        });
      }
    });
  });
}

// Auth endpoints
app.post('/api/login', (req, res) => {
  const { email, password } = req.body;
  db.get('SELECT * FROM users WHERE email = ?', [email], (err, user) => {
    if (user && verifyPassword(password, user.password)) {
      const token = crypto.randomBytes(32).toString('hex');
      const sessionUser = { id: user.id, name: user.name, email: user.email, role: user.role || 'user' };
      sessions.set(token, sessionUser);
      logAction({ user: sessionUser }, 'login', 'user', user.id, null);
      res.json({ success: true, token, user: sessionUser });
    } else {
      res.status(401).json({ success: false });
    }
  });
});

app.post('/api/logout', requireAuth, (req, res) => {
  const header = req.headers['authorization'] || '';
  const token = header.startsWith('Bearer ') ? header.slice(7) : null;
  if (token) sessions.delete(token);
  res.json({ success: true });
});

// Protect every other /api route (login/logout handled above)
app.use('/api', requireAuth);

// Viewers are read-only: block mutating methods (except changing their own password).
app.use('/api', (req, res, next) => {
  const writeMethods = ['POST', 'PUT', 'DELETE', 'PATCH'];
  if (req.user.role === 'viewer' && writeMethods.includes(req.method) && req.path !== '/change-password') {
    return res.status(403).json({ success: false, error: 'العرض فقط — لا تملك صلاحية التعديل' });
  }
  next();
});

// Projects endpoints
app.get('/api/projects', (req, res) => {
  const page = Math.max(1, parseInt(req.query.page) || 1);
  const limit = req.query.limit === 'all' ? null : Math.max(1, parseInt(req.query.limit) || 10);
  const offset = limit ? (page - 1) * limit : 0;

  db.get('SELECT COUNT(*) as total FROM projects WHERE deleted_at IS NULL', (e, c) => {
    const total = c ? c.total : 0;
    let q = `
      SELECT p.*, 
        (SELECT COUNT(*) FROM files WHERE project_id = p.id AND deleted_at IS NULL) as file_count,
        o1.name as donor_org_name,
        o2.name as executor_org_name,
        o3.name as intermediary_org_name,
        l.name as location_name,
        m.name as manager_name
      FROM projects p
      LEFT JOIN organizations o1 ON p.donor_org_id = o1.id
      LEFT JOIN organizations o2 ON p.executor_org_id = o2.id
    LEFT JOIN organizations o3 ON p.intermediary_org_id = o3.id
      LEFT JOIN locations l ON p.location_id = l.id
      LEFT JOIN managers m ON p.manager_id = m.id
      WHERE p.deleted_at IS NULL
      ORDER BY p.created_at DESC`;
    const params = [];
    if (limit) { q += ' LIMIT ? OFFSET ?'; params.push(limit, offset); }
    db.all(q, params, (err, projects) => {
      res.json({ items: projects || [], total, page, limit: limit || total, pages: limit ? Math.ceil(total / limit) : 1 });
    });
  });
});

// Filter projects — MUST be defined before '/api/projects/:id'
// otherwise Express matches "filter" as an :id value.
app.get('/api/projects/filter', (req, res) => {
  const { search, status, donor_org_id, executor_org_id, intermediary_org_id, location_id, manager_id, year } = req.query;
  const page = Math.max(1, parseInt(req.query.page) || 1);
  const limit = req.query.limit === 'all' ? null : Math.max(1, parseInt(req.query.limit) || 10);
  const offset = limit ? (page - 1) * limit : 0;

  let where = ' WHERE p.deleted_at IS NULL';
  const params = [];
  if (search) { where += ' AND p.name LIKE ?'; params.push(`%${search}%`); }
  if (status) { where += ' AND p.status = ?'; params.push(status); }
  if (donor_org_id) { where += ' AND p.donor_org_id = ?'; params.push(donor_org_id); }
  if (executor_org_id) { where += ' AND p.executor_org_id = ?'; params.push(executor_org_id); }
  if (intermediary_org_id) { where += ' AND p.intermediary_org_id = ?'; params.push(intermediary_org_id); }
  if (location_id) { where += ' AND p.location_id = ?'; params.push(location_id); }
  if (manager_id) { where += ' AND p.manager_id = ?'; params.push(manager_id); }
  if (year) { where += ' AND p.execution_year = ?'; params.push(year); }

  db.get(`SELECT COUNT(*) as total FROM projects p ${where}`, params, (e, c) => {
    const total = c ? c.total : 0;
    let query = `
      SELECT p.*, 
        (SELECT COUNT(*) FROM files WHERE project_id = p.id AND deleted_at IS NULL) as file_count,
        o1.name as donor_org_name,
        o2.name as executor_org_name,
        o3.name as intermediary_org_name,
        l.name as location_name,
        m.name as manager_name
      FROM projects p
      LEFT JOIN organizations o1 ON p.donor_org_id = o1.id
      LEFT JOIN organizations o2 ON p.executor_org_id = o2.id
    LEFT JOIN organizations o3 ON p.intermediary_org_id = o3.id
      LEFT JOIN locations l ON p.location_id = l.id
      LEFT JOIN managers m ON p.manager_id = m.id
      ${where}
      ORDER BY p.created_at DESC`;
    const qParams = params.slice();
    if (limit) { query += ' LIMIT ? OFFSET ?'; qParams.push(limit, offset); }
    db.all(query, qParams, (err, projects) => {
      res.json({ items: projects || [], total, page, limit: limit || total, pages: limit ? Math.ceil(total / limit) : 1 });
    });
  });
});

app.get('/api/projects/:id', (req, res) => {
  db.get(`
    SELECT p.*, 
      (SELECT COUNT(*) FROM files WHERE project_id = p.id AND deleted_at IS NULL) as file_count,
      o1.name as donor_org_name,
      o2.name as executor_org_name,
      o3.name as intermediary_org_name,
      l.name as location_name,
      m.name as manager_name
    FROM projects p
    LEFT JOIN organizations o1 ON p.donor_org_id = o1.id
    LEFT JOIN organizations o2 ON p.executor_org_id = o2.id
    LEFT JOIN organizations o3 ON p.intermediary_org_id = o3.id
    LEFT JOIN locations l ON p.location_id = l.id
    LEFT JOIN managers m ON p.manager_id = m.id
    WHERE p.id = ? AND p.deleted_at IS NULL
  `, [req.params.id], (err, project) => {
    if (project) {
      res.json(project);
    } else {
      res.json({ error: 'Project not found' });
    }
  });
});

app.post('/api/projects', requireRole('admin', 'editor'), (req, res) => {
  const { name, donor_org_id, executor_org_id, intermediary_org_id, location_id, manager_id, status, execution_year, userId } = req.body;
  const projectId = uuidv4();
  
  db.run(
    'INSERT INTO projects (id, name, donor_org_id, executor_org_id, intermediary_org_id, location_id, manager_id, status, execution_year, user_id) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
    [projectId, name, donor_org_id, executor_org_id, intermediary_org_id, location_id, manager_id, status, execution_year, userId],
    function(err) {
      if (err) {
        res.json({ success: false, error: err.message });
      } else {
        logAction(req, 'create', 'project', projectId, name);
        res.json({ success: true, projectId });
      }
    }
  );
});

app.put('/api/projects/:id', requireRole('admin', 'editor'), (req, res) => {
  const { name, donor_org_id, executor_org_id, intermediary_org_id, location_id, manager_id, status, execution_year } = req.body;
  
  db.run(
    'UPDATE projects SET name = ?, donor_org_id = ?, executor_org_id = ?, intermediary_org_id = ?, location_id = ?, manager_id = ?, status = ?, execution_year = ? WHERE id = ?',
    [name, donor_org_id, executor_org_id, intermediary_org_id, location_id, manager_id, status, execution_year, req.params.id],
    function(err) {
      if (err) {
        res.json({ success: false, error: err.message });
      } else {
        logAction(req, 'update', 'project', req.params.id, name);
        res.json({ success: true });
      }
    }
  );
});

app.delete('/api/projects/:id', requireRole('admin', 'editor'), (req, res) => {
  db.run("UPDATE projects SET deleted_at = CURRENT_TIMESTAMP WHERE id = ?", [req.params.id], (err) => {
    if (!err) logAction(req, 'delete', 'project', req.params.id, 'moved to trash');
    res.json({ success: !err });
  });
});

// ---- Trash (recycle bin) ----
app.get('/api/trash', (req, res) => {
  db.all(`SELECT p.*, m.name as manager_name FROM projects p
          LEFT JOIN managers m ON p.manager_id = m.id
          WHERE p.deleted_at IS NOT NULL ORDER BY p.deleted_at DESC`, (e1, projects) => {
    db.all(`SELECT f.*, p.name as project_name FROM files f
            LEFT JOIN projects p ON f.project_id = p.id
            WHERE f.deleted_at IS NOT NULL ORDER BY f.deleted_at DESC`, (e2, files) => {
      res.json({ projects: projects || [], files: files || [] });
    });
  });
});

app.post('/api/trash/projects/:id/restore', requireRole('admin', 'editor'), (req, res) => {
  db.run('UPDATE projects SET deleted_at = NULL WHERE id = ?', [req.params.id], (err) => {
    if (!err) logAction(req, 'restore', 'project', req.params.id, null);
    res.json({ success: !err });
  });
});

app.post('/api/trash/files/:id/restore', requireRole('admin', 'editor'), (req, res) => {
  db.run('UPDATE files SET deleted_at = NULL WHERE id = ?', [req.params.id], (err) => {
    if (!err) logAction(req, 'restore', 'file', req.params.id, null);
    res.json({ success: !err });
  });
});

// Permanently delete a single trashed project (and its files from disk). Admin only.
app.delete('/api/trash/projects/:id', requireRole('admin'), (req, res) => {
  db.all('SELECT * FROM files WHERE project_id = ?', [req.params.id], (e, files) => {
    (files || []).forEach(f => {
      try { fs.unlinkSync(path.join(__dirname, 'data/uploads', f.file_path.replace('/uploads/', ''))); } catch {}
      if (f.thumb_path) { try { fs.unlinkSync(path.join(__dirname, 'data/uploads', f.thumb_path.replace('/uploads/', ''))); } catch {} }
    });
    db.run('DELETE FROM files WHERE project_id = ?', [req.params.id], () => {
      db.run('DELETE FROM projects WHERE id = ?', [req.params.id], (err) => {
        if (!err) logAction(req, 'permanent_delete', 'project', req.params.id, null);
        res.json({ success: !err });
      });
    });
  });
});

app.delete('/api/trash/files/:id', requireRole('admin'), (req, res) => {
  db.get('SELECT * FROM files WHERE id = ?', [req.params.id], (e, f) => {
    if (f) {
      try { fs.unlinkSync(path.join(__dirname, 'data/uploads', f.file_path.replace('/uploads/', ''))); } catch {}
      if (f.thumb_path) { try { fs.unlinkSync(path.join(__dirname, 'data/uploads', f.thumb_path.replace('/uploads/', ''))); } catch {} }
    }
    db.run('DELETE FROM files WHERE id = ?', [req.params.id], (err) => {
      if (!err) logAction(req, 'permanent_delete', 'file', req.params.id, null);
      res.json({ success: !err });
    });
  });
});

// Folder endpoints
app.get('/api/projects/:projectId/folders', (req, res) => {
  db.all(
    'SELECT * FROM folders WHERE project_id = ? ORDER BY name',
    [req.params.projectId],
    (err, folders) => {
      res.json(folders || []);
    }
  );
});

app.post('/api/folders', requireRole('admin', 'editor'), (req, res) => {
  const { name, projectId, parentFolderId, userId } = req.body;
  const folderId = uuidv4();
  
  db.run(
    'INSERT INTO folders (id, name, project_id, parent_folder_id, user_id) VALUES (?, ?, ?, ?, ?)',
    [folderId, name, projectId, parentFolderId || null, userId],
    function(err) {
      if (err) {
        res.json({ success: false, error: err.message });
      } else {
        logAction(req, 'create', 'folder', folderId, name);
        res.json({ success: true, folderId });
      }
    }
  );
});

app.delete('/api/folders/:id', requireRole('admin', 'editor'), (req, res) => {
  db.run('DELETE FROM folders WHERE id = ?', [req.params.id], (err) => {
    if (!err) logAction(req, 'delete', 'folder', req.params.id, null);
    res.json({ success: !err });
  });
});

// File endpoints
app.get('/api/projects/:projectId/files', (req, res) => {
  let q = 'SELECT * FROM files WHERE project_id = ? AND deleted_at IS NULL';
  const params = [req.params.projectId];
  if (req.query.folderId) {
    if (req.query.folderId === 'root') { q += ' AND folder_id IS NULL'; }
    else { q += ' AND folder_id = ?'; params.push(req.query.folderId); }
  }
  q += ' ORDER BY created_at DESC';
  db.all(q, params, (err, files) => {
    res.json(files || []);
  });
});

app.post('/api/upload', requireRole('admin', 'editor'), upload.single('file'), async (req, res) => {
  if (!req.file) {
    return res.json({ success: false, error: 'No file uploaded' });
  }

  const { projectId, userId, description, tags } = req.body;

  let folderId = req.body.folderId;
  if (!folderId || folderId === 'root' || folderId === 'null') {
    folderId = null;
  }

  const fileId = uuidv4();
  const relPath = req.uploadRelPath || 'root';
  const fileRel = `${relPath}/${req.file.filename}`;
  const filePath = `/uploads/${fileRel}`;

  // Best-effort thumbnail for images.
  let thumbPath = null;
  try {
    thumbPath = await generateThumbnail(req.file.path, fileRel, req.file.mimetype);
  } catch { thumbPath = null; }

  db.run(
    'INSERT INTO files (id, name, original_name, project_id, folder_id, user_id, file_path, thumb_path, file_type, size, description, tags) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
    [fileId, req.file.filename, req.file.originalname, projectId, folderId, userId, filePath, thumbPath, req.file.mimetype, req.file.size, description || null, tags || null],
    function(err) {
      if (err) {
        res.json({ success: false, error: err.message });
      } else {
        logAction(req, 'upload', 'file', fileId, req.file.originalname);
        res.json({ success: true, fileId, filePath, thumbPath });
      }
    }
  );
});

// Update file metadata (description, tags)
app.put('/api/files/:id', requireRole('admin', 'editor'), (req, res) => {
  const { description, tags } = req.body;
  db.run('UPDATE files SET description = ?, tags = ? WHERE id = ?',
    [description || null, tags || null, req.params.id], (err) => {
      if (!err) logAction(req, 'update', 'file', req.params.id, 'metadata');
      res.json({ success: !err });
    });
});

// Move a file to another folder (drag-and-drop target)
app.put('/api/files/:id/move', requireRole('admin', 'editor'), (req, res) => {
  let { folderId } = req.body;
  if (!folderId || folderId === 'root' || folderId === 'null') folderId = null;
  db.run('UPDATE files SET folder_id = ? WHERE id = ?', [folderId, req.params.id], (err) => {
    if (!err) logAction(req, 'move', 'file', req.params.id, folderId || 'root');
    res.json({ success: !err });
  });
});

app.delete('/api/files/:id', requireRole('admin', 'editor'), (req, res) => {
  db.run("UPDATE files SET deleted_at = CURRENT_TIMESTAMP WHERE id = ?", [req.params.id], (err) => {
    if (!err) logAction(req, 'delete', 'file', req.params.id, 'moved to trash');
    res.json({ success: !err });
  });
});

// Download all files as ZIP
app.get('/api/projects/:projectId/download-zip', (req, res) => {
  const projectId = req.params.projectId;
  
  db.get('SELECT name FROM projects WHERE id = ?', [projectId], (err, project) => {
    if (!project) {
      return res.json({ error: 'Project not found' });
    }

    db.all('SELECT * FROM files WHERE project_id = ? AND deleted_at IS NULL', [projectId], (err, files) => {
      if (!files || files.length === 0) {
        return res.json({ error: 'No files to download' });
      }

      try {
        const zip = new AdmZip();
        
        files.forEach(file => {
          const filePath = path.join(__dirname, 'data/uploads', file.file_path.replace('/uploads/', ''));
          if (fs.existsSync(filePath)) {
            const fileContent = fs.readFileSync(filePath);
            zip.addFile(file.original_name, fileContent);
          }
        });

        const zipBuffer = zip.toBuffer();
        const utf8Name = encodeURIComponent(`${project.name}.zip`);
        res.setHeader('Content-Type', 'application/zip');
        // RFC 5987: ASCII fallback + UTF-8 name so Arabic filenames don't break the header.
        res.setHeader('Content-Disposition', `attachment; filename="project-files.zip"; filename*=UTF-8''${utf8Name}`);
        res.send(zipBuffer);
      } catch (error) {
        res.json({ error: error.message });
      }
    });
  });
});

// Download all files inside a single folder (or the project root) as a ZIP.
app.get('/api/projects/:projectId/folder-zip', (req, res) => {
  const projectId = req.params.projectId;
  const folderId = req.query.folderId; // 'root' or a folder id

  db.get('SELECT name FROM projects WHERE id = ?', [projectId], (err, project) => {
    if (!project) return res.json({ error: 'Project not found' });

    const finish = (folderName, files) => {
      if (!files || files.length === 0) return res.json({ error: 'No files to download' });
      try {
        const zip = new AdmZip();
        files.forEach(file => {
          const filePath = path.join(__dirname, 'data/uploads', file.file_path.replace('/uploads/', ''));
          if (fs.existsSync(filePath)) zip.addFile(file.original_name, fs.readFileSync(filePath));
        });
        const utf8Name = encodeURIComponent(`${project.name} - ${folderName}.zip`);
        res.setHeader('Content-Type', 'application/zip');
        res.setHeader('Content-Disposition', `attachment; filename="folder-files.zip"; filename*=UTF-8''${utf8Name}`);
        res.send(zip.toBuffer());
      } catch (error) {
        res.json({ error: error.message });
      }
    };

    if (!folderId || folderId === 'root') {
      db.all('SELECT * FROM files WHERE project_id = ? AND folder_id IS NULL AND deleted_at IS NULL', [projectId], (e, files) => {
        finish('المجلد الرئيسي', files);
      });
    } else {
      db.get('SELECT name FROM folders WHERE id = ?', [folderId], (e, folder) => {
        db.all('SELECT * FROM files WHERE project_id = ? AND folder_id = ? AND deleted_at IS NULL', [projectId, folderId], (e2, files) => {
          finish(folder ? folder.name : 'مجلد', files);
        });
      });
    }
  });
});

// Organizations endpoints

// ---- Project proposal forms ----
app.get('/api/projects/:projectId/forms', (req, res) => {
  db.all('SELECT id, name, created_at, updated_at FROM project_forms WHERE project_id = ? ORDER BY updated_at DESC',
    [req.params.projectId], (err, rows) => res.json(rows || []));
});

app.get('/api/forms/:formId', (req, res) => {
  db.get('SELECT * FROM project_forms WHERE id = ?', [req.params.formId], (err, row) => {
    if (!row) return res.json({ error: 'not found' });
    let data = {};
    try { data = JSON.parse(row.data || '{}'); } catch {}
    res.json({ id: row.id, project_id: row.project_id, name: row.name, data });
  });
});

app.post('/api/projects/:projectId/forms', requireRole('admin', 'editor'), (req, res) => {
  const id = uuidv4();
  const { name, data } = req.body;
  db.run('INSERT INTO project_forms (id, project_id, name, data) VALUES (?, ?, ?, ?)',
    [id, req.params.projectId, name || 'نموذج', JSON.stringify(data || {})], (err) => {
      if (err) return res.json({ success: false, error: err.message });
      logAction(req, 'create', 'form', id, name);
      res.json({ success: true, id });
    });
});

app.put('/api/forms/:formId', requireRole('admin', 'editor'), (req, res) => {
  const { name, data } = req.body;
  db.run('UPDATE project_forms SET name = ?, data = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?',
    [name || 'نموذج', JSON.stringify(data || {}), req.params.formId], (err) => {
      if (!err) logAction(req, 'update', 'form', req.params.formId, name);
      res.json({ success: !err });
    });
});

app.delete('/api/forms/:formId', requireRole('admin', 'editor'), (req, res) => {
  db.run('DELETE FROM project_forms WHERE id = ?', [req.params.formId], (err) => {
    if (!err) logAction(req, 'delete', 'form', req.params.formId, null);
    res.json({ success: !err });
  });
});

// Generate and download the form as a Word document (lang = ar | en).
app.get('/api/forms/:formId/word', async (req, res) => {
  const lang = req.query.lang === 'en' ? 'en' : 'ar';
  db.get('SELECT * FROM project_forms WHERE id = ?', [req.params.formId], async (err, row) => {
    if (!row) return res.status(404).json({ error: 'not found' });
    let data = {};
    try { data = JSON.parse(row.data || '{}'); } catch {}
    try {
      const buffer = await buildFormDoc(data, lang);
      const utf8Name = encodeURIComponent(`${row.name || 'form'}-${lang}.docx`);
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      res.setHeader('Content-Disposition', `attachment; filename="form-${lang}.docx"; filename*=UTF-8''${utf8Name}`);
      res.send(buffer);
    } catch (e) {
      res.status(500).json({ error: e.message });
    }
  });
});

// Organizations endpoints
app.get('/api/organizations', (req, res) => {
  db.all('SELECT * FROM organizations ORDER BY name', (err, orgs) => {
    res.json(orgs || []);
  });
});

app.post('/api/organizations', (req, res) => {
  const { name, type } = req.body;
  const orgId = uuidv4();
  
  db.run('INSERT INTO organizations (id, name, type) VALUES (?, ?, ?)', [orgId, name, type], (err) => {
    res.json({ success: !err, orgId });
  });
});

app.put('/api/organizations/:id', (req, res) => {
  const { name, type } = req.body;
  db.run('UPDATE organizations SET name = ?, type = ? WHERE id = ?', [name, type, req.params.id], (err) => {
    res.json({ success: !err });
  });
});

app.delete('/api/organizations/:id', (req, res) => {
  db.run('DELETE FROM organizations WHERE id = ?', [req.params.id], (err) => {
    res.json({ success: !err });
  });
});

// Locations endpoints
app.get('/api/locations', (req, res) => {
  db.all('SELECT * FROM locations ORDER BY name', (err, locs) => {
    res.json(locs || []);
  });
});

app.post('/api/locations', (req, res) => {
  const { name } = req.body;
  const locId = uuidv4();
  
  db.run('INSERT INTO locations (id, name) VALUES (?, ?)', [locId, name], (err) => {
    res.json({ success: !err, locId });
  });
});

app.put('/api/locations/:id', (req, res) => {
  const { name } = req.body;
  db.run('UPDATE locations SET name = ? WHERE id = ?', [name, req.params.id], (err) => {
    res.json({ success: !err });
  });
});

app.delete('/api/locations/:id', (req, res) => {
  db.run('DELETE FROM locations WHERE id = ?', [req.params.id], (err) => {
    res.json({ success: !err });
  });
});

// Managers (project owners) endpoints
app.get('/api/managers', (req, res) => {
  db.all('SELECT * FROM managers ORDER BY name', (err, mgrs) => {
    res.json(mgrs || []);
  });
});

app.post('/api/managers', (req, res) => {
  const { name, phone, email } = req.body;
  const id = uuidv4();
  db.run('INSERT INTO managers (id, name, phone, email) VALUES (?, ?, ?, ?)',
    [id, name, phone || null, email || null], (err) => {
      res.json({ success: !err, id });
    });
});

app.put('/api/managers/:id', (req, res) => {
  const { name, phone, email } = req.body;
  db.run('UPDATE managers SET name = ?, phone = ?, email = ? WHERE id = ?',
    [name, phone || null, email || null, req.params.id], (err) => {
      res.json({ success: !err });
    });
});

app.delete('/api/managers/:id', (req, res) => {
  db.run('DELETE FROM managers WHERE id = ?', [req.params.id], (err) => {
    res.json({ success: !err });
  });
});

// ---- Reports export ----

// Build the same filtered project query used by /filter, returning a Promise.
function queryProjects(q) {
  let query = `
    SELECT p.*,
      (SELECT COUNT(*) FROM files WHERE project_id = p.id) as file_count,
      o1.name as donor_org_name,
      o2.name as executor_org_name,
      o3.name as intermediary_org_name,
      l.name as location_name,
      m.name as manager_name
    FROM projects p
    LEFT JOIN organizations o1 ON p.donor_org_id = o1.id
    LEFT JOIN organizations o2 ON p.executor_org_id = o2.id
    LEFT JOIN organizations o3 ON p.intermediary_org_id = o3.id
    LEFT JOIN locations l ON p.location_id = l.id
    LEFT JOIN managers m ON p.manager_id = m.id
    WHERE p.deleted_at IS NULL
  `;
  const params = [];
  if (q.search) { query += ' AND p.name LIKE ?'; params.push(`%${q.search}%`); }
  if (q.status) { query += ' AND p.status = ?'; params.push(q.status); }
  if (q.donor_org_id) { query += ' AND p.donor_org_id = ?'; params.push(q.donor_org_id); }
  if (q.executor_org_id) { query += ' AND p.executor_org_id = ?'; params.push(q.executor_org_id); }
  if (q.intermediary_org_id) { query += ' AND p.intermediary_org_id = ?'; params.push(q.intermediary_org_id); }
  if (q.location_id) { query += ' AND p.location_id = ?'; params.push(q.location_id); }
  if (q.manager_id) { query += ' AND p.manager_id = ?'; params.push(q.manager_id); }
  if (q.year) { query += ' AND p.execution_year = ?'; params.push(q.year); }
  query += ' ORDER BY p.created_at DESC';
  return new Promise((resolve, reject) => {
    db.all(query, params, (err, rows) => err ? reject(err) : resolve(rows || []));
  });
}

// Export the (filtered) projects list as an Excel workbook.
app.get('/api/export/projects.xlsx', async (req, res) => {
  try {
    const projects = await queryProjects(req.query);
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('المشاريع', { views: [{ rightToLeft: true }] });

    ws.columns = [
      { header: 'اسم المشروع', key: 'name', width: 30 },
      { header: 'المسؤول', key: 'manager_name', width: 20 },
      { header: 'الجهة المانحة', key: 'donor_org_name', width: 22 },
      { header: 'الجهة المنفذة', key: 'executor_org_name', width: 22 },
      { header: 'الجهة الوسيطة', key: 'intermediary_org_name', width: 22 },
      { header: 'مكان التنفيذ', key: 'location_name', width: 18 },
      { header: 'الحالة', key: 'status', width: 14 },
      { header: 'سنة التنفيذ', key: 'execution_year', width: 12 },
      { header: 'عدد الملفات', key: 'file_count', width: 12 },
      { header: 'تاريخ الإنشاء', key: 'created_at', width: 20 }
    ];
    ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF667EEA' } };
    ws.getRow(1).alignment = { horizontal: 'center', vertical: 'middle' };

    projects.forEach(p => {
      ws.addRow({
        name: p.name || '',
        manager_name: p.manager_name || '-',
        donor_org_name: p.donor_org_name || '-',
        executor_org_name: p.executor_org_name || '-',
        intermediary_org_name: p.intermediary_org_name || '-',
        location_name: p.location_name || '-',
        status: p.status || '',
        execution_year: p.execution_year || '-',
        file_count: p.file_count || 0,
        created_at: p.created_at || ''
      });
    });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="projects-report.xlsx"');
    await wb.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Export a single project's file list as an Excel workbook.
app.get('/api/projects/:projectId/files.xlsx', (req, res) => {
  db.get('SELECT name FROM projects WHERE id = ?', [req.params.projectId], (e, project) => {
    db.all('SELECT * FROM files WHERE project_id = ? AND deleted_at IS NULL ORDER BY created_at DESC', [req.params.projectId], async (err, files) => {
      try {
        const wb = new ExcelJS.Workbook();
        const ws = wb.addWorksheet('الملفات', { views: [{ rightToLeft: true }] });
        ws.columns = [
          { header: 'اسم الملف', key: 'original_name', width: 40 },
          { header: 'النوع', key: 'file_type', width: 24 },
          { header: 'الحجم (MB)', key: 'size', width: 14 },
          { header: 'تاريخ الرفع', key: 'created_at', width: 20 }
        ];
        ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
        ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF667EEA' } };
        (files || []).forEach(f => {
          ws.addRow({
            original_name: f.original_name,
            file_type: f.file_type || '-',
            size: (f.size / 1024 / 1024).toFixed(2),
            created_at: f.created_at || ''
          });
        });
        const safe = sanitizeName(project ? project.name : 'files');
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename="${encodeURIComponent(safe)}-files.xlsx"`);
        await wb.xlsx.write(res);
        res.end();
      } catch (e2) {
        res.status(500).json({ error: e2.message });
      }
    });
  });
});

// Stats endpoint
app.get('/api/stats', (req, res) => {
  db.all(`
    SELECT 
      (SELECT COUNT(*) FROM users) as users,
      (SELECT COUNT(*) FROM projects WHERE deleted_at IS NULL) as projects,
      (SELECT COUNT(*) FROM files WHERE deleted_at IS NULL) as files,
      (SELECT COUNT(*) FROM folders) as folders,
      (SELECT COUNT(*) FROM managers) as managers,
      (SELECT COALESCE(SUM(size),0) FROM files WHERE deleted_at IS NULL) as storage
  `, (err, stats) => {
    res.json(stats?.[0] || {});
  });
});

// Chart aggregates for the dashboard
app.get('/api/stats/charts', (req, res) => {
  const out = {};
  db.all("SELECT status, COUNT(*) c FROM projects WHERE deleted_at IS NULL GROUP BY status", (e1, byStatus) => {
    out.byStatus = byStatus || [];
    db.all("SELECT execution_year y, COUNT(*) c FROM projects WHERE deleted_at IS NULL AND execution_year IS NOT NULL GROUP BY execution_year ORDER BY execution_year", (e2, byYear) => {
      out.byYear = byYear || [];
      db.all(`SELECT COALESCE(m.name,'بدون مسؤول') name, COUNT(*) c FROM projects p
              LEFT JOIN managers m ON p.manager_id = m.id
              WHERE p.deleted_at IS NULL GROUP BY p.manager_id`, (e3, byManager) => {
        out.byManager = byManager || [];
        res.json(out);
      });
    });
  });
});

// ---- Users & roles (admin only) ----
app.get('/api/users', requireRole('admin'), (req, res) => {
  db.all('SELECT id, name, email, role, created_at FROM users ORDER BY created_at', (err, users) => {
    res.json(users || []);
  });
});

app.post('/api/users', requireRole('admin'), (req, res) => {
  const { name, email, password, role } = req.body;
  if (!name || !email || !password) return res.json({ success: false, error: 'الحقول مطلوبة' });
  const id = uuidv4();
  const r = ['admin', 'editor', 'viewer'].includes(role) ? role : 'viewer';
  db.run('INSERT INTO users (id, name, email, password, role) VALUES (?, ?, ?, ?, ?)',
    [id, name, email, hashPassword(password), r], (err) => {
      if (err) return res.json({ success: false, error: err.message.includes('UNIQUE') ? 'البريد مستخدم مسبقاً' : err.message });
      logAction(req, 'create', 'user', id, email);
      res.json({ success: true, id });
    });
});

app.put('/api/users/:id', requireRole('admin'), (req, res) => {
  const { name, role, password } = req.body;
  const r = ['admin', 'editor', 'viewer'].includes(role) ? role : 'viewer';
  if (password) {
    db.run('UPDATE users SET name = ?, role = ?, password = ? WHERE id = ?',
      [name, r, hashPassword(password), req.params.id], (err) => {
        if (!err) logAction(req, 'update', 'user', req.params.id, 'name/role/password');
        res.json({ success: !err });
      });
  } else {
    db.run('UPDATE users SET name = ?, role = ? WHERE id = ?',
      [name, r, req.params.id], (err) => {
        if (!err) logAction(req, 'update', 'user', req.params.id, 'name/role');
        res.json({ success: !err });
      });
  }
});

app.delete('/api/users/:id', requireRole('admin'), (req, res) => {
  if (req.params.id === req.user.id) return res.json({ success: false, error: 'لا يمكنك حذف حسابك' });
  db.run('DELETE FROM users WHERE id = ?', [req.params.id], (err) => {
    if (!err) logAction(req, 'delete', 'user', req.params.id, null);
    res.json({ success: !err });
  });
});

// Change own password
app.post('/api/change-password', (req, res) => {
  const { oldPassword, newPassword } = req.body;
  if (!newPassword || newPassword.length < 6) return res.json({ success: false, error: 'كلمة المرور الجديدة قصيرة جداً (6 أحرف على الأقل)' });
  db.get('SELECT * FROM users WHERE id = ?', [req.user.id], (e, user) => {
    if (!user || !verifyPassword(oldPassword, user.password)) {
      return res.json({ success: false, error: 'كلمة المرور الحالية غير صحيحة' });
    }
    db.run('UPDATE users SET password = ? WHERE id = ?', [hashPassword(newPassword), req.user.id], (err) => {
      if (!err) logAction(req, 'change_password', 'user', req.user.id, null);
      res.json({ success: !err });
    });
  });
});

// ---- Audit log (admin only) ----
app.get('/api/audit', requireRole('admin'), (req, res) => {
  const page = Math.max(1, parseInt(req.query.page) || 1);
  const limit = Math.max(1, parseInt(req.query.limit) || 30);
  const offset = (page - 1) * limit;
  db.get('SELECT COUNT(*) total FROM audit_log', (e, c) => {
    const total = c ? c.total : 0;
    db.all('SELECT * FROM audit_log ORDER BY created_at DESC LIMIT ? OFFSET ?', [limit, offset], (err, rows) => {
      res.json({ items: rows || [], total, page, pages: Math.ceil(total / limit) });
    });
  });
});

// ---- Global search (projects + files) ----
app.get('/api/search', (req, res) => {
  const q = `%${req.query.q || ''}%`;
  db.all(`SELECT p.id, p.name, m.name as manager_name FROM projects p
          LEFT JOIN managers m ON p.manager_id = m.id
          WHERE p.deleted_at IS NULL AND p.name LIKE ? LIMIT 50`, [q], (e1, projects) => {
    db.all(`SELECT f.id, f.original_name, f.file_path, f.project_id, p.name as project_name
            FROM files f LEFT JOIN projects p ON f.project_id = p.id
            WHERE f.deleted_at IS NULL AND f.original_name LIKE ? LIMIT 50`, [q], (e2, files) => {
      res.json({ projects: projects || [], files: files || [] });
    });
  });
});

// ---- Backups (admin only) ----
function createBackup() {
  try {
    const dir = `${DATA_DIR}/backups`;
    fs.mkdirSync(dir, { recursive: true });
    const stamp = new Date().toISOString().replace(/[:.]/g, '-');
    const name = `backup-${stamp}.zip`;
    const zip = new AdmZip();
    if (fs.existsSync(`${DATA_DIR}/app.db`)) zip.addLocalFile(`${DATA_DIR}/app.db`);
    if (fs.existsSync(`${DATA_DIR}/uploads`)) zip.addLocalFolder(`${DATA_DIR}/uploads`, 'uploads');
    zip.writeZip(path.join(dir, name));
    // Keep only the 10 most recent backups.
    const files = fs.readdirSync(dir).filter(f => f.endsWith('.zip')).sort().reverse();
    files.slice(10).forEach(f => { try { fs.unlinkSync(path.join(dir, f)); } catch {} });
    return name;
  } catch (e) {
    console.error('Backup failed:', e.message);
    return null;
  }
}

app.post('/api/backup', requireRole('admin'), (req, res) => {
  const name = createBackup();
  if (name) { logAction(req, 'backup', 'system', null, name); res.json({ success: true, name }); }
  else res.json({ success: false, error: 'فشل إنشاء النسخة الاحتياطية' });
});

app.get('/api/backups', requireRole('admin'), (req, res) => {
  try {
    const dir = `${DATA_DIR}/backups`;
    if (!fs.existsSync(dir)) return res.json([]);
    const files = fs.readdirSync(dir).filter(f => f.endsWith('.zip')).sort().reverse().map(f => {
      const st = fs.statSync(path.join(dir, f));
      return { name: f, size: st.size, created_at: st.mtime };
    });
    res.json(files);
  } catch { res.json([]); }
});

app.get('/api/backups/:name', requireRole('admin'), (req, res) => {
  const safe = path.basename(req.params.name); // prevent path traversal
  const file = path.join(__dirname, 'data/backups', safe);
  if (!safe.endsWith('.zip') || !fs.existsSync(file)) return res.status(404).json({ error: 'غير موجود' });
  res.download(file);
});

// Automatic daily backup.
// Run as a normal server locally; export for Vercel serverless
if (process.env.VERCEL !== '1') {
  setInterval(() => { createBackup(); }, 24 * 60 * 60 * 1000);
  app.listen(PORT, () => {
    console.log(`\n╔════════════════════════════════════════════════════════════╗`);
    console.log(`║   نظام إدارة المشاريع والملفات - النسخة المحلية         ║`);
    console.log(`║   File Manager System - Standalone Version                ║`);
    console.log(`╚════════════════════════════════════════════════════════════╝\n`);
    console.log(`🚀 Server running on: http://localhost:${PORT}`);
    console.log(`📊 API available at: http://localhost:${PORT}/api\n`);
    console.log(`📝 Default Admin Credentials:`);
    console.log(`   Email: admin@example.com`);
    console.log(`   Password: admin123\n`);
    console.log(`⚠️  Important: Change the default password after first login!\n`);
    console.log(`Press Ctrl+C to stop the server.\n`);
  });
}

export default app;
