/**
 * EAM FEVISA — Enterprise Asset Management Server
 * 
 * Stack: Express + SQLite (better-sqlite3) + XLSX parser
 * Designed for EasyPanel deployment with persistent volume on /app/db
 * 
 * Modules: Equipment, Parts, PM Templates, Work Orders,
 *          Employees, Users, Departments, Service Requests
 */

const express = require('express');
const Database = require('better-sqlite3');
const multer = require('multer');
const XLSX = require('xlsx');
const cors = require('cors');
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = process.env.PORT || 3000;
const DB_PATH = process.env.DB_PATH || path.join(__dirname, 'db', 'eam.db');

// ═══════════════════════════════════════════════════════════
// MIDDLEWARE
// ═══════════════════════════════════════════════════════════
app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.static(path.join(__dirname, 'public')));

// File upload config — 50MB max for large Excel files
const upload = multer({
  dest: path.join(__dirname, 'uploads'),
  limits: { fileSize: 50 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ext = path.extname(file.originalname).toLowerCase();
    if (['.xlsx', '.xls', '.csv'].includes(ext)) cb(null, true);
    else cb(new Error('Solo se permiten archivos .xlsx, .xls o .csv'));
  }
});

// ═══════════════════════════════════════════════════════════
// DATABASE SETUP
// ═══════════════════════════════════════════════════════════
// Ensure db directory exists
fs.mkdirSync(path.dirname(DB_PATH), { recursive: true });
const db = new Database(DB_PATH);
db.pragma('journal_mode = WAL');
db.pragma('foreign_keys = ON');

function initDB() {
  db.exec(`
    -- ─── DEPARTMENTS ────────────────────────────────────
    CREATE TABLE IF NOT EXISTS departments (
      dept_code TEXT PRIMARY KEY,
      description TEXT
    );

    -- ─── EQUIPMENT ──────────────────────────────────────
    CREATE TABLE IF NOT EXISTS equipment (
      equip_no TEXT PRIMARY KEY,
      site_code TEXT DEFAULT '2001',
      eq_desc TEXT,
      asset_serial_no TEXT,
      asset_make TEXT,
      asset_model TEXT,
      asset_manuf_code TEXT,
      plan_code TEXT,
      resp_code TEXT,
      notify TEXT,
      asset_orig_cost REAL,
      replcmt_value REAL,
      book_value REAL,
      asset_life_exp TEXT,
      asset_purchased TEXT,
      asset_installed TEXT,
      removed TEXT,
      type_code TEXT,
      catalog TEXT,
      class_code TEXT,
      status_code TEXT DEFAULT 'A',
      dept_code TEXT,
      location TEXT,
      parent_equip TEXT,
      cc TEXT,
      acct_no TEXT,
      sub_acct_no TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );
    CREATE INDEX IF NOT EXISTS idx_equip_site ON equipment(site_code);
    CREATE INDEX IF NOT EXISTS idx_equip_dept ON equipment(dept_code);
    CREATE INDEX IF NOT EXISTS idx_equip_status ON equipment(status_code);
    CREATE INDEX IF NOT EXISTS idx_equip_type ON equipment(type_code);

    -- ─── EQUIPMENT BOM (Bill of Materials) ──────────────
    CREATE TABLE IF NOT EXISTS equipment_bom (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      equip_no TEXT,
      part_no TEXT,
      site_code TEXT,
      description TEXT,
      uom TEXT,
      qty REAL,
      sys_code TEXT,
      assy_code TEXT,
      FOREIGN KEY (equip_no) REFERENCES equipment(equip_no)
    );

    -- ─── EQUIPMENT DUOM (Driving Units of Measure) ──────
    CREATE TABLE IF NOT EXISTS equipment_duom (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      equip_no TEXT,
      duom_code TEXT,
      current_reading REAL,
      lower_limit REAL,
      upper_limit REAL,
      date_read TEXT,
      type TEXT,
      FOREIGN KEY (equip_no) REFERENCES equipment(equip_no)
    );

    -- ─── PARTS (MRO Inventory) ──────────────────────────
    CREATE TABLE IF NOT EXISTS parts (
      part_no TEXT,
      site_code TEXT DEFAULT '2001',
      pt_desc TEXT,
      uom_code TEXT,
      ord_uom_code TEXT,
      type_code TEXT,
      msds_code TEXT,
      comm_code TEXT,
      size_code TEXT,
      pt_status TEXT DEFAULT 'A',
      pri_vend TEXT,
      pri_vpart_no TEXT,
      manuf_code TEXT,
      manuf_part_no TEXT,
      catalog TEXT,
      class_code TEXT,
      avg_cost REAL,
      last_cost REAL,
      std_cost REAL,
      reorder_pt REAL,
      reorder_qty REAL,
      max_qty REAL,
      safety_stock REAL,
      lead_time INTEGER,
      abc_code TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      PRIMARY KEY (part_no, site_code)
    );
    CREATE INDEX IF NOT EXISTS idx_parts_site ON parts(site_code);
    CREATE INDEX IF NOT EXISTS idx_parts_type ON parts(type_code);
    CREATE INDEX IF NOT EXISTS idx_parts_vendor ON parts(pri_vend);

    -- ─── PARTS LOCATION ─────────────────────────────────
    CREATE TABLE IF NOT EXISTS parts_loc (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      part_no TEXT,
      site_code TEXT,
      location TEXT,
      curr_qty REAL DEFAULT 0,
      UNIQUE(part_no, site_code, location)
    );

    -- ─── PARTS VENDOR ───────────────────────────────────
    CREATE TABLE IF NOT EXISTS parts_vendor (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      part_no TEXT,
      site_code TEXT,
      vendor_no TEXT,
      is_primary INTEGER DEFAULT 0
    );

    -- ─── PM TEMPLATES ───────────────────────────────────
    CREATE TABLE IF NOT EXISTS pm_templates (
      pm_no TEXT PRIMARY KEY,
      site_code TEXT DEFAULT '2001',
      description TEXT,
      equip_no TEXT,
      catalog TEXT,
      location TEXT,
      plan_code TEXT,
      notify TEXT,
      link_equip INTEGER,
      dept_code TEXT,
      cc TEXT,
      acct_no TEXT,
      sub_acct_no TEXT,
      issue_type TEXT,
      freq_value REAL,
      freq_uom TEXT,
      duom_code TEXT,
      priority TEXT,
      wo_type TEXT,
      status TEXT DEFAULT 'A',
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );
    CREATE INDEX IF NOT EXISTS idx_pm_equip ON pm_templates(equip_no);
    CREATE INDEX IF NOT EXISTS idx_pm_site ON pm_templates(site_code);

    -- ─── PM INSTRUCTIONS ────────────────────────────────
    CREATE TABLE IF NOT EXISTS pm_instructions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      pih_no TEXT,
      type_code TEXT,
      pih_desc TEXT,
      procedure_text TEXT,
      list_or_proc TEXT,
      owner TEXT,
      rev_no TEXT
    );

    -- ─── PM INSTRUCTION STEPS ───────────────────────────
    CREATE TABLE IF NOT EXISTS pm_instr_steps (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      pih_no TEXT,
      step INTEGER,
      pi_desc TEXT,
      craft_no TEXT,
      skill_code TEXT,
      craft_nbr REAL,
      std_hrs REAL,
      equip_no TEXT
    );

    -- ─── EMPLOYEES ──────────────────────────────────────
    CREATE TABLE IF NOT EXISTS employees (
      emp_no TEXT PRIMARY KEY,
      site_code TEXT DEFAULT '2001',
      first_name TEXT,
      last_name TEXT,
      full_name TEXT,
      addr1 TEXT,
      addr2 TEXT,
      city TEXT,
      state TEXT,
      zip TEXT,
      country_code TEXT DEFAULT 'MEX',
      phone TEXT,
      phone2 TEXT,
      fax TEXT,
      email TEXT,
      dept_code TEXT,
      craft_code TEXT,
      skill_code TEXT,
      crew_code TEXT,
      shift_code TEXT,
      is_planner INTEGER DEFAULT 0,
      is_buyer INTEGER DEFAULT 0,
      date_hired TEXT,
      date_terminated TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    -- ─── USERS ──────────────────────────────────────────
    CREATE TABLE IF NOT EXISTS users (
      user_id TEXT PRIMARY KEY,
      emp_no TEXT,
      name TEXT,
      password_hash TEXT,
      lang_code TEXT DEFAULT 'ESP',
      menu_name TEXT,
      po_limit REAL,
      req_limit REAL,
      is_active INTEGER DEFAULT 1,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (emp_no) REFERENCES employees(emp_no)
    );

    -- ─── WORK ORDERS ────────────────────────────────────
    CREATE TABLE IF NOT EXISTS work_orders (
      wo_no TEXT PRIMARY KEY,
      site_code TEXT DEFAULT '2001',
      description TEXT,
      equip_no TEXT,
      wo_type TEXT DEFAULT 'CM',
      status TEXT DEFAULT 'P',
      priority TEXT,
      plan_code TEXT,
      assignee TEXT,
      dept_code TEXT,
      cc TEXT,
      acct_no TEXT,
      requested_by TEXT,
      date_created TEXT,
      date_due TEXT,
      date_completed TEXT,
      est_labor_hrs REAL,
      act_labor_hrs REAL,
      est_cost REAL,
      act_cost REAL,
      pm_no TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (equip_no) REFERENCES equipment(equip_no)
    );
    CREATE INDEX IF NOT EXISTS idx_wo_status ON work_orders(status);
    CREATE INDEX IF NOT EXISTS idx_wo_equip ON work_orders(equip_no);
    CREATE INDEX IF NOT EXISTS idx_wo_site ON work_orders(site_code);

    -- ─── SERVICE REQUESTS ───────────────────────────────
    CREATE TABLE IF NOT EXISTS service_requests (
      sr_no TEXT PRIMARY KEY,
      site_code TEXT DEFAULT '2001',
      description TEXT,
      equip_no TEXT,
      status TEXT DEFAULT 'O',
      priority TEXT,
      requested_by TEXT,
      date_created TEXT,
      wo_no TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    -- ─── CATÁLOGOS DE CONCEPTOS ──────────────────────────
    CREATE TABLE IF NOT EXISTS concept_catalogs (
      catalog_id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      client TEXT,
      project_type TEXT DEFAULT 'Externo',
      service_type TEXT DEFAULT 'Integral',
      site_code TEXT DEFAULT '2001',
      planner TEXT,
      status TEXT DEFAULT 'Borrador',
      valid_from TEXT,
      valid_to TEXT,
      description TEXT,
      scope TEXT,
      notes TEXT,
      currency TEXT DEFAULT 'MXN',
      created_by TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS concept_items (
      item_id INTEGER PRIMARY KEY AUTOINCREMENT,
      catalog_id TEXT NOT NULL,
      item_no TEXT,
      description TEXT NOT NULL,
      equip_type TEXT,
      activity_type TEXT DEFAULT 'PM',
      unit TEXT DEFAULT 'SER',
      quantity REAL DEFAULT 1,
      unit_price REAL DEFAULT 0,
      frequency TEXT DEFAULT 'Mensual',
      labor_hrs REAL DEFAULT 0,
      includes_materials INTEGER DEFAULT 0,
      notes TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (catalog_id) REFERENCES concept_catalogs(catalog_id) ON DELETE CASCADE
    );
    CREATE INDEX IF NOT EXISTS idx_ci_catalog ON concept_items(catalog_id);

    -- ─── UPLOAD LOG ─────────────────────────────────────
    CREATE TABLE IF NOT EXISTS upload_log (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      filename TEXT,
      module TEXT,
      sheet_name TEXT,
      rows_processed INTEGER,
      rows_inserted INTEGER,
      rows_errors INTEGER,
      status TEXT,
      error_details TEXT,
      uploaded_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      uploaded_by TEXT
    );
  `);

  console.log('✅ Database initialized');
}

initDB();

// ═══════════════════════════════════════════════════════════
// EXCEL/CSV PARSER — Maps FEVISA template columns to DB
// ═══════════════════════════════════════════════════════════

/**
 * Column mappings for each FEVISA template.
 * Each mapping: { templateCol: dbCol }
 * The parser auto-detects the header row and maps accordingly.
 */
const COLUMN_MAPS = {
  equipment: {
    'equip_no': 'equip_no', 'Equipment No': 'equip_no',
    'site_code': 'site_code', 'Site': 'site_code',
    'eq_desc': 'eq_desc', 'Description': 'eq_desc',
    'asset_serial_no': 'asset_serial_no', 'Serial No': 'asset_serial_no',
    'asset_make': 'asset_make', 'Asset No': 'asset_make',
    'asset_model': 'asset_model', 'Model No': 'asset_model',
    'asset_manuf_code': 'asset_manuf_code', 'Manufacturer': 'asset_manuf_code',
    'plan_code': 'plan_code', 'Planner': 'plan_code',
    'resp_code': 'resp_code', 'Resp(onsible)': 'resp_code',
    'notify': 'notify', 'Notify': 'notify',
    'asset_orig_cost': 'asset_orig_cost', 'Acquisition \nCost': 'asset_orig_cost',
    'replcmt_value': 'replcmt_value', 'Replcmt Value': 'replcmt_value',
    'type_code': 'type_code', 'Type': 'type_code', 'Type ': 'type_code',
    'catalog': 'catalog', 'Catalog': 'catalog',
    'class_code': 'class_code', 'Class': 'class_code',
    'status_code': 'status_code', 'Status': 'status_code',
    'dept_code': 'dept_code', 'Dept': 'dept_code',
    'location': 'location', 'Location': 'location',
    'parent_equip': 'parent_equip', 'Parent': 'parent_equip',
    'cc': 'cc', 'Cost Center': 'cc', 'Cost \nCenter': 'cc',
    'acct_no': 'acct_no', 'Acct No': 'acct_no',
    'asset_purchased': 'asset_purchased', 'Purchased \nDate': 'asset_purchased',
    'asset_installed': 'asset_installed', 'Installed \nDate': 'asset_installed',
  },
  parts: {
    'part_no': 'part_no', 'Part No': 'part_no',
    'site_code': 'site_code', 'Site': 'site_code',
    'pt_desc': 'pt_desc', 'Description': 'pt_desc',
    'uom_code': 'uom_code', 'Issue\n UOM': 'uom_code', 'Issue UOM': 'uom_code',
    'ord_uom_code': 'ord_uom_code', 'Order \nUOM': 'ord_uom_code', 'Order UOM': 'ord_uom_code',
    'type_code': 'type_code', 'Type': 'type_code',
    'comm_code': 'comm_code', 'Commodity': 'comm_code',
    'size_code': 'size_code', 'Size': 'size_code',
    'pt_status': 'pt_status', 'Status': 'pt_status',
    'pri_vend': 'pri_vend', 'Pri Vendor': 'pri_vend',
    'pri_vpart_no': 'pri_vpart_no', 'Vendor Part No': 'pri_vpart_no',
    'manuf_code': 'manuf_code', 'Manufacturer': 'manuf_code',
    'manuf_part_no': 'manuf_part_no', 'Manuf Part No': 'manuf_part_no',
    'catalog': 'catalog', 'Catalog': 'catalog',
    'class_code': 'class_code', 'Class': 'class_code',
    'avg_cost': 'avg_cost', 'Avg Cost': 'avg_cost',
    'last_cost': 'last_cost', 'Last Cost': 'last_cost',
    'reorder_pt': 'reorder_pt', 'Reorder Pt': 'reorder_pt',
    'reorder_qty': 'reorder_qty', 'Reorder Qty': 'reorder_qty',
    'max_qty': 'max_qty', 'Max Qty': 'max_qty',
    'abc_code': 'abc_code', 'ABC': 'abc_code',
  },
  parts_loc: {
    'part_no': 'part_no', 'Part No': 'part_no',
    'site_code': 'site_code', 'Site': 'site_code',
    'location': 'location', 'Location': 'location',
    'curr_qty': 'curr_qty', 'On Hand': 'curr_qty',
  },
  pm_templates: {
    'pm_no': 'pm_no', 'PM \nTemplate \nNo': 'pm_no', 'PM Template No': 'pm_no',
    'site_code': 'site_code', 'Site': 'site_code',
    'Description': 'description', 'description': 'description',
    'equip_no': 'equip_no', 'Equip\n No': 'equip_no', 'Equip No': 'equip_no',
    'catalog': 'catalog', 'Catalog': 'catalog',
    'location': 'location', 'Location': 'location',
    'plan_code': 'plan_code', 'Planner': 'plan_code',
    'dept_code': 'dept_code', 'Dept': 'dept_code',
    'cc': 'cc', 'Cost \nCenter': 'cc', 'Cost Center': 'cc',
    'priority': 'priority', 'Priority': 'priority',
  },
  employees: {
    'emp_no': 'emp_no', 'Employee No': 'emp_no',
    'site_code': 'site_code', 'Site': 'site_code',
    'first_name': 'first_name', 'First Name': 'first_name',
    'last_name': 'last_name', 'Last Name': 'last_name',
    'addr1': 'addr1', 'Address': 'addr1',
    'addr2': 'addr2', 'Address 2': 'addr2',
    'city': 'city', 'City': 'city',
    'St': 'state', 'State': 'state',
    'zip': 'zip', 'Zip': 'zip',
    'country_code': 'country_code', 'Country': 'country_code',
    'Phone': 'phone', 'phone': 'phone',
    'phone2': 'phone2', 'Second Phone': 'phone2',
    'email': 'email', 'Email': 'email',
    'dept_code': 'dept_code', 'Dept': 'dept_code',
    'craft_code': 'craft_code', 'Primary Craft': 'craft_code',
    'skill_code': 'skill_code', 'Skill': 'skill_code',
    'crew_code': 'crew_code', 'Crew': 'crew_code',
    'shift_code': 'shift_code', 'Shift': 'shift_code',
  },
  departments: {
    'dept_code': 'dept_code',
    'description': 'description',
  },
  users: {
    'user_id': 'user_id', 'User ID': 'user_id',
    'emp_no': 'emp_no', 'Emp No': 'emp_no',
    'name': 'name', 'Name': 'name',
    'lang_code': 'lang_code', 'Language': 'lang_code',
    'menu_name': 'menu_name', 'Menu Name': 'menu_name',
    'po_limit': 'po_limit', 'PO Limit': 'po_limit',
    'req_limit': 'req_limit', 'Req Exp Limit': 'req_limit',
  },
};

// Sheet name → module mapping for auto-detection
const SHEET_MODULE_MAP = {
  'Equipment': 'equipment',
  'EQ_BOM': 'equipment_bom',
  'EQ_UOM': 'equipment_duom',
  'Parts': 'parts',
  'PARTS_LOC': 'parts_loc',
  'PARTS_VEND': 'parts_vendor',
  'prevent_maint': 'pm_templates',
  'pm_inst_hdr': 'pm_instructions',
  'pm_instr': 'pm_instr_steps',
  'departamentos': 'departments',
  'user': 'users',
  'Hoja1': 'employees',  // Empleados template
  'Hoja2': 'employees',
};

/**
 * Parse uploaded Excel file and insert into database
 */
function parseAndInsert(filePath, originalName, targetModule = null) {
  const results = [];
  const workbook = XLSX.readFile(filePath);

  for (const sheetName of workbook.SheetNames) {
    const module = targetModule || SHEET_MODULE_MAP[sheetName.trim()];
    if (!module) {
      results.push({ sheet: sheetName, status: 'skipped', reason: 'No mapping found' });
      continue;
    }

    const colMap = COLUMN_MAPS[module];
    if (!colMap) {
      results.push({ sheet: sheetName, status: 'skipped', reason: `No column map for module: ${module}` });
      continue;
    }

    try {
      const sheet = workbook.Sheets[sheetName];
      const rawData = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      
      if (rawData.length < 2) {
        results.push({ sheet: sheetName, module, status: 'skipped', reason: 'Empty sheet' });
        continue;
      }

      // Find header row — look for known column names in first 5 rows
      let headerRowIdx = 0;
      let headerRow = rawData[0].map(h => String(h).trim());
      
      for (let i = 0; i < Math.min(5, rawData.length); i++) {
        const row = rawData[i].map(h => String(h).trim());
        const matchCount = row.filter(h => colMap[h]).length;
        if (matchCount > headerRow.filter(h => colMap[h]).length) {
          headerRowIdx = i;
          headerRow = row;
        }
      }

      // Map header columns to DB columns
      const colIndices = {};
      headerRow.forEach((h, idx) => {
        const dbCol = colMap[h];
        if (dbCol) colIndices[dbCol] = idx;
      });

      if (Object.keys(colIndices).length === 0) {
        results.push({ sheet: sheetName, module, status: 'error', reason: 'No matching columns found' });
        continue;
      }

      // Skip header + data type description rows (FEVISA templates have 2 header rows)
      const dataStartIdx = headerRowIdx + 1;
      // Check if next row after header is a data-type description row
      let skipTypeRow = false;
      if (rawData[dataStartIdx]) {
        const firstVal = String(rawData[dataStartIdx][0] || '').trim().toLowerCase();
        if (['character', 'decimal', 'date', 'logical', 'integer'].includes(firstVal) ||
            firstVal.match(/^c \d+$/) || firstVal.match(/^[cdi] \d+$/)) {
          skipTypeRow = true;
        }
      }
      const actualDataStart = skipTypeRow ? dataStartIdx + 1 : dataStartIdx;

      // Get DB columns for this module
      const dbCols = Object.keys(colIndices);
      const tableName = module;
      
      // Determine primary key for upsert
      const pkMap = {
        equipment: 'equip_no',
        parts: 'part_no',
        pm_templates: 'pm_no',
        employees: 'emp_no',
        departments: 'dept_code',
        users: 'user_id',
      };
      const pk = pkMap[module];

      // Prepare insert statement
      const placeholders = dbCols.map(() => '?').join(',');
      const insertSQL = pk && module !== 'parts' ?
        `INSERT OR REPLACE INTO ${tableName} (${dbCols.join(',')}) VALUES (${placeholders})` :
        module === 'parts' ?
        `INSERT OR REPLACE INTO ${tableName} (${dbCols.join(',')}) VALUES (${placeholders})` :
        `INSERT INTO ${tableName} (${dbCols.join(',')}) VALUES (${placeholders})`;

      const stmt = db.prepare(insertSQL);
      let inserted = 0, errors = 0;
      const errorDetails = [];

      const insertMany = db.transaction((rows) => {
        for (const row of rows) {
          try {
            const values = dbCols.map(col => {
              const val = row[colIndices[col]];
              if (val === undefined || val === null || val === '' || val === 'nan' || val === 'NaN') return null;
              return String(val).trim();
            });
            
            // Skip rows where primary key is empty
            if (pk) {
              const pkIdx = dbCols.indexOf(pk);
              if (pkIdx >= 0 && (!values[pkIdx] || values[pkIdx] === 'null')) return;
            }

            stmt.run(...values);
            inserted++;
          } catch (e) {
            errors++;
            if (errorDetails.length < 10) errorDetails.push(e.message);
          }
        }
      });

      const dataRows = rawData.slice(actualDataStart).filter(r => r.some(v => v !== '' && v !== null));
      insertMany(dataRows);

      results.push({
        sheet: sheetName,
        module,
        status: 'success',
        headerRow: headerRowIdx,
        columnsMatched: Object.keys(colIndices).length,
        totalRows: dataRows.length,
        inserted,
        errors,
        errorSamples: errorDetails.slice(0, 5),
      });

      // Log upload
      db.prepare(`INSERT INTO upload_log (filename, module, sheet_name, rows_processed, rows_inserted, rows_errors, status, error_details)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)`).run(
        originalName, module, sheetName, dataRows.length, inserted, errors,
        errors > 0 ? 'partial' : 'success',
        errorDetails.length > 0 ? JSON.stringify(errorDetails.slice(0, 5)) : null
      );

    } catch (e) {
      results.push({ sheet: sheetName, module, status: 'error', reason: e.message });
    }
  }

  return results;
}

// ═══════════════════════════════════════════════════════════
// API ROUTES
// ═══════════════════════════════════════════════════════════

// ─── UPLOAD TEMPLATES ───────────────────────────────────
app.post('/api/upload/:module?', upload.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'No file uploaded' });
  
  try {
    const results = parseAndInsert(req.file.path, req.file.originalname, req.params.module);
    // Clean up temp file
    fs.unlinkSync(req.file.path);
    res.json({ success: true, results });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ─── UPLOAD HISTORY ─────────────────────────────────────
app.get('/api/uploads', (req, res) => {
  const logs = db.prepare('SELECT * FROM upload_log ORDER BY uploaded_at DESC LIMIT 50').all();
  res.json(logs);
});

// ─── GENERIC CRUD HELPER ────────────────────────────────
function crudRoutes(path, table, pk, defaultSort = pk) {
  // LIST with search, filter, pagination
  app.get(`/api/${path}`, (req, res) => {
    const { search, limit = 50, offset = 0, sort = defaultSort, order = 'ASC', ...filters } = req.query;
    
    let where = [];
    let params = [];

    if (search) {
      const searchCols = {
        equipment: ['equip_no', 'eq_desc', 'dept_code', 'type_code', 'location'],
        parts: ['part_no', 'pt_desc', 'type_code', 'comm_code', 'pri_vend'],
        pm_templates: ['pm_no', 'description', 'equip_no'],
        employees: ['emp_no', 'first_name', 'last_name', 'email'],
        work_orders: ['wo_no', 'description', 'equip_no', 'assignee'],
        departments: ['dept_code', 'description'],
        users: ['user_id', 'name', 'emp_no'],
        service_requests: ['sr_no', 'description', 'equip_no'],
      };
      const cols = searchCols[table] || [pk];
      where.push(`(${cols.map(c => `${c} LIKE ?`).join(' OR ')})`);
      cols.forEach(() => params.push(`%${search}%`));
    }

    // Apply filters
    for (const [key, val] of Object.entries(filters)) {
      if (val && key !== 'limit' && key !== 'offset' && key !== 'sort' && key !== 'order') {
        where.push(`${key} = ?`);
        params.push(val);
      }
    }

    const whereClause = where.length > 0 ? `WHERE ${where.join(' AND ')}` : '';
    const safeSort = sort.replace(/[^a-zA-Z0-9_]/g, '');
    const safeOrder = order === 'DESC' ? 'DESC' : 'ASC';

    const countRow = db.prepare(`SELECT COUNT(*) as total FROM ${table} ${whereClause}`).get(...params);
    const rows = db.prepare(`SELECT * FROM ${table} ${whereClause} ORDER BY ${safeSort} ${safeOrder} LIMIT ? OFFSET ?`)
      .all(...params, Number(limit), Number(offset));

    res.json({ total: countRow.total, rows, limit: Number(limit), offset: Number(offset) });
  });

  // GET single
  app.get(`/api/${path}/:id`, (req, res) => {
    const row = db.prepare(`SELECT * FROM ${table} WHERE ${pk} = ?`).get(req.params.id);
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  });

  // CREATE
  app.post(`/api/${path}`, (req, res) => {
    const data = req.body;
    const cols = Object.keys(data);
    const vals = Object.values(data);
    try {
      db.prepare(`INSERT INTO ${table} (${cols.join(',')}) VALUES (${cols.map(()=>'?').join(',')})`).run(...vals);
      res.json({ success: true, [pk]: data[pk] });
    } catch (e) {
      res.status(400).json({ error: e.message });
    }
  });

  // UPDATE
  app.put(`/api/${path}/:id`, (req, res) => {
    const data = req.body;
    const sets = Object.keys(data).map(k => `${k} = ?`);
    const vals = [...Object.values(data), req.params.id];
    try {
      db.prepare(`UPDATE ${table} SET ${sets.join(',')} WHERE ${pk} = ?`).run(...vals);
      res.json({ success: true });
    } catch (e) {
      res.status(400).json({ error: e.message });
    }
  });

  // DELETE
  app.delete(`/api/${path}/:id`, (req, res) => {
    try {
      db.prepare(`DELETE FROM ${table} WHERE ${pk} = ?`).run(req.params.id);
      res.json({ success: true });
    } catch (e) {
      res.status(400).json({ error: e.message });
    }
  });
}

// Register CRUD routes for all modules
crudRoutes('equipment', 'equipment', 'equip_no');
crudRoutes('parts', 'parts', 'part_no');
crudRoutes('pm', 'pm_templates', 'pm_no');
crudRoutes('employees', 'employees', 'emp_no');
crudRoutes('departments', 'departments', 'dept_code');
crudRoutes('users', 'users', 'user_id');
crudRoutes('workorders', 'work_orders', 'wo_no');
crudRoutes('service-requests', 'service_requests', 'sr_no');

// ═══════════════════════════════════════════════════════════
// CATÁLOGOS DE CONCEPTOS — Custom endpoints
// ═══════════════════════════════════════════════════════════

// LIST catalogs with summary
app.get('/api/concept-catalogs', (req, res) => {
  const { search, limit = 50, offset = 0, status } = req.query;
  let where = [];
  let params = [];
  if (search) {
    where.push('(cc.catalog_id LIKE ? OR cc.name LIKE ? OR cc.client LIKE ? OR cc.description LIKE ?)');
    params.push(`%${search}%`, `%${search}%`, `%${search}%`, `%${search}%`);
  }
  if (status) { where.push('cc.status = ?'); params.push(status); }
  const wc = where.length ? `WHERE ${where.join(' AND ')}` : '';
  const countRow = db.prepare(`SELECT COUNT(*) as total FROM concept_catalogs cc ${wc}`).get(...params);
  const rows = db.prepare(`
    SELECT cc.*,
      COUNT(ci.item_id) as item_count,
      COALESCE(SUM(ci.quantity * ci.unit_price), 0) as total_value,
      COALESCE(SUM(ci.labor_hrs * ci.quantity), 0) as total_labor_hrs
    FROM concept_catalogs cc
    LEFT JOIN concept_items ci ON ci.catalog_id = cc.catalog_id
    ${wc}
    GROUP BY cc.catalog_id
    ORDER BY cc.updated_at DESC
    LIMIT ? OFFSET ?
  `).all(...params, Number(limit), Number(offset));
  res.json({ total: countRow.total, rows, limit: Number(limit), offset: Number(offset) });
});

// GET single catalog with all items and stats
app.get('/api/concept-catalogs/:id', (req, res) => {
  const catalog = db.prepare('SELECT * FROM concept_catalogs WHERE catalog_id = ?').get(req.params.id);
  if (!catalog) return res.status(404).json({ error: 'Catálogo no encontrado' });
  const items = db.prepare('SELECT * FROM concept_items WHERE catalog_id = ? ORDER BY item_no, item_id').all(req.params.id);
  const stats = db.prepare(`
    SELECT
      COUNT(*) as item_count,
      COALESCE(SUM(quantity * unit_price), 0) as total_value,
      COALESCE(SUM(labor_hrs * quantity), 0) as total_labor_hrs,
      SUM(CASE WHEN activity_type='PM' THEN 1 ELSE 0 END) as pm_count,
      SUM(CASE WHEN activity_type='CM' THEN 1 ELSE 0 END) as cm_count,
      SUM(CASE WHEN activity_type='PD' THEN 1 ELSE 0 END) as pd_count,
      SUM(CASE WHEN includes_materials=1 THEN 1 ELSE 0 END) as with_materials
    FROM concept_items WHERE catalog_id = ?
  `).get(req.params.id);
  res.json({ ...catalog, items, stats });
});

// CREATE catalog
app.post('/api/concept-catalogs', (req, res) => {
  const d = { ...req.body, updated_at: new Date().toISOString() };
  const cols = Object.keys(d);
  try {
    db.prepare(`INSERT INTO concept_catalogs (${cols.join(',')}) VALUES (${cols.map(()=>'?').join(',')})`).run(...Object.values(d));
    res.json({ success: true, catalog_id: d.catalog_id });
  } catch(e) { res.status(400).json({ error: e.message }); }
});

// UPDATE catalog
app.put('/api/concept-catalogs/:id', (req, res) => {
  const d = { ...req.body, updated_at: new Date().toISOString() };
  const sets = Object.keys(d).map(k => `${k} = ?`);
  try {
    db.prepare(`UPDATE concept_catalogs SET ${sets.join(',')} WHERE catalog_id = ?`).run(...Object.values(d), req.params.id);
    res.json({ success: true });
  } catch(e) { res.status(400).json({ error: e.message }); }
});

// DELETE catalog (cascades to items)
app.delete('/api/concept-catalogs/:id', (req, res) => {
  try {
    db.prepare('DELETE FROM concept_catalogs WHERE catalog_id = ?').run(req.params.id);
    res.json({ success: true });
  } catch(e) { res.status(400).json({ error: e.message }); }
});

// CREATE concept item
app.post('/api/concept-items', (req, res) => {
  const d = req.body;
  const cols = Object.keys(d);
  try {
    const r = db.prepare(`INSERT INTO concept_items (${cols.join(',')}) VALUES (${cols.map(()=>'?').join(',')})`).run(...Object.values(d));
    // update catalog updated_at
    db.prepare('UPDATE concept_catalogs SET updated_at = ? WHERE catalog_id = ?').run(new Date().toISOString(), d.catalog_id);
    res.json({ success: true, item_id: r.lastInsertRowid });
  } catch(e) { res.status(400).json({ error: e.message }); }
});

// UPDATE concept item
app.put('/api/concept-items/:id', (req, res) => {
  const d = req.body;
  const sets = Object.keys(d).map(k => `${k} = ?`);
  try {
    db.prepare(`UPDATE concept_items SET ${sets.join(',')} WHERE item_id = ?`).run(...Object.values(d), req.params.id);
    if (d.catalog_id) db.prepare('UPDATE concept_catalogs SET updated_at = ? WHERE catalog_id = ?').run(new Date().toISOString(), d.catalog_id);
    res.json({ success: true });
  } catch(e) { res.status(400).json({ error: e.message }); }
});

// DELETE concept item
app.delete('/api/concept-items/:id', (req, res) => {
  try {
    const item = db.prepare('SELECT catalog_id FROM concept_items WHERE item_id = ?').get(req.params.id);
    db.prepare('DELETE FROM concept_items WHERE item_id = ?').run(req.params.id);
    if (item) db.prepare('UPDATE concept_catalogs SET updated_at = ? WHERE catalog_id = ?').run(new Date().toISOString(), item.catalog_id);
    res.json({ success: true });
  } catch(e) { res.status(400).json({ error: e.message }); }
});

// EXPORT catalog to Excel
app.get('/api/export/concept-catalog/:id', (req, res) => {
  const catalog = db.prepare('SELECT * FROM concept_catalogs WHERE catalog_id = ?').get(req.params.id);
  if (!catalog) return res.status(404).json({ error: 'No encontrado' });
  const items = db.prepare('SELECT * FROM concept_items WHERE catalog_id = ? ORDER BY item_no, item_id').all(req.params.id);

  const wb = XLSX.utils.book_new();

  // Sheet 1: Catalog info
  const infoRows = [
    ['Campo', 'Valor'],
    ['No. Catálogo', catalog.catalog_id],
    ['Nombre del Proyecto', catalog.name],
    ['Cliente / Contrato', catalog.client || ''],
    ['Tipo de Proyecto', catalog.project_type || ''],
    ['Tipo de Servicio', catalog.service_type || ''],
    ['Planeador Responsable', catalog.planner || ''],
    ['Estado', catalog.status || ''],
    ['Vigencia Inicio', catalog.valid_from || ''],
    ['Vigencia Fin', catalog.valid_to || ''],
    ['Sitio', catalog.site_code || ''],
    ['Moneda', catalog.currency || 'MXN'],
    ['Descripción', catalog.description || ''],
    ['Alcance', catalog.scope || ''],
    ['Observaciones', catalog.notes || ''],
    ['Creado por', catalog.created_by || ''],
    ['Fecha Creación', catalog.created_at || ''],
    ['Última Actualización', catalog.updated_at || ''],
  ];
  const wsInfo = XLSX.utils.aoa_to_sheet(infoRows);
  XLSX.utils.book_append_sheet(wb, wsInfo, 'Datos del Catálogo');

  // Sheet 2: Concept items with totals
  const itemsData = items.map(i => ({
    'No. Partida': i.item_no || '',
    'Descripción del Concepto': i.description,
    'Tipo de Equipo': i.equip_type || '',
    'Tipo de Actividad': i.activity_type || '',
    'Unidad de Medida': i.unit || '',
    'Cantidad': i.quantity || 0,
    'Precio Unitario': i.unit_price || 0,
    'Subtotal': (i.quantity || 0) * (i.unit_price || 0),
    'Frecuencia': i.frequency || '',
    'Horas MO': i.labor_hrs || 0,
    'Total Hrs MO': (i.quantity || 0) * (i.labor_hrs || 0),
    'Incluye Materiales': i.includes_materials ? 'Sí' : 'No',
    'Notas': i.notes || '',
  }));
  if (itemsData.length) {
    const wsItems = XLSX.utils.json_to_sheet(itemsData);
    XLSX.utils.book_append_sheet(wb, wsItems, 'Conceptos');
  }

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const safeName = (catalog.name || catalog.catalog_id).replace(/[^a-zA-Z0-9_\-]/g, '_').slice(0, 40);
  res.setHeader('Content-Disposition', `attachment; filename=catalogo_${safeName}.xlsx`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ─── DASHBOARD STATS ────────────────────────────────────
app.get('/api/dashboard', (req, res) => {
  const stats = {
    equipment: {
      total: db.prepare('SELECT COUNT(*) as c FROM equipment').get().c,
      byStatus: db.prepare("SELECT status_code, COUNT(*) as c FROM equipment GROUP BY status_code").all(),
      byDept: db.prepare("SELECT dept_code, COUNT(*) as c FROM equipment WHERE dept_code IS NOT NULL GROUP BY dept_code ORDER BY c DESC LIMIT 10").all(),
      byType: db.prepare("SELECT type_code, COUNT(*) as c FROM equipment WHERE type_code IS NOT NULL GROUP BY type_code ORDER BY c DESC LIMIT 10").all(),
    },
    parts: {
      total: db.prepare('SELECT COUNT(*) as c FROM parts').get().c,
      byType: db.prepare("SELECT type_code, COUNT(*) as c FROM parts WHERE type_code IS NOT NULL GROUP BY type_code ORDER BY c DESC LIMIT 10").all(),
    },
    pm: {
      total: db.prepare('SELECT COUNT(*) as c FROM pm_templates').get().c,
    },
    employees: {
      total: db.prepare('SELECT COUNT(*) as c FROM employees').get().c,
    },
    departments: {
      total: db.prepare('SELECT COUNT(*) as c FROM departments').get().c,
    },
    users: {
      total: db.prepare('SELECT COUNT(*) as c FROM users').get().c,
    },
    workOrders: {
      total: db.prepare('SELECT COUNT(*) as c FROM work_orders').get().c,
      byStatus: db.prepare("SELECT status, COUNT(*) as c FROM work_orders GROUP BY status").all(),
    },
    conceptCatalogs: {
      total: db.prepare('SELECT COUNT(*) as c FROM concept_catalogs').get().c,
      active: db.prepare("SELECT COUNT(*) as c FROM concept_catalogs WHERE status IN ('Activo','Aprobado','Vigente')").get().c,
    },
    uploads: db.prepare('SELECT * FROM upload_log ORDER BY uploaded_at DESC LIMIT 5').all(),
  };
  res.json(stats);
});

// ─── DOWNLOAD TEMPLATE ──────────────────────────────────
app.get('/api/template/:module', (req, res) => {
  const templates = {
    equipment: {
      headers: ['equip_no','site_code','eq_desc','asset_serial_no','asset_model','asset_manuf_code','type_code','dept_code','location','status_code','plan_code','cc','acct_no'],
      example: ['EQ-001','2001','Horno de Fundición #1','SN-12345','Model-X','MANUF-A','HORNO','1','PLANTA-1','A','10462','CC01','5100'],
    },
    parts: {
      headers: ['part_no','site_code','pt_desc','uom_code','ord_uom_code','type_code','comm_code','pri_vend','catalog','reorder_pt','reorder_qty','max_qty','avg_cost'],
      example: ['PT-001','2001','Rodamiento SKF 6205','PZA','PZA','MEC','60070600','VEND-001','CAT-A','20','50','100','125.50'],
    },
    employees: {
      headers: ['emp_no','site_code','first_name','last_name','email','dept_code','craft_code','skill_code','crew_code','shift_code'],
      example: ['3042','2001','Juan','Pérez','juan.perez@fevisa.com','1','MEC','A','A','01'],
    },
    workorders: {
      headers: ['wo_no','site_code','description','equip_no','wo_type','status','priority','assignee','date_due','est_labor_hrs','est_cost'],
      example: ['WO-001','2001','Reparación de bomba','EQ-001','CM','P','1','3042','2026-03-15','8','5000'],
    },
  };

  const tmpl = templates[req.params.module];
  if (!tmpl) return res.status(404).json({ error: 'Template not found' });

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([tmpl.headers, tmpl.example]);
  XLSX.utils.book_append_sheet(wb, ws, req.params.module);
  
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', `attachment; filename=plantilla_${req.params.module}.xlsx`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ─── EXPORT DATA ────────────────────────────────────────
app.get('/api/export/:module', (req, res) => {
  const tableMap = {
    equipment: 'equipment', parts: 'parts', pm: 'pm_templates',
    employees: 'employees', workorders: 'work_orders',
    departments: 'departments', users: 'users',
  };
  const table = tableMap[req.params.module];
  if (!table) return res.status(404).json({ error: 'Module not found' });

  const rows = db.prepare(`SELECT * FROM ${table}`).all();
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, req.params.module);

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', `attachment; filename=export_${req.params.module}_${new Date().toISOString().slice(0,10)}.xlsx`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ─── SPA FALLBACK ───────────────────────────────────────
app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// ═══════════════════════════════════════════════════════════
// START SERVER
// ═══════════════════════════════════════════════════════════
app.listen(PORT, '0.0.0.0', () => {
  console.log(`
  ╔══════════════════════════════════════════╗
  ║   EAM FEVISA — Server Running           ║
  ║   Port: ${PORT}                            ║
  ║   Database: ${DB_PATH}    ║
  ╚══════════════════════════════════════════╝
  `);
});
