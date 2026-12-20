import express from 'express';
import { createServer as createViteServer } from 'vite';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
app.use(express.json());

const DB_FILE = path.resolve(__dirname, 'store_data.json');

// Completely empty data with Amol Pokharkar as Admin
const initialData = {
  users: [
    { id: 'u1', username: 'admin', name: 'Amol Pokharkar (Admin)', role: 'Admin', department: 'All', password: '123' },
    { id: 'u2', username: 'store1', name: 'Amit Patel (Store)', role: 'Store Employee', department: 'Store', password: '123' },
    { id: 'u3', username: 'moulding1', name: 'Suresh Kumar (Moulding)', role: 'Department User', department: 'Moulding', password: '123' },
    { id: 'u4', username: 'assembly1', name: 'Virender Singh (Assembly)', role: 'Department User', department: 'Assembly', password: '123' },
    { id: 'u5', username: 'dispatch1', name: 'Manoj Gupta (Dispatch)', role: 'Department User', department: 'Dispatch', password: '123' },
    { id: 'u6', username: 'quality1', name: 'Pooja Verma (Quality)', role: 'Department User', department: 'Quality', password: '123' },
  ],
  materials: [],
  suppliers: [],
  grn: [],
  qrPackages: [],
  outward: [],
  returns: [],
  activityLogs: []
};

function loadDb() {
  if (fs.existsSync(DB_FILE)) {
    try {
      const data = fs.readFileSync(DB_FILE, 'utf-8');
      const parsed = JSON.parse(data);
      // Ensure admin name is Amol Pokharkar
      if (parsed.users && parsed.users[0]) {
        parsed.users[0].name = 'Amol Pokharkar (Admin)';
      }
      return parsed;
    } catch (e) {
      console.error('Error reading DB file, reinitializing', e);
    }
  }
  saveDb(initialData);
  return initialData;
}

function saveDb(data: any) {
  fs.writeFileSync(DB_FILE, JSON.stringify(data, null, 2), 'utf-8');
}

let db = loadDb();

// API Endpoints
app.get('/api/all', (req, res) => {
  db = loadDb();
  res.json(db);
});

// Materials
app.get('/api/materials', (req, res) => {
  db = loadDb();
  res.json(db.materials);
});

app.post('/api/materials', (req, res) => {
  db = loadDb();
  const newMat = { id: 'm-' + Date.now() + Math.random().toString(36).substring(2,5), ...req.body };
  db.materials.push(newMat);
  saveDb(db);
  res.json(newMat);
});

app.put('/api/materials/:id', (req, res) => {
  db = loadDb();
  const { id } = req.params;
  const idx = db.materials.findIndex((m: any) => m.id === id);
  if (idx === -1) return res.status(404).json({ error: 'Material not found' });
  db.materials[idx] = { ...db.materials[idx], ...req.body };
  saveDb(db);
  res.json(db.materials[idx]);
});

app.delete('/api/materials/:id', (req, res) => {
  db = loadDb();
  const { id } = req.params;
  db.materials = db.materials.filter((m: any) => m.id !== id);
  saveDb(db);
  res.json({ success: true });
});

// Suppliers
app.get('/api/suppliers', (req, res) => {
  db = loadDb();
  res.json(db.suppliers);
});

app.post('/api/suppliers', (req, res) => {
  db = loadDb();
  const newSup = { id: 's-' + Date.now() + Math.random().toString(36).substring(2,5), ...req.body };
  db.suppliers.push(newSup);
  saveDb(db);
  res.json(newSup);
});

app.put('/api/suppliers/:id', (req, res) => {
  db = loadDb();
  const { id } = req.params;
  const idx = db.suppliers.findIndex((s: any) => s.id === id);
  if (idx === -1) return res.status(404).json({ error: 'Supplier not found' });
  db.suppliers[idx] = { ...db.suppliers[idx], ...req.body };
  saveDb(db);
  res.json(db.suppliers[idx]);
});

app.delete('/api/suppliers/:id', (req, res) => {
  db = loadDb();
  const { id } = req.params;
  db.suppliers = db.suppliers.filter((s: any) => s.id !== id);
  saveDb(db);
  res.json({ success: true });
});

// GRN / Material Inward
app.get('/api/grn', (req, res) => {
  db = loadDb();
  res.json(db.grn);
});

app.post('/api/grn', (req, res) => {
  db = loadDb();
  const { supplierId, supplierName, invoiceNumber, receivedBy, items } = req.body;
  const grnNumber = `GRN-${new Date().getFullYear()}-${String(db.grn.length + 1).padStart(3, '0')}`;
  const date = new Date().toISOString();
  
  const newGrn = {
    id: 'grn-' + Date.now(),
    grnNumber,
    date,
    receivedBy: receivedBy || 'Store Employee',
    supplierId,
    supplierName,
    invoiceNumber: invoiceNumber || '',
    items
  };

  db.grn.push(newGrn);

  items.forEach((item: any) => {
    const pkgCount = parseInt(item.packagesCount) || 1;
    const qtyPerPkg = item.receivedQty / pkgCount;
    for (let i = 1; i <= pkgCount; i++) {
      const qrId = `QR-${(item.materialCode || 'MAT').replace(/[^a-zA-Z0-9]/g, '')}-${grnNumber.split('-').pop()}-${i}`;
      const newPkg = {
        id: 'qr-' + Math.random().toString(36).substring(2, 9),
        qrId,
        grnNumber,
        materialCode: item.materialCode,
        materialName: item.materialName,
        category: item.category || 'Raw Material',
        supplierName,
        originalQty: qtyPerPkg,
        currentBalance: qtyPerPkg,
        unit: item.unit || 'KG',
        batchNumber: item.batchNumber || 'LOT-GENERAL',
        currentLocation: 'Store',
        status: 'Active'
      };
      db.qrPackages.push(newPkg);
    }
  });

  db.activityLogs.unshift({
    id: 'log-' + Date.now(),
    timestamp: date,
    user: receivedBy || 'Store Employee',
    action: 'Create GRN',
    details: `Created ${grnNumber} for ${supplierName} with ${items.length} items`
  });

  saveDb(db);
  res.json(newGrn);
});

// QR Packages
app.get('/api/qr-packages', (req, res) => {
  db = loadDb();
  res.json(db.qrPackages);
});

// Outward / Material Issue
app.get('/api/outward', (req, res) => {
  db = loadDb();
  res.json(db.outward);
});

app.post('/api/outward', (req, res) => {
  db = loadDb();
  const { department, issuedBy, items } = req.body;
  const outwardNumber = `${db.outward.length + 1}`;
  const date = new Date().toISOString();

  for (const itm of items) {
    const pkg = db.qrPackages.find((p: any) => p.qrId === itm.qrId);
    if (!pkg) return res.status(400).json({ error: `QR Code ${itm.qrId} not found!` });
    if (pkg.currentBalance < itm.issueQty) {
      return res.status(400).json({ error: `Issue quantity (${itm.issueQty}) exceeds available balance (${pkg.currentBalance}) for QR ${itm.qrId}` });
    }
  }

  const outwardItemsResolved = items.map((itm: any) => {
    const pkg = db.qrPackages.find((p: any) => p.qrId === itm.qrId);
    pkg.currentBalance -= Number(itm.issueQty);
    if (pkg.currentBalance <= 0) {
      pkg.currentBalance = 0;
      pkg.status = 'Empty / Closed';
      pkg.currentLocation = department;
    } else {
      pkg.currentLocation = `${department} (Partial)`;
    }

    return {
      qrId: itm.qrId,
      materialCode: pkg.materialCode,
      materialName: pkg.materialName,
      issueQty: Number(itm.issueQty),
      receivingEmployee: itm.receivingEmployee || ''
    };
  });

  const newOutward = {
    id: 'out-' + Date.now(),
    outwardNumber,
    date,
    issuedBy: issuedBy || 'Store Employee',
    department,
    items: outwardItemsResolved
  };

  db.outward.push(newOutward);

  saveDb(db);
  res.json(newOutward);
});

// Material Return
app.get('/api/returns', (req, res) => {
  db = loadDb();
  res.json(db.returns);
});

app.post('/api/returns', (req, res) => {
  db = loadDb();
  const { department, receivedBy, qrId, returnQty, returnedByEmployee, materialCondition } = req.body;
  const returnNumber = `RET-${new Date().getFullYear()}-${String(db.returns.length + 1).padStart(3, '0')}`;
  const date = new Date().toISOString();

  const pkg = db.qrPackages.find((p: any) => p.qrId === qrId);
  if (!pkg) return res.status(400).json({ error: `QR Code ${qrId} not found!` });

  const numReturnQty = Number(returnQty);

  if (materialCondition === 'Usable') {
    pkg.currentBalance += numReturnQty;
    pkg.currentLocation = 'Store (Returned)';
    if (pkg.status === 'Empty / Closed' && pkg.currentBalance > 0) {
      pkg.status = 'Active';
    }
  } else {
    pkg.currentLocation = `Scrap / Damaged (${department})`;
  }

  const newReturn = {
    id: 'ret-' + Date.now(),
    returnNumber,
    date,
    receivedBy: receivedBy || 'Store Employee',
    department,
    qrId,
    materialCode: pkg.materialCode,
    materialName: pkg.materialName,
    returnQty: numReturnQty,
    returnedByEmployee: returnedByEmployee || '',
    materialCondition
  };

  db.returns.push(newReturn);

  saveDb(db);
  res.json(newReturn);
});

// Users
app.get('/api/users', (req, res) => {
  db = loadDb();
  res.json(db.users);
});

app.post('/api/users', (req, res) => {
  db = loadDb();
  const newUser = { id: 'u-' + Date.now(), ...req.body };
  db.users.push(newUser);
  saveDb(db);
  res.json(newUser);
});

app.put('/api/users/:id', (req, res) => {
  db = loadDb();
  const { id } = req.params;
  const idx = db.users.findIndex((u: any) => u.id === id);
  if (idx === -1) return res.status(404).json({ error: 'User not found' });
  db.users[idx] = { ...db.users[idx], ...req.body };
  saveDb(db);
  res.json(db.users[idx]);
});

app.delete('/api/users/:id', (req, res) => {
  db = loadDb();
  const { id } = req.params;
  db.users = db.users.filter((u: any) => u.id !== id);
  saveDb(db);
  res.json({ success: true });
});

// Activity Logs
app.get('/api/activity-logs', (req, res) => {
  db = loadDb();
  res.json(db.activityLogs);
});

// Backup & Restore
app.get('/api/backup', (req, res) => {
  db = loadDb();
  res.json(db);
});

app.post('/api/restore', (req, res) => {
  try {
    const restored = req.body;
    if (!restored.materials || !restored.suppliers) {
      return res.status(400).json({ error: 'Invalid backup file structure' });
    }
    db = restored;
    saveDb(db);
    res.json({ success: true });
  } catch (e: any) {
    res.status(500).json({ error: e.message });
  }
});

const PORT = 3000;

if (process.env.NODE_ENV !== 'production') {
  createViteServer({
    server: { middlewareMode: true, hmr: false }
  }).then(vite => {
    app.use(vite.middlewares);
    app.listen(PORT, '0.0.0.0', () => {
      console.log(`Store System server running in dev mode on http://0.0.0.0:${PORT}`);
    });
  });
} else {
  const distPath = path.resolve(__dirname, 'dist');
  app.use(express.static(distPath));
  app.get('*', (req, res) => {
    res.sendFile(path.resolve(distPath, 'index.html'));
  });
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Store System server running in production mode on http://0.0.0.0:${PORT}`);
  });
}
