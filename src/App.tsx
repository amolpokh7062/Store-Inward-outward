import React, { useState, useEffect } from 'react';
import {
  Package, Truck, ArrowDownRight, ArrowUpRight, RotateCcw, BarChart3,
  QrCode, Users, Settings, Search, Plus, Edit, Trash2, Printer, Download,
  CheckCircle, AlertTriangle, Shield, User, LogOut, RefreshCw, Database,
  FileText, Calendar, Building, Layers, Eye, Check, X, Menu, Upload
} from 'lucide-react';
import { QRCodeSVG } from 'qrcode.react';
import * as XLSX from 'xlsx';

export default function App() {
  // Auth state
  const [currentUser, setCurrentUser] = useState<any>(null);
  const [loginForm, setLoginForm] = useState({ username: '', password: '' });
  const [loginError, setLoginError] = useState('');

  // Navigation tab
  const [activeTab, setActiveTab] = useState('dashboard');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  // App Data State (Initially Empty)
  const [dbData, setDbData] = useState<any>({
    users: [],
    materials: [],
    suppliers: [],
    grn: [],
    qrPackages: [],
    outward: [],
    returns: [],
    activityLogs: []
  });
  const [loading, setLoading] = useState(true);
  const [globalSearch, setGlobalSearch] = useState('');
  const [notification, setNotification] = useState<{ type: 'success' | 'error'; message: string } | null>(null);

  // Modals & UI state
  const [materialModalOpen, setMaterialModalOpen] = useState(false);
  const [editingMaterial, setEditingMaterial] = useState<any>(null);
  const [materialForm, setMaterialForm] = useState({ code: '', name: '', category: 'Raw Material', description: '', unit: 'KG', minStockLevel: 100, basicRate: 0 });

  const [supplierModalOpen, setSupplierModalOpen] = useState(false);
  const [editingSupplier, setEditingSupplier] = useState<any>(null);
  const [supplierForm, setSupplierForm] = useState({ code: '', name: '', contactPerson: '', mobile: '', address: '', gst: '' });

  const [grnModalOpen, setGrnModalOpen] = useState(false);
  const [grnForm, setGrnForm] = useState({
    supplierId: '',
    supplierName: '',
    invoiceNumber: '',
    items: [{ materialCode: '', materialName: '', category: 'Raw Material', unit: 'KG', receivedQty: 100, packagesCount: 2, batchNumber: '', basicRate: 0 }]
  });

  const [outwardModalOpen, setOutwardModalOpen] = useState(false);
  const [outwardForm, setOutwardForm] = useState({
    department: 'Moulding',
    items: [{ qrId: '', materialCode: '', materialName: '', issueQty: 0, receivingEmployee: '' }]
  });

  const [returnModalOpen, setReturnModalOpen] = useState(false);
  const [returnForm, setReturnForm] = useState({
    department: 'Moulding',
    qrId: '',
    returnQty: 0,
    returnedByEmployee: '',
    materialCondition: 'Usable'
  });

  const [userModalOpen, setUserModalOpen] = useState(false);
  const [editingUser, setEditingUser] = useState<any>(null);
  const [userForm, setUserForm] = useState({ username: '', name: '', role: 'Store Employee', department: 'Store', password: '123' });

  // QR Sticker print modal
  const [printQrModal, setPrintQrModal] = useState<any>(null);
  const [qrScanModal, setQrScanModal] = useState(false);
  const [scannedQrCode, setScannedQrCode] = useState('');
  const [scannedPkgResult, setScannedPkgResult] = useState<any>(null);

  // Reports state
  const [reportType, setReportType] = useState('part');

  // Load Data
  const fetchData = async () => {
    try {
      const res = await fetch('/api/all');
      const data = await res.json();
      setDbData(data);
      if (!currentUser && data.users && data.users.length > 0) {
        setCurrentUser(data.users[0]); // Amol Pokharkar Admin
      }
      setLoading(false);
    } catch (err) {
      console.error('Failed to fetch data', err);
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const showNotify = (type: 'success' | 'error', message: string) => {
    setNotification({ type, message });
    setTimeout(() => setNotification(null), 4000);
  };

  const handleLogin = (e: React.FormEvent) => {
    e.preventDefault();
    const found = dbData.users.find((u: any) => u.username === loginForm.username && u.password === loginForm.password);
    if (found) {
      setCurrentUser(found);
      setLoginError('');
      showNotify('success', `Welcome back, ${found.name}!`);
    } else {
      setLoginError('Invalid username or password.');
    }
  };

  // Calculations for Dashboard & Stock
  const calculateStockSummary = () => {
    let totalRM = 0;
    let totalBOP = 0;
    let totalConsumable = 0;
    let storeStock = 0;

    dbData.qrPackages.forEach((p: any) => {
      if (p.category === 'Raw Material') totalRM += p.currentBalance;
      if (p.category === 'BOP') totalBOP += p.currentBalance;
      if (p.category === 'Consumable') totalConsumable += p.currentBalance;
      if (p.currentLocation.includes('Store')) {
        storeStock += p.currentBalance;
      }
    });

    const todayStr = new Date().toISOString().split('T')[0];
    let todaysInward = 0;
    dbData.grn.forEach((g: any) => {
      if (g.date.startsWith(todayStr)) {
        g.items.forEach((i: any) => todaysInward += i.receivedQty);
      }
    });

    let todaysOutward = 0;
    let totalIssued = 0;
    dbData.outward.forEach((o: any) => {
      if (o.date.startsWith(todayStr)) {
        o.items.forEach((i: any) => todaysOutward += i.issueQty);
      }
      o.items.forEach((i: any) => totalIssued += i.issueQty);
    });

    let totalReturned = 0;
    dbData.returns.forEach((r: any) => {
      totalReturned += r.returnQty;
    });

    return { totalRM, totalBOP, totalConsumable, todaysInward, todaysOutward, totalIssued, totalReturned, storeStock };
  };

  const stats = calculateStockSummary();

  const exportToExcel = (data: any[], fileName: string) => {
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Report');
    XLSX.writeFile(workbook, `${fileName}_${new Date().toISOString().split('T')[0]}.xlsx`);
    showNotify('success', `Exported ${fileName}.xlsx successfully!`);
  };

  // Download Excel Template function
  const downloadTemplate = (type: string) => {
    let sampleData: any[] = [];
    let fileName = '';

    if (type === 'materials') {
      fileName = 'Material_Master_Template';
      sampleData = [{
        'Material Code': 'RM-001',
        'Material Name': 'Polypropylene Granules',
        'Category': 'Raw Material',
        'Unit': 'KG',
        'Basic Rate (Excl GST)': 125.50,
        'Min Stock Level': 500,
        'Description': 'High grade injection molding PP'
      }];
    } else if (type === 'suppliers') {
      fileName = 'Supplier_Master_Template';
      sampleData = [{
        'Supplier Code': 'SUP-01',
        'Supplier Name': 'Radiance Polymers Ltd',
        'Contact Person': 'Mr. Mehta',
        'Mobile': '9825012345',
        'Address': 'GIDC Vadodara',
        'GST Number': '24AABCR1234F1Z5'
      }];
    } else if (type === 'grn') {
      fileName = 'Material_Inward_Template';
      sampleData = [{
        'Supplier Name': 'Radiance Polymers Ltd',
        'Invoice Number': 'INV-1001',
        'Material Code': 'RM-001',
        'Material Name': 'Polypropylene Granules',
        'Category': 'Raw Material',
        'Unit': 'KG',
        'Received Qty': 1000,
        'Packages Count': 4,
        'Basic Rate (Excl GST)': 125.50,
        'Batch Number': 'LOT-PP-01'
      }];
    }

    exportToExcel(sampleData, fileName);
  };

  // Handle Excel File Upload & Import
  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>, type: string) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const rows: any[] = XLSX.utils.sheet_to_json(ws);

        if (rows.length === 0) {
          showNotify('error', 'Uploaded Excel file is empty.');
          return;
        }

        if (type === 'materials') {
          let count = 0;
          for (const row of rows) {
            const code = row['Material Code'] || row['code'] || `RM-${Math.floor(100 + Math.random()*900)}`;
            const name = row['Material Name'] || row['name'] || 'Unnamed Material';
            const category = row['Category'] || row['category'] || 'Raw Material';
            const unit = row['Unit'] || row['unit'] || 'KG';
            const basicRate = Number(row['Basic Rate (Excl GST)'] || row['basicRate'] || 0);
            const minStockLevel = Number(row['Min Stock Level'] || row['minStockLevel'] || 100);
            const description = row['Description'] || row['description'] || '';

            await fetch('/api/materials', {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ code, name, category, unit, basicRate, minStockLevel, description })
            });
            count++;
          }
          showNotify('success', `Successfully imported ${count} materials from Excel!`);
          fetchData();
        } else if (type === 'suppliers') {
          let count = 0;
          for (const row of rows) {
            const code = row['Supplier Code'] || row['code'] || `SUP-0${Math.floor(10 + Math.random()*90)}`;
            const name = row['Supplier Name'] || row['name'] || 'Unnamed Supplier';
            const contactPerson = row['Contact Person'] || row['contactPerson'] || '';
            const mobile = String(row['Mobile'] || row['mobile'] || '');
            const address = row['Address'] || row['address'] || '';
            const gst = row['GST Number'] || row['gst'] || '';

            await fetch('/api/suppliers', {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ code, name, contactPerson, mobile, address, gst })
            });
            count++;
          }
          showNotify('success', `Successfully imported ${count} suppliers from Excel!`);
          fetchData();
        } else if (type === 'grn') {
          const supplierName = rows[0]['Supplier Name'] || 'Radiance Polymers Ltd';
          const invoiceNumber = rows[0]['Invoice Number'] || 'INV-EXCEL';
          const sup = dbData.suppliers.find((s: any) => s.name.toLowerCase() === supplierName.toLowerCase()) || dbData.suppliers[0];

          const items = rows.map((row: any) => ({
            materialCode: row['Material Code'] || 'RM-001',
            materialName: row['Material Name'] || 'Polypropylene Granules',
            category: row['Category'] || 'Raw Material',
            unit: row['Unit'] || 'KG',
            receivedQty: Number(row['Received Qty'] || 100),
            packagesCount: Number(row['Packages Count'] || 2),
            basicRate: Number(row['Basic Rate (Excl GST)'] || 0),
            batchNumber: row['Batch Number'] || 'LOT-EXCEL'
          }));

          await fetch('/api/grn', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              supplierId: sup ? sup.id : 's1',
              supplierName,
              invoiceNumber,
              receivedBy: currentUser.name,
              items
            })
          });
          showNotify('success', 'Successfully imported Material Inward and generated QR packages from Excel!');
          fetchData();
        }
      } catch (err: any) {
        showNotify('error', `Excel import failed: ${err.message}`);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = '';
  };

  if (loading) {
    return (
      <div className="min-h-screen bg-gray-950 text-orange-500 flex items-center justify-center font-serif text-2xl">
        <div className="flex items-center gap-3">
          <RefreshCw className="animate-spin" size={36} />
          Loading Store Inward & Outward Management System...
        </div>
      </div>
    );
  }

  if (!currentUser) {
    return (
      <div className="min-h-screen bg-gray-950 text-gray-100 flex items-center justify-center p-4 font-serif text-base">
        <div className="bg-gray-900 border-2 border-orange-600 rounded-lg p-8 max-w-md w-full shadow-2xl">
          <div className="text-center mb-6">
            <div className="inline-flex p-3 bg-orange-600 text-black rounded-full mb-3 shadow-lg">
              <Package size={44} />
            </div>
            <h1 className="text-2xl font-bold tracking-wide text-orange-500">STORE MANAGEMENT SYSTEM</h1>
            <p className="text-sm text-gray-400 mt-1">Radiance Polymers - Inventory & QR Tracking</p>
          </div>

          {loginError && (
            <div className="mb-4 p-3 bg-red-950 border border-red-600 text-red-200 text-sm rounded">
              {loginError}
            </div>
          )}

          <form onSubmit={handleLogin} className="space-y-4">
            <div>
              <label className="block text-sm font-semibold uppercase tracking-wider text-orange-400 mb-1">Username</label>
              <input
                type="text"
                required
                value={loginForm.username}
                onChange={(e) => setLoginForm({ ...loginForm, username: e.target.value })}
                placeholder="e.g. admin, store1"
                className="w-full bg-gray-950 border border-gray-700 rounded p-3 text-white text-base focus:border-orange-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-sm font-semibold uppercase tracking-wider text-orange-400 mb-1">Password</label>
              <input
                type="password"
                required
                value={loginForm.password}
                onChange={(e) => setLoginForm({ ...loginForm, password: e.target.value })}
                placeholder="••••••"
                className="w-full bg-gray-950 border border-gray-700 rounded p-3 text-white text-base focus:border-orange-500 focus:outline-none"
              />
            </div>
            <button
              type="submit"
              className="w-full bg-orange-600 hover:bg-orange-500 text-black font-bold py-3.5 rounded uppercase tracking-wider transition shadow-lg mt-2 text-base"
            >
              Sign In to Store
            </button>
          </form>

          <div className="mt-6 pt-4 border-t border-gray-800 text-sm text-gray-400 text-center">
            <p className="font-semibold mb-1 text-gray-300">Admin Account: Amol Pokharkar (admin / 123)</p>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gray-950 text-gray-100 flex flex-col font-serif text-base">
      {/* Toast Notification */}
      {notification && (
        <div className={`fixed top-4 right-4 z-50 px-5 py-3.5 rounded shadow-lg border text-base flex items-center gap-2 ${notification.type === 'success' ? 'bg-emerald-950 border-emerald-500 text-emerald-200' : 'bg-red-950 border-red-500 text-red-200'}`}>
          {notification.type === 'success' ? <CheckCircle size={20} /> : <AlertTriangle size={20} />}
          {notification.message}
        </div>
      )}

      {/* Top Bar Header */}
      <header className="bg-gray-900 border-b border-orange-600/40 px-6 py-4 flex items-center justify-between shadow-md">
        <div className="flex items-center gap-3">
          <button onClick={() => setMobileMenuOpen(!mobileMenuOpen)} className="lg:hidden text-orange-500 p-1">
            <Menu size={26} />
          </button>
          <div className="bg-orange-600 text-black p-2.5 rounded shadow">
            <Package size={26} />
          </div>
          <div>
            <h1 className="text-xl font-bold tracking-wider text-orange-500">STORE INWARD & OUTWARD MANAGEMENT SYSTEM</h1>
            <p className="text-sm text-gray-400">Radiance Polymers - Inventory & QR Tracking</p>
          </div>
        </div>

        <div className="flex items-center gap-4">
          <div className="relative hidden md:block w-72">
            <Search className="absolute left-3 top-3 text-gray-400" size={18} />
            <input
              type="text"
              placeholder="Search material, code, QR..."
              value={globalSearch}
              onChange={(e) => setGlobalSearch(e.target.value)}
              className="w-full bg-gray-950 border border-gray-700 rounded-full pl-10 pr-4 py-2 text-sm text-white focus:border-orange-500 focus:outline-none"
            />
          </div>

          <div className="flex items-center gap-2 bg-gray-950 px-4 py-2 rounded border border-gray-800 text-sm">
            <User size={16} className="text-orange-500" />
            <div>
              <span className="font-bold text-gray-200">{currentUser.name}</span>
              <span className="block text-xs text-orange-400">{currentUser.role} ({currentUser.department})</span>
            </div>
          </div>

          <button
            onClick={() => setCurrentUser(null)}
            className="bg-red-950/80 hover:bg-red-900 text-red-200 p-2.5 rounded border border-red-800 text-sm flex items-center gap-1 transition"
            title="Logout"
          >
            <LogOut size={18} />
          </button>
        </div>
      </header>

      {/* Main Container */}
      <div className="flex-1 flex flex-col lg:flex-row">
        {/* Navigation Sidebar */}
        <aside className={`${mobileMenuOpen ? 'block' : 'hidden'} lg:block w-full lg:w-72 bg-gray-900 border-r border-gray-800 p-5 space-y-1.5 text-base no-print`}>
          <div className="text-xs uppercase font-bold tracking-widest text-gray-400 mb-2 px-2">Main Navigation</div>

          {[
            { id: 'dashboard', label: 'Dashboard', icon: BarChart3 },
            { id: 'materials', label: 'Material Master', icon: Package },
            { id: 'suppliers', label: 'Supplier Master', icon: Truck },
            { id: 'grn', label: 'Material Inward', icon: ArrowDownRight },
            { id: 'qr', label: 'QR Code Management', icon: QrCode },
            { id: 'outward', label: 'Material Issue (Outward)', icon: ArrowUpRight },
            { id: 'returns', label: 'Material Return', icon: RotateCcw },
            { id: 'stock', label: 'Current Stock', icon: Layers },
            { id: 'deptStock', label: 'Department Stock', icon: Building },
            { id: 'reports', label: 'Reports Module', icon: FileText },
            { id: 'users', label: 'User Management', icon: Users },
            { id: 'settings', label: 'Settings & Backup', icon: Settings },
          ].map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            return (
              <button
                key={item.id}
                onClick={() => { setActiveTab(item.id); setMobileMenuOpen(false); }}
                className={`w-full flex items-center gap-3.5 px-4 py-3 rounded text-left transition ${isActive ? 'bg-orange-600 text-black font-bold shadow' : 'text-gray-300 hover:bg-gray-800 hover:text-orange-400'}`}
              >
                <Icon size={20} />
                <span>{item.label}</span>
              </button>
            );
          })}
        </aside>

        {/* Content Area */}
        <main className="flex-1 p-8 bg-gray-950 overflow-y-auto">
          {globalSearch.trim() !== '' && (
            <div className="mb-6 bg-gray-900 border border-orange-500/50 p-5 rounded-lg shadow">
              <div className="flex justify-between items-center mb-2">
                <h3 className="text-orange-500 font-bold text-base">Global Search Results for "{globalSearch}"</h3>
                <button onClick={() => setGlobalSearch('')} className="text-sm text-gray-400 hover:text-white">Clear</button>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 text-sm">
                <div className="bg-gray-950 p-4 rounded border border-gray-800">
                  <span className="font-bold text-orange-400">Matching Materials:</span>
                  <ul className="mt-1.5 space-y-1">
                    {dbData.materials.filter((m: any) => m.name.toLowerCase().includes(globalSearch.toLowerCase()) || m.code.toLowerCase().includes(globalSearch.toLowerCase())).map((m: any) => (
                      <li key={m.id} className="text-gray-300">• {m.code} - {m.name} ({m.category}, {m.unit})</li>
                    ))}
                  </ul>
                </div>
                <div className="bg-gray-950 p-4 rounded border border-gray-800">
                  <span className="font-bold text-orange-400">Matching QR Packages:</span>
                  <ul className="mt-1.5 space-y-1">
                    {dbData.qrPackages.filter((p: any) => p.qrId.toLowerCase().includes(globalSearch.toLowerCase()) || p.supplierName.toLowerCase().includes(globalSearch.toLowerCase()) || p.materialName.toLowerCase().includes(globalSearch.toLowerCase())).map((p: any) => (
                      <li key={p.id} className="text-gray-300">• {p.qrId} | {p.materialName} | Balance: {p.currentBalance} {p.unit} ({p.currentLocation})</li>
                    ))}
                  </ul>
                </div>
              </div>
            </div>
          )}

          {/* 1. DASHBOARD TAB */}
          {activeTab === 'dashboard' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Store Dashboard & Overview</h2>
                  <p className="text-sm text-gray-400">Real-time stock levels, material movement and quick actions.</p>
                </div>
                <div className="flex gap-3">
                  <button onClick={() => setActiveTab('grn')} className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow">
                    <ArrowDownRight size={18} /> Received Material
                  </button>
                  <button onClick={() => setActiveTab('outward')} className="bg-gray-800 hover:bg-gray-700 text-orange-400 border border-orange-500/50 px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow">
                    <ArrowUpRight size={18} /> Issue Material
                  </button>
                  <button onClick={() => setQrScanModal(true)} className="bg-gray-800 hover:bg-gray-700 text-white border border-gray-700 px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow">
                    <QrCode size={18} /> Scan QR
                  </button>
                </div>
              </div>

              {/* Stats Grid */}
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5">
                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-orange-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Total Raw Material Stock</span>
                  <div className="text-3xl font-bold text-white mt-1.5">{stats.totalRM.toLocaleString()} <span className="text-sm font-normal text-gray-400">KG</span></div>
                </div>
                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-orange-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Total BOP Stock</span>
                  <div className="text-3xl font-bold text-white mt-1.5">{stats.totalBOP.toLocaleString()} <span className="text-sm font-normal text-gray-400">Units</span></div>
                </div>
                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-orange-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Total Consumables Stock</span>
                  <div className="text-3xl font-bold text-white mt-1.5">{stats.totalConsumable.toLocaleString()} <span className="text-sm font-normal text-gray-400">Qty</span></div>
                </div>
                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-orange-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Available Store Stock</span>
                  <div className="text-3xl font-bold text-orange-400 mt-1.5">{stats.storeStock.toLocaleString()}</div>
                </div>

                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-emerald-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Today's Inward Quantity</span>
                  <div className="text-3xl font-bold text-emerald-400 mt-1.5">{stats.todaysInward.toLocaleString()}</div>
                </div>
                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-amber-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Today's Outward Quantity</span>
                  <div className="text-3xl font-bold text-amber-400 mt-1.5">{stats.todaysOutward.toLocaleString()}</div>
                </div>
                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-blue-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Total Material Issued</span>
                  <div className="text-3xl font-bold text-blue-400 mt-1.5">{stats.totalIssued.toLocaleString()}</div>
                </div>
                <div className="bg-gray-900 border border-gray-800 p-5 rounded-lg shadow-md border-l-4 border-l-purple-500">
                  <span className="text-xs uppercase tracking-wider text-gray-400">Total Material Returned</span>
                  <div className="text-3xl font-bold text-purple-400 mt-1.5">{stats.totalReturned.toLocaleString()}</div>
                </div>
              </div>
            </div>
          )}

          {/* 2. MATERIAL MASTER TAB */}
          {activeTab === 'materials' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Material Master</h2>
                  <p className="text-sm text-gray-400">Manage Raw Materials, BOP, and Consumables catalog with purchase basic rates (excl. GST).</p>
                </div>
                <div className="flex flex-wrap gap-2.5">
                  <button
                    onClick={() => downloadTemplate('materials')}
                    className="bg-gray-800 hover:bg-gray-700 text-orange-400 border border-gray-700 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                  >
                    <Download size={16} /> Download Excel Template
                  </button>
                  <label className="bg-orange-600 hover:bg-orange-500 text-black px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow cursor-pointer">
                    <Upload size={16} /> Upload Excel Data
                    <input type="file" accept=".xlsx, .xls, .csv" onChange={(e) => handleExcelUpload(e, 'materials')} className="hidden" />
                  </label>
                  {currentUser.role === 'Admin' && (
                    <button
                      onClick={() => {
                        setEditingMaterial(null);
                        setMaterialForm({ code: `RM-${Math.floor(100 + Math.random() * 900)}`, name: '', category: 'Raw Material', description: '', unit: 'KG', minStockLevel: 100, basicRate: 0 });
                        setMaterialModalOpen(true);
                      }}
                      className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                    >
                      <Plus size={18} /> Add Material
                    </button>
                  )}
                </div>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Material Code</th>
                        <th className="pb-3.5">Material Name</th>
                        <th className="pb-3.5">Category</th>
                        <th className="pb-3.5">Unit</th>
                        <th className="pb-3.5">Basic Rate (₹ / Unit Excl. GST)</th>
                        <th className="pb-3.5">Min Level</th>
                        <th className="pb-3.5">Description</th>
                        {currentUser.role === 'Admin' && <th className="pb-3.5 text-right">Actions</th>}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.materials.length === 0 ? (
                        <tr>
                          <td colSpan={8} className="py-12 text-center text-gray-400">
                            <Package size={40} className="mx-auto mb-2 text-orange-500 opacity-40" />
                            <p className="font-semibold text-gray-300">No materials present.</p>
                            <p className="text-xs text-gray-500 mt-1">Download the Excel template above, fill in your company data with basic rates, and upload it.</p>
                          </td>
                        </tr>
                      ) : (
                        dbData.materials.map((m: any) => (
                          <tr key={m.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-mono text-orange-400 font-bold">{m.code}</td>
                            <td className="py-3.5 font-bold text-white">{m.name}</td>
                            <td className="py-3.5">
                              <span className="px-2.5 py-1 bg-gray-800 text-orange-300 rounded text-xs font-semibold">{m.category}</span>
                            </td>
                            <td className="py-3.5 text-gray-300">{m.unit}</td>
                            <td className="py-3.5 font-bold text-emerald-400">₹ {Number(m.basicRate || 0).toFixed(2)}</td>
                            <td className="py-3.5 text-gray-300">{m.minStockLevel || '-'}</td>
                            <td className="py-3.5 text-gray-400">{m.description || '-'}</td>
                            {currentUser.role === 'Admin' && (
                              <td className="py-3.5 text-right space-x-2">
                                <button
                                  onClick={() => {
                                    setEditingMaterial(m);
                                    setMaterialForm({ code: m.code, name: m.name, category: m.category, description: m.description || '', unit: m.unit, minStockLevel: m.minStockLevel || 100, basicRate: m.basicRate || 0 });
                                    setMaterialModalOpen(true);
                                  }}
                                  className="text-orange-400 hover:text-orange-300 p-1"
                                  title="Edit"
                                >
                                  <Edit size={18} />
                                </button>
                                <button
                                  onClick={async () => {
                                    if (confirm(`Are you sure you want to delete material ${m.name}?`)) {
                                      const res = await fetch(`/api/materials/${m.id}`, { method: 'DELETE' });
                                      if (res.ok) {
                                        showNotify('success', 'Material deleted successfully.');
                                        fetchData();
                                      }
                                    }
                                  }}
                                  className="text-red-400 hover:text-red-300 p-1"
                                  title="Delete"
                                >
                                  <Trash2 size={18} />
                                </button>
                              </td>
                            )}
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 3. SUPPLIER MASTER TAB */}
          {activeTab === 'suppliers' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Supplier Master</h2>
                  <p className="text-sm text-gray-400">Manage suppliers, contacts, or bulk upload via Excel template.</p>
                </div>
                <div className="flex flex-wrap gap-2.5">
                  <button
                    onClick={() => downloadTemplate('suppliers')}
                    className="bg-gray-800 hover:bg-gray-700 text-orange-400 border border-gray-700 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                  >
                    <Download size={16} /> Download Excel Template
                  </button>
                  <label className="bg-orange-600 hover:bg-orange-500 text-black px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow cursor-pointer">
                    <Upload size={16} /> Upload Excel Data
                    <input type="file" accept=".xlsx, .xls, .csv" onChange={(e) => handleExcelUpload(e, 'suppliers')} className="hidden" />
                  </label>
                  {currentUser.role === 'Admin' && (
                    <button
                      onClick={() => {
                        setEditingSupplier(null);
                        setSupplierForm({ code: `SUP-0${dbData.suppliers.length + 1}`, name: '', contactPerson: '', mobile: '', address: '', gst: '' });
                        setSupplierModalOpen(true);
                      }}
                      className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                    >
                      <Plus size={18} /> Add Supplier
                    </button>
                  )}
                </div>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Supplier Code</th>
                        <th className="pb-3.5">Supplier Name</th>
                        <th className="pb-3.5">Contact Person</th>
                        <th className="pb-3.5">Mobile</th>
                        <th className="pb-3.5">GST Number</th>
                        <th className="pb-3.5">Address</th>
                        {currentUser.role === 'Admin' && <th className="pb-3.5 text-right">Actions</th>}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.suppliers.length === 0 ? (
                        <tr>
                          <td colSpan={7} className="py-12 text-center text-gray-400">
                            <Truck size={40} className="mx-auto mb-2 text-orange-500 opacity-40" />
                            <p className="font-semibold text-gray-300">No suppliers present.</p>
                            <p className="text-xs text-gray-500 mt-1">Download the Excel template above, add your company suppliers, and upload it.</p>
                          </td>
                        </tr>
                      ) : (
                        dbData.suppliers.map((s: any) => (
                          <tr key={s.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-mono text-orange-400 font-bold">{s.code}</td>
                            <td className="py-3.5 font-bold text-white">{s.name}</td>
                            <td className="py-3.5 text-gray-300">{s.contactPerson}</td>
                            <td className="py-3.5 text-gray-300">{s.mobile}</td>
                            <td className="py-3.5 font-mono text-gray-400">{s.gst || '-'}</td>
                            <td className="py-3.5 text-gray-400">{s.address}</td>
                            {currentUser.role === 'Admin' && (
                              <td className="py-3.5 text-right">
                                <button
                                  onClick={() => {
                                    setEditingSupplier(s);
                                    setSupplierForm({ code: s.code, name: s.name, contactPerson: s.contactPerson, mobile: s.mobile, address: s.address, gst: s.gst || '' });
                                    setSupplierModalOpen(true);
                                  }}
                                  className="text-orange-400 hover:text-orange-300 p-1"
                                  title="Edit"
                                >
                                  <Edit size={18} />
                                </button>
                              </td>
                            )}
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 4. MATERIAL INWARD TAB */}
          {activeTab === 'grn' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Material Inward</h2>
                  <p className="text-sm text-gray-400">Receive materials from suppliers with purchase basic rates (excl. GST) and generate QR packages.</p>
                </div>
                <div className="flex flex-wrap gap-2.5">
                  <button
                    onClick={() => downloadTemplate('grn')}
                    className="bg-gray-800 hover:bg-gray-700 text-orange-400 border border-gray-700 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                  >
                    <Download size={16} /> Download Excel Template
                  </button>
                  <label className="bg-orange-600 hover:bg-orange-500 text-black px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow cursor-pointer">
                    <Upload size={16} /> Upload Excel Inward
                    <input type="file" accept=".xlsx, .xls, .csv" onChange={(e) => handleExcelUpload(e, 'grn')} className="hidden" />
                  </label>
                  <button
                    onClick={() => setGrnModalOpen(true)}
                    className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                  >
                    <Plus size={18} /> Create Inward
                  </button>
                </div>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="flex justify-between items-center mb-4">
                  <h3 className="text-base font-bold text-orange-400 uppercase tracking-wider">Inward History & QR Packages</h3>
                  <button onClick={() => exportToExcel(dbData.grn.flatMap((g: any) => g.items.map((i: any) => ({ 'Inward Number': g.grnNumber, 'Date': g.date.split('T')[0], 'Supplier Name': g.supplierName, 'Invoice Number': g.invoiceNumber, 'Material Code': i.materialCode, 'Material Name': i.materialName, 'Received Qty': i.receivedQty, 'Basic Rate (Excl GST)': i.basicRate || 0, 'Packages Count': i.packagesCount, 'Unit': i.unit, 'Batch Number': i.batchNumber }))), 'Material_Inward_Register')} className="bg-gray-800 hover:bg-gray-700 text-orange-400 px-3.5 py-2 rounded text-sm font-bold flex items-center gap-1.5 border border-gray-700">
                    <Download size={16} /> Export Excel
                  </button>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Inward Number</th>
                        <th className="pb-3.5">Date</th>
                        <th className="pb-3.5">Supplier Name</th>
                        <th className="pb-3.5">Invoice No.</th>
                        <th className="pb-3.5">Items Received</th>
                        <th className="pb-3.5">Received By</th>
                        <th className="pb-3.5 text-right">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.grn.length === 0 ? (
                        <tr><td colSpan={7} className="py-12 text-center text-gray-400">No inward entries found. Upload an Excel inward sheet or click "Create Inward".</td></tr>
                      ) : (
                        dbData.grn.map((g: any) => (
                          <tr key={g.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-mono text-orange-400 font-bold">{g.grnNumber}</td>
                            <td className="py-3.5 text-gray-300">{g.date.split('T')[0]}</td>
                            <td className="py-3.5 font-bold text-white">{g.supplierName}</td>
                            <td className="py-3.5 text-gray-300">{g.invoiceNumber || '-'}</td>
                            <td className="py-3.5">
                              <span className="text-gray-200">
                                {g.items.map((i: any) => `${i.receivedQty} ${i.unit} @ ₹${i.basicRate || 0} (${i.materialName})`).join(' | ')}
                              </span>
                            </td>
                            <td className="py-3.5 text-gray-400">{g.receivedBy}</td>
                            <td className="py-3.5 text-right">
                              <button
                                onClick={() => {
                                  const pkgs = dbData.qrPackages.filter((p: any) => p.grnNumber === g.grnNumber);
                                  setPrintQrModal({ grn: g, packages: pkgs });
                                }}
                                className="bg-gray-800 hover:bg-gray-700 text-orange-400 px-3 py-1.5 rounded text-sm flex items-center gap-1.5 border border-gray-700 ml-auto"
                              >
                                <QrCode size={16} /> Print QR Stickers
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 5. QR CODE MANAGEMENT TAB */}
          {activeTab === 'qr' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">QR Code Management & Scanner</h2>
                  <p className="text-sm text-gray-400">Track package-wise balance, location, and print QR stickers.</p>
                </div>
                <div className="flex gap-3">
                  <button onClick={() => setQrScanModal(true)} className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow">
                    <QrCode size={18} /> Open QR Scanner
                  </button>
                  <button onClick={() => {
                    const exportData = dbData.qrPackages.map((pkg: any, idx: number) => ({
                      'Sr No': idx + 1,
                      'Inward Number': pkg.grnNumber,
                      'Material Code': pkg.materialCode,
                      'Material Name': pkg.materialName,
                      'Category': pkg.category,
                      'Supplier Name': pkg.supplierName,
                      'Original Qty': pkg.originalQty,
                      'Current Balance': pkg.currentBalance,
                      'Unit': pkg.unit,
                      'Batch Number': pkg.batchNumber,
                      'Current Location': pkg.currentLocation,
                      'Status': pkg.status
                    }));
                    exportToExcel(exportData, 'QR_Code_Management_Register');
                  }} className="bg-gray-800 hover:bg-gray-700 text-orange-400 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 border border-gray-700">
                    <Download size={16} /> Export Excel
                  </button>
                </div>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Sr. No</th>
                        <th className="pb-3.5">Inward No.</th>
                        <th className="pb-3.5">Material Code</th>
                        <th className="pb-3.5">Material Name</th>
                        <th className="pb-3.5">Supplier Name</th>
                        <th className="pb-3.5">Original Qty</th>
                        <th className="pb-3.5">Current Balance</th>
                        <th className="pb-3.5">Location</th>
                        <th className="pb-3.5">Status</th>
                        <th className="pb-3.5 text-right">Sticker</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.qrPackages.length === 0 ? (
                        <tr><td colSpan={10} className="py-12 text-center text-gray-400">No QR packages generated yet.</td></tr>
                      ) : (
                        dbData.qrPackages.map((pkg: any, idx: number) => (
                          <tr key={pkg.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-bold text-gray-300">{idx + 1}</td>
                            <td className="py-3.5 text-gray-300">{pkg.grnNumber}</td>
                            <td className="py-3.5 font-mono font-bold text-orange-400">{pkg.materialCode}</td>
                            <td className="py-3.5 text-white font-semibold">{pkg.materialName}</td>
                            <td className="py-3.5 text-gray-300">{pkg.supplierName}</td>
                            <td className="py-3.5 text-gray-300">{pkg.originalQty} {pkg.unit}</td>
                            <td className="py-3.5 font-bold text-orange-400">{pkg.currentBalance} {pkg.unit}</td>
                            <td className="py-3.5 text-gray-300">{pkg.currentLocation}</td>
                            <td className="py-3.5">
                              <span className={`px-2.5 py-1 rounded text-xs font-bold ${pkg.status === 'Active' ? 'bg-emerald-950 text-emerald-400 border border-emerald-800' : 'bg-gray-800 text-gray-400'}`}>
                                {pkg.status}
                              </span>
                            </td>
                            <td className="py-3.5 text-right">
                              <button
                                onClick={() => setPrintQrModal({ grn: { grnNumber: pkg.grnNumber, supplierName: pkg.supplierName }, packages: [pkg] })}
                                className="bg-gray-800 hover:bg-gray-700 text-orange-400 p-2 rounded border border-gray-700 ml-auto"
                                title="Print Sticker"
                              >
                                <Printer size={18} />
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 6. MATERIAL ISSUE (OUTWARD) TAB */}
          {activeTab === 'outward' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Material Issue to Department (Outward)</h2>
                  <p className="text-sm text-gray-400">Scan QR codes and issue materials to Moulding, Assembly, Dispatch, or Quality.</p>
                </div>
                <div className="flex gap-3">
                  <button onClick={() => setOutwardModalOpen(true)} className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow">
                    <Plus size={18} /> New Material Outward
                  </button>
                  <button onClick={() => {
                    const exportData = dbData.outward.flatMap((o: any, idx: number) => o.items.map((i: any) => ({
                      'Outward No': idx + 1,
                      'Date': o.date.split('T')[0],
                      'Department': o.department,
                      'Issued By': o.issuedBy,
                      'Material Code': i.materialCode,
                      'Material Name': i.materialName,
                      'Issue Qty': i.issueQty,
                      'Received By Employee': i.receivingEmployee
                    })));
                    exportToExcel(exportData, 'Material_Outward_Register');
                  }} className="bg-gray-800 hover:bg-gray-700 text-orange-400 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 border border-gray-700">
                    <Download size={16} /> Export Excel
                  </button>
                </div>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Outward No.</th>
                        <th className="pb-3.5">Date</th>
                        <th className="pb-3.5">Department</th>
                        <th className="pb-3.5">Items Issued (QR & Qty)</th>
                        <th className="pb-3.5">Issued By</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.outward.length === 0 ? (
                        <tr><td colSpan={5} className="py-12 text-center text-gray-400">No outward issuances recorded.</td></tr>
                      ) : (
                        dbData.outward.map((o: any, idx: number) => (
                          <tr key={o.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-mono text-orange-400 font-bold">{idx + 1}</td>
                            <td className="py-3.5 text-gray-300">{o.date.split('T')[0]}</td>
                            <td className="py-3.5">
                              <span className="px-2.5 py-1 bg-orange-950 text-orange-300 rounded text-xs font-bold border border-orange-800">{o.department}</span>
                            </td>
                            <td className="py-3.5">
                              {o.items.map((i: any, iIdx: number) => (
                                <div key={iIdx} className="text-gray-200">
                                  • <span className="font-mono text-orange-400">{i.qrId}</span>: {i.materialName} - <strong className="text-white">{i.issueQty}</strong> (Emp: {i.receivingEmployee})
                                </div>
                              ))}
                            </td>
                            <td className="py-3.5 text-gray-400">{o.issuedBy}</td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 7. MATERIAL RETURN TAB */}
          {activeTab === 'returns' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Material Return from Department</h2>
                  <p className="text-sm text-gray-400">Return unused or scrap/damaged materials from departments back to store.</p>
                </div>
                <div className="flex gap-3">
                  <button onClick={() => setReturnModalOpen(true)} className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow">
                    <Plus size={18} /> New Material Return
                  </button>
                  <button onClick={() => {
                    const exportData = dbData.returns.map((r: any, idx: number) => ({
                      'Sr No': idx + 1,
                      'Return No': r.returnNumber,
                      'Date': r.date.split('T')[0],
                      'Department': r.department,
                      'Material Code': r.materialCode,
                      'Material Name': r.materialName,
                      'Return Qty': r.returnQty,
                      'Material Condition': r.materialCondition,
                      'Returned By Employee': r.returnedByEmployee
                    }));
                    exportToExcel(exportData, 'Material_Return_Register');
                  }} className="bg-gray-800 hover:bg-gray-700 text-orange-400 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 border border-gray-700">
                    <Download size={16} /> Export Excel
                  </button>
                </div>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Sr. No</th>
                        <th className="pb-3.5">Return No.</th>
                        <th className="pb-3.5">Date</th>
                        <th className="pb-3.5">Department</th>
                        <th className="pb-3.5">Material Name</th>
                        <th className="pb-3.5">Return Qty</th>
                        <th className="pb-3.5">Condition</th>
                        <th className="pb-3.5">Returned By</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.returns.length === 0 ? (
                        <tr><td colSpan={8} className="py-12 text-center text-gray-400">No material returns recorded.</td></tr>
                      ) : (
                        dbData.returns.map((r: any, idx: number) => (
                          <tr key={r.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-bold text-gray-300">{idx + 1}</td>
                            <td className="py-3.5 font-mono text-orange-400 font-bold">{r.returnNumber}</td>
                            <td className="py-3.5 text-gray-300">{r.date.split('T')[0]}</td>
                            <td className="py-3.5 font-semibold text-white">{r.department}</td>
                            <td className="py-3.5 text-white">{r.materialName} <span className="font-mono text-xs text-gray-400">({r.materialCode})</span></td>
                            <td className="py-3.5 font-bold text-white">{r.returnQty}</td>
                            <td className="py-3.5">
                              <span className={`px-2.5 py-1 rounded text-xs font-bold ${r.materialCondition === 'Usable' ? 'bg-emerald-950 text-emerald-400 border border-emerald-800' : 'bg-red-950 text-red-400 border border-red-800'}`}>
                                {r.materialCondition}
                              </span>
                            </td>
                            <td className="py-3.5 text-gray-400">{r.returnedByEmployee}</td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 8. CURRENT STOCK TAB */}
          {activeTab === 'stock' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Current Stock Register</h2>
                  <p className="text-sm text-gray-400">Material-wise summary of received, issued, returned and store stock (highlighted red if below minimum target stock level).</p>
                </div>
                <button onClick={() => exportToExcel(dbData.materials.map((m: any) => {
                  const pkgs = dbData.qrPackages.filter((p: any) => p.materialCode === m.code);
                  const storeStock = pkgs.reduce((acc: number, p: any) => p.currentLocation.includes('Store') ? acc + p.currentBalance : acc, 0);
                  const totalRec = pkgs.reduce((acc: number, p: any) => acc + p.originalQty, 0);
                  return { 'Material Code': m.code, 'Material Name': m.name, 'Category': m.category, 'Unit': m.unit, 'Basic Rate (Excl GST)': m.basicRate || 0, 'Min Stock Level': m.minStockLevel || 0, 'Store Stock': storeStock, 'Total Received': totalRec };
                }), 'Current_Stock_Register')} className="bg-gray-800 hover:bg-gray-700 text-orange-400 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 border border-gray-700">
                  <Download size={16} /> Export Excel
                </button>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Material Code</th>
                        <th className="pb-3.5">Material Name</th>
                        <th className="pb-3.5">Category</th>
                        <th className="pb-3.5">Unit</th>
                        <th className="pb-3.5">Basic Rate (₹)</th>
                        <th className="pb-3.5">Min Stock Level</th>
                        <th className="pb-3.5">Total Received</th>
                        <th className="pb-3.5">Store Stock</th>
                        <th className="pb-3.5">Active Packages</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.materials.length === 0 ? (
                        <tr><td colSpan={9} className="py-12 text-center text-gray-400">No materials configured in Material Master.</td></tr>
                      ) : (
                        dbData.materials.map((m: any) => {
                          const pkgs = dbData.qrPackages.filter((p: any) => p.materialCode === m.code);
                          const storeStock = pkgs.reduce((acc: number, p: any) => p.currentLocation.includes('Store') ? acc + p.currentBalance : acc, 0);
                          const totalRec = pkgs.reduce((acc: number, p: any) => acc + p.originalQty, 0);
                          const minLevel = m.minStockLevel || 0;
                          const isBelowTarget = storeStock < minLevel;

                          return (
                            <tr key={m.id} className="hover:bg-gray-950">
                              <td className="py-3.5 font-mono text-orange-400 font-bold">{m.code}</td>
                              <td className="py-3.5 font-bold text-white">{m.name}</td>
                              <td className="py-3.5">
                                <span className="px-2.5 py-1 bg-gray-800 text-orange-300 rounded text-xs">{m.category}</span>
                              </td>
                              <td className="py-3.5 text-gray-300">{m.unit}</td>
                              <td className="py-3.5 text-emerald-400 font-semibold">₹ {Number(m.basicRate || 0).toFixed(2)}</td>
                              <td className="py-3.5 text-gray-300">{minLevel}</td>
                              <td className="py-3.5 text-gray-300">{totalRec} {m.unit}</td>
                              <td className={`py-3.5 font-bold ${isBelowTarget ? 'text-red-400 bg-red-950/40 px-2 rounded' : 'text-orange-400'}`}>
                                {storeStock} {m.unit} {isBelowTarget && <span className="text-xs text-red-300 font-normal">(Below Target!)</span>}
                              </td>
                              <td className="py-3.5 text-gray-400">{pkgs.filter((p: any) => p.status === 'Active').length} packages</td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 9. DEPARTMENT STOCK TAB */}
          {activeTab === 'deptStock' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Department-wise Stock & Issue Register</h2>
                  <p className="text-sm text-gray-400">View material holdings and consumption across Moulding, Assembly, Dispatch, and Quality.</p>
                </div>
                <button onClick={() => exportToExcel(dbData.outward.flatMap((o: any) => o.items.map((i: any) => ({ 'Department': o.department, 'Outward No': o.outwardNumber, 'Date': o.date.split('T')[0], 'Material Code': i.materialCode, 'Material Name': i.materialName, 'Issued Qty': i.issueQty, 'Receiver': i.receivingEmployee }))), 'Department_Stock_Register')} className="bg-gray-800 hover:bg-gray-700 text-orange-400 px-3.5 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 border border-gray-700">
                  <Download size={16} /> Export Excel
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-4 gap-5">
                {['Moulding', 'Assembly', 'Dispatch', 'Quality'].map((dept) => {
                  const deptOutward = dbData.outward.filter((o: any) => o.department === dept);
                  const totalDeptQty = deptOutward.reduce((acc: number, o: any) => acc + o.items.reduce((sum: number, itm: any) => sum + itm.issueQty, 0), 0);
                  return (
                    <div key={dept} className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow border-t-4 border-t-orange-500">
                      <h3 className="font-bold text-orange-400 text-base">{dept} Department</h3>
                      <div className="text-3xl font-bold text-white mt-2">{totalDeptQty} <span className="text-sm font-normal text-gray-400">Units Issued</span></div>
                      <div className="mt-3 text-sm text-gray-400">Transactions: {deptOutward.length}</div>
                    </div>
                  );
                })}
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow mt-6">
                <h3 className="text-base font-bold text-orange-400 uppercase tracking-wider mb-3">All Department Issuance Detail Log</h3>
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Department</th>
                        <th className="pb-3.5">Outward No.</th>
                        <th className="pb-3.5">Date</th>
                        <th className="pb-3.5">Material Name & Code</th>
                        <th className="pb-3.5">Issued Qty</th>
                        <th className="pb-3.5">Receiver Employee</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.outward.flatMap((o: any) => o.items.map((i: any) => ({ ...i, department: o.department, outwardNumber: o.outwardNumber, date: o.date }))).map((row: any, idx: number) => (
                        <tr key={idx} className="hover:bg-gray-950">
                          <td className="py-3.5 font-bold text-orange-400">{row.department}</td>
                          <td className="py-3.5 font-mono text-gray-300">{row.outwardNumber}</td>
                          <td className="py-3.5 text-gray-400">{row.date.split('T')[0]}</td>
                          <td className="py-3.5 text-white">{row.materialName} <span className="font-mono text-xs text-gray-400">({row.materialCode})</span></td>
                          <td className="py-3.5 font-bold text-white">{row.issueQty}</td>
                          <td className="py-3.5 text-gray-300">{row.receivingEmployee || '-'}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 10. REPORTS MODULE TAB */}
          {activeTab === 'reports' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">Comprehensive Reports Module</h2>
                  <p className="text-sm text-gray-400">Generate part-wise, day-wise, month-wise, supplier-wise, and QR-wise reports.</p>
                </div>
                <div className="flex gap-3">
                  <select
                    value={reportType}
                    onChange={(e) => setReportType(e.target.value)}
                    className="bg-gray-900 border border-gray-700 rounded px-4 py-2 text-sm text-white focus:border-orange-500"
                  >
                    <option value="part">Part-wise Report</option>
                    <option value="supplier">Supplier-wise Report</option>
                    <option value="qr">QR Code-wise Report</option>
                  </select>
                  <button
                    onClick={() => {
                      if (reportType === 'part') exportToExcel(dbData.materials, 'Part_Wise_Report');
                      if (reportType === 'supplier') exportToExcel(dbData.suppliers, 'Supplier_Wise_Report');
                      if (reportType === 'qr') exportToExcel(dbData.qrPackages, 'QR_Code_Wise_Report');
                    }}
                    className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                  >
                    <Download size={16} /> Download Excel
                  </button>
                </div>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <h3 className="text-base font-bold text-orange-400 uppercase tracking-wider mb-3">
                  Report View: {reportType.toUpperCase()} REPORT
                </h3>

                {reportType === 'part' && (
                  <div className="overflow-x-auto">
                    <table className="w-full text-left text-sm">
                      <thead>
                        <tr className="border-b border-gray-800 text-gray-400">
                          <th className="pb-3.5">Code</th>
                          <th className="pb-3.5">Name</th>
                          <th className="pb-3.5">Category</th>
                          <th className="pb-3.5">Unit</th>
                          <th className="pb-3.5">Basic Rate (₹)</th>
                          <th className="pb-3.5">Min Level</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-800">
                        {dbData.materials.map((m: any) => (
                          <tr key={m.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-mono text-orange-400 font-bold">{m.code}</td>
                            <td className="py-3.5 text-white font-bold">{m.name}</td>
                            <td className="py-3.5 text-gray-300">{m.category}</td>
                            <td className="py-3.5 text-gray-300">{m.unit}</td>
                            <td className="py-3.5 text-emerald-400 font-semibold">₹ {Number(m.basicRate || 0).toFixed(2)}</td>
                            <td className="py-3.5 text-gray-300">{m.minStockLevel}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}

                {reportType === 'supplier' && (
                  <div className="overflow-x-auto">
                    <table className="w-full text-left text-sm">
                      <thead>
                        <tr className="border-b border-gray-800 text-gray-400">
                          <th className="pb-3.5">Supplier Name</th>
                          <th className="pb-3.5">Code</th>
                          <th className="pb-3.5">Contact Person</th>
                          <th className="pb-3.5">Mobile</th>
                          <th className="pb-3.5">GST</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-800">
                        {dbData.suppliers.map((s: any) => (
                          <tr key={s.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-bold text-white">{s.name}</td>
                            <td className="py-3.5 font-mono text-orange-400">{s.code}</td>
                            <td className="py-3.5 text-gray-300">{s.contactPerson}</td>
                            <td className="py-3.5 text-gray-300">{s.mobile}</td>
                            <td className="py-3.5 text-gray-400">{s.gst}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}

                {reportType === 'qr' && (
                  <div className="overflow-x-auto">
                    <table className="w-full text-left text-sm">
                      <thead>
                        <tr className="border-b border-gray-800 text-gray-400">
                          <th className="pb-3.5">QR ID</th>
                          <th className="pb-3.5">Material</th>
                          <th className="pb-3.5">Supplier</th>
                          <th className="pb-3.5">Balance</th>
                          <th className="pb-3.5">Location</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-800">
                        {dbData.qrPackages.map((p: any) => (
                          <tr key={p.id} className="hover:bg-gray-950">
                            <td className="py-3.5 font-mono text-orange-400 font-bold">{p.qrId}</td>
                            <td className="py-3.5 text-white">{p.materialName}</td>
                            <td className="py-3.5 text-gray-300">{p.supplierName}</td>
                            <td className="py-3.5 font-bold text-orange-400">{p.currentBalance} {p.unit}</td>
                            <td className="py-3.5 text-gray-300">{p.currentLocation}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            </div>
          )}

          {/* 11. USER MANAGEMENT TAB */}
          {activeTab === 'users' && (
            <div className="space-y-6">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 border-b border-gray-800 pb-5">
                <div>
                  <h2 className="text-2xl font-bold text-orange-500">User Management & Access Control</h2>
                  <p className="text-sm text-gray-400">Manage Admin (Amol Pokharkar), Store Employee, and Department User accounts.</p>
                </div>
                {currentUser.role === 'Admin' && (
                  <button
                    onClick={() => {
                      setEditingUser(null);
                      setUserForm({ username: '', name: '', role: 'Store Employee', department: 'Store', password: '123' });
                      setUserModalOpen(true);
                    }}
                    className="bg-orange-600 hover:bg-orange-500 text-black px-4 py-2.5 rounded text-sm font-bold flex items-center gap-1.5 shadow"
                  >
                    <Plus size={18} /> Add New User
                  </button>
                )}
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-5 shadow">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-gray-800 text-gray-400">
                        <th className="pb-3.5">Username</th>
                        <th className="pb-3.5">Full Name</th>
                        <th className="pb-3.5">Role</th>
                        <th className="pb-3.5">Department</th>
                        {currentUser.role === 'Admin' && <th className="pb-3.5 text-right">Actions</th>}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800">
                      {dbData.users.map((u: any) => (
                        <tr key={u.id} className="hover:bg-gray-950">
                          <td className="py-3.5 font-mono text-orange-400 font-bold">{u.username}</td>
                          <td className="py-3.5 text-white font-bold">{u.name}</td>
                          <td className="py-3.5">
                            <span className="px-2.5 py-1 bg-gray-800 text-orange-300 rounded text-xs font-semibold">{u.role}</span>
                          </td>
                          <td className="py-3.5 text-gray-300">{u.department}</td>
                          {currentUser.role === 'Admin' && (
                            <td className="py-3.5 text-right space-x-2">
                              <button
                                onClick={() => {
                                  setEditingUser(u);
                                  setUserForm({ username: u.username, name: u.name, role: u.role, department: u.department, password: u.password });
                                  setUserModalOpen(true);
                                }}
                                className="text-orange-400 hover:text-orange-300 p-1"
                              >
                                <Edit size={18} />
                              </button>
                            </td>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* 12. SETTINGS TAB */}
          {activeTab === 'settings' && (
            <div className="space-y-6 max-w-2xl">
              <div className="border-b border-gray-800 pb-5">
                <h2 className="text-2xl font-bold text-orange-500">System Settings & Backup</h2>
                <p className="text-sm text-gray-400">Manage database backup, restore, and system configuration.</p>
              </div>

              <div className="bg-gray-900 border border-gray-800 rounded-lg p-6 shadow space-y-4">
                <h3 className="text-base font-bold text-orange-400 uppercase tracking-wider">Database Backup & Restore</h3>
                <p className="text-sm text-gray-300">Download a complete backup of all store transactions, materials, suppliers, and QR codes.</p>
                
                <div className="flex gap-4 pt-2">
                  <button
                    onClick={async () => {
                      const res = await fetch('/api/backup');
                      const data = await res.json();
                      const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
                      const url = URL.createObjectURL(blob);
                      const a = document.createElement('a');
                      a.href = url;
                      a.download = `store_system_backup_${new Date().toISOString().split('T')[0]}.json`;
                      a.click();
                      showNotify('success', 'Backup downloaded successfully.');
                    }}
                    className="bg-orange-600 hover:bg-orange-500 text-black px-5 py-3 rounded text-sm font-bold flex items-center gap-2 shadow"
                  >
                    <Download size={18} /> Download Full System Backup
                  </button>
                </div>
              </div>
            </div>
          )}
        </main>
      </div>

      {/* --- MODALS --- */}

      {/* MATERIAL MODAL */}
      {materialModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-orange-600 rounded-lg p-6 max-w-lg w-full shadow-2xl font-serif text-sm">
            <div className="flex justify-between items-center mb-4 border-b border-gray-800 pb-3">
              <h3 className="text-xl font-bold text-orange-500">{editingMaterial ? 'Edit Material' : 'Add New Material'}</h3>
              <button onClick={() => setMaterialModalOpen(false)} className="text-gray-400 hover:text-white"><X size={22} /></button>
            </div>
            <form onSubmit={async (e) => {
              e.preventDefault();
              const url = editingMaterial ? `/api/materials/${editingMaterial.id}` : '/api/materials';
              const method = editingMaterial ? 'PUT' : 'POST';
              const res = await fetch(url, {
                method,
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(materialForm)
              });
              if (res.ok) {
                showNotify('success', editingMaterial ? 'Material updated!' : 'Material added!');
                setMaterialModalOpen(false);
                fetchData();
              }
            }} className="space-y-4">
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Material Code (Unique)</label>
                  <input
                    type="text"
                    required
                    value={materialForm.code}
                    onChange={(e) => setMaterialForm({ ...materialForm, code: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Category</label>
                  <select
                    value={materialForm.category}
                    onChange={(e) => setMaterialForm({ ...materialForm, category: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  >
                    <option value="Raw Material">Raw Material</option>
                    <option value="BOP">BOP (Bought-Out Parts)</option>
                    <option value="Consumable">Consumable</option>
                  </select>
                </div>
              </div>
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Material Name</label>
                <input
                  type="text"
                  required
                  value={materialForm.name}
                  onChange={(e) => setMaterialForm({ ...materialForm, name: e.target.value })}
                  placeholder="e.g. Polypropylene Granules"
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                />
              </div>
              <div className="grid grid-cols-3 gap-3">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Unit</label>
                  <select
                    value={materialForm.unit}
                    onChange={(e) => setMaterialForm({ ...materialForm, unit: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  >
                    <option value="KG">KG</option>
                    <option value="NOS">NOS</option>
                    <option value="BOX">BOX</option>
                    <option value="LTR">LTR</option>
                    <option value="MTR">MTR</option>
                  </select>
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Basic Rate (₹ Excl. GST)</label>
                  <input
                    type="number"
                    step="0.01"
                    min="0"
                    value={materialForm.basicRate}
                    onChange={(e) => setMaterialForm({ ...materialForm, basicRate: Number(e.target.value) })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Min Stock Level</label>
                  <input
                    type="number"
                    value={materialForm.minStockLevel}
                    onChange={(e) => setMaterialForm({ ...materialForm, minStockLevel: Number(e.target.value) })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
              </div>
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Description (Optional)</label>
                <textarea
                  value={materialForm.description}
                  onChange={(e) => setMaterialForm({ ...materialForm, description: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  rows={2}
                />
              </div>
              <div className="flex justify-end gap-2 pt-4">
                <button type="button" onClick={() => setMaterialModalOpen(false)} className="px-4 py-2.5 bg-gray-800 text-gray-300 rounded hover:bg-gray-700">Cancel</button>
                <button type="submit" className="px-4 py-2.5 bg-orange-600 text-black font-bold rounded hover:bg-orange-500">Save Material</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* SUPPLIER MODAL */}
      {supplierModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-orange-600 rounded-lg p-6 max-w-lg w-full shadow-2xl font-serif text-sm">
            <div className="flex justify-between items-center mb-4 border-b border-gray-800 pb-3">
              <h3 className="text-xl font-bold text-orange-500">{editingSupplier ? 'Edit Supplier' : 'Add New Supplier'}</h3>
              <button onClick={() => setSupplierModalOpen(false)} className="text-gray-400 hover:text-white"><X size={22} /></button>
            </div>
            <form onSubmit={async (e) => {
              e.preventDefault();
              const url = editingSupplier ? `/api/suppliers/${editingSupplier.id}` : '/api/suppliers';
              const method = editingSupplier ? 'PUT' : 'POST';
              const res = await fetch(url, {
                method,
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(supplierForm)
              });
              if (res.ok) {
                showNotify('success', editingSupplier ? 'Supplier updated!' : 'Supplier added!');
                setSupplierModalOpen(false);
                fetchData();
              }
            }} className="space-y-4">
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Supplier Code</label>
                  <input
                    type="text"
                    required
                    value={supplierForm.code}
                    onChange={(e) => setSupplierForm({ ...supplierForm, code: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Supplier Name</label>
                  <input
                    type="text"
                    required
                    value={supplierForm.name}
                    onChange={(e) => setSupplierForm({ ...supplierForm, name: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Contact Person</label>
                  <input
                    type="text"
                    value={supplierForm.contactPerson}
                    onChange={(e) => setSupplierForm({ ...supplierForm, contactPerson: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Mobile Number</label>
                  <input
                    type="text"
                    value={supplierForm.mobile}
                    onChange={(e) => setSupplierForm({ ...supplierForm, mobile: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
              </div>
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">GST Number</label>
                <input
                  type="text"
                  value={supplierForm.gst}
                  onChange={(e) => setSupplierForm({ ...supplierForm, gst: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                />
              </div>
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Address</label>
                <textarea
                  value={supplierForm.address}
                  onChange={(e) => setSupplierForm({ ...supplierForm, address: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  rows={2}
                />
              </div>
              <div className="flex justify-end gap-2 pt-4">
                <button type="button" onClick={() => setSupplierModalOpen(false)} className="px-4 py-2.5 bg-gray-800 text-gray-300 rounded hover:bg-gray-700">Cancel</button>
                <button type="submit" className="px-4 py-2.5 bg-orange-600 text-black font-bold rounded hover:bg-orange-500">Save Supplier</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* GRN / INWARD MODAL */}
      {grnModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4 overflow-y-auto">
          <div className="bg-gray-900 border border-orange-600 rounded-lg p-6 max-w-2xl w-full shadow-2xl font-serif text-sm my-8">
            <div className="flex justify-between items-center mb-4 border-b border-gray-800 pb-3">
              <h3 className="text-xl font-bold text-orange-500">Create Material Inward & Generate QR Packages</h3>
              <button onClick={() => setGrnModalOpen(false)} className="text-gray-400 hover:text-white"><X size={22} /></button>
            </div>
            <form onSubmit={async (e) => {
              e.preventDefault();
              const res = await fetch('/api/grn', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                  ...grnForm,
                  receivedBy: currentUser.name
                })
              });
              if (res.ok) {
                showNotify('success', 'Material Inward created & QR codes generated successfully!');
                setGrnModalOpen(false);
                fetchData();
              }
            }} className="space-y-4">
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Select Supplier</label>
                  <select
                    required
                    value={grnForm.supplierId}
                    onChange={(e) => {
                      const sup = dbData.suppliers.find((s: any) => s.id === e.target.value);
                      setGrnForm({ ...grnForm, supplierId: e.target.value, supplierName: sup ? sup.name : '' });
                    }}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  >
                    <option value="">-- Select Supplier --</option>
                    {dbData.suppliers.map((s: any) => (
                      <option key={s.id} value={s.id}>{s.name} ({s.code})</option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Supplier Invoice Number</label>
                  <input
                    type="text"
                    value={grnForm.invoiceNumber}
                    onChange={(e) => setGrnForm({ ...grnForm, invoiceNumber: e.target.value })}
                    placeholder="e.g. INV-9923"
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
              </div>

              <div className="border-t border-gray-800 pt-3">
                <div className="flex justify-between items-center mb-2">
                  <span className="font-bold text-orange-400">Received Material Items</span>
                  <button
                    type="button"
                    onClick={() => {
                      setGrnForm({
                        ...grnForm,
                        items: [...grnForm.items, { materialCode: '', materialName: '', category: 'Raw Material', unit: 'KG', receivedQty: 100, packagesCount: 2, batchNumber: '', basicRate: 0 }]
                      });
                    }}
                    className="text-sm bg-gray-800 text-orange-400 px-3 py-1 rounded border border-gray-700 hover:bg-gray-700"
                  >
                    + Add Item
                  </button>
                </div>

                {grnForm.items.map((item, idx) => (
                  <div key={idx} className="bg-gray-950 p-4 rounded border border-gray-800 space-y-3 mb-3">
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      <div>
                        <label className="block text-gray-400 mb-1">Select Material</label>
                        <select
                          required
                          value={item.materialCode}
                          onChange={(e) => {
                            const mat = dbData.materials.find((m: any) => m.code === e.target.value);
                            const updated = [...grnForm.items];
                            if (mat) {
                              updated[idx] = { ...updated[idx], materialCode: mat.code, materialName: mat.name, category: mat.category, unit: mat.unit, basicRate: mat.basicRate || 0 };
                            }
                            setGrnForm({ ...grnForm, items: updated });
                          }}
                          className="w-full bg-gray-900 border border-gray-700 rounded p-2.5 text-white text-sm"
                        >
                          <option value="">-- Select Material --</option>
                          {dbData.materials.map((m: any) => (
                            <option key={m.id} value={m.code}>{m.code} - {m.name} ({m.category})</option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className="block text-gray-400 mb-1">Batch / Lot Number</label>
                        <input
                          type="text"
                          value={item.batchNumber}
                          onChange={(e) => {
                            const updated = [...grnForm.items];
                            updated[idx].batchNumber = e.target.value;
                            setGrnForm({ ...grnForm, items: updated });
                          }}
                          placeholder="e.g. LOT-PP-2026"
                          className="w-full bg-gray-900 border border-gray-700 rounded p-2.5 text-white text-sm"
                        />
                      </div>
                    </div>

                    <div className="grid grid-cols-4 gap-3">
                      <div>
                        <label className="block text-gray-400 mb-1">Received Qty</label>
                        <input
                          type="number"
                          required
                          min="1"
                          value={item.receivedQty}
                          onChange={(e) => {
                            const updated = [...grnForm.items];
                            updated[idx].receivedQty = Number(e.target.value);
                            setGrnForm({ ...grnForm, items: updated });
                          }}
                          className="w-full bg-gray-900 border border-gray-700 rounded p-2.5 text-white text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-gray-400 mb-1">Packages Count</label>
                        <input
                          type="number"
                          required
                          min="1"
                          value={item.packagesCount}
                          onChange={(e) => {
                            const updated = [...grnForm.items];
                            updated[idx].packagesCount = Number(e.target.value);
                            setGrnForm({ ...grnForm, items: updated });
                          }}
                          className="w-full bg-gray-900 border border-gray-700 rounded p-2.5 text-white text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-gray-400 mb-1">Basic Rate (₹ Excl. GST)</label>
                        <input
                          type="number"
                          step="0.01"
                          min="0"
                          value={item.basicRate}
                          onChange={(e) => {
                            const updated = [...grnForm.items];
                            updated[idx].basicRate = Number(e.target.value);
                            setGrnForm({ ...grnForm, items: updated });
                          }}
                          className="w-full bg-gray-900 border border-gray-700 rounded p-2.5 text-white text-sm"
                        />
                      </div>
                      <div className="flex items-end">
                        {grnForm.items.length > 1 && (
                          <button
                            type="button"
                            onClick={() => {
                              const updated = grnForm.items.filter((_, i) => i !== idx);
                              setGrnForm({ ...grnForm, items: updated });
                            }}
                            className="bg-red-950 text-red-300 p-2.5 rounded border border-red-800 w-full"
                          >
                            Remove
                          </button>
                        )}
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              <div className="flex justify-end gap-2 pt-4">
                <button type="button" onClick={() => setGrnModalOpen(false)} className="px-4 py-2.5 bg-gray-800 text-gray-300 rounded hover:bg-gray-700">Cancel</button>
                <button type="submit" className="px-4 py-2.5 bg-orange-600 text-black font-bold rounded hover:bg-orange-500">Save Inward & Generate QR Codes</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* OUTWARD / ISSUE MODAL */}
      {outwardModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-orange-600 rounded-lg p-6 max-w-lg w-full shadow-2xl font-serif text-sm">
            <div className="flex justify-between items-center mb-4 border-b border-gray-800 pb-3">
              <h3 className="text-xl font-bold text-orange-500">Material Issue to Department (Outward)</h3>
              <button onClick={() => setOutwardModalOpen(false)} className="text-gray-400 hover:text-white"><X size={22} /></button>
            </div>
            <form onSubmit={async (e) => {
              e.preventDefault();
              const res = await fetch('/api/outward', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                  department: outwardForm.department,
                  issuedBy: currentUser.name,
                  items: outwardForm.items
                })
              });
              if (res.ok) {
                showNotify('success', 'Material issued successfully & stock updated!');
                setOutwardModalOpen(false);
                fetchData();
              } else {
                const err = await res.json();
                showNotify('error', err.error || 'Failed to issue material');
              }
            }} className="space-y-4">
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Select Department</label>
                <select
                  value={outwardForm.department}
                  onChange={(e) => setOutwardForm({ ...outwardForm, department: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                >
                  <option value="Moulding">Moulding</option>
                  <option value="Assembly">Assembly</option>
                  <option value="Dispatch">Dispatch</option>
                  <option value="Quality">Quality</option>
                </select>
              </div>

              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Select Material QR Package</label>
                <select
                  required
                  onChange={(e) => {
                    const pkg = dbData.qrPackages.find((p: any) => p.qrId === e.target.value);
                    if (pkg) {
                      setOutwardForm({
                        ...outwardForm,
                        items: [{ qrId: pkg.qrId, materialCode: pkg.materialCode, materialName: pkg.materialName, issueQty: pkg.currentBalance, receivingEmployee: '' }]
                      });
                    }
                  }}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                >
                  <option value="">-- Select Active QR Package --</option>
                  {dbData.qrPackages.filter((p: any) => p.status === 'Active' && p.currentBalance > 0).map((pkg: any) => (
                    <option key={pkg.id} value={pkg.qrId}>
                      {pkg.qrId} | {pkg.materialName} | Available: {pkg.currentBalance} {pkg.unit}
                    </option>
                  ))}
                </select>
              </div>

              {outwardForm.items[0].qrId && (
                <div className="bg-gray-950 p-4 rounded border border-gray-800 space-y-2">
                  <div className="text-orange-400 font-bold border-b border-gray-800 pb-1">Selected Package Info:</div>
                  <div>QR ID: <span className="font-mono text-white">{outwardForm.items[0].qrId}</span></div>
                  <div>Material: <span className="text-white">{outwardForm.items[0].materialName}</span></div>
                </div>
              )}

              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Issue Quantity</label>
                  <input
                    type="number"
                    required
                    min="0.1"
                    value={outwardForm.items[0].issueQty}
                    onChange={(e) => {
                      const updated = [...outwardForm.items];
                      updated[0].issueQty = Number(e.target.value);
                      setOutwardForm({ ...outwardForm, items: updated });
                    }}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Receiving Employee</label>
                  <input
                    type="text"
                    required
                    value={outwardForm.items[0].receivingEmployee}
                    onChange={(e) => {
                      const updated = [...outwardForm.items];
                      updated[0].receivingEmployee = e.target.value;
                      setOutwardForm({ ...outwardForm, items: updated });
                    }}
                    placeholder="e.g. Rameshbhai"
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
              </div>

              <div className="flex justify-end gap-2 pt-4">
                <button type="button" onClick={() => setOutwardModalOpen(false)} className="px-4 py-2.5 bg-gray-800 text-gray-300 rounded hover:bg-gray-700">Cancel</button>
                <button type="submit" className="px-4 py-2.5 bg-orange-600 text-black font-bold rounded hover:bg-orange-500">Confirm & Issue Material</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* RETURN MODAL */}
      {returnModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-orange-600 rounded-lg p-6 max-w-lg w-full shadow-2xl font-serif text-sm">
            <div className="flex justify-between items-center mb-4 border-b border-gray-800 pb-3">
              <h3 className="text-xl font-bold text-orange-500">Material Return from Department</h3>
              <button onClick={() => setReturnModalOpen(false)} className="text-gray-400 hover:text-white"><X size={22} /></button>
            </div>
            <form onSubmit={async (e) => {
              e.preventDefault();
              const res = await fetch('/api/returns', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                  ...returnForm,
                  receivedBy: currentUser.name
                })
              });
              if (res.ok) {
                showNotify('success', 'Material return recorded successfully!');
                setReturnModalOpen(false);
                fetchData();
              } else {
                const err = await res.json();
                showNotify('error', err.error || 'Failed to record return');
              }
            }} className="space-y-4">
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Department</label>
                  <select
                    value={returnForm.department}
                    onChange={(e) => setReturnForm({ ...returnForm, department: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  >
                    <option value="Moulding">Moulding</option>
                    <option value="Assembly">Assembly</option>
                    <option value="Dispatch">Dispatch</option>
                    <option value="Quality">Quality</option>
                  </select>
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Material Condition</label>
                  <select
                    value={returnForm.materialCondition}
                    onChange={(e) => setReturnForm({ ...returnForm, materialCondition: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  >
                    <option value="Usable">Usable (Return to Store Stock)</option>
                    <option value="Damaged">Damaged</option>
                    <option value="Scrap">Scrap</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Select QR Package / Issued Material</label>
                <select
                  required
                  value={returnForm.qrId}
                  onChange={(e) => setReturnForm({ ...returnForm, qrId: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                >
                  <option value="">-- Select QR Package --</option>
                  {dbData.qrPackages.map((pkg: any) => (
                    <option key={pkg.id} value={pkg.qrId}>
                      {pkg.qrId} | {pkg.materialName} (Location: {pkg.currentLocation})
                    </option>
                  ))}
                </select>
              </div>

              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Return Quantity</label>
                  <input
                    type="number"
                    required
                    min="0.1"
                    value={returnForm.returnQty}
                    onChange={(e) => setReturnForm({ ...returnForm, returnQty: Number(e.target.value) })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Returned By Employee</label>
                  <input
                    type="text"
                    required
                    value={returnForm.returnedByEmployee}
                    onChange={(e) => setReturnForm({ ...returnForm, returnedByEmployee: e.target.value })}
                    placeholder="e.g. Rameshbhai"
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  />
                </div>
              </div>

              <div className="flex justify-end gap-2 pt-4">
                <button type="button" onClick={() => setReturnModalOpen(false)} className="px-4 py-2.5 bg-gray-800 text-gray-300 rounded hover:bg-gray-700">Cancel</button>
                <button type="submit" className="px-4 py-2.5 bg-orange-600 text-black font-bold rounded hover:bg-orange-500">Save Return</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* USER MODAL */}
      {userModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-orange-600 rounded-lg p-6 max-w-md w-full shadow-2xl font-serif text-sm">
            <div className="flex justify-between items-center mb-4 border-b border-gray-800 pb-3">
              <h3 className="text-xl font-bold text-orange-500">{editingUser ? 'Edit User' : 'Add New User'}</h3>
              <button onClick={() => setUserModalOpen(false)} className="text-gray-400 hover:text-white"><X size={22} /></button>
            </div>
            <form onSubmit={async (e) => {
              e.preventDefault();
              const url = editingUser ? `/api/users/${editingUser.id}` : '/api/users';
              const method = editingUser ? 'PUT' : 'POST';
              const res = await fetch(url, {
                method,
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(userForm)
              });
              if (res.ok) {
                showNotify('success', editingUser ? 'User updated!' : 'User added!');
                setUserModalOpen(false);
                fetchData();
              }
            }} className="space-y-4">
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Username</label>
                <input
                  type="text"
                  required
                  value={userForm.username}
                  onChange={(e) => setUserForm({ ...userForm, username: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                />
              </div>
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Full Name</label>
                <input
                  type="text"
                  required
                  value={userForm.name}
                  onChange={(e) => setUserForm({ ...userForm, name: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Role</label>
                  <select
                    value={userForm.role}
                    onChange={(e) => setUserForm({ ...userForm, role: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  >
                    <option value="Admin">Admin</option>
                    <option value="Store Employee">Store Employee</option>
                    <option value="Department User">Department User</option>
                  </select>
                </div>
                <div>
                  <label className="block text-gray-400 mb-1 font-semibold">Department</label>
                  <select
                    value={userForm.department}
                    onChange={(e) => setUserForm({ ...userForm, department: e.target.value })}
                    className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                  >
                    <option value="All">All</option>
                    <option value="Store">Store</option>
                    <option value="Moulding">Moulding</option>
                    <option value="Assembly">Assembly</option>
                    <option value="Dispatch">Dispatch</option>
                    <option value="Quality">Quality</option>
                  </select>
                </div>
              </div>
              <div>
                <label className="block text-gray-400 mb-1 font-semibold">Password</label>
                <input
                  type="text"
                  required
                  value={userForm.password}
                  onChange={(e) => setUserForm({ ...userForm, password: e.target.value })}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                />
              </div>
              <div className="flex justify-end gap-2 pt-4">
                <button type="button" onClick={() => setUserModalOpen(false)} className="px-4 py-2.5 bg-gray-800 text-gray-300 rounded hover:bg-gray-700">Cancel</button>
                <button type="submit" className="px-4 py-2.5 bg-orange-600 text-black font-bold rounded hover:bg-orange-500">Save User</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* QR SCANNER SIMULATOR MODAL */}
      {qrScanModal && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-orange-600 rounded-lg p-6 max-w-md w-full shadow-2xl font-serif text-sm">
            <div className="flex justify-between items-center mb-4 border-b border-gray-800 pb-3">
              <h3 className="text-xl font-bold text-orange-500 flex items-center gap-2"><QrCode size={22} /> QR Code Scanner & Lookup</h3>
              <button onClick={() => { setQrScanModal(false); setScannedPkgResult(null); setScannedQrCode(''); }} className="text-gray-400 hover:text-white"><X size={22} /></button>
            </div>
            
            <div className="space-y-4">
              <p className="text-gray-300">Scan mobile camera QR or select/enter a QR code ID to inspect material package details and balance.</p>
              
              <div className="flex gap-2">
                <input
                  type="text"
                  placeholder="Enter QR ID (e.g. QR-RM001-001)"
                  value={scannedQrCode}
                  onChange={(e) => setScannedQrCode(e.target.value)}
                  className="flex-1 bg-gray-950 border border-gray-700 rounded p-3 text-white font-mono text-sm"
                />
                <button
                  onClick={() => {
                    const found = dbData.qrPackages.find((p: any) => p.qrId.toLowerCase() === scannedQrCode.trim().toLowerCase());
                    if (found) {
                      setScannedPkgResult(found);
                      showNotify('success', 'QR Code found!');
                    } else {
                      setScannedPkgResult(null);
                      showNotify('error', 'QR Code not found in database.');
                    }
                  }}
                  className="bg-orange-600 hover:bg-orange-500 text-black font-bold px-5 py-3 rounded text-sm"
                >
                  Lookup
                </button>
              </div>

              <div className="mt-2">
                <span className="text-gray-400 block mb-1 font-semibold">Or Pick from Active Packages:</span>
                <select
                  onChange={(e) => {
                    setScannedQrCode(e.target.value);
                    const found = dbData.qrPackages.find((p: any) => p.qrId === e.target.value);
                    setScannedPkgResult(found || null);
                  }}
                  value={scannedQrCode}
                  className="w-full bg-gray-950 border border-gray-700 rounded p-2.5 text-white text-sm"
                >
                  <option value="">-- Quick Select QR Package --</option>
                  {dbData.qrPackages.map((pkg: any) => (
                    <option key={pkg.id} value={pkg.qrId}>{pkg.qrId} - {pkg.materialName} ({pkg.currentBalance} {pkg.unit})</option>
                  ))}
                </select>
              </div>

              {scannedPkgResult && (
                <div className="bg-gray-950 border border-orange-500/50 p-4 rounded mt-4 space-y-2">
                  <div className="text-orange-400 font-bold border-b border-gray-800 pb-1 flex justify-between">
                    <span>Package Details</span>
                    <span className="font-mono">{scannedPkgResult.qrId}</span>
                  </div>
                  <div className="grid grid-cols-2 gap-2 text-gray-300">
                    <div>Material: <strong className="text-white">{scannedPkgResult.materialName}</strong></div>
                    <div>Code: <strong className="text-white font-mono">{scannedPkgResult.materialCode}</strong></div>
                    <div>Category: <strong className="text-white">{scannedPkgResult.category}</strong></div>
                    <div>Supplier: <strong className="text-white">{scannedPkgResult.supplierName}</strong></div>
                    <div>Original Qty: <strong className="text-white">{scannedPkgResult.originalQty} {scannedPkgResult.unit}</strong></div>
                    <div>Current Balance: <strong className="text-orange-400">{scannedPkgResult.currentBalance} {scannedPkgResult.unit}</strong></div>
                    <div>Location: <strong className="text-white">{scannedPkgResult.currentLocation}</strong></div>
                    <div>Status: <strong className="text-emerald-400">{scannedPkgResult.status}</strong></div>
                  </div>
                </div>
              )}
            </div>

            <div className="flex justify-end gap-2 pt-4 mt-4 border-t border-gray-800">
              <button onClick={() => { setQrScanModal(false); setScannedPkgResult(null); setScannedQrCode(''); }} className="px-4 py-2.5 bg-gray-800 text-gray-300 rounded hover:bg-gray-700 text-sm">Close</button>
            </div>
          </div>
        </div>
      )}

      {/* PRINT QR STICKER MODAL */}
      {printQrModal && (
        <div className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4">
          <div className="bg-white text-black rounded-lg p-6 max-w-lg w-full shadow-2xl font-serif text-sm">
            <div className="flex justify-between items-center mb-4 border-b border-gray-300 pb-3 no-print">
              <h3 className="text-lg font-bold">Print QR Stickers</h3>
              <div className="flex gap-2">
                <button onClick={() => window.print()} className="bg-black text-white px-4 py-2 rounded text-sm font-bold flex items-center gap-1.5">
                  <Printer size={16} /> Print
                </button>
                <button onClick={() => setPrintQrModal(null)} className="text-gray-600 hover:text-black"><X size={22} /></button>
              </div>
            </div>

            <div className="space-y-6 max-h-[70vh] overflow-y-auto p-2">
              {printQrModal.packages.map((pkg: any, idx: number) => (
                <div key={idx} className="border-2 border-black p-4 rounded bg-white w-full max-w-sm mx-auto shadow-sm">
                  <div className="text-center border-b border-black pb-2 mb-2">
                    <h4 className="font-bold text-base tracking-wide">RADIANCE POLYMERS</h4>
                    <p className="text-xs text-gray-700">Inward No: {pkg.grnNumber}</p>
                  </div>
                  <div className="flex justify-between items-center my-3">
                    <div className="space-y-1 text-sm">
                      <div><strong className="text-gray-600">Material:</strong> {pkg.materialName}</div>
                      <div><strong className="text-gray-600">Code:</strong> {pkg.materialCode}</div>
                      <div><strong className="text-gray-600">Category:</strong> {pkg.category}</div>
                      <div><strong className="text-gray-600">Supplier:</strong> {pkg.supplierName}</div>
                      <div><strong className="text-gray-600">Batch:</strong> {pkg.batchNumber || '-'}</div>
                      <div><strong className="text-gray-600">Qty:</strong> <span className="font-bold text-base">{pkg.originalQty} {pkg.unit}</span></div>
                    </div>
                    <div className="flex flex-col items-center justify-center bg-gray-50 p-2 border border-gray-300 rounded">
                      <QRCodeSVG value={pkg.qrId} size={100} />
                      <span className="text-xs font-mono mt-1 font-bold">{pkg.qrId}</span>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
