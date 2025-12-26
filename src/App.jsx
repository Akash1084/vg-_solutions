import React, { useState, useEffect } from 'react';
import { initializeApp } from 'firebase/app';
import {
  getFirestore,
  collection,
  onSnapshot,
  doc,
  updateDoc,
  deleteDoc,
  addDoc,
  serverTimestamp,
  writeBatch,
  query,
  orderBy,
  limit as firebaseLimit
} from 'firebase/firestore';
import {
  getAuth,
  signInWithPopup,
  GoogleAuthProvider,
  onAuthStateChanged,
  signOut
} from 'firebase/auth';
import {
  Edit2, Save, X, Trash2, UploadCloud, LogOut, AlertTriangle,
  ShieldCheck, FileText, LayoutGrid, CheckCircle, Plus, Loader2, Download,
  ChevronLeft, ChevronRight, History, Calendar, User, Activity
} from 'lucide-react';

/* ================= EMAIL WHITELIST ================= */

const AUTHORIZED_EMAILS = [
  'ittangi1184@gmail.com',
  'akashmuttagi596@gmail.com',
  'vikaspvgs@gmail.com',
  'vgsolutions11@gmail.com',
  'staff04@vgsolution.com',
  'staff05@vgsolution.com',
  'staff06@vgsolution.com',
  'staff07@vgsolution.com',
  'staff08@vgsolution.com',
  'staff09@vgsolution.com',
  'staff10@vgsolution.com'
];

// Admin emails - only these users can clear audit history
const ADMIN_EMAILS = [
  'akashmuttagi76@gmail.com',
  'ittangi1184@gmail.com'
];

// Check if email is authorized
const isEmailAuthorized = (email) => {
  return AUTHORIZED_EMAILS.includes(email?.toLowerCase());
};

// Check if user is admin
const isAdmin = (email) => {
  return ADMIN_EMAILS.includes(email?.toLowerCase());
};

/* ================= FIREBASE CONFIG ================= */

const getEnvVar = (key, fallback) => {
  if (typeof window !== 'undefined' && window[key]) {
    return window[key];
  }
  return fallback;
};

let firebaseConfig = {};
try {
  const rawConfig = getEnvVar('__firebase_config', '{}');
  firebaseConfig = typeof rawConfig === 'string' ? JSON.parse(rawConfig) : rawConfig;
} catch (e) {
  console.error("Config parse error", e);
}

if (!firebaseConfig.apiKey) {
    Object.assign(firebaseConfig, {
        apiKey: "AIzaSyBuNg4RUSq3bcB2YWwnMsBYI9YkgckO0lI",
        authDomain: "vg-solution-office.firebaseapp.com",
        projectId: "vg-solution-office",
        storageBucket: "vg-solution-office.firebasestorage.app",
        messagingSenderId: "518827107824",
        appId: "1:518827107824:web:1a28fe09fbf2b59588a935"
    });
}

const DB_COLLECTION_ID = getEnvVar('__app_id', 'vgs_production_data');

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);
const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({
  prompt: 'select_account'
});

/* ================= DATA SCHEMAS ================= */

const SCHEMAS = {
  vgs: {
    key: 'vgs',
    title: "VGS Logins",
    collection: "vgs_logins",
    icon: ShieldCheck,
    color: "indigo",
    fields: [
      { key: 'name', label: 'Client Name', type: 'text' },
      { key: 'userId', label: 'User ID', type: 'text' },
      { key: 'password', label: 'KPPP Password', type: 'text' },
      { key: 'eProcExpiry', label: 'E-Proc Expiry', type: 'date' },
      { key: 'digitalKeyExpiry', label: 'Digi Key Expiry', type: 'date' },
      { key: 'remarks', label: 'Remarks', type: 'text' }
    ]
  },
  epf: {
    key: 'epf',
    title: "EPF Details",
    collection: "epf_details",
    icon: FileText,
    color: "emerald",
    fields: [
      { key: 'name', label: 'Establishment Name', type: 'text' },
      { key: 'userId', label: 'User ID', type: 'text' },
      { key: 'password', label: 'Password', type: 'text' },
      { key: 'estDate', label: 'Est. Date', type: 'date' },
      { key: 'empCount', label: 'Employees', type: 'number' },
      { key: 'remarks', label: 'Remarks', type: 'text' }
    ]
  },
  esi: {
    key: 'esi',
    title: "ESI Details",
    collection: "esi_details",
    icon: LayoutGrid,
    color: "purple",
    fields: [
      { key: 'name', label: 'Company Name', type: 'text' },
      { key: 'email', label: 'Email ID', type: 'text' },
      { key: 'password', label: 'Password', type: 'text' },
      { key: 'regDate', label: 'Reg. Date', type: 'date' },
      { key: 'number', label: 'ESI Number', type: 'text' },
      { key: 'remarks', label: 'Remarks', type: 'text' }
    ]
  }
};

/* ================= HELPERS ================= */

const expiryClass = (date) => {
  if (!date) return '';
  const days = (new Date(date) - new Date()) / 86400000;
  if (days < 0) return 'inline-flex items-center px-2.5 py-1 text-xs font-bold text-red-700 bg-gradient-to-r from-red-50 to-red-100 rounded-full border border-red-200 shadow-sm';
  if (days < 30) return 'inline-flex items-center px-2.5 py-1 text-xs font-bold text-orange-700 bg-gradient-to-r from-orange-50 to-orange-100 rounded-full border border-orange-200 shadow-sm';
  return 'inline-flex items-center px-2.5 py-1 text-xs font-semibold text-green-700 bg-gradient-to-r from-green-50 to-green-100 rounded-full border border-green-200 shadow-sm';
};

const loadXLSX = () => {
  return new Promise((resolve, reject) => {
    if (window.XLSX) return resolve(window.XLSX);
    
    const timeout = setTimeout(() => {
        reject(new Error("Network timeout: Failed to load Excel library."));
    }, 10000);

    const script = document.createElement('script');
    script.src = "https://cdn.sheetjs.com/xlsx-latest/package/dist/xlsx.full.min.js";
    script.onload = () => {
        clearTimeout(timeout);
        resolve(window.XLSX);
    };
    script.onerror = () => {
        clearTimeout(timeout);
        reject(new Error("Failed to load Excel library"));
    };
    document.head.appendChild(script);
  });
};

/* ================= AUDIT LOG HELPER ================= */

const addAuditLog = async (action, recordName, tableName, staffName) => {
  try {
    const timestamp = new Date();
    await addDoc(collection(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', 'audit_logs'), {
      action,
      recordName,
      tableName,
      staffName,
      timestamp: serverTimestamp(),
      timestampISO: timestamp.toISOString()
    });
  } catch (err) {
    console.error("Failed to log audit:", err);
  }
};

/* ================= DOWNLOAD EXCEL ================= */

const downloadExcel = async (rows, schema, tabName) => {
  if (!rows || rows.length === 0) {
    alert('No data to download');
    return;
  }

  try {
    const XLSX = await loadXLSX();
    
    const headers = schema.fields.map(f => f.label);
    const data = [headers];
    
    rows.forEach(row => {
      const rowData = schema.fields.map(field => row[field.key] || '');
      data.push(rowData);
    });
    
    const ws = XLSX.utils.aoa_to_sheet(data);
    
    const colWidths = schema.fields.map(() => ({ wch: 25 }));
    ws['!cols'] = colWidths;
    
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let C = range.s.c; C <= range.e.c; ++C) {
      const headerAddress = XLSX.utils.encode_col(C) + "1";
      if (!ws[headerAddress]) continue;
      
      ws[headerAddress].s = {
        font: { 
          bold: true, 
          color: { rgb: "FFFFFF" },
          sz: 12,
          name: "Calibri"
        },
        fill: { 
          fgColor: { rgb: "4F46E5" }
        },
        alignment: { 
          horizontal: "center", 
          vertical: "center",
          wrapText: false
        },
        border: {
          top: { style: "thin", color: { rgb: "000000" } },
          bottom: { style: "thin", color: { rgb: "000000" } },
          left: { style: "thin", color: { rgb: "000000" } },
          right: { style: "thin", color: { rgb: "000000" } }
        }
      };
    }
    
    for (let R = range.s.r + 1; R <= range.e.r; ++R) {
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cellAddress = XLSX.utils.encode_col(C) + (R + 1);
        if (!ws[cellAddress]) continue;
        
        ws[cellAddress].s = {
          alignment: { 
            horizontal: "left", 
            vertical: "center",
            wrapText: false
          },
          border: {
            top: { style: "thin", color: { rgb: "E0E0E0" } },
            bottom: { style: "thin", color: { rgb: "E0E0E0" } },
            left: { style: "thin", color: { rgb: "E0E0E0" } },
            right: { style: "thin", color: { rgb: "E0E0E0" } }
          }
        };
      }
    }
    
    ws['!freeze'] = { xSplit: 0, ySplit: 1 };
    
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, tabName.toUpperCase());
    
    XLSX.writeFile(wb, `${tabName}_data_${new Date().toISOString().split('T')[0]}.xlsx`);
    
    return true;
  } catch (err) {
    console.error("Excel download failed:", err);
    return false;
  }
};

/* ================= ADD RECORD MODAL ================= */

const AddRecordModal = ({ isOpen, onClose, activeTab, currentUser, onSave }) => {
  const [selectedTab, setSelectedTab] = useState(activeTab);
  const [formData, setFormData] = useState({});
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    if (isOpen) {
        setSelectedTab(activeTab);
        setFormData({});
    }
  }, [isOpen, activeTab]);

  if (!isOpen) return null;

  const currentSchema = SCHEMAS[selectedTab];

  const handleSave = async (e) => {
    e.preventDefault();
    setSaving(true);
    try {
      const collectionName = currentSchema.collection;
      await addDoc(collection(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', collectionName), {
        ...formData,
        createdAt: serverTimestamp(),
        lastUpdatedBy: currentUser.name
      });
      
      // Add audit log
      const recordName = formData.name || formData.userId || 'New Record';
      await addAuditLog('added', recordName, currentSchema.title, currentUser.name);
      
      onSave(`Successfully added to ${currentSchema.title}`);
    } catch (err) {
      console.error(err);
      alert("Failed to add record: " + (err.message || "Unknown error"));
    } finally {
      setSaving(false);
      onClose();
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 backdrop-blur-md p-4 animate-in fade-in duration-200">
      <div className="bg-white/95 backdrop-blur-xl rounded-2xl shadow-2xl w-full max-w-lg overflow-hidden animate-in zoom-in-95 duration-300 border border-white/20 ring-1 ring-black/5">
        <div className="px-6 py-4 bg-gradient-to-r from-slate-50 to-slate-100/50 border-b border-slate-200/50 flex justify-between items-center backdrop-blur-sm">
          <h3 className="font-bold text-lg text-slate-800 flex items-center gap-2">
            <div className="p-1.5 bg-indigo-600 rounded-lg shadow-sm">
              <Plus size={18} className="text-white"/>
            </div>
            Add New Record
          </h3>
          <button onClick={onClose} className="text-slate-400 hover:text-slate-600 hover:bg-slate-200/50 p-1.5 rounded-lg transition-all">
            <X size={20}/>
          </button>
        </div>
        
        <form onSubmit={handleSave} className="p-6">
          <div className="mb-6">
            <label className="block text-xs font-bold text-slate-500 uppercase mb-3 tracking-wider">Select Record Type</label>
            <div className="flex bg-gradient-to-r from-slate-100 to-slate-50 p-1.5 rounded-xl shadow-inner">
              {Object.keys(SCHEMAS).map(key => (
                <button
                  type="button"
                  key={key}
                  onClick={() => { setSelectedTab(key); setFormData({}); }}
                  className={`flex-1 py-2.5 text-xs font-bold uppercase tracking-wide rounded-lg transition-all duration-200 ${
                    selectedTab === key 
                        ? 'bg-white text-indigo-600 shadow-md ring-1 ring-black/5 scale-105' 
                        : 'text-slate-500 hover:text-slate-700 hover:bg-white/50'
                  }`}
                >
                  {SCHEMAS[key].title}
                </button>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 max-h-[60vh] overflow-y-auto px-1">
            {currentSchema.fields.map(field => (
              <div key={field.key} className={field.key === 'remarks' ? 'sm:col-span-2' : ''}>
                <label className="block text-xs font-semibold text-slate-600 mb-2">{field.label}</label>
                <input
                  required={field.key !== 'remarks'}
                  type={field.type === 'date' ? 'date' : field.type === 'number' ? 'number' : 'text'}
                  className="w-full border border-slate-200 bg-white/50 rounded-xl px-4 py-2.5 text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 focus:bg-white outline-none transition-all shadow-sm"
                  value={formData[field.key] || ''}
                  onChange={e => setFormData({...formData, [field.key]: e.target.value })}
                  placeholder={`Enter ${field.label}`}
                />
              </div>
            ))}
          </div>

          <div className="mt-8 flex gap-3 pt-6 border-t border-slate-100">
            <button 
              type="button" 
              onClick={onClose}
              className="flex-1 py-3 bg-white border border-slate-200 text-slate-700 font-semibold rounded-xl hover:bg-slate-50 transition-all shadow-sm"
            >
              Cancel
            </button>
            <button 
              type="submit" 
              disabled={saving}
              className="flex-1 py-3 bg-gradient-to-r from-indigo-600 to-indigo-700 text-white font-semibold rounded-xl hover:from-indigo-700 hover:to-indigo-800 transition-all shadow-lg shadow-indigo-200 disabled:opacity-70 flex justify-center items-center gap-2"
            >
              {saving ? <Loader2 className="animate-spin" size={18} /> : null}
              {saving ? 'Saving...' : 'Save Record'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

/* ================= LOGIN SCREEN ================= */

const LoginScreen = ({ onLogin, loading, error }) => {
  const handleGoogleSignIn = async () => {
    try {
      await onLogin();
    } catch (err) {
      // Error is handled in parent component
      console.error('Sign-in error:', err);
    }
  };

  return (
    <div className="min-h-screen flex items-center justify-center bg-gradient-to-br from-slate-900 via-indigo-900 to-slate-900 px-4 relative overflow-hidden">
      <div className="absolute inset-0 overflow-hidden">
        <div className="absolute -top-[20%] -left-[10%] w-[50%] h-[50%] bg-indigo-500/20 rounded-full blur-3xl animate-pulse" />
        <div className="absolute top-[40%] -right-[10%] w-[40%] h-[40%] bg-purple-500/20 rounded-full blur-3xl animate-pulse" style={{animationDelay: '1s'}} />
        <div className="absolute bottom-[10%] left-[30%] w-[30%] h-[30%] bg-blue-500/10 rounded-full blur-3xl animate-pulse" style={{animationDelay: '2s'}} />
      </div>
      
      <div className="relative bg-white/10 backdrop-blur-2xl p-8 rounded-3xl w-full max-w-md shadow-2xl border border-white/20 ring-1 ring-black/5">
        <div className="flex justify-center mb-6">
          <div className="bg-gradient-to-br from-indigo-500 to-purple-600 p-5 rounded-2xl text-white shadow-lg shadow-indigo-500/50">
            <ShieldCheck size={36} />
          </div>
        </div>
        
        <h2 className="text-3xl font-bold mb-2 text-center text-white">VG Solution Office</h2>
        <p className="text-center text-indigo-200 text-sm mb-8 font-medium">Secure Data Management Portal</p>
        
        <div className="space-y-4">
          <div className="bg-white/5 backdrop-blur-sm border border-white/10 rounded-xl p-4 mb-6">
            <div className="flex items-start gap-3">
              <div className="bg-indigo-500/20 p-2 rounded-lg">
                <User size={20} className="text-indigo-300" />
              </div>
              <div>
                <p className="text-sm font-semibold text-white mb-1">Authorized Access Only</p>
                <p className="text-xs text-indigo-200 leading-relaxed">
                  Sign in with your authorized Google account to access the dashboard
                </p>
              </div>
            </div>
          </div>

          {error && (
            <div className="text-red-100 text-sm bg-red-500/20 backdrop-blur-sm p-4 rounded-xl flex items-start gap-3 border border-red-400/30 shadow-lg">
              <AlertTriangle size={18} className="flex-shrink-0 mt-0.5"/>
              <div className="flex-1">
                <p className="font-semibold mb-1">Access Denied</p>
                <p className="text-xs text-red-200">{error}</p>
              </div>
            </div>
          )}
          
          <button 
            onClick={handleGoogleSignIn}
            disabled={loading}
            className="w-full bg-white hover:bg-gray-50 active:scale-95 text-slate-800 py-4 rounded-xl font-bold transition-all shadow-2xl transform hover:-translate-y-1 flex items-center justify-center gap-3 disabled:opacity-70 disabled:cursor-not-allowed"
          >
            {loading ? (
              <>
                <Loader2 className="animate-spin" size={20} />
                <span>Signing in...</span>
              </>
            ) : (
              <>
                <svg className="w-5 h-5" viewBox="0 0 24 24">
                  <path fill="#4285F4" d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92c-.26 1.37-1.04 2.53-2.21 3.31v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.09z"/>
                  <path fill="#34A853" d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z"/>
                  <path fill="#FBBC05" d="M5.84 14.09c-.22-.66-.35-1.36-.35-2.09s.13-1.43.35-2.09V7.07H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.93l2.85-2.22.81-.62z"/>
                  <path fill="#EA4335" d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.07l3.66 2.84c.87-2.6 3.3-4.53 6.16-4.53z"/>
                </svg>
                <span>Sign in with Google</span>
              </>
            )}
          </button>

          <p className="text-xs text-center text-indigo-200/70 mt-4">
            Secure authentication powered by Google
          </p>
        </div>
      </div>
    </div>
  );
};

/* ================= AUDIT LOGS TAB ================= */

const AuditLogsTab = ({ currentUser }) => {
  const [logs, setLogs] = useState([]);
  const [loading, setLoading] = useState(true);
  const [clearing, setClearing] = useState(false);

  useEffect(() => {
    const q = query(
      collection(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', 'audit_logs'),
      orderBy('timestamp', 'desc'),
      firebaseLimit(500)
    );

    const unsubscribe = onSnapshot(q, (snap) => {
      const data = snap.docs.map(d => ({ id: d.id, ...d.data() }));
      setLogs(data);
      setLoading(false);
    }, (err) => {
      console.error("Logs error:", err);
      setLoading(false);
    });

    return () => unsubscribe();
  }, []);

  const clearHistory = async () => {
    if (!isAdmin(currentUser.email)) {
      alert('Only administrators can clear audit history.');
      return;
    }

    const confirmMessage = `⚠️ WARNING: This will permanently delete ALL ${logs.length} audit log entries.\n\nThis action CANNOT be undone.\n\nType "DELETE" to confirm:`;
    const userInput = window.prompt(confirmMessage);

    if (userInput !== 'DELETE') {
      if (userInput !== null) {
        alert('Clear history cancelled. You must type "DELETE" exactly to confirm.');
      }
      return;
    }

    setClearing(true);
    try {
      const batch = writeBatch(db);
      logs.forEach(log => {
        const docRef = doc(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', 'audit_logs', log.id);
        batch.delete(docRef);
      });
      
      await batch.commit();
      
      // Log the clearing action
      await addAuditLog('cleared_history', `${logs.length} audit entries`, 'Audit Logs', currentUser.name);
      
      alert('✓ Audit history cleared successfully.');
    } catch (err) {
      console.error("Clear history failed:", err);
      alert('Failed to clear history: ' + (err.message || 'Unknown error'));
    } finally {
      setClearing(false);
    }
  };

  const formatDate = (timestampISO) => {
    if (!timestampISO) return 'Unknown date';
    try {
      const date = new Date(timestampISO);
      return date.toLocaleString('en-US', {
        month: 'short',
        day: 'numeric',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit'
      });
    } catch {
      return 'Invalid date';
    }
  };

  const getActionIcon = (action) => {
    if (action === 'added') return <Plus size={16} className="text-green-600" />;
    if (action === 'edited') return <Edit2 size={16} className="text-blue-600" />;
    if (action === 'deleted') return <Trash2 size={16} className="text-red-600" />;
    if (action === 'cleared_history') return <AlertTriangle size={16} className="text-orange-600" />;
    return <Activity size={16} className="text-slate-600" />;
  };

  const getActionColor = (action) => {
    if (action === 'added') return 'bg-green-50 border-green-200 text-green-700';
    if (action === 'edited') return 'bg-blue-50 border-blue-200 text-blue-700';
    if (action === 'deleted') return 'bg-red-50 border-red-200 text-red-700';
    if (action === 'cleared_history') return 'bg-orange-50 border-orange-200 text-orange-700';
    return 'bg-slate-50 border-slate-200 text-slate-700';
  };

  if (loading) {
    return (
      <div className="flex items-center justify-center py-20">
        <Loader2 className="animate-spin text-indigo-600" size={48} />
      </div>
    );
  }

  const userIsAdmin = isAdmin(currentUser.email);

  return (
    <div className="space-y-4">
      {logs.length === 0 ? (
        <div className="bg-white/80 backdrop-blur-xl rounded-2xl p-16 text-center border border-slate-200/50 shadow-lg">
          <div className="bg-gradient-to-br from-slate-50 to-slate-100 p-6 rounded-2xl mb-4 inline-block shadow-inner">
            <History size={56} className="text-slate-300" />
          </div>
          <p className="text-xl font-bold text-slate-600 mb-1">No audit logs yet</p>
          <p className="text-sm text-slate-500">Activity will appear here as records are added, edited, or deleted</p>
        </div>
      ) : (
        <div className="bg-white/80 backdrop-blur-xl rounded-2xl border border-slate-200/50 shadow-xl overflow-hidden">
          <div className="p-4 bg-gradient-to-r from-slate-50 to-slate-100/50 border-b border-slate-200 flex justify-between items-center">
            <h3 className="font-bold text-lg text-slate-800 flex items-center gap-2">
              <History size={20} className="text-indigo-600" />
              Activity Log ({logs.length} entries)
            </h3>
            
            {userIsAdmin && (
              <button
                onClick={clearHistory}
                disabled={clearing}
                className="flex items-center gap-2 px-4 py-2 bg-gradient-to-r from-red-600 to-red-700 hover:from-red-700 hover:to-red-800 text-white rounded-xl font-semibold transition-all shadow-lg shadow-red-200 disabled:opacity-70 disabled:cursor-not-allowed text-sm"
                title="Admin Only: Clear All History"
              >
                {clearing ? (
                  <>
                    <Loader2 className="animate-spin" size={16} />
                    <span>Clearing...</span>
                  </>
                ) : (
                  <>
                    <Trash2 size={16} />
                    <span>Clear History</span>
                  </>
                )}
              </button>
            )}
          </div>
          <div className="divide-y divide-slate-100 max-h-[600px] overflow-y-auto">
            {logs.map(log => (
              <div key={log.id} className="p-4 hover:bg-slate-50/80 transition-colors">
                <div className="flex items-start gap-4">
                  <div className={`p-2 rounded-lg border ${getActionColor(log.action)} shadow-sm`}>
                    {getActionIcon(log.action)}
                  </div>
                  <div className="flex-1 min-w-0">
                    <p className="text-sm font-medium text-slate-800">
                      <span className="font-bold text-indigo-600">{log.staffName}</span>
                      {' '}
                      <span className="text-slate-600">{log.action}</span>
                      {' '}
                      <span className="font-semibold text-slate-800">"{log.recordName}"</span>
                      {' '}
                      <span className="text-slate-500">in {log.tableName}</span>
                    </p>
                    <div className="flex items-center gap-3 mt-1 text-xs text-slate-500">
                      <span className="flex items-center gap-1">
                        <Calendar size={12} />
                        {formatDate(log.timestampISO)}
                      </span>
                    </div>
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};

/* ================= PAGINATION COMPONENT ================= */

const Pagination = ({ currentPage, totalPages, onPageChange }) => {
  const pages = [];
  const maxVisible = 5;
  
  let startPage = Math.max(1, currentPage - Math.floor(maxVisible / 2));
  let endPage = Math.min(totalPages, startPage + maxVisible - 1);
  
  if (endPage - startPage < maxVisible - 1) {
    startPage = Math.max(1, endPage - maxVisible + 1);
  }
  
  for (let i = startPage; i <= endPage; i++) {
    pages.push(i);
  }

  return (
    <div className="flex items-center justify-between px-6 py-4 bg-gradient-to-r from-slate-50 to-slate-100/50 border-t border-slate-200">
      <div className="text-sm text-slate-600 font-medium">
        Page <span className="font-bold text-slate-800">{currentPage}</span> of <span className="font-bold text-slate-800">{totalPages}</span>
      </div>
      
      <div className="flex items-center gap-2">
        <button
          onClick={() => onPageChange(currentPage - 1)}
          disabled={currentPage === 1}
          className="flex items-center gap-1 px-4 py-2 bg-white border border-slate-200 rounded-lg text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 disabled:cursor-not-allowed transition-all shadow-sm"
        >
          <ChevronLeft size={16} />
          Previous
        </button>
        
        <div className="hidden sm:flex items-center gap-1">
          {startPage > 1 && (
            <>
              <button
                onClick={() => onPageChange(1)}
                className="px-3 py-2 rounded-lg text-sm font-medium text-slate-700 hover:bg-slate-100 transition-all"
              >
                1
              </button>
              {startPage > 2 && <span className="px-2 text-slate-400">...</span>}
            </>
          )}
          
          {pages.map(page => (
            <button
              key={page}
              onClick={() => onPageChange(page)}
              className={`px-3 py-2 rounded-lg text-sm font-medium transition-all ${
                page === currentPage
                  ? 'bg-gradient-to-r from-indigo-600 to-indigo-700 text-white shadow-md'
                  : 'text-slate-700 hover:bg-slate-100'
              }`}
            >
              {page}
            </button>
          ))}
          
          {endPage < totalPages && (
            <>
              {endPage < totalPages - 1 && <span className="px-2 text-slate-400">...</span>}
              <button
                onClick={() => onPageChange(totalPages)}
                className="px-3 py-2 rounded-lg text-sm font-medium text-slate-700 hover:bg-slate-100 transition-all"
              >
                {totalPages}
              </button>
            </>
          )}
        </div>
        
        <button
          onClick={() => onPageChange(currentPage + 1)}
          disabled={currentPage === totalPages}
          className="flex items-center gap-1 px-4 py-2 bg-white border border-slate-200 rounded-lg text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 disabled:cursor-not-allowed transition-all shadow-sm"
        >
          Next
          <ChevronRight size={16} />
        </button>
      </div>
    </div>
  );
};

/* ================= MAIN APP ================= */

export default function App() {
  const [activeTab, setActiveTab] = useState('vgs');
  const [staffUser, setStaffUser] = useState(null);
  const [firebaseUser, setFirebaseUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [loginError, setLoginError] = useState('');
  const [signingIn, setSigningIn] = useState(false);
  const [rows, setRows] = useState([]);
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState({});
  const [importStatus, setImportStatus] = useState(''); 
  const [notification, setNotification] = useState(null);
  const [isAddModalOpen, setIsAddModalOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [filterExpiry, setFilterExpiry] = useState('all');
  const [currentPage, setCurrentPage] = useState(1);
  const ROWS_PER_PAGE = 50;

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (user) => {
      setFirebaseUser(user);
      
      if (user && user.email) {
        if (isEmailAuthorized(user.email)) {
          setStaffUser({
            email: user.email,
            name: user.displayName || user.email.split('@')[0],
            photoURL: user.photoURL
          });
          setLoginError('');
        } else {
          signOut(auth);
          setStaffUser(null);
          setLoginError('Your email is not authorized to access this system. Please contact your administrator.');
        }
      } else {
        setStaffUser(null);
      }
      
      setAuthLoading(false);
    });

    return () => unsubscribe();
  }, []);

  const handleGoogleSignIn = async () => {
    setSigningIn(true);
    setLoginError('');
    
    try {
      const result = await signInWithPopup(auth, googleProvider);
      const user = result.user;
      
      if (!isEmailAuthorized(user.email)) {
        await signOut(auth);
        setLoginError('Your email is not authorized to access this system. Please contact your administrator.');
        setStaffUser(null);
      }
    } catch (error) {
      console.error('Sign-in error:', error);
      
      if (error.code === 'auth/popup-closed-by-user') {
        setLoginError('Sign-in was cancelled. Please try again.');
      } else if (error.code === 'auth/popup-blocked') {
        setLoginError('Pop-up was blocked by your browser. Please allow pop-ups and try again.');
      } else if (error.code === 'auth/cancelled-popup-request') {
        // User opened another popup, ignore this error
        setLoginError('');
      } else {
        setLoginError('Authentication failed. Please try again.');
      }
    } finally {
      setSigningIn(false);
    }
  };

  const handleSignOut = async () => {
    try {
      await signOut(auth);
      setStaffUser(null);
      setLoginError('');
    } catch (error) {
      console.error('Sign-out error:', error);
    }
  };

  useEffect(() => {
    if (!firebaseUser || !staffUser) return;
    if (activeTab === 'logs') return;
    
    setRows([]);
    setSearchQuery('');
    setFilterExpiry('all');
    setCurrentPage(1);
    const collectionName = SCHEMAS[activeTab].collection;
    
    const unsubscribe = onSnapshot(
      collection(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', collectionName),
      (snap) => {
        const data = snap.docs.map(d => ({ id: d.id, ...d.data() }));
        data.sort((a, b) => {
            const valA = (a.name || a.company || '').toString().toLowerCase();
            const valB = (b.name || b.company || '').toString().toLowerCase();
            return valA.localeCompare(valB);
        });
        setRows(data);
      },
      (err) => console.error("Snapshot error:", err)
    );
    return () => unsubscribe();
  }, [firebaseUser, staffUser, activeTab]);

  const saveEdit = async (id) => {
    const originalRecord = rows.find(r => r.id === id);
    const recordName = originalRecord?.name || originalRecord?.userId || 'Record';
    
    try {
      const collectionName = SCHEMAS[activeTab].collection;
      await updateDoc(doc(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', collectionName, id), {
        ...form,
        updatedAt: serverTimestamp(),
        lastUpdatedBy: staffUser.name
      });
      
      await addAuditLog('edited', recordName, SCHEMAS[activeTab].title, staffUser.name);
      showNotification('Record updated successfully', 'success');
    } catch (err) {
      console.error("Save failed:", err);
      showNotification('Failed to save changes: ' + (err.message || 'Unknown error'), 'error');
      alert('Failed to save changes: ' + (err.message || 'Unknown error'));
    } finally {
      setEditingId(null);
      setForm({});
    }
  };

  const deleteRecord = async (id) => {
    const record = rows.find(r => r.id === id);
    const recordName = record?.name || record?.userId || 'Record';
    
    if (!window.confirm(`Are you sure you want to permanently delete "${recordName}"?`)) return;
    
    try {
      const collectionName = SCHEMAS[activeTab].collection;
      await deleteDoc(doc(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', collectionName, id));
      
      await addAuditLog('deleted', recordName, SCHEMAS[activeTab].title, staffUser.name);
      showNotification('Record deleted', 'success');
    } catch (err) {
      console.error("Delete failed:", err);
      showNotification('Failed to delete record', 'error');
    }
  };

  const importExcel = async (file) => {
    if (!file) return;
    setImportStatus('Initializing...');

    try {
      setImportStatus('Loading engine...');
      const lib = await loadXLSX();
      
      setImportStatus('Reading file...');
      const data = await file.arrayBuffer();
      const wb = lib.read(data);
      const ws = wb.Sheets[wb.SheetNames[0]];
      
      const rawData = lib.utils.sheet_to_json(ws, { header: 1 });

      if (!rawData || rawData.length === 0) {
        throw new Error("Excel file appears to be empty.");
      }

      setImportStatus('Scanning for headers...');

      const currentFields = SCHEMAS[activeTab].fields;
      let headerRowIndex = -1;
      let maxMatches = 0;

      for (let i = 0; i < Math.min(10, rawData.length); i++) {
          const row = rawData[i];
          if (!Array.isArray(row)) continue;

          let matches = 0;
          row.forEach(cell => {
              if (!cell) return;
              const cellStr = String(cell).toLowerCase().trim();
              const isMatch = currentFields.some(f => 
                  cellStr.includes(f.label.toLowerCase()) || 
                  cellStr === f.key.toLowerCase()
              );
              if (isMatch) matches++;
          });

          if (matches > maxMatches) {
              maxMatches = matches;
              headerRowIndex = i;
          }
      }

      if (headerRowIndex === -1 || maxMatches === 0) {
          throw new Error(`Could not find a valid header row for ${SCHEMAS[activeTab].title}. Please ensure columns like "${currentFields[0].label}" exist.`);
      }

      const headerRow = rawData[headerRowIndex];
      const fieldMap = {};

      headerRow.forEach((cell, index) => {
          if (!cell) return;
          const cellStr = String(cell).toLowerCase().trim();
          
          const field = currentFields.find(f => 
              cellStr === f.label.toLowerCase() || 
              cellStr === f.key.toLowerCase() ||
              (f.key === 'password' && cellStr.includes('pass')) ||
              (f.key === 'userId' && cellStr.includes('user'))
          );

          if (field) {
              fieldMap[index] = field.key;
          }
      });

      if (Object.keys(fieldMap).length === 0) {
          throw new Error("Found header row but failed to map any columns. Check spelling.");
      }

      const validRows = [];
      for (let i = headerRowIndex + 1; i < rawData.length; i++) {
          const row = rawData[i];
          if (!row || row.length === 0) continue;

          const newRecord = {};
          let hasData = false;

          Object.keys(fieldMap).forEach(colIndex => {
              const key = fieldMap[colIndex];
              const value = row[colIndex];
              
              if (value !== undefined && value !== null && String(value).trim() !== '') {
                  if (SCHEMAS[activeTab].fields.find(f => f.key === key).type === 'date' && typeof value === 'number') {
                      const date = new Date(Math.round((value - 25569) * 86400 * 1000));
                      newRecord[key] = date.toISOString().split('T')[0];
                  } else {
                      newRecord[key] = String(value);
                  }
                  hasData = true;
              }
          });

          if (hasData) {
              newRecord.createdAt = serverTimestamp();
              newRecord.lastUpdatedBy = staffUser.name;
              validRows.push(newRecord);
          }
      }

      if (validRows.length === 0) {
          throw new Error("File structure matched, but no valid data rows were found below the header.");
      }

      if (validRows.length > 50) {
          if (!window.confirm(`Found ${validRows.length} valid records. Upload to ${SCHEMAS[activeTab].title}?`)) {
              setImportStatus('');
              return;
          }
      }

      const collectionName = SCHEMAS[activeTab].collection;
      const ref = collection(db, 'artifacts', DB_COLLECTION_ID, 'public', 'data', collectionName);
      
      const BATCH_SIZE = 50; 
      const chunks = [];
      for (let i = 0; i < validRows.length; i += BATCH_SIZE) {
          chunks.push(validRows.slice(i, i + BATCH_SIZE));
      }

      let totalUploaded = 0;
      
      for (let i = 0; i < chunks.length; i++) {
        const chunk = chunks[i];
        const start = totalUploaded + 1;
        const end = Math.min(totalUploaded + chunk.length, validRows.length);
        setImportStatus(`Uploading ${start} - ${end} of ${validRows.length}...`);
        
        await new Promise(r => setTimeout(r, 20));

        const batch = writeBatch(db);
        chunk.forEach(record => {
            const newDocRef = doc(ref);
            batch.set(newDocRef, record);
        });

        await batch.commit();
        totalUploaded += chunk.length;
      }
      
      await addAuditLog('added', `${totalUploaded} records via import`, SCHEMAS[activeTab].title, staffUser.name);
      
      setImportStatus('Done!');
      showNotification(`Success! Added ${totalUploaded} records.`, 'success');

    } catch (err) {
      console.error("Import failed:", err);
      showNotification(err.message || "Import failed", 'error');
    } finally {
      setTimeout(() => setImportStatus(''), 2000);
    }
  };

  const showNotification = (msg, type) => {
    setNotification({ msg, type });
    setTimeout(() => setNotification(null), 5000);
  };

  const currentSchema = activeTab === 'logs' ? null : SCHEMAS[activeTab];
  
  const filteredRows = activeTab === 'logs' ? [] : rows.filter(row => {
    const searchLower = searchQuery.toLowerCase().trim();
    const matchesSearch = searchQuery === '' || 
      currentSchema.fields.some(field => {
        const val = row[field.key];
        return val && String(val).toLowerCase().includes(searchLower);
      });

    if (activeTab === 'vgs' && filterExpiry !== 'all') {
      const eProcExpiry = row.eProcExpiry;
      const digitalKeyExpiry = row.digitalKeyExpiry;
      
      const checkExpiry = (date) => {
        if (!date) return false;
        const days = (new Date(date) - new Date()) / 86400000;
        if (filterExpiry === 'expired') return days < 0;
        if (filterExpiry === 'expiring-soon') return days >= 0 && days < 30;
        if (filterExpiry === 'valid') return days >= 30;
        return true;
      };

      const matchesExpiry = checkExpiry(eProcExpiry) || checkExpiry(digitalKeyExpiry);
      return matchesSearch && matchesExpiry;
    }

    return matchesSearch;
  });

  // Pagination logic
  const totalPages = Math.ceil(filteredRows.length / ROWS_PER_PAGE);
  const startIdx = (currentPage - 1) * ROWS_PER_PAGE;
  const endIdx = startIdx + ROWS_PER_PAGE;
  const paginatedRows = filteredRows.slice(startIdx, endIdx);

  // Reset to page 1 when filters change
  useEffect(() => {
    setCurrentPage(1);
  }, [searchQuery, filterExpiry, activeTab]);

  const expiryStats = {
    expired: 0,
    expiringSoon: 0,
    valid: 0
  };

  if (activeTab === 'vgs') {
    rows.forEach(row => {
      [row.eProcExpiry, row.digitalKeyExpiry].forEach(date => {
        if (!date) return;
        const days = (new Date(date) - new Date()) / 86400000;
        if (days < 0) expiryStats.expired++;
        else if (days < 30) expiryStats.expiringSoon++;
        else expiryStats.valid++;
      });
    });
  }

  if (authLoading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-gradient-to-br from-slate-900 via-indigo-900 to-slate-900">
        <div className="text-center">
          <Loader2 className="animate-spin text-indigo-400 mx-auto mb-4" size={48} />
          <p className="text-indigo-200 font-medium">Loading...</p>
        </div>
      </div>
    );
  }

  if (!staffUser) return <LoginScreen onLogin={handleGoogleSignIn} loading={signingIn} error={loginError} />;

  const ActiveIcon = currentSchema ? currentSchema.icon : History;

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 via-indigo-50/30 to-purple-50/30 text-slate-800 font-sans relative overflow-x-hidden">
      
      <div className="fixed inset-0 pointer-events-none overflow-hidden">
        <div className="absolute top-0 right-0 w-[500px] h-[500px] bg-indigo-200/20 rounded-full blur-3xl" />
        <div className="absolute bottom-0 left-0 w-[500px] h-[500px] bg-purple-200/20 rounded-full blur-3xl" />
      </div>

      <AddRecordModal 
        isOpen={isAddModalOpen} 
        onClose={() => setIsAddModalOpen(false)}
        activeTab={activeTab}
        currentUser={staffUser}
        onSave={(msg) => showNotification(msg, 'success')}
      />

      {notification && (
        <div className={`fixed top-6 right-6 z-[100] px-6 py-4 rounded-2xl shadow-2xl text-white font-medium flex items-center gap-3 animate-in slide-in-from-top-2 fade-in duration-300 backdrop-blur-xl ${
          notification.type === 'error' ? 'bg-gradient-to-r from-red-600 to-red-700 border border-red-400/30' : 'bg-gradient-to-r from-green-600 to-green-700 border border-green-400/30'
        }`}>
          {notification.type === 'success' ? <CheckCircle size={24}/> : <AlertTriangle size={24}/>}
          <div>{notification.msg}</div>
          <button onClick={() => setNotification(null)} className="ml-2 opacity-70 hover:opacity-100"><X size={16}/></button>
        </div>
      )}

      <header className="bg-white/80 backdrop-blur-xl border-b border-slate-200/50 sticky top-0 z-20 shadow-lg relative">
        <div className="px-6 h-16 flex justify-between items-center">
          <div className="flex items-center gap-3">
            <div className="bg-gradient-to-br from-indigo-600 to-purple-600 text-white p-2 rounded-xl shadow-lg shadow-indigo-200">
              <LayoutGrid size={22} />
            </div>
            <h1 className="font-bold text-xl text-slate-800 tracking-tight">
              VG Solution <span className="text-slate-300 font-light">|</span> <span className="bg-gradient-to-r from-indigo-600 to-purple-600 bg-clip-text text-transparent">Office</span>
            </h1>
          </div>
          
          <div className="flex items-center gap-4">
            <div className="hidden md:flex items-center gap-3 mr-2">
              {staffUser.photoURL && (
                <img 
                  src={staffUser.photoURL} 
                  alt={staffUser.name}
                  className="w-10 h-10 rounded-full border-2 border-white/20 shadow-lg"
                />
              )}
              <div className="flex flex-col items-start">
                <span className="text-xs font-semibold text-slate-400 uppercase tracking-wider">Current User</span>
                <span className="text-sm font-bold bg-gradient-to-r from-indigo-600 to-purple-600 bg-clip-text text-transparent">
                  {staffUser.name}
                </span>
              </div>
            </div>
            <div className="h-8 w-[1px] bg-slate-200 hidden md:block"></div>
            <button 
              onClick={handleSignOut}
              className="flex items-center gap-2 text-slate-500 hover:text-red-600 hover:bg-red-50 px-4 py-2 rounded-xl transition-all text-sm font-medium shadow-sm"
            >
              <LogOut size={16} />
              <span className="hidden sm:inline">Logout</span>
            </button>
          </div>
        </div>
        
        <div className="px-6 flex gap-2 bg-gradient-to-r from-slate-50 to-white border-t border-slate-100/50 overflow-x-auto hide-scrollbar">
          {Object.keys(SCHEMAS).map(key => {
            const schema = SCHEMAS[key];
            const isActive = activeTab === key;
            const TabIcon = schema.icon;
            
            const activeColor = {
                indigo: 'text-indigo-600 border-indigo-600 bg-gradient-to-r from-indigo-50 to-indigo-100/50 shadow-sm',
                emerald: 'text-emerald-600 border-emerald-600 bg-gradient-to-r from-emerald-50 to-emerald-100/50 shadow-sm',
                purple: 'text-purple-600 border-purple-600 bg-gradient-to-r from-purple-50 to-purple-100/50 shadow-sm',
            }[schema.color];

            return (
              <button
                key={key}
                onClick={() => setActiveTab(key)}
                className={`flex items-center gap-2 px-6 py-3.5 text-sm font-bold border-b-3 transition-all whitespace-nowrap rounded-t-lg ${
                  isActive 
                    ? activeColor
                    : 'border-transparent text-slate-500 hover:text-slate-700 hover:bg-slate-50/80'
                }`}
              >
                <TabIcon size={18} className={isActive ? 'animate-pulse' : ''} />
                {schema.title}
              </button>
            );
          })}
          
          {/* Audit Logs Tab */}
          <button
            onClick={() => setActiveTab('logs')}
            className={`flex items-center gap-2 px-6 py-3.5 text-sm font-bold border-b-3 transition-all whitespace-nowrap rounded-t-lg ${
              activeTab === 'logs'
                ? 'text-slate-600 border-slate-600 bg-gradient-to-r from-slate-50 to-slate-100/50 shadow-sm'
                : 'border-transparent text-slate-500 hover:text-slate-700 hover:bg-slate-50/80'
            }`}
          >
            <History size={18} className={activeTab === 'logs' ? 'animate-pulse' : ''} />
            Audit Logs
          </button>
        </div>
      </header>

      <main className="p-4 md:p-8 max-w-[1600px] mx-auto relative">
        
        {activeTab === 'logs' ? (
          <AuditLogsTab currentUser={staffUser} />
        ) : (
          <>
            {activeTab === 'vgs' && (
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-6">
                <div className="bg-gradient-to-br from-red-50 to-red-100 border border-red-200 rounded-2xl p-5 shadow-lg">
                  <div className="flex items-center justify-between">
                    <div>
                      <p className="text-xs font-bold text-red-600 uppercase tracking-wider mb-1">Expired</p>
                      <p className="text-3xl font-bold text-red-700">{expiryStats.expired}</p>
                    </div>
                    <div className="bg-red-200 p-3 rounded-xl">
                      <AlertTriangle className="text-red-700" size={28} />
                    </div>
                  </div>
                </div>
                
                <div className="bg-gradient-to-br from-orange-50 to-orange-100 border border-orange-200 rounded-2xl p-5 shadow-lg">
                  <div className="flex items-center justify-between">
                    <div>
                      <p className="text-xs font-bold text-orange-600 uppercase tracking-wider mb-1">Expiring Soon</p>
                      <p className="text-3xl font-bold text-orange-700">{expiryStats.expiringSoon}</p>
                    </div>
                    <div className="bg-orange-200 p-3 rounded-xl">
                      <AlertTriangle className="text-orange-700" size={28} />
                    </div>
                  </div>
                </div>
                
                <div className="bg-gradient-to-br from-green-50 to-green-100 border border-green-200 rounded-2xl p-5 shadow-lg">
                  <div className="flex items-center justify-between">
                    <div>
                      <p className="text-xs font-bold text-green-600 uppercase tracking-wider mb-1">Valid</p>
                      <p className="text-3xl font-bold text-green-700">{expiryStats.valid}</p>
                    </div>
                    <div className="bg-green-200 p-3 rounded-xl">
                      <CheckCircle className="text-green-700" size={28} />
                    </div>
                  </div>
                </div>
              </div>
            )}

            <div className="flex flex-col md:flex-row justify-between items-center mb-6 gap-4 bg-white/80 backdrop-blur-xl p-5 rounded-2xl border border-slate-200/50 shadow-xl">
              <div className="flex items-center gap-4">
                 <div className={`p-3 rounded-xl shadow-lg ${
                     activeTab === 'vgs' ? 'bg-gradient-to-br from-indigo-500 to-indigo-600 text-white' : 
                     activeTab === 'epf' ? 'bg-gradient-to-br from-emerald-500 to-emerald-600 text-white' : 
                     'bg-gradient-to-br from-purple-500 to-purple-600 text-white'
                 }`}>
                    <ActiveIcon size={28} />
                 </div>
                 <div>
                    <h2 className="font-bold text-xl text-slate-800">{currentSchema.title}</h2>
                    <p className="text-sm text-slate-500 font-medium flex items-center gap-2">
                      <span className="inline-flex items-center px-2 py-0.5 rounded-full text-xs font-bold bg-slate-100 text-slate-700">
                        {filteredRows.length}
                      </span>
                      {searchQuery || filterExpiry !== 'all' ? 'filtered records' : 'total records'}
                    </p>
                 </div>
              </div>

              <div className="flex flex-wrap items-center gap-3 w-full md:w-auto">
                
                <button
                  onClick={async () => {
                    if (!filteredRows || filteredRows.length === 0) {
                      alert('No data to download');
                      return;
                    }
                    const success = await downloadExcel(filteredRows, currentSchema, activeTab);
                    if (success) {
                      showNotification('Excel file downloaded successfully!', 'success');
                    } else {
                      showNotification('Failed to download Excel file', 'error');
                    }
                  }}
                  className="flex items-center justify-center gap-2 bg-gradient-to-r from-slate-700 to-slate-800 hover:from-slate-800 hover:to-slate-900 text-white px-5 py-3 rounded-xl font-semibold transition-all shadow-lg shadow-slate-300 active:scale-95 w-full md:w-auto"
                >
                  <Download size={18} />
                  <span>Download Excel</span>
                </button>

                <button
                  onClick={() => setIsAddModalOpen(true)}
                  className="flex items-center justify-center gap-2 bg-gradient-to-r from-indigo-600 to-purple-600 hover:from-indigo-700 hover:to-purple-700 text-white px-5 py-3 rounded-xl font-semibold transition-all shadow-lg shadow-indigo-200 active:scale-95 w-full md:w-auto"
                >
                  <Plus size={18} />
                  <span>Add Record</span>
                </button>

                <label className={`flex items-center justify-center gap-2 cursor-pointer text-white px-5 py-3 rounded-xl font-semibold transition-all shadow-lg active:scale-95 w-full md:w-auto ${
                     importStatus ? 'bg-slate-400 cursor-not-allowed' : 
                     activeTab === 'vgs' ? 'bg-gradient-to-r from-indigo-600 to-indigo-700 hover:from-indigo-700 hover:to-indigo-800 shadow-indigo-200' : 
                     activeTab === 'epf' ? 'bg-gradient-to-r from-emerald-600 to-emerald-700 hover:from-emerald-700 hover:to-emerald-800 shadow-emerald-200' : 
                     'bg-gradient-to-r from-purple-600 to-purple-700 hover:from-purple-700 hover:to-purple-800 shadow-purple-200'
                }`}>
                  {importStatus ? (
                      <Loader2 className="animate-spin" size={18} />
                  ) : (
                      <UploadCloud size={18} />
                  )}
                  <span>{importStatus || 'Import Excel'}</span>
                  <input 
                    type="file" 
                    accept=".xlsx, .xls" 
                    disabled={!!importStatus}
                    hidden 
                    onChange={e => {
                      if (e.target.files && e.target.files[0]) {
                        importExcel(e.target.files[0]);
                        e.target.value = null; 
                      }
                    }} 
                  />
                </label>
              </div>
            </div>

            <div className="bg-white/80 backdrop-blur-xl rounded-2xl border border-slate-200/50 shadow-lg p-4 mb-6">
              <div className="flex flex-col md:flex-row gap-4">
                <div className="flex-1">
                  <input
                    type="text"
                    placeholder="🔍 Search across all fields..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="w-full px-4 py-3 border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all shadow-sm bg-white/50"
                  />
                </div>
                
                {activeTab === 'vgs' && (
                  <select
                    value={filterExpiry}
                    onChange={(e) => setFilterExpiry(e.target.value)}
                    className="px-4 py-3 border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all shadow-sm bg-white/50 font-medium"
                  >
                    <option value="all">All Status</option>
                    <option value="expired">🔴 Expired Only</option>
                    <option value="expiring-soon">🟠 Expiring Soon</option>
                    <option value="valid">🟢 Valid Only</option>
                  </select>
                )}
                
                {(searchQuery || filterExpiry !== 'all') && (
                  <button
                    onClick={() => {
                      setSearchQuery('');
                      setFilterExpiry('all');
                    }}
                    className="px-4 py-3 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold rounded-xl transition-all flex items-center gap-2"
                  >
                    <X size={16} />
                    Clear Filters
                  </button>
                )}
              </div>
            </div>

            <div className="bg-white/80 backdrop-blur-xl rounded-2xl shadow-2xl border border-slate-200/50 overflow-hidden ring-1 ring-black/5">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse table-auto min-w-[1000px]">
                  <thead>
                    <tr className="bg-gradient-to-r from-slate-50 to-slate-100/50 border-b border-slate-200">
                      {currentSchema.fields.map(field => (
                        <th key={field.key} className="px-6 py-4 text-xs font-bold text-slate-600 uppercase tracking-wider whitespace-nowrap min-w-[160px]">
                            {field.label}
                        </th>
                      ))}
                      <th className="px-6 py-4 text-xs font-bold text-slate-600 uppercase tracking-wider text-right sticky right-0 bg-gradient-to-r from-slate-50 to-slate-100/50 z-10 w-[120px] shadow-lg">
                        Actions
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {paginatedRows.length === 0 ? (
                      <tr>
                        <td colSpan={currentSchema.fields.length + 1} className="p-16 text-center">
                          <div className="flex flex-col items-center justify-center text-slate-400">
                            <div className="bg-gradient-to-br from-slate-50 to-slate-100 p-6 rounded-2xl mb-4 shadow-inner">
                                {searchQuery || filterExpiry !== 'all' ? (
                                  <AlertTriangle size={56} className="text-slate-300" />
                                ) : (
                                  <FileText size={56} className="text-slate-300" />
                                )}
                            </div>
                            <p className="text-xl font-bold text-slate-600 mb-1">
                              {searchQuery || filterExpiry !== 'all' ? 'No matching records found' : 'No records found'}
                            </p>
                            <p className="text-sm text-slate-500">
                              {searchQuery || filterExpiry !== 'all' 
                                ? 'Try adjusting your search or filters' 
                                : 'Upload an Excel file or add a record manually to get started'}
                            </p>
                          </div>
                        </td>
                      </tr>
                    ) : (
                      paginatedRows.map(r => (
                        <tr key={r.id} className="hover:bg-gradient-to-r hover:from-slate-50/80 hover:to-transparent transition-all duration-200 group">
                          {currentSchema.fields.map(field => {
                            const val = r[field.key];
                            const isDate = field.type === 'date';
                            const isEditing = editingId === r.id;

                            return (
                              <td key={field.key} className="px-6 py-4 text-sm">
                                {isEditing ? (
                                    <input 
                                      type={field.type === 'date' ? 'date' : 'text'}
                                      className="w-full border border-indigo-200 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-200 rounded-lg px-3 py-2 outline-none transition-all bg-white shadow-sm" 
                                      defaultValue={val} 
                                      autoFocus={field.key === currentSchema.fields[0].key}
                                      onChange={e => setForm({ ...form, [field.key]: e.target.value })} 
                                    />
                                ) : (
                                    <span className={`${isDate ? expiryClass(val) : 'text-slate-700 font-medium'}`}>
                                      {val || <span className="text-slate-300 italic text-xs">--</span>}
                                    </span>
                                )}
                              </td>
                            );
                          })}

                          <td className="px-6 py-4 text-right sticky right-0 bg-white/90 group-hover:bg-gradient-to-l group-hover:from-slate-50/90 group-hover:to-transparent backdrop-blur-sm border-l border-transparent group-hover:border-slate-100 shadow-lg">
                            <div className="flex justify-end gap-2 opacity-100 sm:opacity-0 group-hover:opacity-100 transition-opacity">
                              {editingId === r.id ? (
                                <>
                                  <button onClick={() => saveEdit(r.id)} className="p-2.5 bg-gradient-to-r from-green-500 to-green-600 text-white rounded-xl hover:from-green-600 hover:to-green-700 transition shadow-md" title="Save">
                                      <Save size={16} />
                                  </button>
                                  <button onClick={() => setEditingId(null)} className="p-2.5 bg-gradient-to-r from-slate-100 to-slate-200 text-slate-600 rounded-xl hover:from-slate-200 hover:to-slate-300 transition shadow-md" title="Cancel">
                                      <X size={16} />
                                  </button>
                                </>
                              ) : (
                                <>
                                  <button onClick={() => { setEditingId(r.id); setForm(r); }} className="p-2.5 text-indigo-600 hover:bg-gradient-to-r hover:from-indigo-50 hover:to-indigo-100 rounded-xl transition shadow-sm" title="Edit">
                                      <Edit2 size={16} />
                                  </button>
                                  <button onClick={() => deleteRecord(r.id)} className="p-2.5 text-slate-400 hover:text-red-600 hover:bg-gradient-to-r hover:from-red-50 hover:to-red-100 rounded-xl transition shadow-sm" title="Delete">
                                      <Trash2 size={16} />
                                  </button>
                                </>
                              )}
                            </div>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
              
              {filteredRows.length > 0 && (
                <Pagination 
                  currentPage={currentPage}
                  totalPages={totalPages}
                  onPageChange={setCurrentPage}
                />
              )}
            </div>
          </>
        )}
      </main>
    </div>
  );
}