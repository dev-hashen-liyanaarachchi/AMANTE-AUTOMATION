import React, { useState, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';
import {
  Upload,
  Play,
  Trash2,
  Download,
  Copy,
  Check,
  Database,
  Settings,
  Users,
  LogOut,
  FolderOpen,
  Sparkles,
  FileSpreadsheet,
  ShieldCheck,
  User as UserIcon,
  Plus,
  AlertCircle,
  CheckCircle2,
  Building2,
  Layers,
  RefreshCw,
  X,
  Heart,
  Truck,
  PackageCheck,
  ClipboardList,
  Search,
  ChevronRight,
  Zap,
  Sun,
  Moon,
  ListFilter,
  PanelLeftClose,
  PanelLeftOpen,
  QrCode,
  Boxes,
  ScanBarcode,
  ShoppingBag,
  ScanLine,
  Mail,
  Clock,
} from 'lucide-react';
import {
  AppUser,
  CustomerRecord,
  getSupabaseCredentials,
  saveSupabaseCredentials,
  syncMrpToSupabase,
  fetchMrpFromDatabase,
  saveSkuToLocalDb,
  loadSkuFromLocalDb,
  syncSkuToSupabase,
  fetchSkuFromDatabase,
  fetchCustomersFromDatabase,
  addCustomerToDatabase,
  deleteCustomerFromDatabase,
  fetchUsersFromDatabase,
  addUserToDatabase,
  deleteUserFromDatabase,
  authenticateUserWithDatabase,
  fetchCustomerModulesFromDatabase,
  SUPABASE_SQL_SCHEMA,
} from './lib/supabase';
import {
  OUTBOUND_DETAIL_HEADERS,
  OUTBOUND_MASTER_HEADERS,
  QR_PRINT_HEADERS,
  SUMMARY_HEADERS,
  MRP_HEADERS,
  SKU_HEADERS,
  indexToColLetter,
} from './lib/macroHeaders';
import {
  WorkbookState,
  consolidateCategoryFiles,
  executeCreatePick,
  executeUpdateTracking,
  executeExportPickSheets,
  executeProcessAndExportMRP,
  copySummaryTableForEmail,
  copyFreeIssueTableForEmail,
  copyPicklistTableForEmail,
  copyCombinedEmailTables,
} from './lib/darazMacroEngine';
import { BulkMacroView } from './components/BulkMacroView';
import { EcomInventoryCheckView } from './components/EcomInventoryCheckView';
import { CityPakCreatorView } from './components/CityPakCreatorView';
import { OutboundPlGeneratorView } from './components/OutboundPlGeneratorView';
import { BarcodePickView } from './components/BarcodePickView';
import { EcomGdnView } from './components/EcomGdnView';
import { AmanteAsnView } from './components/AmanteAsnView';
import { RanjanasGdnReconciliationView } from './components/RanjanasGdnReconciliationView';
import { EflRiderAuthView } from './components/EflRiderAuthView';
import { EcomEmailModal } from './components/EcomEmailModal';

type SheetTabName =
  | 'BUTTON'
  | 'Summary'
  | 'QR Print'
  | 'OutBound MASTER'
  | 'OutBound Detail'
  | 'Customer Order'
  | 'Inventory'
  | 'Free Issue'
  | 'AWB'
  | 'MRN'
  | 'MRP';

interface StoredAccount extends AppUser {
  password?: string;
}

interface CustomerModule {
  id: string;
  name: string;
  description: string;
  status: 'active' | 'upcoming';
  category: string;
}

const CUSTOMER_MODULES: Record<string, CustomerModule[]> = {
  AMANTE: [
    {
      id: 'daraz-pick',
      name: 'ECOM Pick Generator',
      description: 'Auto-allocates picklists, groups orders, generates QR & MRP allocation.',
      status: 'active',
      category: 'E-Commerce Logistics',
    },
    {
      id: 'amante-bulk',
      name: 'Amante Bulk Pick',
      description: 'B2B store distribution, Style/PO batching, BG=0 inventory filtering & bin packing.',
      status: 'active',
      category: 'B2B Logistics',
    },
    {
      id: 'mrn-bulk-pick',
      name: 'MRN Pick Generator',
      description: 'MRN reservation-based pick generator with Part No (Col C) & Reserved Qty (Col L) allocation, Style batching, BG=0 inventory filtering & bin packing.',
      status: 'active',
      category: 'B2B Logistics',
    },
    {
      id: 'ecom-inventory-check',
      name: 'ECOM Inventory Check',
      description: 'Customer & Sales Orders XLOOKUP match, SKU extraction, BG=0 inventory filtering, and stock allocation color coding.',
      status: 'active',
      category: 'Inventory Verification',
    },
    {
      id: 'citypak-creator',
      name: 'CityPak Dispatch Creator',
      description: 'Auto-generates Citypak courier consignment manifests by Pick No with COD calculation & export.',
      status: 'active',
      category: 'Courier Dispatch',
    },
    {
      id: 'outbound-pl-generator',
      name: 'AMANTE Outbound PL Generator',
      description: 'Carton-level Packing List generator from HJ Inventory with Ctn & Part No sorting, GTIN cleanup, variance tracking, and individual Excel exports.',
      status: 'active',
      category: 'Outbound Logistics',
    },
    {
      id: 'barcode-pick',
      name: 'Barcode Pick',
      description: 'Automated sequential GTIN allocation from available inventory to generate UPLOAD sheets with partial row tracking & export.',
      status: 'active',
      category: 'B2B Logistics',
    },
    {
      id: 'ecom-gdn',
      name: 'ECOM GDN & Reconciliation',
      description: 'Reconciles Uniware Sales Orders with Outbound Load scans, detects variances, generates Uniware Upload CSV, and summarizes dispatch stats.',
      status: 'active',
      category: 'Reconciliation & Dispatch',
    },
    {
      id: 'amante-asn',
      name: 'AMANTE ASN & Inbound Generator',
      description: 'Generates ASN Details, Inbound Orders PO Master/Details, HU_IDs, Item Master (63-col SKU Master & 67-col SKU UOM), and converted ADV Packing Lists.',
      status: 'active',
      category: 'Inbound & ASN Management',
    },
    {
      id: 'ranjanas-gdn-reconciliation',
      name: 'Ranjanas GDN Reconciliation',
      description: 'Reconciles Current Inventory Report against IFS Transaction History by Color/Part No with multi-PO & Transport Task filtering, SUMIF aggregation & export.',
      status: 'active',
      category: 'Reconciliation & GDN',
    },
  ],
  'EFL OTHER': [
    {
      id: 'rider-auth-letters',
      name: 'Rider Authorization Letters (PDF)',
      description: 'Upload Manpower Excel & set monthly validity date range to generate user-wise PDF authorization letters in a ZIP archive.',
      status: 'active',
      category: 'Security & Manpower',
    },
  ],
};

function EflBrandBadge({
  size = 'md',
  isDark = true,
}: {
  size?: 'sm' | 'md' | 'lg';
  isDark?: boolean;
}) {
  const textSizes = {
    sm: 'text-base',
    md: 'text-xl',
    lg: 'text-2xl',
  };
  const boxSizes = {
    sm: 'px-2 py-0.5 text-sm',
    md: 'px-2.5 py-1 text-lg',
    lg: 'px-3 py-1 text-xl',
  };
  return (
    <div className="inline-flex items-center gap-2 select-none">
      <span
        className={`font-black tracking-tighter ${
          isDark ? 'text-slate-100' : 'text-slate-900'
        } ${textSizes[size]}`}
      >
        3PL
      </span>
      <span className={`h-6 w-[2px] rounded-full ${isDark ? 'bg-slate-700' : 'bg-slate-300'}`} />
      <span
        className={`font-black tracking-tight text-white bg-gradient-to-br from-orange-500 to-orange-600 rounded-md rounded-br-xl shadow-md shadow-orange-500/25 leading-none ${boxSizes[size]}`}
      >
        efl<sup className="text-[10px] font-bold ml-0.5">®</sup>
      </span>
    </div>
  );
}

function HashBrandBadge({ isDark = true }: { isDark?: boolean }) {
  return (
    <div className="inline-flex items-center gap-2 select-none">
      <div className="w-8 h-8 rounded-xl bg-gradient-to-br from-blue-600 via-indigo-600 to-purple-600 flex items-center justify-center shadow-md shadow-indigo-500/25 font-black text-white text-base tracking-tighter shrink-0">
        H
      </div>
      <div className="flex flex-col text-left">
        <span
          className={`text-xs font-black tracking-[0.22em] leading-none ${
            isDark ? 'text-white' : 'text-slate-900'
          }`}
        >
          HASH
        </span>
        <span
          className={`text-[9px] font-bold tracking-[0.14em] uppercase mt-0.5 ${
            isDark ? 'text-indigo-300' : 'text-indigo-600'
          }`}
        >
          Software Solutions
        </span>
      </div>
    </div>
  );
}

export function getModuleVisual(moduleId: string) {
  switch (moduleId) {
    case 'daraz-pick':
      return {
        icon: QrCode,
        name: 'ECOM Pick Generator',
        shortCode: 'PK',
        category: 'E-Commerce Logistics',
        badgeBg: 'bg-gradient-to-tr from-amber-500 to-orange-500 text-white shadow-orange-500/30',
        activeRing: 'ring-2 ring-orange-500 shadow-orange-500/40',
        textColor: 'text-orange-500',
        borderColor: 'border-orange-500',
      };
    case 'amante-bulk':
      return {
        icon: Boxes,
        name: 'Amante Bulk Pick',
        shortCode: 'BP',
        category: 'B2B Logistics',
        badgeBg: 'bg-gradient-to-tr from-blue-600 via-indigo-600 to-indigo-700 text-white shadow-indigo-500/30',
        activeRing: 'ring-2 ring-indigo-500 shadow-indigo-500/40',
        textColor: 'text-indigo-400',
        borderColor: 'border-indigo-500',
      };
    case 'mrn-bulk-pick':
      return {
        icon: FileSpreadsheet,
        name: 'MRN Pick Generator',
        shortCode: 'MRN',
        category: 'B2B Logistics',
        badgeBg: 'bg-gradient-to-tr from-cyan-600 via-teal-600 to-emerald-700 text-white shadow-teal-500/30',
        activeRing: 'ring-2 ring-teal-500 shadow-teal-500/40',
        textColor: 'text-teal-400',
        borderColor: 'border-teal-500',
      };
    case 'ecom-inventory-check':
      return {
        icon: ScanBarcode,
        name: 'ECOM Inventory Check',
        shortCode: 'IC',
        category: 'Stock Verification',
        badgeBg: 'bg-gradient-to-tr from-emerald-600 via-teal-600 to-emerald-700 text-white shadow-emerald-500/30',
        activeRing: 'ring-2 ring-emerald-500 shadow-emerald-500/40',
        textColor: 'text-emerald-400',
        borderColor: 'border-emerald-500',
      };
    case 'citypak-creator':
      return {
        icon: Truck,
        name: 'CityPak Dispatch Creator',
        shortCode: 'CP',
        category: 'Courier Dispatch',
        badgeBg: 'bg-gradient-to-tr from-fuchsia-600 via-purple-600 to-purple-700 text-white shadow-purple-500/30',
        activeRing: 'ring-2 ring-purple-500 shadow-purple-500/40',
        textColor: 'text-purple-400',
        borderColor: 'border-purple-500',
      };
    case 'outbound-pl-generator':
      return {
        icon: PackageCheck,
        name: 'AMANTE Outbound PL Generator',
        shortCode: 'PL',
        category: 'Outbound Packing Lists',
        badgeBg: 'bg-gradient-to-tr from-teal-500 via-emerald-600 to-teal-700 text-white shadow-teal-500/30',
        activeRing: 'ring-2 ring-teal-500 shadow-teal-500/40',
        textColor: 'text-teal-400',
        borderColor: 'border-teal-500',
      };
    case 'barcode-pick':
      return {
        icon: ScanLine,
        name: 'Barcode Pick',
        shortCode: 'BP',
        category: 'Bulk Pick Allocation',
        badgeBg: 'bg-gradient-to-tr from-cyan-600 via-blue-600 to-indigo-600 text-white shadow-cyan-500/30',
        activeRing: 'ring-2 ring-cyan-500 shadow-cyan-500/40',
        textColor: 'text-cyan-400',
        borderColor: 'border-cyan-500',
      };
    case 'rider-auth-letters':
      return {
        icon: ShieldCheck,
        name: 'Rider Authorization Letters (PDF)',
        shortCode: 'RA',
        category: 'Security & Manpower',
        badgeBg: 'bg-gradient-to-tr from-orange-500 via-amber-500 to-rose-500 text-white shadow-orange-500/30',
        activeRing: 'ring-2 ring-orange-500 shadow-orange-500/40',
        textColor: 'text-orange-400',
        borderColor: 'border-orange-500',
      };
    default:
      return {
        icon: FileSpreadsheet,
        name: 'Automation Module',
        shortCode: 'MD',
        category: 'Macro Pipeline',
        badgeBg: 'bg-gradient-to-tr from-slate-600 to-slate-800 text-white shadow-slate-500/30',
        activeRing: 'ring-2 ring-orange-500 shadow-orange-500/40',
        textColor: 'text-slate-400',
        borderColor: 'border-orange-500',
      };
  }
}

const INACTIVITY_TIMEOUT_MS = 30 * 60 * 1000; // 30 minutes inactivity timeout
const STORAGE_KEY_LAST_ACTIVE = 'efl_last_activity_time';

export function App() {
  const [sessionNotice, setSessionNotice] = useState<string>('');

  // 100% DB-driven user accounts (no mock, no localstorage cache)
  const [accounts, setAccounts] = useState<AppUser[]>([]);

  const [currentUser, setCurrentUser] = useState<AppUser | null>(() => {
    const saved = localStorage.getItem('efl_active_user');
    if (!saved) return null;

    // Check if session has expired (> 30 min of inactivity since last action)
    const lastActiveStr = localStorage.getItem(STORAGE_KEY_LAST_ACTIVE);
    if (lastActiveStr) {
      const lastActive = parseInt(lastActiveStr, 10);
      if (!isNaN(lastActive) && Date.now() - lastActive > INACTIVITY_TIMEOUT_MS) {
        localStorage.removeItem('efl_active_user');
        localStorage.removeItem(STORAGE_KEY_LAST_ACTIVE);
        localStorage.setItem('efl_sidebar_open_v2', 'false');
        localStorage.setItem('efl_sidebar_open', 'false');
        return null;
      }
    }

    try {
      return JSON.parse(saved);
    } catch {
      return null;
    }
  });

  const [loginEmail, setLoginEmail] = useState('');
  const [loginPassword, setLoginPassword] = useState('');
  const [loginError, setLoginError] = useState('');

  const [customerRecords, setCustomerRecords] = useState<CustomerRecord[]>([]);
  const [newCustCode, setNewCustCode] = useState('');
  const [newCustName, setNewCustName] = useState('');
  const [newCustDesc, setNewCustDesc] = useState('');

  const [customers, setCustomers] = useState<string[]>(['AMANTE', 'EFL OTHER']);
  const [selectedCustomer, setSelectedCustomer] = useState<string>('AMANTE');
  const [selectedMacroId, setSelectedMacroId] = useState<string>('daraz-pick');
  const [activeSheet, setActiveSheet] = useState<SheetTabName>('BUTTON');
  const [sheetSearch, setSheetSearch] = useState('');

  const [isSidebarOpen, setIsSidebarOpen] = useState<boolean>(() => {
    const saved = localStorage.getItem('efl_sidebar_open_v2');
    if (saved === null) {
      localStorage.setItem('efl_sidebar_open_v2', 'false');
      return false; // Default: collapsed (icon-only mode w-20)
    }
    return saved === 'true';
  });

  const toggleSidebar = () => {
    setIsSidebarOpen((prev) => {
      const next = !prev;
      localStorage.setItem('efl_sidebar_open_v2', String(next));
      localStorage.setItem('efl_sidebar_open', String(next));
      return next;
    });
  };

  const [theme, setTheme] = useState<'dark' | 'light'>(() => {
    return (localStorage.getItem('efl_theme') as 'dark' | 'light') || 'dark';
  });

  const isDark = theme === 'dark';

  useEffect(() => {
    localStorage.setItem('efl_theme', theme);
    if (theme === 'dark') {
      document.documentElement.classList.add('dark');
      document.documentElement.classList.remove('light');
    } else {
      document.documentElement.classList.remove('dark');
      document.documentElement.classList.add('light');
    }
  }, [theme]);

  // Initial Workbook State starts with EMPTY picklist queue
  const [workbook, setWorkbook] = useState<WorkbookState>(() => ({
    awb: [],
    customerOrder: [],
    freeIssue: [],
    inventory: [],
    mrn: [],
    outboundMaster: [],
    outboundDetail: [],
    summary: [],
    qrPrint: [],
    pkInputs: [], // Default is clean and empty
    grandTotalQty: '',
    grandTotalOrders: '',
    buttonSummaryGroups: [],
    freeIssueStatusTable: [],
    mrp: [],
  }));

  const [loadedFilesReady, setLoadedFilesReady] = useState(false);
  const [isBusy, setIsBusy] = useState(false);
  const [busyText, setBusyText] = useState('');
  const [toast, setToast] = useState<{ type: 'success' | 'error' | 'info'; text: string } | null>(
    null
  );
  const [mrpSource, setMrpSource] = useState<'none' | 'local' | 'supabase' | 'empty'>('none');
  const [mrpLastSynced, setMrpLastSynced] = useState<string | null>(null);
  const [skuMasterRows, setSkuMasterRows] = useState<string[][]>(() => [SKU_HEADERS]);
  const [skuSource, setSkuSource] = useState<'none' | 'local' | 'supabase' | 'empty'>('none');
  const [skuLastSynced, setSkuLastSynced] = useState<string | null>(null);
  const [copiedType, setCopiedType] = useState<string | null>(null);
  const [amanteModules, setAmanteModules] = useState<CustomerModule[]>(CUSTOMER_MODULES.AMANTE);
  const [eflOtherModules, setEflOtherModules] = useState<CustomerModule[]>(
    CUSTOMER_MODULES['EFL OTHER']
  );

  // Modals
  const [showLoadModal, setShowLoadModal] = useState(false);
  const [showMrpModal, setShowMrpModal] = useState(false);
  const [showAdminModal, setShowAdminModal] = useState(false);
  const [showPasteModal, setShowPasteModal] = useState(false);
  const [showEcomEmailModal, setShowEcomEmailModal] = useState(false);
  const [pasteText, setPasteText] = useState('');

  // Staged Files for Import
  const [stagedFiles, setStagedFiles] = useState<{
    awb: File[];
    customerOrder: File[];
    freeIssue: File[];
    inventory: File[];
    mrn: File[];
  }>({
    awb: [],
    customerOrder: [],
    freeIssue: [],
    inventory: [],
    mrn: [],
  });
  const [fileInputResetKey, setFileInputResetKey] = useState(0);

  // Admin Config State
  const [sbUrl, setSbUrl] = useState('');
  const [sbKey, setSbKey] = useState('');
  const [adminTab, setAdminTab] = useState<'supabase' | 'customers' | 'users' | 'sql'>('supabase');
  const [newUserEmail, setNewUserEmail] = useState('');
  const [newUserName, setNewUserName] = useState('');
  const [newUserPassword, setNewUserPassword] = useState('');
  const [newUserRole, setNewUserRole] = useState<'admin' | 'user'>('user');
  const [newUserCustomer, setNewUserCustomer] = useState('AMANTE');

  // MRP Modal File
  const [mrpFile, setMrpFile] = useState<File | null>(null);
  const [mrpUploadProgress, setMrpUploadProgress] = useState<string>('');

  const notify = (type: 'success' | 'error' | 'info', text: string) => {
    setToast({ type, text });
    setTimeout(() => {
      setToast((cur) => (cur?.text === text ? null : cur));
    }, 4500);
  };

  // Check on initial load if previous session timed out
  useEffect(() => {
    const lastActiveStr = localStorage.getItem(STORAGE_KEY_LAST_ACTIVE);
    if (!currentUser && lastActiveStr) {
      const lastActive = parseInt(lastActiveStr, 10);
      if (!isNaN(lastActive) && Date.now() - lastActive > INACTIVITY_TIMEOUT_MS) {
        setSessionNotice('Your session expired after 30 minutes of inactivity. Please sign in again.');
        localStorage.removeItem(STORAGE_KEY_LAST_ACTIVE);
      }
    }
  }, []);

  // Track user activity and auto-logout after 30 minutes of inactivity
  const lastRecordedActivityRef = useRef<number>(Date.now());

  const recordUserActivity = () => {
    const now = Date.now();
    if (now - lastRecordedActivityRef.current > 4000) {
      lastRecordedActivityRef.current = now;
      if (currentUser) {
        localStorage.setItem(STORAGE_KEY_LAST_ACTIVE, now.toString());
      }
    }
  };

  useEffect(() => {
    if (!currentUser) return;

    localStorage.setItem(STORAGE_KEY_LAST_ACTIVE, Date.now().toString());
    lastRecordedActivityRef.current = Date.now();

    const events = ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart', 'click'];
    const handleEvent = () => recordUserActivity();

    events.forEach((ev) => window.addEventListener(ev, handleEvent, { passive: true }));

    const interval = setInterval(() => {
      const lastActiveStr = localStorage.getItem(STORAGE_KEY_LAST_ACTIVE);
      const lastActive = lastActiveStr ? parseInt(lastActiveStr, 10) : lastRecordedActivityRef.current;
      if (Date.now() - lastActive > INACTIVITY_TIMEOUT_MS) {
        handleLogout('inactivity');
      }
    }, 10000);

    return () => {
      events.forEach((ev) => window.removeEventListener(ev, handleEvent));
      clearInterval(interval);
    };
  }, [currentUser]);

  // Initial Load: Fetch cached credentials, Customers, Users & MRP from Supabase/IndexedDB
  useEffect(() => {
    const creds = getSupabaseCredentials();
    if (creds) {
      setSbUrl(creds.url);
      setSbKey(creds.key);
    }

    (async () => {
      // 1. Live Fetch Customers from Supabase Cloud DB
      try {
        const dbCusts = await fetchCustomersFromDatabase();
        if (dbCusts.length > 0) {
          setCustomerRecords(dbCusts);
          const mergedCodes = Array.from(
            new Set(['AMANTE', 'EFL OTHER', ...dbCusts.map((c) => c.code)])
          );
          setCustomers(mergedCodes);
        }
      } catch (err) {
        console.warn('Silent customer DB load error:', err);
      }

      // 2. Live Fetch Users 100% directly from Supabase Cloud DB
      try {
        const dbUsers = await fetchUsersFromDatabase();
        setAccounts(dbUsers);
      } catch (err) {
        console.error('Database load error:', err);
      }

      // 3. Live Fetch MRP Master DB
      try {
        const cached = await fetchMrpFromDatabase(MRP_HEADERS);
        if (cached && cached.rows.length > 1) {
          setWorkbook((prev) => ({ ...prev, mrp: cached.rows }));
          setMrpSource(cached.source);
          setMrpLastSynced(cached.updatedAt);
        }
      } catch (err) {
        console.warn('Silent MRP cache load error:', err);
      }

      // 4. Live Fetch SKU Master DB
      try {
        const cachedSku = await fetchSkuFromDatabase(SKU_HEADERS);
        if (cachedSku && cachedSku.rows.length > 1) {
          setSkuMasterRows(cachedSku.rows);
          setSkuSource(cachedSku.source);
          setSkuLastSynced(cachedSku.updatedAt);
        }
      } catch (err) {
        console.warn('Silent SKU cache load error:', err);
      }

      // 5. Live Fetch Automation Modules for AMANTE & EFL OTHER from Supabase DB
      try {
        const dbMods = await fetchCustomerModulesFromDatabase('AMANTE');
        if (dbMods && dbMods.length > 0) {
          const existingIds = new Set(dbMods.map((m) => m.id));
          const missing = CUSTOMER_MODULES.AMANTE.filter((m) => !existingIds.has(m.id));
          setAmanteModules([
            ...dbMods.map((m) => ({
              id: m.id,
              name: m.name,
              description: m.description,
              status: m.status as any,
              category: m.category,
            })),
            ...missing,
          ]);
        }
      } catch (err) {
        console.warn('Silent AMANTE module DB load error:', err);
      }

      try {
        const dbEflMods = await fetchCustomerModulesFromDatabase('EFL OTHER');
        if (dbEflMods && dbEflMods.length > 0) {
          const existingIds = new Set(dbEflMods.map((m) => m.id));
          const missing = CUSTOMER_MODULES['EFL OTHER'].filter((m) => !existingIds.has(m.id));
          setEflOtherModules([
            ...dbEflMods.map((m) => ({
              id: m.id,
              name: m.name,
              description: m.description,
              status: m.status as any,
              category: m.category,
            })),
            ...missing,
          ]);
        }
      } catch (err) {
        console.warn('Silent EFL OTHER module DB load error:', err);
      }
    })();
  }, []);

  useEffect(() => {
    if (selectedCustomer === 'AMANTE') {
      if (!amanteModules.some((m) => m.id === selectedMacroId)) {
        setSelectedMacroId(amanteModules[0]?.id || 'daraz-pick');
      }
      fetchCustomerModulesFromDatabase('AMANTE')
        .then((dbMods) => {
          if (dbMods && dbMods.length > 0) {
            const existingIds = new Set(dbMods.map((m) => m.id));
            const missing = CUSTOMER_MODULES.AMANTE.filter((m) => !existingIds.has(m.id));
            setAmanteModules([
              ...dbMods.map((m) => ({
                id: m.id,
                name: m.name,
                description: m.description,
                status: m.status as any,
                category: m.category,
              })),
              ...missing,
            ]);
          }
        })
        .catch((err) => console.warn('Could not load modules:', err));
    } else if (selectedCustomer === 'EFL OTHER') {
      if (!eflOtherModules.some((m) => m.id === selectedMacroId)) {
        setSelectedMacroId(eflOtherModules[0]?.id || 'rider-auth-letters');
      }
      fetchCustomerModulesFromDatabase('EFL OTHER')
        .then((dbMods) => {
          if (dbMods && dbMods.length > 0) {
            const existingIds = new Set(dbMods.map((m) => m.id));
            const missing = CUSTOMER_MODULES['EFL OTHER'].filter((m) => !existingIds.has(m.id));
            setEflOtherModules([
              ...dbMods.map((m) => ({
                id: m.id,
                name: m.name,
                description: m.description,
                status: m.status as any,
                category: m.category,
              })),
              ...missing,
            ]);
          }
        })
        .catch((err) => console.warn('Could not load EFL OTHER modules:', err));
    }
  }, [selectedCustomer]);

  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoginError('');
    setSessionNotice('');
    setIsBusy(true);
    setBusyText('Authenticating with Supabase Database...');

    try {
      // Authenticate directly against Supabase app_users table (No mock fallback!)
      const dbUser = await authenticateUserWithDatabase(loginEmail, loginPassword);
      if (dbUser) {
        const safeUser: AppUser = {
          id: dbUser.id,
          email: dbUser.email,
          name: dbUser.name,
          role: dbUser.role,
          customerAccess: dbUser.customerAccess,
          createdAt: dbUser.createdAt || new Date().toISOString(),
        };
        setCurrentUser(safeUser);
        localStorage.setItem('efl_active_user', JSON.stringify(safeUser));
        localStorage.setItem(STORAGE_KEY_LAST_ACTIVE, Date.now().toString());
        lastRecordedActivityRef.current = Date.now();
        notify('success', `Welcome back, ${safeUser.name}! (Authenticated via Supabase DB)`);
        return;
      }

      setLoginError('Invalid work email or password. User record not found in Supabase Database.');
    } catch (err: any) {
      setLoginError(`Authentication error: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleLogout = (reason?: 'user' | 'inactivity' | unknown) => {
    // 1. Clear session
    setCurrentUser(null);
    localStorage.removeItem('efl_active_user');
    localStorage.removeItem(STORAGE_KEY_LAST_ACTIVE);

    // 2. Reset sidebar to default (collapsed)
    setIsSidebarOpen(false);
    localStorage.setItem('efl_sidebar_open_v2', 'false');
    localStorage.setItem('efl_sidebar_open', 'false');

    // 3. Reset module switcher & customer to defaults
    setSelectedCustomer('AMANTE');
    setSelectedMacroId('daraz-pick');
    setActiveSheet('BUTTON');
    setSheetSearch('');

    // 4. Reset workbook & staging files
    setLoadedFilesReady(false);
    setStagedFiles({
      awb: [],
      customerOrder: [],
      freeIssue: [],
      inventory: [],
      mrn: [],
    });
    setFileInputResetKey((prev) => prev + 1);
    setWorkbook({
      awb: [],
      customerOrder: [],
      freeIssue: [],
      inventory: [],
      mrn: [],
      outboundMaster: [],
      outboundDetail: [],
      summary: [],
      qrPrint: [],
      pkInputs: [],
      grandTotalQty: '',
      grandTotalOrders: '',
      buttonSummaryGroups: [],
      freeIssueStatusTable: [],
      mrp: [],
    });

    // 5. Close all open modals
    setShowLoadModal(false);
    setShowMrpModal(false);
    setShowAdminModal(false);
    setShowPasteModal(false);
    setShowEcomEmailModal(false);
    setPasteText('');

    // 6. Reset login inputs
    setLoginEmail('');
    setLoginPassword('');
    setLoginError('');

    if (reason === 'inactivity') {
      setSessionNotice('Session expired due to 30 minutes of inactivity. All modules and sidebar have been reset to defaults.');
      notify('info', 'Session expired due to 30 minutes of inactivity.');
    } else {
      setSessionNotice('');
      notify('info', 'Signed out successfully. All modules and sidebar reset to defaults.');
    }
  };

  const handleMasterDirectorySelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    if (files.length === 0) return;

    const buckets: {
      awb: File[];
      customerOrder: File[];
      freeIssue: File[];
      inventory: File[];
      mrn: File[];
    } = {
      awb: [],
      customerOrder: [],
      freeIssue: [],
      inventory: [],
      mrn: [],
    };

    files.forEach((file) => {
      const path = (file.webkitRelativePath || file.name).toLowerCase();
      if (path.includes('awb')) buckets.awb.push(file);
      else if (path.includes('customer') || path.includes('order')) buckets.customerOrder.push(file);
      else if (path.includes('free') || path.includes('issue')) buckets.freeIssue.push(file);
      else if (path.includes('inventory') || path.includes('hj')) buckets.inventory.push(file);
      else if (path.includes('mrn')) buckets.mrn.push(file);
    });

    setStagedFiles(buckets);
    notify(
      'info',
      `Detected: ${buckets.customerOrder.length} Orders, ${buckets.inventory.length} Inventory, ${buckets.freeIssue.length} Free Issue, ${buckets.awb.length} AWB, ${buckets.mrn.length} MRN.`
    );
  };

  const handleClearStagedFiles = () => {
    setStagedFiles({
      awb: [],
      customerOrder: [],
      freeIssue: [],
      inventory: [],
      mrn: [],
    });
    setFileInputResetKey((prev) => prev + 1);
    notify('info', 'All staged files cleared from import queue.');
  };

  const handleImportStagedFiles = async () => {
    const totalFiles =
      stagedFiles.awb.length +
      stagedFiles.customerOrder.length +
      stagedFiles.freeIssue.length +
      stagedFiles.inventory.length +
      stagedFiles.mrn.length;

    if (totalFiles === 0) {
      notify('error', 'Please select at least one report file or a DARAZ INPUT folder first.');
      return;
    }

    setIsBusy(true);
    setBusyText('Reading and consolidating Excel files...');
    // Allow React state update to paint DOM before running heavy XLSX operations
    await new Promise((resolve) => setTimeout(resolve, 80));

    try {
      const [awb, customerOrder, freeIssue, inventory, mrn] = await Promise.all([
        consolidateCategoryFiles(stagedFiles.awb, false),
        consolidateCategoryFiles(stagedFiles.customerOrder, false),
        consolidateCategoryFiles(stagedFiles.freeIssue, false),
        consolidateCategoryFiles(stagedFiles.inventory, true),
        consolidateCategoryFiles(stagedFiles.mrn, false),
      ]);

      setWorkbook((prev) => ({
        ...prev,
        awb: awb.length > 0 ? awb : prev.awb,
        customerOrder: customerOrder.length > 0 ? customerOrder : prev.customerOrder,
        freeIssue: freeIssue.length > 0 ? freeIssue : prev.freeIssue,
        inventory: inventory.length > 0 ? inventory : prev.inventory,
        mrn: mrn.length > 0 ? mrn : prev.mrn,
      }));

      setLoadedFilesReady(true);
      setShowLoadModal(false);
      notify(
        'success',
        `Successfully consolidated reports! ${Math.max(0, customerOrder.length - 1)} customer orders ready.`
      );
    } catch (err: any) {
      notify('error', `Import failed: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handlePickCreate = () => {
    if (workbook.customerOrder.length <= 1) {
      notify('error', 'Customer Order sheet is empty! Please load Excel reports first.');
      return;
    }
    if (workbook.inventory.length <= 1) {
      notify('error', 'Inventory sheet is empty! Please load Inventory reports first.');
      return;
    }
    if (workbook.pkInputs.length === 0 || workbook.pkInputs.every((r) => r.pkNo.trim() === '')) {
      notify(
        'error',
        'Active Picklist Queue is empty! Please add at least one Picklist code (e.g. PK1637-CP) or click "Auto-Detect from Orders".'
      );
      return;
    }

    setIsBusy(true);
    setBusyText('Running CreatePick macro logic: allocating orders, inventory & free issues...');
    setTimeout(() => {
      try {
        const next = executeCreatePick(workbook);
        setWorkbook(next);
        notify(
          'success',
          `Picks generated! Total QTY: ${next.grandTotalQty}, Total Orders: ${next.grandTotalOrders}`
        );
      } catch (err: any) {
        notify('error', `Pick generation failed: ${err?.message || err}`);
      } finally {
        setIsBusy(false);
        setBusyText('');
      }
    }, 150);
  };

  const handleTrackingUpdate = (mode: 'CP' | 'DZ') => {
    if (workbook.outboundDetail.length === 0) {
      notify('error', 'Please run "Generate Picks" first before syncing tracking.');
      return;
    }
    if (workbook.awb.length <= 1) {
      notify('error', 'AWB report sheet is empty! Load AWB reports first.');
      return;
    }
    setIsBusy(true);
    setBusyText(`Updating Tracking for ${mode === 'CP' ? 'Citypak (SL)' : 'Daraz (DZ)'}...`);
    setTimeout(() => {
      try {
        const res = executeUpdateTracking(workbook, mode);
        setWorkbook(res.nextState);
        notify('success', `Tracking sync completed for ${mode}! OutBound Detail and Summary updated.`);
      } catch (err: any) {
        notify('error', `Tracking update failed: ${err?.message || err}`);
      } finally {
        setIsBusy(false);
        setBusyText('');
      }
    }, 150);
  };

  const handleExportPickSheets = async () => {
    if (workbook.outboundDetail.length === 0 || workbook.buttonSummaryGroups.length === 0) {
      notify('error', 'Please run "Generate Picks" first before exporting pick sheets.');
      return;
    }
    setIsBusy(true);
    setBusyText('Generating and downloading Amante Pick & QR Print Excel workbooks...');
    try {
      await executeExportPickSheets(workbook);
      notify('success', 'Excel pick sheets & QR workbooks successfully exported!');
    } catch (err: any) {
      notify('error', `Export failed: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleMrpProcessAndExport = async () => {
    if (workbook.summary.length === 0) {
      notify('error', 'Please run "Generate Picks" first so Summary sheet is populated.');
      return;
    }
    if (workbook.mrp.length <= 1) {
      notify(
        'error',
        'Master MRP Database is empty! Please upload the MRP Sheet via Master MRP DB modal.'
      );
      return;
    }
    setIsBusy(true);
    setBusyText('Allocating GTINs against Master MRP Database & exporting MRP Excel...');
    try {
      await executeProcessAndExportMRP(workbook);
      notify('success', 'MRP Process completed and allocated MRP workbooks exported!');
    } catch (err: any) {
      notify('error', `MRP export failed: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  // COMPLETE RESET OF WORKSPACE & QUEUE
  const handleClearAllData = () => {
    if (!window.confirm('Are you sure you want to reset all loaded reports, picklist queue, and results?')) {
      return;
    }
    setWorkbook((prev) => ({
      ...prev,
      awb: [],
      customerOrder: [],
      freeIssue: [],
      inventory: [],
      mrn: [],
      outboundMaster: [],
      outboundDetail: [],
      summary: [],
      qrPrint: [],
      pkInputs: [], // <--- Completely clears the queue on reset!
      buttonSummaryGroups: [],
      freeIssueStatusTable: [],
      grandTotalQty: '',
      grandTotalOrders: '',
    }));
    setStagedFiles({
      awb: [],
      customerOrder: [],
      freeIssue: [],
      inventory: [],
      mrn: [],
    });
    setFileInputResetKey((prev) => prev + 1);
    setLoadedFilesReady(false);
    notify('info', 'Workspace, loaded files, and Picklist Queue reset to clean empty state.');
  };

  // CLEAR ONLY THE PICKLIST QUEUE
  const handleClearPicklistQueue = () => {
    if (workbook.pkInputs.length === 0) return;
    if (window.confirm('Clear all picklist codes from the queue?')) {
      setWorkbook((prev) => ({
        ...prev,
        pkInputs: [],
        grandTotalQty: '',
        grandTotalOrders: '',
      }));
      notify('info', 'Picklist Queue cleared.');
    }
  };

  // DELETE A SINGLE PICKLIST ROW
  const handleDeletePickRow = (id: string) => {
    setWorkbook((prev) => ({
      ...prev,
      pkInputs: prev.pkInputs.filter((r) => r.id !== id),
    }));
  };

  // AUTO-DETECT PICKLISTS FROM LOADED CUSTOMER ORDERS
  const handleAutoDetectFromOrders = () => {
    if (workbook.customerOrder.length <= 1) {
      notify('error', 'Customer Order sheet is empty! Load reports first to auto-detect.');
      return;
    }
    const detected = new Set<string>();
    for (let r = 1; r < workbook.customerOrder.length; r++) {
      const code = String(workbook.customerOrder[r][0] ?? '').trim();
      if (code !== '' && code.toLowerCase() !== 'total') {
        detected.add(code);
      }
    }
    if (detected.size === 0) {
      notify('error', 'No picklist codes found in Column A of Customer Order sheet.');
      return;
    }

    const newRows = Array.from(detected).map((code, idx) => ({
      id: `pk-detect-${Date.now()}-${idx}`,
      pkNo: code,
      qty: '' as const,
      orders: '' as const,
    }));

    setWorkbook((prev) => ({
      ...prev,
      pkInputs: newRows,
    }));
    notify('success', `Auto-detected ${newRows.length} unique picklist code(s) from Customer Orders!`);
  };

  // APPLY PASTED PICKLIST CODES
  const handleApplyPastedCodes = (mode: 'append' | 'replace') => {
    const lines = pasteText
      .split(/[\r\n,;\t]+/)
      .map((s) => s.trim().toUpperCase())
      .filter((s) => s.length > 0 && s !== 'TOTAL');

    if (lines.length === 0) {
      notify('error', 'No valid picklist codes found. Please paste codes like PK1637-CP.');
      return;
    }

    const newRows = lines.map((code, idx) => ({
      id: `pk-paste-${Date.now()}-${idx}`,
      pkNo: code,
      qty: '' as const,
      orders: '' as const,
    }));

    setWorkbook((prev) => ({
      ...prev,
      pkInputs: mode === 'replace' ? newRows : [...prev.pkInputs, ...newRows],
      grandTotalQty: mode === 'replace' ? '' : prev.grandTotalQty,
      grandTotalOrders: mode === 'replace' ? '' : prev.grandTotalOrders,
    }));

    setPasteText('');
    setShowPasteModal(false);
    notify('success', `${mode === 'replace' ? 'Set' : 'Added'} ${newRows.length} picklist(s) in queue!`);
  };

  const handleCopyEmailTable = async (type: 'summary' | 'free') => {
    try {
      if (type === 'summary') {
        if (workbook.buttonSummaryGroups.length === 0) {
          notify('error', 'Summary is empty. Generate picks first.');
          return;
        }
        await copySummaryTableForEmail(workbook.buttonSummaryGroups);
        setCopiedType('summary');
        notify('success', 'Order Load Summary copied! Paste directly into Outlook/Gmail.');
      } else {
        if (workbook.freeIssueStatusTable.length === 0) {
          notify('error', 'Free Issue table is empty. Generate picks first.');
          return;
        }
        await copyFreeIssueTableForEmail(workbook.freeIssueStatusTable);
        setCopiedType('free');
        notify('success', 'Free Issue table copied! Paste directly into Outlook/Gmail.');
      }
      setTimeout(() => setCopiedType(null), 3000);
    } catch (err: any) {
      notify('error', `Clipboard copy failed: ${err?.message || err}`);
    }
  };

  const handleCopyPicklistEmail = async () => {
    try {
      if (workbook.pkInputs.length === 0) {
        notify('error', 'Picklist queue is empty.');
        return;
      }
      await copyPicklistTableForEmail(
        workbook.pkInputs,
        workbook.grandTotalQty,
        workbook.grandTotalOrders
      );
      setCopiedType('picklist');
      notify('success', 'Active Picklist Queue copied with Total Row for Email!');
      setTimeout(() => setCopiedType(null), 3000);
    } catch (err: any) {
      notify('error', `Clipboard copy failed: ${err?.message || err}`);
    }
  };

  const handleCopyAllTablesEmail = async () => {
    try {
      const res = await copyCombinedEmailTables({
        pkInputs: workbook.pkInputs,
        grandTotalQty: workbook.grandTotalQty,
        grandTotalOrders: workbook.grandTotalOrders,
        buttonSummaryGroups: workbook.buttonSummaryGroups,
        freeIssueStatusTable: workbook.freeIssueStatusTable,
      });
      setCopiedType('all_tables');
      if (res.copiedFreeIssues) {
        notify(
          'success',
          'All 3 tables copied to clipboard! (1. Free Issue, 2. Active Picklist Queue, 3. Order Load Summary). Paste directly into Outlook/Gmail.'
        );
      } else {
        notify(
          'success',
          'Tables copied to clipboard! (1. Active Picklist Queue, 2. Order Load Summary). Paste directly into Outlook/Gmail.'
        );
      }
      setTimeout(() => setCopiedType(null), 3000);
    } catch (err: any) {
      notify('error', `Clipboard copy failed: ${err?.message || err}`);
    }
  };

  const handleUploadMrpFromFile = async (file: File) => {
    setIsBusy(true);
    setBusyText(`Parsing MRP Master Excel (${(file.size / (1024 * 1024)).toFixed(1)} MB)...`);
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array', cellDates: true, raw: true });
      const targetSheetName =
        wb.SheetNames.find((s) => s.trim().toUpperCase() === 'MRP') || wb.SheetNames[0];
      const sheet = wb.Sheets[targetSheetName];
      const matrix: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true });

      if (matrix.length <= 1) {
        throw new Error('Parsed MRP sheet contains no data rows.');
      }

      setWorkbook((prev) => ({ ...prev, mrp: matrix }));
      setMrpSource('local');
      notify(
        'success',
        `Parsed ${matrix.length.toLocaleString()} MRP rows locally! Click "Sync to Supabase" to store in cloud.`
      );
    } catch (err: any) {
      notify('error', `Failed to parse MRP Excel: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleSyncMrpToSupabase = async () => {
    if (workbook.mrp.length <= 1) {
      notify('error', 'No MRP data loaded to sync. Upload an MRP sheet first.');
      return;
    }
    const creds = getSupabaseCredentials();
    if (!creds || !creds.url || !creds.key) {
      notify('error', 'Supabase credentials not configured! Open Admin Settings to configure.');
      return;
    }

    setIsBusy(true);
    setBusyText('Chunking and uploading MRP Master rows to Supabase PostgreSQL...');
    try {
      const result = await syncMrpToSupabase(workbook.mrp, (msg) => {
        setMrpUploadProgress(msg);
      });
      if (result.syncedToCloud) {
        setMrpSource('supabase');
        setMrpLastSynced(new Date().toISOString());
        notify('success', result.message);
        setShowMrpModal(false);
      } else {
        notify('info', result.message);
      }
    } catch (err: any) {
      notify('error', `Cloud sync failed: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
      setMrpUploadProgress('');
    }
  };

  const handleUploadSkuFromFile = async (file: File) => {
    setIsBusy(true);
    setBusyText(`Parsing SKU Master Excel (${(file.size / (1024 * 1024)).toFixed(1)} MB)...`);
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array', cellDates: true, raw: true });
      const targetSheetName =
        wb.SheetNames.find((s) => s.trim().toUpperCase().includes('SKU')) || wb.SheetNames[0];
      const sheet = wb.Sheets[targetSheetName];
      const matrix: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true });

      if (matrix.length <= 1) {
        throw new Error('Parsed SKU sheet contains no data rows.');
      }

      const stringMatrix: string[][] = matrix.map((row) =>
        (row || []).map((cell) => (cell !== null && cell !== undefined ? String(cell) : ''))
      );

      setSkuMasterRows(stringMatrix);
      await saveSkuToLocalDb(stringMatrix);
      setSkuSource('local');
      setSkuLastSynced(new Date().toISOString());
      notify(
        'success',
        `Parsed ${(stringMatrix.length - 1).toLocaleString()} SKU Master rows! Saved in Local DB.`
      );

      // Auto-sync to Supabase Cloud if credentials configured
      const creds = getSupabaseCredentials();
      if (creds && creds.url && creds.key) {
        setBusyText('Syncing SKU Master to Supabase Cloud DB...');
        const res = await syncSkuToSupabase(stringMatrix, (msg) => setBusyText(msg));
        if (res.syncedToCloud) {
          setSkuSource('supabase');
          notify('success', res.message);
        }
      }
    } catch (err: any) {
      notify('error', `Failed to parse SKU Master Excel: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleSyncSkuToSupabase = async () => {
    if (skuMasterRows.length <= 1) {
      notify('error', 'No SKU Master data loaded to sync. Upload an SKU sheet first.');
      return;
    }
    const creds = getSupabaseCredentials();
    if (!creds || !creds.url || !creds.key) {
      notify('error', 'Supabase credentials not configured! Open Admin Settings to configure.');
      return;
    }

    setIsBusy(true);
    setBusyText('Chunking and uploading SKU Master rows to Supabase PostgreSQL...');
    try {
      const res = await syncSkuToSupabase(skuMasterRows, (msg) => setBusyText(msg));
      if (res.syncedToCloud) {
        setSkuSource('supabase');
        setSkuLastSynced(new Date().toISOString());
        notify('success', res.message);
      } else {
        notify('error', res.message);
      }
    } catch (err: any) {
      notify('error', `SKU Sync error: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleSaveSupabaseConfig = () => {
    if (!sbUrl.trim() || !sbKey.trim()) {
      notify('error', 'Please enter both Supabase Project URL and anon public key.');
      return;
    }
    saveSupabaseCredentials(sbUrl.trim(), sbKey.trim());
    notify('success', 'Supabase connection parameters saved!');
  };

  const handleCreateNewAccount = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newUserEmail.trim() || !newUserPassword.trim() || !newUserName.trim()) {
      notify('error', 'All fields (Full Name, Work Email, Password) are required.');
      return;
    }

    setIsBusy(true);
    setBusyText('Saving User directly to Supabase DB...');

    const cleanEmail = newUserEmail.trim().toLowerCase();
    const cleanName = newUserName.trim();
    const cleanPass = newUserPassword.trim();
    const customerAccess = newUserCustomer === 'ALL' ? ['ALL'] : [newUserCustomer];

    try {
      const created = await addUserToDatabase({
        email: cleanEmail,
        name: cleanName,
        password: cleanPass,
        role: newUserRole,
        customerAccess,
      });

      // Fetch fresh users directly from Supabase DB!
      const freshUsers = await fetchUsersFromDatabase();
      setAccounts(freshUsers);

      setNewUserEmail('');
      setNewUserPassword('');
      setNewUserName('');
      notify('success', `User account "${created.name}" saved directly to Supabase DB!`);
    } catch (err: any) {
      console.error('Supabase DB error saving user:', err);
      // DO NOT fallback or mock save to local state!
      notify('error', `Failed to save in Supabase DB: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleDeleteAccount = async (id: string) => {
    if (accounts.length <= 1) {
      notify('error', 'Cannot delete the only remaining user account.');
      return;
    }
    const target = accounts.find((a) => a.id === id);
    if (!window.confirm(`Delete user account "${target?.name || id}" directly from Supabase Database?`)) return;

    setIsBusy(true);
    setBusyText('Deleting user directly from Supabase DB...');
    try {
      await deleteUserFromDatabase(id);
      const freshUsers = await fetchUsersFromDatabase();
      setAccounts(freshUsers);
      notify('info', `User account deleted directly from Supabase DB.`);
    } catch (err: any) {
      console.error('DB delete error:', err);
      notify('error', `Failed to delete from Supabase DB: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleAddCustomer = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newCustCode.trim() || !newCustName.trim()) {
      notify('error', 'Customer Code and Name are required.');
      return;
    }

    setIsBusy(true);
    setBusyText('Saving Customer to Supabase Cloud Database...');
    try {
      const created = await addCustomerToDatabase({
        code: newCustCode,
        name: newCustName,
        description: newCustDesc,
      });

      setCustomerRecords((prev) => [...prev.filter((c) => c.code !== created.code), created]);
      setCustomers((prev) => (prev.includes(created.code) ? prev : [...prev, created.code]));
      setNewCustCode('');
      setNewCustName('');
      setNewCustDesc('');
      notify('success', `Customer "${created.code}" registered and saved in Supabase DB!`);
    } catch (err: any) {
      notify('error', `Failed to add customer: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleDeleteCustomer = async (id: string, code: string) => {
    if (code === 'AMANTE' || code === 'EFL OTHER') {
      notify('error', `Cannot delete built-in primary customer ${code}.`);
      return;
    }
    if (!window.confirm(`Delete customer "${code}" from Supabase Database?`)) return;

    setIsBusy(true);
    setBusyText('Deleting customer from Supabase Database...');
    try {
      await deleteCustomerFromDatabase(id);
      setCustomerRecords((prev) => prev.filter((c) => c.id !== id));
      setCustomers((prev) => prev.filter((c) => c !== code));
      if (selectedCustomer === code) {
        setSelectedCustomer('AMANTE');
      }
      notify('info', `Customer "${code}" deleted from Supabase DB.`);
    } catch (err: any) {
      notify('error', `Failed to delete customer: ${err?.message || err}`);
    } finally {
      setIsBusy(false);
      setBusyText('');
    }
  };

  const handleSelectCustomer = (nextCustomer: string) => {
    setSelectedCustomer(nextCustomer);
    if (nextCustomer === 'AMANTE') {
      setSelectedMacroId(amanteModules[0]?.id || 'daraz-pick');
    } else if (nextCustomer === 'EFL OTHER') {
      setSelectedMacroId(eflOtherModules[0]?.id || 'rider-auth-letters');
    }
  };

  // Active automation modules for the currently selected customer
  const activeModules =
    selectedCustomer === 'AMANTE'
      ? amanteModules
      : selectedCustomer === 'EFL OTHER'
      ? eflOtherModules
      : [];
  const okCount = workbook.summary.filter((r) => r.status === 'OK').length;
  const issuCount = workbook.summary.filter((r) => r.status === 'ISSU').length;

  // ============================================================================
  // LOGIN SCREEN
  // ============================================================================
  if (!currentUser) {
    return (
      <div
        className={`min-h-screen flex flex-col justify-between relative overflow-hidden transition-colors ${
          isDark ? 'bg-[#060B16] text-slate-100' : 'bg-slate-50 text-slate-900'
        }`}
      >
        {/* Subtle Ambient Background Gradients */}
        <div className="pointer-events-none fixed inset-0">
          <div
            className={`absolute -top-32 -left-32 w-[500px] h-[500px] rounded-full blur-[140px] ${
              isDark ? 'bg-blue-600/15' : 'bg-blue-200/40'
            }`}
          />
          <div
            className={`absolute top-1/3 right-0 w-[500px] h-[500px] rounded-full blur-[140px] ${
              isDark ? 'bg-purple-600/15' : 'bg-purple-200/30'
            }`}
          />
          <div
            className={`absolute bottom-0 left-1/3 w-[400px] h-[400px] rounded-full blur-[120px] ${
              isDark ? 'bg-orange-500/10' : 'bg-orange-200/30'
            }`}
          />
        </div>

        {/* Top Floating Bar with Theme Toggle */}
        <div className="w-full max-w-7xl mx-auto px-6 pt-6 flex items-center justify-between relative z-20">
          <EflBrandBadge size="md" isDark={isDark} />
          <button
            onClick={() => setTheme((prev) => (prev === 'dark' ? 'light' : 'dark'))}
            className={`flex items-center gap-2 px-3.5 py-2 rounded-xl border-2 text-xs font-black transition cursor-pointer shadow-xs active:scale-95 ${
              isDark
                ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-amber-300'
                : 'bg-white hover:bg-amber-50 border-amber-300 text-amber-900 shadow-sm'
            }`}
          >
            {isDark ? <Sun className="w-4 h-4 text-amber-400" /> : <Moon className="w-4 h-4 text-indigo-600" />}
            <span>{isDark ? 'Light Theme' : 'Dark Theme'}</span>
          </button>
        </div>

        {/* Login Center Card */}
        <div className="flex-1 flex items-center justify-center p-6 relative z-10">
          <div
            className={`w-full max-w-md rounded-3xl shadow-2xl overflow-hidden border-2 transition-all ${
              isDark
                ? 'bg-slate-900/90 backdrop-blur-2xl border-slate-800'
                : 'bg-white/95 backdrop-blur-xl border-slate-200/90 shadow-slate-200/60'
            }`}
          >
            <div className="h-2 w-full bg-gradient-to-r from-orange-500 via-amber-500 to-indigo-600" />
            <div className="p-8">
              <div
                className={`flex items-center justify-between pb-6 mb-6 border-b ${
                  isDark ? 'border-slate-800' : 'border-slate-200'
                }`}
              >
                <EflBrandBadge size="lg" isDark={isDark} />
              </div>

              <div className="mb-6">
                <h1
                  className={`text-xl font-black tracking-tight ${
                    isDark ? 'text-white' : 'text-slate-900'
                  }`}
                >
                  Enterprise EFL 3PL Automation
                </h1>
                <p className={`text-xs mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                  Sign in to access EFL 3PL LOGISTIC PARK CLOUD AUTOMATION
                </p>
              </div>

              {sessionNotice && (
                <div className="mb-4 p-3.5 rounded-xl bg-amber-500/10 border-2 border-amber-500/30 text-amber-600 dark:text-amber-400 text-xs font-semibold flex items-center gap-2">
                  <Clock className="w-4 h-4 shrink-0 text-amber-500" />
                  <span>{sessionNotice}</span>
                </div>
              )}

              {loginError && (
                <div className="mb-4 p-3.5 rounded-xl bg-red-500/10 border-2 border-red-500/30 text-red-600 dark:text-red-400 text-xs font-semibold flex items-center gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 text-red-500" />
                  <span>{loginError}</span>
                </div>
              )}

              <form onSubmit={handleLogin} className="space-y-4">
                <div>
                  <label
                    className={`block text-xs font-bold mb-1.5 uppercase tracking-wider ${
                      isDark ? 'text-slate-300' : 'text-slate-700'
                    }`}
                  >
                    Work Email
                  </label>
                  <input
                    type="email"
                    required
                    value={loginEmail}
                    onChange={(e) => setLoginEmail(e.target.value)}
                    className={`w-full px-4 py-2.5 rounded-xl text-sm border-2 font-medium focus:outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20 transition ${
                      isDark
                        ? 'bg-slate-950 border-slate-800 text-white'
                        : 'bg-slate-50 border-slate-300 text-slate-900 focus:bg-white'
                    }`}
                  />
                </div>
                <div>
                  <label
                    className={`block text-xs font-bold mb-1.5 uppercase tracking-wider ${
                      isDark ? 'text-slate-300' : 'text-slate-700'
                    }`}
                  >
                    Password
                  </label>
                  <input
                    type="password"
                    required
                    value={loginPassword}
                    onChange={(e) => setLoginPassword(e.target.value)}
                    className={`w-full px-4 py-2.5 rounded-xl text-sm border-2 font-medium focus:outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20 transition ${
                      isDark
                        ? 'bg-slate-950 border-slate-800 text-white'
                        : 'bg-slate-50 border-slate-300 text-slate-900 focus:bg-white'
                    }`}
                  />
                </div>
                <button
                  type="submit"
                  className="w-full py-3.5 px-4 rounded-xl bg-gradient-to-r from-orange-500 via-amber-500 to-orange-600 hover:from-orange-600 hover:to-amber-500 active:scale-95 text-slate-950 font-black text-sm shadow-lg shadow-orange-500/30 transition cursor-pointer border border-orange-400/30"
                >
                  Launch Automation Portal
                </button>
              </form>
            </div>
          </div>
        </div>

        {/* Footer */}
        <footer
          className={`py-4 px-6 border-t relative z-10 transition-colors ${
            isDark ? 'bg-[#091020] border-slate-800 text-slate-400' : 'bg-white border-slate-200 text-slate-600 shadow-xs'
          }`}
        >
          <div className="max-w-7xl mx-auto flex flex-col sm:flex-row items-center justify-between gap-3 text-xs">
            <div className="flex items-center gap-2">
              <EflBrandBadge size="sm" isDark={isDark} />
              <span>EFL 3PL LOGISTIC PARK CLOUD AUTOMATION</span>
            </div>
            <div className="flex items-center gap-1.5 font-medium text-[11px] opacity-90">
              <span>Made with</span>
              <Heart className="w-3 h-3 text-pink-500 fill-pink-500/20 stroke-[2]" />
              <span className={`font-bold ${isDark ? 'text-white' : 'text-slate-900'}`}>
                Hash Software Solutions
              </span>
              <span>© 2026 All rights reserved</span>
            </div>
          </div>
        </footer>
      </div>
    );
  }

  // ============================================================================
  // MAIN WORKSPACE INTERFACE
  // ============================================================================
  return (
    <div
      className={`min-h-screen flex flex-col lg:flex-row transition-colors ${
        isDark ? 'bg-[#060B16] text-slate-100' : 'bg-slate-50 text-slate-900'
      }`}
    >
      {/* =================================================================
          LEFT SIDEBAR: CUSTOMER & MODULE SWITCHER
          Supports Expanded (w-72) and Minimized Chrome Dock (w-20)!
          ================================================================= */}
      <aside
        className={`shrink-0 border-r-2 flex flex-col justify-between transition-all duration-300 ease-in-out ${
          isSidebarOpen ? 'w-full lg:w-72' : 'hidden lg:flex lg:w-20'
        } ${
          isDark
            ? 'bg-[#0D1527] border-slate-800 text-slate-200'
            : 'bg-white border-slate-200/90 text-slate-800 shadow-sm'
        }`}
      >
        {isSidebarOpen ? (
          /* =========================================================
             EXPANDED SIDEBAR (Full width with descriptions & badges)
             ========================================================= */
          <div className="flex flex-col h-full justify-between">
            <div>
              {/* Brand Header */}
              <div
                className={`p-4 border-b-2 flex items-center justify-between ${
                  isDark ? 'border-slate-800 bg-[#080E1D]' : 'border-slate-200 bg-slate-50/80'
                }`}
              >
                <EflBrandBadge size="md" isDark={isDark} />
                <div className="flex items-center gap-2">
                  <div className="flex items-center gap-1.5">
                    <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse" />
                    <span className="text-[10px] font-mono uppercase tracking-widest text-emerald-600 dark:text-emerald-400 font-extrabold hidden sm:inline">
                      ONLINE
                    </span>
                  </div>
                  <button
                    onClick={toggleSidebar}
                    className={`p-1.5 rounded-xl border-2 transition cursor-pointer active:scale-95 ${
                      isDark
                        ? 'border-slate-700 bg-slate-800/80 hover:bg-slate-700 text-slate-300'
                        : 'border-slate-200 bg-slate-100 hover:bg-slate-200 text-slate-700 shadow-xs'
                    }`}
                    title="Minimize Sidebar (Chrome Style)"
                  >
                    <PanelLeftClose className="w-4 h-4" />
                  </button>
                </div>
              </div>

              {/* Customer Switcher */}
              <div className="p-4 space-y-4">
                <div>
                  <label
                    className={`block text-[10px] font-black uppercase tracking-wider mb-1.5 ${
                      isDark ? 'text-slate-400' : 'text-slate-500'
                    }`}
                  >
                    Logistics Customer Client
                  </label>
                  <div className="relative">
                    <select
                      value={selectedCustomer}
                      onChange={(e) => handleSelectCustomer(e.target.value)}
                      className={`w-full pl-3 pr-8 py-2.5 rounded-xl border-2 text-xs font-black focus:outline-none focus:border-orange-500 cursor-pointer ${
                        isDark
                          ? 'bg-slate-900 border-slate-700 text-white'
                          : 'bg-slate-50 border-slate-300 text-slate-900 focus:bg-white'
                      }`}
                    >
                      {customers.map((c) => (
                        <option key={c} value={c}>
                          {c === 'EFL OTHER' ? 'EFL OTHER (LOGISTICS PARK)' : `${c} WAREHOUSE LOGISTICS`}
                        </option>
                      ))}
                    </select>
                    <Building2 className="w-4 h-4 text-orange-500 absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  </div>
                </div>

                {/* Macro Modules List */}
                <div className="space-y-2">
                  <div
                    className={`text-[10px] font-black uppercase tracking-wider px-1 pt-1 ${
                      isDark ? 'text-slate-400' : 'text-slate-500'
                    }`}
                  >
                    Active Macro Modules ({activeModules.length})
                  </div>

                  {activeModules.length > 0 ? (
                    activeModules.map((mod) => {
                      const isSelected = selectedMacroId === mod.id;
                      const visual = getModuleVisual(mod.id);
                      const Icon = visual.icon;
                      return (
                        <button
                          key={mod.id}
                          onClick={() => setSelectedMacroId(mod.id)}
                          className={`w-full text-left p-3 rounded-2xl border-2 transition-all cursor-pointer group active:scale-[0.99] ${
                            isSelected
                              ? isDark
                                ? 'bg-orange-500/15 border-orange-500/80 text-white shadow-sm ring-1 ring-orange-500/30'
                                : 'bg-orange-50/80 border-orange-400 text-slate-900 shadow-sm'
                              : isDark
                              ? 'bg-slate-900/40 hover:bg-slate-800/80 border-transparent hover:border-slate-700 text-slate-400 hover:text-slate-200'
                              : 'bg-transparent hover:bg-slate-100 border-transparent hover:border-slate-200 text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          <div className="flex items-center justify-between mb-1.5">
                            <div className="flex items-center gap-2.5">
                              <div
                                className={`w-8 h-8 rounded-xl flex items-center justify-center shrink-0 shadow-sm transition-transform group-hover:scale-105 ${
                                  visual.badgeBg
                                }`}
                              >
                                <Icon className="w-4 h-4" />
                              </div>
                              <span
                                className={`text-xs font-black ${
                                  isSelected
                                    ? isDark
                                      ? 'text-white'
                                      : 'text-orange-950'
                                    : isDark
                                    ? 'text-slate-300'
                                    : 'text-slate-800'
                                }`}
                              >
                                {mod.name.split('(')[0]}
                              </span>
                            </div>
                            <span
                              className={`text-[9px] font-mono px-2 py-0.5 rounded-full font-black uppercase tracking-wider ${
                                mod.status === 'active'
                                  ? 'bg-emerald-500 text-white shadow-xs'
                                  : isDark
                                  ? 'bg-slate-800 text-slate-400'
                                  : 'bg-slate-200 text-slate-600'
                              }`}
                            >
                              {mod.status === 'active' ? 'ACTIVE' : 'NEXT'}
                            </span>
                          </div>
                          <div
                            className={`text-[11px] leading-snug line-clamp-1 font-medium pl-10.5 ${
                              isSelected
                                ? isDark
                                  ? 'text-orange-200/80'
                                  : 'text-orange-900/80'
                                : isDark
                                ? 'text-slate-500'
                                : 'text-slate-500'
                            }`}
                          >
                            {mod.description}
                          </div>
                        </button>
                      );
                    })
                  ) : (
                    <div
                      className={`p-4 rounded-2xl border-2 border-dashed text-center space-y-2.5 ${
                        isDark ? 'border-slate-800 bg-slate-900/30' : 'border-slate-200 bg-slate-50'
                      }`}
                    >
                      <p className={`text-xs font-bold ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
                        No Modules for {selectedCustomer}
                      </p>
                      <p className="text-[11px] text-slate-500 font-medium leading-relaxed">
                        Automation modules are currently configured for <strong>AMANTE</strong> and{' '}
                        <strong>EFL OTHER</strong>.
                      </p>
                      <div className="flex flex-col gap-1.5">
                        <button
                          onClick={() => {
                            setSelectedCustomer('AMANTE');
                            setSelectedMacroId('daraz-pick');
                          }}
                          className="w-full px-3 py-2 rounded-xl bg-orange-500 hover:bg-orange-600 text-white text-[11px] font-black cursor-pointer shadow-sm active:scale-95 transition"
                        >
                          Switch to AMANTE
                        </button>
                        <button
                          onClick={() => {
                            setSelectedCustomer('EFL OTHER');
                            setSelectedMacroId('rider-auth-letters');
                          }}
                          className="w-full px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-white text-[11px] font-black cursor-pointer shadow-sm active:scale-95 transition"
                        >
                          Switch to EFL OTHER
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>
        ) : (
          /* =========================================================
             MINIMIZED SIDEBAR (Chrome/Edge Style Icon Dock - matching Image 2!)
             ========================================================= */
          <div className="flex flex-col h-full justify-between items-center py-3.5 px-2">
            <div className="flex flex-col items-center gap-3 w-full">
              {/* Expand Toggle Button at Top */}
              <button
                onClick={toggleSidebar}
                className={`w-11 h-11 rounded-2xl border-2 flex items-center justify-center transition-all cursor-pointer active:scale-95 shadow-sm ${
                  isDark
                    ? 'border-slate-700 bg-slate-800/90 hover:bg-slate-700 text-orange-400'
                    : 'border-slate-200 bg-slate-100 hover:bg-slate-200 text-slate-800'
                }`}
                title="Expand Sidebar"
              >
                <PanelLeftOpen className="w-5 h-5" />
              </button>

              <div className="w-8 h-[1px] bg-slate-700/50 dark:bg-slate-800" />

              {/* Customer Initials Badge */}
              <div
                className="w-10 h-7 rounded-lg bg-orange-500/20 border border-orange-500/40 text-orange-400 font-black text-[10px] flex items-center justify-center shadow-xs"
                title={`Active Customer: ${selectedCustomer}`}
              >
                {selectedCustomer === 'EFL OTHER' ? 'EFL' : selectedCustomer.slice(0, 2)}
              </div>

              {/* Centered Unique Module Icon Dock */}
              <div className="flex flex-col items-center gap-2.5 w-full pt-1">
                {activeModules.map((mod) => {
                  const isSelected = selectedMacroId === mod.id;
                  const visual = getModuleVisual(mod.id);
                  const Icon = visual.icon;

                  return (
                    <div key={mod.id} className="relative group flex items-center justify-center w-full">
                      <button
                        onClick={() => setSelectedMacroId(mod.id)}
                        className={`w-12 h-12 rounded-2xl flex items-center justify-center transition-all cursor-pointer active:scale-90 relative ${
                          isSelected
                            ? `${visual.badgeBg} ${visual.activeRing} scale-105 shadow-md`
                            : isDark
                            ? 'bg-slate-900/60 hover:bg-slate-800 border-2 border-slate-800/80 hover:border-slate-700 text-slate-400 hover:text-white'
                            : 'bg-slate-100 hover:bg-slate-200 border-2 border-slate-200 text-slate-600 hover:text-slate-900'
                        }`}
                        title={mod.name}
                      >
                        <Icon className={`w-5 h-5 ${isSelected ? 'text-white' : ''}`} />
                        {/* Selected Indicator Pill on left border (matching Chrome tab) */}
                        {isSelected && (
                          <span className="absolute -left-2 top-1/2 -translate-y-1/2 w-1.5 h-6 bg-orange-500 rounded-r-full shadow-md shadow-orange-500/50" />
                        )}
                      </button>

                      {/* Tooltip on Hover */}
                      <div className="absolute left-full ml-3 top-1/2 -translate-y-1/2 hidden group-hover:flex flex-col z-50 px-3 py-2 rounded-xl bg-slate-900/95 backdrop-blur-md text-white text-xs font-bold shadow-2xl border border-slate-700 whitespace-nowrap pointer-events-none">
                        <div className="flex items-center gap-1.5">
                          <span className="w-2 h-2 rounded-full bg-orange-500" />
                          <span className="font-black text-white">{mod.name.split('(')[0]}</span>
                        </div>
                        <span className="text-[10px] text-slate-400 font-medium mt-0.5">
                          {visual.category}
                        </span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Bottom Controls in Minimized Dock */}
            <div className="flex flex-col items-center gap-2 pt-3 border-t border-slate-800/60 w-full">
              <button
                onClick={() => setTheme((prev) => (prev === 'dark' ? 'light' : 'dark'))}
                className={`w-10 h-10 rounded-xl flex items-center justify-center transition cursor-pointer active:scale-95 ${
                  isDark ? 'bg-slate-800/80 text-amber-300 hover:bg-slate-700' : 'bg-slate-100 text-indigo-700 hover:bg-slate-200'
                }`}
                title={`Switch to ${isDark ? 'Light' : 'Dark'} Theme`}
              >
                {isDark ? <Sun className="w-4 h-4 text-amber-300" /> : <Moon className="w-4 h-4 text-indigo-700" />}
              </button>
            </div>
          </div>
        )}
      </aside>

      {/* =================================================================
          RIGHT MAIN WORKSPACE
          ================================================================= */}
      <div className="flex-1 flex flex-col min-w-0">
        {/* Top Header Bar */}
        <header
          className={`h-16 px-6 border-b-2 flex items-center justify-between gap-4 sticky top-0 z-30 transition-colors ${
            isDark
              ? 'bg-[#0A1122]/95 backdrop-blur-md border-slate-800 text-white'
              : 'bg-white/95 backdrop-blur-md border-slate-200 text-slate-900 shadow-xs'
          }`}
        >
          <div className="flex items-center gap-3">
            {/* Sidebar Toggle Button */}
            <button
              onClick={toggleSidebar}
              className={`p-2 rounded-xl border-2 transition-all cursor-pointer shadow-xs active:scale-95 flex items-center justify-center ${
                isSidebarOpen
                  ? isDark
                    ? 'border-slate-700 bg-slate-800/80 hover:bg-slate-700 text-slate-300'
                    : 'border-slate-200 bg-slate-100 hover:bg-slate-200 text-slate-700 shadow-xs'
                  : isDark
                  ? 'border-orange-500/50 bg-orange-600/20 hover:bg-orange-600/30 text-orange-400 shadow-xs'
                  : 'border-orange-300 bg-orange-50 hover:bg-orange-100 text-orange-700 shadow-xs'
              }`}
              title={isSidebarOpen ? 'Collapse Sidebar' : 'Expand Sidebar'}
            >
              {isSidebarOpen ? (
                <PanelLeftClose className="w-4 h-4" />
              ) : (
                <PanelLeftOpen className="w-4 h-4" />
              )}
            </button>

            {!isSidebarOpen && (
              <div className="hidden sm:block">
                <EflBrandBadge size="sm" isDark={isDark} />
              </div>
            )}

            <div className="flex items-center gap-2">
              <select
                value={selectedCustomer}
                onChange={(e) => handleSelectCustomer(e.target.value)}
                aria-label="Switch Customer Client"
                className={`text-xs font-black uppercase tracking-wider px-2.5 py-1 rounded-lg border cursor-pointer focus:outline-none focus:ring-2 focus:ring-orange-500/30 transition ${
                  isDark
                    ? 'bg-orange-500/20 text-orange-300 border-orange-500/30 hover:bg-orange-500/30'
                    : 'bg-orange-100 text-orange-800 border-orange-300 hover:bg-orange-200/80'
                }`}
              >
                {customers.map((c) => (
                  <option
                    key={c}
                    value={c}
                    className={isDark ? 'bg-slate-900 text-white' : 'bg-white text-slate-900'}
                  >
                    {c}
                  </option>
                ))}
              </select>
              <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
              <h1 className="text-sm sm:text-base font-black tracking-tight">
                {activeModules.find((m) => m.id === selectedMacroId)?.name}
              </h1>
            </div>
          </div>

          <div className="flex items-center gap-2.5">
            {/* Theme Toggle (Light / Dark) */}
            <button
              onClick={() => setTheme((prev) => (prev === 'dark' ? 'light' : 'dark'))}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-xl border-2 text-xs font-black transition cursor-pointer shadow-xs active:scale-95 ${
                isDark
                  ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-amber-300'
                  : 'bg-amber-100/90 hover:bg-amber-200 border-amber-300 text-amber-900 shadow-sm'
              }`}
              title="Toggle Light/Dark Theme"
            >
              {isDark ? (
                <>
                  <Sun className="w-3.5 h-3.5 text-amber-300" />
                  <span>Light</span>
                </>
              ) : (
                <>
                  <Moon className="w-3.5 h-3.5 text-indigo-700" />
                  <span>Dark</span>
                </>
              )}
            </button>

            {/* Admin & Supabase */}
            {currentUser.role === 'admin' && (
              <button
                onClick={() => setShowAdminModal(true)}
                className={`flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl border-2 text-xs font-extrabold transition cursor-pointer shadow-xs active:scale-95 ${
                  isDark
                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-200'
                    : 'bg-white hover:bg-slate-100 border-slate-300 hover:border-slate-400 text-slate-800'
                }`}
              >
                <Settings className="w-3.5 h-3.5 text-orange-500" />
                <span className="hidden md:inline">Admin & Supabase</span>
              </button>
            )}

            <div
              className={`flex items-center gap-2.5 pl-3 border-l-2 ${
                isDark ? 'border-slate-800' : 'border-slate-200'
              }`}
            >
              <div className="text-right hidden sm:block">
                <div className={`text-xs font-black leading-none ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  {currentUser.name}
                </div>
                <div className="text-[10px] font-mono uppercase text-orange-600 font-extrabold mt-0.5">
                  {currentUser.role}
                </div>
              </div>
              <button
                onClick={() => handleLogout('user')}
                className={`p-2 rounded-xl border-2 transition cursor-pointer shadow-xs active:scale-95 ${
                  isDark
                    ? 'bg-slate-900 hover:bg-red-500/20 border-slate-800 hover:border-red-500/40 text-slate-400 hover:text-red-300'
                    : 'bg-white hover:bg-red-50 border-slate-200 hover:border-red-300 text-slate-600 hover:text-red-600'
                }`}
                title="Logout"
              >
                <LogOut className="w-4 h-4" />
              </button>
            </div>
          </div>
        </header>

        {/* Toast Alert */}
        {toast && (
          <div className="fixed top-20 right-6 z-50 max-w-md animate-in fade-in slide-in-from-top-2">
            <div
              className={`flex items-start gap-2.5 px-4 py-3 rounded-2xl shadow-2xl border-2 text-xs font-bold ${
                toast.type === 'success'
                  ? 'bg-emerald-950/95 border-emerald-500 text-emerald-200'
                  : toast.type === 'error'
                  ? 'bg-rose-950/95 border-rose-500 text-rose-200'
                  : 'bg-indigo-950/95 border-indigo-500 text-indigo-200'
              }`}
            >
              {toast.type === 'success' ? (
                <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0 mt-0.5" />
              ) : (
                <AlertCircle className="w-4 h-4 text-orange-400 shrink-0 mt-0.5" />
              )}
              <span className="flex-1 leading-relaxed">{toast.text}</span>
              <button onClick={() => setToast(null)} className="text-slate-400 hover:text-white">
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>
        )}

        {/* Busy Overlay */}
        {isBusy && (
          <div className="fixed inset-0 z-[100] bg-slate-950/80 backdrop-blur-sm flex items-center justify-center p-4">
            <div
              className={`border-2 rounded-3xl px-8 py-6 shadow-2xl flex items-center gap-4 ${
                isDark ? 'bg-slate-900 border-slate-700' : 'bg-white border-slate-300'
              }`}
            >
              <RefreshCw className="w-6 h-6 text-orange-500 animate-spin" />
              <span
                className={`text-sm font-extrabold ${isDark ? 'text-white' : 'text-slate-900'}`}
              >
                {busyText || 'Working...'}
              </span>
            </div>
          </div>
        )}

        {/* Workspace Container */}
        <main className="flex-1 p-6 space-y-5 max-w-[1850px] w-full mx-auto">
          {activeModules.length === 0 ? (
            <div
              className={`border-2 rounded-3xl p-12 text-center flex flex-col items-center justify-center ${
                isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
              }`}
            >
              <Building2 className="w-14 h-14 text-orange-500 mb-3" />
              <h2 className={`text-lg font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                {selectedCustomer} Warehouse Logistics
              </h2>
              <p
                className={`text-xs max-w-md mt-2 font-medium leading-relaxed ${
                  isDark ? 'text-slate-400' : 'text-slate-500'
                }`}
              >
                No automation modules are currently assigned to <strong>{selectedCustomer}</strong>.
                Switch to <strong>AMANTE</strong> or <strong>EFL OTHER</strong> to access active automations.
              </p>
              <div className="mt-5 flex flex-wrap items-center justify-center gap-3">
                <button
                  onClick={() => {
                    setSelectedCustomer('AMANTE');
                    setSelectedMacroId('daraz-pick');
                  }}
                  className="px-6 py-2.5 rounded-xl bg-orange-500 hover:bg-orange-600 text-xs font-black text-white cursor-pointer shadow-lg active:scale-95"
                >
                  Switch to AMANTE Automations
                </button>
                <button
                  onClick={() => {
                    setSelectedCustomer('EFL OTHER');
                    setSelectedMacroId('rider-auth-letters');
                  }}
                  className="px-6 py-2.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-black text-white cursor-pointer shadow-lg active:scale-95 border border-slate-700"
                >
                  Switch to EFL OTHER
                </button>
              </div>
            </div>
          ) : selectedCustomer === 'EFL OTHER' && selectedMacroId === 'rider-auth-letters' ? (
            <EflRiderAuthView
              isDark={isDark}
              selectedCustomer={selectedCustomer}
              notify={notify}
            />
          ) : selectedMacroId === 'amante-bulk' || selectedMacroId === 'mrn-bulk-pick' ? (
            <BulkMacroView
              key={selectedMacroId}
              isDark={isDark}
              mode={selectedMacroId === 'mrn-bulk-pick' ? 'mrn' : 'bulk'}
              masterMrpRows={workbook.mrp || []}
              mrpUpdatedAt={mrpLastSynced}
              mrpSource={mrpSource}
              onRefreshMrp={async () => {
                setIsBusy(true);
                setBusyText('Refreshing Master MRP from Supabase / Local Cache...');
                try {
                  const res = await fetchMrpFromDatabase(MRP_HEADERS);
                  setWorkbook((prev) => ({ ...prev, mrp: res.rows }));
                  setMrpSource(res.source);
                  setMrpLastSynced(res.updatedAt);
                  notify(
                    'success',
                    `Master MRP refreshed from ${res.source.toUpperCase()} (${(
                      res.rows.length - 1
                    ).toLocaleString()} rows).`
                  );
                } catch (err: any) {
                  notify('error', `Failed to reload MRP: ${err?.message || err}`);
                } finally {
                  setIsBusy(false);
                }
              }}
              onUploadMrp={handleUploadMrpFromFile}
              masterSkuRows={skuMasterRows || []}
              skuUpdatedAt={skuLastSynced}
              skuSource={skuSource}
              onRefreshSku={async () => {
                setIsBusy(true);
                setBusyText('Refreshing Master SKU DB from Supabase / Local Cache...');
                try {
                  const res = await fetchSkuFromDatabase(SKU_HEADERS);
                  setSkuMasterRows(res.rows);
                  setSkuSource(res.source);
                  setSkuLastSynced(res.updatedAt);
                  notify(
                    'success',
                    `Master SKU DB refreshed from ${res.source.toUpperCase()} (${(
                      res.rows.length - 1
                    ).toLocaleString()} rows).`
                  );
                } catch (err: any) {
                  notify('error', `Failed to reload SKU DB: ${err?.message || err}`);
                } finally {
                  setIsBusy(false);
                }
              }}
              onUploadSku={handleUploadSkuFromFile}
            />
          ) : selectedMacroId === 'ecom-inventory-check' ? (
            <EcomInventoryCheckView
              isDark={isDark}
              selectedCustomer={selectedCustomer}
              masterSkuRows={skuMasterRows || []}
              notify={notify}
            />
          ) : selectedMacroId === 'citypak-creator' ? (
            <CityPakCreatorView
              isDark={isDark}
              selectedCustomer={selectedCustomer}
              activeReportData={workbook.customerOrder || []}
              notify={notify}
            />
          ) : selectedMacroId === 'outbound-pl-generator' ? (
            <OutboundPlGeneratorView
              isDark={isDark}
              selectedCustomer={selectedCustomer}
              notify={notify}
            />
          ) : selectedMacroId === 'barcode-pick' ? (
            <BarcodePickView
              isDark={isDark}
              selectedCustomer={selectedCustomer}
              notify={notify}
            />
          ) : selectedMacroId === 'ecom-gdn' ? (
            <EcomGdnView
              isDark={isDark}
              selectedCustomer={selectedCustomer}
              notify={notify}
            />
          ) : selectedMacroId === 'amante-asn' ? (
            <AmanteAsnView
              isDark={isDark}
              selectedCustomer={selectedCustomer}
              notify={notify}
              masterSkuRows={skuMasterRows || []}
              skuUpdatedAt={skuLastSynced}
              skuSource={skuSource}
              onRefreshSku={async () => {
                setIsBusy(true);
                setBusyText('Refreshing Master SKU DB from Supabase / Local Cache...');
                try {
                  const res = await fetchSkuFromDatabase(SKU_HEADERS);
                  setSkuMasterRows(res.rows);
                  setSkuSource(res.source);
                  setSkuLastSynced(res.updatedAt);
                  notify(
                    'success',
                    `Master SKU DB refreshed from ${res.source.toUpperCase()} (${(
                      res.rows.length - 1
                    ).toLocaleString()} rows).`
                  );
                } catch (err: any) {
                  notify('error', `Failed to reload Master SKU: ${err?.message || err}`);
                } finally {
                  setIsBusy(false);
                }
              }}
              onUploadSku={handleUploadSkuFromFile}
            />
          ) : selectedMacroId === 'ranjanas-gdn-reconciliation' ? (
            <RanjanasGdnReconciliationView isDark={isDark} />
          ) : selectedMacroId !== 'daraz-pick' ? (
            <div
              className={`border-2 rounded-3xl p-12 text-center flex flex-col items-center justify-center ${
                isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
              }`}
            >
              <FileSpreadsheet className="w-12 h-12 text-orange-500 mb-3" />
              <h2 className={`text-lg font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                {activeModules.find((m) => m.id === selectedMacroId)?.name}
              </h2>
              <p
                className={`text-xs max-w-md mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}
              >
                Ready for your next Amante VBA macro code. Send the macro code in chat and we will plug it into this module!
              </p>
              <button
                onClick={() => setSelectedMacroId('daraz-pick')}
                className="mt-5 px-5 py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 text-xs font-black text-white cursor-pointer shadow-md active:scale-95"
              >
                Back to Daraz Pick Generator
              </button>
            </div>
          ) : (
            <>
              {/* ===============================================================
                  ROW 1: 4 KPI METRIC CARDS
                  =============================================================== */}
              <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
                <div
                  className={`border-2 rounded-2xl p-5 flex items-center justify-between transition-all ${
                    isDark
                      ? 'bg-slate-900/80 border-slate-800'
                      : 'bg-white border-slate-200/90 shadow-sm hover:shadow-md hover:border-slate-300'
                  }`}
                >
                  <div>
                    <span
                      className={`text-[11px] font-black uppercase tracking-wider ${
                        isDark ? 'text-slate-400' : 'text-slate-500'
                      }`}
                    >
                      Input Reports Status
                    </span>
                    <div
                      className={`text-2xl font-black mt-1 font-mono tracking-tight ${
                        isDark ? 'text-white' : 'text-slate-900'
                      }`}
                    >
                      {Math.max(0, workbook.customerOrder.length - 1).toLocaleString()}{' '}
                      <span
                        className={`text-xs font-normal ${
                          isDark ? 'text-slate-400' : 'text-slate-500'
                        }`}
                      >
                        Order Lines
                      </span>
                    </div>
                    <div
                      className={`text-[11px] mt-1.5 font-medium ${isDark ? 'text-slate-400' : 'text-slate-600'}`}
                    >
                      Inventory:{' '}
                      <strong className="text-emerald-600 font-mono font-bold">
                        {Math.max(0, workbook.inventory.length - 1).toLocaleString()}
                      </strong>{' '}
                      • AWB:{' '}
                      <strong className="text-orange-600 font-mono font-bold">
                        {Math.max(0, workbook.awb.length - 1).toLocaleString()}
                      </strong>
                    </div>
                  </div>
                  <div
                    className={`w-12 h-12 rounded-2xl flex items-center justify-center shrink-0 ${
                      isDark
                        ? 'bg-blue-500/15 border border-blue-500/30 text-blue-400'
                        : 'bg-blue-50 border-2 border-blue-200 text-blue-600 shadow-xs'
                    }`}
                  >
                    <FolderOpen className="w-6 h-6" />
                  </div>
                </div>

                <div
                  className={`border-2 rounded-2xl p-5 flex items-center justify-between transition-all ${
                    isDark
                      ? 'bg-slate-900/80 border-slate-800'
                      : 'bg-white border-slate-200/90 shadow-sm hover:shadow-md hover:border-slate-300'
                  }`}
                >
                  <div>
                    <span
                      className={`text-[11px] font-black uppercase tracking-wider ${
                        isDark ? 'text-slate-400' : 'text-slate-500'
                      }`}
                    >
                      Total Picked Units & Orders
                    </span>
                    <div
                      className={`text-2xl font-black mt-1 font-mono tracking-tight ${
                        isDark ? 'text-white' : 'text-slate-900'
                      }`}
                    >
                      {workbook.grandTotalQty === '' ? 0 : workbook.grandTotalQty}{' '}
                      <span
                        className={`text-xs font-normal ${
                          isDark ? 'text-slate-400' : 'text-slate-500'
                        }`}
                      >
                        Units
                      </span>
                    </div>
                    <div
                      className={`text-[11px] mt-1.5 font-medium ${isDark ? 'text-slate-400' : 'text-slate-600'}`}
                    >
                      Across{' '}
                      <strong className="text-orange-600 font-mono font-bold">
                        {workbook.grandTotalOrders === '' ? 0 : workbook.grandTotalOrders}
                      </strong>{' '}
                      Unique Orders
                    </div>
                  </div>
                  <div
                    className={`w-12 h-12 rounded-2xl flex items-center justify-center shrink-0 ${
                      isDark
                        ? 'bg-orange-500/15 border border-orange-500/30 text-orange-400'
                        : 'bg-orange-50 border-2 border-orange-200 text-orange-600 shadow-xs'
                    }`}
                  >
                    <PackageCheck className="w-6 h-6" />
                  </div>
                </div>

                <div
                  className={`border-2 rounded-2xl p-5 flex items-center justify-between transition-all ${
                    isDark
                      ? 'bg-slate-900/80 border-slate-800'
                      : 'bg-white border-slate-200/90 shadow-sm hover:shadow-md hover:border-slate-300'
                  }`}
                >
                  <div>
                    <span
                      className={`text-[11px] font-black uppercase tracking-wider ${
                        isDark ? 'text-slate-400' : 'text-slate-500'
                      }`}
                    >
                      Stock Allocation Health
                    </span>
                    <div className="flex items-baseline gap-3 mt-1">
                      <span className="text-2xl font-black text-emerald-600 font-mono">
                        {okCount} OK
                      </span>
                      <span className="text-sm font-bold text-rose-600 font-mono">
                        {issuCount} ISSUE
                      </span>
                    </div>
                    <div
                      className={`text-[11px] mt-1.5 font-medium ${isDark ? 'text-slate-400' : 'text-slate-600'}`}
                    >
                      Free Issues Matched:{' '}
                      <strong className="text-sky-600 font-mono font-bold">
                        {workbook.freeIssueStatusTable.length}
                      </strong>
                    </div>
                  </div>
                  <div
                    className={`w-12 h-12 rounded-2xl flex items-center justify-center shrink-0 ${
                      isDark
                        ? 'bg-emerald-500/15 border border-emerald-500/30 text-emerald-400'
                        : 'bg-emerald-50 border-2 border-emerald-200 text-emerald-600 shadow-xs'
                    }`}
                  >
                    <ClipboardList className="w-6 h-6" />
                  </div>
                </div>

                <div
                  onClick={() => setShowMrpModal(true)}
                  className={`border-2 rounded-2xl p-5 flex items-center justify-between cursor-pointer transition-all ${
                    isDark
                      ? 'bg-slate-900/80 hover:bg-slate-900 border-slate-800 hover:border-purple-500/40'
                      : 'bg-white hover:bg-slate-50 border-slate-200/90 hover:border-purple-300 shadow-sm hover:shadow-md'
                  }`}
                >
                  <div>
                    <span className="text-[11px] font-black uppercase tracking-wider text-purple-700 dark:text-purple-300 flex items-center gap-1.5">
                      Master MRP Database ({mrpSource.toUpperCase()})
                    </span>
                    <div
                      className={`text-2xl font-black mt-1 font-mono tracking-tight ${
                        isDark ? 'text-white' : 'text-slate-900'
                      }`}
                    >
                      {Math.max(0, workbook.mrp.length - 1).toLocaleString()}{' '}
                      <span
                        className={`text-xs font-normal ${
                          isDark ? 'text-slate-400' : 'text-slate-500'
                        }`}
                      >
                        Rows
                      </span>
                    </div>
                    <div
                      className={`text-[11px] mt-1.5 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}
                    >
                      Click to update or sync with Supabase
                    </div>
                  </div>
                  <div
                    className={`w-12 h-12 rounded-2xl flex items-center justify-center shrink-0 ${
                      isDark
                        ? 'bg-purple-500/15 border border-purple-500/30 text-purple-400'
                        : 'bg-purple-50 border-2 border-purple-200 text-purple-600 shadow-xs'
                    }`}
                  >
                    <Database className="w-6 h-6" />
                  </div>
                </div>
              </div>

              {/* ===============================================================
                  ROW 2: MODERN PIPELINE ACTION BAR (5 Steps)
                  =============================================================== */}
              <div
                className={`border-2 rounded-2xl p-3.5 shadow-md flex flex-wrap items-center justify-between gap-3 transition-colors ${
                  isDark ? 'bg-slate-900/95 border-slate-800' : 'bg-white border-slate-200/90'
                }`}
              >
                <div className="flex flex-wrap items-center gap-2.5">
                  {/* Step 1: Load Reports */}
                  <button
                    onClick={() => setShowLoadModal(true)}
                    className={`flex items-center gap-2 px-4 py-2.5 rounded-xl border-2 text-xs font-black transition cursor-pointer shadow-xs active:scale-95 ${
                      isDark
                        ? 'bg-slate-800/90 hover:bg-slate-800 border-orange-500/40 hover:border-orange-400 text-white'
                        : 'bg-white hover:bg-orange-50/70 border-orange-400 hover:border-orange-500 text-slate-900 shadow-sm'
                    }`}
                  >
                    <span
                      className={`w-5 h-5 rounded-full font-mono text-[11px] flex items-center justify-center font-black ${
                        isDark ? 'bg-orange-500 text-slate-950' : 'bg-orange-500 text-white'
                      }`}
                    >
                      1
                    </span>
                    <FolderOpen className="w-4 h-4 text-orange-500" />
                    <span>Load Reports</span>
                    {loadedFilesReady && (
                      <span className="w-2.5 h-2.5 rounded-full bg-emerald-500 shadow-xs animate-pulse" />
                    )}
                  </button>

                  {/* Step 2: Generate Picks */}
                  <button
                    onClick={handlePickCreate}
                    disabled={isBusy}
                    className={`flex items-center gap-2 px-5 py-2.5 rounded-xl bg-gradient-to-r from-orange-500 via-amber-500 to-orange-600 hover:from-orange-600 hover:to-amber-500 text-slate-950 text-xs font-black shadow-lg shadow-orange-500/30 hover:shadow-orange-500/50 active:scale-95 transition border border-orange-400/40 ${
                      isBusy ? 'opacity-60 cursor-not-allowed pointer-events-none' : 'cursor-pointer'
                    }`}
                  >
                    <span className="w-5 h-5 rounded-full bg-slate-950/20 text-slate-950 font-mono text-[11px] flex items-center justify-center font-black">
                      2
                    </span>
                    {isBusy ? (
                      <RefreshCw className="w-4 h-4 animate-spin text-slate-950" />
                    ) : (
                      <Play className="w-4 h-4 fill-slate-950" />
                    )}
                    <span>{isBusy ? 'Processing...' : 'Generate Picks'}</span>
                  </button>

                  <div
                    className={`h-7 w-0.5 mx-1 hidden sm:block ${
                      isDark ? 'bg-slate-800' : 'bg-slate-200'
                    }`}
                  />

                  {/* Step 3: Tracking Sync (CP & DZ) */}
                  <div
                    className={`inline-flex items-center rounded-xl p-1 border-2 ${
                      isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-100 border-slate-200'
                    }`}
                  >
                    <span
                      className={`text-[11px] font-black px-2 flex items-center gap-1.5 ${
                        isDark ? 'text-slate-400' : 'text-slate-600'
                      }`}
                    >
                      <Truck className="w-3.5 h-3.5 text-sky-500" /> Tracking:
                    </span>
                    <button
                      onClick={() => handleTrackingUpdate('CP')}
                      disabled={isBusy}
                      className={`px-3 py-1.5 rounded-lg border-2 text-xs font-black transition mr-1.5 shadow-xs active:scale-95 ${
                        isBusy
                          ? 'opacity-60 cursor-not-allowed pointer-events-none'
                          : 'cursor-pointer'
                      } ${
                        isDark
                          ? 'bg-sky-500/20 hover:bg-sky-500/30 text-sky-300 border-sky-500/40'
                          : 'bg-sky-500 hover:bg-sky-600 text-white border-sky-600 shadow-sm'
                      }`}
                    >
                      Sync CP (SL)
                    </button>
                    <button
                      onClick={() => handleTrackingUpdate('DZ')}
                      disabled={isBusy}
                      className={`px-3 py-1.5 rounded-lg border-2 text-xs font-black transition shadow-xs active:scale-95 ${
                        isBusy
                          ? 'opacity-60 cursor-not-allowed pointer-events-none'
                          : 'cursor-pointer'
                      } ${
                        isDark
                          ? 'bg-indigo-500/20 hover:bg-indigo-500/30 text-indigo-300 border-indigo-500/40'
                          : 'bg-indigo-600 hover:bg-indigo-700 text-white border-indigo-700 shadow-sm'
                      }`}
                    >
                      Sync DZ (Daraz)
                    </button>
                  </div>

                  <div
                    className={`h-7 w-0.5 mx-1 hidden sm:block ${
                      isDark ? 'bg-slate-800' : 'bg-slate-200'
                    }`}
                  />

                  {/* Step 4: Export Pick & QR */}
                  <button
                    onClick={handleExportPickSheets}
                    disabled={isBusy}
                    className={`flex items-center gap-2 px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 active:scale-95 text-white text-xs font-black shadow-md shadow-emerald-600/30 transition border border-emerald-500/40 ${
                      isBusy ? 'opacity-60 cursor-not-allowed pointer-events-none' : 'cursor-pointer'
                    }`}
                  >
                    {isBusy ? <RefreshCw className="w-4 h-4 animate-spin text-white" /> : <Download className="w-4 h-4" />}
                    <span>Export Pick & QR</span>
                  </button>

                  {/* Step 5: Allocate & Export MRP */}
                  <button
                    onClick={handleMrpProcessAndExport}
                    disabled={isBusy}
                    className={`flex items-center gap-2 px-4 py-2.5 rounded-xl bg-gradient-to-r from-purple-600 via-indigo-600 to-blue-600 hover:from-purple-500 hover:to-indigo-500 active:scale-95 text-white text-xs font-black shadow-md shadow-indigo-600/30 transition border border-indigo-400/30 ${
                      isBusy ? 'opacity-60 cursor-not-allowed pointer-events-none' : 'cursor-pointer'
                    }`}
                  >
                    {isBusy ? <RefreshCw className="w-4 h-4 animate-spin text-white" /> : <Database className="w-4 h-4" />}
                    <span>Allocate & Export MRP</span>
                  </button>

                  {/* Step 6: Outlook Email Draft (.eml) */}
                  <button
                    onClick={() => {
                      if (workbook.buttonSummaryGroups.length === 0 && workbook.outboundDetail.length === 0) {
                        notify('error', 'Please run "Generate Picks" first before creating email draft.');
                        return;
                      }
                      setShowEcomEmailModal(true);
                    }}
                    disabled={isBusy}
                    className={`flex items-center gap-2 px-4 py-2.5 rounded-xl bg-gradient-to-r from-sky-600 to-blue-600 hover:from-sky-500 hover:to-blue-500 active:scale-95 text-white text-xs font-black shadow-md shadow-sky-600/30 transition border border-sky-400/30 cursor-pointer ${
                      isBusy ? 'opacity-60 cursor-not-allowed pointer-events-none' : ''
                    }`}
                    title="Generate RFC-822 Outlook Draft Email (.eml) with Excel files attached & summary table"
                  >
                    <Mail className="w-4 h-4" />
                    <span>Outlook Email (.eml)</span>
                  </button>
                </div>

                {/* Reset Button (Clears all data and queue) */}
                <button
                  onClick={handleClearAllData}
                  disabled={isBusy}
                  className={`flex items-center gap-1.5 px-3.5 py-2.5 rounded-xl border-2 text-xs font-black transition shadow-xs active:scale-95 ${
                    isBusy ? 'opacity-60 cursor-not-allowed pointer-events-none' : 'cursor-pointer'
                  } ${
                    isDark
                      ? 'bg-rose-500/10 hover:bg-rose-500/20 border-rose-500/30 text-rose-400'
                      : 'bg-rose-50 hover:bg-rose-100 border-rose-200 hover:border-rose-300 text-rose-700 shadow-sm'
                  }`}
                  title="Wipe all loaded data, picklist queue and results"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Reset All</span>
                </button>
              </div>

              {/* ===============================================================
                  ROW 3: SHEET TABS SELECTOR PILLS
                  =============================================================== */}
              <div className="flex items-center gap-2 overflow-x-auto pb-1.5">
                {(
                  [
                    { id: 'BUTTON', label: 'Automation Dashboard', count: null },
                    { id: 'Summary', label: 'Summary Sheet', count: workbook.summary.length },
                    { id: 'QR Print', label: 'QR Print', count: workbook.qrPrint.length },
                    {
                      id: 'OutBound MASTER',
                      label: 'OutBound MASTER',
                      count: workbook.outboundMaster.length,
                    },
                    {
                      id: 'OutBound Detail',
                      label: 'OutBound Detail',
                      count: workbook.outboundDetail.length,
                    },
                    {
                      id: 'Customer Order',
                      label: 'Customer Order',
                      count: Math.max(0, workbook.customerOrder.length - 1),
                    },
                    {
                      id: 'Inventory',
                      label: 'HJ Inventory',
                      count: Math.max(0, workbook.inventory.length - 1),
                    },
                    {
                      id: 'Free Issue',
                      label: 'Free Issue',
                      count: Math.max(0, workbook.freeIssue.length - 1),
                    },
                    { id: 'AWB', label: 'AWB Report', count: Math.max(0, workbook.awb.length - 1) },
                    { id: 'MRN', label: 'MRN Report', count: Math.max(0, workbook.mrn.length - 1) },
                    {
                      id: 'MRP',
                      label: 'Master MRP (DB)',
                      count: Math.max(0, workbook.mrp.length - 1),
                    },
                  ] as { id: SheetTabName; label: string; count: number | null }[]
                ).map((tab) => {
                  const active = activeSheet === tab.id;
                  return (
                    <button
                      key={tab.id}
                      onClick={() => {
                        setActiveSheet(tab.id);
                        setSheetSearch('');
                      }}
                      className={`px-4 py-2 rounded-xl text-xs font-black whitespace-nowrap flex items-center gap-2 transition cursor-pointer border-2 shadow-xs active:scale-95 ${
                        active
                          ? isDark
                            ? 'bg-indigo-600 text-white border-indigo-400 shadow-md'
                            : 'bg-slate-900 text-white border-slate-900 shadow-md'
                          : isDark
                          ? 'bg-slate-900/80 hover:bg-slate-800 text-slate-400 hover:text-slate-200 border-slate-800'
                          : 'bg-white hover:bg-slate-100 text-slate-800 hover:text-slate-950 border-slate-200 hover:border-slate-300 shadow-sm'
                      }`}
                    >
                      <span>{tab.label}</span>
                      {tab.count !== null && tab.count > 0 && (
                        <span
                          className={`text-[10px] font-mono px-2 py-0.5 rounded-full font-black ${
                            active
                              ? 'bg-white/20 text-white'
                              : isDark
                              ? 'bg-slate-800 text-slate-300'
                              : 'bg-slate-100 text-slate-800 border border-slate-200'
                          }`}
                        >
                          {tab.count.toLocaleString()}
                        </span>
                      )}
                    </button>
                  );
                })}
              </div>

              {/* ===============================================================
                  ROW 4: DASHBOARD WORKSPACE (Active Picklist Queue + Summary)
                  =============================================================== */}
              {activeSheet === 'BUTTON' ? (
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
                  {/* LEFT 5 COLS: Active Picklist Queue Card */}
                  <div
                    className={`lg:col-span-5 border-2 rounded-2xl overflow-hidden shadow-md transition-colors ${
                      isDark
                        ? 'bg-slate-900/90 border-slate-800'
                        : 'bg-white border-slate-200/90 shadow-sm'
                    }`}
                  >
                    <div
                      className={`px-5 py-3.5 border-b-2 flex flex-wrap items-center justify-between gap-2 ${
                        isDark ? 'bg-slate-950/70 border-slate-800' : 'bg-slate-50 border-slate-200'
                      }`}
                    >
                      <div>
                        <h3
                          className={`text-xs font-black uppercase tracking-wider flex items-center gap-2 ${
                            isDark ? 'text-white' : 'text-slate-900'
                          }`}
                        >
                          <span>Active Picklist Queue</span>
                          {workbook.pkInputs.length > 0 && (
                            <span className="px-2 py-0.5 rounded-full text-[10px] font-mono bg-orange-500/20 text-orange-600 dark:text-orange-400 font-black border border-orange-500/30">
                              {workbook.pkInputs.length}
                            </span>
                          )}
                        </h3>
                        <p
                          className={`text-[11px] font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}
                        >
                          Add only the specific pick codes to run today
                        </p>
                      </div>

                      <div className="flex items-center gap-1.5 flex-wrap">
                        {/* Copy for Email */}
                        <button
                          onClick={handleCopyPicklistEmail}
                          disabled={workbook.pkInputs.length === 0}
                          className="flex items-center gap-1 px-3 py-1.5 rounded-xl bg-gradient-to-r from-orange-500 to-amber-500 hover:from-orange-600 hover:to-amber-600 disabled:opacity-40 active:scale-95 text-white text-xs font-black transition cursor-pointer shadow-sm"
                          title="Copy table with borders & total for Email"
                        >
                          {copiedType === 'picklist' ? (
                            <>
                              <Check className="w-3.5 h-3.5" /> Copied!
                            </>
                          ) : (
                            <>
                              <Copy className="w-3.5 h-3.5" /> Copy
                            </>
                          )}
                        </button>

                        {/* Copy All Tables for Email */}
                        <button
                          onClick={handleCopyAllTablesEmail}
                          disabled={workbook.pkInputs.length === 0 && workbook.buttonSummaryGroups.length === 0}
                          className="flex items-center gap-1 px-3 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 disabled:opacity-40 active:scale-95 text-white text-xs font-black transition cursor-pointer shadow-sm"
                          title="Copy Free Issues (if present) + Active Picklist Queue + Order Load Summary together for Email"
                        >
                          {copiedType === 'all_tables' ? (
                            <>
                              <Check className="w-3.5 h-3.5" /> All Copied!
                            </>
                          ) : (
                            <>
                              <Copy className="w-3.5 h-3.5" /> Copy All Tables
                            </>
                          )}
                        </button>

                        {/* Paste Multiple */}
                        <button
                          onClick={() => setShowPasteModal(true)}
                          className={`flex items-center gap-1 px-2.5 py-1.5 rounded-xl border-2 text-xs font-black transition cursor-pointer shadow-xs active:scale-95 ${
                            isDark
                              ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-200'
                              : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-800'
                          }`}
                          title="Paste multiple pick codes from Excel or email"
                        >
                          <ClipboardList className="w-3.5 h-3.5 text-orange-500" />
                          <span className="hidden sm:inline">Paste</span>
                        </button>

                        {/* Add Single Row */}
                        <button
                          onClick={() =>
                            setWorkbook((prev) => ({
                              ...prev,
                              pkInputs: [
                                ...prev.pkInputs,
                                { id: `pk-${Date.now()}`, pkNo: '', qty: '', orders: '' },
                              ],
                            }))
                          }
                          className={`flex items-center gap-1 px-2.5 py-1.5 rounded-xl border-2 text-xs font-black transition cursor-pointer shadow-xs active:scale-95 ${
                            isDark
                              ? 'bg-indigo-500/15 hover:bg-indigo-500/25 border-indigo-500/30 text-indigo-300'
                              : 'bg-indigo-50 hover:bg-indigo-100 border-indigo-200 text-indigo-700'
                          }`}
                          title="Add an empty picklist row"
                        >
                          <Plus className="w-3.5 h-3.5" /> Add
                        </button>

                        {/* Clear Queue Button */}
                        {workbook.pkInputs.length > 0 && (
                          <button
                            onClick={handleClearPicklistQueue}
                            className="p-1.5 rounded-xl border-2 border-rose-500/30 text-rose-500 hover:bg-rose-500/10 transition cursor-pointer active:scale-95"
                            title="Clear all picklists from queue"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                    </div>

                    <div className="p-4 space-y-2.5 max-h-[460px] overflow-y-auto">
                      {workbook.pkInputs.length === 0 ? (
                        <div
                          className={`py-12 px-4 text-center border-2 border-dashed rounded-2xl ${
                            isDark ? 'border-slate-800 bg-slate-950/40' : 'border-slate-200 bg-slate-50/60'
                          }`}
                        >
                          <PackageCheck className="w-8 h-8 text-orange-500/80 mx-auto mb-2" />
                          <div className={`text-xs font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                            Picklist Queue is Empty
                          </div>
                          <p
                            className={`text-[11px] font-medium mt-1 max-w-xs mx-auto ${
                              isDark ? 'text-slate-400' : 'text-slate-500'
                            }`}
                          >
                            Add only the pick numbers you want to process today, or paste a list from Excel.
                          </p>
                          <div className="flex items-center justify-center gap-2 mt-4 flex-wrap">
                            <button
                              onClick={() =>
                                setWorkbook((prev) => ({
                                  ...prev,
                                  pkInputs: [
                                    ...prev.pkInputs,
                                    { id: `pk-${Date.now()}`, pkNo: '', qty: '', orders: '' },
                                  ],
                                }))
                              }
                              className="px-3.5 py-1.5 rounded-xl bg-orange-500 hover:bg-orange-600 active:scale-95 text-white text-xs font-black shadow-sm flex items-center gap-1.5 cursor-pointer"
                            >
                              <Plus className="w-3.5 h-3.5" /> Add Picklist
                            </button>
                            <button
                              onClick={() => setShowPasteModal(true)}
                              className={`px-3.5 py-1.5 rounded-xl border-2 text-xs font-black active:scale-95 flex items-center gap-1.5 cursor-pointer shadow-xs ${
                                isDark
                                  ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-200'
                                  : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-800'
                              }`}
                            >
                              <ClipboardList className="w-3.5 h-3.5 text-orange-500" /> Paste List
                            </button>
                            {workbook.customerOrder.length > 1 && (
                              <button
                                onClick={handleAutoDetectFromOrders}
                                className="px-3 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 active:scale-95 text-white text-xs font-black shadow-sm flex items-center gap-1.5 cursor-pointer"
                              >
                                <ListFilter className="w-3.5 h-3.5" /> Auto-Detect from Orders
                              </button>
                            )}
                          </div>
                        </div>
                      ) : (
                        <>
                          <div
                            className={`grid grid-cols-12 gap-2 px-2 text-[10px] font-black uppercase tracking-wider ${
                              isDark ? 'text-slate-400' : 'text-slate-500'
                            }`}
                          >
                            <div className="col-span-6">PK Number</div>
                            <div className="col-span-2 text-right">Pick Qty</div>
                            <div className="col-span-2 text-right">Orders</div>
                            <div className="col-span-2 text-right">Action</div>
                          </div>

                          {workbook.pkInputs.map((row, idx) => (
                            <div
                              key={row.id}
                              className={`grid grid-cols-12 gap-2 items-center border-2 rounded-xl px-3 py-2 transition-all ${
                                isDark
                                  ? 'bg-slate-950/80 border-slate-800 focus-within:border-orange-500/70'
                                  : 'bg-slate-50 border-slate-200 hover:border-slate-300 focus-within:border-orange-500 focus-within:bg-white focus-within:ring-2 focus-within:ring-orange-500/20'
                              }`}
                            >
                              <div className="col-span-6 flex items-center gap-2">
                                <span
                                  className={`text-[10px] font-mono font-bold w-4 shrink-0 ${
                                    isDark ? 'text-slate-500' : 'text-slate-400'
                                  }`}
                                >
                                  {idx + 1}.
                                </span>
                                <input
                                  type="text"
                                  value={row.pkNo}
                                  onChange={(e) => {
                                    const val = e.target.value.toUpperCase();
                                    setWorkbook((prev) => ({
                                      ...prev,
                                      pkInputs: prev.pkInputs.map((r) =>
                                        r.id === row.id ? { ...r, pkNo: val } : r
                                      ),
                                    }));
                                  }}
                                  placeholder="e.g. PK1637-CP"
                                  className={`w-full bg-transparent font-mono text-xs font-black focus:outline-none uppercase ${
                                    isDark
                                      ? 'text-white placeholder-slate-600'
                                      : 'text-slate-900 placeholder-slate-400'
                                  }`}
                                />
                              </div>
                              <div className="col-span-2 text-right font-mono text-xs font-black text-emerald-600 dark:text-emerald-400">
                                {row.qty === '' ? '—' : row.qty}
                              </div>
                              <div className="col-span-2 text-right font-mono text-xs font-black text-indigo-600 dark:text-indigo-300">
                                {row.orders === '' ? '—' : row.orders}
                              </div>
                              <div className="col-span-2 text-right flex justify-end">
                                <button
                                  onClick={() => handleDeletePickRow(row.id)}
                                  className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-500/10 transition cursor-pointer active:scale-90"
                                  title="Delete this picklist"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            </div>
                          ))}
                        </>
                      )}
                    </div>

                    {/* Total Bar */}
                    <div
                      className={`px-5 py-3.5 border-t-2 flex items-center justify-between ${
                        isDark
                          ? 'bg-gradient-to-r from-orange-500/15 via-indigo-500/15 to-purple-500/15 border-slate-800'
                          : 'bg-gradient-to-r from-orange-50 via-amber-50 to-indigo-50 border-slate-200'
                      }`}
                    >
                      <span className="text-xs font-black uppercase tracking-wider text-orange-600 dark:text-orange-300">
                        Total Pick Summary
                      </span>
                      <div className="flex items-center gap-4 font-mono text-xs">
                        <span>
                          QTY:{' '}
                          <strong
                            className={`text-sm font-black ${isDark ? 'text-white' : 'text-slate-900'}`}
                          >
                            {workbook.grandTotalQty === '' ? 0 : workbook.grandTotalQty}
                          </strong>
                        </span>
                        <span>
                          ORDERS:{' '}
                          <strong
                            className={`text-sm font-black ${isDark ? 'text-white' : 'text-slate-900'}`}
                          >
                            {workbook.grandTotalOrders === '' ? 0 : workbook.grandTotalOrders}
                          </strong>
                        </span>
                      </div>
                    </div>
                  </div>

                  {/* RIGHT 7 COLS: Summary Tables with Email Copy */}
                  <div className="lg:col-span-7 space-y-5">
                    {/* Order Load Summary Table */}
                    <div
                      className={`border-2 rounded-2xl overflow-hidden shadow-md transition-colors ${
                        isDark
                          ? 'bg-slate-900/90 border-slate-800'
                          : 'bg-white border-slate-200/90 shadow-sm'
                      }`}
                    >
                      <div
                        className={`px-5 py-3.5 border-b-2 flex flex-wrap items-center justify-between gap-2 ${
                          isDark
                            ? 'bg-slate-950/70 border-slate-800'
                            : 'bg-slate-50 border-slate-200'
                        }`}
                      >
                        <div>
                          <h3
                            className={`text-xs font-black uppercase tracking-wider flex items-center gap-2 ${
                              isDark ? 'text-white' : 'text-slate-900'
                            }`}
                          >
                            <span className="w-2.5 h-2.5 rounded-full bg-emerald-500" />
                            Order Load Summary Table (Email Ready)
                          </h3>
                          <p
                            className={`text-[11px] font-medium ${
                              isDark ? 'text-slate-400' : 'text-slate-500'
                            }`}
                          >
                            Merged cells by Load ID • Copies with borders & total for Outlook/Gmail
                          </p>
                        </div>
                        <div className="flex items-center gap-2 flex-wrap">
                          <button
                            onClick={() => handleCopyEmailTable('summary')}
                            className="flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 active:scale-95 text-white text-xs font-black shadow-sm transition cursor-pointer"
                            title="Copy only Order Load Summary table"
                          >
                            {copiedType === 'summary' ? (
                              <>
                                <Check className="w-3.5 h-3.5" /> Summary Copied!
                              </>
                            ) : (
                              <>
                                <Copy className="w-3.5 h-3.5" /> Copy Summary
                              </>
                            )}
                          </button>
                          <button
                            onClick={handleCopyAllTablesEmail}
                            className="flex items-center gap-1.5 px-4 py-2 rounded-xl bg-gradient-to-r from-indigo-600 via-purple-600 to-indigo-600 hover:from-indigo-500 hover:to-purple-500 active:scale-95 text-white text-xs font-black shadow-md transition cursor-pointer"
                            title="Copy Free Issues (if present) + Active Picklist Queue + Order Load Summary formatted for Email"
                          >
                            {copiedType === 'all_tables' ? (
                              <>
                                <Check className="w-3.5 h-3.5" /> All Tables Copied!
                              </>
                            ) : (
                              <>
                                <Copy className="w-3.5 h-3.5" /> Copy All 3 Tables (Email Ready)
                              </>
                            )}
                          </button>
                          <button
                            onClick={() => {
                              if (workbook.buttonSummaryGroups.length === 0) {
                                notify('error', 'Summary is empty. Generate picks first.');
                                return;
                              }
                              setShowEcomEmailModal(true);
                            }}
                            className="flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-gradient-to-r from-sky-600 to-blue-600 hover:from-sky-500 hover:to-blue-500 active:scale-95 text-white text-xs font-black shadow-md transition cursor-pointer"
                            title="Create RFC-822 Outlook Draft Email (.eml) with Excel files attached & summary table"
                          >
                            <Mail className="w-3.5 h-3.5" />
                            <span>Outlook Draft (.eml)</span>
                          </button>
                        </div>
                      </div>

                      <div className="overflow-x-auto max-h-[340px]">
                        <table className="w-full border-collapse text-xs">
                          <thead>
                            <tr
                              className={`font-black text-center border-b-2 ${
                                isDark
                                  ? 'bg-slate-950 text-slate-300 border-slate-800'
                                  : 'bg-slate-100 text-slate-800 border-slate-300'
                              }`}
                            >
                              <th
                                className={`py-3 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                LOAD ID
                              </th>
                              <th
                                className={`py-3 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                ORDER NO
                              </th>
                              <th
                                className={`py-3 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                PICK QTY
                              </th>
                              <th
                                className={`py-3 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                SUM OF QTY
                              </th>
                              <th
                                className={`py-3 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                SUM OF ORDER COUNT
                              </th>
                              <th className="py-3 px-3">TRACKING NO</th>
                            </tr>
                          </thead>
                          <tbody>
                            {workbook.buttonSummaryGroups.length === 0 ? (
                              <tr>
                                <td colSpan={6} className="text-center py-12 text-slate-400 font-medium text-xs">
                                  No summary generated yet. Add picklists, load Excel reports, and click{' '}
                                  <strong className="text-orange-500 font-bold">Generate Picks</strong>.
                                </td>
                              </tr>
                            ) : (
                              workbook.buttonSummaryGroups.map((grp) =>
                                grp.rows.map((r, rIdx) => (
                                  <tr
                                    key={`${grp.loadId}-${r.orderNo}-${rIdx}`}
                                    className={`border-b ${
                                      isDark
                                        ? 'border-slate-800 hover:bg-slate-800/40 text-slate-200'
                                        : 'border-slate-200 hover:bg-amber-50/40 text-slate-900'
                                    }`}
                                  >
                                    {rIdx === 0 && (
                                      <td
                                        rowSpan={grp.rows.length}
                                        className={`py-2 px-3 border-r text-center align-middle font-mono font-black ${
                                          isDark
                                            ? 'border-slate-800 text-orange-300 bg-slate-950/40'
                                            : 'border-slate-200 text-orange-600 bg-slate-50'
                                        }`}
                                      >
                                        {grp.loadId}
                                      </td>
                                    )}
                                    <td
                                      className={`py-2 px-3 border-r font-mono font-medium ${
                                        isDark
                                          ? 'border-slate-800 text-slate-200'
                                          : 'border-slate-200 text-slate-800'
                                      }`}
                                    >
                                      {r.orderNo}
                                    </td>
                                    <td
                                      className={`py-2 px-3 border-r text-right font-mono font-black text-emerald-600 dark:text-emerald-400 ${
                                        isDark ? 'border-slate-800' : 'border-slate-200'
                                      }`}
                                    >
                                      {r.pickQty}
                                    </td>
                                    {rIdx === 0 && (
                                      <>
                                        <td
                                          rowSpan={grp.rows.length}
                                          className={`py-2 px-3 border-r text-center align-middle font-mono font-black ${
                                            isDark
                                              ? 'border-slate-800 text-white bg-slate-950/40'
                                              : 'border-slate-200 text-slate-900 bg-slate-50'
                                          }`}
                                        >
                                          {grp.sumOfQty}
                                        </td>
                                        <td
                                          rowSpan={grp.rows.length}
                                          className={`py-2 px-3 border-r text-center align-middle font-mono font-black ${
                                            isDark
                                              ? 'border-slate-800 text-indigo-300 bg-slate-950/40'
                                              : 'border-slate-200 text-indigo-600 bg-slate-50'
                                          }`}
                                        >
                                          {grp.sumOfOrderCount}
                                        </td>
                                      </>
                                    )}
                                    <td className="py-2 px-3 font-mono text-sky-600 dark:text-sky-300 font-bold">
                                      {r.trackingNo || '—'}
                                    </td>
                                  </tr>
                                ))
                              )
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>

                    {/* Free Issue Status Table */}
                    <div
                      className={`border-2 rounded-2xl overflow-hidden shadow-md transition-colors ${
                        isDark
                          ? 'bg-slate-900/90 border-slate-800'
                          : 'bg-white border-slate-200/90 shadow-sm'
                      }`}
                    >
                      <div
                        className={`px-5 py-3.5 border-b-2 flex flex-wrap items-center justify-between gap-2 ${
                          isDark
                            ? 'bg-slate-950/70 border-slate-800'
                            : 'bg-slate-50 border-slate-200'
                        }`}
                      >
                        <h3
                          className={`text-xs font-black uppercase tracking-wider flex items-center gap-2 ${
                            isDark ? 'text-white' : 'text-slate-900'
                          }`}
                        >
                          <span className="w-2.5 h-2.5 rounded-full bg-sky-500" />
                          Free Issue Status Table
                        </h3>
                        <div className="flex items-center gap-2 flex-wrap">
                          <button
                            onClick={() => handleCopyEmailTable('free')}
                            className="flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-sky-600 hover:bg-sky-500 active:scale-95 text-white text-xs font-black transition cursor-pointer shadow-sm"
                            title="Copy only Free Issue table"
                          >
                            {copiedType === 'free' ? (
                              <>
                                <Check className="w-3.5 h-3.5" /> Copied!
                              </>
                            ) : (
                              <>
                                <Copy className="w-3.5 h-3.5" /> Copy Free Issue Table
                              </>
                            )}
                          </button>
                          <button
                            onClick={handleCopyAllTablesEmail}
                            className="flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 active:scale-95 text-white text-xs font-black transition cursor-pointer shadow-sm"
                            title="Copy Free Issues + Active Picklist Queue + Order Load Summary formatted for Email"
                          >
                            {copiedType === 'all_tables' ? (
                              <>
                                <Check className="w-3.5 h-3.5" /> All Tables Copied!
                              </>
                            ) : (
                              <>
                                <Copy className="w-3.5 h-3.5" /> Copy All 3 Tables
                              </>
                            )}
                          </button>
                        </div>
                      </div>

                      <div className="overflow-x-auto max-h-[220px]">
                        <table className="w-full border-collapse text-xs">
                          <thead>
                            <tr
                              className={`font-black text-center border-b-2 ${
                                isDark
                                  ? 'bg-slate-950 text-slate-300 border-slate-800'
                                  : 'bg-slate-100 text-slate-800 border-slate-300'
                              }`}
                            >
                              <th
                                className={`py-2.5 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                #
                              </th>
                              <th
                                className={`py-2.5 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                ORDER NO
                              </th>
                              <th
                                className={`py-2.5 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                FREE ISSUE SKU
                              </th>
                              <th
                                className={`py-2.5 px-3 border-r ${
                                  isDark ? 'border-slate-800' : 'border-slate-300'
                                }`}
                              >
                                REQUIRED QTY
                              </th>
                              <th className="py-2.5 px-3">MRN NO</th>
                            </tr>
                          </thead>
                          <tbody>
                            {workbook.freeIssueStatusTable.length === 0 ? (
                              <tr>
                                <td colSpan={5} className="text-center py-6 text-slate-400 font-medium text-xs">
                                  No Free Issue items found in current batch.
                                </td>
                              </tr>
                            ) : (
                              workbook.freeIssueStatusTable.map((f, fIdx) => (
                                <tr
                                  key={fIdx}
                                  className={`border-b ${
                                    isDark
                                      ? 'border-slate-800 hover:bg-slate-800/40 text-slate-200'
                                      : 'border-slate-200 hover:bg-sky-50/40 text-slate-900'
                                  }`}
                                >
                                  <td
                                    className={`py-1.5 px-2.5 text-center font-mono text-[11px] border-r font-bold ${
                                      isDark
                                        ? 'border-slate-800 text-slate-500'
                                        : 'border-slate-200 text-slate-400 bg-slate-50'
                                    }`}
                                  >
                                    {fIdx + 1}
                                  </td>
                                  <td
                                    className={`py-1.5 px-3 border-r font-mono font-bold ${
                                      isDark ? 'border-slate-800' : 'border-slate-200'
                                    }`}
                                  >
                                    {f.orderNo}
                                  </td>
                                  <td
                                    className={`py-1.5 px-3 border-r font-mono font-medium ${
                                      isDark ? 'border-slate-800' : 'border-slate-200'
                                    }`}
                                  >
                                    {f.freeSku}
                                  </td>
                                  <td
                                    className={`py-1.5 px-3 border-r text-right font-mono font-black text-amber-600 dark:text-amber-400 ${
                                      isDark ? 'border-slate-800' : 'border-slate-200'
                                    }`}
                                  >
                                    {f.qty}
                                  </td>
                                  <td className="py-1.5 px-3 font-mono font-bold text-sky-600 dark:text-sky-400">
                                    {f.mrnNo || '—'}
                                  </td>
                                </tr>
                              ))
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                </div>
              ) : (
                /* ===============================================================
                    ROW 4 (ALT): DATA SHEET VIEWER TABLE
                    =============================================================== */
                <div
                  className={`border-2 rounded-2xl overflow-hidden shadow-md transition-colors ${
                    isDark
                      ? 'bg-slate-900/90 border-slate-800'
                      : 'bg-white border-slate-200/90 shadow-sm'
                  }`}
                >
                  <div
                    className={`px-5 py-3.5 border-b-2 flex flex-wrap items-center justify-between gap-3 ${
                      isDark ? 'bg-slate-950/70 border-slate-800' : 'bg-slate-50 border-slate-200'
                    }`}
                  >
                    <div className="flex items-center gap-3">
                      <span className="text-xs font-black uppercase tracking-wider">
                        Sheet: <strong className="text-orange-500">{activeSheet}</strong>
                      </span>
                      {activeSheet === 'MRP' && (
                        <span className="text-[11px] px-3 py-0.5 rounded-full bg-emerald-500/20 text-emerald-800 dark:text-emerald-300 border border-emerald-500/30 font-black">
                          {(workbook.mrp.length - 1).toLocaleString()} Rows in {mrpSource.toUpperCase()} DB
                        </span>
                      )}
                    </div>

                    <div className="flex items-center gap-2.5">
                      <div className="relative">
                        <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                        <input
                          type="text"
                          value={sheetSearch}
                          onChange={(e) => setSheetSearch(e.target.value)}
                          placeholder={`Search in ${activeSheet}...`}
                          className={`pl-9 pr-3.5 py-1.5 rounded-xl border-2 text-xs font-semibold focus:outline-none focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 ${
                            isDark
                              ? 'bg-slate-900 border-slate-700 text-white placeholder-slate-500'
                              : 'bg-white border-slate-300 text-slate-900 placeholder-slate-400 shadow-xs'
                          }`}
                        />
                      </div>

                      {activeSheet === 'MRP' && (
                        <button
                          onClick={() => setShowMrpModal(true)}
                          className="px-3.5 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 active:scale-95 text-xs font-black text-white cursor-pointer shadow-sm"
                        >
                          Update / Sync MRP DB
                        </button>
                      )}
                    </div>
                  </div>

                  <div className="overflow-auto max-h-[580px]">
                    {renderActiveSheetTable(activeSheet, workbook, sheetSearch, isDark)}
                  </div>
                </div>
              )}
            </>
          )}
        </main>

        {/* Footer */}
        <footer
          className={`border-t-2 py-4 px-6 mt-auto transition-colors ${
            isDark
              ? 'bg-[#091020] border-slate-800 text-slate-400'
              : 'bg-white border-slate-200 text-slate-600 shadow-xs'
          }`}
        >
          <div className="max-w-[1850px] mx-auto flex flex-col sm:flex-row items-center justify-between gap-3">
            <div className="flex items-center gap-3">
              <EflBrandBadge size="sm" isDark={isDark} />
              <span className="text-xs font-medium">EFL 3PL LOGISTIC PARK CLOUD AUTOMATION</span>
            </div>

            <div className="flex flex-col items-center justify-center text-center">
              <p className="text-[11px] sm:text-xs flex items-center gap-1.5 font-medium opacity-90">
                <span>Made with</span>
                <Heart className="w-3 h-3 text-pink-500 fill-pink-500/20 stroke-[2]" />
                <span>by</span>
                <span className={`font-bold ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  Hash Software Solutions
                </span>
              </p>
              <p className="text-[10px] opacity-75 mt-0.5">© 2026 All rights reserved</p>
            </div>
          </div>
        </footer>
      </div>

      {/* =================================================================
          MODAL 1: LOAD EXCEL DATA
          ================================================================= */}
      {showLoadModal && (
        <div className="fixed inset-0 z-50 bg-slate-950/80 backdrop-blur-sm flex items-center justify-center p-4">
          <div
            className={`relative border-2 rounded-3xl max-w-2xl w-full overflow-hidden shadow-2xl ${
              isDark ? 'bg-slate-900 border-slate-700' : 'bg-white border-slate-300'
            }`}
          >
            {/* Modal-internal Busy Overlay */}
            {isBusy && (
              <div className="absolute inset-0 bg-slate-950/85 backdrop-blur-sm z-30 flex flex-col items-center justify-center gap-3.5 p-6 text-center animate-in fade-in duration-150">
                <RefreshCw className="w-10 h-10 text-orange-500 animate-spin" />
                <div className="text-base font-black text-white">{busyText || 'Reading & Consolidating Excel Reports...'}</div>
                <div className="text-xs text-slate-300 max-w-sm">
                  Parsing multi-sheet Excel reports (Customer Order, Inventory, AWB, Free Issue, MRN). Please wait...
                </div>
              </div>
            )}

            <div
              className={`px-6 py-4 border-b-2 flex items-center justify-between ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <div>
                <h3
                  className={`text-base font-black flex items-center gap-2 ${
                    isDark ? 'text-white' : 'text-slate-900'
                  }`}
                >
                  <FolderOpen className="w-5 h-5 text-orange-500" />
                  Import Daraz Input Reports (LoadExcelData)
                </h3>
                <p className={`text-xs mt-0.5 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                  Select your DARAZ INPUT folder at once, or upload individual report files.
                </p>
              </div>
              <button
                onClick={() => !isBusy && setShowLoadModal(false)}
                disabled={isBusy}
                className="text-slate-400 hover:text-slate-600 dark:hover:text-white disabled:opacity-30 disabled:pointer-events-none"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-6 space-y-4 max-h-[75vh] overflow-y-auto">
              <div
                className={`p-4 rounded-2xl border-2 flex flex-wrap items-center justify-between gap-3 ${
                  isDark
                    ? 'bg-indigo-950/40 border-indigo-500/40 text-indigo-200'
                    : 'bg-indigo-50 border-indigo-200 text-indigo-900'
                }`}
              >
                <div>
                  <div className="text-xs font-black">One-Click Master Folder Loader (DARAZ INPUT)</div>
                  <div className="text-[11px] opacity-80 mt-0.5 font-medium">
                    Select your <code>DARAZ INPUT</code> folder to auto-detect all 5 sub-folders.
                  </div>
                </div>
                <label className="px-4 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-500 active:scale-95 text-xs font-black text-white cursor-pointer transition shadow-md">
                  Select DARAZ INPUT Folder
                  <input
                    key={`master-${fileInputResetKey}`}
                    type="file"
                    multiple
                    {...({ webkitdirectory: '', directory: '' } as any)}
                    onChange={handleMasterDirectorySelect}
                    className="hidden"
                  />
                </label>
              </div>

              <div className="space-y-2.5">
                {(
                  [
                    { key: 'awb', label: '1. AWB Report -> Sheet "AWB"' },
                    { key: 'customerOrder', label: '2. Customer Order -> Sheet "Customer Order"' },
                    { key: 'freeIssue', label: '3. Free Issue Report -> Sheet "Free Issue"' },
                    {
                      key: 'inventory',
                      label: '4. HJ Inventory Report -> Sheet "Inventory" (Skips HTML Title Row 1)',
                    },
                    { key: 'mrn', label: '5. MRN Report -> Sheet "MRN"' },
                  ] as const
                ).map((item) => (
                  <div
                    key={item.key}
                    className={`p-3.5 rounded-2xl border-2 flex items-center justify-between gap-2 ${
                      isDark
                        ? 'bg-slate-950 border-slate-800'
                        : 'bg-slate-50 border-slate-200 hover:border-slate-300'
                    }`}
                  >
                    <span
                      className={`text-xs font-bold ${
                        isDark ? 'text-slate-200' : 'text-slate-800'
                      }`}
                    >
                      {item.label}
                    </span>
                    <div className="flex items-center gap-2">
                      {stagedFiles[item.key].length > 0 && (
                        <div className="flex items-center gap-1">
                          <span className="px-2.5 py-0.5 rounded-full bg-emerald-500/20 text-emerald-700 dark:text-emerald-300 font-mono text-[11px] font-black border border-emerald-500/30">
                            {stagedFiles[item.key].length} file(s)
                          </span>
                          <button
                            type="button"
                            onClick={() =>
                              setStagedFiles((prev) => ({ ...prev, [item.key]: [] }))
                            }
                            className="p-1 rounded-lg text-slate-400 hover:text-rose-400 hover:bg-rose-500/10 transition"
                            title="Clear this report category"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      )}
                      <label
                        className={`px-3 py-1.5 rounded-xl border-2 text-xs font-black cursor-pointer shadow-xs active:scale-95 ${
                          isDark
                            ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-200'
                            : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-800 shadow-sm'
                        }`}
                      >
                        Choose Files
                        <input
                          key={`${item.key}-${fileInputResetKey}`}
                          type="file"
                          multiple
                          accept=".xlsx,.xls,.xlsm,.xlsb,.csv"
                          onChange={(e) => {
                            const files = Array.from(e.target.files || []);
                            setStagedFiles((prev) => ({ ...prev, [item.key]: files }));
                          }}
                          className="hidden"
                        />
                      </label>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            <div
              className={`px-6 py-4 border-t-2 flex items-center justify-between gap-3 ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <button
                type="button"
                onClick={handleClearStagedFiles}
                disabled={
                  isBusy ||
                  (stagedFiles.awb.length === 0 &&
                    stagedFiles.customerOrder.length === 0 &&
                    stagedFiles.freeIssue.length === 0 &&
                    stagedFiles.inventory.length === 0 &&
                    stagedFiles.mrn.length === 0)
                }
                className="flex items-center gap-1.5 px-3.5 py-2 rounded-xl border-2 border-rose-500/30 bg-rose-500/10 hover:bg-rose-500/20 text-rose-400 disabled:opacity-30 disabled:pointer-events-none text-xs font-bold transition active:scale-95 cursor-pointer"
                title="Clear all selected files"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>Clear Files</span>
              </button>

              <div className="flex items-center gap-2.5">
                <button
                  onClick={() => setShowLoadModal(false)}
                  disabled={isBusy}
                  className={`px-4 py-2 rounded-xl text-xs font-extrabold cursor-pointer border-2 transition active:scale-95 ${
                    isBusy ? 'opacity-50 pointer-events-none' : ''
                  } ${
                    isDark
                      ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700 shadow-xs'
                  }`}
                >
                  Cancel
                </button>
                <button
                  onClick={handleImportStagedFiles}
                  disabled={isBusy}
                  className={`flex items-center gap-1.5 px-5 py-2.5 rounded-xl bg-gradient-to-r from-orange-500 to-amber-500 hover:from-orange-600 hover:to-amber-600 active:scale-95 text-slate-950 font-black text-xs cursor-pointer shadow-md transition ${
                    isBusy ? 'opacity-60 cursor-not-allowed pointer-events-none' : ''
                  }`}
                >
                  {isBusy ? (
                    <>
                      <RefreshCw className="w-4 h-4 animate-spin text-slate-950" />
                      <span>Consolidating & Loading...</span>
                    </>
                  ) : (
                    <>
                      <Upload className="w-4 h-4" />
                      <span>Consolidate & Load</span>
                    </>
                  )}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* =================================================================
          MODAL 2: PERSISTENT MRP MASTER SHEET DATABASE MANAGER
          ================================================================= */}
      {showMrpModal && (
        <div className="fixed inset-0 z-50 bg-slate-950/80 backdrop-blur-sm flex items-center justify-center p-4">
          <div
            className={`border-2 rounded-3xl max-w-xl w-full overflow-hidden shadow-2xl ${
              isDark ? 'bg-slate-900 border-slate-700' : 'bg-white border-slate-300'
            }`}
          >
            <div
              className={`px-6 py-4 border-b-2 flex items-center justify-between ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <div className="flex items-center gap-2">
                <Database className="w-5 h-5 text-emerald-500" />
                <h3
                  className={`text-base font-black ${isDark ? 'text-white' : 'text-slate-900'}`}
                >
                  Master MRP Cloud Database
                </h3>
              </div>
              <button
                onClick={() => setShowMrpModal(false)}
                className="text-slate-400 hover:text-slate-600 dark:hover:text-white"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-6 space-y-4">
              <div
                className={`p-4 rounded-2xl border-2 space-y-2 text-xs ${
                  isDark
                    ? 'bg-slate-950 border-slate-800'
                    : 'bg-slate-50 border-slate-200'
                }`}
              >
                <div className="flex justify-between">
                  <span className={isDark ? 'text-slate-400' : 'text-slate-500'}>
                    Total Stored MRP Rows:
                  </span>
                  <span className="font-mono font-black text-emerald-600 dark:text-emerald-400">
                    {Math.max(0, workbook.mrp.length - 1).toLocaleString()} rows (All 14 Columns)
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className={isDark ? 'text-slate-400' : 'text-slate-500'}>
                    Storage Status:
                  </span>
                  <span className="font-mono text-indigo-600 dark:text-indigo-300 uppercase font-black">
                    {mrpSource}
                  </span>
                </div>
                {mrpLastSynced && (
                  <div className="flex justify-between">
                    <span className={isDark ? 'text-slate-400' : 'text-slate-500'}>
                      Last Synced:
                    </span>
                    <span className="font-mono text-[11px] text-slate-500">
                      {new Date(mrpLastSynced).toLocaleString()}
                    </span>
                  </div>
                )}
              </div>

              <div
                className={`p-3.5 rounded-2xl border-2 text-xs leading-relaxed font-medium ${
                  isDark
                    ? 'bg-indigo-950/30 border-indigo-500/30 text-indigo-200'
                    : 'bg-indigo-50 border-indigo-200 text-indigo-900'
                }`}
              >
                <strong>Supabase Storage Optimization:</strong>
                <br />
                Each chunk stores 3,000 MRP rows with all 14 columns inside <code>rows_data</code>. This compresses 86,869 rows into just <strong>2.8 MB</strong> (saving 99% of your 500MB free quota!).
              </div>

              {/* Upload New MRP File Dropzone */}
              <div
                className={`border-2 border-dashed rounded-2xl p-6 text-center transition ${
                  isDark
                    ? 'border-slate-700 bg-slate-950 hover:border-emerald-500'
                    : 'border-slate-300 bg-slate-50 hover:border-emerald-500 hover:bg-emerald-50/20'
                }`}
              >
                <Database className="w-8 h-8 text-emerald-500 mx-auto mb-2" />
                <div
                  className={`text-xs font-black ${isDark ? 'text-white' : 'text-slate-900'}`}
                >
                  Upload New Master MRP Excel Sheet (.xlsx / .xlsm)
                </div>
                <p className={`text-[11px] mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                  File must contain sheet named "MRP" (or default Sheet 1) with 14 columns
                </p>

                <label className="mt-3.5 inline-block px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 active:scale-95 text-white text-xs font-black cursor-pointer shadow-md transition">
                  Browse MRP File
                  <input
                    type="file"
                    accept=".xlsx,.xls,.xlsm,.xlsb"
                    onChange={(e) => {
                      const file = e.target.files?.[0];
                      if (file) {
                        setMrpFile(file);
                        handleUploadMrpFromFile(file);
                      }
                    }}
                    className="hidden"
                  />
                </label>
                {mrpFile && (
                  <div className="mt-2 text-xs font-mono text-emerald-600 font-bold">
                    Selected: {mrpFile.name} ({(mrpFile.size / (1024 * 1024)).toFixed(1)} MB)
                  </div>
                )}
              </div>

              {mrpUploadProgress && (
                <div className="p-3 rounded-xl bg-emerald-500/10 border border-emerald-500/30 text-emerald-600 dark:text-emerald-300 text-xs font-mono font-bold flex items-center gap-2">
                  <RefreshCw className="w-4 h-4 animate-spin" />
                  <span>{mrpUploadProgress}</span>
                </div>
              )}
            </div>

            <div
              className={`px-6 py-4 border-t-2 flex items-center justify-between gap-3 ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <button
                onClick={async () => {
                  setIsBusy(true);
                  setBusyText('Re-fetching MRP from Supabase Cloud...');
                  try {
                    const fetched = await fetchMrpFromDatabase(MRP_HEADERS);
                    if (fetched && fetched.rows.length > 1) {
                      setWorkbook((prev) => ({ ...prev, mrp: fetched.rows }));
                      setMrpSource(fetched.source);
                      setMrpLastSynced(fetched.updatedAt);
                      notify('success', `Loaded ${fetched.rows.length.toLocaleString()} rows from Supabase!`);
                    } else {
                      notify('info', 'No stored MRP found in Supabase yet.');
                    }
                  } catch (err: any) {
                    notify('error', `Re-fetch failed: ${err?.message || err}`);
                  } finally {
                    setIsBusy(false);
                    setBusyText('');
                  }
                }}
                className={`px-4 py-2 rounded-xl text-xs font-black cursor-pointer border-2 transition active:scale-95 ${
                  isDark
                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                    : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-800 shadow-xs'
                }`}
              >
                Re-fetch from Cloud
              </button>

              <div className="flex items-center gap-2">
                <button
                  onClick={() => setShowMrpModal(false)}
                  className={`px-4 py-2 rounded-xl text-xs font-black cursor-pointer border-2 transition active:scale-95 ${
                    isDark
                      ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700 shadow-xs'
                  }`}
                >
                  Close
                </button>
                <button
                  onClick={handleSyncMrpToSupabase}
                  disabled={workbook.mrp.length <= 1}
                  className="px-5 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white text-xs font-black shadow-md cursor-pointer active:scale-95"
                >
                  Sync to Supabase Cloud
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* =================================================================
          MODAL 3: ADMIN & SUPABASE SETTINGS
          ================================================================= */}
      {showAdminModal && currentUser.role === 'admin' && (
        <div className="fixed inset-0 z-50 bg-slate-950/80 backdrop-blur-sm flex items-center justify-center p-4">
          <div
            className={`border-2 rounded-3xl max-w-3xl w-full overflow-hidden shadow-2xl ${
              isDark ? 'bg-slate-900 border-slate-700' : 'bg-white border-slate-300'
            }`}
          >
            <div
              className={`px-6 py-4 border-b-2 flex items-center justify-between ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <div className="flex items-center gap-2">
                <ShieldCheck className="w-5 h-5 text-orange-500" />
                <h3
                  className={`text-base font-black ${isDark ? 'text-white' : 'text-slate-900'}`}
                >
                  Admin Settings, Users & Supabase Setup
                </h3>
              </div>
              <button
                onClick={() => setShowAdminModal(false)}
                className="text-slate-400 hover:text-slate-600 dark:hover:text-white"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-6 space-y-6 max-h-[78vh] overflow-y-auto">
              {/* Tab Navigation inside Admin Modal */}
              <div className="flex items-center gap-2 border-b-2 pb-3 overflow-x-auto">
                <button
                  onClick={() => setAdminTab('supabase')}
                  className={`px-4 py-2 rounded-xl text-xs font-black transition cursor-pointer border-2 active:scale-95 ${
                    adminTab === 'supabase'
                      ? 'bg-orange-500 text-white border-orange-500 shadow-sm'
                      : isDark
                      ? 'bg-slate-800 border-slate-700 text-slate-300'
                      : 'bg-slate-100 border-slate-200 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  Supabase Cloud Config
                </button>
                <button
                  onClick={() => setAdminTab('customers')}
                  className={`px-4 py-2 rounded-xl text-xs font-black transition cursor-pointer border-2 active:scale-95 ${
                    adminTab === 'customers'
                      ? 'bg-orange-500 text-white border-orange-500 shadow-sm'
                      : isDark
                      ? 'bg-slate-800 border-slate-700 text-slate-300'
                      : 'bg-slate-100 border-slate-200 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  Customer Clients ({customers.length})
                </button>
                <button
                  onClick={() => setAdminTab('users')}
                  className={`px-4 py-2 rounded-xl text-xs font-black transition cursor-pointer border-2 active:scale-95 ${
                    adminTab === 'users'
                      ? 'bg-orange-500 text-white border-orange-500 shadow-sm'
                      : isDark
                      ? 'bg-slate-800 border-slate-700 text-slate-300'
                      : 'bg-slate-100 border-slate-200 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  User Management ({accounts.length})
                </button>
                <button
                  onClick={() => setAdminTab('sql')}
                  className={`px-4 py-2 rounded-xl text-xs font-black transition cursor-pointer border-2 active:scale-95 ${
                    adminTab === 'sql'
                      ? 'bg-orange-500 text-white border-orange-500 shadow-sm'
                      : isDark
                      ? 'bg-slate-800 border-slate-700 text-slate-300'
                      : 'bg-slate-100 border-slate-200 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  SQL Table Script
                </button>
              </div>

              {adminTab === 'supabase' && (
                <div
                  className={`p-5 rounded-2xl border-2 space-y-4 ${
                    isDark
                      ? 'bg-slate-950 border-slate-800'
                      : 'bg-slate-50 border-slate-200'
                  }`}
                >
                  <div className="flex items-center justify-between">
                    <h4 className="text-xs font-black uppercase tracking-wider text-emerald-600 dark:text-emerald-400 flex items-center gap-1.5">
                      <Database className="w-4 h-4" /> Supabase Free Tier Configuration
                    </h4>
                    <button
                      onClick={async () => {
                        await navigator.clipboard.writeText(SUPABASE_SQL_SCHEMA);
                        setCopiedType('sql');
                        setTimeout(() => setCopiedType(null), 2500);
                        notify('success', 'Copied SQL Script (with 14-Col View)!');
                      }}
                      className={`flex items-center gap-1 px-3 py-1.5 rounded-xl border-2 text-xs font-black cursor-pointer shadow-xs active:scale-95 ${
                        isDark
                          ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-emerald-300'
                          : 'bg-white hover:bg-slate-100 border-slate-300 text-emerald-700 shadow-sm'
                      }`}
                    >
                      {copiedType === 'sql' ? (
                        <>
                          <Check className="w-3.5 h-3.5" /> SQL Copied!
                        </>
                      ) : (
                        <>
                          <Copy className="w-3.5 h-3.5" /> Copy SQL Script
                        </>
                      )}
                    </button>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <div>
                      <label
                        className={`block text-[11px] font-bold uppercase tracking-wider mb-1 ${
                          isDark ? 'text-slate-400' : 'text-slate-600'
                        }`}
                      >
                        Supabase Project URL
                      </label>
                      <input
                        type="text"
                        value={sbUrl}
                        onChange={(e) => setSbUrl(e.target.value)}
                        placeholder="https://xxxx.supabase.co"
                        className={`w-full px-3.5 py-2.5 rounded-xl border-2 text-xs font-mono font-semibold focus:outline-none focus:border-orange-500 ${
                          isDark
                            ? 'bg-slate-900 border-slate-700 text-white'
                            : 'bg-white border-slate-300 text-slate-900 shadow-xs'
                        }`}
                      />
                    </div>
                    <div>
                      <label
                        className={`block text-[11px] font-bold uppercase tracking-wider mb-1 ${
                          isDark ? 'text-slate-400' : 'text-slate-600'
                        }`}
                      >
                        Supabase Anon Public API Key
                      </label>
                      <input
                        type="password"
                        value={sbKey}
                        onChange={(e) => setSbKey(e.target.value)}
                        placeholder="eyJhbGciOiJIUzI1NiIsInR5..."
                        className={`w-full px-3.5 py-2.5 rounded-xl border-2 text-xs font-mono font-semibold focus:outline-none focus:border-orange-500 ${
                          isDark
                            ? 'bg-slate-900 border-slate-700 text-white'
                            : 'bg-white border-slate-300 text-slate-900 shadow-xs'
                        }`}
                      />
                    </div>
                  </div>

                  <div className="flex justify-end pt-2">
                    <button
                      onClick={handleSaveSupabaseConfig}
                      className="px-5 py-2.5 rounded-xl bg-orange-500 hover:bg-orange-600 active:scale-95 text-white font-black text-xs cursor-pointer shadow-md"
                    >
                      Save Supabase Credentials
                    </button>
                  </div>
                </div>
              )}

              {adminTab === 'customers' && (
                <div className="space-y-5">
                  <form
                    onSubmit={handleAddCustomer}
                    className={`p-5 rounded-2xl border-2 space-y-3 ${
                      isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
                    }`}
                  >
                    <h4
                      className={`text-xs font-black uppercase tracking-wider ${
                        isDark ? 'text-white' : 'text-slate-900'
                      }`}
                    >
                      Register New Warehouse Client (Saved in Supabase DB)
                    </h4>
                    <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                      <div>
                        <label className={`block text-[10px] font-bold uppercase mb-1 ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
                          Customer Code
                        </label>
                        <input
                          type="text"
                          placeholder="e.g. MAS, DARAZ, BRANDIX"
                          value={newCustCode}
                          onChange={(e) => setNewCustCode(e.target.value.toUpperCase())}
                          className={`w-full px-3 py-2 rounded-xl border-2 text-xs font-mono font-bold uppercase ${
                            isDark
                              ? 'bg-slate-900 border-slate-700 text-white'
                              : 'bg-white border-slate-300 text-slate-900'
                          }`}
                        />
                      </div>
                      <div>
                        <label className={`block text-[10px] font-bold uppercase mb-1 ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
                          Client Full Name
                        </label>
                        <input
                          type="text"
                          placeholder="e.g. MAS Active Line Fulfilment"
                          value={newCustName}
                          onChange={(e) => setNewCustName(e.target.value)}
                          className={`w-full px-3 py-2 rounded-xl border-2 text-xs font-medium ${
                            isDark
                              ? 'bg-slate-900 border-slate-700 text-white'
                              : 'bg-white border-slate-300 text-slate-900'
                          }`}
                        />
                      </div>
                      <div>
                        <label className={`block text-[10px] font-bold uppercase mb-1 ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
                          Description
                        </label>
                        <input
                          type="text"
                          placeholder="e.g. Apparel & Footwear"
                          value={newCustDesc}
                          onChange={(e) => setNewCustDesc(e.target.value)}
                          className={`w-full px-3 py-2 rounded-xl border-2 text-xs font-medium ${
                            isDark
                              ? 'bg-slate-900 border-slate-700 text-white'
                              : 'bg-white border-slate-300 text-slate-900'
                          }`}
                        />
                      </div>
                    </div>
                    <div className="flex justify-end pt-1">
                      <button
                        type="submit"
                        className="px-4 py-2 rounded-xl bg-orange-500 hover:bg-orange-600 active:scale-95 text-white font-black text-xs cursor-pointer shadow-sm"
                      >
                        Add Customer to Supabase DB
                      </button>
                    </div>
                  </form>

                  <div className="space-y-2">
                    {customers.map((code) => {
                      const rec = customerRecords.find((c) => c.code === code);
                      return (
                        <div
                          key={code}
                          className={`p-3.5 rounded-xl border-2 flex items-center justify-between gap-3 ${
                            isDark
                              ? 'bg-slate-950 border-slate-800'
                              : 'bg-slate-50 border-slate-200'
                          }`}
                        >
                          <div className="flex items-center gap-3">
                            <div className="w-9 h-9 rounded-xl bg-orange-500/10 border border-orange-500/30 flex items-center justify-center font-mono font-black text-xs text-orange-500 shrink-0">
                              {code.slice(0, 3)}
                            </div>
                            <div>
                              <div className="flex items-center gap-2">
                                <span className={`text-xs font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                                  {rec?.name || `${code} Warehouse Logistics`}
                                </span>
                                <span className="text-[9px] font-mono px-2 py-0.5 rounded-full font-black uppercase bg-emerald-500/10 text-emerald-600 border border-emerald-500/30">
                                  {code}
                                </span>
                              </div>
                              <div className="text-[11px] text-slate-500 mt-0.5">
                                {rec?.description || 'Active Client Warehouse in Supabase DB'}
                              </div>
                            </div>
                          </div>

                          {code !== 'AMANTE' && code !== 'EFL OTHER' && rec?.id && (
                            <button
                              onClick={() => handleDeleteCustomer(rec.id, code)}
                              className="p-1.5 rounded-lg border text-rose-500 hover:bg-rose-500/20 border-rose-500/30 transition cursor-pointer"
                              title="Delete customer from DB"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {adminTab === 'users' && (
                <div className="space-y-5">
                  <form
                    onSubmit={handleCreateNewAccount}
                    className={`p-5 rounded-2xl border-2 space-y-3 ${
                      isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
                    }`}
                  >
                    <h4
                      className={`text-xs font-black uppercase tracking-wider ${
                        isDark ? 'text-white' : 'text-slate-900'
                      }`}
                    >
                      Add New Warehouse Account (Saved in Supabase DB)
                    </h4>
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
                      <input
                        type="text"
                        placeholder="Full Name"
                        value={newUserName}
                        onChange={(e) => setNewUserName(e.target.value)}
                        className={`px-3 py-2 rounded-xl border-2 text-xs font-medium ${
                          isDark
                            ? 'bg-slate-900 border-slate-700 text-white'
                            : 'bg-white border-slate-300 text-slate-900'
                        }`}
                      />
                      <input
                        type="email"
                        placeholder="Work Email"
                        value={newUserEmail}
                        onChange={(e) => setNewUserEmail(e.target.value)}
                        className={`px-3 py-2 rounded-xl border-2 text-xs font-medium ${
                          isDark
                            ? 'bg-slate-900 border-slate-700 text-white'
                            : 'bg-white border-slate-300 text-slate-900'
                        }`}
                      />
                      <input
                        type="password"
                        placeholder="Password"
                        value={newUserPassword}
                        onChange={(e) => setNewUserPassword(e.target.value)}
                        className={`px-3 py-2 rounded-xl border-2 text-xs font-medium ${
                          isDark
                            ? 'bg-slate-900 border-slate-700 text-white'
                            : 'bg-white border-slate-300 text-slate-900'
                        }`}
                      />
                      <select
                        value={newUserRole}
                        onChange={(e) => setNewUserRole(e.target.value as any)}
                        className={`px-3 py-2 rounded-xl border-2 text-xs font-bold ${
                          isDark
                            ? 'bg-slate-900 border-slate-700 text-white'
                            : 'bg-white border-slate-300 text-slate-900'
                        }`}
                      >
                        <option value="user">Operator</option>
                        <option value="admin">System Admin</option>
                      </select>
                      <select
                        value={newUserCustomer}
                        onChange={(e) => setNewUserCustomer(e.target.value)}
                        className={`px-3 py-2 rounded-xl border-2 text-xs font-bold ${
                          isDark
                            ? 'bg-slate-900 border-slate-700 text-white'
                            : 'bg-white border-slate-300 text-slate-900'
                        }`}
                      >
                        <option value="ALL">ALL Clients</option>
                        {customers.map((c) => (
                          <option key={c} value={c}>
                            {c} Client
                          </option>
                        ))}
                      </select>
                    </div>
                    <div className="flex justify-end pt-1">
                      <button
                        type="submit"
                        className="px-4 py-2 rounded-xl bg-orange-500 hover:bg-orange-600 active:scale-95 text-white font-black text-xs cursor-pointer shadow-sm"
                      >
                        Save Account to Supabase DB
                      </button>
                    </div>
                  </form>

                  <div className="space-y-2">
                    {accounts.map((acc) => (
                      <div
                        key={acc.id}
                        className={`p-3.5 rounded-xl border-2 flex items-center justify-between gap-3 ${
                          isDark
                            ? 'bg-slate-950 border-slate-800'
                            : 'bg-slate-50 border-slate-200'
                        }`}
                      >
                        <div>
                          <div className="flex items-center gap-2">
                            <span
                              className={`text-xs font-black ${
                                isDark ? 'text-white' : 'text-slate-900'
                              }`}
                            >
                              {acc.name}
                            </span>
                            <span
                              className={`text-[9px] font-mono px-2 py-0.5 rounded-full font-black uppercase ${
                                acc.role === 'admin'
                                  ? 'bg-orange-500/20 text-orange-700 dark:text-orange-300 border border-orange-500/30'
                                  : 'bg-indigo-500/20 text-indigo-700 dark:text-indigo-300 border border-indigo-500/30'
                              }`}
                            >
                              {acc.role}
                            </span>
                          </div>
                          <div className="text-[11px] font-mono text-slate-500 mt-0.5">
                            {acc.email}
                          </div>
                        </div>

                        {acc.id !== currentUser.id && (
                          <button
                            onClick={() => handleDeleteAccount(acc.id)}
                            className="p-1.5 rounded-lg border text-rose-500 hover:bg-rose-500/20 border-rose-500/30 transition cursor-pointer"
                            title="Delete user"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {adminTab === 'sql' && (
                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <span
                      className={`text-xs font-bold ${
                        isDark ? 'text-slate-300' : 'text-slate-700'
                      }`}
                    >
                      Run this in Supabase SQL Editor to initialize tables and the 14-column view:
                    </span>
                    <button
                      onClick={async () => {
                        await navigator.clipboard.writeText(SUPABASE_SQL_SCHEMA);
                        notify('success', 'Copied SQL Script to clipboard!');
                      }}
                      className="px-3 py-1.5 rounded-xl bg-orange-500 hover:bg-orange-600 active:scale-95 text-white text-xs font-black cursor-pointer shadow-sm"
                    >
                      Copy SQL
                    </button>
                  </div>
                  <pre
                    className={`p-4 rounded-2xl border-2 text-[11px] font-mono overflow-x-auto max-h-60 ${
                      isDark
                        ? 'bg-slate-950 border-slate-800 text-slate-300'
                        : 'bg-slate-50 border-slate-300 text-slate-900'
                    }`}
                  >
                    {SUPABASE_SQL_SCHEMA}
                  </pre>
                </div>
              )}
            </div>

            <div
              className={`px-6 py-4 border-t-2 flex justify-end ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <button
                onClick={() => setShowAdminModal(false)}
                className={`px-5 py-2.5 rounded-xl text-xs font-black cursor-pointer border-2 transition active:scale-95 ${
                  isDark
                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                    : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-800 shadow-xs'
                }`}
              >
                Close Settings
              </button>
            </div>
          </div>
        </div>
      )}

      {/* =================================================================
          MODAL 4: PASTE MULTIPLE PICKLIST CODES (BULK IMPORT)
          ================================================================= */}
      {showPasteModal && (
        <div className="fixed inset-0 z-50 bg-slate-950/80 backdrop-blur-sm flex items-center justify-center p-4">
          <div
            className={`border-2 rounded-3xl max-w-lg w-full overflow-hidden shadow-2xl ${
              isDark ? 'bg-slate-900 border-slate-700' : 'bg-white border-slate-300'
            }`}
          >
            <div
              className={`px-6 py-4 border-b-2 flex items-center justify-between ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <div className="flex items-center gap-2">
                <ClipboardList className="w-5 h-5 text-orange-500" />
                <h3 className={`text-base font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  Paste Picklist Codes
                </h3>
              </div>
              <button
                onClick={() => setShowPasteModal(false)}
                className="text-slate-400 hover:text-slate-600 dark:hover:text-white"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-6 space-y-3">
              <p className={`text-xs font-medium ${isDark ? 'text-slate-300' : 'text-slate-600'}`}>
                Paste your Picklist codes from Excel, email, or ERP below (one per line, comma or space separated):
              </p>

              <textarea
                rows={7}
                value={pasteText}
                onChange={(e) => setPasteText(e.target.value)}
                placeholder={`PK1637-CP\nPK1638-CP\nPK1639-DZ\nPK1640-CP`}
                className={`w-full p-3.5 rounded-2xl border-2 font-mono text-xs font-bold focus:outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20 uppercase ${
                  isDark
                    ? 'bg-slate-950 border-slate-800 text-white placeholder-slate-600'
                    : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
                }`}
              />

              <div className="flex items-center justify-between text-[11px] font-medium text-slate-500">
                <span>Blank lines and "TOTAL" rows will be skipped automatically.</span>
                <span className="font-mono font-bold text-orange-500">
                  {pasteText.split(/[\r\n,;\t]+/).filter((s) => s.trim().length > 0 && s.trim().toUpperCase() !== 'TOTAL').length} codes detected
                </span>
              </div>
            </div>

            <div
              className={`px-6 py-4 border-t-2 flex items-center justify-between gap-3 ${
                isDark ? 'bg-slate-950 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <button
                onClick={() => {
                  setPasteText('');
                  setShowPasteModal(false);
                }}
                className={`px-4 py-2 rounded-xl text-xs font-extrabold cursor-pointer border-2 transition active:scale-95 ${
                  isDark
                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                    : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700 shadow-xs'
                }`}
              >
                Cancel
              </button>

              <div className="flex items-center gap-2">
                <button
                  onClick={() => handleApplyPastedCodes('replace')}
                  className={`px-4 py-2 rounded-xl text-xs font-black cursor-pointer border-2 transition active:scale-95 ${
                    isDark
                      ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-orange-300'
                      : 'bg-white hover:bg-orange-50 border-orange-300 text-orange-700 shadow-xs'
                  }`}
                >
                  Replace Queue
                </button>

                <button
                  onClick={() => handleApplyPastedCodes('append')}
                  className="px-5 py-2 rounded-xl bg-gradient-to-r from-orange-500 to-amber-500 hover:from-orange-600 hover:to-amber-600 active:scale-95 text-slate-950 font-black text-xs cursor-pointer shadow-md"
                >
                  Append to Queue
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* =================================================================
          MODAL 5: OUTLOOK EMAIL DRAFT (.EML) CONFIGURATION & EXPORT
          ================================================================= */}
      <EcomEmailModal
        isOpen={showEcomEmailModal}
        onClose={() => setShowEcomEmailModal(false)}
        workbook={workbook}
        isDark={isDark}
        onNotify={notify}
      />
    </div>
  );
}

// ==============================================================================
// HELPER COMPONENT: SHEET TABLE VIEWER
// ==============================================================================
function renderActiveSheetTable(
  sheet: SheetTabName,
  wb: WorkbookState,
  search: string,
  isDark: boolean
) {
  const q = search.trim().toLowerCase();

  if (sheet === 'Summary') {
    const filtered = q
      ? wb.summary.filter((r) => r.values.some((v) => String(v).toLowerCase().includes(q)))
      : wb.summary;
    return (
      <table className="w-full border-collapse text-xs">
        <thead
          className={`sticky top-0 z-10 border-b-2 ${
            isDark
              ? 'bg-slate-950 text-slate-300 border-slate-800'
              : 'bg-slate-100 text-slate-800 border-slate-300'
          }`}
        >
          <tr>
            <th
              className={`px-2.5 py-2.5 text-center w-10 border-r font-black ${
                isDark ? 'border-slate-800' : 'border-slate-300'
              }`}
            >
              #
            </th>
            {SUMMARY_HEADERS.map((h, i) => (
              <th
                key={i}
                className={`px-3 py-2.5 whitespace-nowrap text-left border-r font-black ${
                  isDark ? 'border-slate-800' : 'border-slate-300'
                }`}
              >
                <div className="text-[10px] font-mono text-indigo-600 font-bold">{indexToColLetter(i)}</div>
                {h}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {filtered.map((row, rIdx) => (
            <tr
              key={rIdx}
              className={
                row.highlightType === 'no_stock'
                  ? 'bg-rose-100 text-rose-950 dark:bg-rose-950/50 dark:text-rose-100 border-b border-rose-300 dark:border-rose-900/50'
                  : row.highlightType === 'partial_stock'
                  ? 'bg-purple-100 text-purple-950 dark:bg-purple-950/50 dark:text-purple-100 border-b border-purple-300 dark:border-purple-900/50'
                  : isDark
                  ? 'border-b border-slate-800/70 hover:bg-slate-800/40 text-slate-200'
                  : 'border-b border-slate-200 hover:bg-amber-50/40 text-slate-800'
              }
            >
              <td
                className={`px-2 py-1.5 text-center font-mono text-[11px] border-r font-bold ${
                  isDark
                    ? 'border-slate-800 text-slate-500'
                    : 'border-slate-200 text-slate-400 bg-slate-50'
                }`}
              >
                {rIdx + 2}
              </td>
              {row.values.map((val, cIdx) => (
                <td
                  key={cIdx}
                  className={`px-3 py-1.5 font-mono whitespace-nowrap border-r ${
                    isDark ? 'border-slate-800/70' : 'border-slate-200'
                  } ${
                    cIdx === 8
                      ? row.status === 'OK'
                        ? 'text-emerald-700 dark:text-emerald-400 font-black'
                        : 'text-rose-700 dark:text-rose-400 font-black'
                      : ''
                  }`}
                >
                  {cIdx === 8 ? (
                    <span
                      className={`inline-block px-2.5 py-0.5 rounded-full text-[11px] font-black ${
                        row.status === 'OK'
                          ? 'bg-emerald-100 text-emerald-800 border border-emerald-300 dark:bg-emerald-500/20 dark:text-emerald-300 dark:border-emerald-500/40'
                          : 'bg-rose-100 text-rose-800 border border-rose-300 dark:bg-rose-500/20 dark:text-rose-300 dark:border-rose-500/40'
                      }`}
                    >
                      {val}
                    </span>
                  ) : (
                    val
                  )}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    );
  }

  if (sheet === 'QR Print') {
    const filtered = q
      ? wb.qrPrint.filter((r) => r.values.some((v) => String(v).toLowerCase().includes(q)))
      : wb.qrPrint;
    return (
      <table className="w-full border-collapse text-xs">
        <thead
          className={`sticky top-0 z-10 border-b-2 ${
            isDark
              ? 'bg-slate-950 text-slate-300 border-slate-800'
              : 'bg-slate-100 text-slate-800 border-slate-300'
          }`}
        >
          <tr>
            <th
              className={`px-2.5 py-2.5 text-center w-10 border-r font-black ${
                isDark ? 'border-slate-800' : 'border-slate-300'
              }`}
            >
              #
            </th>
            {QR_PRINT_HEADERS.map((h, i) => (
              <th
                key={i}
                className={`px-3 py-2.5 whitespace-nowrap text-left border-r font-black ${
                  isDark ? 'border-slate-800' : 'border-slate-300'
                }`}
              >
                <div className="text-[10px] font-mono text-indigo-600 font-bold">{indexToColLetter(i)}</div>
                {h}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {filtered.map((row, rIdx) => (
            <tr
              key={rIdx}
              className={
                row.isFreeIssue
                  ? 'bg-amber-100 text-amber-950 dark:bg-amber-950/40 dark:text-amber-200 border-b border-amber-300 dark:border-amber-900/40'
                  : isDark
                  ? 'border-b border-slate-800/70 hover:bg-slate-800/40 text-slate-200'
                  : 'border-b border-slate-200 hover:bg-slate-50 text-slate-800'
              }
            >
              <td
                className={`px-2 py-1.5 text-center font-mono text-[11px] border-r font-bold ${
                  isDark
                    ? 'border-slate-800 text-slate-500'
                    : 'border-slate-200 text-slate-400 bg-slate-50'
                }`}
              >
                {rIdx + 2}
              </td>
              {row.values.map((val, cIdx) => (
                <td
                  key={cIdx}
                  className={`px-3 py-1.5 font-mono whitespace-nowrap border-r ${
                    isDark ? 'border-slate-800/70' : 'border-slate-200'
                  }`}
                >
                  {val}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    );
  }

  if (sheet === 'OutBound Detail') {
    const filtered = q
      ? wb.outboundDetail.filter((r) => r.values.some((v) => v != null && String(v).toLowerCase().includes(q)))
      : wb.outboundDetail;
    return (
      <table className="w-full border-collapse text-xs">
        <thead
          className={`sticky top-0 z-10 border-b-2 ${
            isDark
              ? 'bg-slate-950 text-slate-300 border-slate-800'
              : 'bg-slate-100 text-slate-800 border-slate-300'
          }`}
        >
          <tr>
            <th
              className={`px-2.5 py-2.5 text-center w-10 border-r font-black ${
                isDark ? 'border-slate-800' : 'border-slate-300'
              }`}
            >
              #
            </th>
            {OUTBOUND_DETAIL_HEADERS.map((h, i) => (
              <th
                key={i}
                className={`px-3 py-2.5 whitespace-nowrap text-left border-r font-black ${
                  isDark ? 'border-slate-800' : 'border-slate-300'
                }`}
              >
                <div className="text-[10px] font-mono text-indigo-600 font-bold">{indexToColLetter(i)}</div>
                {h}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {filtered.map((row, rIdx) => (
            <tr
              key={rIdx}
              className={
                row.isFreeIssue
                  ? 'bg-orange-100 text-orange-950 dark:bg-orange-950/50 dark:text-orange-200 border-b border-orange-300 dark:border-orange-900/40'
                  : isDark
                  ? 'border-b border-slate-800/70 hover:bg-slate-800/40 text-slate-200'
                  : 'border-b border-slate-200 hover:bg-slate-50 text-slate-800'
              }
            >
              <td
                className={`px-2 py-1.5 text-center font-mono text-[11px] border-r font-bold ${
                  isDark
                    ? 'border-slate-800 text-slate-500'
                    : 'border-slate-200 text-slate-400 bg-slate-50'
                }`}
              >
                {rIdx + 2}
              </td>
              {row.values.map((val, cIdx) => (
                <td
                  key={cIdx}
                  className={`px-3 py-1.5 font-mono whitespace-nowrap border-r ${
                    isDark ? 'border-slate-800/70' : 'border-slate-200'
                  }`}
                >
                  {val}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    );
  }

  if (sheet === 'OutBound MASTER') {
    const filtered = q
      ? wb.outboundMaster.filter((r) => r.some((v) => v != null && String(v).toLowerCase().includes(q)))
      : wb.outboundMaster;
    return (
      <table className="w-full border-collapse text-xs">
        <thead
          className={`sticky top-0 z-10 border-b-2 ${
            isDark
              ? 'bg-slate-950 text-slate-300 border-slate-800'
              : 'bg-slate-100 text-slate-800 border-slate-300'
          }`}
        >
          <tr>
            <th
              className={`px-2.5 py-2.5 text-center w-10 border-r font-black ${
                isDark ? 'border-slate-800' : 'border-slate-300'
              }`}
            >
              #
            </th>
            {OUTBOUND_MASTER_HEADERS.map((h, i) => (
              <th
                key={i}
                className={`px-3 py-2.5 whitespace-nowrap text-left border-r font-black ${
                  isDark ? 'border-slate-800' : 'border-slate-300'
                }`}
              >
                <div className="text-[10px] font-mono text-indigo-600 font-bold">{indexToColLetter(i)}</div>
                {h}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {filtered.map((row, rIdx) => (
            <tr
              key={rIdx}
              className={`border-b ${
                isDark
                  ? 'border-slate-800/70 hover:bg-slate-800/40 text-slate-200'
                  : 'border-slate-200 hover:bg-slate-50 text-slate-800'
              }`}
            >
              <td
                className={`px-2 py-1.5 text-center font-mono text-[11px] border-r font-bold ${
                  isDark
                    ? 'border-slate-800 text-slate-500'
                    : 'border-slate-200 text-slate-400 bg-slate-50'
                }`}
              >
                {rIdx + 2}
              </td>
              {row.map((val, cIdx) => (
                <td
                  key={cIdx}
                  className={`px-3 py-1.5 font-mono whitespace-nowrap border-r ${
                    isDark ? 'border-slate-800/70' : 'border-slate-200'
                  }`}
                >
                  {val}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    );
  }

  const sheetMap: Record<string, string[][]> = {
    'Customer Order': wb.customerOrder,
    AWB: wb.awb,
    MRN: wb.mrn,
    'Free Issue': wb.freeIssue,
    Inventory: wb.inventory,
    MRP: wb.mrp,
  };
  const rows = sheetMap[sheet] || [];
  if (rows.length === 0) {
    return (
      <div className="text-center py-12 text-xs font-semibold text-slate-500">
        No data in <strong>{sheet}</strong> sheet yet.
      </div>
    );
  }

  const dataRows = q
    ? rows.slice(1).filter((r) => r.some((c) => String(c).toLowerCase().includes(q)))
    : rows.slice(1);
  const previewRows = dataRows.slice(0, 400);
  const maxCols = Math.max(...rows.slice(0, 50).map((r) => r.length), 1);

  return (
    <div>
      {dataRows.length > 400 && (
        <div
          className={`px-5 py-2.5 border-b-2 text-xs font-bold ${
            isDark
              ? 'bg-indigo-950/60 text-indigo-200 border-slate-800'
              : 'bg-indigo-50 text-indigo-900 border-slate-200'
          }`}
        >
          Showing first 400 of {dataRows.length.toLocaleString()} matching rows (use the search box to filter any SKU/GTIN/Order).
        </div>
      )}
      <table className="w-full border-collapse text-xs">
        <thead
          className={`sticky top-0 z-10 border-b-2 ${
            isDark
              ? 'bg-slate-950 text-slate-300 border-slate-800'
              : 'bg-slate-100 text-slate-800 border-slate-300'
          }`}
        >
          <tr>
            <th
              className={`px-2.5 py-2.5 text-center w-10 border-r font-black ${
                isDark ? 'border-slate-800' : 'border-slate-300'
              }`}
            >
              #
            </th>
            {Array.from({ length: maxCols }).map((_, cIdx) => (
              <th
                key={cIdx}
                className={`px-3 py-2.5 whitespace-nowrap text-left border-r font-black ${
                  isDark ? 'border-slate-800' : 'border-slate-300'
                }`}
              >
                <div className="text-[10px] font-mono text-indigo-600 font-bold">
                  {indexToColLetter(cIdx)}
                </div>
                {rows[0]?.[cIdx] || ''}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {previewRows.map((r, rIdx) => (
            <tr
              key={rIdx}
              className={`border-b ${
                isDark
                  ? 'border-slate-800/70 hover:bg-slate-800/40 text-slate-200'
                  : 'border-slate-200 hover:bg-slate-50 text-slate-800'
              }`}
            >
              <td
                className={`px-2 py-1.5 text-center font-mono text-[11px] border-r font-bold ${
                  isDark
                    ? 'border-slate-800 text-slate-500'
                    : 'border-slate-200 text-slate-400 bg-slate-50'
                }`}
              >
                {rIdx + 2}
              </td>
              {Array.from({ length: maxCols }).map((_, cIdx) => (
                <td
                  key={cIdx}
                  className={`px-3 py-1.5 font-mono whitespace-nowrap border-r ${
                    isDark ? 'border-slate-800/70' : 'border-slate-200'
                  }`}
                >
                  {r[cIdx] || ''}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
export default App;
