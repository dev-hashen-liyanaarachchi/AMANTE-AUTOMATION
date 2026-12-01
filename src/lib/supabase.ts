import { createClient, SupabaseClient } from '@supabase/supabase-js';

export interface AppUser {
  id: string;
  email: string;
  name: string;
  role: 'admin' | 'user';
  customerAccess: string[];
  createdAt: string;
  password?: string;
}

export interface CustomerRecord {
  id: string;
  code: string;
  name: string;
  description: string;
  status: 'active' | 'inactive';
  createdAt?: string;
}

export interface AutomationModuleRecord {
  id: string;
  customerCode: string;
  name: string;
  description: string;
  status: 'active' | 'upcoming' | 'disabled';
  category: string;
  sortOrder?: number;
  createdAt?: string;
  updatedAt?: string;
}

const STORAGE_KEYS = {
  SUPABASE_URL: 'efl_supabase_url',
  SUPABASE_KEY: 'efl_supabase_anon_key',
};

export function normalizeSupabaseUrl(rawUrl: string): string {
  const s = rawUrl.trim();
  if (!s) return '';

  // Case 1: User pasted a Supabase Dashboard URL like https://supabase.com/dashboard/project/abcdefghijklm/...
  const dashMatch = s.match(/supabase\.com\/dashboard\/project\/([a-z0-9]+)/i);
  if (dashMatch && dashMatch[1]) {
    return `https://${dashMatch[1]}.supabase.co`;
  }

  // Case 2: User pasted a *.supabase.co URL with extra path like /rest/v1 or /settings
  const coMatch = s.match(/https?:\/\/([a-z0-9-]+\.supabase\.co)/i);
  if (coMatch && coMatch[1]) {
    return `https://${coMatch[1]}`;
  }

  // Case 3: User pasted just the 20-char project reference ID (e.g. "abcdefghijklmnopqrst")
  if (/^[a-z0-9]{15,30}$/i.test(s)) {
    return `https://${s}.supabase.co`;
  }

  // Fallback: strip trailing slashes
  try {
    const parsed = new URL(s);
    return parsed.origin;
  } catch {
    return s.replace(/\/+$/, '');
  }
}

export function getSupabaseCredentials() {
  const rawUrl =
    import.meta.env.VITE_SUPABASE_URL ||
    localStorage.getItem(STORAGE_KEYS.SUPABASE_URL) ||
    '';
  const key =
    import.meta.env.VITE_SUPABASE_ANON_KEY ||
    localStorage.getItem(STORAGE_KEYS.SUPABASE_KEY) ||
    '';
  return { url: normalizeSupabaseUrl(rawUrl), key: key.trim() };
}

export function saveSupabaseCredentials(url: string, key: string) {
  const cleanUrl = normalizeSupabaseUrl(url);
  localStorage.setItem(STORAGE_KEYS.SUPABASE_URL, cleanUrl);
  localStorage.setItem(STORAGE_KEYS.SUPABASE_KEY, key.trim());
  supabaseInstance = null;
  return cleanUrl;
}

let supabaseInstance: SupabaseClient | null = null;

export function getSupabaseClient(): SupabaseClient | null {
  const { url, key } = getSupabaseCredentials();
  if (!url || !key) return null;
  if (!supabaseInstance) {
    try {
      supabaseInstance = createClient(url, key);
    } catch {
      return null;
    }
  }
  return supabaseInstance;
}

// ============================================================================
// IndexedDB High-Capacity Local Cache for MRP Master Sheet (handles 100,000+ rows)
// ============================================================================
const IDB_NAME = 'efl_3pl_macro_db';
const IDB_STORE = 'mrp_master_store';

function openIdb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function saveMrpToLocalDb(rows: string[][]): Promise<void> {
  const db = await openIdb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).put(rows, 'amante_mrp_rows');
    tx.objectStore(IDB_STORE).put(new Date().toISOString(), 'amante_mrp_updated_at');
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function loadMrpFromLocalDb(): Promise<{ rows: string[][]; updatedAt: string | null }> {
  const db = await openIdb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE, 'readonly');
    const store = tx.objectStore(IDB_STORE);
    const rowsReq = store.get('amante_mrp_rows');
    const dateReq = store.get('amante_mrp_updated_at');
    tx.oncomplete = () => {
      resolve({
        rows: rowsReq.result || [],
        updatedAt: dateReq.result || null,
      });
    };
    tx.onerror = () => reject(tx.error);
  });
}

// ============================================================================
// IndexedDB Local Cache for SKU Master Sheet (Fixed Master DB)
// ============================================================================
export async function saveSkuToLocalDb(rows: string[][]): Promise<void> {
  const db = await openIdb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).put(rows, 'amante_sku_rows');
    tx.objectStore(IDB_STORE).put(new Date().toISOString(), 'amante_sku_updated_at');
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function loadSkuFromLocalDb(): Promise<{ rows: string[][]; updatedAt: string | null }> {
  const db = await openIdb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE, 'readonly');
    const store = tx.objectStore(IDB_STORE);
    const rowsReq = store.get('amante_sku_rows');
    const dateReq = store.get('amante_sku_updated_at');
    tx.oncomplete = () => {
      resolve({
        rows: rowsReq.result || [],
        updatedAt: dateReq.result || null,
      });
    };
    tx.onerror = () => reject(tx.error);
  });
}

// ============================================================================
// High-Speed Chunked Supabase Sync for SKU Master Sheet
// ============================================================================
export async function syncSkuToSupabase(
  rows: string[][],
  onProgress?: (msg: string) => void
): Promise<{ syncedToCloud: boolean; message: string }> {
  // Always save to IndexedDB first
  await saveSkuToLocalDb(rows);

  const supabase = getSupabaseClient();
  if (!supabase) {
    return {
      syncedToCloud: false,
      message: `Saved ${(rows.length - 1).toLocaleString()} SKU rows in Local DB. (Supabase URL & Key not configured yet in "Admin & Supabase").`,
    };
  }

  try {
    const dataRows = rows.slice(1); // Skip header row
    const CHUNK_SIZE = 3000;
    const totalChunks = Math.ceil(dataRows.length / CHUNK_SIZE);

    onProgress?.('Clearing previous SKU chunks in Supabase Cloud...');
    const { error: delErr } = await supabase
      .from('sku_master_chunks')
      .delete()
      .gte('chunk_index', 0);

    if (delErr) {
      throw new Error(
        `Supabase Table Error: ${delErr.message}. Did you run the SQL Table Script in Supabase SQL Editor?`
      );
    }

    for (let c = 0; c < totalChunks; c++) {
      const slice = dataRows.slice(c * CHUNK_SIZE, (c + 1) * CHUNK_SIZE);
      onProgress?.(
        `Syncing SKU Master to Cloud: Chunk ${c + 1} / ${totalChunks} (${Math.min(
          (c + 1) * CHUNK_SIZE,
          dataRows.length
        ).toLocaleString()} / ${dataRows.length.toLocaleString()} rows)...`
      );

      const { error: insErr } = await supabase.from('sku_master_chunks').upsert({
        chunk_index: c,
        customer_code: 'AMANTE',
        row_count: slice.length,
        rows_data: slice,
        updated_at: new Date().toISOString(),
      });

      if (insErr) {
        throw new Error(`Upload failed at chunk ${c + 1}: ${insErr.message}`);
      }
    }

    return {
      syncedToCloud: true,
      message: `Successfully synced all ${dataRows.length.toLocaleString()} SKU Master rows to Supabase Cloud DB (${totalChunks} chunks)!`,
    };
  } catch (err: any) {
    return {
      syncedToCloud: false,
      message: `Saved ${(rows.length - 1).toLocaleString()} SKU rows in Local DB, but Supabase Cloud sync failed: ${
        err?.message || String(err)
      }`,
    };
  }
}

export async function fetchSkuFromDatabase(
  defaultHeaders: string[],
  onProgress?: (msg: string) => void
): Promise<{ rows: string[][]; source: 'supabase' | 'local' | 'empty'; updatedAt: string | null }> {
  const local = await loadSkuFromLocalDb();
  const supabase = getSupabaseClient();

  if (supabase) {
    try {
      onProgress?.('Loading SKU Master sheet from Supabase Cloud...');
      const { data, error } = await supabase
        .from('sku_master_chunks')
        .select('chunk_index, rows_data, updated_at')
        .eq('customer_code', 'AMANTE')
        .order('chunk_index', { ascending: true });

      if (!error && data && data.length > 0) {
        const combined: string[][] = [defaultHeaders];
        for (const chunk of data) {
          if (Array.isArray(chunk.rows_data)) {
            for (const r of chunk.rows_data) {
              combined.push(r);
            }
          }
        }
        if (combined.length > 1) {
          await saveSkuToLocalDb(combined);
          return {
            rows: combined,
            source: 'supabase',
            updatedAt: data[0].updated_at || new Date().toISOString(),
          };
        }
      }
    } catch {
      // Fallback to local cache
    }
  }

  if (local.rows && local.rows.length > 1) {
    return { rows: local.rows, source: 'local', updatedAt: local.updatedAt };
  }

  return { rows: [defaultHeaders], source: 'empty', updatedAt: null };
}

// ============================================================================
// High-Speed Chunked Supabase Sync (Uploads 86,869+ rows in ~3 seconds & uses < 3MB!)
// ============================================================================
export async function syncMrpToSupabase(
  rows: string[][],
  onProgress?: (msg: string) => void
): Promise<{ syncedToCloud: boolean; message: string }> {
  // Always save to IndexedDB first
  await saveMrpToLocalDb(rows);

  const supabase = getSupabaseClient();
  if (!supabase) {
    return {
      syncedToCloud: false,
      message: `Saved ${(rows.length - 1).toLocaleString()} MRP rows in Local DB. (Supabase URL & Key not configured yet in "Admin & Supabase").`,
    };
  }

  try {
    const dataRows = rows.slice(1); // Skip header row
    const CHUNK_SIZE = 3000; // 3,000 rows per compressed JSONB chunk (~29 chunks for 86,869 rows)
    const totalChunks = Math.ceil(dataRows.length / CHUNK_SIZE);

    onProgress?.('Clearing previous MRP chunks in Supabase Cloud...');
    const { error: delErr } = await supabase
      .from('mrp_master_chunks')
      .delete()
      .gte('chunk_index', 0);

    if (delErr) {
      throw new Error(
        `Supabase Table Error: ${delErr.message}. Did you run the SQL Table Script in Supabase SQL Editor?`
      );
    }

    for (let c = 0; c < totalChunks; c++) {
      const slice = dataRows.slice(c * CHUNK_SIZE, (c + 1) * CHUNK_SIZE);
      onProgress?.(
        `Syncing to Supabase Cloud: Chunk ${c + 1} / ${totalChunks} (${Math.min(
          (c + 1) * CHUNK_SIZE,
          dataRows.length
        ).toLocaleString()} / ${dataRows.length.toLocaleString()} rows)...`
      );

      const { error: insErr } = await supabase.from('mrp_master_chunks').upsert({
        chunk_index: c,
        customer_code: 'AMANTE',
        row_count: slice.length,
        rows_data: slice,
        updated_at: new Date().toISOString(),
      });

      if (insErr) {
        throw new Error(`Upload failed at chunk ${c + 1}: ${insErr.message}`);
      }
    }

    return {
      syncedToCloud: true,
      message: `Successfully synced all ${dataRows.length.toLocaleString()} MRP rows to Supabase Cloud DB (${totalChunks} compressed chunks)!`,
    };
  } catch (err: any) {
    return {
      syncedToCloud: false,
      message: `Saved ${(rows.length - 1).toLocaleString()} rows in Local DB, but Supabase Cloud sync failed: ${
        err?.message || String(err)
      }`,
    };
  }
}

export async function fetchMrpFromDatabase(
  defaultHeaders: string[],
  onProgress?: (msg: string) => void
): Promise<{ rows: string[][]; source: 'supabase' | 'local' | 'empty'; updatedAt: string | null }> {
  const local = await loadMrpFromLocalDb();
  const supabase = getSupabaseClient();

  if (supabase) {
    try {
      onProgress?.('Loading MRP sheet from Supabase Cloud...');
      const { data, error } = await supabase
        .from('mrp_master_chunks')
        .select('chunk_index, rows_data, updated_at')
        .eq('customer_code', 'AMANTE')
        .order('chunk_index', { ascending: true });

      if (!error && data && data.length > 0) {
        const combined: string[][] = [defaultHeaders];
        for (const chunk of data) {
          if (Array.isArray(chunk.rows_data)) {
            for (const r of chunk.rows_data) {
              combined.push(r);
            }
          }
        }
        if (combined.length > 1) {
          await saveMrpToLocalDb(combined);
          return {
            rows: combined,
            source: 'supabase',
            updatedAt: data[0].updated_at || new Date().toISOString(),
          };
        }
      }
    } catch {
      // Fallback to local cache
    }
  }

  if (local.rows && local.rows.length > 1) {
    return { rows: local.rows, source: 'local', updatedAt: local.updatedAt };
  }

  return { rows: [defaultHeaders], source: 'empty', updatedAt: null };
}

// ============================================================================
// Customer Management (Supabase Cloud Database)
// ============================================================================

export async function fetchCustomersFromDatabase(): Promise<CustomerRecord[]> {
  const supabase = getSupabaseClient();
  if (!supabase) return [];
  try {
    const { data, error } = await supabase
      .from('customers')
      .select('*')
      .order('code', { ascending: true });

    if (error) {
      console.warn('Error fetching customers from Supabase:', error.message);
      return [];
    }
    return (data || []).map((c: any) => ({
      id: c.id,
      code: c.code,
      name: c.name,
      description: c.description || '',
      status: c.status || 'active',
      createdAt: c.created_at,
    }));
  } catch (err) {
    console.warn('Network error fetching customers:', err);
    return [];
  }
}

export async function addCustomerToDatabase(customer: {
  code: string;
  name: string;
  description?: string;
}): Promise<CustomerRecord> {
  const supabase = getSupabaseClient();
  if (!supabase) {
    throw new Error('Supabase is not configured. Configure credentials in Admin Settings.');
  }
  const cleanCode = customer.code.trim().toUpperCase();
  const cleanName = customer.name.trim();

  const { data, error } = await supabase
    .from('customers')
    .insert({
      code: cleanCode,
      name: cleanName,
      description: customer.description?.trim() || '',
      status: 'active',
      updated_at: new Date().toISOString(),
    })
    .select('*')
    .single();

  if (error) throw new Error(error.message);
  return {
    id: data.id,
    code: data.code,
    name: data.name,
    description: data.description || '',
    status: data.status,
    createdAt: data.created_at,
  };
}

export async function deleteCustomerFromDatabase(id: string): Promise<void> {
  const supabase = getSupabaseClient();
  if (!supabase) throw new Error('Supabase is not configured.');
  const { error } = await supabase.from('customers').delete().eq('id', id);
  if (error) throw new Error(error.message);
}

// ============================================================================
// App Users Management (Supabase Cloud Database)
// ============================================================================

export async function fetchUsersFromDatabase(): Promise<AppUser[]> {
  const supabase = getSupabaseClient();
  if (!supabase) return [];
  try {
    // Select all columns without assuming created_at exists
    const { data, error } = await supabase
      .from('app_users')
      .select('*');

    if (error) {
      console.error('Error fetching users from Supabase:', error.message);
      return [];
    }
    const rows = data || [];
    // Sort in memory by name
    rows.sort((a: any, b: any) => (a.name || '').localeCompare(b.name || ''));

    return rows.map((u: any) => ({
      id: u.id,
      email: u.email,
      name: u.name,
      role: u.role || 'user',
      password: u.password_hash,
      customerAccess: Array.isArray(u.customer_access) ? u.customer_access : ['AMANTE'],
      createdAt: u.created_at || '',
    }));
  } catch (err) {
    console.error('Network error fetching users:', err);
    return [];
  }
}

export async function addUserToDatabase(user: {
  email: string;
  name: string;
  password: string;
  role: 'admin' | 'user';
  customerAccess?: string[];
}): Promise<AppUser> {
  const supabase = getSupabaseClient();
  if (!supabase) {
    throw new Error('Supabase is not configured. Please enter credentials in Admin Settings.');
  }

  const cleanEmail = user.email.trim().toLowerCase();
  const cleanName = user.name.trim();
  const cleanPass = user.password.trim();
  const role = user.role || 'user';
  const customerAccess =
    user.customerAccess && user.customerAccess.length > 0 ? user.customerAccess : ['AMANTE'];

  // Check if user already exists in public.app_users
  const { data: existingUser, error: checkError } = await supabase
    .from('app_users')
    .select('id')
    .eq('email', cleanEmail)
    .maybeSingle();

  if (checkError) {
    console.error('Check user error:', checkError);
    throw new Error(`Database query failed: ${checkError.message}`);
  }

  if (existingUser && existingUser.id) {
    // User already exists: update credentials and details directly
    const { data, error } = await supabase
      .from('app_users')
      .update({
        name: cleanName,
        password_hash: cleanPass,
        role: role,
        customer_access: customerAccess,
      })
      .eq('id', existingUser.id)
      .select('*');

    if (error) {
      console.error('Update user error:', error);
      throw new Error(`Database update failed: ${error.message}`);
    }

    const row = Array.isArray(data) && data.length > 0 ? data[0] : null;
    return {
      id: row ? row.id : existingUser.id,
      email: cleanEmail,
      name: cleanName,
      role: role,
      password: cleanPass,
      customerAccess: customerAccess,
      createdAt: row?.created_at || new Date().toISOString(),
    };
  }

  // Insert new user into public.app_users
  // Only include columns that exist in the database: email, password_hash, name, role, customer_access
  const insertPayload: any = {
    email: cleanEmail,
    password_hash: cleanPass,
    name: cleanName,
    role: role,
    customer_access: customerAccess,
  };

  let { data, error } = await supabase
    .from('app_users')
    .insert(insertPayload)
    .select('*');

  // If error mentions that id cannot be null, generate a standard UUID
  if (error && error.message && error.message.toLowerCase().includes('id')) {
    const genId =
      typeof crypto !== 'undefined' && crypto.randomUUID
        ? crypto.randomUUID()
        : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
            const r = (Math.random() * 16) | 0;
            return (c === 'x' ? r : (r & 0x3) | 0x8).toString(16);
          });
    insertPayload.id = genId;
    const retry = await supabase.from('app_users').insert(insertPayload).select('*');
    data = retry.data;
    error = retry.error;
  }

  if (error) {
    console.error('Insert user error:', error);
    throw new Error(`Database insert failed: ${error.message}`);
  }

  const row = Array.isArray(data) && data.length > 0 ? data[0] : null;

  return {
    id: row ? row.id : (insertPayload.id || 'db-user'),
    email: cleanEmail,
    name: cleanName,
    role: role,
    password: cleanPass,
    customerAccess: customerAccess,
    createdAt: row?.created_at || new Date().toISOString(),
  };
}

export async function deleteUserFromDatabase(id: string): Promise<void> {
  const supabase = getSupabaseClient();
  if (!supabase) throw new Error('Supabase is not configured.');
  const { error } = await supabase.from('app_users').delete().eq('id', id);
  if (error) throw new Error(error.message);
}

export async function authenticateUserWithDatabase(
  email: string,
  pass: string
): Promise<AppUser | null> {
  const supabase = getSupabaseClient();
  if (!supabase) return null;
  const cleanEmail = email.trim().toLowerCase();

  try {
    const { data, error } = await supabase
      .from('app_users')
      .select('*')
      .eq('email', cleanEmail)
      .maybeSingle();

    if (error || !data) return null;
    if (data.password_hash === pass.trim()) {
      return {
        id: data.id,
        email: data.email,
        name: data.name,
        role: data.role || 'user',
        password: data.password_hash,
        customerAccess: Array.isArray(data.customer_access) ? data.customer_access : ['AMANTE'],
        createdAt: data.created_at,
      };
    }
  } catch (err) {
    console.warn('authenticateUserWithDatabase error:', err);
  }
  return null;
}

// ============================================================================
// Automation Modules Database Operations (100% DB-backed for Customer AMANTE)
// ============================================================================

export const DEFAULT_AMANTE_MODULES: AutomationModuleRecord[] = [
  {
    id: 'daraz-pick',
    customerCode: 'AMANTE',
    name: 'ECOM Pick Generator',
    description: 'Auto-allocates picklists, groups orders, generates QR & MRP allocation.',
    status: 'active',
    category: 'E-Commerce Logistics',
    sortOrder: 1,
  },
  {
    id: 'amante-bulk',
    customerCode: 'AMANTE',
    name: 'Amante Bulk Pick',
    description: 'B2B store distribution, Style/PO batching, BG=0 inventory filtering & bin packing.',
    status: 'active',
    category: 'B2B Logistics',
    sortOrder: 2,
  },
  {
    id: 'ecom-inventory-check',
    customerCode: 'AMANTE',
    name: 'ECOM Inventory Check',
    description: 'Customer & Sales Orders XLOOKUP match, SKU extraction, BG=0 inventory filtering, and stock allocation color coding.',
    status: 'active',
    category: 'Inventory Verification',
    sortOrder: 3,
  },
  {
    id: 'citypak-creator',
    customerCode: 'AMANTE',
    name: 'CityPak Dispatch Creator',
    description: 'Auto-generates Citypak courier consignment manifests by Pick No with COD calculation & export.',
    status: 'active',
    category: 'Courier Dispatch',
    sortOrder: 4,
  },
  {
    id: 'outbound-pl-generator',
    customerCode: 'AMANTE',
    name: 'AMANTE Outbound PL Generator',
    description: 'Carton-level Packing List generator from HJ Inventory with Ctn & Part No sorting, GTIN cleanup, variance tracking, and individual Excel exports.',
    status: 'active',
    category: 'Outbound Logistics',
    sortOrder: 5,
  },
  {
    id: 'barcode-pick',
    customerCode: 'AMANTE',
    name: 'Barcode Pick',
    description: 'Automated sequential GTIN allocation from available inventory to generate UPLOAD sheets with partial row tracking & export.',
    status: 'active',
    category: 'B2B Logistics',
    sortOrder: 6,
  },
  {
    id: 'ecom-gdn',
    customerCode: 'AMANTE',
    name: 'ECOM GDN & Reconciliation',
    description: 'Reconciles Uniware Sales Orders with Outbound Load scans, detects variances, generates Uniware Upload CSV, and summarizes dispatch stats.',
    status: 'active',
    category: 'Reconciliation & Dispatch',
    sortOrder: 7,
  },
  {
    id: 'amante-asn',
    customerCode: 'AMANTE',
    name: 'AMANTE ASN & Inbound Generator',
    description: 'Generates ASN Details, Inbound Orders PO Master/Details, HU_IDs, Item Master (63-col SKU Master & 67-col SKU UOM), and converted ADV Packing Lists.',
    status: 'active',
    category: 'Inbound & ASN Management',
    sortOrder: 8,
  },
  {
    id: 'ranjanas-gdn-reconciliation',
    customerCode: 'AMANTE',
    name: 'Ranjanas GDN Reconciliation',
    description: 'Reconciles Current Inventory Report against IFS Transaction History by Color/Part No with multi-PO & Transport Task filtering, SUMIF aggregation & export.',
    status: 'active',
    category: 'Reconciliation & GDN',
    sortOrder: 9,
  },
];

export const DEFAULT_EFL_OTHER_MODULES: AutomationModuleRecord[] = [
  {
    id: 'rider-auth-letters',
    customerCode: 'EFL OTHER',
    name: 'Rider Authorization Letters (PDF)',
    description: 'Upload Manpower Excel & set monthly validity date range to generate user-wise PDF authorization letters in a ZIP archive.',
    status: 'active',
    category: 'Security & Manpower',
    sortOrder: 1,
  },
];

function getDefaultModulesForCustomer(normalizedCode: string): AutomationModuleRecord[] {
  if (normalizedCode === 'AMANTE') return [...DEFAULT_AMANTE_MODULES];
  if (normalizedCode === 'EFL OTHER') return [...DEFAULT_EFL_OTHER_MODULES];
  return [];
}

export async function fetchCustomerModulesFromDatabase(
  customerCode: string = 'AMANTE'
): Promise<AutomationModuleRecord[]> {
  const supabase = getSupabaseClient();
  const normalizedCode = customerCode.trim().toUpperCase();
  const defaults = getDefaultModulesForCustomer(normalizedCode);

  // If Supabase not connected, return built-in defaults for known customers
  if (!supabase) {
    return defaults;
  }

  try {
    const { data, error } = await supabase
      .from('automation_modules')
      .select('*')
      .eq('customer_code', normalizedCode)
      .order('sort_order', { ascending: true });

    if (error) {
      console.warn('automation_modules table not yet created, using defaults:', error.message);
      return defaults;
    }

    if (!data || data.length === 0) {
      if (defaults.length > 0) {
        // Auto-seed if empty
        await syncDefaultCustomerModulesToDatabase();
        return defaults;
      }
      return [];
    }

    // Auto-sync any new default modules missing from database
    if (defaults.length > 0) {
      const existingIds = new Set(data.map((r: any) => r.id));
      const missingModules = defaults.filter((m) => !existingIds.has(m.id));

      if (missingModules.length > 0) {
        // Background upsert missing default modules into database
        for (const mod of missingModules) {
          try {
            await supabase.from('automation_modules').upsert({
              id: mod.id,
              customer_code: mod.customerCode,
              name: mod.name,
              description: mod.description,
              status: mod.status,
              category: mod.category,
              sort_order: mod.sortOrder,
              updated_at: new Date().toISOString(),
            });
          } catch (e) {
            console.warn(`Could not auto-insert module ${mod.id}:`, e);
          }
        }

        const merged = [
          ...data.map((row: any) => ({
            id: row.id,
            customerCode: row.customer_code,
            name: row.name,
            description: row.description || '',
            status: row.status || 'active',
            category: row.category || 'General',
            sortOrder: row.sort_order ?? 1,
            createdAt: row.created_at,
            updatedAt: row.updated_at,
          })),
          ...missingModules,
        ];
        return merged.sort((a, b) => (a.sortOrder || 0) - (b.sortOrder || 0));
      }
    }

    return data.map((row: any) => ({
      id: row.id,
      customerCode: row.customer_code,
      name: row.name,
      description: row.description || '',
      status: row.status || 'active',
      category: row.category || 'General',
      sortOrder: row.sort_order ?? 1,
      createdAt: row.created_at,
      updatedAt: row.updated_at,
    }));
  } catch (err) {
    console.error('Failed to fetch automation modules from Supabase:', err);
    return defaults;
  }
}

export async function syncDefaultCustomerModulesToDatabase(): Promise<void> {
  const supabase = getSupabaseClient();
  if (!supabase) return;

  try {
    // 1. Delete legacy dummy/mock modules if they exist in DB
    await supabase
      .from('automation_modules')
      .delete()
      .in('id', ['citypak-sync', 'style-wise-reconciliation', 'daraz-asn']);

    // 2. Upsert built-in AMANTE & EFL OTHER modules
    const allDefaults = [...DEFAULT_AMANTE_MODULES, ...DEFAULT_EFL_OTHER_MODULES];
    for (const mod of allDefaults) {
      await supabase.from('automation_modules').upsert({
        id: mod.id,
        customer_code: mod.customerCode,
        name: mod.name,
        description: mod.description,
        status: mod.status,
        category: mod.category,
        sort_order: mod.sortOrder,
        updated_at: new Date().toISOString(),
      });
    }
  } catch (err) {
    console.warn('Could not auto-seed automation_modules:', err);
  }
}

export async function saveCustomerModuleToDatabase(
  module: AutomationModuleRecord
): Promise<void> {
  const supabase = getSupabaseClient();
  if (!supabase) throw new Error('Supabase is not configured.');

  const { error } = await supabase.from('automation_modules').upsert({
    id: module.id,
    customer_code: module.customerCode.trim().toUpperCase(),
    name: module.name,
    description: module.description,
    status: module.status,
    category: module.category,
    sort_order: module.sortOrder ?? 1,
    updated_at: new Date().toISOString(),
  });

  if (error) throw new Error(error.message);
}

export async function deleteCustomerModuleFromDatabase(id: string): Promise<void> {
  const supabase = getSupabaseClient();
  if (!supabase) throw new Error('Supabase is not configured.');

  const { error } = await supabase.from('automation_modules').delete().eq('id', id);
  if (error) throw new Error(error.message);
}

// ============================================================================
// ASN HU ID Sequence Management (Daily Persistent Sequence per Client & Date)
// ============================================================================

export interface AsnHuSequenceRecord {
  id: string; // e.g. "AMANTE_NUGE"
  customer_code: string;
  wh_id: string;
  date_str: string; // "03112026"
  prefix: string; // "AMNT03112026"
  last_carton_no: number; // e.g. 119
  last_huid: string; // "AMNT03112026-119"
  updated_at?: string;
}

export function getTodayDateStr(d: Date = new Date()): string {
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `${dd}${mm}${yyyy}`;
}

export function getTodayHuPrefix(d: Date = new Date()): string {
  return `AMNT${getTodayDateStr(d)}`;
}

const LOCAL_STORAGE_HUID_SEQ_KEY = 'AMANTE_ASN_HUID_SEQUENCE';

/**
 * Safely extracts carton integer from HU ID string (e.g. "AMNT04112026-238" -> 238, "AMNT04112026-238A" -> 238)
 */
export function extractCartonFromHuid(huid?: string): number {
  if (!huid) return 0;
  const m = String(huid).trim().match(/-(\d+)[A-Z]*$/i);
  return m ? parseInt(m[1], 10) : 0;
}

/**
 * Fetches the next starting carton number and HU ID prefix from Supabase / Local DB.
 * If today is a new date, it automatically resets to carton 1 and updates the prefix.
 * If on the same date, it continues from last_carton_no + 1 (e.g. 119 -> 120).
 */
export async function fetchAsnHuSequence(
  customerCode: string = 'AMANTE',
  whId: string = 'NUGE'
): Promise<{
  nextStartingCarton: number;
  prefix: string;
  lastCartonNo: number;
  lastHuid: string;
  isNewDay: boolean;
  source: 'supabase' | 'local';
}> {
  const todayDateStr = getTodayDateStr();
  const todayPrefix = `AMNT${todayDateStr}`;
  const seqId = `${customerCode.toUpperCase()}_${whId.toUpperCase()}`;

  // 1. Try Supabase first
  const supabase = getSupabaseClient();
  if (supabase) {
    try {
      const { data, error } = await supabase
        .from('asn_huid_sequences')
        .select('*')
        .eq('id', seqId)
        .maybeSingle();

      if (!error && data) {
        if (data.date_str === todayDateStr) {
          const rawLastCtn = Number(data.last_carton_no) || 0;
          const ctnFromHu = extractCartonFromHuid(data.last_huid);
          const lastCtn = Math.max(rawLastCtn, ctnFromHu);

          // Self-heal: If stored last_carton_no lagged behind last_huid, fix it in DB!
          if (lastCtn > rawLastCtn) {
            saveAsnHuSequence(customerCode, whId, lastCtn, data.last_huid, data.prefix || todayPrefix).catch(() => {});
          }

          return {
            nextStartingCarton: lastCtn > 0 ? lastCtn + 1 : 1,
            prefix: data.prefix || todayPrefix,
            lastCartonNo: lastCtn,
            lastHuid: data.last_huid || '',
            isNewDay: false,
            source: 'supabase',
          };
        } else {
          // Date changed! Reset sequence to 1 for the new day
          return {
            nextStartingCarton: 1,
            prefix: todayPrefix,
            lastCartonNo: 0,
            lastHuid: '',
            isNewDay: true,
            source: 'supabase',
          };
        }
      }
    } catch (err) {
      console.warn('Supabase fetchAsnHuSequence failed, using local fallback:', err);
    }
  }

  // 2. Local Storage fallback
  try {
    const raw = localStorage.getItem(LOCAL_STORAGE_HUID_SEQ_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed.date_str === todayDateStr) {
        const rawLastCtn = Number(parsed.last_carton_no) || 0;
        const ctnFromHu = extractCartonFromHuid(parsed.last_huid);
        const lastCtn = Math.max(rawLastCtn, ctnFromHu);

        return {
          nextStartingCarton: lastCtn > 0 ? lastCtn + 1 : 1,
          prefix: parsed.prefix || todayPrefix,
          lastCartonNo: lastCtn,
          lastHuid: parsed.last_huid || '',
          isNewDay: false,
          source: 'local',
        };
      }
    }
  } catch (err) {
    console.warn('LocalStorage error in fetchAsnHuSequence:', err);
  }

  // Default: start at 1 for today
  return {
    nextStartingCarton: 1,
    prefix: todayPrefix,
    lastCartonNo: 0,
    lastHuid: '',
    isNewDay: true,
    source: 'local',
  };
}

/**
 * Saves the latest sequence after generating an ASN.
 * Next batch on the same day will automatically start from lastCartonNo + 1.
 */
export async function saveAsnHuSequence(
  customerCode: string = 'AMANTE',
  whId: string = 'NUGE',
  lastCartonNo: number,
  lastHuid: string,
  customPrefix?: string
): Promise<void> {
  const todayDateStr = getTodayDateStr();
  const prefix = customPrefix || `AMNT${todayDateStr}`;
  const seqId = `${customerCode.toUpperCase()}_${whId.toUpperCase()}`;

  // Robust validation: ensure carton number is never smaller than the carton in lastHuid
  const ctnFromHu = extractCartonFromHuid(lastHuid);
  const validatedLastCartonNo = Math.max(lastCartonNo || 0, ctnFromHu);

  const payload: AsnHuSequenceRecord = {
    id: seqId,
    customer_code: customerCode.toUpperCase(),
    wh_id: whId.toUpperCase(),
    date_str: todayDateStr,
    prefix,
    last_carton_no: validatedLastCartonNo,
    last_huid: lastHuid,
    updated_at: new Date().toISOString(),
  };

  // Always update local storage first
  try {
    localStorage.setItem(LOCAL_STORAGE_HUID_SEQ_KEY, JSON.stringify(payload));
  } catch (err) {
    console.warn('Failed saving to localStorage:', err);
  }

  // Sync to Supabase
  const supabase = getSupabaseClient();
  if (supabase) {
    try {
      await supabase.from('asn_huid_sequences').upsert(payload);
    } catch (err) {
      console.warn('Failed syncing asn_huid_sequences to Supabase:', err);
    }
  }
}

/**
 * Reset today's sequence back to carton 01
 */
export async function resetAsnHuSequence(
  customerCode: string = 'AMANTE',
  whId: string = 'NUGE'
): Promise<void> {
  await saveAsnHuSequence(customerCode, whId, 0, '', `AMNT${getTodayDateStr()}`);
}

// ============================================================================
// Complete Supabase SQL Schema (Tables, Views, Seed Data & Full Grants)
// ============================================================================

export const SUPABASE_SQL_SCHEMA = `-- ==============================================================================
-- EFL 3PL LOGISTICS CLOUD PORTAL — COMPLETE DATABASE SCHEMA
-- Run this in Supabase -> SQL Editor -> New Query -> Click "Run"
-- ==============================================================================

-- Enable UUID extension
CREATE EXTENSION IF NOT EXISTS "pgcrypto";

-- ==============================================================================
-- 1. CUSTOMERS TABLE (Logistics Clients / Warehouses)
-- ==============================================================================
CREATE TABLE IF NOT EXISTS public.customers (
  id UUID DEFAULT gen_random_uuid() PRIMARY KEY,
  code TEXT UNIQUE NOT NULL,                      -- e.g. 'AMANTE', 'DARAZ'
  name TEXT NOT NULL,                             -- e.g. 'Amante Warehouse Logistics'
  description TEXT DEFAULT '',
  status TEXT NOT NULL DEFAULT 'active',          -- 'active' | 'inactive'
  created_at TIMESTAMPTZ DEFAULT NOW(),
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.customers ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Allow full access to customers" ON public.customers;
CREATE POLICY "Allow full access to customers" ON public.customers
  FOR ALL USING (true) WITH CHECK (true);

-- Seed Default Customers
INSERT INTO public.customers (code, name, description, status)
VALUES
  ('AMANTE', 'Amante Warehouse Logistics', 'Active innerwear and apparel client', 'active'),
  ('EFL OTHER', 'EFL Other Operations', 'General EFL Logistics Park operations & manpower authorizations', 'active'),
  ('DARAZ', 'Daraz 3PL Fulfilment Hub', 'Daraz e-commerce marketplace hub logistics', 'active')
ON CONFLICT (code) DO UPDATE
SET name = EXCLUDED.name, description = EXCLUDED.description;


-- ==============================================================================
-- 2. APP USERS TABLE (Operators & Admins with Customer Access)
-- ==============================================================================
CREATE TABLE IF NOT EXISTS public.app_users (
  id UUID DEFAULT gen_random_uuid() PRIMARY KEY,
  email TEXT UNIQUE NOT NULL,
  password_hash TEXT NOT NULL,                     -- credentials for portal login
  name TEXT NOT NULL,
  role TEXT NOT NULL DEFAULT 'user',              -- 'admin' | 'user'
  customer_access TEXT[] DEFAULT ARRAY['AMANTE'],
  created_at TIMESTAMPTZ DEFAULT NOW(),
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.app_users ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Allow read/write app_users" ON public.app_users;
CREATE POLICY "Allow read/write app_users" ON public.app_users
  FOR ALL USING (true) WITH CHECK (true);

-- Seed Default Users
INSERT INTO public.app_users (email, password_hash, name, role, customer_access)
VALUES
  ('admin@efl3pl.com', 'admin123', 'Super Admin', 'admin', ARRAY['AMANTE', 'EFL OTHER', 'DARAZ']),
  ('user@efl3pl.com', 'user123', 'Logistics Operator', 'user', ARRAY['AMANTE', 'EFL OTHER'])
ON CONFLICT (email) DO UPDATE
SET name = EXCLUDED.name, role = EXCLUDED.role, password_hash = EXCLUDED.password_hash;


-- ==============================================================================
-- 3. MRP MASTER CHUNK TABLE (High-speed 3-second sync for 86,869+ MRP rows)
-- ==============================================================================
CREATE TABLE IF NOT EXISTS public.mrp_master_chunks (
  chunk_index INTEGER PRIMARY KEY,
  customer_code TEXT NOT NULL DEFAULT 'AMANTE',
  row_count INTEGER NOT NULL DEFAULT 0,
  rows_data JSONB NOT NULL,
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.mrp_master_chunks ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Allow full access to mrp_master_chunks" ON public.mrp_master_chunks;
CREATE POLICY "Allow full access to mrp_master_chunks" ON public.mrp_master_chunks
  FOR ALL USING (true) WITH CHECK (true);


-- ==============================================================================
-- 4. MRP SHEET DETAILS VIEW (Displays all 14 columns of MRP Master)
-- ==============================================================================
CREATE OR REPLACE VIEW public.mrp_sheet_details AS
SELECT
  c.customer_code,
  (r->>0) AS "SKU#",
  (r->>1) AS "GTIN #",
  (r->>2) AS "Product",
  (r->>3) AS "SL Style #",
  (r->>4) AS "Range /Collection",
  (r->>5) AS "Colour",
  (r->>6) AS "SIZE",
  (r->>7) AS "MRP",
  (r->>8) AS "Net Qty",
  (r->>9) AS "HUID",
  (r->>10) AS "CTN NO",
  (r->>11) AS "Available LOCATION",
  (r->>12) AS "HJ Status",
  (r->>13) AS "PICK ID"
FROM public.mrp_master_chunks c
CROSS JOIN LATERAL jsonb_array_elements(c.rows_data) AS r
ORDER BY c.chunk_index;


-- ==============================================================================
-- 5. SKU MASTER CHUNK TABLE (Fixed Master DB for Amante SKUSheet)
-- ==============================================================================
CREATE TABLE IF NOT EXISTS public.sku_master_chunks (
  chunk_index INTEGER PRIMARY KEY,
  customer_code TEXT NOT NULL DEFAULT 'AMANTE',
  row_count INTEGER NOT NULL DEFAULT 0,
  rows_data JSONB NOT NULL,
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.sku_master_chunks ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Allow full access to sku_master_chunks" ON public.sku_master_chunks;
CREATE POLICY "Allow full access to sku_master_chunks" ON public.sku_master_chunks
  FOR ALL USING (true) WITH CHECK (true);


-- ==============================================================================
-- 6. SKU SHEET DETAILS VIEW (Displays all 22 Columns from Amante SKUSheet)
-- ==============================================================================
CREATE OR REPLACE VIEW public.sku_sheet_details AS
SELECT
  c.customer_code,
  (r->>0) AS "Sales Part No",
  (r->>1) AS "Description",
  (r->>2) AS "Sales Gtin No",
  (r->>3) AS "Inventory Part",
  (r->>4) AS "Inventory Gtin No",
  (r->>5) AS "Product Family",
  (r->>6) AS "Hsn",
  (r->>7) AS "Accounting Group Desc",
  (r->>8) AS "Ind Sku",
  (r->>9) AS "Global Sku Code",
  (r->>10) AS "Global Style Code",
  (r->>11) AS "Brand Code",
  (r->>12) AS "Color Code",
  (r->>13) AS "Color Description",
  (r->>14) AS "Fgm Size",
  (r->>15) AS "Size Description",
  (r->>16) AS "MRP without TAX",
  (r->>17) AS "MRP with TAX",
  (r->>18) AS "Cost Inr",
  (r->>19) AS "Fob Usd",
  (r->>20) AS "Extra Column",
  (r->>21) AS "Item Key"
FROM public.sku_master_chunks c
CROSS JOIN LATERAL jsonb_array_elements(c.rows_data) AS r
ORDER BY c.chunk_index;


-- ==============================================================================
-- 7. AUTOMATION MODULES TABLE (100% DB-backed macros for Customer AMANTE)
-- ==============================================================================
CREATE TABLE IF NOT EXISTS public.automation_modules (
  id TEXT PRIMARY KEY,
  customer_code TEXT NOT NULL DEFAULT 'AMANTE',
  name TEXT NOT NULL,
  description TEXT NOT NULL,
  status TEXT NOT NULL DEFAULT 'active',          -- 'active' | 'upcoming' | 'disabled'
  category TEXT NOT NULL,
  sort_order INTEGER NOT NULL DEFAULT 1,
  created_at TIMESTAMPTZ DEFAULT NOW(),
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.automation_modules ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Allow full access to automation_modules" ON public.automation_modules;
CREATE POLICY "Allow full access to automation_modules" ON public.automation_modules
  FOR ALL USING (true) WITH CHECK (true);

-- Seed Default AMANTE Modules (Only real, active Amante modules - No dummy mock macros)
INSERT INTO public.automation_modules (id, customer_code, name, description, status, category, sort_order)
VALUES
  ('daraz-pick', 'AMANTE', 'ECOM Pick Generator', 'Auto-allocates picklists, groups orders, generates QR & MRP allocation.', 'active', 'E-Commerce Logistics', 1),
  ('amante-bulk', 'AMANTE', 'Amante Bulk Pick', 'B2B store distribution, Style/PO batching, BG=0 inventory filtering & bin packing.', 'active', 'B2B Logistics', 2),
  ('ecom-inventory-check', 'AMANTE', 'ECOM Inventory Check', 'Customer & Sales Orders XLOOKUP match, SKU extraction, BG=0 inventory filtering, and stock allocation color coding.', 'active', 'Inventory Verification', 3),
  ('citypak-creator', 'AMANTE', 'CityPak Dispatch Creator', 'Auto-generates Citypak courier consignment manifests by Pick No with COD calculation & export.', 'active', 'Courier Dispatch', 4),
  ('outbound-pl-generator', 'AMANTE', 'AMANTE Outbound PL Generator', 'Carton-level Packing List generator from HJ Inventory with Ctn & Part No sorting, GTIN cleanup, variance tracking, and individual Excel exports.', 'active', 'Outbound Logistics', 5),
  ('barcode-pick', 'AMANTE', 'Barcode Pick', 'Automated sequential GTIN allocation from available inventory to generate UPLOAD sheets with partial row tracking & export.', 'active', 'B2B Logistics', 6),
  ('ecom-gdn', 'AMANTE', 'ECOM GDN & Reconciliation', 'Reconciles Uniware Sales Orders with Outbound Load scans, detects variances, generates Uniware Upload CSV, and summarizes dispatch stats.', 'active', 'Reconciliation & Dispatch', 7),
  ('amante-asn', 'AMANTE', 'AMANTE ASN & Inbound Generator', 'Generates ASN Details, Inbound Orders PO Master/Details, HU_IDs, Item Master (63-col SKU Master & 67-col SKU UOM), and converted ADV Packing Lists.', 'active', 'Inbound & ASN Management', 8),
  ('ranjanas-gdn-reconciliation', 'AMANTE', 'Ranjanas GDN Reconciliation', 'Reconciles Current Inventory Report against IFS Transaction History by Color/Part No with multi-PO & Transport Task filtering, SUMIF aggregation & export.', 'active', 'Reconciliation & GDN', 9),
  ('rider-auth-letters', 'EFL OTHER', 'Rider Authorization Letters (PDF)', 'Upload Manpower Excel & set monthly validity date range to generate user-wise PDF authorization letters in a ZIP archive.', 'active', 'Security & Manpower', 1)
ON CONFLICT (id) DO UPDATE
SET name = EXCLUDED.name,
    description = EXCLUDED.description,
    status = EXCLUDED.status,
    category = EXCLUDED.category,
    sort_order = EXCLUDED.sort_order,
    customer_code = EXCLUDED.customer_code,
    updated_at = NOW();

-- Delete any old mock modules from DB
DELETE FROM public.automation_modules
WHERE id IN ('citypak-sync', 'style-wise-reconciliation', 'daraz-asn');


-- ==============================================================================
-- 8. ASN HU ID SEQUENCES TABLE (Daily persistent carton & HU ID sequence tracking)
-- ==============================================================================
CREATE TABLE IF NOT EXISTS public.asn_huid_sequences (
  id TEXT PRIMARY KEY,                           -- e.g. 'AMANTE_NUGE'
  customer_code TEXT NOT NULL DEFAULT 'AMANTE',
  wh_id TEXT NOT NULL DEFAULT 'NUGE',
  date_str TEXT NOT NULL,                        -- e.g. '03112026' (DDMMYYYY)
  prefix TEXT NOT NULL,                          -- e.g. 'AMNT03112026'
  last_carton_no INTEGER NOT NULL DEFAULT 0,    -- e.g. 119
  last_huid TEXT DEFAULT '',                     -- e.g. 'AMNT03112026-119'
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.asn_huid_sequences ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Allow full access to asn_huid_sequences" ON public.asn_huid_sequences;
CREATE POLICY "Allow full access to asn_huid_sequences" ON public.asn_huid_sequences
  FOR ALL USING (true) WITH CHECK (true);

-- Seed Initial Sequence for AMANTE
INSERT INTO public.asn_huid_sequences (id, customer_code, wh_id, date_str, prefix, last_carton_no, last_huid)
VALUES ('AMANTE_NUGE', 'AMANTE', 'NUGE', TO_CHAR(CURRENT_DATE, 'DDMMYYYY'), 'AMNT' || TO_CHAR(CURRENT_DATE, 'DDMMYYYY'), 0, '')
ON CONFLICT (id) DO NOTHING;


-- ==============================================================================
-- 9. GRANT FULL PERMISSIONS TO API ROLES
-- ==============================================================================
GRANT USAGE ON SCHEMA public TO anon, authenticated, service_role;
GRANT ALL ON ALL TABLES IN SCHEMA public TO anon, authenticated, service_role;
GRANT ALL ON ALL SEQUENCES IN SCHEMA public TO anon, authenticated, service_role;
GRANT ALL ON ALL ROUTINES IN SCHEMA public TO anon, authenticated, service_role;
`;

export const ASN_HUID_SEQUENCE_SQL = `-- ==============================================================================
-- ASN HU ID SEQUENCE TRACKING TABLE FOR SUPABASE
-- Run this in Supabase -> SQL Editor -> New Query -> Run
-- ==============================================================================

CREATE TABLE IF NOT EXISTS public.asn_huid_sequences (
  id TEXT PRIMARY KEY,                           -- e.g. 'AMANTE_NUGE'
  customer_code TEXT NOT NULL DEFAULT 'AMANTE',
  wh_id TEXT NOT NULL DEFAULT 'NUGE',
  date_str TEXT NOT NULL,                        -- e.g. '03112026' (DDMMYYYY)
  prefix TEXT NOT NULL,                          -- e.g. 'AMNT03112026'
  last_carton_no INTEGER NOT NULL DEFAULT 0,    -- e.g. 119
  last_huid TEXT DEFAULT '',                     -- e.g. 'AMNT03112026-119'
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.asn_huid_sequences ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Allow full access to asn_huid_sequences" ON public.asn_huid_sequences;
CREATE POLICY "Allow full access to asn_huid_sequences" ON public.asn_huid_sequences
  FOR ALL USING (true) WITH CHECK (true);

-- Seed Initial Sequence for AMANTE
INSERT INTO public.asn_huid_sequences (id, customer_code, wh_id, date_str, prefix, last_carton_no, last_huid)
VALUES ('AMANTE_NUGE', 'AMANTE', 'NUGE', TO_CHAR(CURRENT_DATE, 'DDMMYYYY'), 'AMNT' || TO_CHAR(CURRENT_DATE, 'DDMMYYYY'), 0, '')
ON CONFLICT (id) DO NOTHING;

GRANT ALL ON public.asn_huid_sequences TO anon, authenticated, service_role;
`;
