import { createClient, SupabaseClient } from '@supabase/supabase-js';
import type {
  BomDoorType,
  BomRule,
  BomSizeBracket,
  DeliveryLog,
  DeliveryStatus,
  DoorOrder,
  DropdownLists,
  LockTypeItem,
  PaymentLog,
  ProductionLog,
  ProductionStockItem,
  ProductionStockMovement,
  PublicUserAccount,
  SyncStatusInfo,
  UserPermissions,
  UserRole,
  WarehouseCategory,
  WarehouseItem,
  WarehouseItemKind,
  WarehouseMovement,
} from '../types';
import type { BootstrapDeltaResponse, BootstrapResponse, UsersListResponse } from './client';

const VITE_SUPABASE_URL = String(import.meta.env.VITE_SUPABASE_URL || '').trim();
const VITE_SUPABASE_ANON_KEY = String(import.meta.env.VITE_SUPABASE_ANON_KEY || '').trim();

const AUTH_TOKEN_STORAGE_KEY = 'ataa_direct_auth_token';

function readStoredDirectToken(): string | null {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      return window.localStorage.getItem(AUTH_TOKEN_STORAGE_KEY);
    }
  } catch {
    // ignore storage access issues
  }
  return null;
}

let supabaseClientInstance: SupabaseClient | null = null;
let directAuthToken: string | null = readStoredDirectToken();

export function isDirectSupabaseEnabled(): boolean {
  return VITE_SUPABASE_URL.startsWith('http') && VITE_SUPABASE_ANON_KEY.length > 20;
}

export function setSupabaseAuthToken(token: string | null): void {
  directAuthToken = token;
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      if (token) {
        window.localStorage.setItem(AUTH_TOKEN_STORAGE_KEY, token);
      } else {
        window.localStorage.removeItem(AUTH_TOKEN_STORAGE_KEY);
      }
    }
  } catch {
    // ignore storage access issues
  }
}

function getClient(): SupabaseClient {
  if (!supabaseClientInstance) {
    if (!isDirectSupabaseEnabled()) {
      throw new Error('لم يتم ضبط متغيرات Supabase العامة (VITE_SUPABASE_URL / VITE_SUPABASE_ANON_KEY).');
    }
    supabaseClientInstance = createClient(VITE_SUPABASE_URL, VITE_SUPABASE_ANON_KEY, {
      auth: {
        persistSession: false,
        autoRefreshToken: false,
        detectSessionInUrl: false,
      },
    });
  }
  return supabaseClientInstance;
}

async function callRpc<T>(fnName: string, params: Record<string, unknown> = {}): Promise<T> {
  const client = getClient();
  const { data, error } = await client.rpc(fnName, params);
  if (error) {
    throw new Error(error.message || 'تعذر تنفيذ العملية على خادم Supabase.');
  }
  return data as T;
}

async function callMutate<T>(action: string, body: Record<string, unknown> = {}): Promise<T> {
  if (!directAuthToken) {
    throw new Error('يرجى تسجيل الدخول أولاً.');
  }
  return callRpc<T>('pwa_mutate', {
    p_token: directAuthToken,
    p_action: action,
    p_body: body,
  });
}

export async function checkSupabaseHealth(): Promise<{
  ok: boolean;
  storageBackend: 'supabase';
  needsBootstrap: boolean;
}> {
  const res = await callRpc<{ ok: boolean; storageBackend: 'supabase'; needsBootstrap: boolean }>(
    'pwa_status'
  );
  return {
    ok: Boolean(res?.ok),
    storageBackend: 'supabase',
    needsBootstrap: Boolean(res?.needsBootstrap),
  };
}

export const supabaseApi = {
  getAuthStatus: async (): Promise<{ needsBootstrap: boolean }> => {
    const res = await callRpc<{ needsBootstrap: boolean }>('pwa_status');
    return { needsBootstrap: Boolean(res?.needsBootstrap) };
  },

  bootstrapAdmin: (payload: { username: string; password: string; fullName: string }) =>
    callRpc<{ token: string; user: PublicUserAccount }>('pwa_bootstrap_admin', {
      p_username: payload.username,
      p_password: payload.password,
      p_full_name: payload.fullName,
    }),

  login: (payload: { username: string; password: string }) =>
    callRpc<{ token: string; user: PublicUserAccount }>('pwa_login', {
      p_username: payload.username,
      p_password: payload.password,
    }),

  logout: () =>
    callRpc<{ ok: boolean }>('pwa_logout', {
      p_token: directAuthToken || '',
    }),

  getMe: () =>
    callRpc<{ user: PublicUserAccount }>('pwa_me', {
      p_token: directAuthToken || '',
    }),

  updateOwnProfile: (payload: {
    fullName: string;
    currentPassword?: string;
    newPassword?: string;
  }) =>
    callMutate<{ user: PublicUserAccount; token?: string }>(
      'updateOwnProfile',
      payload as unknown as Record<string, unknown>
    ),

  getBootstrap: () =>
    callRpc<BootstrapResponse & { storageBackend?: 'supabase'; lastSyncedAt?: string }>(
      'pwa_bootstrap',
      { p_token: directAuthToken || '' }
    ),

  getBootstrapDelta: async (
    knownHash?: string,
    knownOrderHashes?: Record<string, string>
  ): Promise<BootstrapDeltaResponse> => {
    try {
      return await callRpc<BootstrapDeltaResponse>('pwa_bootstrap_delta', {
        p_token: directAuthToken || '',
        p_known_hash: knownHash || '',
        p_known_order_hashes: knownOrderHashes || {},
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message.toLowerCase() : '';
      // Fallback gracefully if Supabase SQL hasn't added pwa_bootstrap_delta yet
      if (
        msg.includes('pwa_bootstrap_delta') ||
        msg.includes('could not find the function') ||
        msg.includes('does not exist')
      ) {
        const full = await callRpc<BootstrapResponse>('pwa_bootstrap', {
          p_token: directAuthToken || '',
        });
        return { unchanged: false, ...full };
      }
      throw err;
    }
  },

  getSyncStatus: async (): Promise<SyncStatusInfo> => {
    const boot = await callRpc<{
      orders?: DoorOrder[];
      storageBackend?: 'supabase';
      lastSyncedAt?: string;
    }>('pwa_bootstrap', { p_token: directAuthToken || '' });
    return {
      storageBackend: 'supabase',
      supabaseConfigured: true,
      lastSyncedAt: boot.lastSyncedAt || '',
      ordersCount: Array.isArray(boot.orders) ? boot.orders.length : 0,
    };
  },

  createOrder: (order: DoorOrder) =>
    callMutate<{
      order: DoorOrder;
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      touchedCritical: WarehouseItem[];
    }>('createOrder', order as unknown as Record<string, unknown>),

  updateOrder: (id: string, order: Partial<DoorOrder>, expectedUpdatedAt?: string) =>
    callMutate<{
      order: DoorOrder;
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      touchedCritical: WarehouseItem[];
    }>('updateOrder', { id, order, expectedUpdatedAt: expectedUpdatedAt || '' }),

  deleteOrder: (id: string) =>
    callMutate<{
      deletedOrderNumber: string;
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
    }>('deleteOrder', { id }),

  importOrdersBatch: async (orders: DoorOrder[]) => {
    const imported: DoorOrder[] = [];
    for (const o of orders.slice(0, 200)) {
      const res = await callMutate<{ order: DoorOrder }>(
        'createOrder',
        o as unknown as Record<string, unknown>
      );
      if (res?.order) imported.push(res.order);
    }
    const boot = await callRpc<BootstrapResponse>('pwa_bootstrap', {
      p_token: directAuthToken || '',
    });
    return {
      importedCount: imported.length,
      orders: boot.orders,
    };
  },

  saveProduction: (
    orderId: string,
    payload: {
      producedDoors: number;
      producedJarjooba: number;
      producedCovers: number;
      productionLogs: ProductionLog[];
      allowSurplus?: boolean;
    }
  ) =>
    callMutate<{ order: DoorOrder }>('saveProduction', {
      orderId,
      ...payload,
    }),

  saveDelivery: (
    orderId: string,
    payload: {
      deliveredDoors: number;
      deliveredJarjooba: number;
      deliveredCovers: number;
      receiverName: string;
      deliveryStatus: DeliveryStatus;
      deliveryLogs: DeliveryLog[];
    }
  ) =>
    callMutate<{
      order: DoorOrder;
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>('saveDelivery', {
      orderId,
      ...payload,
    }),

  savePayments: (
    orderId: string,
    payload: { depositInput: number; paymentLogs: PaymentLog[] }
  ) =>
    callMutate<{ order: DoorOrder }>('savePayments', {
      orderId,
      ...payload,
    }),

  saveSiraj: (
    orderId: string,
    payload: { sirajSold: boolean; sirajInvoiceNo: string; sirajSoldDate: string }
  ) =>
    callMutate<{ order: DoorOrder }>('saveSiraj', {
      orderId,
      ...payload,
    }),

  updateLists: (lists: DropdownLists) =>
    callMutate<{ lists: DropdownLists }>(
      'updateLists',
      lists as unknown as Record<string, unknown>
    ),

  warehouseIncoming: (payload: {
    name: string;
    unit: string;
    qty: number;
    minAlert: number;
    date: string;
    notes: string;
    category: WarehouseCategory;
    itemKind?: WarehouseItemKind;
    defaultVeneer?: string;
    defaultEdgeBand?: string;
    imageData?: string;
    itemCode?: string;
  }) =>
    callMutate<{ warehouseItems: WarehouseItem[]; warehouseMovements: WarehouseMovement[] }>(
      'warehouseIncoming',
      payload as unknown as Record<string, unknown>
    ),

  warehouseConsumed: (payload: {
    name: string;
    qty: number;
    orderNumber: string;
    date: string;
    notes: string;
  }) =>
    callMutate<{
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      touchedCritical?: WarehouseItem;
    }>('warehouseConsumed', payload as unknown as Record<string, unknown>),

  warehouseAdjust: (payload: {
    name: string;
    targetRemaining: number;
    date: string;
    notes: string;
  }) =>
    callMutate<{ warehouseItems: WarehouseItem[]; warehouseMovements: WarehouseMovement[] }>(
      'warehouseAdjust',
      payload as unknown as Record<string, unknown>
    ),

  warehouseRename: (payload: { oldName: string; newName: string }) =>
    callMutate<{
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      bomRules: BomRule[];
    }>('warehouseRename', payload as unknown as Record<string, unknown>),

  warehouseDeleteItem: (name: string) =>
    callMutate<{ warehouseItems: WarehouseItem[] }>('warehouseDeleteItem', { name }),

  warehouseSaveBom: (payload: {
    doorType: BomDoorType;
    sizeBracket: BomSizeBracket;
    itemName: string;
    unit: string;
    qtyPerDoor: number;
  }) =>
    callMutate<{ bomRules: BomRule[]; warehouseItems: WarehouseItem[] }>(
      'warehouseSaveBom',
      payload as unknown as Record<string, unknown>
    ),

  warehouseDeleteBom: (ruleId: string) =>
    callMutate<{ bomRules: BomRule[] }>('warehouseDeleteBom', { ruleId }),

  warehouseSaveLockType: (payload: {
    id?: string;
    name: string;
    qty: number;
    minAlert: number;
    imageData?: string;
    notes?: string;
  }) =>
    callMutate<{ lockTypeItems: LockTypeItem[]; lists: DropdownLists }>(
      'warehouseSaveLockType',
      payload as unknown as Record<string, unknown>
    ),

  warehouseDeleteLockType: (id: string) =>
    callMutate<{ lockTypeItems: LockTypeItem[]; lists: DropdownLists }>(
      'warehouseDeleteLockType',
      { id }
    ),

  warehouseResetDefaults: async () => {
    const boot = await callRpc<BootstrapResponse>('pwa_bootstrap', {
      p_token: directAuthToken || '',
    });
    return { warehouseItems: boot.warehouseItems, bomRules: boot.bomRules };
  },

  addProductionStock: (payload: {
    itemType: 'باب' | 'جرجوبة' | 'كفرات';
    measure: string;
    color: string;
    model: string;
    qty: number;
    sourceOrderNo: string;
    createdDate: string;
    notes?: string;
  }) =>
    callMutate<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>('addProductionStock', payload as unknown as Record<string, unknown>),

  useProductionStock: (
    stockId: string,
    payload: { qty: number; targetOrderNo: string; notes?: string }
  ) =>
    callMutate<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>('useProductionStock', { stockId, ...payload }),

  adjustProductionStock: (stockId: string, payload: { qty: number; reason: string }) =>
    callMutate<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>('adjustProductionStock', { stockId, ...payload }),

  deleteProductionStock: (stockId: string, reason: string) =>
    callMutate<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>('deleteProductionStock', { stockId, reason }),

  getUsers: () => callMutate<UsersListResponse>('usersGet', {}),

  setMaxUsersLimit: (limit: number) =>
    callMutate<{ maxUsersLimit: number }>('usersSetLimit', { maxUsersLimit: limit }),

  createUser: (payload: {
    username: string;
    password: string;
    fullName: string;
    role: UserRole;
    permissions: UserPermissions;
    maxUsage: number;
    isActive: boolean;
  }) =>
    callMutate<{ user: PublicUserAccount }>(
      'usersCreate',
      payload as unknown as Record<string, unknown>
    ),

  updateUser: (
    id: number,
    payload: {
      username?: string;
      fullName: string;
      role: UserRole;
      permissions: UserPermissions;
      maxUsage: number;
      isActive: boolean;
      password?: string;
    }
  ) =>
    callMutate<{ user: PublicUserAccount; token?: string }>('usersUpdate', {
      id,
      ...payload,
    }),

  resetUserUsage: (id: number) =>
    callMutate<{ user: PublicUserAccount }>('usersResetUsage', { id }),

  deleteUser: (id: number) => callMutate<{ ok: boolean }>('usersDelete', { id }),
};
