import {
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
import {
  isDirectSupabaseEnabled,
  setSupabaseAuthToken,
  supabaseApi,
} from './supabaseClient';

export interface BootstrapResponse {
  user: PublicUserAccount;
  orders: DoorOrder[];
  warehouseItems: WarehouseItem[];
  warehouseMovements: WarehouseMovement[];
  bomRules: BomRule[];
  lockTypeItems?: LockTypeItem[];
  lists: DropdownLists;
  productionStock: ProductionStockItem[];
  productionStockMovements: ProductionStockMovement[];
  serverHash?: string;
  orderServerHashes?: Record<string, string>;
  lastSyncedAt?: string;
}

export interface BootstrapDeltaResponse {
  unchanged: boolean;
  delta?: boolean;
  serverHash?: string;
  lastSyncedAt?: string;
  orderServerHashes?: Record<string, string>;
  changedOrders?: DoorOrder[];
  presentOrderIds?: string[];
  user?: PublicUserAccount;
  orders?: DoorOrder[];
  warehouseItems?: WarehouseItem[];
  warehouseMovements?: WarehouseMovement[];
  bomRules?: BomRule[];
  lockTypeItems?: LockTypeItem[];
  lists?: DropdownLists;
  productionStock?: ProductionStockItem[];
  productionStockMovements?: ProductionStockMovement[];
}

export interface UsersListResponse {
  maxUsersLimit: number;
  users: PublicUserAccount[];
}

export const AUTH_TOKEN_STORAGE_KEY = 'ataa_direct_auth_token';
export const AUTH_USER_STORAGE_KEY = 'ataa_logged_in_user';

let authTokenMemory: string | null = (() => {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      return window.localStorage.getItem(AUTH_TOKEN_STORAGE_KEY);
    }
  } catch {
    // ignore storage access issues
  }
  return null;
})();

export function setApiAuthToken(token: string | null): void {
  authTokenMemory = token;
  setSupabaseAuthToken(token);
}

export function getApiAuthToken(): string | null {
  return authTokenMemory;
}

export function saveStoredAuthSession(token: string, user: PublicUserAccount): void {
  setApiAuthToken(token);
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(AUTH_TOKEN_STORAGE_KEY, token);
      window.localStorage.setItem(AUTH_USER_STORAGE_KEY, JSON.stringify(user));
    }
  } catch {
    // ignore storage access issues
  }
}

export function loadStoredAuthSession(): { token: string; user: PublicUserAccount } | null {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return null;
    const token = window.localStorage.getItem(AUTH_TOKEN_STORAGE_KEY);
    const rawUser = window.localStorage.getItem(AUTH_USER_STORAGE_KEY);
    if (!token || !rawUser) return null;
    const parsed = JSON.parse(rawUser) as PublicUserAccount;
    if (!parsed || typeof parsed.username !== 'string') return null;
    return { token, user: parsed };
  } catch {
    return null;
  }
}

export function clearStoredAuthSession(): void {
  setApiAuthToken(null);
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.removeItem(AUTH_TOKEN_STORAGE_KEY);
      window.localStorage.removeItem(AUTH_USER_STORAGE_KEY);
    }
  } catch {
    // ignore storage access issues
  }
}

async function apiFetch<T>(path: string, options: RequestInit = {}): Promise<T> {
  const headers = new Headers(options.headers || {});
  if (!headers.has('Content-Type') && options.body) {
    headers.set('Content-Type', 'application/json');
  }
  if (authTokenMemory) {
    headers.set('Authorization', `Bearer ${authTokenMemory}`);
  }
  const res = await fetch(path, {
    ...options,
    headers,
  });
  const text = await res.text();
  let data: unknown = {};
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { error: text };
    }
  }
  if (!res.ok) {
    const errMsg =
      data && typeof data === 'object' && 'error' in data && typeof (data as { error: unknown }).error === 'string'
        ? (data as { error: string }).error
        : `خطأ في الخادم (${res.status})`;
    throw new Error(errMsg);
  }
  return data as T;
}

const httpApi = {
  getAuthStatus: () => apiFetch<{ needsBootstrap: boolean }>('/api/auth/status'),
  bootstrapAdmin: (payload: { username: string; password: string; fullName: string }) =>
    apiFetch<{ token: string; user: PublicUserAccount }>('/api/auth/bootstrap', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  login: (payload: { username: string; password: string }) =>
    apiFetch<{ token: string; user: PublicUserAccount }>('/api/auth/login', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  logout: () => apiFetch<{ ok: boolean }>('/api/auth/logout', { method: 'POST' }),
  getMe: () => apiFetch<{ user: PublicUserAccount }>('/api/auth/me'),
  updateOwnProfile: (payload: {
    fullName: string;
    currentPassword?: string;
    newPassword?: string;
  }) =>
    apiFetch<{ user: PublicUserAccount; token?: string }>('/api/auth/profile', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  getBootstrap: () => apiFetch<BootstrapResponse>('/api/bootstrap'),

  getBootstrapDelta: (knownHash?: string, knownOrderHashes?: Record<string, string>) =>
    apiFetch<BootstrapDeltaResponse>('/api/bootstrap/delta', {
      method: 'POST',
      body: JSON.stringify({
        knownHash: knownHash || '',
        knownOrderHashes: knownOrderHashes || {},
      }),
    }),

  getSyncStatus: () => apiFetch<SyncStatusInfo>('/api/sync/status'),

  createOrder: (order: DoorOrder) =>
    apiFetch<{
      order: DoorOrder;
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      touchedCritical: WarehouseItem[];
    }>('/api/orders', {
      method: 'POST',
      body: JSON.stringify(order),
    }),

  updateOrder: (id: string, order: Partial<DoorOrder>, expectedUpdatedAt?: string) =>
    apiFetch<{
      order: DoorOrder;
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      touchedCritical: WarehouseItem[];
    }>(`/api/orders/${encodeURIComponent(id)}`, {
      method: 'PUT',
      body: JSON.stringify({ ...order, expectedUpdatedAt }),
    }),

  deleteOrder: (id: string) =>
    apiFetch<{
      deletedOrderNumber: string;
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
    }>(`/api/orders/${encodeURIComponent(id)}`, {
      method: 'DELETE',
    }),

  importOrdersBatch: (orders: DoorOrder[]) =>
    apiFetch<{
      importedCount: number;
      orders: DoorOrder[];
    }>('/api/orders/import-batch', {
      method: 'POST',
      body: JSON.stringify({ orders }),
    }),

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
    apiFetch<{ order: DoorOrder }>(`/api/orders/${encodeURIComponent(orderId)}/production`, {
      method: 'POST',
      body: JSON.stringify(payload),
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
    apiFetch<{
      order: DoorOrder;
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>(`/api/orders/${encodeURIComponent(orderId)}/delivery`, {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  savePayments: (
    orderId: string,
    payload: { depositInput: number; paymentLogs: PaymentLog[] }
  ) =>
    apiFetch<{ order: DoorOrder }>(`/api/orders/${encodeURIComponent(orderId)}/payments`, {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  saveSiraj: (
    orderId: string,
    payload: { sirajSold: boolean; sirajInvoiceNo: string; sirajSoldDate: string }
  ) =>
    apiFetch<{ order: DoorOrder }>(`/api/orders/${encodeURIComponent(orderId)}/siraj`, {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  updateLists: (lists: DropdownLists) =>
    apiFetch<{ lists: DropdownLists }>('/api/lists', {
      method: 'PUT',
      body: JSON.stringify(lists),
    }),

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
    apiFetch<{ warehouseItems: WarehouseItem[]; warehouseMovements: WarehouseMovement[] }>(
      '/api/warehouse/incoming',
      { method: 'POST', body: JSON.stringify(payload) }
    ),

  warehouseConsumed: (payload: {
    name: string;
    qty: number;
    orderNumber: string;
    date: string;
    notes: string;
  }) =>
    apiFetch<{
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      touchedCritical?: WarehouseItem;
    }>('/api/warehouse/consumed', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  warehouseAdjust: (payload: { name: string; targetRemaining: number; date: string; notes: string }) =>
    apiFetch<{ warehouseItems: WarehouseItem[]; warehouseMovements: WarehouseMovement[] }>(
      '/api/warehouse/adjust',
      { method: 'POST', body: JSON.stringify(payload) }
    ),

  warehouseRename: (payload: { oldName: string; newName: string }) =>
    apiFetch<{
      warehouseItems: WarehouseItem[];
      warehouseMovements: WarehouseMovement[];
      bomRules: BomRule[];
    }>('/api/warehouse/rename', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  warehouseDeleteItem: (name: string) =>
    apiFetch<{ warehouseItems: WarehouseItem[] }>(
      `/api/warehouse/items/${encodeURIComponent(name)}`,
      { method: 'DELETE' }
    ),

  warehouseSaveBom: (payload: {
    doorType: BomDoorType;
    sizeBracket: BomSizeBracket;
    itemName: string;
    unit: string;
    qtyPerDoor: number;
  }) =>
    apiFetch<{ bomRules: BomRule[]; warehouseItems: WarehouseItem[] }>('/api/warehouse/bom', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  warehouseDeleteBom: (ruleId: string) =>
    apiFetch<{ bomRules: BomRule[] }>(`/api/warehouse/bom/${encodeURIComponent(ruleId)}`, {
      method: 'DELETE',
    }),

  warehouseSaveLockType: (payload: {
    id?: string;
    name: string;
    qty: number;
    minAlert: number;
    imageData?: string;
    notes?: string;
  }) =>
    apiFetch<{ lockTypeItems: LockTypeItem[]; lists: DropdownLists }>('/api/warehouse/lock-types', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  warehouseDeleteLockType: (id: string) =>
    apiFetch<{ lockTypeItems: LockTypeItem[]; lists: DropdownLists }>(
      `/api/warehouse/lock-types/${encodeURIComponent(id)}`,
      { method: 'DELETE' }
    ),

  warehouseResetDefaults: () =>
    apiFetch<{ warehouseItems: WarehouseItem[]; bomRules: BomRule[] }>(
      '/api/warehouse/reset-defaults',
      { method: 'POST' }
    ),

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
    apiFetch<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>('/api/production-stock', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  useProductionStock: (stockId: string, payload: { qty: number; targetOrderNo: string; notes?: string }) =>
    apiFetch<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>(`/api/production-stock/${encodeURIComponent(stockId)}/use`, {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  adjustProductionStock: (stockId: string, payload: { qty: number; reason: string }) =>
    apiFetch<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>(`/api/production-stock/${encodeURIComponent(stockId)}`, {
      method: 'PUT',
      body: JSON.stringify(payload),
    }),

  deleteProductionStock: (stockId: string, reason: string) =>
    apiFetch<{
      productionStock: ProductionStockItem[];
      productionStockMovements: ProductionStockMovement[];
    }>(`/api/production-stock/${encodeURIComponent(stockId)}`, {
      method: 'DELETE',
      body: JSON.stringify({ reason }),
    }),

  getUsers: () => apiFetch<UsersListResponse>('/api/users'),
  setMaxUsersLimit: (limit: number) =>
    apiFetch<{ maxUsersLimit: number }>('/api/users/limit', {
      method: 'PUT',
      body: JSON.stringify({ maxUsersLimit: limit }),
    }),
  createUser: (payload: {
    username: string;
    password: string;
    fullName: string;
    role: UserRole;
    permissions: UserPermissions;
    maxUsage: number;
    isActive: boolean;
  }) =>
    apiFetch<{ user: PublicUserAccount }>('/api/users', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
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
    apiFetch<{ user: PublicUserAccount; token?: string }>(`/api/users/${id}`, {
      method: 'PUT',
      body: JSON.stringify(payload),
    }),
  resetUserUsage: (id: number) =>
    apiFetch<{ user: PublicUserAccount }>(`/api/users/${id}/reset-usage`, {
      method: 'POST',
    }),
  deleteUser: (id: number) =>
    apiFetch<{ ok: boolean }>(`/api/users/${id}`, {
      method: 'DELETE',
    }),
};

export const api: typeof httpApi = isDirectSupabaseEnabled() ? supabaseApi : httpApi;

