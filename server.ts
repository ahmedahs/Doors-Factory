import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import express from 'express';
import type { NextFunction, Request, Response } from 'express';
import dotenv from 'dotenv';
import { createClient } from '@supabase/supabase-js';
import type { SupabaseClient } from '@supabase/supabase-js';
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
  PermissionKey,
  ProductionLog,
  ProductionStockItem,
  ProductionStockMovement,
  PublicUserAccount,
  UserPermissions,
  UserRole,
  WarehouseCategory,
  WarehouseItem,
  WarehouseItemKind,
  WarehouseMovement,
} from './src/types.ts';

dotenv.config();

interface StoredUserAccount extends PublicUserAccount {
  passwordHash: string;
  passwordSalt: string;
  permissionsUpdatedAt?: string;
}

interface SyncTombstones {
  orders: Record<string, string>;
  warehouseItems: Record<string, string>;
  bomRules: Record<string, string>;
  trimBomRules?: Record<string, string>;
  lockTypeItems?: Record<string, string>;
  productionStock: Record<string, string>;
  users: Record<string, string>;
  subLogs: Record<string, string>;
}

interface TrimBomRule {
  id: string;
  trimType: 'jarjooba' | 'covers';
  calcMode: 'set' | 'meter';
  maxLengthCm: number;
  veneerQty: number;
  updatedAt?: string;
}

interface AppDatabaseState {
  orders: DoorOrder[];
  lists: DropdownLists;
  warehouseItems: WarehouseItem[];
  warehouseMovements: WarehouseMovement[];
  bomRules: BomRule[];
  trimBomRules?: TrimBomRule[];
  lockTypeItems?: LockTypeItem[];
  productionStock: ProductionStockItem[];
  productionStockMovements: ProductionStockMovement[];
  users: StoredUserAccount[];
  settings: {
    maxUsersLimit: number;
  };
  tombstones?: SyncTombstones;
  listsUpdatedAt?: string;
  lastUpdatedAt?: string;
  hasCloudSyncSeed?: boolean;
}

interface AuthenticatedRequest extends Request {
  authUser?: StoredUserAccount;
}

const PORT = Number(process.env.PORT) || 3000;
const DATA_DIR = path.resolve(process.cwd(), 'data');
const DB_FILE = path.join(DATA_DIR, 'app_db.json');
const SESSION_SECRET = process.env.SESSION_SECRET || crypto.randomBytes(32).toString('hex');
const TOKEN_TTL_MS = 12 * 60 * 60 * 1000;
const AUTO_INVOICE_PREFIX = '[تلقائي - فاتورة]';

const ALL_PERM_KEYS: PermissionKey[] = [
  'orders_view',
  'orders_edit',
  'orders_delete',
  'finance_view',
  'payments',
  'production',
  'delivery',
  'siraj',
  'warehouse',
  'production_stock',
  'stats',
  'alerts',
  'lists',
  'print_client',
  'print_prod',
  'export_excel',
  'users_admin',
];

const ROLE_PRESETS: Record<UserRole, UserPermissions> = {
  admin: {
    orders_view: true,
    orders_edit: true,
    orders_delete: true,
    finance_view: true,
    payments: true,
    production: true,
    delivery: true,
    siraj: true,
    warehouse: true,
    production_stock: true,
    stats: true,
    alerts: true,
    lists: true,
    print_client: true,
    print_prod: true,
    export_excel: true,
    users_admin: true,
  },
  warehouse: {
    orders_view: true,
    orders_edit: false,
    orders_delete: false,
    finance_view: false,
    payments: false,
    production: false,
    delivery: false,
    siraj: false,
    warehouse: true,
    production_stock: true,
    stats: true,
    alerts: true,
    lists: false,
    print_client: false,
    print_prod: false,
    export_excel: false,
    users_admin: false,
  },
  delivery_prod: {
    orders_view: true,
    orders_edit: false,
    orders_delete: false,
    finance_view: false,
    payments: false,
    production: true,
    delivery: true,
    siraj: false,
    warehouse: false,
    production_stock: true,
    stats: true,
    alerts: true,
    lists: false,
    print_client: false,
    print_prod: true,
    export_excel: false,
    users_admin: false,
  },
  custom: {
    orders_view: true,
    orders_edit: false,
    orders_delete: false,
    finance_view: false,
    payments: false,
    production: false,
    delivery: false,
    siraj: false,
    warehouse: false,
    production_stock: false,
    stats: true,
    alerts: true,
    lists: false,
    print_client: false,
    print_prod: false,
    export_excel: false,
    users_admin: false,
  },
};

const DEFAULT_LISTS: DropdownLists = {
  sizes: ['90×215', '90×233', '210×90', '210×80', '220×100', '220×90', '200×80'],
  models: ['CNC-01', 'CNC-02', 'XING-01', 'AGI-001', 'كلاسيك 101', 'ملكي محفر', 'تركي ألمنيوم', 'سادة كبس', 'مقوس زجاج'],
  colors: ['جوزي غامق', 'أبيض لؤلؤي', 'سنديان طبيعي', 'رمادي فحمي', 'بني محروق', 'أسود مطفي'],
  lockTypes: ['نعم', 'لا', 'كيلون تركي', 'كيلون أوتوماتيك', 'كيلون عادي', 'بدون'],
  governorates: [
    'كربلاء المقدسة',
    'بغداد',
    'النجف الأشرف',
    'بابل',
    'البصرة',
    'المثنى',
    'القادسية',
    'واسط',
    'ذي قار',
    'ميسان',
    'صلاح الدين',
    'الأنبار',
    'ديالى',
    'نينوى',
    'كركوك',
  ],
};

function makeSeedOrder(
  orderNumber: string,
  customerName: string,
  doors: number,
  jarjooba: number,
  covers: number,
  deliveredDoors: number,
  deliveredJarjooba: number,
  deliveredCovers: number,
  deliveryDate: string,
  receiverName: string,
  remainingUsdTarget: number,
  status: DeliveryStatus = 'قيد التصنيع',
  model = 'كلاسيك 101',
  color = 'جوزي غامق'
): DoorOrder {
  const doorPrice = doors > 0 ? Number((remainingUsdTarget / doors).toFixed(2)) : 0;
  return {
    id: `order-${orderNumber}`,
    orderNumber,
    orderDate: '2026-12-01',
    customerName,
    phone: '07700000000',
    governorate: 'كربلاء المقدسة',
    size: '210×90',
    model,
    color,
    doorsCount: doors,
    doorPriceUsd: doorPrice,
    jarjoobaCount: jarjooba,
    jarjoobaPriceUsd: 0,
    coversCount: covers,
    coversPriceUsd: 0,
    jarjoobaLength: '220',
    coversLength: '220',
    jarjoobaWidth: '14',
    lockType: 'نعم',
    lockCount: 0,
    lockPriceUsd: 0,
    currency: 'IQD',
    exchangeRate: 1700.0,
    depositInput: 0,
    manufacturingDate: '2026-12-03',
    deliveryDate,
    deliveredDoors,
    deliveredJarjooba,
    deliveredCovers,
    receiverName,
    notes: '',
    deliveryStatus: status,
    doorImage: '',
  };
}

const DEFAULT_ORDERS: DoorOrder[] = [
  makeSeedOrder('400', 'بوابة المدينة الخضراء', 78, 78, 78, 0, 0, 0, '2026-12-30', '', 8190.0, 'قيد التصنيع', 'مودرن CNC', 'سنديان طبيعي'),
  makeSeedOrder('401', 'قيصر ابو زهراء', 4, 4, 4, 0, 0, 0, '2026-12-10', 'فائز عمر', 560.0, 'قيد التصنيع', 'كلاسيك 101', 'جوزي غامق'),
  makeSeedOrder('402', 'ارض امواج المتميز', 250, 250, 250, 0, 0, 0, '2027-01-10', '', 28000.0, 'قيد التصنيع', 'ملكي محفر', 'أبيض لؤلؤي'),
  makeSeedOrder('403', 'ارض خيرات الوارث', 30, 30, 30, 0, 0, 0, '2027-01-10', '', 3240.0, 'قيد التصنيع', 'سادة كبس', 'جوزي غامق'),
  makeSeedOrder('404', 'ارض خيرات الوارث', 50, 50, 50, 0, 0, 0, '2027-01-10', '', 5400.0, 'قيد التصنيع', 'سادة كبس', 'جوزي غامق'),
  makeSeedOrder('405', 'ارض خيرات الوارث', 50, 50, 50, 0, 0, 0, '2027-01-10', '', 5400.0, 'قيد التصنيع', 'سادة كبس', 'بني محروق'),
  makeSeedOrder('406', 'ارض خيرات الوارث', 50, 50, 50, 0, 0, 0, '2027-01-10', '', 5400.0, 'قيد التصنيع', 'مودرن CNC', 'سنديان طبيعي'),
  makeSeedOrder('407', 'ارض خيرات الوارث', 50, 50, 50, 0, 0, 0, '2027-01-10', '', 5400.0, 'قيد التصنيع', 'مودرن CNC', 'رمادي فحمي'),
  makeSeedOrder('408', 'ارض خيرات الوارث', 50, 50, 50, 0, 0, 0, '2027-01-10', '', 5400.0, 'قيد التصنيع', 'كلاسيك 101', 'جوزي غامق'),
  makeSeedOrder('409', 'ارض خيرات الوارث', 25, 25, 25, 0, 0, 0, '2027-01-10', '', 2700.0, 'قيد التصنيع', 'كلاسيك 101', 'أبيض لؤلؤي'),
  makeSeedOrder('410', 'ارض خيرات الوارث', 25, 25, 25, 0, 0, 0, '2027-01-10', '', 2700.0, 'قيد التصنيع', 'كلاسيك 101', 'سنديان طبيعي'),
  makeSeedOrder('411', 'ارض خيرات الوارث', 25, 25, 25, 0, 0, 0, '2027-01-10', '', 2700.0, 'قيد التصنيع', 'سادة كبس', 'جوزي غامق'),
  makeSeedOrder('412', 'ارض خيرات الوارث', 25, 25, 25, 0, 0, 0, '2027-01-10', '', 2700.0, 'قيد التصنيع', 'سادة كبس', 'جوزي غامق'),
  makeSeedOrder('413', 'ارض خيرات الوارث', 40, 40, 40, 0, 0, 0, '2027-01-10', '', 4320.0, 'قيد التصنيع', 'مودرن CNC', 'رمادي فحمي'),
  makeSeedOrder('414', 'ارض خيرات الوارث', 50, 50, 50, 0, 0, 0, '2027-01-10', '', 5750.0, 'قيد التصنيع', 'تركي ألمنيوم', 'أسود مطفي'),
  makeSeedOrder('415', 'ارض خيرات الوارث', 30, 30, 30, 0, 0, 0, '2027-01-10', '', 3240.0, 'قيد التصنيع', 'سادة كبس', 'جوزي غامق'),
  makeSeedOrder('416', 'ارض خيرات الوارث', 30, 30, 30, 0, 0, 0, '2027-01-10', '', 3240.0, 'قيد التصنيع', 'سادة كبس', 'جوزي غامق'),
  makeSeedOrder('417', 'ارض خيرات الوارث', 30, 30, 30, 0, 0, 0, '2027-01-10', '', 3240.0, 'قيد التصنيع', 'كلاسيك 101', 'بني محروق'),
  makeSeedOrder('418', 'ارض خيرات الوارث', 30, 30, 30, 0, 0, 0, '2027-01-10', '', 3900.0, 'قيد التصنيع', 'ملكي محفر', 'أبيض لؤلؤي'),
  makeSeedOrder('419', 'خيرات الوارث', 20, 20, 20, 0, 0, 0, '2026-12-30', '', 900.0, 'قيد التصنيع', 'سادة كبس', 'سنديان طبيعي'),
  makeSeedOrder('420', 'شركة ازمير', 50, 50, 50, 25, 0, 0, '2027-01-10', '', 6000.0, 'مستلم جزئياً', 'تركي ألمنيوم', 'رمادي فحمي'),
  makeSeedOrder('421', 'ارض امواج المتميز', 150, 150, 150, 0, 0, 0, '2027-01-10', '', 16800.0, 'قيد التصنيع', 'مودرن CNC', 'أبيض لؤلؤي'),
  makeSeedOrder('422', 'معرض ماهر', 4, 3, 3, 0, 0, 0, '2027-01-10', '', 650.0, 'قيد التصنيع', 'مقوس زجاج', 'جوزي غامق'),
  makeSeedOrder('423', 'ارض خيرات الوارث', 30, 30, 30, 0, 0, 0, '2027-01-10', '', 3900.0, 'قيد التصنيع', 'ملكي محفر', 'جوزي غامق'),
  makeSeedOrder('424', 'امير علي يوسف', 1, 1, 1, 0, 0, 0, '2027-01-10', '', 112.0, 'قيد التصنيع', 'كلاسيك 101', 'بني محروق'),
  makeSeedOrder('425', 'م مصطفى', 4, 4, 4, 0, 0, 0, '2027-01-10', '', 352.0, 'قيد التصنيع', 'سادة كبس', 'سنديان طبيعي'),
  makeSeedOrder('426', 'معرض دور سنتر', 100, 100, 100, 0, 0, 0, '2027-01-10', '', 10700.0, 'قيد التصنيع', 'مودرن CNC', 'أبيض لؤلؤي'),
  makeSeedOrder('427', 'معرض دور سنتر', 100, 100, 100, 0, 0, 0, '2027-01-10', '', 10700.0, 'قيد التصنيع', 'مودرن CNC', 'رمادي فحمي'),
  makeSeedOrder('187', 'شركة ازمير', 75, 75, 75, 0, 0, 0, '2026-11-02', 'جبار ضياء', 9375.0, 'قيد التصنيع', 'تركي ألمنيوم', 'أسود مطفي'),
  makeSeedOrder('181', 'مجمع زمزم', 22, 22, 22, 0, 0, 0, '2026-09-28', '', 2695.0, 'قيد التصنيع', 'كلاسيك 101', 'جوزي غامق'),
  makeSeedOrder('174', 'معرض اسطنبول', 122, 122, 122, 122, 122, 122, '2026-11-15', '', 12200.0, 'تم الاستلام', 'ملكي محفر', 'أبيض لؤلؤي'),
];

interface DefaultSpec {
  name: string;
  unit: string;
  minAlert: number;
  category: WarehouseCategory;
  itemKind: WarehouseItemKind;
  defaultVeneer?: string;
  defaultEdgeBand?: string;
}

const DEFAULT_WAREHOUSE_SPECS: DefaultSpec[] = [
  { name: 'خشب جام', unit: 'm3', minAlert: 0.2, category: 'shared', itemKind: 'shared' },
  { name: 'لوح MDF 280*210', unit: 'قطعة', minAlert: 10, category: 'cnc', itemKind: 'mdf' },
  { name: 'قشرة - جوزي غامق', unit: 'm2', minAlert: 30, category: 'cnc', itemKind: 'veneer', defaultEdgeBand: 'جوزي غامق' },
  { name: 'قشرة - سنديان طبيعي', unit: 'm2', minAlert: 30, category: 'cnc', itemKind: 'veneer', defaultEdgeBand: 'سنديان طبيعي' },
  { name: 'قشرة - أبيض لؤلؤي', unit: 'm2', minAlert: 30, category: 'cnc', itemKind: 'veneer', defaultEdgeBand: 'أبيض لؤلؤي' },
  { name: 'شريط - جوزي غامق', unit: 'm', minAlert: 70, category: 'shared', itemKind: 'edge_band' },
  { name: 'شريط - سنديان طبيعي', unit: 'm', minAlert: 70, category: 'shared', itemKind: 'edge_band' },
  { name: 'شريط - أبيض لؤلؤي', unit: 'm', minAlert: 70, category: 'shared', itemKind: 'edge_band' },
  { name: 'وجه 91×235 - XING-01', unit: 'قطعة', minAlert: 20, category: 'imported', itemKind: 'face_large', defaultVeneer: 'جوزي غامق', defaultEdgeBand: 'جوزي غامق' },
  { name: 'وجه 91×235 - AGI-001', unit: 'قطعة', minAlert: 20, category: 'imported', itemKind: 'face_large', defaultVeneer: 'سنديان طبيعي', defaultEdgeBand: 'سنديان طبيعي' },
  { name: 'وجه 91×215 - XING-01', unit: 'قطعة', minAlert: 20, category: 'imported', itemKind: 'face_small', defaultVeneer: 'جوزي غامق', defaultEdgeBand: 'جوزي غامق' },
  { name: 'وجه 91×215 - AGI-001', unit: 'قطعة', minAlert: 20, category: 'imported', itemKind: 'face_small', defaultVeneer: 'سنديان طبيعي', defaultEdgeBand: 'سنديان طبيعي' },
];

const DEFAULT_BOM_RULES: BomRule[] = [
  { id: 'bom-1', doorType: 'cnc', sizeBracket: 'small', itemName: 'قشرة', unit: 'm2', qtyPerDoor: 6 },
  { id: 'bom-2', doorType: 'cnc', sizeBracket: 'small', itemName: 'لوح MDF 280*210', unit: 'قطعة', qtyPerDoor: 1 },
  { id: 'bom-3', doorType: 'cnc', sizeBracket: 'small', itemName: 'شريط الحافة', unit: 'm', qtyPerDoor: 7 },
  { id: 'bom-4', doorType: 'cnc', sizeBracket: 'small', itemName: 'خشب جام', unit: 'm3', qtyPerDoor: 0.02 },
  { id: 'bom-5', doorType: 'cnc', sizeBracket: 'large', itemName: 'قشرة', unit: 'm2', qtyPerDoor: 8 },
  { id: 'bom-6', doorType: 'cnc', sizeBracket: 'large', itemName: 'لوح MDF 280*210', unit: 'قطعة', qtyPerDoor: 1 },
  { id: 'bom-7', doorType: 'cnc', sizeBracket: 'large', itemName: 'شريط الحافة', unit: 'm', qtyPerDoor: 8 },
  { id: 'bom-8', doorType: 'cnc', sizeBracket: 'large', itemName: 'خشب جام', unit: 'm3', qtyPerDoor: 0.025 },
  { id: 'bom-9', doorType: 'imported', sizeBracket: 'small', itemName: 'وجه باب جاهز 91*215', unit: 'قطعة', qtyPerDoor: 2 },
  { id: 'bom-10', doorType: 'imported', sizeBracket: 'small', itemName: 'شريط الحافة', unit: 'm', qtyPerDoor: 7 },
  { id: 'bom-11', doorType: 'imported', sizeBracket: 'small', itemName: 'خشب جام', unit: 'm3', qtyPerDoor: 0.02 },
  { id: 'bom-12', doorType: 'imported', sizeBracket: 'large', itemName: 'وجه باب جاهز 91*235', unit: 'قطعة', qtyPerDoor: 2 },
  { id: 'bom-13', doorType: 'imported', sizeBracket: 'large', itemName: 'شريط الحافة', unit: 'm', qtyPerDoor: 8 },
  { id: 'bom-14', doorType: 'imported', sizeBracket: 'large', itemName: 'خشب جام', unit: 'm3', qtyPerDoor: 0.025 },
];

function buildDefaultWarehouse(): WarehouseItem[] {
  return DEFAULT_WAREHOUSE_SPECS.map((spec, idx) => ({
    id: `wh-default-${idx + 1}`,
    name: spec.name,
    unit: spec.unit,
    incomingQty: 0,
    consumedQty: 0,
    minAlert: spec.minAlert,
    category: spec.category,
    itemKind: spec.itemKind,
    defaultVeneer: spec.defaultVeneer,
    defaultEdgeBand: spec.defaultEdgeBand,
  }));
}

function buildDefaultLockTypes(names: string[] = DEFAULT_LISTS.lockTypes): LockTypeItem[] {
  const unique = Array.from(new Set([...names.map((n) => String(n || '').trim()).filter(Boolean), 'بدون']));
  return unique.map((name, idx) => ({
    id: name === 'بدون' ? 'lock-default-none' : `lock-default-${idx}`,
    name,
    qty: 0,
    minAlert: 0,
    imageData: '',
    notes: '',
    updatedAt: '',
  }));
}

function emptyTombstones(): SyncTombstones {
  return {
    orders: {},
    warehouseItems: {},
    bomRules: {},
    trimBomRules: {},
    lockTypeItems: {},
    productionStock: {},
    users: {},
    subLogs: {},
  };
}

function nowIso(): string {
  return new Date().toISOString();
}

function createInitialDb(): AppDatabaseState {
  return {
    orders: DEFAULT_ORDERS,
    lists: DEFAULT_LISTS,
    warehouseItems: buildDefaultWarehouse(),
    warehouseMovements: [],
    bomRules: DEFAULT_BOM_RULES,
    lockTypeItems: buildDefaultLockTypes(DEFAULT_LISTS.lockTypes),
    productionStock: [],
    productionStockMovements: [],
    users: [],
    settings: { maxUsersLimit: 0 },
    tombstones: emptyTombstones(),
    listsUpdatedAt: '',
    lastUpdatedAt: nowIso(),
    hasCloudSyncSeed: false,
  };
}

function normalizeLoadedDb(parsed: Partial<AppDatabaseState>): AppDatabaseState {
  const fallback = createInitialDb();
  const rawTomb = parsed.tombstones || ({} as Partial<SyncTombstones>);
  const resolvedLists = parsed.lists && Array.isArray(parsed.lists.sizes) ? parsed.lists : fallback.lists;
  const resolvedLocks =
    Array.isArray(parsed.lockTypeItems) && parsed.lockTypeItems.length > 0
      ? parsed.lockTypeItems
      : buildDefaultLockTypes(Array.isArray(resolvedLists.lockTypes) ? resolvedLists.lockTypes : DEFAULT_LISTS.lockTypes);
  return {
    orders: Array.isArray(parsed.orders) ? parsed.orders : fallback.orders,
    lists: resolvedLists,
    warehouseItems: Array.isArray(parsed.warehouseItems) ? parsed.warehouseItems : fallback.warehouseItems,
    warehouseMovements: Array.isArray(parsed.warehouseMovements) ? parsed.warehouseMovements : [],
    bomRules: Array.isArray(parsed.bomRules) && parsed.bomRules.length > 0 ? parsed.bomRules : fallback.bomRules,
    trimBomRules: Array.isArray(parsed.trimBomRules) ? parsed.trimBomRules : [],
    lockTypeItems: resolvedLocks,
    productionStock: Array.isArray(parsed.productionStock) ? parsed.productionStock : [],
    productionStockMovements: Array.isArray(parsed.productionStockMovements) ? parsed.productionStockMovements : [],
    users: Array.isArray(parsed.users) ? parsed.users : [],
    settings: {
      maxUsersLimit: Math.max(0, Math.floor(Number(parsed.settings?.maxUsersLimit) || 0)),
    },
    tombstones: {
      orders: rawTomb.orders && typeof rawTomb.orders === 'object' ? rawTomb.orders : {},
      warehouseItems: rawTomb.warehouseItems && typeof rawTomb.warehouseItems === 'object' ? rawTomb.warehouseItems : {},
      bomRules: rawTomb.bomRules && typeof rawTomb.bomRules === 'object' ? rawTomb.bomRules : {},
      trimBomRules: rawTomb.trimBomRules && typeof rawTomb.trimBomRules === 'object' ? rawTomb.trimBomRules : {},
      lockTypeItems: rawTomb.lockTypeItems && typeof rawTomb.lockTypeItems === 'object' ? rawTomb.lockTypeItems : {},
      productionStock: rawTomb.productionStock && typeof rawTomb.productionStock === 'object' ? rawTomb.productionStock : {},
      users: rawTomb.users && typeof rawTomb.users === 'object' ? rawTomb.users : {},
      subLogs: rawTomb.subLogs && typeof rawTomb.subLogs === 'object' ? rawTomb.subLogs : {},
    },
    listsUpdatedAt: typeof parsed.listsUpdatedAt === 'string' ? parsed.listsUpdatedAt : '',
    lastUpdatedAt: typeof parsed.lastUpdatedAt === 'string' ? parsed.lastUpdatedAt : nowIso(),
    hasCloudSyncSeed: Boolean(parsed.hasCloudSyncSeed || (Array.isArray(parsed.users) && parsed.users.length > 0) || (Array.isArray(parsed.warehouseMovements) && parsed.warehouseMovements.length > 0)),
  };
}

function loadDb(): AppDatabaseState {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  if (!fs.existsSync(DB_FILE)) {
    const initial = createInitialDb();
    fs.writeFileSync(DB_FILE, JSON.stringify(initial, null, 2), 'utf-8');
    return initial;
  }
  try {
    const raw = fs.readFileSync(DB_FILE, 'utf-8');
    const parsed = JSON.parse(raw) as Partial<AppDatabaseState>;
    return normalizeLoadedDb(parsed);
  } catch {
    return createInitialDb();
  }
}

let db: AppDatabaseState = loadDb();
let saveQueue: Promise<void> = Promise.resolve();

const SUPABASE_URL = String(process.env.SUPABASE_URL || '').trim();
const SUPABASE_SERVICE_ROLE_KEY = String(process.env.SUPABASE_SERVICE_ROLE_KEY || '').trim();
let supabaseAdmin: SupabaseClient | null = null;
let supabaseActive = false;

if (SUPABASE_URL.startsWith('http') && SUPABASE_SERVICE_ROLE_KEY.length > 10) {
  try {
    supabaseAdmin = createClient(SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY, {
      auth: { persistSession: false, autoRefreshToken: false },
    });
  } catch (err) {
    console.warn('[Supabase] Failed to create client, falling back to local file:', err);
    supabaseAdmin = null;
  }
}

async function initSupabaseStorage(): Promise<void> {
  if (!supabaseAdmin) return;
  try {
    const { data, error } = await supabaseAdmin
      .from('app_store')
      .select('payload')
      .eq('id', 'main')
      .maybeSingle();
    if (error) {
      console.warn('[Supabase] Read app_store warning (using local JSON fallback):', error.message);
      return;
    }
    supabaseActive = true;
    if (data && data.payload && typeof data.payload === 'object') {
      db = normalizeLoadedDb(data.payload as Partial<AppDatabaseState>);
      await fs.promises.mkdir(DATA_DIR, { recursive: true });
      await fs.promises.writeFile(DB_FILE, JSON.stringify(db, null, 2), 'utf-8');
      console.log('[Supabase] Loaded factory database from app_store.');
    } else {
      const { error: upErr } = await supabaseAdmin
        .from('app_store')
        .upsert({ id: 'main', payload: db, updated_at: nowIso() }, { onConflict: 'id' });
      if (upErr) {
        console.warn('[Supabase] Initial seed warning:', upErr.message);
        supabaseActive = false;
      } else {
        console.log('[Supabase] Initialized empty app_store row with local state.');
      }
    }
  } catch (err) {
    console.warn('[Supabase] Startup connection warning (using local JSON fallback):', err);
  }
}

function persistDb(markDirty = true): Promise<void> {
  if (markDirty) {
    db.lastUpdatedAt = nowIso();
    db.hasCloudSyncSeed = true;
  }
  const snapshot = JSON.stringify(db, null, 2);
  saveQueue = saveQueue.then(async () => {
    await fs.promises.mkdir(DATA_DIR, { recursive: true });
    const tmp = `${DB_FILE}.${process.pid}.tmp`;
    await fs.promises.writeFile(tmp, snapshot, 'utf-8');
    await fs.promises.rename(tmp, DB_FILE);

    if (supabaseAdmin) {
      try {
        const { error } = await supabaseAdmin
          .from('app_store')
          .upsert({ id: 'main', payload: JSON.parse(snapshot), updated_at: nowIso() }, { onConflict: 'id' });
        if (!error) {
          supabaseActive = true;
        } else {
          console.warn('[Supabase] Persist warning:', error.message);
        }
      } catch (err) {
        console.warn('[Supabase] Persist failed:', err);
      }
    }
  });
  return saveQueue;
}

/* -------------------- Security: Fast Salted SHA256 + Signed Bearer Tokens -------------------- */

function hashPassword(password: string, saltHex?: string): { hashHex: string; saltHex: string } {
  const salt = saltHex || crypto.randomBytes(16).toString('hex');
  const saltBuf = Buffer.from(salt, 'hex');
  const digest = crypto.createHash('sha256').update(saltBuf).update(password, 'utf8').digest('hex');
  return { hashHex: digest, saltHex: salt };
}

function verifyPassword(password: string, expectedHashHex: string, saltHex: string): boolean {
  if (!password || !expectedHashHex || !saltHex) return false;
  try {
    const expected = Buffer.from(expectedHashHex, 'hex');
    // Fast SHA256(salt_bytes + password) (32 bytes / 64 hex chars)
    if (expected.length === 32) {
      const saltBuf = Buffer.from(saltHex, 'hex');
      const derived = crypto.createHash('sha256').update(saltBuf).update(password, 'utf8').digest();
      return crypto.timingSafeEqual(derived, expected);
    }
    const derived = crypto.scryptSync(password, saltHex, 64);
    if (derived.length !== expected.length) return false;
    return crypto.timingSafeEqual(derived, expected);
  } catch {
    return false;
  }
}

function signSessionToken(user: StoredUserAccount): string {
  const payload = {
    uid: user.id,
    username: user.username,
    role: user.role,
    exp: Date.now() + TOKEN_TTL_MS,
  };
  const payloadB64 = Buffer.from(JSON.stringify(payload), 'utf-8').toString('base64url');
  const sigB64 = crypto
    .createHmac('sha256', SESSION_SECRET)
    .update(payloadB64)
    .digest('base64url');
  return `${payloadB64}.${sigB64}`;
}

function verifySessionToken(token: string): { uid: number; username: string; exp: number } | null {
  const parts = token.split('.');
  if (parts.length !== 2) return null;
  const [payloadB64, sigB64] = parts;
  if (!payloadB64 || !sigB64) return null;
  const expectedSig = crypto
    .createHmac('sha256', SESSION_SECRET)
    .update(payloadB64)
    .digest('base64url');
  const a = Buffer.from(sigB64, 'utf-8');
  const b = Buffer.from(expectedSig, 'utf-8');
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
  try {
    const parsed = JSON.parse(Buffer.from(payloadB64, 'base64url').toString('utf-8')) as {
      uid?: number;
      username?: string;
      exp?: number;
    };
    if (!parsed.uid || !parsed.exp || Date.now() > parsed.exp) return null;
    return { uid: parsed.uid, username: String(parsed.username || ''), exp: parsed.exp };
  } catch {
    return null;
  }
}

function sanitizePermissions(role: UserRole, input?: Partial<UserPermissions>): UserPermissions {
  if (role === 'admin') {
    return { ...ROLE_PRESETS.admin };
  }
  const base = { ...(ROLE_PRESETS[role] || ROLE_PRESETS.custom) };
  if (input && typeof input === 'object') {
    for (const k of ALL_PERM_KEYS) {
      if (k in input) {
        base[k] = Boolean(input[k]);
      }
    }
  }
  return base;
}

function toPublicUser(user: StoredUserAccount): PublicUserAccount {
  return {
    id: user.id,
    username: user.username,
    fullName: user.fullName,
    role: user.role,
    permissions: sanitizePermissions(user.role, user.permissions),
    maxUsage: user.maxUsage,
    usageCount: user.usageCount,
    isActive: user.isActive,
    lastLogin: user.lastLogin,
    createdAt: user.createdAt,
  };
}

function hasPerm(user: PublicUserAccount | StoredUserAccount | undefined, perm: PermissionKey): boolean {
  if (!user || !user.isActive) return false;
  if (user.role === 'admin') return true;
  return Boolean(user.permissions?.[perm]);
}

function redactOrderForUser(order: DoorOrder, user: StoredUserAccount): DoorOrder {
  if (hasPerm(user, 'finance_view')) return order;
  return {
    ...order,
    doorPriceUsd: 0,
    jarjoobaPriceUsd: 0,
    coversPriceUsd: 0,
    lockPriceUsd: 0,
    exchangeRate: 1700,
    depositInput: 0,
    paymentLogs: [],
  };
}

function requireAuth(req: AuthenticatedRequest, res: Response, next: NextFunction) {
  const hdr = String(req.headers.authorization || '');
  if (!hdr.startsWith('Bearer ')) {
    res.status(401).json({ error: 'يرجى تسجيل الدخول أولاً.' });
    return;
  }
  const token = hdr.slice(7).trim();
  const decoded = verifySessionToken(token);
  if (!decoded) {
    res.status(401).json({ error: 'انتهت صلاحية الجلسة أو رمز الدخول غير صالح.' });
    return;
  }
  const user = db.users.find((u) => u.id === decoded.uid);
  if (!user || !user.isActive) {
    res.status(401).json({ error: 'الحساب غير موجود أو موقوف.' });
    return;
  }
  req.authUser = user;
  next();
}

function requirePerm(perm: PermissionKey) {
  return (req: AuthenticatedRequest, res: Response, next: NextFunction) => {
    if (!req.authUser || !hasPerm(req.authUser, perm)) {
      res.status(403).json({ error: 'ليس لديك صلاحية لتنفيذ هذه العملية.' });
      return;
    }
    next();
  };
}

/* -------------------- Domain Helpers (BOM Sync & Surplus Stock) -------------------- */

function roundQty(n: number): number {
  return Math.round(n * 10000) / 10000;
}

function num0(v: unknown): number {
  const n = Number(v);
  return Number.isFinite(n) && n >= 0 ? n : 0;
}

function int0(v: unknown): number {
  return Math.max(0, Math.floor(num0(v)));
}

function normalizeDigits(raw: string): string {
  return String(raw || '')
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)));
}

function isCncModel(model: string): boolean {
  const s = normalizeDigits(String(model || '').trim());
  return /cnc-[0-9\p{L}]/iu.test(s);
}

function parseDoorHeight(measure: string): number {
  const normalized = normalizeDigits(String(measure || ''));
  const matches = normalized.match(/\d+(?:\.\d+)?/g);
  if (!matches || matches.length === 0) return 210;
  const nums = matches.map((n) => Number(n)).filter((n) => Number.isFinite(n));
  return nums.length > 0 ? Math.max(...nums) : 210;
}

function parseLengthCm(raw: string): number {
  const normalized = normalizeDigits(String(raw || ''));
  const m = normalized.match(/\d+(?:\.\d+)?/);
  if (!m) return 0;
  const val = Number(m[0]);
  return Number.isFinite(val) && val > 0 ? val : 0;
}

function doorSizeBracket(measure: string): BomSizeBracket {
  return parseDoorHeight(measure) <= 215 ? 'small' : 'large';
}

function extractVeneerColorName(itemName: string): string {
  const s = String(itemName || '').trim();
  const stripped = s.replace(/^قشرة(?:\s*خارجية)?(?:\s*[-–:]\s*|\s+)/i, '').trim();
  return stripped || s;
}

function formatVeneerItemName(colorName: string): string {
  const c = String(colorName || '').trim();
  if (!c) return 'قشرة';
  if (/^قشرة(?:\s|$|-)/i.test(c)) return c;
  return `قشرة - ${c}`;
}

function extractEdgeBandName(itemName: string): string {
  const s = String(itemName || '').trim();
  const stripped = s.replace(/^شريط(?:\s*الحافة)?(?:\s*[-–:]\s*|\s+)/i, '').trim();
  return stripped || s;
}

function formatEdgeBandItemName(edgeName: string): string {
  const e = String(edgeName || '').trim();
  if (!e) return 'شريط الحافة';
  if (/^شريط(?:\s|$|-)/i.test(e)) return e;
  return `شريط - ${e}`;
}

function extractFaceModelName(itemName: string): string {
  const s = String(itemName || '').trim();
  const stripped = s
    .replace(/^وجه(?:\s+باب)?(?:\s+جاهز)?(?:\s*91\s*[×*xX]\s*(?:215|235))?(?:\s*[-–:]\s*|\s+)/i, '')
    .trim();
  return stripped || s;
}

function formatFaceItemName(modelName: string, bracket: BomSizeBracket): string {
  const m = extractFaceModelName(modelName);
  const dim = bracket === 'large' ? '91×235' : '91×215';
  if (!m) return `وجه باب جاهز ${bracket === 'large' ? '91*235' : '91*215'}`;
  return `وجه ${dim} - ${m}`;
}

function resolveItemKind(item: Pick<WarehouseItem, 'name' | 'category' | 'itemKind'>): WarehouseItemKind {
  const nm = String(item.name || '').trim();
  if (
    item.itemKind === 'mdf' ||
    item.itemKind === 'veneer' ||
    item.itemKind === 'edge_band' ||
    item.itemKind === 'face_small' ||
    item.itemKind === 'face_large'
  ) {
    return item.itemKind;
  }
  if (/شريط/i.test(nm)) return 'edge_band';
  if (item.itemKind === 'shared') return 'shared';
  const spec = DEFAULT_WAREHOUSE_SPECS.find((s) => s.name === nm);
  if (spec) return spec.itemKind;
  if (/mdf/i.test(nm)) return 'mdf';
  if (/قشرة/i.test(nm)) return 'veneer';
  if (/235/.test(nm) && /وجه/.test(nm)) return 'face_large';
  if (/215/.test(nm) && /وجه/.test(nm)) return 'face_small';
  if (item.category === 'cnc') return 'veneer';
  if (item.category === 'imported') return 'face_large';
  return 'shared';
}

function resolveItemCategory(
  item: Pick<WarehouseItem, 'name' | 'category' | 'itemKind'>,
  bomRules: BomRule[]
): WarehouseCategory {
  if (item.category === 'cnc' || item.category === 'imported' || item.category === 'shared') {
    return item.category;
  }
  const kind = resolveItemKind(item);
  if (kind === 'mdf' || kind === 'veneer') return 'cnc';
  if (kind === 'face_small' || kind === 'face_large') return 'imported';
  if (kind === 'edge_band') return 'shared';
  const usedByCnc = bomRules.some((r) => r.itemName === item.name && r.doorType === 'cnc');
  const usedByImp = bomRules.some((r) => r.itemName === item.name && r.doorType === 'imported');
  if (usedByCnc && usedByImp) return 'shared';
  if (usedByCnc) return 'cnc';
  if (usedByImp) return 'imported';
  return 'shared';
}

function isWarehouseItemCritical(item: WarehouseItem): boolean {
  const inc = Number(item.incomingQty) || 0;
  const cons = Number(item.consumedQty) || 0;
  const minAlert = Number(item.minAlert) || 0;
  const remaining = roundQty(inc - cons);
  const hasActivity = inc > 0 || cons > 0;
  return remaining < 0 || (hasActivity && remaining <= 0) || (hasActivity && minAlert > 0 && remaining <= minAlert);
}

function reverseOrderWarehouseDeduction(
  orderNumber: string,
  items: WarehouseItem[],
  movements: WarehouseMovement[]
): { nextItems: WarehouseItem[]; nextMovements: WarehouseMovement[] } {
  const ono = String(orderNumber || '').trim();
  if (!ono) return { nextItems: items, nextMovements: movements };
  const reverseTotals: Record<string, number> = {};
  const nextMovements: WarehouseMovement[] = [];
  let removedAny = false;
  for (const m of movements) {
    if (String(m.orderNumber || '').trim() === ono && String(m.notes || '').startsWith(AUTO_INVOICE_PREFIX)) {
      reverseTotals[m.itemName] = (reverseTotals[m.itemName] || 0) + (Number(m.qty) || 0);
      removedAny = true;
    } else {
      nextMovements.push(m);
    }
  }
  if (!removedAny) return { nextItems: items, nextMovements: movements };
  const nextItems = items.map((it) => {
    const rev = reverseTotals[it.name];
    if (!rev) return it;
    return { ...it, consumedQty: Math.max(0, roundQty((Number(it.consumedQty) || 0) - rev)) };
  });
  return { nextItems, nextMovements };
}

function syncOrderWarehouseDeduction(
  order: DoorOrder,
  items: WarehouseItem[],
  movements: WarehouseMovement[],
  bomRules: BomRule[],
  previousOrderNumber?: string
): { nextItems: WarehouseItem[]; nextMovements: WarehouseMovement[]; touchedCritical: WarehouseItem[] } {
  let workingItems = items;
  let workingMovements = movements;

  if (previousOrderNumber && previousOrderNumber.trim() !== order.orderNumber.trim()) {
    const revOld = reverseOrderWarehouseDeduction(previousOrderNumber, workingItems, workingMovements);
    workingItems = revOld.nextItems;
    workingMovements = revOld.nextMovements;
  }

  const revCur = reverseOrderWarehouseDeduction(order.orderNumber, workingItems, workingMovements);
  workingItems = [...revCur.nextItems];
  workingMovements = [...revCur.nextMovements];

  const ono = String(order.orderNumber || '').trim();
  if (!ono) return { nextItems: workingItems, nextMovements: workingMovements, touchedCritical: [] };

  const doorsCount = Math.max(0, Number(order.doorsCount) || 0);
  const hasDoors = doorsCount > 0;
  const dtype: BomDoorType = isCncModel(order.model) ? 'cnc' : 'imported';
  const bracket: BomSizeBracket = doorSizeBracket(order.size);
  const jarRawCount = Math.max(0, Number(order.jarjoobaCount) || 0);
  const covRawCount = Math.max(0, Number(order.coversCount) || 0);
  const jarLenCm = parseLengthCm(order.jarjoobaLength);
  const covLenCm = parseLengthCm(order.coversLength);

  const jarIncluded = hasDoors ? Boolean(order.includeJarjooba) || jarRawCount > 0 : jarRawCount > 0;
  const covIncluded = hasDoors ? Boolean(order.includeCovers) || covRawCount > 0 : covRawCount > 0;
  const effJar = hasDoors ? (jarIncluded ? (jarRawCount > 0 ? jarRawCount : doorsCount) : 0) : jarRawCount;
  const effCov = hasDoors ? (covIncluded ? (covRawCount > 0 ? covRawCount : doorsCount) : 0) : covRawCount;

  const findFace = () => {
    const targetKind: WarehouseItemKind = bracket === 'large' ? 'face_large' : 'face_small';
    const cleanModel = extractFaceModelName(order.model).toLowerCase();
    if (!cleanModel) return undefined;
    return workingItems.find(
      (it) =>
        resolveItemKind(it) === targetKind &&
        (it.name.trim().toLowerCase() === order.model.trim().toLowerCase() ||
          extractFaceModelName(it.name).toLowerCase() === cleanModel)
    );
  };

  const matchedFace = hasDoors && dtype === 'imported' ? findFace() : undefined;
  const faceItemName = matchedFace
    ? matchedFace.name
    : order.model.trim()
    ? formatFaceItemName(order.model, bracket)
    : bracket === 'large'
    ? 'وجه باب جاهز 91*235'
    : 'وجه باب جاهز 91*215';

  const rawColor = (order.color || '').trim() || matchedFace?.defaultVeneer || '';
  const cleanColor = extractVeneerColorName(rawColor).toLowerCase();
  const matchedVeneer = cleanColor
    ? workingItems.find(
        (it) =>
          resolveItemKind(it) === 'veneer' &&
          (it.name.trim().toLowerCase() === rawColor.toLowerCase() ||
            extractVeneerColorName(it.name).toLowerCase() === cleanColor)
      )
    : undefined;
  const veneerItemName = matchedVeneer ? matchedVeneer.name : rawColor ? formatVeneerItemName(rawColor) : 'قشرة';

  const rawEdge =
    dtype === 'imported'
      ? (matchedFace?.defaultEdgeBand || '').trim() || rawColor
      : (matchedVeneer?.defaultEdgeBand || '').trim() || rawColor;
  const cleanEdge = extractEdgeBandName(rawEdge).toLowerCase();
  const matchedEdge = cleanEdge
    ? workingItems.find(
        (it) =>
          resolveItemKind(it) === 'edge_band' &&
          (it.name.trim().toLowerCase() === rawEdge.toLowerCase() ||
            extractEdgeBandName(it.name).toLowerCase() === cleanEdge)
      )
    : undefined;
  const edgeItemName = matchedEdge
    ? matchedEdge.name
    : rawEdge
    ? formatEdgeBandItemName(rawEdge)
    : workingItems.find((i) => i.name === 'شريط الحافة')?.name || 'شريط الحافة';

  const lineMap = new Map<
    string,
    { itemName: string; unit: string; qty: number; category: WarehouseCategory; itemKind: WarehouseItemKind; detail: string }
  >();
  const addLine = (
    itemName: string,
    unit: string,
    qty: number,
    category: WarehouseCategory,
    itemKind: WarehouseItemKind,
    detail: string
  ) => {
    const q = roundQty(qty);
    if (q <= 0 || !itemName) return;
    const prev = lineMap.get(itemName);
    if (prev) {
      prev.qty = roundQty(prev.qty + q);
      if (detail && !prev.detail.includes(detail)) prev.detail = `${prev.detail} + ${detail}`;
    } else {
      lineMap.set(itemName, { itemName, unit, qty: q, category, itemKind, detail });
    }
  };

  if (hasDoors) {
    const matchingRules = bomRules.filter((r) => r.doorType === dtype && r.sizeBracket === bracket && r.qtyPerDoor > 0);
    for (const rule of matchingRules) {
      const qtyVal = roundQty((Number(rule.qtyPerDoor) || 0) * doorsCount);
      if (qtyVal <= 0) continue;
      const ruleName = rule.itemName.trim();
      const ruleKind = resolveItemKind({ name: ruleName, category: dtype });
      if (ruleKind === 'veneer') {
        addLine(veneerItemName, rule.unit || 'm2', qtyVal, 'cnc', 'veneer', `باب CNC × ${doorsCount}`);
      } else if (ruleKind === 'face_small' || ruleKind === 'face_large') {
        addLine(faceItemName, rule.unit || 'قطعة', qtyVal, 'imported', bracket === 'large' ? 'face_large' : 'face_small', `وجه جاهز × ${doorsCount}`);
      } else if (ruleKind === 'mdf') {
        const mdfItem = workingItems.find((it) => it.name === 'لوح MDF 280*210') || workingItems.find((it) => resolveItemKind(it) === 'mdf');
        addLine(mdfItem ? mdfItem.name : 'لوح MDF 280*210', rule.unit || 'قطعة', qtyVal, 'cnc', 'mdf', `باب CNC × ${doorsCount}`);
      } else if (ruleKind === 'edge_band') {
        addLine(edgeItemName, rule.unit || 'm', qtyVal, 'shared', 'edge_band', `${doorsCount} باب`);
      } else {
        addLine(ruleName, rule.unit || 'قطعة', qtyVal, 'shared', 'shared', `${doorsCount} باب`);
      }
    }
  }

  if (effJar > 0) {
    if (hasDoors) {
      const l = jarLenCm > 0 ? jarLenCm : 210;
      const perDoor = l <= 210 ? 2 : l <= 240 ? 2 : l <= 270 ? 2.5 : 3;
      addLine(veneerItemName, 'm2', effJar * perDoor, 'cnc', 'veneer', `جرجوب (${l}) × ${effJar}`);
    } else if (jarLenCm > 0) {
      addLine(veneerItemName, 'm2', effJar * (jarLenCm / 100) * 0.4, 'cnc', 'veneer', `جرجوب منفرد ${jarLenCm}سم × ${effJar}`);
    }
  }

  if (effCov > 0) {
    if (hasDoors) {
      const l = covLenCm > 0 ? covLenCm : 230;
      const perDoor = l <= 230 ? 3 : l <= 250 ? 3.25 : l <= 300 ? 3.8 : 4;
      addLine(veneerItemName, 'm2', effCov * perDoor, 'cnc', 'veneer', `كفرات (${l}) × ${effCov}`);
    } else if (covLenCm > 0) {
      addLine(veneerItemName, 'm2', effCov * (covLenCm / 100) * 0.3, 'cnc', 'veneer', `كفرات منفردة ${covLenCm}سم × ${effCov}`);
    }
  }

  const lines = Array.from(lineMap.values());
  if (lines.length === 0) {
    return { nextItems: workingItems, nextMovements: workingMovements, touchedCritical: [] };
  }

  const dtStr = String(order.orderDate || '').trim() || new Date().toISOString().slice(0, 10);
  const headerTag = hasDoors
    ? `${dtype === 'cnc' ? 'CNC' : 'وجه جاهز'} (${order.size || 'قياسي'}) × ${doorsCount} باب`
    : 'جرجوب/كفرات منفرد';
  const touchedNames = new Set<string>();
  const addedMovements: WarehouseMovement[] = [];
  const nowBase = Date.now();

  lines.forEach((line, idx) => {
    touchedNames.add(line.itemName);
    const existingIdx = workingItems.findIndex((it) => it.name === line.itemName);
    if (existingIdx >= 0) {
      const existing = workingItems[existingIdx];
      workingItems[existingIdx] = { ...existing, consumedQty: roundQty((Number(existing.consumedQty) || 0) + line.qty) };
    } else {
      workingItems.push({
        id: `wh-auto-${nowBase}-${idx}`,
        name: line.itemName,
        unit: line.unit,
        incomingQty: 0,
        consumedQty: line.qty,
        minAlert: 0,
        category: line.category,
        itemKind: line.itemKind,
      });
    }
    addedMovements.push({
      id: `wm-auto-${nowBase}-${idx}-${crypto.randomBytes(2).toString('hex')}`,
      date: dtStr,
      itemName: line.itemName,
      type: 'مستهلك',
      qty: line.qty,
      orderNumber: ono,
      notes: `${AUTO_INVOICE_PREFIX} ${headerTag} — ${line.detail}`,
      category: line.category,
    });
  });

  const nextMovements = [...addedMovements, ...workingMovements];
  const touchedCritical = workingItems.filter((it) => touchedNames.has(it.name) && isWarehouseItemCritical(it));
  return { nextItems: workingItems, nextMovements, touchedCritical };
}

function getStrictProducedTotals(order: DoorOrder) {
  const logs = Array.isArray(order.productionLogs) ? order.productionLogs : [];
  if (logs.length === 0) return { doors: 0, jarjooba: 0, covers: 0 };
  return logs.reduce(
    (acc, l) => ({
      doors: acc.doors + int0(l.doorsQty),
      jarjooba: acc.jarjooba + int0(l.jarjoobaQty),
      covers: acc.covers + int0(l.coversQty),
    }),
    { doors: 0, jarjooba: 0, covers: 0 }
  );
}

function transferSurplusToStock(order: DoorOrder) {
  const ono = String(order.orderNumber || '').trim();
  if (!ono) return;
  const dn = int0(order.doorsCount);
  const jn = int0(order.jarjoobaCount);
  const kn = int0(order.coversCount);
  const dg = int0(order.deliveredDoors);
  const jg = int0(order.deliveredJarjooba);
  const kg = int0(order.deliveredCovers);
  if (!(dg >= dn && jg >= jn && kg >= kn)) return;

  const prod = getStrictProducedTotals(order);
  const specs: Array<{ itemType: 'باب' | 'جرجوبة' | 'كفرات'; measure: string; color: string; model: string; rawQty: number }> = [
    { itemType: 'باب', measure: order.size || '', color: order.color || '', model: order.model || '', rawQty: Math.max(0, prod.doors - dn) },
    { itemType: 'جرجوبة', measure: order.jarjoobaLength || '210', color: order.color || '', model: '', rawQty: Math.max(0, prod.jarjooba - jn) },
    { itemType: 'كفرات', measure: order.coversLength || '230', color: order.color || '', model: '', rawQty: Math.max(0, prod.covers - kn) },
  ];

  const todayStr = new Date().toISOString().slice(0, 10);
  for (const sp of specs) {
    const existing = db.productionStock.find(
      (s) =>
        s.sourceOrderNo === ono &&
        s.itemType === sp.itemType &&
        s.measure === sp.measure &&
        s.color === sp.color &&
        s.model === sp.model
    );
    if (existing) {
      const mvs = db.productionStockMovements.filter((m) => m.stockId === existing.id);
      const locked = mvs.some((m) => m.moveType === 'مسح' || m.moveType === 'تعديل جرد');
      if (locked) continue;
      const usedQty = mvs
        .filter((m) => m.moveType === 'استخدام لطلب')
        .reduce((acc, m) => acc + int0(m.qty), 0);
      existing.qty = Math.max(0, sp.rawQty - usedQty);
    } else if (sp.rawQty > 0) {
      db.productionStock.push({
        id: `ps-${Date.now()}-${crypto.randomBytes(2).toString('hex')}`,
        itemType: sp.itemType,
        measure: sp.measure,
        color: sp.color,
        model: sp.model,
        qty: sp.rawQty,
        sourceOrderNo: ono,
        createdDate: todayStr,
        notes: 'فائض بعد التسليم الكلي',
      });
    }
  }
}

function getNextOrderNumber(orders: DoorOrder[]): string {
  const nums = orders.map((o) => Number(o.orderNumber)).filter((n) => Number.isFinite(n));
  const maxId = nums.length > 0 ? Math.max(...nums) : 400;
  return String(maxId + 1);
}

/* -------------------- Express Server & Routes -------------------- */

async function startServer() {
  await initSupabaseStorage();
  const app = express();
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '15mb' }));

  // Health & Sync backend status
  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, storageBackend: supabaseActive ? 'supabase' : 'local' });
  });

  app.get('/api/sync/status', requireAuth, (_req, res) => {
    res.json({
      storageBackend: supabaseActive ? 'supabase' : 'local',
      supabaseConfigured: Boolean(supabaseAdmin),
      lastSyncedAt: db.lastUpdatedAt || '',
      ordersCount: db.orders.length,
    });
  });

  // Auth status (check if first-run Admin bootstrap is required)
  app.get('/api/auth/status', (_req, res) => {
    res.json({ needsBootstrap: db.users.length === 0 });
  });

  // One-time atomic Admin claim on fresh install (never works once any user exists)
  app.post('/api/auth/bootstrap', async (req, res) => {
    if (db.users.length > 0) {
      res.status(409).json({ error: 'تم إعداد حساب المدير مسبقاً. يرجى تسجيل الدخول.' });
      return;
    }
    const username = String(req.body?.username || '').trim();
    const password = String(req.body?.password || '');
    const fullName = String(req.body?.fullName || 'المدير العام').trim() || 'المدير العام';
    if (username.length < 2 || password.length < 4) {
      res.status(400).json({ error: 'اسم المستخدم (حرفان على الأقل) وكلمة المرور (4 أحرف على الأقل) مطلوبان.' });
      return;
    }
    const { hashHex, saltHex } = hashPassword(password);
    const nowStr = new Date().toISOString().slice(0, 16).replace('T', ' ');
    const adminUser: StoredUserAccount = {
      id: 1,
      username,
      fullName,
      role: 'admin',
      permissions: { ...ROLE_PRESETS.admin },
      maxUsage: 0,
      usageCount: 1,
      isActive: true,
      lastLogin: nowStr,
      createdAt: nowStr,
      passwordHash: hashHex,
      passwordSalt: saltHex,
    };
    db.users.push(adminUser);
    await persistDb();
    const token = signSessionToken(adminUser);
    res.json({ token, user: toPublicUser(adminUser) });
  });

  // Login with username + password (checks isActive and maxUsage)
  app.post('/api/auth/login', async (req, res) => {
    if (db.users.length === 0) {
      res.status(409).json({ error: 'لا يوجد حساب مدير بعد. يرجى إنشاء حساب المدير أولاً.' });
      return;
    }
    const username = String(req.body?.username || '').trim().toLowerCase();
    const password = String(req.body?.password || '');
    if (!username || !password) {
      res.status(400).json({ error: 'يرجى إدخال اسم المستخدم وكلمة المرور.' });
      return;
    }
    const user = db.users.find((u) => u.username.trim().toLowerCase() === username);
    if (!user || !verifyPassword(password, user.passwordHash, user.passwordSalt)) {
      res.status(401).json({ error: 'اسم المستخدم أو كلمة المرور غير صحيحة.' });
      return;
    }
    if (!user.isActive) {
      res.status(403).json({ error: 'تم إيقاف هذا الحساب من قِبل المدير.' });
      return;
    }
    if (user.maxUsage > 0 && user.usageCount >= user.maxUsage) {
      res.status(403).json({ error: `انتهى عدد مرات الاستخدام المسموح لهذا الحساب (${user.usageCount}/${user.maxUsage}).` });
      return;
    }
    user.usageCount = (user.usageCount || 0) + 1;
    user.lastLogin = new Date().toISOString().slice(0, 16).replace('T', ' ');
    await persistDb();
    const token = signSessionToken(user);
    res.json({ token, user: toPublicUser(user) });
  });

  app.post('/api/auth/logout', (_req, res) => {
    res.json({ ok: true });
  });

  app.get('/api/auth/me', requireAuth, (req: AuthenticatedRequest, res) => {
    res.json({ user: toPublicUser(req.authUser!) });
  });

  // Self-service profile update: display name (fullName) + optional password change (username stays Admin-only)
  app.post('/api/auth/profile', requireAuth, async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const nextFullName = String(req.body?.fullName ?? user.fullName).trim() || user.username;
    const currentPassword = String(req.body?.currentPassword || '');
    const newPassword = String(req.body?.newPassword || '');
    if (newPassword.length > 0) {
      if (!verifyPassword(currentPassword, user.passwordHash, user.passwordSalt)) {
        res.status(400).json({ error: 'كلمة المرور الحالية غير صحيحة.' });
        return;
      }
      if (newPassword.length < 4) {
        res.status(400).json({ error: 'كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل.' });
        return;
      }
      const { hashHex, saltHex } = hashPassword(newPassword);
      user.passwordHash = hashHex;
      user.passwordSalt = saltHex;
    }
    const stamp = nowIso();
    user.fullName = nextFullName;
    user.updatedAt = stamp;
    user.permissionsUpdatedAt = stamp;
    await persistDb();
    res.json({ user: toPublicUser(user), token: signSessionToken(user) });
  });

  // Bootstrap operational data (role-filtered & financially redacted for non-finance users)
  app.get('/api/bootstrap', requireAuth, (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const canViewOrders = hasPerm(user, 'orders_view') || hasPerm(user, 'stats') || hasPerm(user, 'alerts');
    const orders = canViewOrders ? db.orders.map((o) => redactOrderForUser(o, user)) : [];
    const canWarehouse = hasPerm(user, 'warehouse') || hasPerm(user, 'orders_edit') || hasPerm(user, 'alerts');
    const canProdStock = hasPerm(user, 'production_stock') || hasPerm(user, 'stats');

    res.json({
      user: toPublicUser(user),
      orders,
      warehouseItems: canWarehouse ? db.warehouseItems : [],
      warehouseMovements: hasPerm(user, 'warehouse') ? db.warehouseMovements : [],
      bomRules: canWarehouse ? db.bomRules : [],
      lockTypeItems: canWarehouse ? db.lockTypeItems || [] : [],
      lists: db.lists,
      productionStock: canProdStock ? db.productionStock.filter((s) => s.qty > 0) : [],
      productionStockMovements: canProdStock ? db.productionStockMovements : [],
    });
  });

  app.post('/api/bootstrap/delta', requireAuth, (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const canViewOrders = hasPerm(user, 'orders_view') || hasPerm(user, 'stats') || hasPerm(user, 'alerts');
    const orders = canViewOrders ? db.orders.map((o) => redactOrderForUser(o, user)) : [];
    const canWarehouse = hasPerm(user, 'warehouse') || hasPerm(user, 'orders_edit') || hasPerm(user, 'alerts');
    const canProdStock = hasPerm(user, 'production_stock') || hasPerm(user, 'stats');

    const snapshot = {
      user: toPublicUser(user),
      orders,
      warehouseItems: canWarehouse ? db.warehouseItems : [],
      warehouseMovements: hasPerm(user, 'warehouse') ? db.warehouseMovements : [],
      bomRules: canWarehouse ? db.bomRules : [],
      lockTypeItems: canWarehouse ? db.lockTypeItems || [] : [],
      lists: db.lists,
      productionStock: canProdStock ? db.productionStock.filter((s) => s.qty > 0) : [],
      productionStockMovements: canProdStock ? db.productionStockMovements : [],
    };
    const serverHash = crypto.createHash('sha256').update(JSON.stringify(snapshot)).digest('hex');
    const knownHash = String(req.body?.knownHash || '');
    if (knownHash && knownHash === serverHash) {
      res.json({ unchanged: true, serverHash, lastSyncedAt: db.lastUpdatedAt || '' });
      return;
    }

    const knownOrderHashes =
      req.body?.knownOrderHashes && typeof req.body.knownOrderHashes === 'object'
        ? (req.body.knownOrderHashes as Record<string, string>)
        : {};
    const orderServerHashes: Record<string, string> = {};
    const changedOrders: DoorOrder[] = [];
    const presentOrderIds: string[] = [];
    for (const o of orders) {
      const oh = crypto.createHash('sha256').update(JSON.stringify(o)).digest('hex');
      orderServerHashes[o.id] = oh;
      presentOrderIds.push(o.id);
      if (knownOrderHashes[o.id] !== oh) {
        changedOrders.push(o);
      }
    }

    if (Object.keys(knownOrderHashes).length > 0) {
      res.json({
        unchanged: false,
        delta: true,
        serverHash,
        lastSyncedAt: db.lastUpdatedAt || '',
        orderServerHashes,
        changedOrders,
        presentOrderIds,
        user: snapshot.user,
        warehouseItems: snapshot.warehouseItems,
        warehouseMovements: snapshot.warehouseMovements,
        bomRules: snapshot.bomRules,
        lockTypeItems: snapshot.lockTypeItems,
        lists: snapshot.lists,
        productionStock: snapshot.productionStock,
        productionStockMovements: snapshot.productionStockMovements,
      });
      return;
    }

    res.json({
      unchanged: false,
      serverHash,
      orderServerHashes,
      lastSyncedAt: db.lastUpdatedAt || '',
      ...snapshot,
    });
  });

  /* -------------------- Orders CRUD & Workflow Routes -------------------- */

  app.post('/api/orders', requireAuth, requirePerm('orders_edit'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const body = req.body as Partial<DoorOrder>;
    const customerName = String(body.customerName || '').trim();
    if (!customerName) {
      res.status(400).json({ error: 'يرجى إدخال اسم العميل.' });
      return;
    }
    const reqDoors = int0(body.doorsCount);
    const reqJar = int0(body.jarjoobaCount);
    const reqCov = int0(body.coversCount);
    const inDelDoors = int0(body.deliveredDoors);
    const inDelJar = int0(body.deliveredJarjooba);
    const inDelCov = int0(body.deliveredCovers);
    const inProd = getStrictProducedTotals({ productionLogs: Array.isArray(body.productionLogs) ? body.productionLogs : [] } as DoorOrder);
    if (inDelDoors > reqDoors || inDelJar > reqJar || inDelCov > reqCov) {
      res.status(400).json({ error: 'التسليم أكبر من الطلب' });
      return;
    }
    if (inDelDoors > inProd.doors || inDelJar > inProd.jarjooba || inDelCov > inProd.covers) {
      res.status(400).json({ error: 'التسليم أكبر من التصنيع' });
      return;
    }
    const rawNum = String(body.orderNumber || '').trim();
    const duplicate = !rawNum || db.orders.some((o) => o.orderNumber.trim() === rawNum);
    const finalNum = duplicate ? getNextOrderNumber(db.orders) : rawNum;
    const canFinance = hasPerm(user, 'finance_view');

    const newOrder: DoorOrder = {
      id: `order-${Date.now()}-${crypto.randomBytes(2).toString('hex')}`,
      orderNumber: finalNum,
      orderDate: String(body.orderDate || new Date().toISOString().slice(0, 10)),
      customerName,
      phone: String(body.phone || ''),
      governorate: String(body.governorate || 'كربلاء المقدسة'),
      size: String(body.size || ''),
      model: String(body.model || ''),
      color: String(body.color || ''),
      doorsCount: int0(body.doorsCount),
      doorPriceUsd: canFinance ? num0(body.doorPriceUsd) : 0,
      jarjoobaCount: int0(body.jarjoobaCount),
      jarjoobaPriceUsd: canFinance ? num0(body.jarjoobaPriceUsd) : 0,
      coversCount: int0(body.coversCount),
      coversPriceUsd: canFinance ? num0(body.coversPriceUsd) : 0,
      jarjoobaLength: String(body.jarjoobaLength || ''),
      coversLength: String(body.coversLength || ''),
      jarjoobaWidth: String(body.jarjoobaWidth || ''),
      lockType: String(body.lockType || 'نعم'),
      lockCount: int0(body.lockCount),
      lockPriceUsd: canFinance ? num0(body.lockPriceUsd) : 0,
      currency: canFinance && body.currency === 'USD' ? 'USD' : 'IQD',
      exchangeRate: canFinance && num0(body.exchangeRate) > 0 ? num0(body.exchangeRate) : 1700,
      depositInput: canFinance ? num0(body.depositInput) : 0,
      manufacturingDate: String(body.manufacturingDate || new Date().toISOString().slice(0, 10)),
      deliveryDate: String(body.deliveryDate || new Date().toISOString().slice(0, 10)),
      deliveredDoors: 0,
      deliveredJarjooba: 0,
      deliveredCovers: 0,
      producedDoors: 0,
      producedJarjooba: 0,
      producedCovers: 0,
      productionLogs: [],
      deliveryLogs: [],
      paymentLogs: [],
      receiverName: String(body.receiverName || ''),
      notes: String(body.notes || ''),
      deliveryStatus: 'قيد التصنيع',
      doorImage: String(body.doorImage || ''),
      includeJarjooba: Boolean(body.includeJarjooba),
      includeCovers: Boolean(body.includeCovers),
      updatedAt: nowIso(),
    };

    if (db.tombstones?.orders?.[newOrder.orderNumber]) {
      delete db.tombstones.orders[newOrder.orderNumber];
    }

    db.orders.unshift(newOrder);
    const whSync = syncOrderWarehouseDeduction(newOrder, db.warehouseItems, db.warehouseMovements, db.bomRules);
    db.warehouseItems = whSync.nextItems;
    db.warehouseMovements = whSync.nextMovements;
    await persistDb();

    res.json({
      order: redactOrderForUser(newOrder, user),
      warehouseItems: db.warehouseItems,
      warehouseMovements: hasPerm(user, 'warehouse') ? db.warehouseMovements : [],
      touchedCritical: whSync.touchedCritical,
    });
  });

  app.put('/api/orders/:id', requireAuth, requirePerm('orders_edit'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const idx = db.orders.findIndex((o) => o.id === req.params.id);
    if (idx < 0) {
      res.status(404).json({ error: 'الطلب غير موجود.' });
      return;
    }
    const existing = db.orders[idx];
    const body = req.body as Partial<DoorOrder> & { expectedUpdatedAt?: string };
    if (
      body.expectedUpdatedAt &&
      existing.updatedAt &&
      body.expectedUpdatedAt !== existing.updatedAt
    ) {
      res.status(409).json({
        error: 'تم تعديل هذا الطلب من جهاز آخر قبل حفظك — يرجى تحديث البيانات والمحاولة مرة أخرى.',
      });
      return;
    }
    const canFinance = hasPerm(user, 'finance_view');
    const customerName = String(body.customerName ?? existing.customerName).trim();
    if (!customerName) {
      res.status(400).json({ error: 'يرجى إدخال اسم العميل.' });
      return;
    }

    // FIX1: preserve immutable orderNumber on edit
    const updated: DoorOrder = {
      ...existing,
      orderDate: String(body.orderDate ?? existing.orderDate),
      customerName,
      phone: String(body.phone ?? existing.phone),
      governorate: String(body.governorate ?? existing.governorate),
      size: String(body.size ?? existing.size),
      model: String(body.model ?? existing.model),
      color: String(body.color ?? existing.color),
      doorsCount: body.doorsCount !== undefined ? int0(body.doorsCount) : existing.doorsCount,
      jarjoobaCount: body.jarjoobaCount !== undefined ? int0(body.jarjoobaCount) : existing.jarjoobaCount,
      coversCount: body.coversCount !== undefined ? int0(body.coversCount) : existing.coversCount,
      jarjoobaLength: String(body.jarjoobaLength ?? existing.jarjoobaLength),
      coversLength: String(body.coversLength ?? existing.coversLength),
      jarjoobaWidth: String(body.jarjoobaWidth ?? existing.jarjoobaWidth),
      lockType: String(body.lockType ?? existing.lockType),
      lockCount: body.lockCount !== undefined ? int0(body.lockCount) : existing.lockCount,
      manufacturingDate: String(body.manufacturingDate ?? existing.manufacturingDate),
      deliveryDate: String(body.deliveryDate ?? existing.deliveryDate),
      receiverName: String(body.receiverName ?? existing.receiverName),
      notes: String(body.notes ?? existing.notes),
      doorImage: body.doorImage !== undefined ? String(body.doorImage) : existing.doorImage,
      includeJarjooba: body.includeJarjooba !== undefined ? Boolean(body.includeJarjooba) : existing.includeJarjooba,
      includeCovers: body.includeCovers !== undefined ? Boolean(body.includeCovers) : existing.includeCovers,
      doorPriceUsd: canFinance && body.doorPriceUsd !== undefined ? num0(body.doorPriceUsd) : existing.doorPriceUsd,
      jarjoobaPriceUsd: canFinance && body.jarjoobaPriceUsd !== undefined ? num0(body.jarjoobaPriceUsd) : existing.jarjoobaPriceUsd,
      coversPriceUsd: canFinance && body.coversPriceUsd !== undefined ? num0(body.coversPriceUsd) : existing.coversPriceUsd,
      lockPriceUsd: canFinance && body.lockPriceUsd !== undefined ? num0(body.lockPriceUsd) : existing.lockPriceUsd,
      currency: canFinance && (body.currency === 'USD' || body.currency === 'IQD') ? body.currency : existing.currency,
      exchangeRate:
        canFinance && body.exchangeRate !== undefined && num0(body.exchangeRate) > 0
          ? num0(body.exchangeRate)
          : existing.exchangeRate,
      depositInput:
        canFinance && !(existing.paymentLogs && existing.paymentLogs.length > 0) && body.depositInput !== undefined
          ? num0(body.depositInput)
          : existing.depositInput,
      updatedAt: nowIso(),
    };

    const existingProd = getStrictProducedTotals(updated);
    const delChecks = [
      { label: 'الأبواب', del: int0(updated.deliveredDoors), req: int0(updated.doorsCount), prod: existingProd.doors },
      { label: 'الجراجيب', del: int0(updated.deliveredJarjooba), req: int0(updated.jarjoobaCount), prod: existingProd.jarjooba },
      { label: 'الكفرات', del: int0(updated.deliveredCovers), req: int0(updated.coversCount), prod: existingProd.covers },
    ];
    for (const c of delChecks) {
      if (c.del > c.req) {
        res.status(400).json({ error: `التسليم أكبر من الطلب (${c.label}: المسلم ${c.del} / المطلوب ${c.req})` });
        return;
      }
      if (c.del > c.prod) {
        res.status(400).json({ error: `التسليم أكبر من التصنيع (${c.label}: المسلم ${c.del} / المصنّع ${c.prod})` });
        return;
      }
    }

    db.orders[idx] = updated;
    const whSync = syncOrderWarehouseDeduction(updated, db.warehouseItems, db.warehouseMovements, db.bomRules, existing.orderNumber);
    db.warehouseItems = whSync.nextItems;
    db.warehouseMovements = whSync.nextMovements;
    await persistDb();

    res.json({
      order: redactOrderForUser(updated, user),
      warehouseItems: db.warehouseItems,
      warehouseMovements: hasPerm(user, 'warehouse') ? db.warehouseMovements : [],
      touchedCritical: whSync.touchedCritical,
    });
  });

  app.delete('/api/orders/:id', requireAuth, requirePerm('orders_delete'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const idx = db.orders.findIndex((o) => o.id === req.params.id);
    if (idx < 0) {
      res.status(404).json({ error: 'الطلب غير موجود.' });
      return;
    }
    const existing = db.orders[idx];
    db.orders.splice(idx, 1);
    if (!db.tombstones) db.tombstones = emptyTombstones();
    db.tombstones.orders[existing.orderNumber] = nowIso();
    const whRev = reverseOrderWarehouseDeduction(existing.orderNumber, db.warehouseItems, db.warehouseMovements);
    db.warehouseItems = whRev.nextItems;
    db.warehouseMovements = whRev.nextMovements;
    await persistDb();
    res.json({
      deletedOrderNumber: existing.orderNumber,
      warehouseItems: db.warehouseItems,
      warehouseMovements: hasPerm(user, 'warehouse') ? db.warehouseMovements : [],
    });
  });

  app.post('/api/orders/import-batch', requireAuth, requirePerm('orders_edit'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    if (!hasPerm(user, 'export_excel')) {
      res.status(403).json({ error: 'ليست لديك صلاحية استيراد Excel.' });
      return;
    }
    const rawOrders = Array.isArray(req.body?.orders) ? (req.body.orders as DoorOrder[]) : [];
    if (rawOrders.length === 0) {
      res.status(400).json({ error: 'لا توجد طلبات صالحة للاستيراد.' });
      return;
    }
    const sanitized = rawOrders.slice(0, 500).map((o, idx) => ({
      ...o,
      id: o.id || `xlsx-${Date.now()}-${idx}`,
      orderNumber: String(o.orderNumber || getNextOrderNumber(db.orders)),
      customerName: String(o.customerName || 'عميل مستورد').trim(),
      doorsCount: int0(o.doorsCount),
      jarjoobaCount: int0(o.jarjoobaCount),
      coversCount: int0(o.coversCount),
      lockCount: int0(o.lockCount),
      doorPriceUsd: num0(o.doorPriceUsd),
      jarjoobaPriceUsd: num0(o.jarjoobaPriceUsd),
      coversPriceUsd: num0(o.coversPriceUsd),
      lockPriceUsd: num0(o.lockPriceUsd),
      depositInput: num0(o.depositInput),
      exchangeRate: num0(o.exchangeRate) > 0 ? num0(o.exchangeRate) : 1700,
    }));
    db.orders = [...sanitized, ...db.orders];
    await persistDb();
    res.json({
      importedCount: sanitized.length,
      orders: db.orders.map((o) => redactOrderForUser(o, user)),
    });
  });

  app.post('/api/orders/:id/production', requireAuth, requirePerm('production'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const idx = db.orders.findIndex((o) => o.id === req.params.id);
    if (idx < 0) {
      res.status(404).json({ error: 'الطلب غير موجود.' });
      return;
    }
    const existing = db.orders[idx];
    const rawLogs = Array.isArray(req.body?.productionLogs) ? (req.body.productionLogs as ProductionLog[]) : [];
    const existingLogs = existing.productionLogs || [];
    const existingById = new Map(existingLogs.map((l) => [l.id, l]));

    const cleanLogs: ProductionLog[] = [];
    for (let i = 0; i < rawLogs.length; i++) {
      const l = rawLogs[i];
      const lid = String(l.id || `prod-${Date.now()}-${i}`);
      const prev = existingById.get(lid);
      if (prev) {
        if (
          int0(l.doorsQty) !== int0(prev.doorsQty) ||
          int0(l.jarjoobaQty) !== int0(prev.jarjoobaQty) ||
          int0(l.coversQty) !== int0(prev.coversQty)
        ) {
          res.status(400).json({
            error: 'وجبة الإنتاج المسجلة ثابتة ولا يمكن تعديلها — لإجراء تصحيح احذف الوجبة وأدخلها من جديد.',
          });
          return;
        }
        cleanLogs.push(prev);
      } else {
        cleanLogs.push({
          id: lid,
          date: String(l.date || new Date().toISOString().slice(0, 10)),
          doorsQty: int0(l.doorsQty),
          jarjoobaQty: int0(l.jarjoobaQty),
          coversQty: int0(l.coversQty),
          notes: String(l.notes || ''),
        });
      }
    }

    const nextPd = cleanLogs.reduce((s, l) => s + l.doorsQty, 0);
    const nextPj = cleanLogs.reduce((s, l) => s + l.jarjoobaQty, 0);
    const nextPk = cleanLogs.reduce((s, l) => s + l.coversQty, 0);

    if (
      nextPd < int0(existing.deliveredDoors) ||
      nextPj < int0(existing.deliveredJarjooba) ||
      nextPk < int0(existing.deliveredCovers)
    ) {
      res.status(400).json({
        error: 'لا يمكن حذف وجبة الإنتاج هذه لأن جزءاً منها تم تسليمه للعميل في قائمة الاستلام.',
      });
      return;
    }

    const keptIds = new Set(cleanLogs.map((l) => l.id));
    if (!db.tombstones) db.tombstones = emptyTombstones();
    for (const old of existingLogs) {
      if (old.id && !keptIds.has(old.id)) db.tombstones.subLogs[old.id] = nowIso();
    }
    const order = { ...existing, productionLogs: cleanLogs, updatedAt: nowIso() };
    const prod = getStrictProducedTotals(order);
    order.producedDoors = prod.doors;
    order.producedJarjooba = prod.jarjooba;
    order.producedCovers = prod.covers;
    db.orders[idx] = order;
    transferSurplusToStock(order);
    await persistDb();
    res.json({ order: redactOrderForUser(order, user) });
  });

  app.post('/api/orders/:id/delivery', requireAuth, requirePerm('delivery'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const idx = db.orders.findIndex((o) => o.id === req.params.id);
    if (idx < 0) {
      res.status(404).json({ error: 'الطلب غير موجود.' });
      return;
    }
    const existing = db.orders[idx];
    const rawLogs = Array.isArray(req.body?.deliveryLogs) ? (req.body.deliveryLogs as DeliveryLog[]) : [];
    const existingDelById = new Map((existing.deliveryLogs || []).map((l) => [l.id, l]));
    const cleanLogs: DeliveryLog[] = [];
    for (let i = 0; i < rawLogs.length; i++) {
      const l = rawLogs[i];
      const lid = String(l.id || `deliv-${Date.now()}-${i}`);
      const prev = existingDelById.get(lid);
      if (prev) {
        if (
          int0(l.doorsQty) !== int0(prev.doorsQty) ||
          int0(l.jarjoobaQty) !== int0(prev.jarjoobaQty) ||
          int0(l.coversQty) !== int0(prev.coversQty)
        ) {
          res.status(400).json({
            error: 'وجبة الاستلام المسجلة ثابتة ولا يمكن تعديلها — لإجراء تصحيح احذف الوجبة وأدخلها من جديد.',
          });
          return;
        }
        cleanLogs.push(prev);
      } else {
        cleanLogs.push({
          id: lid,
          date: String(l.date || new Date().toISOString().slice(0, 10)),
          doorsQty: int0(l.doorsQty),
          jarjoobaQty: int0(l.jarjoobaQty),
          coversQty: int0(l.coversQty),
          receiverName: String(l.receiverName || '').trim(),
          notes: String(l.notes || ''),
        });
      }
    }
    const totDoors = cleanLogs.reduce((s, l) => s + l.doorsQty, 0);
    const totJar = cleanLogs.reduce((s, l) => s + l.jarjoobaQty, 0);
    const totCov = cleanLogs.reduce((s, l) => s + l.coversQty, 0);

    // Server-side validation against ordered limits & strict production logs
    const prod = getStrictProducedTotals(existing);
    if (
      totDoors > int0(existing.doorsCount) ||
      totJar > int0(existing.jarjoobaCount) ||
      totCov > int0(existing.coversCount)
    ) {
      res.status(400).json({ error: 'التسليم أكبر من الطلب' });
      return;
    }
    if (totDoors > prod.doors || totJar > prod.jarjooba || totCov > prod.covers) {
      res.status(400).json({ error: 'التسليم أكبر من التصنيع' });
      return;
    }

    const keptDelIds = new Set(cleanLogs.map((l) => l.id));
    if (!db.tombstones) db.tombstones = emptyTombstones();
    for (const old of existing.deliveryLogs || []) {
      if (old.id && !keptDelIds.has(old.id)) db.tombstones.subLogs[old.id] = nowIso();
    }

    let lastReceiver = existing.receiverName || '';
    for (const l of cleanLogs) {
      if (l.receiverName) lastReceiver = l.receiverName;
    }
    const totalReq = int0(existing.doorsCount) + int0(existing.jarjoobaCount) + int0(existing.coversCount);
    const totalDel = totDoors + totJar + totCov;
    let status: DeliveryStatus = 'قيد التصنيع';
    if (totalDel > 0) {
      const dDone = int0(existing.doorsCount) === 0 || totDoors >= int0(existing.doorsCount);
      const jDone = int0(existing.jarjoobaCount) === 0 || totJar >= int0(existing.jarjoobaCount);
      const cDone = int0(existing.coversCount) === 0 || totCov >= int0(existing.coversCount);
      status = totalReq > 0 && dDone && jDone && cDone ? 'تم الاستلام' : 'مستلم جزئياً';
    }

    const updated: DoorOrder = {
      ...existing,
      deliveredDoors: totDoors,
      deliveredJarjooba: totJar,
      deliveredCovers: totCov,
      receiverName: lastReceiver,
      deliveryStatus: status,
      deliveryLogs: cleanLogs,
      updatedAt: nowIso(),
    };
    db.orders[idx] = updated;
    transferSurplusToStock(updated);
    await persistDb();
    res.json({
      order: redactOrderForUser(updated, user),
      productionStock: db.productionStock.filter((s) => s.qty > 0),
      productionStockMovements: db.productionStockMovements,
    });
  });

  app.post('/api/orders/:id/payments', requireAuth, requirePerm('payments'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const idx = db.orders.findIndex((o) => o.id === req.params.id);
    if (idx < 0) {
      res.status(404).json({ error: 'الطلب غير موجود.' });
      return;
    }
    const existing = db.orders[idx];
    const defaultRate = existing.exchangeRate > 0 ? existing.exchangeRate : 1700;
    const rawLogs = Array.isArray(req.body?.paymentLogs) ? (req.body.paymentLogs as PaymentLog[]) : [];
    const cleanLogs: PaymentLog[] = rawLogs.map((l, i) => {
      const currency = l.currency === 'USD' ? 'USD' : 'IQD';
      const rate = num0(l.exchangeRate) > 0 ? num0(l.exchangeRate) : defaultRate;
      const amount = num0(l.amount);
      const amountUsd = currency === 'USD' ? amount : Number((amount / rate).toFixed(2));
      return {
        id: String(l.id || `pay-${Date.now()}-${i}`),
        date: String(l.date || new Date().toISOString().slice(0, 10)),
        amount,
        currency,
        exchangeRate: rate,
        amountUsd,
        notes: String(l.notes || ''),
      };
    });
    const keptPayIds = new Set(cleanLogs.map((l) => l.id));
    if (!db.tombstones) db.tombstones = emptyTombstones();
    for (const old of existing.paymentLogs || []) {
      if (old.id && !keptPayIds.has(old.id)) db.tombstones.subLogs[old.id] = nowIso();
    }
    const sumUsd = cleanLogs.reduce((s, l) => s + l.amountUsd, 0);
    const depositInput = existing.currency === 'USD' ? Number(sumUsd.toFixed(2)) : Math.round(sumUsd * defaultRate);
    const updated: DoorOrder = { ...existing, depositInput, paymentLogs: cleanLogs, updatedAt: nowIso() };
    db.orders[idx] = updated;
    await persistDb();
    res.json({ order: redactOrderForUser(updated, user) });
  });

  app.post('/api/orders/:id/siraj', requireAuth, requirePerm('siraj'), async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    const idx = db.orders.findIndex((o) => o.id === req.params.id);
    if (idx < 0) {
      res.status(404).json({ error: 'الطلب غير موجود.' });
      return;
    }
    const sirajSold = Boolean(req.body?.sirajSold);
    const sirajInvoiceNo = sirajSold ? String(req.body?.sirajInvoiceNo || '').trim() : '';
    const sirajSoldDate = sirajSold ? String(req.body?.sirajSoldDate || new Date().toISOString().slice(0, 10)) : '';
    const updated: DoorOrder = { ...db.orders[idx], sirajSold, sirajInvoiceNo, sirajSoldDate, updatedAt: nowIso() };
    db.orders[idx] = updated;
    await persistDb();
    res.json({ order: redactOrderForUser(updated, user) });
  });

  /* -------------------- Lists Route -------------------- */

  app.put('/api/lists', requireAuth, requirePerm('lists'), async (req, res) => {
    const body = req.body as Partial<DropdownLists>;
    if (!body || !Array.isArray(body.sizes) || !Array.isArray(body.models) || !Array.isArray(body.colors)) {
      res.status(400).json({ error: 'بيانات القوائم غير مكتملة.' });
      return;
    }
    db.lists = {
      sizes: body.sizes.map((s) => String(s).trim()).filter(Boolean),
      models: body.models.map((s) => String(s).trim()).filter(Boolean),
      colors: body.colors.map((s) => String(s).trim()).filter(Boolean),
      lockTypes: Array.isArray(body.lockTypes) ? body.lockTypes.map((s) => String(s).trim()).filter(Boolean) : db.lists.lockTypes,
      governorates: Array.isArray(body.governorates) ? body.governorates.map((s) => String(s).trim()).filter(Boolean) : db.lists.governorates,
    };
    db.listsUpdatedAt = nowIso();
    await persistDb();
    res.json({ lists: db.lists });
  });

  /* -------------------- Warehouse Routes -------------------- */

  app.post('/api/warehouse/incoming', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const b = req.body || {};
    const name = String(b.name || '').trim();
    const unit = String(b.unit || 'قطعة').trim();
    const qty = num0(b.qty);
    const minAlert = num0(b.minAlert);
    const dateStr = String(b.date || new Date().toISOString().slice(0, 10));
    const notes = String(b.notes || '');
    const category = (b.category === 'cnc' || b.category === 'imported' ? b.category : 'shared') as WarehouseCategory;
    if (!name) {
      res.status(400).json({ error: 'يرجى تحديد اسم المادة.' });
      return;
    }
    const idx = db.warehouseItems.findIndex((i) => i.name === name);
    if (idx >= 0) {
      const cur = db.warehouseItems[idx];
      db.warehouseItems[idx] = {
        ...cur,
        unit: unit || cur.unit,
        incomingQty: roundQty((Number(cur.incomingQty) || 0) + qty),
        minAlert: minAlert > 0 ? minAlert : cur.minAlert,
        category: category || cur.category,
        itemKind: b.itemKind || cur.itemKind,
        defaultVeneer: b.defaultVeneer !== undefined ? String(b.defaultVeneer) : cur.defaultVeneer,
        defaultEdgeBand: b.defaultEdgeBand !== undefined ? String(b.defaultEdgeBand) : cur.defaultEdgeBand,
        imageData: b.imageData !== undefined ? String(b.imageData) : cur.imageData,
        itemCode: b.itemCode !== undefined ? String(b.itemCode) : cur.itemCode,
        updatedAt: nowIso(),
      };
    } else {
      db.warehouseItems.push({
        id: `wh-${Date.now()}`,
        name,
        unit,
        incomingQty: qty,
        consumedQty: 0,
        minAlert,
        category,
        itemKind: b.itemKind,
        defaultVeneer: b.defaultVeneer ? String(b.defaultVeneer) : undefined,
        defaultEdgeBand: b.defaultEdgeBand ? String(b.defaultEdgeBand) : undefined,
        imageData: b.imageData ? String(b.imageData) : undefined,
        itemCode: b.itemCode ? String(b.itemCode) : undefined,
        updatedAt: nowIso(),
      });
    }
    if (db.tombstones?.warehouseItems?.[name]) {
      delete db.tombstones.warehouseItems[name];
    }
    if (qty > 0) {
      db.warehouseMovements.unshift({
        id: `wm-${Date.now()}-${crypto.randomBytes(2).toString('hex')}`,
        date: dateStr,
        itemName: name,
        type: 'وارد',
        qty,
        orderNumber: '',
        notes,
        category,
      });
    }
    await persistDb();
    res.json({ warehouseItems: db.warehouseItems, warehouseMovements: db.warehouseMovements });
  });

  app.post('/api/warehouse/consumed', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const b = req.body || {};
    const name = String(b.name || '').trim();
    const qty = num0(b.qty);
    const orderNumber = String(b.orderNumber || '');
    const dateStr = String(b.date || new Date().toISOString().slice(0, 10));
    const notes = String(b.notes || '');
    const idx = db.warehouseItems.findIndex((i) => i.name === name);
    if (idx < 0 || qty <= 0) {
      res.status(400).json({ error: 'بيانات الاستهلاك غير صالحة.' });
      return;
    }
    const existing = db.warehouseItems[idx];
    const cat = resolveItemCategory(existing, db.bomRules);
    db.warehouseItems[idx] = { ...existing, consumedQty: roundQty((Number(existing.consumedQty) || 0) + qty), updatedAt: nowIso() };
    db.warehouseMovements.unshift({
      id: `wm-${Date.now()}-${crypto.randomBytes(2).toString('hex')}`,
      date: dateStr,
      itemName: name,
      type: 'مستهلك',
      qty,
      orderNumber,
      notes,
      category: cat,
    });
    const touched = db.warehouseItems[idx];
    await persistDb();
    res.json({
      warehouseItems: db.warehouseItems,
      warehouseMovements: db.warehouseMovements,
      touchedCritical: isWarehouseItemCritical(touched) ? touched : undefined,
    });
  });

  app.post('/api/warehouse/adjust', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const b = req.body || {};
    const name = String(b.name || '').trim();
    const targetRemaining = num0(b.targetRemaining);
    const dateStr = String(b.date || new Date().toISOString().slice(0, 10));
    const notes = String(b.notes || '');
    const idx = db.warehouseItems.findIndex((i) => i.name === name);
    if (idx < 0) {
      res.status(404).json({ error: 'المادة غير موجودة.' });
      return;
    }
    const item = db.warehouseItems[idx];
    const curRemaining = roundQty((Number(item.incomingQty) || 0) - (Number(item.consumedQty) || 0));
    const diff = roundQty(targetRemaining - curRemaining);
    if (Math.abs(diff) >= 0.0001) {
      const cat = resolveItemCategory(item, db.bomRules);
      if (diff > 0) {
        db.warehouseItems[idx] = { ...item, incomingQty: roundQty((Number(item.incomingQty) || 0) + diff), updatedAt: nowIso() };
      } else {
        db.warehouseItems[idx] = { ...item, consumedQty: roundQty((Number(item.consumedQty) || 0) + Math.abs(diff)), updatedAt: nowIso() };
      }
      db.warehouseMovements.unshift({
        id: `wm-${Date.now()}-${crypto.randomBytes(2).toString('hex')}`,
        date: dateStr,
        itemName: name,
        type: diff > 0 ? 'وارد' : 'مستهلك',
        qty: Math.abs(diff),
        orderNumber: 'جرد',
        notes: notes.trim() ? `تسوية جردية: ${notes.trim()}` : 'تسوية جردية للرصيد الفعلي',
        category: cat,
      });
      await persistDb();
    }
    res.json({ warehouseItems: db.warehouseItems, warehouseMovements: db.warehouseMovements });
  });

  app.post('/api/warehouse/rename', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const oldName = String(req.body?.oldName || '').trim();
    const newName = String(req.body?.newName || '').trim();
    if (!oldName || !newName || oldName === newName) {
      res.status(400).json({ error: 'الاسم الجديد غير صالح.' });
      return;
    }
    if (db.warehouseItems.some((i) => i.name.trim().toLowerCase() === newName.toLowerCase() && i.name !== oldName)) {
      res.status(409).json({ error: `يوجد صنف آخر بنفس الاسم: ${newName}` });
      return;
    }
    const oldColor = extractVeneerColorName(oldName).toLowerCase();
    const newColor = extractVeneerColorName(newName);
    const oldEdge = extractEdgeBandName(oldName).toLowerCase();
    const newEdge = extractEdgeBandName(newName);

    db.warehouseItems = db.warehouseItems.map((it) => {
      const next = it.name === oldName ? { ...it, name: newName, updatedAt: nowIso() } : { ...it };
      if (next.defaultVeneer) {
        const dv = next.defaultVeneer.trim().toLowerCase();
        if (dv === oldName.toLowerCase() || (oldColor && dv === oldColor)) next.defaultVeneer = newColor;
      }
      if (next.defaultEdgeBand) {
        const de = next.defaultEdgeBand.trim().toLowerCase();
        if (de === oldName.toLowerCase() || (oldEdge && de === oldEdge)) next.defaultEdgeBand = newEdge;
      }
      return next;
    });
    if (!db.tombstones) db.tombstones = emptyTombstones();
    db.tombstones.warehouseItems[oldName] = nowIso();
    db.warehouseMovements = db.warehouseMovements.map((m) => (m.itemName === oldName ? { ...m, itemName: newName } : m));
    db.bomRules = db.bomRules.map((r) => (r.itemName === oldName ? { ...r, itemName: newName, updatedAt: nowIso() } : r));
    await persistDb();
    res.json({ warehouseItems: db.warehouseItems, warehouseMovements: db.warehouseMovements, bomRules: db.bomRules });
  });

  app.delete('/api/warehouse/items/:name', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const name = decodeURIComponent(req.params.name || '');
    db.warehouseItems = db.warehouseItems.filter((i) => i.name !== name);
    if (!db.tombstones) db.tombstones = emptyTombstones();
    db.tombstones.warehouseItems[name] = nowIso();
    await persistDb();
    res.json({ warehouseItems: db.warehouseItems });
  });

  app.post('/api/warehouse/bom', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const b = req.body || {};
    const doorType: BomDoorType = b.doorType === 'imported' ? 'imported' : 'cnc';
    const sizeBracket: BomSizeBracket = b.sizeBracket === 'large' ? 'large' : 'small';
    const itemName = String(b.itemName || '').trim();
    const unit = String(b.unit || 'قطعة').trim();
    const qtyPerDoor = num0(b.qtyPerDoor);
    if (!itemName || qtyPerDoor <= 0) {
      res.status(400).json({ error: 'بيانات القاعدة غير صالحة.' });
      return;
    }
    const idx = db.bomRules.findIndex((r) => r.doorType === doorType && r.sizeBracket === sizeBracket && r.itemName === itemName);
    if (idx >= 0) {
      db.bomRules[idx] = { ...db.bomRules[idx], unit, qtyPerDoor, updatedAt: nowIso() };
    } else {
      db.bomRules.push({ id: `bom-${Date.now()}`, doorType, sizeBracket, itemName, unit, qtyPerDoor, updatedAt: nowIso() });
    }
    const wIdx = db.warehouseItems.findIndex((it) => it.name === itemName);
    if (wIdx >= 0) {
      const curCat = db.warehouseItems[wIdx].category;
      if (curCat && curCat !== doorType && curCat !== 'shared') {
        db.warehouseItems[wIdx] = { ...db.warehouseItems[wIdx], category: 'shared', updatedAt: nowIso() };
      }
    } else {
      db.warehouseItems.push({
        id: `wh-bom-${Date.now()}`,
        name: itemName,
        unit,
        incomingQty: 0,
        consumedQty: 0,
        minAlert: 0,
        category: doorType,
        updatedAt: nowIso(),
      });
    }
    await persistDb();
    res.json({ bomRules: db.bomRules, warehouseItems: db.warehouseItems });
  });

  app.delete('/api/warehouse/bom/:id', requireAuth, requirePerm('warehouse'), async (req, res) => {
    db.bomRules = db.bomRules.filter((r) => r.id !== req.params.id);
    if (!db.tombstones) db.tombstones = emptyTombstones();
    db.tombstones.bomRules[req.params.id] = nowIso();
    await persistDb();
    res.json({ bomRules: db.bomRules });
  });

  const syncLockDropdownFromCatalog = () => {
    const items = Array.isArray(db.lockTypeItems) ? db.lockTypeItems : [];
    const names = Array.from(new Set(items.map((l) => String(l.name || '').trim()).filter(Boolean)));
    if (!names.includes('بدون')) names.push('بدون');
    db.lists = { ...db.lists, lockTypes: names };
    db.listsUpdatedAt = nowIso();
  };

  app.post('/api/warehouse/lock-types', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const b = (req.body || {}) as Record<string, unknown>;
    const rawId = typeof b.id === 'string' ? b.id.trim() : '';
    const name = String(b.name || '').trim();
    if (!name) {
      res.status(400).json({ error: 'يرجى إدخال اسم نوع الكيلون.' });
      return;
    }
    const qty = Math.max(0, num0(b.qty));
    const minAlert = Math.max(0, num0(b.minAlert));
    const notes = String(b.notes || '').trim();
    const rawImg = typeof b.imageData === 'string' ? b.imageData.trim() : '';
    const safeImage =
      rawImg && rawImg.startsWith('data:image/') && rawImg.length <= 220_000 ? rawImg : rawImg === '__KEEP__' ? '__KEEP__' : '';

    if (!Array.isArray(db.lockTypeItems)) db.lockTypeItems = buildDefaultLockTypes(db.lists.lockTypes);
    if (!db.tombstones) db.tombstones = emptyTombstones();
    if (!db.tombstones.lockTypeItems) db.tombstones.lockTypeItems = {};
    const nowTs = nowIso();

    let targetIdx = rawId ? db.lockTypeItems.findIndex((x) => x.id === rawId) : -1;
    if (targetIdx >= 0) {
      const oldItem = db.lockTypeItems[targetIdx];
      const conflict = db.lockTypeItems.find(
        (x, i) => i !== targetIdx && x.name.trim().toLowerCase() === name.toLowerCase()
      );
      if (conflict) {
        res.status(400).json({ error: `يوجد كيلون آخر بنفس الاسم: ${name}` });
        return;
      }
      const nextImg = safeImage === '__KEEP__' ? oldItem.imageData || '' : safeImage;
      delete db.tombstones.lockTypeItems[oldItem.id];
      db.lockTypeItems[targetIdx] = {
        ...oldItem,
        name,
        qty,
        minAlert,
        imageData: nextImg,
        notes,
        updatedAt: nowTs,
      };
      if (oldItem.name && oldItem.name !== name) {
        db.orders = db.orders.map((o) =>
          o.lockType === oldItem.name ? { ...o, lockType: name, updatedAt: nowTs } : o
        );
      }
    } else {
      targetIdx = db.lockTypeItems.findIndex((x) => x.name.trim().toLowerCase() === name.toLowerCase());
      if (targetIdx >= 0) {
        const oldItem = db.lockTypeItems[targetIdx];
        const nextImg =
          safeImage === '__KEEP__' || safeImage === '' ? oldItem.imageData || '' : safeImage;
        delete db.tombstones.lockTypeItems[oldItem.id];
        db.lockTypeItems[targetIdx] = {
          ...oldItem,
          name,
          qty,
          minAlert,
          imageData: nextImg,
          notes,
          updatedAt: nowTs,
        };
      } else {
        const newId = rawId || `lock-${crypto.randomBytes(4).toString('hex')}`;
        delete db.tombstones.lockTypeItems[newId];
        db.lockTypeItems.push({
          id: newId,
          name,
          qty,
          minAlert,
          imageData: safeImage === '__KEEP__' ? '' : safeImage,
          notes,
          updatedAt: nowTs,
        });
      }
    }

    syncLockDropdownFromCatalog();
    await persistDb();
    res.json({ lockTypeItems: db.lockTypeItems, lists: db.lists });
  });

  app.delete('/api/warehouse/lock-types/:id', requireAuth, requirePerm('warehouse'), async (req, res) => {
    const id = String(req.params.id || '').trim();
    if (!Array.isArray(db.lockTypeItems)) db.lockTypeItems = buildDefaultLockTypes(db.lists.lockTypes);
    const target = db.lockTypeItems.find((x) => x.id === id);
    if (!target) {
      res.status(404).json({ error: 'نوع الكيلون غير موجود.' });
      return;
    }
    if (target.name.trim() === 'بدون') {
      res.status(400).json({ error: 'لا يمكن حذف خيار «بدون».' });
      return;
    }
    db.lockTypeItems = db.lockTypeItems.filter((x) => x.id !== id);
    if (!db.tombstones) db.tombstones = emptyTombstones();
    if (!db.tombstones.lockTypeItems) db.tombstones.lockTypeItems = {};
    db.tombstones.lockTypeItems[id] = nowIso();
    syncLockDropdownFromCatalog();
    await persistDb();
    res.json({ lockTypeItems: db.lockTypeItems, lists: db.lists });
  });

  app.post('/api/warehouse/reset-defaults', requireAuth, requirePerm('warehouse'), async (_req, res) => {
    const updatedExisting = db.warehouseItems.map((it) => {
      const spec = DEFAULT_WAREHOUSE_SPECS.find((s) => s.name === it.name);
      return spec
        ? {
            ...it,
            category: spec.category,
            itemKind: spec.itemKind,
            defaultVeneer: it.defaultVeneer || spec.defaultVeneer,
            defaultEdgeBand: it.defaultEdgeBand || spec.defaultEdgeBand,
          }
        : it;
    });
    const existingNames = new Set(updatedExisting.map((p) => p.name));
    const missing: WarehouseItem[] = DEFAULT_WAREHOUSE_SPECS.filter((s) => !existingNames.has(s.name)).map((s, idx) => ({
      id: `wh-seed-${Date.now()}-${idx}`,
      name: s.name,
      unit: s.unit,
      incomingQty: 0,
      consumedQty: 0,
      minAlert: s.minAlert,
      category: s.category,
      itemKind: s.itemKind,
      defaultVeneer: s.defaultVeneer,
      defaultEdgeBand: s.defaultEdgeBand,
    }));
    db.warehouseItems = [...updatedExisting, ...missing];
    db.bomRules = [...DEFAULT_BOM_RULES];
    await persistDb();
    res.json({ warehouseItems: db.warehouseItems, bomRules: db.bomRules });
  });

  /* -------------------- Production Surplus Stock Routes -------------------- */

  app.post('/api/production-stock', requireAuth, requirePerm('production_stock'), async (req, res) => {
    const rawType = String(req.body?.itemType || 'باب').trim();
    const itemType: 'باب' | 'جرجوبة' | 'كفرات' =
      rawType === 'جرجوبة' ? 'جرجوبة' : rawType === 'كفرات' || rawType === 'كفر' ? 'كفرات' : 'باب';
    const qty = int0(req.body?.qty);
    if (qty <= 0) {
      res.status(400).json({ error: 'يرجى إدخال عدد أكبر من صفر.' });
      return;
    }
    const now = nowIso();
    const createdDate = String(req.body?.createdDate || new Date().toISOString().slice(0, 10)).trim();
    const sourceOrderNo = String(req.body?.sourceOrderNo || 'إدخال يدوي').trim() || 'إدخال يدوي';
    const notes = String(req.body?.notes || '').trim();
    const id = `ps-m-${Date.now()}-${qty}`;
    db.productionStock.unshift({
      id,
      itemType,
      measure: String(req.body?.measure || '').trim(),
      color: String(req.body?.color || '').trim(),
      model: String(req.body?.model || '').trim(),
      qty,
      sourceOrderNo,
      createdDate,
      notes,
      updatedAt: now,
    });
    db.productionStockMovements.unshift({
      id: `psm-m-${Date.now()}`,
      stockId: id,
      moveType: 'إدخال يدوي',
      qty,
      moveDate: createdDate,
      refOrderNo: sourceOrderNo,
      notes,
    });
    await persistDb();
    res.json({
      productionStock: db.productionStock.filter((s) => s.qty > 0),
      productionStockMovements: db.productionStockMovements,
    });
  });

  app.post('/api/production-stock/:id/use', requireAuth, requirePerm('production_stock'), async (req, res) => {
    const item = db.productionStock.find((s) => s.id === req.params.id);
    const qty = int0(req.body?.qty);
    const targetOrderNo = String(req.body?.targetOrderNo || '').trim();
    const notes = String(req.body?.notes || 'استخدام فائض لطلب جديد').trim();
    if (!item || qty <= 0 || qty > item.qty || !targetOrderNo) {
      res.status(400).json({ error: 'الكمية غير متاحة أو رقم الطلب المستفيد مفقود.' });
      return;
    }
    item.qty -= qty;
    item.updatedAt = nowIso();
    db.productionStockMovements.unshift({
      id: `psm-${Date.now()}`,
      stockId: item.id,
      moveType: 'استخدام لطلب',
      qty,
      moveDate: new Date().toISOString().slice(0, 10),
      refOrderNo: targetOrderNo,
      notes,
    });
    await persistDb();
    res.json({
      productionStock: db.productionStock.filter((s) => s.qty > 0),
      productionStockMovements: db.productionStockMovements,
    });
  });

  app.put('/api/production-stock/:id', requireAuth, requirePerm('production_stock'), async (req, res) => {
    const item = db.productionStock.find((s) => s.id === req.params.id);
    if (!item) {
      res.status(404).json({ error: 'العنصر غير موجود.' });
      return;
    }
    const qty = int0(req.body?.qty);
    const reason = String(req.body?.reason || 'تعديل جرد').trim();
    item.qty = qty;
    item.updatedAt = nowIso();
    db.productionStockMovements.unshift({
      id: `psm-${Date.now()}`,
      stockId: item.id,
      moveType: 'تعديل جرد',
      qty,
      moveDate: new Date().toISOString().slice(0, 10),
      refOrderNo: '',
      notes: reason,
    });
    await persistDb();
    res.json({
      productionStock: db.productionStock.filter((s) => s.qty > 0),
      productionStockMovements: db.productionStockMovements,
    });
  });

  app.delete('/api/production-stock/:id', requireAuth, requirePerm('production_stock'), async (req, res) => {
    const item = db.productionStock.find((s) => s.id === req.params.id);
    if (!item) {
      res.status(404).json({ error: 'العنصر غير موجود.' });
      return;
    }
    const reason = String(req.body?.reason || 'مسح من مخزون الفائض').trim();
    item.qty = 0;
    item.updatedAt = nowIso();
    if (!db.tombstones) db.tombstones = emptyTombstones();
    db.tombstones.productionStock[item.id] = item.updatedAt;
    db.productionStockMovements.unshift({
      id: `psm-${Date.now()}`,
      stockId: item.id,
      moveType: 'مسح',
      qty: 0,
      moveDate: new Date().toISOString().slice(0, 10),
      refOrderNo: '',
      notes: reason,
    });
    await persistDb();
    res.json({
      productionStock: db.productionStock.filter((s) => s.qty > 0),
      productionStockMovements: db.productionStockMovements,
    });
  });

  /* -------------------- Users & RBAC Admin Routes -------------------- */

  app.get('/api/users', requireAuth, requirePerm('users_admin'), (_req, res) => {
    res.json({
      maxUsersLimit: db.settings.maxUsersLimit,
      users: db.users.map(toPublicUser),
    });
  });

  app.put('/api/users/limit', requireAuth, requirePerm('users_admin'), async (req, res) => {
    const limit = int0(req.body?.maxUsersLimit);
    db.settings.maxUsersLimit = limit;
    await persistDb();
    res.json({ maxUsersLimit: limit });
  });

  app.post('/api/users', requireAuth, requirePerm('users_admin'), async (req, res) => {
    const limit = db.settings.maxUsersLimit;
    if (limit > 0 && db.users.length >= limit) {
      res.status(400).json({ error: `تم بلوغ الحد الأقصى لعدد الحسابات المسموح به (${limit}).` });
      return;
    }
    const username = String(req.body?.username || '').trim();
    const password = String(req.body?.password || '');
    const fullName = String(req.body?.fullName || '').trim();
    const role: UserRole = req.body?.role === 'admin' ? 'admin' : 'custom';
    const maxUsage = int0(req.body?.maxUsage);
    const isActive = req.body?.isActive !== false;

    if (username.length < 2 || password.length < 4) {
      res.status(400).json({ error: 'اسم المستخدم (حرفان على الأقل) وكلمة المرور (4 أحرف على الأقل) مطلوبان.' });
      return;
    }
    if (db.users.some((u) => u.username.trim().toLowerCase() === username.toLowerCase())) {
      res.status(409).json({ error: 'اسم المستخدم موجود مسبقاً.' });
      return;
    }
    const { hashHex, saltHex } = hashPassword(password);
    const nextId = db.users.length > 0 ? Math.max(...db.users.map((u) => u.id)) + 1 : 1;
    const nowStr = new Date().toISOString().slice(0, 16).replace('T', ' ');
    const stamp = nowIso();
    const created: StoredUserAccount = {
      id: nextId,
      username,
      fullName: fullName || username,
      role,
      permissions: sanitizePermissions(role, req.body?.permissions),
      maxUsage,
      usageCount: 0,
      isActive,
      lastLogin: '',
      createdAt: nowStr,
      updatedAt: stamp,
      permissionsUpdatedAt: stamp,
      passwordHash: hashHex,
      passwordSalt: saltHex,
    };
    if (db.tombstones?.users?.[username.toLowerCase()]) {
      delete db.tombstones.users[username.toLowerCase()];
    }
    db.users.push(created);
    await persistDb();
    res.json({ user: toPublicUser(created) });
  });

  app.put('/api/users/:id', requireAuth, requirePerm('users_admin'), async (req: AuthenticatedRequest, res) => {
    const id = Number(req.params.id);
    const user = db.users.find((u) => u.id === id);
    if (!user) {
      res.status(404).json({ error: 'الحساب غير موجود.' });
      return;
    }
    const role: UserRole = req.body?.role === 'admin' ? 'admin' : 'custom';
    const isActive = req.body?.isActive !== false;
    if (req.authUser?.id === id && (!isActive || role !== 'admin')) {
      res.status(400).json({ error: 'لا يمكنك تعطيل أو خفض صلاحية حسابك الحالي.' });
      return;
    }
    const nextUsername = req.body?.username !== undefined ? String(req.body.username || '').trim() : user.username;
    if (nextUsername.length < 2) {
      res.status(400).json({ error: 'اسم المستخدم يجب أن يكون حرفين على الأقل.' });
      return;
    }
    if (db.users.some((u) => u.id !== id && u.username.trim().toLowerCase() === nextUsername.toLowerCase())) {
      res.status(409).json({ error: 'اسم المستخدم مستخدم من قِبل حساب آخر.' });
      return;
    }
    if (nextUsername.toLowerCase() !== user.username.trim().toLowerCase()) {
      if (!db.tombstones) db.tombstones = emptyTombstones();
      db.tombstones.users[user.username.trim().toLowerCase()] = nowIso();
      if (db.tombstones.users[nextUsername.toLowerCase()]) {
        delete db.tombstones.users[nextUsername.toLowerCase()];
      }
      user.username = nextUsername;
    }
    user.fullName = String(req.body?.fullName ?? user.fullName).trim() || user.username;
    user.role = role;
    user.permissions = sanitizePermissions(role, req.body?.permissions);
    user.maxUsage = req.body?.maxUsage !== undefined ? int0(req.body.maxUsage) : user.maxUsage;
    user.isActive = isActive;
    const stamp = nowIso();
    user.updatedAt = stamp;
    user.permissionsUpdatedAt = stamp;
    const newPassword = String(req.body?.password || '');
    if (newPassword.length > 0) {
      if (newPassword.length < 4) {
        res.status(400).json({ error: 'كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل.' });
        return;
      }
      const { hashHex, saltHex } = hashPassword(newPassword);
      user.passwordHash = hashHex;
      user.passwordSalt = saltHex;
    }
    await persistDb();
    const refreshedToken = req.authUser?.id === id ? signSessionToken(user) : undefined;
    res.json({ user: toPublicUser(user), token: refreshedToken });
  });

  app.post('/api/users/:id/reset-usage', requireAuth, requirePerm('users_admin'), async (req, res) => {
    const id = Number(req.params.id);
    const user = db.users.find((u) => u.id === id);
    if (!user) {
      res.status(404).json({ error: 'الحساب غير موجود.' });
      return;
    }
    user.usageCount = 0;
    user.updatedAt = nowIso();
    await persistDb();
    res.json({ user: toPublicUser(user) });
  });

  app.delete('/api/users/:id', requireAuth, requirePerm('users_admin'), async (req: AuthenticatedRequest, res) => {
    const id = Number(req.params.id);
    if (req.authUser?.id === id) {
      res.status(400).json({ error: 'لا يمكنك حذف حسابك الحالي.' });
      return;
    }
    const adminCount = db.users.filter((u) => u.role === 'admin' && u.isActive).length;
    const target = db.users.find((u) => u.id === id);
    if (!target) {
      res.status(404).json({ error: 'الحساب غير موجود.' });
      return;
    }
    if (target.role === 'admin' && target.isActive && adminCount <= 1) {
      res.status(400).json({ error: 'لا يمكن حذف آخر حساب مدير فعال.' });
      return;
    }
    if (!db.tombstones) db.tombstones = emptyTombstones();
    db.tombstones.users[target.username.trim().toLowerCase()] = nowIso();
    db.users = db.users.filter((u) => u.id !== id);
    await persistDb();
    res.json({ ok: true });
  });

  /* -------------------- Desktop PyQt6 Bidirectional & Smart Delta Sync Routes -------------------- */

  app.get('/api/sync/export', requireAuth, requirePerm('users_admin'), (_req, res) => {
    res.json({
      orders: db.orders,
      lists: db.lists,
      warehouseItems: db.warehouseItems,
      warehouseMovements: db.warehouseMovements,
      bomRules: db.bomRules,
      productionStock: db.productionStock,
      productionStockMovements: db.productionStockMovements,
      users: db.users,
      settings: db.settings,
      tombstones: db.tombstones || emptyTombstones(),
      listsUpdatedAt: db.listsUpdatedAt || '',
      storageBackend: supabaseActive ? 'supabase' : 'local',
    });
  });

  app.post('/api/sync/import', requireAuth, requirePerm('users_admin'), async (req, res) => {
    const body = req.body || {};
    if (Array.isArray(body.orders)) db.orders = body.orders;
    if (body.lists && Array.isArray(body.lists.sizes)) db.lists = body.lists;
    if (Array.isArray(body.warehouseItems)) db.warehouseItems = body.warehouseItems;
    if (Array.isArray(body.warehouseMovements)) db.warehouseMovements = body.warehouseMovements;
    if (Array.isArray(body.bomRules) && body.bomRules.length > 0) db.bomRules = body.bomRules;
    if (Array.isArray(body.productionStock)) db.productionStock = body.productionStock;
    if (Array.isArray(body.productionStockMovements)) db.productionStockMovements = body.productionStockMovements;
    if (body.settings && typeof body.settings.maxUsersLimit === 'number') {
      db.settings.maxUsersLimit = Math.max(0, Math.floor(body.settings.maxUsersLimit));
    }
    await persistDb();
    res.json({ ok: true, ordersCount: db.orders.length, storageBackend: supabaseActive ? 'supabase' : 'local' });
  });

  app.post('/api/sync/delta', requireAuth, requirePerm('users_admin'), async (req, res) => {
    const body = (req.body || {}) as {
      orders?: DoorOrder[];
      lists?: DropdownLists;
      listsUpdatedAt?: string;
      warehouseItems?: WarehouseItem[];
      warehouseMovements?: WarehouseMovement[];
      bomRules?: BomRule[];
      trimBomRules?: TrimBomRule[];
      lockTypeItems?: LockTypeItem[];
      productionStock?: ProductionStockItem[];
      productionStockMovements?: ProductionStockMovement[];
      users?: StoredUserAccount[];
      settings?: { maxUsersLimit?: number };
      tombstones?: Partial<SyncTombstones>;
      incremental?: boolean;
    };

    const tsMax = (a?: string, b?: string) => (!a ? b || '' : !b ? a : a >= b ? a : b);
    const sTomb = db.tombstones || emptyTombstones();
    const cTomb = body.tombstones || {};

    const mergeTombDict = (a: Record<string, string>, b?: Record<string, string>) => {
      const out: Record<string, string> = { ...a };
      if (b && typeof b === 'object') {
        for (const [k, v] of Object.entries(b)) {
          if (typeof v === 'string' && (!out[k] || v > out[k])) out[k] = v;
        }
      }
      return out;
    };

    const mergedTombs: SyncTombstones = {
      orders: mergeTombDict(sTomb.orders, cTomb.orders),
      warehouseItems: mergeTombDict(sTomb.warehouseItems, cTomb.warehouseItems),
      bomRules: mergeTombDict(sTomb.bomRules, cTomb.bomRules),
      trimBomRules: mergeTombDict(sTomb.trimBomRules || {}, cTomb.trimBomRules || {}),
      lockTypeItems: mergeTombDict(sTomb.lockTypeItems || {}, cTomb.lockTypeItems || {}),
      productionStock: mergeTombDict(sTomb.productionStock, cTomb.productionStock),
      users: mergeTombDict(sTomb.users, cTomb.users),
      subLogs: mergeTombDict(sTomb.subLogs, cTomb.subLogs),
    };

    // Safeguard: if cloud has never synced or received real edits yet, drop factory seed placeholders
    // when desktop sends its real orders so defaults never overwrite or pollute desktop data
    const clientOrders = Array.isArray(body.orders) ? body.orders : [];
    const baseServerOrders =
      !body.incremental && !db.hasCloudSyncSeed && clientOrders.length > 0
        ? db.orders.filter((o) => Boolean(o.updatedAt))
        : db.orders;

    const serverOrderMap = new Map<string, DoorOrder>();
    for (const o of baseServerOrders) {
      const ono = String(o.orderNumber || '').trim();
      if (ono) serverOrderMap.set(ono, o);
    }
    const clientOrderMap = new Map<string, DoorOrder>();
    for (const o of clientOrders) {
      const ono = String(o.orderNumber || '').trim();
      if (ono) clientOrderMap.set(ono, o);
    }

    const allOrderNos = new Set([...serverOrderMap.keys(), ...clientOrderMap.keys()]);
    const mergedOrders: DoorOrder[] = [];
    const logDedupMerge = <T extends { id: string }>(arrA: T[] = [], arrB: T[] = []): T[] => {
      const byId = new Map<string, T>();
      for (const item of [...arrA, ...arrB]) {
        const lid = String(item?.id || '').trim();
        if (!lid || mergedTombs.subLogs[lid]) continue;
        if (!byId.has(lid)) byId.set(lid, item);
      }
      return Array.from(byId.values());
    };

    for (const ono of allOrderNos) {
      const sO = serverOrderMap.get(ono);
      const cO = clientOrderMap.get(ono);
      const delTs = mergedTombs.orders[ono] || '';
      const latestItemTs = tsMax(sO?.updatedAt, cO?.updatedAt);
      if (delTs && (!latestItemTs || delTs >= latestItemTs)) {
        continue;
      }

      if (sO && !cO) {
        mergedOrders.push(sO);
        continue;
      }
      if (!sO && cO) {
        mergedOrders.push(cO);
        continue;
      }
      if (!sO || !cO) continue;

      const sTs = sO.updatedAt || '';
      const cTs = cO.updatedAt || '';
      const winner = cTs > sTs ? cO : sO;
      const loser = cTs > sTs ? sO : cO;

      const mergedPLogs = logDedupMerge(winner.productionLogs, loser.productionLogs);
      const mergedDLogs = logDedupMerge(winner.deliveryLogs, loser.deliveryLogs);
      const mergedPayLogs = logDedupMerge(winner.paymentLogs, loser.paymentLogs);

      const mergedOrder: DoorOrder = {
        ...winner,
        doorImage: winner.doorImage || loser.doorImage || '',
        productionLogs: mergedPLogs,
        deliveryLogs: mergedDLogs,
        paymentLogs: mergedPayLogs,
        updatedAt: tsMax(sTs, cTs) || nowIso(),
      };

      const prodTot = getStrictProducedTotals(mergedOrder);
      mergedOrder.producedDoors = prodTot.doors;
      mergedOrder.producedJarjooba = prodTot.jarjooba;
      mergedOrder.producedCovers = prodTot.covers;

      if (mergedDLogs.length > 0) {
        const dDoors = mergedDLogs.reduce((s, l) => s + int0(l.doorsQty), 0);
        const dJar = mergedDLogs.reduce((s, l) => s + int0(l.jarjoobaQty), 0);
        const dCov = mergedDLogs.reduce((s, l) => s + int0(l.coversQty), 0);
        mergedOrder.deliveredDoors = dDoors;
        mergedOrder.deliveredJarjooba = dJar;
        mergedOrder.deliveredCovers = dCov;
        const totReq = int0(mergedOrder.doorsCount) + int0(mergedOrder.jarjoobaCount) + int0(mergedOrder.coversCount);
        const totDel = dDoors + dJar + dCov;
        if (totDel <= 0) {
          mergedOrder.deliveryStatus = 'قيد التصنيع';
        } else {
          const dDone = int0(mergedOrder.doorsCount) === 0 || dDoors >= int0(mergedOrder.doorsCount);
          const jDone = int0(mergedOrder.jarjoobaCount) === 0 || dJar >= int0(mergedOrder.jarjoobaCount);
          const cDone = int0(mergedOrder.coversCount) === 0 || dCov >= int0(mergedOrder.coversCount);
          mergedOrder.deliveryStatus = totReq > 0 && dDone && jDone && cDone ? 'تم الاستلام' : 'مستلم جزئياً';
        }
        const lastRec = [...mergedDLogs].reverse().find((l) => l.receiverName?.trim());
        if (lastRec) mergedOrder.receiverName = lastRec.receiverName.trim();
      }

      if (mergedPayLogs.length > 0) {
        const sumUsd = mergedPayLogs.reduce((s, l) => s + num0(l.amountUsd), 0);
        const rate = num0(mergedOrder.exchangeRate) > 0 ? num0(mergedOrder.exchangeRate) : 1700;
        mergedOrder.depositInput =
          mergedOrder.currency === 'USD' ? Number(sumUsd.toFixed(2)) : Math.round(sumUsd * rate);
      }

      mergedOrders.push(mergedOrder);
    }

    // Merge Warehouse Movements (append-only by id) & Warehouse Items (LWW metadata + additive movement deltas)
    const clientMovs = Array.isArray(body.warehouseMovements) ? body.warehouseMovements : [];
    const serverMovIds = new Set(db.warehouseMovements.map((m) => m.id));
    const clientMovIds = new Set(clientMovs.map((m) => m.id));
    const mergedMovs = logDedupMerge(db.warehouseMovements, clientMovs);

    const clientWhItems = Array.isArray(body.warehouseItems) ? body.warehouseItems : [];
    const sWhMap = new Map(db.warehouseItems.map((it) => [it.name, it]));
    const cWhMap = new Map(clientWhItems.map((it) => [it.name, it]));
    const allWhNames = new Set([...sWhMap.keys(), ...cWhMap.keys()]);
    const mergedWhItems: WarehouseItem[] = [];

    for (const nm of allWhNames) {
      const sIt = sWhMap.get(nm);
      const cIt = cWhMap.get(nm);
      const delTs = mergedTombs.warehouseItems[nm] || '';
      const latestTs = tsMax(sIt?.updatedAt, cIt?.updatedAt);
      if (delTs && (!latestTs || delTs >= latestTs)) continue;
      if (delTs && latestTs > delTs) {
        delete mergedTombs.warehouseItems[nm];
      }

      if (sIt && !cIt) {
        mergedWhItems.push(sIt);
      } else if (!sIt && cIt) {
        mergedWhItems.push(cIt);
      } else if (sIt && cIt) {
        const cWins = (cIt.updatedAt || '') > (sIt.updatedAt || '');
        const winner = cWins ? { ...cIt } : { ...sIt };
        if (!winner.imageData) {
          winner.imageData = (cWins ? sIt.imageData : cIt.imageData) || '';
        }
        // Apply delta from movements created on the losing side so Storekeeper + Manager never overwrite each other
        const missingIdsSource = cWins ? db.warehouseMovements : clientMovs;
        const winnerKnownIds = cWins ? clientMovIds : serverMovIds;
        let incDelta = 0;
        let consDelta = 0;
        for (const m of missingIdsSource) {
          if (m.itemName !== nm) continue;
          if (mergedTombs.subLogs[m.id]) continue;
          if (!winnerKnownIds.has(m.id)) {
            if (m.type === 'وارد') incDelta += num0(m.qty);
            else consDelta += num0(m.qty);
          }
        }
        winner.incomingQty = roundQty(num0(winner.incomingQty) + incDelta);
        winner.consumedQty = roundQty(num0(winner.consumedQty) + consDelta);
        winner.updatedAt = tsMax(sIt.updatedAt, cIt.updatedAt) || nowIso();
        mergedWhItems.push(winner);
      }
    }

    // Merge BOM rules
    const clientBoms = Array.isArray(body.bomRules) ? body.bomRules : [];
    const sBomMap = new Map(db.bomRules.map((b) => [b.id, b]));
    const cBomMap = new Map(clientBoms.map((b) => [b.id, b]));
    const allBomIds = new Set([...sBomMap.keys(), ...cBomMap.keys()]);
    const mergedBoms: BomRule[] = [];
    for (const bid of allBomIds) {
      const delTs = mergedTombs.bomRules[bid] || '';
      const sB = sBomMap.get(bid);
      const cB = cBomMap.get(bid);
      const latestTs = tsMax(sB?.updatedAt, cB?.updatedAt);
      if (delTs && (!latestTs || delTs >= latestTs)) continue;
      if (sB && !cB) mergedBoms.push(sB);
      else if (!sB && cB) mergedBoms.push(cB);
      else if (sB && cB) mergedBoms.push((cB.updatedAt || '') > (sB.updatedAt || '') ? cB : sB);
    }

    // Merge Production Surplus Stock & Movements
    const clientPs = Array.isArray(body.productionStock) ? body.productionStock : [];
    const clientPsMovs = Array.isArray(body.productionStockMovements) ? body.productionStockMovements : [];
    const mergedPsMovs = logDedupMerge(db.productionStockMovements, clientPsMovs);
    const sPsMap = new Map(db.productionStock.map((s) => [s.id, s]));
    const cPsMap = new Map(clientPs.map((s) => [s.id, s]));
    const allPsIds = new Set([...sPsMap.keys(), ...cPsMap.keys()]);
    const mergedPs: ProductionStockItem[] = [];
    for (const pid of allPsIds) {
      const delTs = mergedTombs.productionStock[pid] || '';
      const sP = sPsMap.get(pid);
      const cP = cPsMap.get(pid);
      const latestTs = tsMax(sP?.updatedAt, cP?.updatedAt);
      if (delTs && (!latestTs || delTs >= latestTs)) continue;
      if (sP && !cP) mergedPs.push(sP);
      else if (!sP && cP) mergedPs.push(cP);
      else if (sP && cP) mergedPs.push((cP.updatedAt || '') > (sP.updatedAt || '') ? cP : sP);
    }

    // Merge Users by lowercase username (supporting cross-platform passwords)
    const clientUsers = Array.isArray(body.users) ? body.users : [];
    const sUserMap = new Map(db.users.map((u) => [u.username.trim().toLowerCase(), u]));
    const cUserMap = new Map(clientUsers.map((u) => [String(u.username || '').trim().toLowerCase(), u]));
    const allUsernames = new Set([...sUserMap.keys(), ...cUserMap.keys()]);
    const mergedUsers: StoredUserAccount[] = [];
    let nextUid = Math.max(1, ...db.users.map((u) => u.id + 1));

    for (const uk of allUsernames) {
      if (!uk) continue;
      const delTs = mergedTombs.users[uk] || '';
      const sU = sUserMap.get(uk);
      const cU = cUserMap.get(uk);
      const latestTs = tsMax(sU?.updatedAt, cU?.updatedAt);
      if (delTs && (!latestTs || delTs >= latestTs)) continue;
      if (sU && !cU) {
        mergedUsers.push(sU);
      } else if (!sU && cU) {
        mergedUsers.push({
          ...cU,
          id: nextUid++,
          permissions: sanitizePermissions(cU.role, cU.permissions),
          updatedAt: cU.updatedAt || nowIso(),
        });
      } else if (sU && cU) {
        const sPermTs = tsMax(sU.permissionsUpdatedAt, sU.updatedAt);
        const cPermTs = tsMax(cU.permissionsUpdatedAt, cU.updatedAt);
        const cWins = cPermTs > sPermTs;
        const win = cWins ? cU : sU;
        mergedUsers.push({
          ...win,
          id: sU.id,
          permissions: sanitizePermissions(win.role, win.permissions),
          passwordHash: win.passwordHash || sU.passwordHash,
          passwordSalt: win.passwordSalt || sU.passwordSalt,
          usageCount: Math.max(int0(sU.usageCount), int0(cU.usageCount)),
          lastLogin: tsMax(sU.lastLogin, cU.lastLogin),
          updatedAt: tsMax(sU.updatedAt, cU.updatedAt) || nowIso(),
          permissionsUpdatedAt: tsMax(sPermTs, cPermTs) || nowIso(),
        });
      }
    }

    // Lists LWW
    if (body.lists && Array.isArray(body.lists.sizes)) {
      const cListTs = body.listsUpdatedAt || '';
      const sListTs = db.listsUpdatedAt || '';
      if (!sListTs || cListTs > sListTs) {
        db.lists = body.lists;
        db.listsUpdatedAt = cListTs || nowIso();
      }
    }

    if (!body.incremental && body.settings && typeof body.settings.maxUsersLimit === 'number' && !db.hasCloudSyncSeed) {
      db.settings.maxUsersLimit = Math.max(0, Math.floor(body.settings.maxUsersLimit));
    }

    // Merge Trim BOM rules (jarjooba & covers set/meter)
    const clientTrimBoms = Array.isArray(body.trimBomRules) ? body.trimBomRules : [];
    const sTrimMap = new Map((db.trimBomRules || []).map((t) => [t.id, t]));
    const cTrimMap = new Map(clientTrimBoms.map((t) => [t.id, t]));
    const allTrimIds = new Set([...sTrimMap.keys(), ...cTrimMap.keys()]);
    const trimTombs = mergedTombs.trimBomRules || {};
    const mergedTrimBoms: TrimBomRule[] = [];
    for (const tid of allTrimIds) {
      const delTs = trimTombs[tid] || '';
      const sT = sTrimMap.get(tid);
      const cT = cTrimMap.get(tid);
      const latestTs = tsMax(sT?.updatedAt, cT?.updatedAt);
      if (delTs && (!latestTs || delTs >= latestTs)) continue;
      if (delTs && latestTs > delTs) delete trimTombs[tid];
      if (sT && !cT) mergedTrimBoms.push(sT);
      else if (!sT && cT) mergedTrimBoms.push(cT);
      else if (sT && cT) mergedTrimBoms.push((cT.updatedAt || '') >= (sT.updatedAt || '') ? cT : sT);
    }

    // Merge Lock Types catalog (manual qty, image, notes)
    const clientLocks = Array.isArray(body.lockTypeItems) ? body.lockTypeItems : [];
    const sLockMap = new Map((db.lockTypeItems || []).map((l) => [l.id, l]));
    const cLockMap = new Map(clientLocks.map((l) => [l.id, l]));
    const allLockIds = new Set([...sLockMap.keys(), ...cLockMap.keys()]);
    const lockTombs = mergedTombs.lockTypeItems || {};
    const mergedLocksByName = new Map<string, LockTypeItem>();
    for (const lid of allLockIds) {
      const delTs = lockTombs[lid] || '';
      const sL = sLockMap.get(lid);
      const cL = cLockMap.get(lid);
      const latestTs = tsMax(sL?.updatedAt, cL?.updatedAt);
      if (delTs && (!latestTs || delTs >= latestTs)) continue;
      if (delTs && latestTs > delTs) delete lockTombs[lid];
      let chosen: LockTypeItem | undefined;
      if (sL && !cL) chosen = sL;
      else if (!sL && cL) chosen = cL;
      else if (sL && cL) {
        const cWins = (cL.updatedAt || '') >= (sL.updatedAt || '');
        const win = cWins ? cL : sL;
        const lose = cWins ? sL : cL;
        chosen = { ...win, imageData: win.imageData || lose.imageData || '' };
      }
      if (!chosen || !chosen.name?.trim()) continue;
      const key = chosen.name.trim().toLowerCase();
      const prev = mergedLocksByName.get(key);
      if (!prev || (chosen.updatedAt || '') >= (prev.updatedAt || '')) {
        mergedLocksByName.set(key, {
          ...chosen,
          imageData: chosen.imageData || prev?.imageData || '',
        });
      }
    }
    const mergedLocks = Array.from(mergedLocksByName.values());
    if (!mergedLocks.some((l) => l.name.trim() === 'بدون')) {
      mergedLocks.push({ id: 'lock-default-none', name: 'بدون', qty: 0, minAlert: 0, imageData: '', notes: '', updatedAt: '' });
    }

    db.orders = mergedOrders;
    db.warehouseItems = mergedWhItems;
    db.warehouseMovements = mergedMovs;
    db.bomRules = mergedBoms.length > 0 ? mergedBoms : db.bomRules;
    db.trimBomRules = mergedTrimBoms;
    db.lockTypeItems = mergedLocks;
    syncLockDropdownFromCatalog();
    db.productionStock = mergedPs;
    db.productionStockMovements = mergedPsMovs;
    if (mergedUsers.length > 0) db.users = mergedUsers;
    db.tombstones = mergedTombs;

    // Recompute any surplus stock from merged delivered orders
    for (const o of db.orders) {
      transferSurplusToStock(o);
    }

    await persistDb();
    res.json({
      ok: true,
      orders: db.orders,
      lists: db.lists,
      listsUpdatedAt: db.listsUpdatedAt || '',
      warehouseItems: db.warehouseItems,
      warehouseMovements: db.warehouseMovements,
      bomRules: db.bomRules,
      trimBomRules: db.trimBomRules,
      lockTypeItems: db.lockTypeItems,
      productionStock: db.productionStock,
      productionStockMovements: db.productionStockMovements,
      users: db.users,
      settings: db.settings,
      tombstones: db.tombstones,
      serverTime: nowIso(),
      storageBackend: supabaseActive ? 'supabase' : 'local',
    });
  });

  // Unknown API routes return clean JSON 404
  app.use('/api', (_req, res) => {
    res.status(404).json({ error: 'المسار غير موجود.' });
  });

  // Vite dev middleware or static production serving
  if (process.env.NODE_ENV !== 'production') {
    if (!process.env.DISABLE_HMR && process.env.APP_URL) {
      process.env.DISABLE_HMR = 'true';
    }
    const { createServer: createViteServer } = await import('vite');
    const disableHmr = process.env.DISABLE_HMR === 'true' || Boolean(process.env.APP_URL);
    const vite = await createViteServer({
      server: { middlewareMode: true, hmr: disableHmr ? false : undefined, ws: disableHmr ? false : undefined },
      appType: 'spa',
    });
    if (disableHmr) {
      app.get('/@vite/client', async (_req, res, next) => {
        try {
          const result = await vite.transformRequest('/@vite/client');
          if (!result) return next();
          const patched = result.code.replace(
            'transport.connect(createHMRHandler(handleMessage));',
            '/* HMR disabled */'
          );
          res.type('application/javascript').send(patched);
        } catch (err) {
          next(err);
        }
      });
    }
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
