export type CurrencyType = 'IQD' | 'USD';

export type DeliveryStatus = 'قيد التصنيع' | 'مستلم جزئياً' | 'تم الاستلام';

export interface DoorOrder {
  id: string;
  orderNumber: string;
  orderDate: string;
  customerName: string;
  phone: string;
  governorate: string;
  size: string;
  model: string;
  color: string;
  doorsCount: number;
  doorPriceUsd: number;
  jarjoobaCount: number;
  jarjoobaPriceUsd: number;
  coversCount: number;
  coversPriceUsd: number;
  jarjoobaLength: string;
  coversLength: string;
  jarjoobaWidth: string;
  lockType: string;
  lockCount: number;
  lockPriceUsd: number;
  currency: CurrencyType;
  exchangeRate: number;
  depositInput: number;
  manufacturingDate: string;
  deliveryDate: string;
  deliveredDoors: number;
  deliveredJarjooba: number;
  deliveredCovers: number;
  producedDoors?: number;
  producedJarjooba?: number;
  producedCovers?: number;
  productionLogs?: ProductionLog[];
  deliveryLogs?: DeliveryLog[];
  paymentLogs?: PaymentLog[];
  receiverName: string;
  notes: string;
  deliveryStatus: DeliveryStatus;
  doorImage: string;
  includeJarjooba?: boolean;
  includeCovers?: boolean;
  sirajSold?: boolean;
  sirajInvoiceNo?: string;
  sirajSoldDate?: string;
  updatedAt?: string;
}

export interface ProductionLog {
  id: string;
  date: string;
  doorsQty: number;
  jarjoobaQty: number;
  coversQty: number;
  notes: string;
}

export interface DeliveryLog {
  id: string;
  date: string;
  doorsQty: number;
  jarjoobaQty: number;
  coversQty: number;
  receiverName: string;
  notes: string;
}

export interface PaymentLog {
  id: string;
  date: string;
  amount: number;
  currency: CurrencyType;
  exchangeRate: number;
  amountUsd: number;
  notes: string;
}

export type WarehouseCategory = 'cnc' | 'imported' | 'shared';
export type WarehouseItemKind =
  | 'shared'
  | 'mdf'
  | 'veneer'
  | 'edge_band'
  | 'face_small'
  | 'face_large';

export interface WarehouseItem {
  id: string;
  name: string;
  unit: string;
  incomingQty: number;
  consumedQty: number;
  minAlert: number;
  category?: WarehouseCategory;
  itemKind?: WarehouseItemKind;
  defaultVeneer?: string;
  defaultEdgeBand?: string;
  imageData?: string;
  itemCode?: string;
  updatedAt?: string;
}

export interface WarehouseMovement {
  id: string;
  date: string;
  itemName: string;
  type: 'وارد' | 'مستهلك';
  qty: number;
  orderNumber: string;
  notes: string;
  category?: WarehouseCategory;
}

export type BomDoorType = 'cnc' | 'imported';
export type BomSizeBracket = 'small' | 'large';

export interface BomRule {
  id: string;
  doorType: BomDoorType;
  sizeBracket: BomSizeBracket;
  itemName: string;
  unit: string;
  qtyPerDoor: number;
  updatedAt?: string;
}

export interface LockTypeItem {
  id: string;
  name: string;
  qty: number;
  minAlert: number;
  imageData?: string;
  notes?: string;
  updatedAt?: string;
}

export interface OrderCalculations {
  doorsSubtotalUsd: number;
  jarjoobaSubtotalUsd: number;
  coversSubtotalUsd: number;
  lockSubtotalUsd: number;
  totalUsd: number;
  depositUsd: number;
  remainingUsd: number;
  remainingIqd: number;
  totalPieces: number;
  deliveredPieces: number;
  remainingPieces: number;
  alertState: 'completed' | 'overdue' | 'upcoming' | 'active';
  alertDaysDiff: number;
  alertLabel: string;
}

export interface DropdownLists {
  sizes: string[];
  models: string[];
  colors: string[];
  lockTypes: string[];
  governorates: string[];
}

export type OrderSortOption =
  | 'newest'
  | 'oldest'
  | 'order_date_desc'
  | 'updated_desc'
  | 'delivery_date_asc';

export interface FilterState {
  searchQuery: string;
  month: string;
  year: string;
  day?: string;
  showDoors: boolean;
  showJarjooba: boolean;
  showCovers: boolean;
  statusFilter:
    | 'all'
    | 'not_started'
    | 'in_progress'
    | 'finished_prod'
    | 'partial_deliv'
    | 'active'
    | 'overdue'
    | 'upcoming'
    | 'completed'
    | 'siraj_pending';
  sortBy?: OrderSortOption;
}

export type PrintMode = 'customer' | 'production' | null;

export type UserRole = 'admin' | 'warehouse' | 'delivery_prod' | 'custom';

export type PermissionKey =
  | 'orders_view'
  | 'orders_edit'
  | 'orders_delete'
  | 'finance_view'
  | 'payments'
  | 'production'
  | 'delivery'
  | 'siraj'
  | 'warehouse'
  | 'production_stock'
  | 'stats'
  | 'alerts'
  | 'lists'
  | 'print_client'
  | 'print_prod'
  | 'export_excel'
  | 'users_admin';

export type UserPermissions = Record<PermissionKey, boolean>;

export interface PublicUserAccount {
  id: number;
  username: string;
  fullName: string;
  role: UserRole;
  permissions: UserPermissions;
  maxUsage: number;
  usageCount: number;
  isActive: boolean;
  lastLogin: string;
  createdAt: string;
  updatedAt?: string;
}

export interface ProductionStockItem {
  id: string;
  itemType: 'باب' | 'جرجوبة' | 'كفرات';
  measure: string;
  color: string;
  model: string;
  qty: number;
  sourceOrderNo: string;
  createdDate: string;
  notes: string;
  updatedAt?: string;
}

export interface ProductionStockMovement {
  id: string;
  stockId: string;
  moveType: 'إدخال يدوي' | 'استخدام لطلب' | 'تعديل جرد' | 'مسح';
  qty: number;
  moveDate: string;
  refOrderNo: string;
  notes: string;
}

export interface SyncStatusInfo {
  storageBackend: 'supabase' | 'local';
  supabaseConfigured: boolean;
  lastSyncedAt: string;
  ordersCount: number;
}


