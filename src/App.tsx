import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Search,
  RotateCcw,
  FileDown,
  FileUp,
  Printer,
  CheckCircle2,
  X,
  RefreshCw,
  LogOut,
  Users,
  Boxes,
  Calendar,
  ChevronDown,
  UserCircle2,
  ClipboardList,
  FileEdit,
  LayoutGrid,
  CloudUpload,
  Warehouse,
  BarChart3,
  Plus,
  ArrowRight,
  Loader2,
} from 'lucide-react';
import {
  BomDoorType,
  BomRule,
  BomSizeBracket,
  DeliveryLog,
  DeliveryStatus,
  DoorOrder,
  DropdownLists,
  FilterState,
  LockTypeItem,
  PaymentLog,
  PrintMode,
  ProductionLog,
  ProductionStockItem,
  ProductionStockMovement,
  PublicUserAccount,
  WarehouseCategory,
  WarehouseItem,
  WarehouseItemKind,
  WarehouseMovement,
} from './types';
const DEFAULT_DROPDOWN_LISTS: DropdownLists = {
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
import {
  calculateOrder,
  createEmptyOrder,
  getOrderProducedTotals,
  isOrderFullyDelivered,
  isOrderPendingSiraj,
  parseCsvToOrders,
  validateOrderDelivery,
} from './utils/calculations';
import {
  computeCriticalWarehouseItems,
  getWarehouseItemStatus,
} from './utils/warehouseBom';
import { exportOrdersToXlsx, importOrdersFromXlsx } from './utils/excel';
import { hasPerm, ROLE_LABELS } from './utils/permissions';
import {
  api,
  BootstrapResponse,
  clearStoredAuthSession,
  getApiAuthToken,
  loadStoredAuthSession,
  saveStoredAuthSession,
  setApiAuthToken,
} from './api/client';
import { OrderForm } from './components/OrderForm';
import { OrdersTable } from './components/OrdersTable';
import {
  AlertsModal,
  DeliveryModal,
  DropdownListsModal,
  OrderDetailsModal,
  PaymentModal,
  PrintPreviewModal,
  ProductionModal,
  SirajSaleModal,
  StatisticsModal,
  WarehouseModal,
} from './components/Modals';
import {
  AuthGate,
  ProductionStockModal,
  UserProfileModal,
  UsersAdminModal,
  getLocalUserAvatar,
} from './components/ExtraModals';
import { PWAInstallButton } from './components/PWAInstallButton';
import { LabelPrintModal } from './components/LabelPrintModal';
import { useOnlineStatus } from './hooks/useOnlineStatus';
import {
  buildOrderHashMap,
  computeOrderContentHash,
  diffOrderFields,
  enqueueOutboxAction,
  isLikelyNetworkError,
  listOutboxActions,
  loadCachedSnapshot,
  loadSyncMeta,
  OfflineOutboxItem,
  removeOutboxAction,
  saveCachedSnapshot,
  saveSyncMeta,
} from './utils/offlineSync';

function getNextOrderNumber(orders: DoorOrder[]): string {
  const numericIds = orders
    .map((o) => Number(o.orderNumber))
    .filter((n) => !Number.isNaN(n) && Number.isFinite(n));
  const maxId = numericIds.length > 0 ? Math.max(...numericIds) : 400;
  return String(maxId + 1);
}

export default function App() {
  const [authState, setAuthState] = useState<'checking' | 'bootstrap' | 'login' | 'ready'>('checking');
  const [currentUser, setCurrentUser] = useState<PublicUserAccount | null>(null);
  const [isRefreshing, setIsRefreshing] = useState(false);

  const [orders, setOrders] = useState<DoorOrder[]>([]);
  const [lists, setLists] = useState<DropdownLists>(DEFAULT_DROPDOWN_LISTS);
  const [warehouseItems, setWarehouseItems] = useState<WarehouseItem[]>([]);
  const [warehouseMovements, setWarehouseMovements] = useState<WarehouseMovement[]>([]);
  const [bomRules, setBomRules] = useState<BomRule[]>([]);
  const [lockTypeItems, setLockTypeItems] = useState<LockTypeItem[]>([]);
  const [productionStock, setProductionStock] = useState<ProductionStockItem[]>([]);
  const [productionStockMovements, setProductionStockMovements] = useState<ProductionStockMovement[]>([]);

  const [selectedOrderId, setSelectedOrderId] = useState<string | null>(null);
  const [formOrder, setFormOrder] = useState<DoorOrder>(() => createEmptyOrder('401'));
  const [validationError, setValidationError] = useState<string | null>(null);
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  const [filters, setFilters] = useState<FilterState>({
    searchQuery: '',
    day: '',
    month: '',
    year: '',
    showDoors: true,
    showJarjooba: true,
    showCovers: true,
    statusFilter: 'all',
    sortBy: 'newest',
  });

  const [showStatsModal, setShowStatsModal] = useState(false);
  const [showListsModal, setShowListsModal] = useState(false);
  const [showAlertsModal, setShowAlertsModal] = useState(false);
  const [showWarehouseModal, setShowWarehouseModal] = useState(false);
  const [showProdStockModal, setShowProdStockModal] = useState(false);
  const [showUsersModal, setShowUsersModal] = useState(false);
  const [showProfileModal, setShowProfileModal] = useState(false);
  const [localAvatar, setLocalAvatar] = useState('');
  const [showExcelMenu, setShowExcelMenu] = useState(false);
  const [showUserMenu, setShowUserMenu] = useState(false);
  const [showDatePopup, setShowDatePopup] = useState(false);
  const [datePickerMode, setDatePickerMode] = useState<'day' | 'month' | 'year'>('day');
  const { isOnline, probeServer } = useOnlineStatus();
  const [mobileTab, setMobileTab] = useState<'orders' | 'form' | 'more'>('orders');
  const [pendingSyncCount, setPendingSyncCount] = useState(0);
  const [isSyncing, setIsSyncing] = useState(false);

  const [deliveryModalOrder, setDeliveryModalOrder] = useState<DoorOrder | null>(null);
  const [paymentModalOrder, setPaymentModalOrder] = useState<DoorOrder | null>(null);
  const [detailsModalOrder, setDetailsModalOrder] = useState<DoorOrder | null>(null);
  const [productionModalOrder, setProductionModalOrder] = useState<DoorOrder | null>(null);
  const [sirajModalOrder, setSirajModalOrder] = useState<DoorOrder | null>(null);
  const [printMode, setPrintMode] = useState<PrintMode>(null);
  const [printModalOrder, setPrintModalOrder] = useState<DoorOrder | null>(null);
  const [labelModalOrder, setLabelModalOrder] = useState<DoorOrder | null>(null);

  const csvImportRef = useRef<HTMLInputElement>(null);
  const excelMenuRef = useRef<HTMLDivElement>(null);
  const userMenuRef = useRef<HTMLDivElement>(null);
  const datePopupRef = useRef<HTMLDivElement>(null);
  const flushingRef = useRef(false);
  const lastSyncedOrderHashesRef = useRef<Record<string, string>>({});
  const lastServerHashRef = useRef<string>('');
  const lastServerOrderHashesRef = useRef<Record<string, string>>({});

  useEffect(() => {
    setLocalAvatar(currentUser?.username ? getLocalUserAvatar(currentUser.username) : '');
  }, [currentUser?.username]);

  useEffect(() => {
    if (!showExcelMenu && !showUserMenu && !showDatePopup) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (showExcelMenu && excelMenuRef.current && !excelMenuRef.current.contains(target)) {
        setShowExcelMenu(false);
      }
      if (showUserMenu && userMenuRef.current && !userMenuRef.current.contains(target)) {
        setShowUserMenu(false);
      }
      if (showDatePopup && datePopupRef.current && !datePopupRef.current.contains(target)) {
        setShowDatePopup(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [showExcelMenu, showUserMenu, showDatePopup]);

  const showToast = (msg: string) => {
    setToastMessage(msg);
    setTimeout(() => {
      setToastMessage((prev) => (prev === msg ? null : prev));
    }, 3400);
  };

  const resetSessionToLogin = () => {
    clearStoredAuthSession();
    lastSyncedOrderHashesRef.current = {};
    lastServerHashRef.current = '';
    lastServerOrderHashesRef.current = {};
    setCurrentUser(null);
    setOrders([]);
    setWarehouseItems([]);
    setWarehouseMovements([]);
    setBomRules([]);
    setProductionStock([]);
    setProductionStockMovements([]);
    setSelectedOrderId(null);
    setAuthState('login');
  };

  const handleApiError = (err: unknown, fallback = 'تعذّر تنفيذ العملية على الخادم.') => {
    const msg = err instanceof Error ? err.message : fallback;
    showToast(msg);
    if (
      msg.includes('انتهت صلاحية') ||
      msg.includes('يرجى تسجيل الدخول') ||
      msg.includes('الحساب غير موجود أو موقوف')
    ) {
      resetSessionToLogin();
    }
  };

  const persistCurrentSnapshotToOffline = async (
    nextOrders = orders,
    nextLists = lists,
    nextWhItems = warehouseItems,
    nextWhMovs = warehouseMovements,
    nextBoms = bomRules,
    nextProdStock = productionStock,
    nextProdMovs = productionStockMovements,
    userOverride = currentUser,
    nextLockTypes = lockTypeItems
  ) => {
    if (!userOverride) return;
    await saveCachedSnapshot(userOverride.username, {
      user: userOverride,
      orders: nextOrders,
      lists: nextLists,
      warehouseItems: nextWhItems,
      warehouseMovements: nextWhMovs,
      bomRules: nextBoms,
      lockTypeItems: nextLockTypes,
      productionStock: nextProdStock,
      productionStockMovements: nextProdMovs,
    });
  };

  const refreshOutboxBadge = async (username?: string) => {
    const target = username || currentUser?.username;
    if (!target) {
      setPendingSyncCount(0);
      return;
    }
    const items = await listOutboxActions(target);
    setPendingSyncCount(items.length);
  };

  const executeOutboxItem = async (item: OfflineOutboxItem) => {
    const p = item.payload as Record<string, unknown>;
    switch (item.action) {
      case 'createOrder':
        await api.createOrder(p as unknown as DoorOrder);
        break;
      case 'updateOrder': {
        const ordPayload = p.order as Partial<DoorOrder> | undefined;
        if (!ordPayload || Object.keys(ordPayload).length === 0) {
          break;
        }
        await api.updateOrder(
          String(p.id),
          ordPayload,
          typeof p.expectedUpdatedAt === 'string' ? p.expectedUpdatedAt : undefined
        );
        break;
      }
      case 'deleteOrder':
        await api.deleteOrder(String(p.id));
        break;
      case 'saveProduction':
        await api.saveProduction(String(p.orderId), p.data as Parameters<typeof api.saveProduction>[1]);
        break;
      case 'saveDelivery':
        await api.saveDelivery(String(p.orderId), p.data as Parameters<typeof api.saveDelivery>[1]);
        break;
      case 'savePayments':
        await api.savePayments(String(p.orderId), p.data as Parameters<typeof api.savePayments>[1]);
        break;
      case 'saveSiraj':
        await api.saveSiraj(String(p.orderId), p.data as Parameters<typeof api.saveSiraj>[1]);
        break;
      case 'warehouseIncoming':
        await api.warehouseIncoming(p as Parameters<typeof api.warehouseIncoming>[0]);
        break;
      case 'warehouseConsumed':
        await api.warehouseConsumed(p as Parameters<typeof api.warehouseConsumed>[0]);
        break;
      case 'warehouseAdjust':
        await api.warehouseAdjust(p as Parameters<typeof api.warehouseAdjust>[0]);
        break;
      case 'updateLists':
        await api.updateLists(p as unknown as DropdownLists);
        break;
    }
  };

  const applyBootstrappedSnapshot = async (
    data: BootstrapResponse,
    keepSelection: boolean,
    serverHash?: string,
    orderServerHashes?: Record<string, string>
  ) => {
    setCurrentUser(data.user);
    const activeToken = getApiAuthToken();
    if (activeToken) {
      saveStoredAuthSession(activeToken, data.user);
    }
    setOrders(data.orders);
    setLists(data.lists);
    setWarehouseItems(data.warehouseItems);
    setWarehouseMovements(data.warehouseMovements);
    setBomRules(data.bomRules);
    setLockTypeItems(Array.isArray(data.lockTypeItems) ? data.lockTypeItems : []);
    setProductionStock(data.productionStock);
    setProductionStockMovements(data.productionStockMovements);
    if (!keepSelection) {
      setSelectedOrderId(null);
      setFormOrder(createEmptyOrder(getNextOrderNumber(data.orders)));
    }
    const orderHashes = await buildOrderHashMap(data.orders);
    lastSyncedOrderHashesRef.current = orderHashes;
    if (serverHash !== undefined) {
      lastServerHashRef.current = serverHash;
    }
    if (orderServerHashes !== undefined) {
      lastServerOrderHashesRef.current = orderServerHashes;
    }
    await saveCachedSnapshot(data.user.username, data);
    await saveSyncMeta(data.user.username, {
      serverHash: lastServerHashRef.current,
      lastSyncedAt: data.lastSyncedAt || new Date().toISOString(),
      orderHashes,
      orderServerHashes: lastServerOrderHashesRef.current,
    });
    await refreshOutboxBadge(data.user.username);
    setAuthState('ready');
  };

  const hydrateFromServer = async (
    keepSelection = false,
    userForFallback?: PublicUserAccount
  ): Promise<'unchanged' | 'updated' | 'offline' | false> => {
    setIsRefreshing(true);
    try {
      const targetUsername = userForFallback?.username || currentUser?.username || '';
      const cachedBefore = targetUsername ? await loadCachedSnapshot(targetUsername) : null;
      if (targetUsername && !lastServerHashRef.current) {
        const meta = await loadSyncMeta(targetUsername);
        if (meta && cachedBefore) {
          lastServerHashRef.current = meta.serverHash || '';
          lastServerOrderHashesRef.current = meta.orderServerHashes || {};
          lastSyncedOrderHashesRef.current = meta.orderHashes || {};
        }
      }

      const deltaRes = await api.getBootstrapDelta(
        cachedBefore ? lastServerHashRef.current : '',
        cachedBefore ? lastServerOrderHashesRef.current : {}
      );

      if (deltaRes.unchanged && cachedBefore) {
        // Zero-download path: hash matched server, hydrate from cache if needed
        if (authState !== 'ready' || orders.length === 0) {
          await applyBootstrappedSnapshot(
            cachedBefore.data,
            keepSelection,
            deltaRes.serverHash || lastServerHashRef.current,
            lastServerOrderHashesRef.current
          );
        } else {
          setAuthState('ready');
        }
        return 'unchanged';
      }

      if (deltaRes.delta && cachedBefore) {
        // Delta merge path: apply ONLY changed rows and removed order IDs
        const baseOrders = orders.length > 0 ? orders : cachedBefore.data.orders;
        const changedMap = new Map<string, DoorOrder>();
        for (const co of deltaRes.changedOrders || []) {
          changedMap.set(co.id, co);
        }
        let mergedOrders: DoorOrder[];
        if (Array.isArray(deltaRes.presentOrderIds)) {
          const existingById = new Map(baseOrders.map((o) => [o.id, o]));
          mergedOrders = deltaRes.presentOrderIds
            .map((id) => changedMap.get(id) || existingById.get(id))
            .filter((o): o is DoorOrder => Boolean(o));
        } else {
          const updatedExisting = baseOrders.map((o) => changedMap.get(o.id) || o);
          const existingIds = new Set(baseOrders.map((o) => o.id));
          const newlyAdded = (deltaRes.changedOrders || []).filter((co) => !existingIds.has(co.id));
          mergedOrders = [...newlyAdded, ...updatedExisting];
        }

        const mergedSnapshot: BootstrapResponse = {
          user: deltaRes.user || cachedBefore.data.user,
          orders: mergedOrders,
          lists: deltaRes.lists || cachedBefore.data.lists,
          warehouseItems: deltaRes.warehouseItems ?? cachedBefore.data.warehouseItems,
          warehouseMovements: deltaRes.warehouseMovements ?? cachedBefore.data.warehouseMovements,
          bomRules: deltaRes.bomRules ?? cachedBefore.data.bomRules,
          lockTypeItems: deltaRes.lockTypeItems ?? cachedBefore.data.lockTypeItems ?? [],
          productionStock: deltaRes.productionStock ?? cachedBefore.data.productionStock,
          productionStockMovements:
            deltaRes.productionStockMovements ?? cachedBefore.data.productionStockMovements,
          serverHash: deltaRes.serverHash,
          orderServerHashes: deltaRes.orderServerHashes,
          lastSyncedAt: deltaRes.lastSyncedAt,
        };
        await applyBootstrappedSnapshot(
          mergedSnapshot,
          keepSelection,
          deltaRes.serverHash || '',
          deltaRes.orderServerHashes || {}
        );
        return 'updated';
      }

      // Full initial bootstrap fallback (first login or server hash unavailable)
      const fullData: BootstrapResponse = deltaRes.user && Array.isArray(deltaRes.orders)
        ? (deltaRes as unknown as BootstrapResponse)
        : await api.getBootstrap();

      await applyBootstrappedSnapshot(
        fullData,
        keepSelection,
        deltaRes.serverHash ?? fullData.serverHash ?? '',
        deltaRes.orderServerHashes ?? fullData.orderServerHashes ?? {}
      );
      return 'updated';
    } catch (err) {
      const fallbackUser = userForFallback || currentUser;
      if (fallbackUser && isLikelyNetworkError(err)) {
        const cached = await loadCachedSnapshot(fallbackUser.username);
        if (cached) {
          setCurrentUser(cached.data.user);
          setOrders(cached.data.orders);
          setLists(cached.data.lists);
          setWarehouseItems(cached.data.warehouseItems);
          setWarehouseMovements(cached.data.warehouseMovements);
          setBomRules(cached.data.bomRules);
          setLockTypeItems(Array.isArray(cached.data.lockTypeItems) ? cached.data.lockTypeItems : []);
          setProductionStock(cached.data.productionStock);
          setProductionStockMovements(cached.data.productionStockMovements);
          lastSyncedOrderHashesRef.current = await buildOrderHashMap(cached.data.orders);
          if (!keepSelection) {
            setSelectedOrderId(null);
            setFormOrder(createEmptyOrder(getNextOrderNumber(cached.data.orders)));
          }
          await refreshOutboxBadge(cached.data.user.username);
          setAuthState('ready');
          showToast('تم فتح آخر نسخة مخزنة للعمل بدون نت (أوفلاين)');
          return 'offline';
        }
      }
      handleApiError(err, 'تعذّر تحميل البيانات من الخادم.');
      return false;
    } finally {
      setIsRefreshing(false);
    }
  };

  const handleManualOrAutoSync = async (silent = false) => {
    if (flushingRef.current || authState !== 'ready' || !currentUser) return;
    flushingRef.current = true;
    setIsSyncing(true);
    try {
      const reachable = await probeServer();
      if (!reachable) {
        if (!silent) showToast('لا يوجد اتصال بالخادم حالياً — سيتم حفظ التعديلات محلياً');
        return;
      }
      const queued = await listOutboxActions(currentUser.username);
      let syncedCount = 0;
      for (const item of queued) {
        try {
          if (item.action === 'updateOrder') {
            const p = item.payload as { id?: string; order?: Partial<DoorOrder> };
            if (!p?.order || Object.keys(p.order).length === 0) {
              await removeOutboxAction(item.id);
              continue;
            }
          }
          await executeOutboxItem(item);
          await removeOutboxAction(item.id);
          syncedCount++;
          lastServerHashRef.current = '';
        } catch (err) {
          if (isLikelyNetworkError(err)) {
            throw err;
          }
          await removeOutboxAction(item.id);
          showToast(`تعذّر مزامنة (${item.label}): ${err instanceof Error ? err.message : 'تعارض'}`);
        }
      }
      await refreshOutboxBadge(currentUser.username);
      const syncResult = await hydrateFromServer(true, currentUser);
      if (!silent || syncedCount > 0) {
        if (syncedCount > 0) {
          showToast(`تمت المزامنة السحابية ورفع ${syncedCount} تعديل بنجاح`);
        } else if (syncResult === 'unchanged') {
          showToast('البيانات متطابقة تماماً — لا توجد تغييرات للرفع أو التحميل');
        } else {
          showToast('تمت المزامنة وتحديث التغييرات مع الخادم بنجاح');
        }
      }
    } catch (err) {
      if (!silent) {
        showToast(
          isLikelyNetworkError(err)
            ? 'تعذّرت المزامنة لعدم توفر الإنترنت حالياً'
            : err instanceof Error
            ? err.message
            : 'تعذرت المزامنة'
        );
      }
    } finally {
      setIsSyncing(false);
      flushingRef.current = false;
    }
  };

  useEffect(() => {
    if (isOnline && authState === 'ready' && pendingSyncCount > 0) {
      void handleManualOrAutoSync(true);
    }
  }, [isOnline, authState, pendingSyncCount]);

  useEffect(() => {
    let active = true;
    (async () => {
      const savedSession = loadStoredAuthSession();
      if (savedSession) {
        setApiAuthToken(savedSession.token);
        setCurrentUser(savedSession.user);
        const restored = await hydrateFromServer(false, savedSession.user);
        if (!active) return;
        if (restored !== false) {
          return;
        }
        clearStoredAuthSession();
        setCurrentUser(null);
      }

      try {
        const status = await api.getAuthStatus();
        if (!active) return;
        setAuthState(status.needsBootstrap ? 'bootstrap' : 'login');
      } catch {
        if (active) setAuthState('login');
      }
    })();
    return () => {
      active = false;
    };
  }, []);

  const handleAuthenticated = async (token: string, user: PublicUserAccount) => {
    saveStoredAuthSession(token, user);
    setCurrentUser(user);
    await hydrateFromServer(false, user);
    showToast(`مرحباً بك، ${user.fullName}`);
  };

  const handleLogout = async () => {
    try {
      if (isOnline) await api.logout();
    } catch {
      // ignore network error on logout
    }
    setPendingSyncCount(0);
    resetSessionToLogin();
  };

  // RBAC permissions derived from authenticated user
  const canOrdersView = hasPerm(currentUser, 'orders_view');
  const canOrdersEdit = hasPerm(currentUser, 'orders_edit');
  const canOrdersDelete = hasPerm(currentUser, 'orders_delete');
  const canFinance = hasPerm(currentUser, 'finance_view');
  const canPayments = hasPerm(currentUser, 'payments');
  const canProduction = hasPerm(currentUser, 'production');
  const canDelivery = hasPerm(currentUser, 'delivery');
  const canSiraj = hasPerm(currentUser, 'siraj');
  const canWarehouse = hasPerm(currentUser, 'warehouse');
  const canProdStock = hasPerm(currentUser, 'production_stock');
  const canStats = hasPerm(currentUser, 'stats');
  const canAlerts = hasPerm(currentUser, 'alerts');
  const canLists = hasPerm(currentUser, 'lists');
  const canPrintClient = hasPerm(currentUser, 'print_client');
  const canPrintProd = hasPerm(currentUser, 'print_prod');
  const canExportExcel = hasPerm(currentUser, 'export_excel');
  const canUsersAdmin = hasPerm(currentUser, 'users_admin');

  const criticalWarehouseItems = useMemo(
    () => computeCriticalWarehouseItems(warehouseItems),
    [warehouseItems]
  );

  const { overdueCount, upcomingCount, sirajPendingCount, finishedProdCount } = useMemo(() => {
    let overdue = 0;
    let upcoming = 0;
    let sirajPending = 0;
    let finishedProd = 0;
    for (const o of orders) {
      const fDel = isOrderFullyDelivered(o);
      if (fDel) {
        if (isOrderPendingSiraj(o)) sirajPending++;
      } else {
        const c = calculateOrder(o);
        if (c.alertState === 'overdue') overdue++;
        else if (c.alertState === 'upcoming') upcoming++;
      }
      const p = getOrderProducedTotals(o);
      const hasReq = (o.doorsCount || 0) + (o.jarjoobaCount || 0) + (o.coversCount || 0) > 0;
      const allP =
        hasReq &&
        p.doors >= (o.doorsCount || 0) &&
        p.jarjooba >= (o.jarjoobaCount || 0) &&
        p.covers >= (o.coversCount || 0);
      if (allP && !fDel) finishedProd++;
    }
    return {
      overdueCount: overdue,
      upcomingCount: upcoming,
      sirajPendingCount: sirajPending,
      finishedProdCount: finishedProd,
    };
  }, [orders]);

  const ordersMatchingSearchAndDate = useMemo(() => {
    const q = filters.searchQuery.trim().toLowerCase();
    const dFilter = (filters.day || '').trim();
    const mFilter = filters.month.trim();
    const yFilter = filters.year.trim();

    return orders.filter((order) => {
      if (q) {
        const matchesText =
          order.customerName.toLowerCase().includes(q) ||
          order.orderNumber.toLowerCase().includes(q) ||
          order.phone.toLowerCase().includes(q) ||
          order.receiverName.toLowerCase().includes(q) ||
          order.governorate.toLowerCase().includes(q);
        if (!matchesText) return false;
      }

      if (dFilter || mFilter || yFilter) {
        const normalizedDate = (order.deliveryDate || order.orderDate || '').replace(/\//g, '-').slice(0, 10);
        const [yr = '', mo = ''] = normalizedDate.split('-');
        if (dFilter) {
          if (normalizedDate !== dFilter) return false;
        } else {
          if (yFilter && yr !== yFilter) return false;
          if (mFilter && Number(mo) !== Number(mFilter)) return false;
        }
      }

      return true;
    });
  }, [orders, filters.searchQuery, filters.day, filters.month, filters.year]);

  const filteredOrders = useMemo(() => {
    const st = filters.statusFilter;
    if (st === 'all') return ordersMatchingSearchAndDate;

    return ordersMatchingSearchAndDate.filter((order) => {
      const p = getOrderProducedTotals(order);
      const hasP = p.doors > 0 || p.jarjooba > 0 || p.covers > 0;
      const hasReq =
        (order.doorsCount || 0) + (order.jarjoobaCount || 0) + (order.coversCount || 0) > 0;
      const allP =
        hasReq &&
        p.doors >= (order.doorsCount || 0) &&
        p.jarjooba >= (order.jarjoobaCount || 0) &&
        p.covers >= (order.coversCount || 0);
      const fDel = isOrderFullyDelivered(order);
      const hasD =
        (order.deliveredDoors || 0) +
          (order.deliveredJarjooba || 0) +
          (order.deliveredCovers || 0) >
        0;

      switch (st) {
        case 'not_started':
          return !hasP && !fDel;
        case 'in_progress':
          return hasP && !allP && !fDel;
        case 'finished_prod':
          return allP && !fDel;
        case 'partial_deliv':
          return hasD && !fDel;
        case 'completed':
          return fDel;
        case 'siraj_pending':
          return fDel && isOrderPendingSiraj(order);
        case 'overdue':
          return !fDel && calculateOrder(order).alertState === 'overdue';
        case 'upcoming':
          return !fDel && calculateOrder(order).alertState === 'upcoming';
        default:
          return true;
      }
    });
  }, [ordersMatchingSearchAndDate, filters.statusFilter]);

  const validateForm = (): boolean => {
    if (!formOrder.orderNumber.trim()) {
      setValidationError('يرجى إدخال رقم الطلب قبل الحفظ.');
      return false;
    }
    if (!formOrder.customerName.trim()) {
      setValidationError('يرجى إدخال اسم العميل قبل الحفظ.');
      return false;
    }
    if (
      (formOrder.doorsCount || 0) <= 0 &&
      (formOrder.jarjoobaCount || 0) <= 0 &&
      (formOrder.coversCount || 0) <= 0
    ) {
      setValidationError('يرجى إدخال عدد الأبواب أو القطع المطلوبة.');
      return false;
    }
    const deliveryErr = validateOrderDelivery(formOrder);
    if (deliveryErr) {
      setValidationError(deliveryErr);
      showToast(deliveryErr);
      return false;
    }
    setValidationError(null);
    return true;
  };

  const formatCriticalSummary = (criticalItems: WarehouseItem[]) =>
    criticalItems
      .map((it) => {
        const st = getWarehouseItemStatus(it);
        return `${it.name}: متبقي ${st.remaining} ${it.unit}`;
      })
      .join(' | ');

  const queueOffline = async (
    action: OfflineOutboxItem['action'],
    label: string,
    payload: unknown,
    nextOrders = orders,
    nextLists = lists,
    nextWhItems = warehouseItems,
    nextWhMovs = warehouseMovements,
    nextBoms = bomRules,
    nextProdStock = productionStock,
    nextProdMovs = productionStockMovements
  ) => {
    if (!currentUser) return;
    await enqueueOutboxAction(currentUser.username, action, label, payload);
    await persistCurrentSnapshotToOffline(
      nextOrders,
      nextLists,
      nextWhItems,
      nextWhMovs,
      nextBoms,
      nextProdStock,
      nextProdMovs
    );
    await refreshOutboxBadge(currentUser.username);
    showToast(`تم حفظ (${label}) محلياً أوفلاين — ستتم المزامنة عند عودة النت`);
  };

  const handleSaveNew = async () => {
    if (!canOrdersEdit) return;
    if (!validateForm()) return;
    const requestedNum = formOrder.orderNumber.trim();
    const offlineNewOrder: DoorOrder = {
      ...formOrder,
      id: formOrder.id || `order-${Date.now()}`,
      updatedAt: new Date().toISOString(),
    };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.createOrder(formOrder);
      const nextOrders = [res.order, ...orders];
      setOrders(nextOrders);
      setSelectedOrderId(res.order.id);
      setFormOrder(res.order);
      setWarehouseItems(res.warehouseItems);
      if (canWarehouse) setWarehouseMovements(res.warehouseMovements);
      lastSyncedOrderHashesRef.current[res.order.id] = await computeOrderContentHash(res.order);
      lastServerHashRef.current = '';
      await persistCurrentSnapshotToOffline(
        nextOrders,
        lists,
        res.warehouseItems,
        canWarehouse ? res.warehouseMovements : warehouseMovements
      );

      const baseMsg =
        requestedNum && res.order.orderNumber !== requestedNum
          ? `تم حفظ الطلب برقم جديد #${res.order.orderNumber} لعدم تكرار الرقم`
          : `تم حفظ الطلب #${res.order.orderNumber} بنجاح`;
      if (res.touchedCritical.length > 0) {
        showToast(`${baseMsg} — ⚠️ مخزن حرج: ${formatCriticalSummary(res.touchedCritical)}`);
      } else {
        showToast(baseMsg);
      }
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const nextOrders = [offlineNewOrder, ...orders];
        setOrders(nextOrders);
        setSelectedOrderId(offlineNewOrder.id);
        setFormOrder(offlineNewOrder);
        await queueOffline('createOrder', `طلب #${offlineNewOrder.orderNumber}`, offlineNewOrder, nextOrders);
        return;
      }
      handleApiError(err, 'تعذّر حفظ الطلب.');
    }
  };

  const handleUpdate = async () => {
    if (!canOrdersEdit || !selectedOrderId) return;
    if (!validateForm()) return;
    const baseOrder = orders.find((o) => o.id === selectedOrderId);
    const nextHash = await computeOrderContentHash(formOrder);
    const prevHash =
      lastSyncedOrderHashesRef.current[selectedOrderId] ||
      (baseOrder ? await computeOrderContentHash(baseOrder) : '');
    if (prevHash && nextHash === prevHash) {
      showToast('لم تتغير بيانات الطلب — تم تخطي الرفع');
      return;
    }

    const deltaFields = diffOrderFields(baseOrder, formOrder);
    if (Object.keys(deltaFields).length === 0) {
      showToast('لم تتغير بيانات الطلب — تم تخطي الرفع');
      return;
    }

    const expectedUpdatedAt = formOrder.updatedAt;
    const offlineUpdated: DoorOrder = {
      ...formOrder,
      id: selectedOrderId,
      updatedAt: new Date().toISOString(),
    };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.updateOrder(selectedOrderId, deltaFields, expectedUpdatedAt);
      const nextOrders = orders.map((o) => (o.id === selectedOrderId ? res.order : o));
      setOrders(nextOrders);
      setFormOrder(res.order);
      setWarehouseItems(res.warehouseItems);
      if (canWarehouse) setWarehouseMovements(res.warehouseMovements);
      lastSyncedOrderHashesRef.current[res.order.id] = await computeOrderContentHash(res.order);
      lastServerHashRef.current = '';
      await persistCurrentSnapshotToOffline(
        nextOrders,
        lists,
        res.warehouseItems,
        canWarehouse ? res.warehouseMovements : warehouseMovements
      );

      if (res.touchedCritical.length > 0) {
        showToast(
          `تم تحديث الطلب #${res.order.orderNumber} — ⚠️ مخزن حرج: ${formatCriticalSummary(res.touchedCritical)}`
        );
      } else {
        showToast(`تم تحديث بيانات الطلب #${res.order.orderNumber}`);
      }
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const nextOrders = orders.map((o) => (o.id === selectedOrderId ? offlineUpdated : o));
        setOrders(nextOrders);
        setFormOrder(offlineUpdated);
        await queueOffline(
          'updateOrder',
          `تعديل #${offlineUpdated.orderNumber}`,
          { id: selectedOrderId, order: deltaFields, expectedUpdatedAt },
          nextOrders
        );
        return;
      }
      handleApiError(err, 'تعذّر تحديث الطلب.');
    }
  };

  const handleDelete = async () => {
    if (!canOrdersDelete || !selectedOrderId) return;
    const deletedOrder = orders.find((o) => o.id === selectedOrderId);
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.deleteOrder(selectedOrderId);
      const remaining = orders.filter((o) => o.id !== selectedOrderId);
      setOrders(remaining);
      setSelectedOrderId(null);
      setFormOrder(createEmptyOrder(getNextOrderNumber(remaining)));
      setValidationError(null);
      setWarehouseItems(res.warehouseItems);
      if (canWarehouse) setWarehouseMovements(res.warehouseMovements);
      await persistCurrentSnapshotToOffline(
        remaining,
        lists,
        res.warehouseItems,
        canWarehouse ? res.warehouseMovements : warehouseMovements
      );
      showToast(`تم حذف الطلب #${res.deletedOrderNumber}`);
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const remaining = orders.filter((o) => o.id !== selectedOrderId);
        setOrders(remaining);
        setSelectedOrderId(null);
        setFormOrder(createEmptyOrder(getNextOrderNumber(remaining)));
        setValidationError(null);
        await queueOffline(
          'deleteOrder',
          `حذف #${deletedOrder?.orderNumber || ''}`,
          { id: selectedOrderId },
          remaining
        );
        return;
      }
      handleApiError(err, 'تعذّر حذف الطلب.');
    }
  };

  const handleResetNew = () => {
    setSelectedOrderId(null);
    setValidationError(null);
    setFormOrder(createEmptyOrder(getNextOrderNumber(orders)));
    setMobileTab('form');
  };

  const handleSelectOrder = (order: DoorOrder) => {
    setSelectedOrderId(order.id);
    setFormOrder({ ...order });
    setValidationError(null);
  };

  const syncUpdatedOrderInState = (updated: DoorOrder) => {
    setOrders((prev) => prev.map((o) => (o.id === updated.id ? updated : o)));
    if (selectedOrderId === updated.id) setFormOrder({ ...updated });
    setDeliveryModalOrder((prev) => (prev && prev.id === updated.id ? updated : prev));
    setPaymentModalOrder((prev) => (prev && prev.id === updated.id ? updated : prev));
    setProductionModalOrder((prev) => (prev && prev.id === updated.id ? updated : prev));
    setSirajModalOrder((prev) => (prev && prev.id === updated.id ? updated : prev));
    setDetailsModalOrder((prev) => (prev && prev.id === updated.id ? updated : prev));
    lastServerHashRef.current = '';
    void computeOrderContentHash(updated).then((h) => {
      lastSyncedOrderHashesRef.current[updated.id] = h;
    });
  };

  const handleSaveDelivery = async (
    orderId: string,
    deliveredDoors: number,
    deliveredJarjooba: number,
    deliveredCovers: number,
    receiverName: string,
    newStatus: DeliveryStatus,
    deliveryLogs: DeliveryLog[]
  ) => {
    const payload = {
      deliveredDoors,
      deliveredJarjooba,
      deliveredCovers,
      receiverName,
      deliveryStatus: newStatus,
      deliveryLogs,
    };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.saveDelivery(orderId, payload);
      syncUpdatedOrderInState(res.order);
      setProductionStock(res.productionStock);
      setProductionStockMovements(res.productionStockMovements);
      const nextOrders = orders.map((o) => (o.id === res.order.id ? res.order : o));
      await persistCurrentSnapshotToOffline(
        nextOrders,
        lists,
        warehouseItems,
        warehouseMovements,
        bomRules,
        res.productionStock,
        res.productionStockMovements
      );
      if (res.order.deliveryStatus === 'تم الاستلام' && !res.order.sirajSold) {
        showToast('تم استلام الطلب بالكامل — ⚠️ يجب بيع الفاتورة في برنامج السراج');
      } else {
        showToast(`تم تحديث وجبات الاستلام (${res.order.deliveryStatus})`);
      }
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const target = orders.find((o) => o.id === orderId);
        if (target) {
          const optimistic: DoorOrder = {
            ...target,
            ...payload,
            updatedAt: new Date().toISOString(),
          };
          syncUpdatedOrderInState(optimistic);
          const nextOrders = orders.map((o) => (o.id === orderId ? optimistic : o));
          await queueOffline('saveDelivery', `استلام #${target.orderNumber}`, { orderId, data: payload }, nextOrders);
        }
        return;
      }
      handleApiError(err, 'تعذّر حفظ سجل الاستلام.');
    }
  };

  const handleSavePayments = async (
    orderId: string,
    depositInput: number,
    paymentLogs: PaymentLog[]
  ) => {
    const payload = { depositInput, paymentLogs };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.savePayments(orderId, payload);
      syncUpdatedOrderInState(res.order);
      const nextOrders = orders.map((o) => (o.id === res.order.id ? res.order : o));
      await persistCurrentSnapshotToOffline(nextOrders);
      showToast('تم تحديث سجل الدفعات المالية للطلب');
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const target = orders.find((o) => o.id === orderId);
        if (target) {
          const optimistic: DoorOrder = {
            ...target,
            depositInput,
            paymentLogs,
            updatedAt: new Date().toISOString(),
          };
          syncUpdatedOrderInState(optimistic);
          const nextOrders = orders.map((o) => (o.id === orderId ? optimistic : o));
          await queueOffline('savePayments', `دفعات #${target.orderNumber}`, { orderId, data: payload }, nextOrders);
        }
        return;
      }
      handleApiError(err, 'تعذّر حفظ سجل الدفعات.');
    }
  };

  const handleSaveSirajSale = async (
    orderId: string,
    sirajSold: boolean,
    sirajInvoiceNo: string,
    sirajSoldDate: string
  ) => {
    const payload = { sirajSold, sirajInvoiceNo, sirajSoldDate };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.saveSiraj(orderId, payload);
      syncUpdatedOrderInState(res.order);
      const nextOrders = orders.map((o) => (o.id === res.order.id ? res.order : o));
      await persistCurrentSnapshotToOffline(nextOrders);
      showToast(
        sirajSold
          ? `تم تأكيد البيع في برنامج السراج${sirajInvoiceNo ? ` (فاتورة #${sirajInvoiceNo})` : ''}`
          : 'تم إلغاء حالة البيع في برنامج السراج'
      );
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const target = orders.find((o) => o.id === orderId);
        if (target) {
          const optimistic: DoorOrder = {
            ...target,
            ...payload,
            updatedAt: new Date().toISOString(),
          };
          syncUpdatedOrderInState(optimistic);
          const nextOrders = orders.map((o) => (o.id === orderId ? optimistic : o));
          await queueOffline('saveSiraj', `السراج #${target.orderNumber}`, { orderId, data: payload }, nextOrders);
        }
        return;
      }
      handleApiError(err, 'تعذّر تحديث حالة السراج.');
    }
  };

  const handleSaveProduction = async (
    orderId: string,
    producedDoors: number,
    producedJarjooba: number,
    producedCovers: number,
    productionLogs: ProductionLog[],
    allowSurplus = false
  ) => {
    const payload = { producedDoors, producedJarjooba, producedCovers, productionLogs, allowSurplus };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.saveProduction(orderId, payload);
      syncUpdatedOrderInState(res.order);
      const nextOrders = orders.map((o) => (o.id === res.order.id ? res.order : o));
      await persistCurrentSnapshotToOffline(nextOrders);
      if (canProdStock) {
        void hydrateFromServer(true);
      }
      showToast('تم تحديث كمية الإنتاج للطلب');
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const target = orders.find((o) => o.id === orderId);
        if (target) {
          const optimistic: DoorOrder = {
            ...target,
            ...payload,
            updatedAt: new Date().toISOString(),
          };
          syncUpdatedOrderInState(optimistic);
          const nextOrders = orders.map((o) => (o.id === orderId ? optimistic : o));
          await queueOffline('saveProduction', `إنتاج #${target.orderNumber}`, { orderId, data: payload }, nextOrders);
        }
        return;
      }
      handleApiError(err, 'تعذّر حفظ سجل الإنتاج.');
    }
  };

  const handleAddWarehouseIncoming = async (
    name: string,
    unit: string,
    qty: number,
    minAlert: number,
    date: string,
    notes: string,
    category: WarehouseCategory = 'shared',
    itemKind?: WarehouseItemKind,
    defaultVeneer?: string,
    defaultEdgeBand?: string,
    imageData?: string,
    itemCode?: string
  ) => {
    const payload = {
      name,
      unit,
      qty,
      minAlert,
      date,
      notes,
      category,
      itemKind,
      defaultVeneer,
      defaultEdgeBand,
      imageData,
      itemCode,
    };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.warehouseIncoming(payload);
      setWarehouseItems(res.warehouseItems);
      setWarehouseMovements(res.warehouseMovements);
      await persistCurrentSnapshotToOffline(orders, lists, res.warehouseItems, res.warehouseMovements);
      showToast(qty > 0 ? `تمت إضافة ${qty} ${unit} من ${name} إلى المخزن` : `تم حفظ بطاقة ${name} في المخزن`);
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const nextItems = [...warehouseItems];
        const existingIdx = nextItems.findIndex((x) => x.name.trim().toLowerCase() === name.trim().toLowerCase());
        if (existingIdx >= 0) {
          nextItems[existingIdx] = {
            ...nextItems[existingIdx],
            incomingQty: nextItems[existingIdx].incomingQty + qty,
            minAlert,
            updatedAt: new Date().toISOString(),
          };
        } else {
          nextItems.push({
            id: `wh-${Date.now()}`,
            name,
            unit,
            category,
            itemKind,
            defaultVeneer,
            defaultEdgeBand,
            imageData,
            itemCode,
            incomingQty: qty,
            consumedQty: 0,
            minAlert,
            updatedAt: new Date().toISOString(),
          });
        }
        const nextMovs: WarehouseMovement[] =
          qty > 0
            ? [
                {
                  id: `whm-${Date.now()}`,
                  date,
                  itemName: name,
                  type: 'وارد',
                  qty,
                  orderNumber: '',
                  notes,
                  category,
                },
                ...warehouseMovements,
              ]
            : warehouseMovements;
        setWarehouseItems(nextItems);
        setWarehouseMovements(nextMovs);
        await queueOffline('warehouseIncoming', `وارد مخزن: ${name}`, payload, orders, lists, nextItems, nextMovs);
        return;
      }
      handleApiError(err);
    }
  };

  const handleAddWarehouseConsumed = async (
    name: string,
    qty: number,
    orderNumber: string,
    date: string,
    notes: string
  ) => {
    const payload = { name, qty, orderNumber, date, notes };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.warehouseConsumed(payload);
      setWarehouseItems(res.warehouseItems);
      setWarehouseMovements(res.warehouseMovements);
      await persistCurrentSnapshotToOffline(orders, lists, res.warehouseItems, res.warehouseMovements);
      if (res.touchedCritical) {
        showToast(`تم خصم ${qty} من ${name} — ⚠️ وصلت المادة إلى الحد الحرج`);
      } else {
        showToast(`تم خصم ${qty} من ${name}`);
      }
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const nextItems = warehouseItems.map((it) =>
          it.name === name ? { ...it, consumedQty: it.consumedQty + qty, updatedAt: new Date().toISOString() } : it
        );
        const targetCategory = warehouseItems.find((it) => it.name === name)?.category || 'shared';
        const nextMovs: WarehouseMovement[] = [
          { id: `whm-${Date.now()}`, date, itemName: name, type: 'مستهلك', qty, orderNumber, notes, category: targetCategory },
          ...warehouseMovements,
        ];
        setWarehouseItems(nextItems);
        setWarehouseMovements(nextMovs);
        await queueOffline('warehouseConsumed', `صرف مخزن: ${name}`, payload, orders, lists, nextItems, nextMovs);
        return;
      }
      handleApiError(err);
    }
  };

  const handleDeleteWarehouseItem = async (name: string) => {
    try {
      const res = await api.warehouseDeleteItem(name);
      setWarehouseItems(res.warehouseItems);
      showToast(`تم حذف بطاقة ${name} من المخزن`);
    } catch (err) {
      handleApiError(err);
    }
  };

  const handleRenameWarehouseItem = (oldName: string, newNameRaw: string): boolean => {
    const newName = newNameRaw.trim();
    if (!oldName || !newName || oldName === newName) return false;
    if (
      warehouseItems.some(
        (i) => i.name.trim().toLowerCase() === newName.toLowerCase() && i.name !== oldName
      )
    ) {
      showToast(`يوجد صنف آخر بنفس الاسم: ${newName}`);
      return false;
    }
    void api
      .warehouseRename({ oldName, newName })
      .then((res) => {
        setWarehouseItems(res.warehouseItems);
        setWarehouseMovements(res.warehouseMovements);
        setBomRules(res.bomRules);
        showToast(`تم تعديل الاسم من «${oldName}» إلى «${newName}»`);
      })
      .catch((err) => handleApiError(err));
    return true;
  };

  const handleAdjustWarehouseStock = async (
    name: string,
    targetRemaining: number,
    date: string,
    notes: string
  ) => {
    const payload = { name, targetRemaining, date, notes };
    try {
      if (!isOnline) throw new TypeError('offline');
      const res = await api.warehouseAdjust(payload);
      setWarehouseItems(res.warehouseItems);
      setWarehouseMovements(res.warehouseMovements);
      await persistCurrentSnapshotToOffline(orders, lists, res.warehouseItems, res.warehouseMovements);
      showToast(`تم تعديل رصيد ${name}`);
    } catch (err) {
      if (isLikelyNetworkError(err)) {
        const nextItems = warehouseItems.map((it) =>
          it.name === name
            ? { ...it, incomingQty: targetRemaining + it.consumedQty, updatedAt: new Date().toISOString() }
            : it
        );
        setWarehouseItems(nextItems);
        await queueOffline('warehouseAdjust', `جرد مخزن: ${name}`, payload, orders, lists, nextItems);
        return;
      }
      handleApiError(err);
    }
  };

  const handleSaveBomRule = async (
    doorType: BomDoorType,
    sizeBracket: BomSizeBracket,
    itemName: string,
    unit: string,
    qtyPerDoor: number
  ) => {
    try {
      const res = await api.warehouseSaveBom({ doorType, sizeBracket, itemName, unit, qtyPerDoor });
      setBomRules(res.bomRules);
      setWarehouseItems(res.warehouseItems);
      showToast(`تم حفظ قاعدة التركيبة لمادة ${itemName.trim()}`);
    } catch (err) {
      handleApiError(err);
    }
  };

  const handleDeleteBomRule = async (ruleId: string) => {
    try {
      const res = await api.warehouseDeleteBom(ruleId);
      setBomRules(res.bomRules);
      showToast('تم حذف قاعدة التركيبة');
    } catch (err) {
      handleApiError(err);
    }
  };

  const handleSaveLockType = async (payload: {
    id?: string;
    name: string;
    qty: number;
    minAlert: number;
    imageData?: string;
    notes?: string;
  }): Promise<boolean> => {
    try {
      const res = await api.warehouseSaveLockType(payload);
      setLockTypeItems(res.lockTypeItems);
      setLists(res.lists);
      await persistCurrentSnapshotToOffline(
        orders,
        res.lists,
        warehouseItems,
        warehouseMovements,
        bomRules,
        productionStock,
        productionStockMovements,
        currentUser,
        res.lockTypeItems
      );
      showToast(`تم حفظ نوع الكيلون: ${payload.name}`);
      return true;
    } catch (err) {
      handleApiError(err);
      return false;
    }
  };

  const handleDeleteLockType = async (id: string): Promise<boolean> => {
    try {
      const res = await api.warehouseDeleteLockType(id);
      setLockTypeItems(res.lockTypeItems);
      setLists(res.lists);
      await persistCurrentSnapshotToOffline(
        orders,
        res.lists,
        warehouseItems,
        warehouseMovements,
        bomRules,
        productionStock,
        productionStockMovements,
        currentUser,
        res.lockTypeItems
      );
      showToast('تم حذف نوع الكيلون');
      return true;
    } catch (err) {
      handleApiError(err);
      return false;
    }
  };

  const handleResetWarehouseDefaults = async () => {
    try {
      const res = await api.warehouseResetDefaults();
      setWarehouseItems(res.warehouseItems);
      setBomRules(res.bomRules);
      showToast('تمت تهيئة المواد والقشرات والأشرطة والأوجه القياسية واستعادة التركيبة الافتراضية');
    } catch (err) {
      handleApiError(err);
    }
  };

  const handleResetFilters = () => {
    setFilters({
      searchQuery: '',
      day: '',
      month: '',
      year: '',
      showDoors: true,
      showJarjooba: true,
      showCovers: true,
      statusFilter: 'all',
      sortBy: 'newest',
    });
  };

  const handleExportExcel = async () => {
    if (!canExportExcel) return;
    try {
      const blob = await exportOrdersToXlsx(filteredOrders);
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', `طلبات_عطاء_الوارث_${new Date().toISOString().slice(0, 10)}.xlsx`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
      showToast(`تم تصدير ${filteredOrders.length} طلب إلى ملف Excel (.xlsx)`);
    } catch {
      showToast('حدث خطأ أثناء تصدير ملف Excel');
    }
  };

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      let imported: DoorOrder[] = [];
      if (file.name.toLowerCase().endsWith('.csv')) {
        const text = await file.text();
        imported = parseCsvToOrders(text);
      } else {
        const buffer = await file.arrayBuffer();
        imported = await importOrdersFromXlsx(buffer);
      }
      if (imported.length === 0) {
        showToast('تعذّر قراءة بيانات صالحة من ملف Excel المحدد');
        return;
      }
      const res = await api.importOrdersBatch(imported);
      setOrders(res.orders);
      showToast(`تم استيراد ${res.importedCount} طلب بنجاح`);
    } catch (err) {
      handleApiError(err, 'تعذّر قراءة ملف Excel، تأكد من مطابقة الأعمدة للنموذج');
    } finally {
      e.target.value = '';
    }
  };

  if (authState === 'checking') {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6" dir="rtl">
        <div className="bg-white border border-slate-200 rounded-2xl px-6 py-5 flex items-center gap-3 text-sm font-bold text-slate-700 shadow-sm">
          <Loader2 className="w-5 h-5 animate-spin text-teal-700 shrink-0" />
          <span>جاري استعادة الجلسة والاتصال بالخادم...</span>
        </div>
      </div>
    );
  }

  if (authState === 'bootstrap' || authState === 'login') {
    return <AuthGate mode={authState} isOnline={isOnline} onAuthenticated={handleAuthenticated} />;
  }

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900 overflow-x-hidden">
      {/* Compact Sticky Top Bar */}
      <header className="sticky top-0 z-30 bg-white border-b border-slate-200 px-3 sm:px-5 h-14 sm:h-16 flex items-center justify-between gap-2 no-print">
        <div className="flex items-center gap-2 min-w-0">
          <div className="text-sm sm:text-base font-bold tracking-tight text-slate-900 whitespace-nowrap truncate">
            عطاء الوارث
          </div>
          <span
            title={
              !isOnline
                ? 'غير متصل — وضع أوفلاين'
                : pendingSyncCount > 0
                ? `متصل — ${pendingSyncCount} عمليات بانتظار المزامنة`
                : 'متصل ومتزامن'
            }
            aria-label={isOnline ? 'متصل' : 'غير متصل'}
            className="inline-flex items-center gap-1 shrink-0"
          >
            <span
              className={`w-2.5 h-2.5 rounded-full ring-2 ${
                !isOnline
                  ? 'bg-slate-400 ring-slate-100'
                  : pendingSyncCount > 0
                  ? 'bg-blue-500 ring-blue-100'
                  : 'bg-emerald-500 ring-emerald-100'
              }`}
            />
            {pendingSyncCount > 0 && (
              <span className="px-1.5 py-0.2 rounded-md bg-blue-600 text-white text-[10px] font-bold font-mono-tabular">
                {pendingSyncCount}
              </span>
            )}
          </span>
        </div>

        {/* Desktop Nav Links (RBAC-filtered) */}
        <nav className="hidden lg:flex items-center gap-4 text-xs font-medium text-slate-600">
          {canOrdersView && (
            <button
              type="button"
              onClick={handleResetFilters}
              className="hover:text-slate-900 hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              عرض الكل
            </button>
          )}
          {canAlerts && (
            <button
              type="button"
              onClick={() => setShowAlertsModal(true)}
              className={`transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                sirajPendingCount > 0 || overdueCount > 0
                  ? 'px-2.5 py-1 rounded-md bg-indigo-50 border border-indigo-200 text-indigo-800 font-bold hover:bg-indigo-100'
                  : 'hover:text-slate-900 hover:underline underline-offset-4'
              }`}
            >
              {sirajPendingCount > 0
                ? `فحص التنبيهات (${sirajPendingCount} للسراج)`
                : 'فحص التنبيهات'}
            </button>
          )}
          {canStats && (
            <button
              type="button"
              onClick={() => setShowStatsModal(true)}
              className="hover:text-slate-900 hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              تقارير
            </button>
          )}
          {canWarehouse && (
            <button
              type="button"
              onClick={() => setShowWarehouseModal(true)}
              className={`transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                criticalWarehouseItems.length > 0
                  ? 'px-2.5 py-1 rounded-md bg-rose-50 border border-rose-200 text-rose-700 font-bold hover:bg-rose-100'
                  : 'hover:text-slate-900 hover:underline underline-offset-4'
              }`}
            >
              {criticalWarehouseItems.length > 0
                ? `المخزن ⚠️ (${criticalWarehouseItems.length} حرج)`
                : 'المخزن'}
            </button>
          )}
          {canProdStock && (
            <button
              type="button"
              onClick={() => setShowProdStockModal(true)}
              className="inline-flex items-center gap-1 hover:text-slate-900 hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Boxes className="w-3.5 h-3.5 text-teal-700" />
              <span>الإنتاج المخزني ({productionStock.reduce((s, x) => s + (x.qty || 0), 0)})</span>
            </button>
          )}
          {canUsersAdmin && (
            <button
              type="button"
              onClick={() => setShowUsersModal(true)}
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-slate-900 text-white font-bold hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Users className="w-3.5 h-3.5" />
              <span>الحسابات</span>
            </button>
          )}
        </nav>

        {/* Left Actions (in RTL): Sync + PWA Install + Merged Excel Menu + Circular Avatar Badge */}
        <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
          <button
            type="button"
            onClick={() => void handleManualOrAutoSync(false)}
            disabled={isSyncing || isRefreshing}
            title="مزامنة الآن"
            aria-label="مزامنة الآن"
            className="inline-flex items-center justify-center w-9 h-9 text-slate-700 bg-slate-100 border border-slate-200 rounded-lg hover:bg-slate-200 transition-colors cursor-pointer"
          >
            {isSyncing || isRefreshing ? (
              <RefreshCw className="w-4 h-4 animate-spin text-teal-700" />
            ) : pendingSyncCount > 0 ? (
              <CloudUpload className="w-4 h-4 text-blue-600" />
            ) : (
              <RefreshCw className="w-4 h-4" />
            )}
          </button>

          <div>
            <PWAInstallButton compact />
          </div>

          {canExportExcel && (
            <div ref={excelMenuRef} className="relative hidden sm:block">
              <input
                ref={csvImportRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportExcel}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => setShowExcelMenu((v) => !v)}
                className="inline-flex items-center gap-1 h-9 px-3 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <FileDown className="w-3.5 h-3.5" />
                <span>Excel</span>
                <ChevronDown className="w-3.5 h-3.5 opacity-80" />
              </button>
              {showExcelMenu && (
                <div className="absolute left-0 mt-1.5 w-44 bg-white border border-slate-200 rounded-xl shadow-lg py-1 z-50">
                  <button
                    type="button"
                    onClick={() => {
                      setShowExcelMenu(false);
                      void handleExportExcel();
                    }}
                    className="w-full px-3 py-2 text-xs font-semibold text-slate-800 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
                  >
                    <FileDown className="w-3.5 h-3.5 text-teal-700" />
                    <span>تصدير Excel</span>
                  </button>
                  {canOrdersEdit && (
                    <button
                      type="button"
                      onClick={() => {
                        setShowExcelMenu(false);
                        csvImportRef.current?.click();
                      }}
                      className="w-full px-3 py-2 text-xs font-semibold text-slate-800 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
                    >
                      <FileUp className="w-3.5 h-3.5 text-slate-500" />
                      <span>استيراد Excel</span>
                    </button>
                  )}
                </div>
              )}
            </div>
          )}

          {currentUser && (
            <div ref={userMenuRef} className="relative">
              <button
                type="button"
                onClick={() => setShowUserMenu((v) => !v)}
                title={`${currentUser.fullName} · ${ROLE_LABELS[currentUser.role]}`}
                className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded-xl hover:bg-slate-100 transition-colors cursor-pointer min-w-[54px]"
              >
                <div className="w-8 h-8 rounded-full overflow-hidden bg-teal-700 text-white flex items-center justify-center text-xs font-bold border-2 border-teal-100 shrink-0">
                  {localAvatar ? (
                    <img
                      src={localAvatar}
                      alt={currentUser.fullName}
                      className="w-full h-full object-cover"
                    />
                  ) : (
                    (currentUser.fullName || currentUser.username || 'م').trim().slice(0, 1).toUpperCase()
                  )}
                </div>
                <span className="text-[10px] font-bold text-slate-700 leading-tight max-w-[72px] truncate mt-0.5">
                  {currentUser.fullName || currentUser.username}
                </span>
              </button>
              {showUserMenu && (
                <div className="absolute left-0 mt-1.5 w-48 bg-white border border-slate-200 rounded-xl shadow-lg py-1 z-50">
                  <div className="px-3 py-2 border-b border-slate-100">
                    <div className="text-xs font-bold text-slate-900 truncate">
                      {currentUser.fullName}
                    </div>
                    <div className="text-[10.5px] text-slate-500 font-semibold">
                      {ROLE_LABELS[currentUser.role]} · @{currentUser.username}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      setShowUserMenu(false);
                      setShowProfileModal(true);
                    }}
                    className="w-full px-3 py-2 text-xs font-semibold text-slate-800 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
                  >
                    <UserCircle2 className="w-3.5 h-3.5 text-teal-700" />
                    <span>حسابي والصورة</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setShowUserMenu(false);
                      void handleLogout();
                    }}
                    className="w-full px-3 py-2 text-xs font-semibold text-rose-700 hover:bg-rose-50 flex items-center gap-2 cursor-pointer"
                  >
                    <LogOut className="w-3.5 h-3.5" />
                    <span>تسجيل الخروج</span>
                  </button>
                </div>
              )}
            </div>
          )}
        </div>
      </header>

      {/* Workspace Filter & Action Toolbar (shown in Desktop OR Mobile Orders Tab) */}
      {canOrdersView && (
        <div
          className={`${
            mobileTab === 'orders' ? 'block' : 'hidden lg:block'
          } bg-white border-b border-slate-200 px-3 sm:px-5 py-2 no-print`}
        >
          <div className="max-w-[1600px] mx-auto flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
              <div className="relative flex-1 sm:flex-initial">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={filters.searchQuery}
                  onChange={(e) => setFilters({ ...filters, searchQuery: e.target.value })}
                  placeholder="بحث بالعميل أو رقم الطلب..."
                  className="h-9 w-full sm:w-56 pr-8 pl-2.5 text-xs bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600"
                />
              </div>

              <div ref={datePopupRef} className="relative">
                <button
                  type="button"
                  onClick={() => setShowDatePopup((v) => !v)}
                  className={`inline-flex items-center gap-1.5 h-9 px-3 text-xs font-semibold rounded-lg border transition-colors whitespace-nowrap cursor-pointer ${
                    filters.day || filters.month || filters.year
                      ? 'bg-teal-50 text-teal-900 border-teal-300'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-white'
                  }`}
                >
                  <Calendar className="w-3.5 h-3.5 text-teal-700 shrink-0" />
                  <span className="font-mono-tabular">
                    {filters.day
                      ? filters.day
                      : filters.month && filters.year
                      ? `${filters.year}-${String(filters.month).padStart(2, '0')}`
                      : filters.month
                      ? `شهر ${filters.month}`
                      : filters.year
                      ? `سنة ${filters.year}`
                      : 'التاريخ'}
                  </span>
                  <ChevronDown className="w-3.5 h-3.5 opacity-60" />
                </button>
                {showDatePopup && (
                  <div className="absolute right-0 mt-1.5 w-64 bg-white border border-slate-200 rounded-xl shadow-xl p-3 z-40 space-y-2.5">
                    <div className="grid grid-cols-3 gap-1 bg-slate-100 p-0.5 rounded-lg text-[11px] font-bold">
                      {(
                        [
                          { id: 'day', label: 'يوم' },
                          { id: 'month', label: 'شهر' },
                          { id: 'year', label: 'سنة' },
                        ] as const
                      ).map((m) => (
                        <button
                          key={m.id}
                          type="button"
                          onClick={() => setDatePickerMode(m.id)}
                          className={`py-1 rounded-md cursor-pointer transition-colors ${
                            datePickerMode === m.id
                              ? 'bg-white text-teal-800 shadow-xs'
                              : 'text-slate-600'
                          }`}
                        >
                          {m.label}
                        </button>
                      ))}
                    </div>

                    {datePickerMode === 'day' && (
                      <input
                        type="date"
                        value={filters.day || ''}
                        onChange={(e) => {
                          setFilters({
                            ...filters,
                            day: e.target.value,
                            month: '',
                            year: '',
                          });
                          setShowDatePopup(false);
                        }}
                        className="w-full h-9 px-2.5 text-xs font-mono-tabular bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
                      />
                    )}

                    {datePickerMode === 'month' && (
                      <div className="grid grid-cols-2 gap-2">
                        <select
                          value={filters.month}
                          onChange={(e) =>
                            setFilters({ ...filters, day: '', month: e.target.value })
                          }
                          className="h-9 px-2 text-xs bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
                        >
                          <option value="">كل الأشهر</option>
                          {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                            <option key={m} value={String(m)}>
                              شهر {m}
                            </option>
                          ))}
                        </select>
                        <input
                          type="text"
                          value={filters.year}
                          onChange={(e) =>
                            setFilters({ ...filters, day: '', year: e.target.value })
                          }
                          placeholder={String(new Date().getFullYear())}
                          className="h-9 px-2 text-xs font-mono-tabular bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
                        />
                      </div>
                    )}

                    {datePickerMode === 'year' && (
                      <input
                        type="number"
                        value={filters.year}
                        onChange={(e) =>
                          setFilters({ ...filters, day: '', month: '', year: e.target.value })
                        }
                        placeholder={String(new Date().getFullYear())}
                        className="w-full h-9 px-2.5 text-xs font-mono-tabular bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
                      />
                    )}

                    <div className="flex items-center justify-between pt-1 border-t border-slate-100">
                      <button
                        type="button"
                        onClick={() => {
                          setFilters({ ...filters, day: '', month: '', year: '' });
                          setShowDatePopup(false);
                        }}
                        className="text-[11px] font-bold text-rose-600 hover:underline cursor-pointer"
                      >
                        مسح التاريخ
                      </button>
                      <button
                        type="button"
                        onClick={() => setShowDatePopup(false)}
                        className="px-3 py-1 text-[11px] font-bold text-white bg-teal-700 rounded-lg cursor-pointer"
                      >
                        تم
                      </button>
                    </div>
                  </div>
                )}
              </div>

              <button
                type="button"
                onClick={handleResetFilters}
                className="inline-flex items-center gap-1 h-9 px-2.5 text-xs font-medium text-slate-600 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span className="hidden sm:inline">مسح</span>
              </button>

              {canOrdersEdit && (
                <button
                  type="button"
                  onClick={handleResetNew}
                  className="lg:hidden inline-flex items-center gap-1 h-9 px-3 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>طلب جديد</span>
                </button>
              )}
            </div>

            {/* Secondary Utilities (desktop + mobile print) */}
            <div className="hidden sm:flex flex-wrap items-center gap-2">

              {canPrintClient && (
                <button
                  type="button"
                  onClick={() => {
                    setPrintModalOrder(formOrder);
                    setPrintMode('customer');
                  }}
                  className="inline-flex items-center gap-1.5 h-9 px-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Printer className="w-3.5 h-3.5 text-sky-700" />
                  <span>طباعة / PDF للعميل</span>
                </button>
              )}

              {canPrintProd && (
                <button
                  type="button"
                  onClick={() => {
                    setPrintModalOrder(formOrder);
                    setPrintMode('production');
                  }}
                  className="inline-flex items-center gap-1.5 h-9 px-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Printer className="w-3.5 h-3.5 text-amber-700" />
                  <span>طباعة / PDF للإنتاج</span>
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Main Split Workspace (Desktop split; Mobile tabbed with bottom pb-20 clearance) */}
      <main className="flex-1 p-3 sm:p-5 pb-24 lg:pb-5 max-w-[1600px] w-full mx-auto no-print">
        {canOrdersView ? (
          <>
            <div
              className={`${
                mobileTab === 'more' ? 'hidden lg:grid' : 'grid'
              } grid-cols-1 lg:grid-cols-12 gap-5 items-start`}
            >
              {/* Orders Table */}
              <div
                className={`${
                  mobileTab === 'orders' || !canOrdersEdit ? 'block' : 'hidden lg:block'
                } lg:col-span-5 lg:order-2 space-y-2.5`}
              >
                {selectedOrderId && canOrdersEdit && (
                  <div className="lg:hidden flex items-center justify-between gap-2 px-3 py-2 rounded-xl bg-teal-50 border border-teal-200 text-xs">
                    <span className="font-bold text-teal-900 truncate">
                      المحدد: #{formOrder.orderNumber} · {formOrder.customerName || 'طلب'}
                    </span>
                    <button
                      type="button"
                      onClick={() => setMobileTab('form')}
                      className="h-9 px-3 rounded-lg bg-teal-700 text-white font-bold shrink-0 cursor-pointer"
                    >
                      تعديل في النموذج
                    </button>
                  </div>
                )}
                <OrdersTable
                  orders={filteredOrders}
                  allOrders={ordersMatchingSearchAndDate}
                  selectedOrderId={selectedOrderId}
                  filters={filters}
                  onSelectOrder={handleSelectOrder}
                  onOpenDetails={(order) => setDetailsModalOrder(order)}
                  onOpenDelivery={(order) => setDeliveryModalOrder(order)}
                  onOpenPayments={(order) => setPaymentModalOrder(order)}
                  onOpenProduction={(order) => setProductionModalOrder(order)}
                  onOpenSiraj={(order) => setSirajModalOrder(order)}
                  onPrintCustomer={(order) => {
                    if (!canPrintClient || !canFinance) return;
                    setPrintModalOrder(order);
                    setPrintMode('customer');
                  }}
                  onPrintProduction={(order) => {
                    if (!canPrintProd) return;
                    setPrintModalOrder(order);
                    setPrintMode('production');
                  }}
                  onPrintLabels={(order) => {
                    if (!canProduction) return;
                    setLabelModalOrder(order);
                  }}
                  onStatusFilterChange={(statusFilter) => setFilters({ ...filters, statusFilter })}
                  onSortChange={(sortBy) => setFilters({ ...filters, sortBy })}
                  onResetFilters={handleResetFilters}
                  onNewOrder={handleResetNew}
                  overdueCount={overdueCount}
                  upcomingCount={upcomingCount}
                  sirajPendingCount={sirajPendingCount}
                  finishedProdCount={finishedProdCount}
                  onOpenAlerts={() => canAlerts && setShowAlertsModal(true)}
                  canDelivery={canDelivery}
                  canPayments={canPayments}
                  canFinance={canFinance}
                  canProduction={canProduction}
                  canSiraj={canSiraj}
                  canNewOrder={canOrdersEdit}
                  canAlerts={canAlerts}
                  canPrintClient={canPrintClient}
                  canPrintProd={canPrintProd}
                />
              </div>

              {/* Order Input & Calculation Form (Hidden on mobile unless user has orders_edit) */}
              <div
                className={`${
                  mobileTab === 'form' && canOrdersEdit ? 'block' : 'hidden lg:block'
                } lg:col-span-7 lg:order-1 space-y-2.5`}
              >
                <div className="lg:hidden flex items-center justify-between gap-2 px-3 py-2 bg-white border border-slate-200 rounded-xl">
                  <button
                    type="button"
                    onClick={() => setMobileTab('orders')}
                    className="min-h-10 px-3 inline-flex items-center gap-1.5 text-xs font-bold text-slate-700 bg-slate-100 rounded-lg cursor-pointer"
                  >
                    <ArrowRight className="w-3.5 h-3.5" />
                    <span>العودة لقائمة الطلبات</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleResetNew}
                    className="min-h-10 px-3 inline-flex items-center gap-1 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>طلب جديد فارغ</span>
                  </button>
                </div>
                <OrderForm
                  order={formOrder}
                  isEditing={selectedOrderId !== null}
                  lists={lists}
                  warehouseItems={warehouseItems}
                  bomRules={bomRules}
                  lockTypeItems={lockTypeItems}
                  canEdit={canOrdersEdit}
                  canDelete={canOrdersDelete}
                  canFinance={canFinance}
                  canPayments={canPayments}
                  canSiraj={canSiraj}
                  onChange={setFormOrder}
                  onSaveNew={handleSaveNew}
                  onUpdate={handleUpdate}
                  onDelete={handleDelete}
                  onResetNew={handleResetNew}
                  onOpenPayments={() => setPaymentModalOrder(formOrder)}
                  onOpenSiraj={() => setSirajModalOrder(formOrder)}
                  validationError={validationError}
                />
              </div>
            </div>

            {/* Mobile "More / Sections" Panel (< lg) */}
            {mobileTab === 'more' && (
              <div className="lg:hidden space-y-3">
                {currentUser && (
                  <div className="bg-white border border-slate-200 rounded-xl p-3.5 flex items-center justify-between gap-2">
                    <button
                      type="button"
                      onClick={() => setShowProfileModal(true)}
                      className="flex items-center gap-3 text-right min-w-0 cursor-pointer"
                    >
                      <div className="w-11 h-11 rounded-full overflow-hidden bg-teal-700 text-white flex items-center justify-center text-base font-bold border-2 border-teal-100 shrink-0">
                        {localAvatar ? (
                          <img
                            src={localAvatar}
                            alt={currentUser.fullName}
                            className="w-full h-full object-cover"
                          />
                        ) : (
                          (currentUser.fullName || currentUser.username || 'م').trim().slice(0, 1).toUpperCase()
                        )}
                      </div>
                      <div className="min-w-0">
                        <div className="text-sm font-bold text-slate-900 truncate">
                          {currentUser.fullName}
                        </div>
                        <div className="text-xs text-teal-800 font-semibold truncate">
                          {ROLE_LABELS[currentUser.role]} · @{currentUser.username}
                        </div>
                        <div className="text-[10.5px] text-slate-400">اضغط لتعديل الاسم أو الصورة</div>
                      </div>
                    </button>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <PWAInstallButton compact />
                      <button
                        type="button"
                        onClick={() => void handleLogout()}
                        title="تسجيل الخروج"
                        className="p-2 text-rose-700 bg-rose-50 border border-rose-200 rounded-lg cursor-pointer"
                      >
                        <LogOut className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                )}

                <div className="grid grid-cols-2 gap-2.5">
                  {canWarehouse && (
                    <button
                      type="button"
                      onClick={() => setShowWarehouseModal(true)}
                      className={`h-14 px-3 rounded-xl border text-right flex flex-col justify-center cursor-pointer ${
                        criticalWarehouseItems.length > 0
                          ? 'bg-rose-50 border-rose-200 text-rose-800'
                          : 'bg-white border-slate-200 text-slate-900'
                      }`}
                    >
                      <span className="text-xs font-bold">المخزن</span>
                      <span className="text-[11px] text-slate-500">
                        {criticalWarehouseItems.length > 0
                          ? `${criticalWarehouseItems.length} أصناف حرجة`
                          : 'الوارد والصرف والجرد'}
                      </span>
                    </button>
                  )}
                  {canStats && (
                    <button
                      type="button"
                      onClick={() => setShowStatsModal(true)}
                      className="h-14 px-3 rounded-xl bg-white border border-slate-200 text-right flex flex-col justify-center cursor-pointer"
                    >
                      <span className="text-xs font-bold text-slate-900">التقارير</span>
                      <span className="text-[11px] text-slate-500">كشوفات الإنتاج والأمتار</span>
                    </button>
                  )}
                  {canAlerts && (
                    <button
                      type="button"
                      onClick={() => setShowAlertsModal(true)}
                      className="h-14 px-3 rounded-xl bg-white border border-slate-200 text-right flex flex-col justify-center cursor-pointer"
                    >
                      <span className="text-xs font-bold text-slate-900">التنبيهات</span>
                      <span className="text-[11px] text-slate-500">
                        {overdueCount + upcomingCount + sirajPendingCount} تنبيه
                      </span>
                    </button>
                  )}
                  {canProdStock && (
                    <button
                      type="button"
                      onClick={() => setShowProdStockModal(true)}
                      className="h-14 px-3 rounded-xl bg-white border border-slate-200 text-right flex flex-col justify-center cursor-pointer"
                    >
                      <span className="text-xs font-bold text-slate-900">الإنتاج المخزني</span>
                      <span className="text-[11px] text-slate-500">
                        الفائض ({productionStock.reduce((s, x) => s + (x.qty || 0), 0)})
                      </span>
                    </button>
                  )}
                  {canUsersAdmin && (
                    <button
                      type="button"
                      onClick={() => setShowUsersModal(true)}
                      className="h-14 px-3 rounded-xl bg-slate-900 text-white text-right flex flex-col justify-center cursor-pointer"
                    >
                      <span className="text-xs font-bold">حسابات المستخدمين</span>
                      <span className="text-[11px] text-slate-300">الإنشاء والصلاحيات</span>
                    </button>
                  )}
                  {canPrintClient && canFinance && (
                    <button
                      type="button"
                      onClick={() => {
                        setPrintModalOrder(formOrder);
                        setPrintMode('customer');
                      }}
                      className="h-14 px-3 rounded-xl bg-white border border-slate-200 text-right flex flex-col justify-center cursor-pointer"
                    >
                      <span className="text-xs font-bold text-sky-800">طباعة / PDF للعميل</span>
                      <span className="text-[11px] text-slate-500">كشف الطلب المحدد</span>
                    </button>
                  )}
                  {canPrintProd && (
                    <button
                      type="button"
                      onClick={() => {
                        setPrintModalOrder(formOrder);
                        setPrintMode('production');
                      }}
                      className="h-14 px-3 rounded-xl bg-white border border-slate-200 text-right flex flex-col justify-center cursor-pointer"
                    >
                      <span className="text-xs font-bold text-amber-800">طباعة / PDF للإنتاج</span>
                      <span className="text-[11px] text-slate-500">ورقة تصنيع للورشة</span>
                    </button>
                  )}
                  {canExportExcel && (
                    <button
                      type="button"
                      onClick={handleExportExcel}
                      className="h-14 px-3 rounded-xl bg-teal-700 text-white text-right flex flex-col justify-center cursor-pointer"
                    >
                      <span className="text-xs font-bold">تصدير Excel</span>
                      <span className="text-[11px] text-teal-100">{filteredOrders.length} طلب</span>
                    </button>
                  )}
                </div>
              </div>
            )}
          </>
        ) : (
          <div className="bg-white border border-slate-200 rounded-2xl p-5 sm:p-6 text-center max-w-lg mx-auto mt-3 space-y-4">
            {currentUser && (
              <div className="pb-3 border-b border-slate-100 flex items-center justify-between gap-2 text-right">
                <button
                  type="button"
                  onClick={() => setShowProfileModal(true)}
                  className="flex items-center gap-3 text-right min-w-0 cursor-pointer"
                >
                  <div className="w-10 h-10 rounded-full overflow-hidden bg-teal-700 text-white flex items-center justify-center text-sm font-bold border-2 border-teal-100 shrink-0">
                    {localAvatar ? (
                      <img
                        src={localAvatar}
                        alt={currentUser.fullName}
                        className="w-full h-full object-cover"
                      />
                    ) : (
                      (currentUser.fullName || currentUser.username || 'م').trim().slice(0, 1).toUpperCase()
                    )}
                  </div>
                  <div className="min-w-0">
                    <div className="text-sm font-bold text-slate-900 truncate">
                      {currentUser.fullName}
                    </div>
                    <div className="text-xs text-teal-800 font-semibold truncate">
                      {ROLE_LABELS[currentUser.role]} · @{currentUser.username}
                    </div>
                  </div>
                </button>
                <PWAInstallButton compact />
              </div>
            )}
            <div>
              <h2 className="text-base font-bold text-slate-900 mb-1">لوحة العمل المخصصة لصلاحياتك</h2>
              <p className="text-xs text-slate-500">
                حسابك مخصّص للأقسام الفعّالة أدناه.
              </p>
            </div>
            <div className="grid grid-cols-2 gap-2.5">
              {canWarehouse && (
                <button
                  type="button"
                  onClick={() => setShowWarehouseModal(true)}
                  className="min-h-14 px-4 py-3 text-xs font-bold text-white bg-teal-700 rounded-xl cursor-pointer flex flex-col items-center justify-center gap-0.5"
                >
                  <span>المخزن والمواد الأولية</span>
                  {criticalWarehouseItems.length > 0 && (
                    <span className="text-[10px] text-amber-200">
                      {criticalWarehouseItems.length} أصناف حرجة
                    </span>
                  )}
                </button>
              )}
              {canProdStock && (
                <button
                  type="button"
                  onClick={() => setShowProdStockModal(true)}
                  className="min-h-14 px-4 py-3 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 rounded-xl cursor-pointer"
                >
                  الإنتاج المخزني ({productionStock.reduce((s, x) => s + (x.qty || 0), 0)})
                </button>
              )}
              {canStats && (
                <button
                  type="button"
                  onClick={() => setShowStatsModal(true)}
                  className="min-h-14 px-4 py-3 text-xs font-bold text-slate-800 bg-slate-100 rounded-xl cursor-pointer"
                >
                  التقارير
                </button>
              )}
              {canAlerts && (
                <button
                  type="button"
                  onClick={() => setShowAlertsModal(true)}
                  className="min-h-14 px-4 py-3 text-xs font-bold text-slate-800 bg-slate-100 rounded-xl cursor-pointer"
                >
                  التنبيهات ({overdueCount + upcomingCount + sirajPendingCount})
                </button>
              )}
            </div>
          </div>
        )}
      </main>

      {/* Dynamic RBAC Mobile Thumb-Friendly Bottom Nav Bar (< lg) */}
      <nav
        aria-label="التنقل السريع للموبايل"
        className="lg:hidden fixed bottom-0 inset-x-0 z-30 h-14 bg-white border-t border-slate-200 flex items-stretch no-print pb-safe"
      >
        {canOrdersView && (
          <button
            type="button"
            onClick={() => setMobileTab('orders')}
            className={`flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] font-bold cursor-pointer ${
              mobileTab === 'orders' ? 'text-teal-700 bg-teal-50/60' : 'text-slate-500'
            }`}
          >
            <ClipboardList className="w-4 h-4" />
            <span>الطلبات ({filteredOrders.length})</span>
          </button>
        )}
        {canOrdersView && canOrdersEdit && (
          <button
            type="button"
            onClick={() => setMobileTab('form')}
            className={`flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] font-bold cursor-pointer ${
              mobileTab === 'form' ? 'text-teal-700 bg-teal-50/60' : 'text-slate-500'
            }`}
          >
            <FileEdit className="w-4 h-4" />
            <span>{selectedOrderId ? 'تعديل الطلب' : 'طلب جديد'}</span>
          </button>
        )}
        {canWarehouse && (
          <button
            type="button"
            onClick={() => setShowWarehouseModal(true)}
            className="flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] font-bold text-slate-600 active:bg-teal-50 cursor-pointer"
          >
            <Warehouse className="w-4 h-4 text-teal-700" />
            <span>المخزن</span>
          </button>
        )}
        {canStats && (
          <button
            type="button"
            onClick={() => setShowStatsModal(true)}
            className="flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] font-bold text-slate-600 active:bg-teal-50 cursor-pointer"
          >
            <BarChart3 className="w-4 h-4 text-slate-700" />
            <span>التقارير</span>
          </button>
        )}
        {canOrdersView && (
          <button
            type="button"
            onClick={() => setMobileTab('more')}
            className={`flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] font-bold cursor-pointer ${
              mobileTab === 'more' ? 'text-teal-700 bg-teal-50/60' : 'text-slate-500'
            }`}
          >
            <LayoutGrid className="w-4 h-4" />
            <span>الأقسام</span>
          </button>
        )}
      </nav>

      {/* Modals */}
      {showStatsModal && canStats && (
        <StatisticsModal
          orders={orders}
          productionStock={productionStock}
          canFinance={canFinance}
          onClose={() => setShowStatsModal(false)}
        />
      )}
      {showListsModal && canLists && (
        <DropdownListsModal
          lists={lists}
          onUpdateLists={(updated) => {
            if (!isOnline) {
              setLists(updated);
              void queueOffline('updateLists', 'تحديث القوائم', updated, orders, updated);
              return;
            }
            void api
              .updateLists(updated)
              .then((res) => {
                setLists(res.lists);
                void persistCurrentSnapshotToOffline(orders, res.lists);
                showToast('تم حفظ التغييرات على القوائم');
              })
              .catch((err) => {
                if (isLikelyNetworkError(err)) {
                  setLists(updated);
                  void queueOffline('updateLists', 'تحديث القوائم', updated, orders, updated);
                  return;
                }
                handleApiError(err);
              });
          }}
          onClose={() => setShowListsModal(false)}
        />
      )}
      {showAlertsModal && canAlerts && (
        <AlertsModal
          orders={orders}
          warehouseItems={warehouseItems}
          canSiraj={canSiraj}
          canWarehouse={canWarehouse}
          canFinance={canFinance}
          onSelectOrder={handleSelectOrder}
          onOpenSiraj={(order) => setSirajModalOrder(order)}
          onOpenWarehouse={() => setShowWarehouseModal(true)}
          onClose={() => setShowAlertsModal(false)}
        />
      )}
      {showWarehouseModal && canWarehouse && (
        <WarehouseModal
          items={warehouseItems}
          movements={warehouseMovements}
          bomRules={bomRules}
          lockTypeItems={lockTypeItems}
          onSaveLockType={handleSaveLockType}
          onDeleteLockType={handleDeleteLockType}
          onAddIncoming={handleAddWarehouseIncoming}
          onAddConsumed={handleAddWarehouseConsumed}
          onDeleteItem={handleDeleteWarehouseItem}
          onRenameItem={handleRenameWarehouseItem}
          onAdjustStock={handleAdjustWarehouseStock}
          onSaveBomRule={handleSaveBomRule}
          onDeleteBomRule={handleDeleteBomRule}
          onResetDefaults={handleResetWarehouseDefaults}
          onClose={() => setShowWarehouseModal(false)}
        />
      )}
      {showProdStockModal && canProdStock && (
        <ProductionStockModal
          items={productionStock}
          movements={productionStockMovements}
          onAddStock={async (payload) => {
            const res = await api.addProductionStock(payload);
            setProductionStock(res.productionStock);
            setProductionStockMovements(res.productionStockMovements);
            showToast('تم إدخال المخزون بنجاح');
          }}
          onUseStock={async (stockId, qty, targetOrderNo, notes) => {
            const res = await api.useProductionStock(stockId, { qty, targetOrderNo, notes });
            setProductionStock(res.productionStock);
            setProductionStockMovements(res.productionStockMovements);
            showToast(`تم صرف ${qty} قطعة من الفائض للطلب #${targetOrderNo}`);
          }}
          onAdjustStock={async (stockId, qty, reason) => {
            const res = await api.adjustProductionStock(stockId, { qty, reason });
            setProductionStock(res.productionStock);
            setProductionStockMovements(res.productionStockMovements);
            showToast('تم تعديل جرد الإنتاج المخزني');
          }}
          onDeleteStock={async (stockId, reason) => {
            const res = await api.deleteProductionStock(stockId, reason);
            setProductionStock(res.productionStock);
            setProductionStockMovements(res.productionStockMovements);
            showToast('تم مسح الصنف من الإنتاج المخزني');
          }}
          onClose={() => setShowProdStockModal(false)}
        />
      )}
      {showProfileModal && currentUser && (
        <UserProfileModal
          user={currentUser}
          onUpdated={(updatedUser, token) => {
            if (token) saveStoredAuthSession(token, updatedUser);
            setCurrentUser(updatedUser);
            showToast('تم تحديث بيانات الحساب بنجاح');
          }}
          onAvatarChanged={(dataUrl) => setLocalAvatar(dataUrl)}
          onClose={() => setShowProfileModal(false)}
        />
      )}
      {showUsersModal && canUsersAdmin && currentUser && (
        <UsersAdminModal
          currentUserId={currentUser.id}
          onClose={() => setShowUsersModal(false)}
          onNotify={showToast}
          onSessionRefreshed={(token, updatedUser) => {
            saveStoredAuthSession(token, updatedUser);
            setCurrentUser(updatedUser);
          }}
        />
      )}
      {detailsModalOrder && (
        <OrderDetailsModal
          order={detailsModalOrder}
          canFinance={canFinance}
          canDelivery={canDelivery}
          canPayments={canPayments}
          canProduction={canProduction}
          canSiraj={canSiraj}
          canPrintClient={canPrintClient}
          canPrintProd={canPrintProd}
          onOpenDelivery={() => setDeliveryModalOrder(detailsModalOrder)}
          onOpenPayments={() => setPaymentModalOrder(detailsModalOrder)}
          onOpenProduction={() => setProductionModalOrder(detailsModalOrder)}
          onOpenSiraj={() => setSirajModalOrder(detailsModalOrder)}
          onPrintCustomer={() => {
            setPrintModalOrder(detailsModalOrder);
            setPrintMode('customer');
          }}
          onPrintProduction={() => {
            setPrintModalOrder(detailsModalOrder);
            setPrintMode('production');
          }}
          onClose={() => setDetailsModalOrder(null)}
        />
      )}
      {productionModalOrder && canProduction && (
        <ProductionModal
          order={productionModalOrder}
          onSaveProduction={handleSaveProduction}
          onClose={() => setProductionModalOrder(null)}
        />
      )}
      {deliveryModalOrder && canDelivery && (
        <DeliveryModal
          order={deliveryModalOrder}
          onSaveDelivery={handleSaveDelivery}
          onClose={() => setDeliveryModalOrder(null)}
        />
      )}
      {paymentModalOrder && canPayments && (
        <PaymentModal
          order={paymentModalOrder}
          onSavePayments={handleSavePayments}
          onClose={() => setPaymentModalOrder(null)}
        />
      )}
      {sirajModalOrder && canSiraj && (
        <SirajSaleModal
          order={sirajModalOrder}
          onSaveSiraj={handleSaveSirajSale}
          onClose={() => setSirajModalOrder(null)}
        />
      )}
      {printMode && (
        <PrintPreviewModal
          mode={printMode}
          order={printModalOrder || formOrder}
          canPrintClient={canPrintClient}
          canPrintProd={canPrintProd}
          canFinance={canFinance}
          onChangeMode={(m) => {
            if (m === 'customer' && (!canPrintClient || !canFinance)) return;
            if (m === 'production' && !canPrintProd) return;
            setPrintMode(m);
          }}
          onClose={() => {
            setPrintMode(null);
            setPrintModalOrder(null);
          }}
        />
      )}
      {labelModalOrder && canProduction && (
        <LabelPrintModal
          order={labelModalOrder}
          onClose={() => setLabelModalOrder(null)}
        />
      )}

      {/* Subtle Toast Notification */}
      {toastMessage && (
        <div
          role="status"
          className="fixed bottom-5 left-5 z-50 flex items-center gap-2 px-4 py-2.5 bg-slate-900 text-white text-xs font-medium rounded-lg shadow-lg no-print"
        >
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{toastMessage}</span>
          <button
            type="button"
            onClick={() => setToastMessage(null)}
            className="text-slate-400 hover:text-white mr-1 cursor-pointer"
            aria-label="إغلاق الإشعار"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}
    </div>
  );
}
