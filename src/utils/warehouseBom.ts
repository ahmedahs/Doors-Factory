import {
  BomDoorType,
  BomRule,
  BomSizeBracket,
  DoorOrder,
  WarehouseCategory,
  WarehouseItem,
  WarehouseItemKind,
  WarehouseMovement,
} from '../types';

export const AUTO_INVOICE_PREFIX = '[تلقائي - فاتورة]';

export interface DefaultWarehouseSpec {
  name: string;
  unit: string;
  minAlert: number;
  category: WarehouseCategory;
  itemKind: WarehouseItemKind;
  defaultVeneer?: string;
  defaultEdgeBand?: string;
}

export const DEFAULT_WAREHOUSE_SPECS: DefaultWarehouseSpec[] = [
  { name: 'خشب جام', unit: 'm3', minAlert: 0.2, category: 'shared', itemKind: 'shared' },
  { name: 'لوح MDF 280*210', unit: 'قطعة', minAlert: 10, category: 'cnc', itemKind: 'mdf' },
  {
    name: 'قشرة - جوزي غامق',
    unit: 'm2',
    minAlert: 30,
    category: 'cnc',
    itemKind: 'veneer',
    defaultEdgeBand: 'جوزي غامق',
  },
  {
    name: 'قشرة - سنديان طبيعي',
    unit: 'm2',
    minAlert: 30,
    category: 'cnc',
    itemKind: 'veneer',
    defaultEdgeBand: 'سنديان طبيعي',
  },
  {
    name: 'قشرة - أبيض لؤلؤي',
    unit: 'm2',
    minAlert: 30,
    category: 'cnc',
    itemKind: 'veneer',
    defaultEdgeBand: 'أبيض لؤلؤي',
  },
  { name: 'شريط - جوزي غامق', unit: 'm', minAlert: 70, category: 'shared', itemKind: 'edge_band' },
  { name: 'شريط - سنديان طبيعي', unit: 'm', minAlert: 70, category: 'shared', itemKind: 'edge_band' },
  { name: 'شريط - أبيض لؤلؤي', unit: 'm', minAlert: 70, category: 'shared', itemKind: 'edge_band' },
  {
    name: 'وجه 91×235 - XING-01',
    unit: 'قطعة',
    minAlert: 20,
    category: 'imported',
    itemKind: 'face_large',
    defaultVeneer: 'جوزي غامق',
    defaultEdgeBand: 'جوزي غامق',
  },
  {
    name: 'وجه 91×235 - AGI-001',
    unit: 'قطعة',
    minAlert: 20,
    category: 'imported',
    itemKind: 'face_large',
    defaultVeneer: 'سنديان طبيعي',
    defaultEdgeBand: 'سنديان طبيعي',
  },
  {
    name: 'وجه 91×215 - XING-01',
    unit: 'قطعة',
    minAlert: 20,
    category: 'imported',
    itemKind: 'face_small',
    defaultVeneer: 'جوزي غامق',
    defaultEdgeBand: 'جوزي غامق',
  },
  {
    name: 'وجه 91×215 - AGI-001',
    unit: 'قطعة',
    minAlert: 20,
    category: 'imported',
    itemKind: 'face_small',
    defaultVeneer: 'سنديان طبيعي',
    defaultEdgeBand: 'سنديان طبيعي',
  },
];

export function buildDefaultWarehouseItems(): WarehouseItem[] {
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

export const DEFAULT_BOM_RULES: BomRule[] = [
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

export function normalizeDigits(raw: string): string {
  return String(raw || '')
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)));
}

/**
 * Gatekeeper rule:
 * Only when model contains "CNC-" followed by a digit or letter (e.g. CNC-01, CNC-A)
 * does it go to Automatic Routing (CNC); otherwise it goes to Ready-Made Faces.
 */
export function isCncModel(model: string): boolean {
  const s = normalizeDigits(String(model || '').trim());
  return /cnc-[0-9\p{L}]/iu.test(s);
}

export function parseDoorHeight(measure: string): number {
  const normalized = normalizeDigits(String(measure || ''));
  const matches = normalized.match(/\d+(?:\.\d+)?/g);
  if (!matches || matches.length === 0) return 210;
  const nums = matches.map((n) => Number(n)).filter((n) => Number.isFinite(n));
  return nums.length > 0 ? Math.max(...nums) : 210;
}

export function parseLengthCm(raw: string): number {
  const normalized = normalizeDigits(String(raw || ''));
  const m = normalized.match(/\d+(?:\.\d+)?/);
  if (!m) return 0;
  const val = Number(m[0]);
  return Number.isFinite(val) && val > 0 ? val : 0;
}

export function doorSizeBracket(measure: string): BomSizeBracket {
  return parseDoorHeight(measure) <= 215 ? 'small' : 'large';
}

export function roundQty(n: number): number {
  return Math.round(n * 10000) / 10000;
}

export function extractVeneerColorName(itemName: string): string {
  const s = String(itemName || '').trim();
  const stripped = s.replace(/^قشرة(?:\s*خارجية)?(?:\s*[-–:]\s*|\s+)/i, '').trim();
  return stripped || s;
}

export function formatVeneerItemName(colorName: string): string {
  const c = String(colorName || '').trim();
  if (!c) return 'قشرة';
  if (/^قشرة(?:\s|$|-)/i.test(c)) return c;
  return `قشرة - ${c}`;
}

export function extractEdgeBandName(itemName: string): string {
  const s = String(itemName || '').trim();
  const stripped = s.replace(/^شريط(?:\s*الحافة)?(?:\s*[-–:]\s*|\s+)/i, '').trim();
  return stripped || s;
}

export function formatEdgeBandItemName(edgeName: string): string {
  const e = String(edgeName || '').trim();
  if (!e) return 'شريط الحافة';
  if (/^شريط(?:\s|$|-)/i.test(e)) return e;
  return `شريط - ${e}`;
}

export function extractFaceModelName(itemName: string): string {
  const s = String(itemName || '').trim();
  const stripped = s
    .replace(/^وجه(?:\s+باب)?(?:\s+جاهز)?(?:\s*91\s*[×*xX]\s*(?:215|235))?(?:\s*[-–:]\s*|\s+)/i, '')
    .trim();
  return stripped || s;
}

export function formatFaceItemName(modelName: string, bracket: BomSizeBracket): string {
  const m = extractFaceModelName(modelName);
  const dim = bracket === 'large' ? '91×235' : '91×215';
  if (!m) return `وجه باب جاهز ${bracket === 'large' ? '91*235' : '91*215'}`;
  return `وجه ${dim} - ${m}`;
}

export function resolveItemKind(
  item: Pick<WarehouseItem, 'name' | 'category' | 'itemKind'>
): WarehouseItemKind {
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

export function resolveItemCategory(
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

export function getCategoryLabel(category: WarehouseCategory): string {
  if (category === 'cnc') return 'CNC';
  if (category === 'imported') return 'وجه جاهز';
  return 'مادة مشتركة';
}

export function getItemKindLabel(kind: WarehouseItemKind): string {
  switch (kind) {
    case 'mdf':
      return 'لوح MDF قياس واحد (280×210)';
    case 'veneer':
      return 'قشرة خارجية (CNC + جرجوب + كفرات)';
    case 'edge_band':
      return 'شريط الحافة (حسب اللون/الموديل)';
    case 'face_large':
      return 'وجه جاهز عالية (91×235)';
    case 'face_small':
      return 'وجه جاهز ناصية (91×215)';
    default:
      return 'مادة هيكل مشتركة';
  }
}

export interface WarehouseItemStatus {
  remaining: number;
  hasActivity: boolean;
  isCritical: boolean;
  isNegativeOrEmpty: boolean;
  label: string;
  tone: 'danger' | 'warning' | 'muted' | 'ok';
}

export function getWarehouseItemStatus(item: WarehouseItem): WarehouseItemStatus {
  const inc = Number(item.incomingQty) || 0;
  const cons = Number(item.consumedQty) || 0;
  const minAlert = Number(item.minAlert) || 0;
  const remaining = roundQty(inc - cons);
  const hasActivity = inc > 0 || cons > 0;
  const isNeg = remaining < 0;
  const isEmpty = hasActivity && remaining <= 0;
  const isLow = hasActivity && minAlert > 0 && remaining <= minAlert;
  const isCritical = isNeg || isEmpty || isLow;

  if (isNeg || isEmpty) {
    return {
      remaining,
      hasActivity,
      isCritical: true,
      isNegativeOrEmpty: true,
      label: 'نفذ المخزون!',
      tone: 'danger',
    };
  }
  if (isLow) {
    return {
      remaining,
      hasActivity,
      isCritical: true,
      isNegativeOrEmpty: false,
      label: 'حد حرج ⚠️',
      tone: 'warning',
    };
  }
  if (!hasActivity) {
    return {
      remaining,
      hasActivity,
      isCritical: false,
      isNegativeOrEmpty: false,
      label: 'بانتظار الإدخال',
      tone: 'muted',
    };
  }
  return {
    remaining,
    hasActivity,
    isCritical: false,
    isNegativeOrEmpty: false,
    label: 'متوفر ✅',
    tone: 'ok',
  };
}

export function computeCriticalWarehouseItems(items: WarehouseItem[]): WarehouseItem[] {
  return items.filter((item) => getWarehouseItemStatus(item).isCritical);
}

/**
 * Lookup tables from factory spec (when ordered WITH doors):
 * Jarjooba input cm: <=210 -> 2m2 (5.5m), 211-240 -> 2m2 (6m), 241-270 -> 2.5m2 (6.5m), >270 -> 3m2 (8m)
 */
export function lookupJarjoobaWithDoorsVeneer(lengthCm: number): {
  totalLengthM: number;
  veneerM2PerDoor: number;
} {
  if (lengthCm <= 210) return { totalLengthM: 5.5, veneerM2PerDoor: 2 };
  if (lengthCm <= 240) return { totalLengthM: 6, veneerM2PerDoor: 2 };
  if (lengthCm <= 270) return { totalLengthM: 6.5, veneerM2PerDoor: 2.5 };
  return { totalLengthM: 8, veneerM2PerDoor: 3 };
}

/**
 * Covers input cm (when ordered WITH doors):
 * <=230 -> 3m2 (11.5m), 231-250 -> 3.25m2 (12.5m), 251-300 -> 3.8m2 (14.5m), >300 -> 4m2 (15.5m)
 */
export function lookupCoversWithDoorsVeneer(lengthCm: number): {
  totalLengthM: number;
  veneerM2PerDoor: number;
} {
  if (lengthCm <= 230) return { totalLengthM: 11.5, veneerM2PerDoor: 3 };
  if (lengthCm <= 250) return { totalLengthM: 12.5, veneerM2PerDoor: 3.25 };
  if (lengthCm <= 300) return { totalLengthM: 14.5, veneerM2PerDoor: 3.8 };
  return { totalLengthM: 15.5, veneerM2PerDoor: 4 };
}

export function findVeneerItemByColor(
  items: WarehouseItem[],
  color: string
): WarehouseItem | undefined {
  const cleanColor = extractVeneerColorName(color).toLowerCase();
  if (!cleanColor) return undefined;
  return items.find((it) => {
    if (resolveItemKind(it) !== 'veneer') return false;
    return (
      it.name.trim().toLowerCase() === color.trim().toLowerCase() ||
      extractVeneerColorName(it.name).toLowerCase() === cleanColor
    );
  });
}

export function findEdgeBandItemByName(
  items: WarehouseItem[],
  edgeName: string
): WarehouseItem | undefined {
  const cleanEdge = extractEdgeBandName(edgeName).toLowerCase();
  if (!cleanEdge) return undefined;
  return items.find((it) => {
    if (resolveItemKind(it) !== 'edge_band') return false;
    return (
      it.name.trim().toLowerCase() === edgeName.trim().toLowerCase() ||
      extractEdgeBandName(it.name).toLowerCase() === cleanEdge
    );
  });
}

export function findReadyFaceItem(
  items: WarehouseItem[],
  model: string,
  bracket: BomSizeBracket
): WarehouseItem | undefined {
  const targetKind: WarehouseItemKind = bracket === 'large' ? 'face_large' : 'face_small';
  const cleanModel = extractFaceModelName(model).toLowerCase();
  if (cleanModel) {
    const exact = items.find((it) => {
      if (resolveItemKind(it) !== targetKind) return false;
      return (
        it.name.trim().toLowerCase() === model.trim().toLowerCase() ||
        extractFaceModelName(it.name).toLowerCase() === cleanModel
      );
    });
    if (exact) return exact;
  }
  return undefined;
}

export function findMdfItem(items: WarehouseItem[]): WarehouseItem | undefined {
  return (
    items.find((it) => it.name === 'لوح MDF 280*210') ||
    items.find((it) => resolveItemKind(it) === 'mdf')
  );
}

export function resolveAutoDoorImage(
  items: WarehouseItem[],
  model: string,
  size: string,
  color: string
): { imageData: string; sourceName: string } | null {
  const cnc = isCncModel(model);
  const bracket = doorSizeBracket(size);

  if (!cnc && model.trim()) {
    const face = findReadyFaceItem(items, model, bracket);
    if (face?.imageData) {
      return { imageData: face.imageData, sourceName: face.name };
    }
    if (face?.defaultVeneer) {
      const venFromFace = findVeneerItemByColor(items, face.defaultVeneer);
      if (venFromFace?.imageData) {
        return { imageData: venFromFace.imageData, sourceName: venFromFace.name };
      }
    }
  }

  if (color.trim()) {
    const ven = findVeneerItemByColor(items, color);
    if (ven?.imageData) {
      return { imageData: ven.imageData, sourceName: ven.name };
    }
    const edge = findEdgeBandItemByName(items, color);
    if (edge?.imageData) {
      return { imageData: edge.imageData, sourceName: edge.name };
    }
  }

  return null;
}

export interface PlannedDeductionLine {
  itemName: string;
  unit: string;
  qty: number;
  category: WarehouseCategory;
  itemKind: WarehouseItemKind;
  detail: string;
}

export interface OrderMaterialPlan {
  hasDoors: boolean;
  doorType: BomDoorType;
  sizeBracket: BomSizeBracket;
  effectiveJarjoobaCount: number;
  effectiveCoversCount: number;
  jarjoobaVeneerM2: number;
  coversVeneerM2: number;
  doorVeneerM2: number;
  totalVeneerM2: number;
  veneerItemName: string;
  edgeBandItemName: string;
  faceItemName: string;
  lines: PlannedDeductionLine[];
}

export function computeOrderMaterialPlan(
  order: DoorOrder,
  items: WarehouseItem[],
  bomRules: BomRule[]
): OrderMaterialPlan {
  const doorsCount = Math.max(0, Number(order.doorsCount) || 0);
  const hasDoors = doorsCount > 0;
  const dtype: BomDoorType = isCncModel(order.model) ? 'cnc' : 'imported';
  const bracket: BomSizeBracket = doorSizeBracket(order.size);

  const jarRawCount = Math.max(0, Number(order.jarjoobaCount) || 0);
  const covRawCount = Math.max(0, Number(order.coversCount) || 0);
  const jarLenCm = parseLengthCm(order.jarjoobaLength);
  const covLenCm = parseLengthCm(order.coversLength);

  // With doors: no need to re-enter jarjooba/covers counts if checked
  const jarIncluded = hasDoors
    ? Boolean(order.includeJarjooba) || jarRawCount > 0
    : jarRawCount > 0;
  const covIncluded = hasDoors
    ? Boolean(order.includeCovers) || covRawCount > 0
    : covRawCount > 0;

  const effectiveJarjoobaCount = hasDoors
    ? jarIncluded
      ? jarRawCount > 0
        ? jarRawCount
        : doorsCount
      : 0
    : jarRawCount;

  const effectiveCoversCount = hasDoors
    ? covIncluded
      ? covRawCount > 0
        ? covRawCount
        : doorsCount
      : 0
    : covRawCount;

  // Match face item if imported
  let faceItemName = '';
  let matchedFace: WarehouseItem | undefined;
  if (hasDoors && dtype === 'imported') {
    matchedFace = findReadyFaceItem(items, order.model, bracket);
    if (matchedFace) {
      faceItemName = matchedFace.name;
    } else if (order.model.trim()) {
      faceItemName = formatFaceItemName(order.model, bracket);
    } else {
      faceItemName = bracket === 'large' ? 'وجه باب جاهز 91*235' : 'وجه باب جاهز 91*215';
    }
  }

  // Resolve veneer item from color field (or ready-face's defaultVeneer fallback)
  const rawColor = (order.color || '').trim() || matchedFace?.defaultVeneer || '';
  const matchedVeneer = rawColor ? findVeneerItemByColor(items, rawColor) : undefined;
  const veneerItemName = matchedVeneer
    ? matchedVeneer.name
    : rawColor
    ? formatVeneerItemName(rawColor)
    : 'قشرة';

  // Resolve edge band item linked to Ready-Made Face (defaultEdgeBand) or CNC Veneer (defaultEdgeBand), falling back to color
  const rawEdgeCandidate =
    dtype === 'imported'
      ? (matchedFace?.defaultEdgeBand || '').trim() || rawColor
      : (matchedVeneer?.defaultEdgeBand || '').trim() || rawColor;
  const matchedEdge = rawEdgeCandidate ? findEdgeBandItemByName(items, rawEdgeCandidate) : undefined;
  const edgeBandItemName = matchedEdge
    ? matchedEdge.name
    : rawEdgeCandidate
    ? formatEdgeBandItemName(rawEdgeCandidate)
    : items.find((i) => i.name === 'شريط الحافة')?.name || 'شريط الحافة';

  const lineMap = new Map<string, PlannedDeductionLine>();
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
      if (detail && !prev.detail.includes(detail)) {
        prev.detail = `${prev.detail} + ${detail}`;
      }
    } else {
      lineMap.set(itemName, { itemName, unit, qty: q, category, itemKind, detail });
    }
  };

  let doorVeneerM2 = 0;

  if (hasDoors) {
    const matchingRules = bomRules.filter(
      (r) => r.doorType === dtype && r.sizeBracket === bracket && r.qtyPerDoor > 0
    );

    for (const rule of matchingRules) {
      const qtyVal = roundQty((Number(rule.qtyPerDoor) || 0) * doorsCount);
      if (qtyVal <= 0) continue;
      const ruleName = rule.itemName.trim();
      const ruleKind = resolveItemKind({ name: ruleName, category: dtype });

      if (ruleKind === 'veneer') {
        doorVeneerM2 = roundQty(doorVeneerM2 + qtyVal);
        addLine(veneerItemName, rule.unit || 'm2', qtyVal, 'cnc', 'veneer', `باب CNC × ${doorsCount}`);
      } else if (ruleKind === 'face_small' || ruleKind === 'face_large') {
        addLine(
          faceItemName,
          rule.unit || 'قطعة',
          qtyVal,
          'imported',
          bracket === 'large' ? 'face_large' : 'face_small',
          `وجه جاهز × ${doorsCount}`
        );
      } else if (ruleKind === 'mdf') {
        const mdfItem = findMdfItem(items);
        addLine(
          mdfItem ? mdfItem.name : 'لوح MDF 280*210',
          rule.unit || 'قطعة',
          qtyVal,
          'cnc',
          'mdf',
          `باب CNC × ${doorsCount}`
        );
      } else if (ruleKind === 'edge_band') {
        addLine(
          edgeBandItemName,
          rule.unit || 'm',
          qtyVal,
          'shared',
          'edge_band',
          `${doorsCount} باب`
        );
      } else {
        addLine(ruleName, rule.unit || 'قطعة', qtyVal, 'shared', 'shared', `${doorsCount} باب`);
      }
    }
  }

  // Accessories veneer calculation
  let jarjoobaVeneerM2 = 0;
  let coversVeneerM2 = 0;

  if (effectiveJarjoobaCount > 0) {
    if (hasDoors) {
      const lookup = lookupJarjoobaWithDoorsVeneer(jarLenCm > 0 ? jarLenCm : 210);
      jarjoobaVeneerM2 = roundQty(effectiveJarjoobaCount * lookup.veneerM2PerDoor);
      addLine(
        veneerItemName,
        'm2',
        jarjoobaVeneerM2,
        'cnc',
        'veneer',
        `جرجوب (${jarLenCm > 0 ? jarLenCm : 210}) × ${effectiveJarjoobaCount}`
      );
    } else if (jarLenCm > 0) {
      jarjoobaVeneerM2 = roundQty(effectiveJarjoobaCount * (jarLenCm / 100) * 0.4);
      addLine(
        veneerItemName,
        'm2',
        jarjoobaVeneerM2,
        'cnc',
        'veneer',
        `جرجوب منفرد ${jarLenCm}سم × ${effectiveJarjoobaCount}`
      );
    }
  }

  if (effectiveCoversCount > 0) {
    if (hasDoors) {
      const lookup = lookupCoversWithDoorsVeneer(covLenCm > 0 ? covLenCm : 230);
      coversVeneerM2 = roundQty(effectiveCoversCount * lookup.veneerM2PerDoor);
      addLine(
        veneerItemName,
        'm2',
        coversVeneerM2,
        'cnc',
        'veneer',
        `كفرات (${covLenCm > 0 ? covLenCm : 230}) × ${effectiveCoversCount}`
      );
    } else if (covLenCm > 0) {
      coversVeneerM2 = roundQty(effectiveCoversCount * (covLenCm / 100) * 0.3);
      addLine(
        veneerItemName,
        'm2',
        coversVeneerM2,
        'cnc',
        'veneer',
        `كفرات منفردة ${covLenCm}سم × ${effectiveCoversCount}`
      );
    }
  }

  const totalVeneerM2 = roundQty(doorVeneerM2 + jarjoobaVeneerM2 + coversVeneerM2);

  return {
    hasDoors,
    doorType: dtype,
    sizeBracket: bracket,
    effectiveJarjoobaCount,
    effectiveCoversCount,
    jarjoobaVeneerM2,
    coversVeneerM2,
    doorVeneerM2,
    totalVeneerM2,
    veneerItemName,
    edgeBandItemName,
    faceItemName,
    lines: Array.from(lineMap.values()),
  };
}

export interface DoorsCapacitySummary {
  summaryCaps: {
    cnc_small: number;
    cnc_large: number;
    imported_small: number;
    imported_large: number;
  };
  rawPrimaryCaps: {
    cnc_small: number;
    cnc_large: number;
    imported_small: number;
    imported_large: number;
  };
  sharedDeficits: {
    cnc: string[];
    imported: string[];
  };
  itemDoorCaps: Record<string, { small?: number; large?: number }>;
  itemBottlenecks: Record<string, { faceOnly: number; veneerOnly: number; veneerColor: string }>;
  accVeneerPerDoor: number;
  cncBaseVenS: number;
  cncBaseVenL: number;
  cncFullVenS: number;
  cncFullVenL: number;
}

export function computeApproxDoorsCapacity(
  items: WarehouseItem[],
  bomRules: BomRule[],
  jarjoobaLengthCm = 0,
  coversLengthCm = 0
): DoorsCapacitySummary {
  const getRate = (dtype: BomDoorType, bracket: BomSizeBracket, targetKind: WarehouseItemKind, fallback: number): number => {
    const r = bomRules.find(
      (rule) =>
        rule.doorType === dtype &&
        rule.sizeBracket === bracket &&
        resolveItemKind({ name: rule.itemName, category: dtype }) === targetKind
    );
    return r && r.qtyPerDoor > 0 ? r.qtyPerDoor : fallback;
  };

  const getNamedRate = (dtype: BomDoorType, bracket: BomSizeBracket, namePart: string, fallback: number): number => {
    const r = bomRules.find(
      (rule) =>
        rule.doorType === dtype &&
        rule.sizeBracket === bracket &&
        rule.itemName.includes(namePart)
    );
    return r && r.qtyPerDoor > 0 ? r.qtyPerDoor : fallback;
  };

  const remOf = (it?: WarehouseItem): number =>
    it ? Math.max(0, (Number(it.incomingQty) || 0) - (Number(it.consumedQty) || 0)) : 0;

  const jarV = jarjoobaLengthCm > 0 ? lookupJarjoobaWithDoorsVeneer(jarjoobaLengthCm).veneerM2PerDoor : 0;
  const covV = coversLengthCm > 0 ? lookupCoversWithDoorsVeneer(coversLengthCm).veneerM2PerDoor : 0;
  const accVeneerPerDoor = roundQty(jarV + covV);

  const veneerItems = items.filter((i) => resolveItemKind(i) === 'veneer');
  const edgeItems = items.filter((i) => resolveItemKind(i) === 'edge_band');
  const mdfItems = items.filter((i) => resolveItemKind(i) === 'mdf');
  const woodItems = items.filter((i) => i.name.includes('خشب جام'));
  const faceLargeItems = items.filter((i) => resolveItemKind(i) === 'face_large');
  const faceSmallItems = items.filter((i) => resolveItemKind(i) === 'face_small');

  const woodRem = woodItems.reduce((s, it) => s + remOf(it), 0);
  const mdfRem = mdfItems.reduce((s, it) => s + remOf(it), 0);
  const edgeRem = edgeItems.reduce((s, it) => s + remOf(it), 0);
  const totalVeneerRem = veneerItems.reduce((s, it) => s + remOf(it), 0);

  const veneerRemByColor = new Map<string, number>();
  for (const v of veneerItems) {
    veneerRemByColor.set(extractVeneerColorName(v.name).toLowerCase(), remOf(v));
  }

  // Rates
  const cncWoodS = getNamedRate('cnc', 'small', 'خشب جام', 0.02);
  const cncWoodL = getNamedRate('cnc', 'large', 'خشب جام', 0.025);
  const cncEdgeS = getNamedRate('cnc', 'small', 'شريط', 7);
  const cncEdgeL = getNamedRate('cnc', 'large', 'شريط', 8);
  const cncMdfS = getRate('cnc', 'small', 'mdf', 1);
  const cncMdfL = getRate('cnc', 'large', 'mdf', 1);
  const cncBaseVenS = getRate('cnc', 'small', 'veneer', 6);
  const cncBaseVenL = getRate('cnc', 'large', 'veneer', 8);
  const cncFullVenS = roundQty(cncBaseVenS + accVeneerPerDoor);
  const cncFullVenL = roundQty(cncBaseVenL + accVeneerPerDoor);

  const impWoodS = getNamedRate('imported', 'small', 'خشب جام', 0.02);
  const impWoodL = getNamedRate('imported', 'large', 'خشب جام', 0.025);
  const impEdgeS = getNamedRate('imported', 'small', 'شريط', 7);
  const impEdgeL = getNamedRate('imported', 'large', 'شريط', 8);
  const impFaceS = getRate('imported', 'small', 'face_small', 2);
  const impFaceL = getRate('imported', 'large', 'face_large', 2);

  const cncSharedCapS = Math.min(
    Math.floor(woodRem / cncWoodS),
    Math.floor(edgeRem / cncEdgeS),
    Math.floor(mdfRem / cncMdfS)
  );
  const cncSharedCapL = Math.min(
    Math.floor(woodRem / cncWoodL),
    Math.floor(edgeRem / cncEdgeL),
    Math.floor(mdfRem / cncMdfL)
  );

  const impSharedCapS = Math.min(Math.floor(woodRem / impWoodS), Math.floor(edgeRem / impEdgeS));
  const impSharedCapL = Math.min(Math.floor(woodRem / impWoodL), Math.floor(edgeRem / impEdgeL));

  const itemDoorCaps: Record<string, { small?: number; large?: number }> = {};
  const itemBottlenecks: Record<string, { faceOnly: number; veneerOnly: number; veneerColor: string }> = {};

  let faceSmallSum = 0;
  let faceLargeSum = 0;

  for (const it of items) {
    const rem = remOf(it);
    const kind = resolveItemKind(it);
    if (kind === 'veneer') {
      itemDoorCaps[it.name] = {
        small: Math.floor(rem / cncFullVenS),
        large: Math.floor(rem / cncFullVenL),
      };
    } else if (kind === 'edge_band') {
      itemDoorCaps[it.name] = {
        small: Math.floor(rem / Math.max(cncEdgeS, impEdgeS)),
        large: Math.floor(rem / Math.max(cncEdgeL, impEdgeL)),
      };
    } else if (kind === 'face_large' || kind === 'face_small') {
      const rate = kind === 'face_large' ? impFaceL : impFaceS;
      const faceOnly = Math.floor(rem / rate);
      let cap = faceOnly;
      if (accVeneerPerDoor > 0 && it.defaultVeneer) {
        const cleanV = extractVeneerColorName(it.defaultVeneer);
        const key = cleanV.toLowerCase();
        if (veneerRemByColor.has(key)) {
          const veneerOnly = Math.floor((veneerRemByColor.get(key) || 0) / accVeneerPerDoor);
          cap = Math.min(faceOnly, veneerOnly);
          if (veneerOnly < faceOnly) {
            itemBottlenecks[it.name] = {
              faceOnly,
              veneerOnly,
              veneerColor: cleanV,
            };
          }
        }
      }
      if (kind === 'face_large') {
        itemDoorCaps[it.name] = { large: cap };
        faceLargeSum += cap;
      } else {
        itemDoorCaps[it.name] = { small: cap };
        faceSmallSum += cap;
      }
    } else if (kind === 'mdf') {
      itemDoorCaps[it.name] = {
        small: Math.floor(rem / cncMdfS),
        large: Math.floor(rem / cncMdfL),
      };
    } else if (it.name.includes('خشب جام')) {
      itemDoorCaps[it.name] = {
        small: Math.floor(rem / Math.max(cncWoodS, impWoodS)),
        large: Math.floor(rem / Math.max(cncWoodL, impWoodL)),
      };
    }
  }

  const veneerAccGlobalCap =
    accVeneerPerDoor > 0 ? Math.floor(totalVeneerRem / accVeneerPerDoor) : Number.MAX_SAFE_INTEGER;

  const faceSmallOnlySum = faceSmallItems.reduce((s, it) => s + Math.floor(remOf(it) / impFaceS), 0);
  const faceLargeOnlySum = faceLargeItems.reduce((s, it) => s + Math.floor(remOf(it) / impFaceL), 0);

  const rawPrimaryCaps = {
    cnc_small: Math.floor(totalVeneerRem / cncFullVenS),
    cnc_large: Math.floor(totalVeneerRem / cncFullVenL),
    imported_small: faceSmallItems.length ? faceSmallOnlySum : 0,
    imported_large: faceLargeItems.length ? faceLargeOnlySum : 0,
  };

  const sharedDeficits: { cnc: string[]; imported: string[] } = { cnc: [], imported: [] };
  if (woodRem <= 0) {
    sharedDeficits.cnc.push('خشب جام');
    sharedDeficits.imported.push('خشب جام');
  }
  if (edgeRem <= 0) {
    sharedDeficits.cnc.push('شريط الحافة');
    sharedDeficits.imported.push('شريط الحافة');
  }
  if (mdfRem <= 0) {
    sharedDeficits.cnc.push('لوح MDF');
  }

  const summaryCaps = {
    cnc_small: Math.min(cncSharedCapS, rawPrimaryCaps.cnc_small),
    cnc_large: Math.min(cncSharedCapL, rawPrimaryCaps.cnc_large),
    imported_small: Math.min(
      impSharedCapS,
      faceSmallItems.length ? faceSmallSum : 0,
      veneerAccGlobalCap
    ),
    imported_large: Math.min(
      impSharedCapL,
      faceLargeItems.length ? faceLargeSum : 0,
      veneerAccGlobalCap
    ),
  };

  return {
    summaryCaps,
    rawPrimaryCaps,
    sharedDeficits,
    itemDoorCaps,
    itemBottlenecks,
    accVeneerPerDoor,
    cncBaseVenS,
    cncBaseVenL,
    cncFullVenS,
    cncFullVenL,
  };
}

export function reverseOrderWarehouseDeduction(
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
    if (
      String(m.orderNumber || '').trim() === ono &&
      String(m.notes || '').startsWith(AUTO_INVOICE_PREFIX)
    ) {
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
    return {
      ...it,
      consumedQty: Math.max(0, roundQty((Number(it.consumedQty) || 0) - rev)),
    };
  });

  return { nextItems, nextMovements };
}

export function syncOrderWarehouseDeduction(
  order: DoorOrder,
  items: WarehouseItem[],
  movements: WarehouseMovement[],
  bomRules: BomRule[],
  previousOrderNumber?: string
): {
  nextItems: WarehouseItem[];
  nextMovements: WarehouseMovement[];
  touchedCritical: WarehouseItem[];
} {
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
  if (!ono) {
    return { nextItems: workingItems, nextMovements: workingMovements, touchedCritical: [] };
  }

  const plan = computeOrderMaterialPlan(order, workingItems, bomRules);
  if (plan.lines.length === 0) {
    return { nextItems: workingItems, nextMovements: workingMovements, touchedCritical: [] };
  }

  const dtStr = String(order.orderDate || '').trim() || new Date().toISOString().slice(0, 10);
  const headerTag = plan.hasDoors
    ? `${plan.doorType === 'cnc' ? 'CNC' : 'وجه جاهز'} (${order.size || 'قياسي'}) × ${order.doorsCount} باب`
    : 'جرجوب/كفرات منفرد';

  const touchedNames = new Set<string>();
  const addedMovements: WarehouseMovement[] = [];
  const nowBase = Date.now();

  plan.lines.forEach((line, idx) => {
    touchedNames.add(line.itemName);
    const existingIdx = workingItems.findIndex((it) => it.name === line.itemName);
    if (existingIdx >= 0) {
      const existing = workingItems[existingIdx];
      workingItems[existingIdx] = {
        ...existing,
        consumedQty: roundQty((Number(existing.consumedQty) || 0) + line.qty),
      };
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
      id: `wm-auto-${nowBase}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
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
  const touchedCritical = computeCriticalWarehouseItems(workingItems).filter((it) =>
    touchedNames.has(it.name)
  );

  return { nextItems: workingItems, nextMovements, touchedCritical };
}
