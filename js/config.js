/* Editable defaults and Chile-specific reference values. */
/* =========================================================================
   STATE & PERSISTENCE MODEL
   ========================================================================= */
const DEFAULT_CONFIG = {
  reputation: 'verde',
  commissionPct: 14,
  ivaMode: 'included',
  cogsPct: 50,
  adsMarginTargetPct: 22
};

const DEFAULT_UI_STATE = {
  trendMode: 'sales',
  productFilter: 'all',
  pillarFilter: 'all',
  searchQuery: '',
  sortKey: 'revenue',
  sortDir: 'desc',
  selectedSkuId: null,
  completedActionIds: []
};

const APP_STATE = {
  businessRaw: null,   // { fileName, headers, rows, mapping, detectedPeriod }
  productsRaw: null,   // { fileName, headers, rows, mapping }
  config: Object.assign({}, DEFAULT_CONFIG),
  ui: Object.assign({}, DEFAULT_UI_STATE),
  isSample: false
};

const APP_STATE_STORAGE_KEY = 'ml-chile-dashboard-state-v1';
const CHILE_RULES = {
  FREE_SHIPPING_THRESHOLD: 19990,
  MIN_PRICE_CLP: 1100,
  INSTALLMENTS_TICKET_MIN: 45000,
  SHIPPING_TIERS_GREEN: { low: 800, mid: 1000, high: 3050 },
  SHIPPING_TIERS_YELLOW: { low: 914, mid: 1143, high: 3660 },
  SHIPPING_TIERS_RED: { low: 1600, mid: 2000, high: 6100 },
  REP_THRESHOLDS: {
    claims: { lider: 1.0, verde: 1.5, amarilla: 3.0, naranja: 6.0 },
    cancellations: { lider: 0.5, verde: 1.0, amarilla: 2.5, naranja: 3.0 },
    delays: { lider: 8.0, verde: 10.0, amarilla: 15.0, naranja: 22.0 }
  }
};
