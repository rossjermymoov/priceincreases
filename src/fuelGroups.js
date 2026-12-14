const db = require('./db');
const billingApi = require('./billingApi');

const FUEL_GROUPS = [
  {
    key: 'dpd_domestic',
    label: 'DPD Domestic',
    carrier: 'dpd',
    leadServices: ['DPD Next Day', 'DPD Two Day', 'DPD Next Day 10.30', 'DPD Next Day 12.00']
  },
  {
    key: 'dpd_dropoff',
    label: 'DPD Drop Off',
    carrier: 'dpddrop',
    leadServices: ['DPD Drop Off Next Day', 'DPD Drop Off Two Day', 'DPD Drop Off Next Day QR Code']
  },
  {
    key: 'dhl_domestic',
    label: 'DHL Domestic',
    carrier: 'dhl',
    leadServices: ['DHL Ecommerce Parcel', 'DHL Ecommerce 48 Hour', 'DHL 72 Hour']
  },
  {
    key: 'inpost',
    label: 'InPost',
    carrier: 'inpost',
    leadServices: ['InPost 2Door Small', 'InPost 2 Door Medium', 'InPost 2Door Large']
  },
  {
    key: 'yodel_c2c',
    label: 'Yodel C to C',
    carrier: 'yodc2c',
    leadServices: ['Yodel C2C', 'Yodel C2C Print in Store']
  },
  {
    key: 'yodel_domestic',
    label: 'Yodel Domestic',
    carrier: 'yodel',
    leadServices: ['Yodel Xpect Mini 48', 'Yodel Xpect Medium 48', 'Yodel Xpect Mini 24', 'Yodel Xpect Medium 24', 'Xpect Large 48', 'Xpect Large 24']
  },
  {
    key: 'dpd_intl_road',
    label: 'DPD International Road',
    carrier: null,
    leadServices: ['DPD Classic Parcel', 'DPD Classic Road DDP', 'DPD Direct', 'DPD Direct Lite']
  },
  {
    key: 'dpd_intl_air',
    label: 'DPD International Air',
    carrier: null,
    leadServices: ['DPD Classic Air', 'DPD Air Classic DDP', 'DPD Air Express', 'DPD Air Express DDP', 'DPD Classic ExpressPak']
  },
  {
    key: 'ups_standard',
    label: 'UPS Standard',
    carrier: null,
    leadServices: ['UPS Standard UK', 'UPS Standard Europe', 'UPS Standard DDP', 'UPS Standard Saturday', 'UPS Northern Ireland']
  },
  {
    key: 'ups_express',
    label: 'UPS Express',
    carrier: null,
    leadServices: ['UPS Express Saver', 'UPS Express Saver DDP', 'UPS Worldwide Saver']
  }
];

const CARRIER_TO_FUEL_GROUP = {
  dpd: 'dpd_domestic',
  dpddrop: 'dpd_dropoff',
  dhl: 'dhl_domestic',
  inpost: 'inpost',
  yodc2c: 'yodel_c2c',
  yodel: 'yodel_domestic'
};

function inferDefaultGroupForService(courierCode, serviceName) {
  const c = String(courierCode || '').toUpperCase();
  const s = String(serviceName || '').toLowerCase();

  if (c === 'INPOST') return 'inpost';
  if (c === 'YODC2C') return 'yodel_c2c';
  if (c === 'AGL' || s.includes('xpect') || s.includes('yodel')) return 'yodel_domestic';
  if (c === 'DHL') {
    if (s.includes('international') || s.includes('worldwide')) return 'unassigned';
    return 'dhl_domestic';
  }
  if (c === 'UPS') {
    if (s.includes('express') || s.includes('worldwide saver')) return 'ups_express';
    return 'ups_standard';
  }
  if (c === 'DPD') {
    if (s.includes('drop off')) return 'dpd_dropoff';
    if (s.includes('air') || s.includes('classic expresspak')) return 'dpd_intl_air';
    if (s.includes('classic parcel') || s.includes('classic road') || s.includes('dpd direct')) return 'dpd_intl_road';
    if (s.includes('freight') || s.includes('shop return')) return 'unassigned';
    return 'dpd_domestic';
  }
  return 'unassigned';
}

async function getAllCatalogServices() {
  const couriers = await db.query('SELECT * FROM couriers');
  const services = await db.query('SELECT * FROM courier_services');
  const courierMap = new Map(couriers.map(c => [c.id, c]));

  return services
    .map(s => {
      const courier = courierMap.get(s.courier_id) || {};
      return {
        id: Number(s.id),
        name: s.name || `Service ${s.id}`,
        code: s.code || '',
        courier_id: s.courier_id,
        courier_code: courier.code || '',
        courier_name: courier.name || ''
      };
    })
    // Royal Mail (API label-fee only) and Pro Carrier (retired) are excluded
    .filter(s => {
      const cc = String(s.courier_code || '').toUpperCase();
      return cc !== 'RM' && cc !== 'PC' && !String(s.name || '').toLowerCase().includes('royal mail');
    })
    .sort((a, b) => (a.courier_code + a.name).localeCompare(b.courier_code + b.name));
}

async function getFuelGroupsConfig() {
  const services = await getAllCatalogServices();
  let savedMap = null;
  let updatedAt = null;

  try {
    const rows = await db.query("SELECT value FROM campaign_settings WHERE key = 'fuel_surcharge_groups'");
    if (rows && rows[0] && rows[0].value) {
      const parsed = JSON.parse(rows[0].value);
      savedMap = parsed.service_groups || parsed;
      updatedAt = parsed.updated_at || null;
    }
  } catch (e) {}

  const serviceGroups = {};
  for (const svc of services) {
    const key = String(svc.id);
    if (savedMap && savedMap[key] !== undefined) {
      serviceGroups[key] = savedMap[key];
    } else {
      serviceGroups[key] = inferDefaultGroupForService(svc.courier_code, svc.name);
    }
  }

  return {
    groups: FUEL_GROUPS,
    services,
    service_groups: serviceGroups,
    updated_at: updatedAt
  };
}

async function saveFuelGroupsConfig(serviceGroups) {
  const payload = JSON.stringify({
    service_groups: serviceGroups || {},
    updated_at: new Date().toISOString()
  });

  const sql = db.dbDriver === 'postgres'
    ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
    : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
  await db.query(sql, ['fuel_surcharge_groups', payload]);
  return getFuelGroupsConfig();
}

function formatFuelPercent(pct) {
  if (pct === null || pct === undefined || isNaN(Number(pct))) return null;
  const num = Number(pct);
  return `${Number.isInteger(num) ? num : parseFloat(num.toFixed(2))}%`;
}

const LIVE_FUEL_CACHE = new Map(); // dcId -> { data, ts }
const LIVE_FUEL_TTL_MS = 5 * 60 * 1000;

/**
 * Read-only fetch of live fuel surcharges from Despatch Cloud Billing API
 * grouped into the 5 configured Fuel Surcharge Groups (cached 5 min per customer).
 */
async function fetchCustomerLiveFuelSurcharges(dcId, forceRefresh = false) {
  const cached = LIVE_FUEL_CACHE.get(dcId);
  if (!forceRefresh && cached && Date.now() - cached.ts < LIVE_FUEL_TTL_MS) {
    return cached.data;
  }

  const config = await getFuelGroupsConfig();
  let rawPrices = [];
  let apiError = null;

  try {
    const data = await billingApi.request(
      `/api/prices/customer-fuel-surcharges?customer_dc_id=${encodeURIComponent(dcId)}`
    );
    rawPrices = Array.isArray(data?.prices) ? data.prices : [];
  } catch (e) {
    apiError = e.message;
  }

  const byGroup = {};
  for (const g of FUEL_GROUPS) {
    byGroup[g.key] = {
      key: g.key,
      label: g.label,
      carrier: g.carrier,
      percent: null,
      percent_formatted: null,
      mixed: false,
      services: []
    };
  }
  byGroup.unassigned = {
    key: 'unassigned',
    label: 'Other / Unassigned',
    carrier: null,
    percent: null,
    percent_formatted: null,
    mixed: false,
    services: []
  };

  for (const row of rawPrices) {
    const sid = String(row.service_id);
    const svcMeta = config.services.find(s => String(s.id) === sid);
    const groupKey =
      config.service_groups[sid] ||
      (svcMeta ? inferDefaultGroupForService(svcMeta.courier_code, svcMeta.name) : 'unassigned');
    const bucket = byGroup[groupKey] || byGroup.unassigned;
    bucket.services.push({
      service_id: Number(row.service_id),
      service_name: row.service_name || svcMeta?.name || `Service ${sid}`,
      fuel_surcharge_percent: Number(row.fuel_surcharge_percent)
    });
  }

  for (const g of FUEL_GROUPS) {
    const bucket = byGroup[g.key];
    if (bucket.services.length === 0) continue;

    const distinct = [...new Set(bucket.services.map(s => s.fuel_surcharge_percent))];
    bucket.mixed = distinct.length > 1;

    // Prefer the group's lead service if present, otherwise first service
    let chosen = null;
    for (const lead of g.leadServices) {
      const found = bucket.services.find(s => s.service_name.toLowerCase() === lead.toLowerCase());
      if (found) {
        chosen = found;
        break;
      }
    }
    if (!chosen) chosen = bucket.services[0];

    bucket.percent = chosen.fuel_surcharge_percent;
    bucket.percent_formatted = formatFuelPercent(chosen.fuel_surcharge_percent);
  }

  const result = {
    dc_id: dcId,
    read_only: true,
    api_error: apiError,
    raw_count: rawPrices.length,
    prices: rawPrices,
    by_group: byGroup
  };
  if (!apiError) {
    LIVE_FUEL_CACHE.set(dcId, { data: result, ts: Date.now() });
  }
  return result;
}

function resolveFuelSurchargeDisplay({ carrier, liveFuelData, fuelOverridePct, defaultPctLabel }) {
  if (fuelOverridePct !== null && fuelOverridePct !== undefined && fuelOverridePct !== '' && !isNaN(Number(fuelOverridePct))) {
    return {
      value: formatFuelPercent(Number(fuelOverridePct)),
      source: 'simulated_override',
      live_percent: liveFuelData?.by_group?.[CARRIER_TO_FUEL_GROUP[carrier]]?.percent ?? null
    };
  }
  const groupKey = CARRIER_TO_FUEL_GROUP[carrier];
  const liveGroup = groupKey && liveFuelData?.by_group ? liveFuelData.by_group[groupKey] : null;
  if (liveGroup && liveGroup.percent !== null && liveGroup.percent !== undefined) {
    return {
      value: liveGroup.percent_formatted,
      source: 'billing_api_live',
      live_percent: liveGroup.percent,
      mixed: liveGroup.mixed,
      services_count: liveGroup.services.length
    };
  }
  return {
    value: defaultPctLabel,
    source: 'default_fallback',
    live_percent: null
  };
}

module.exports = {
  FUEL_GROUPS,
  CARRIER_TO_FUEL_GROUP,
  getFuelGroupsConfig,
  saveFuelGroupsConfig,
  fetchCustomerLiveFuelSurcharges,
  resolveFuelSurchargeDisplay,
  formatFuelPercent
};
