require('dotenv').config();
const express = require('express');
const path = require('path');
const fs = require('fs');
const db = require('./db');
const billingApi = require('./billingApi');
const scheduler = require('./scheduler');
const { buildDpdRateCardData, generateDpdRateCardDocxBuffer, generateDpdRateCardPdfBuffer } = require('./rateCardDpd');
const { buildDhlRateCardData, generateDhlRateCardDocxBuffer, generateDhlRateCardPdfBuffer } = require('./rateCardDhl');
const { buildInpostRateCardData, generateInpostRateCardDocxBuffer, generateInpostRateCardPdfBuffer } = require('./rateCardInpost');
const { buildYodelC2cRateCardData, generateYodelC2cRateCardDocxBuffer, generateYodelC2cRateCardPdfBuffer } = require('./rateCardYodelC2c');
const { buildDpdDropRateCardData, generateDpdDropRateCardDocxBuffer, generateDpdDropRateCardPdfBuffer } = require('./rateCardDpdDrop');
const { buildYodelRateCardData, generateYodelRateCardDocxBuffer, generateYodelRateCardPdfBuffer, isYodelDomesticRate } = require('./rateCardYodel');
const { getFuelGroupsConfig, saveFuelGroupsConfig, fetchCustomerLiveFuelSurcharges, resolveFuelSurchargeDisplay } = require('./fuelGroups');
const { getTeamUsers, inviteTeamUser, acceptTeamInvite, removeTeamUser, logAuditAction, getAuditLogs } = require('./teamAudit');
const { getFuelComplianceConfig, saveFuelComplianceConfig, runFuelComplianceScan } = require('./fuelAudit');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json());
app.use(express.static(path.join(__dirname, '../public')));

// 1. Health & Status
app.get('/api/status', async (req, res) => {
  try {
    const custCount = await db.query('SELECT count(*) as count FROM customers');
    const courierCount = await db.query('SELECT count(*) as count FROM couriers');
    const rateCount = await db.query('SELECT count(*) as count FROM customer_rates');
    const statusSetting = await db.query("SELECT value FROM campaign_settings WHERE key = 'campaign_status'");
    const dateSetting = await db.query("SELECT value FROM campaign_settings WHERE key = 'scheduled_date'");
    const exclude12mSetting = await db.query("SELECT value FROM campaign_settings WHERE key = 'exclude_no_invoice_12m'");

    const allCusts = await db.query('SELECT * FROM customers');
    const activeInvoicedCount = allCusts.filter(c => !c.is_inactive_excluded || c.is_inactive_excluded === 0).length;
    const excludedInactiveCount = allCusts.length - activeInvoicedCount;

    res.json({
      status: 'ok',
      dbDriver: db.dbDriver,
      counts: {
        customers: Number(custCount[0]?.count || 0),
        activeInvoicedCustomers: activeInvoicedCount,
        excludedInactiveCustomers: excludedInactiveCount,
        couriers: Number(courierCount[0]?.count || 0),
        rates: Number(rateCount[0]?.count || 0)
      },
      campaign: {
        status: statusSetting[0]?.value || 'DRAFT',
        scheduledDate: dateSetting[0]?.value || '2027-01-01T00:01:00Z',
        excludeNoInvoice12m: exclude12mSetting[0]?.value !== '0',
        progress: scheduler.progress
      }
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

async function syncFromBillingApi() {
  console.log('[Sync] Fetching customers and couriers from Billing API...');
  const [customers, couriers, services] = await Promise.all([
    billingApi.getCustomers(),
    billingApi.getCouriers(),
    billingApi.getCourierServices()
  ]);

  const existingCusts = await db.query('SELECT dc_id FROM customers');
  const existingDcIds = new Set(existingCusts.map(c => c.dc_id));
  const isInitialLoad = existingCusts.length === 0;
  const deletedSet = await getDeletedCustomersSet();

  const keptCustomers = customers.filter(c => c.dc_id && !deletedSet.has(c.dc_id));

  // Save customers (skipping permanently deleted leavers/test accounts)
  for (const c of keptCustomers) {
    const isNew = !isInitialLoad && !existingDcIds.has(c.dc_id);
    const idCol = db.dbDriver === 'postgres'
      ? 'INSERT INTO customers (id, dc_id, name, email, created_at, billing_period, is_new_customer) VALUES ($1, $2, $3, $4, $5, $6, $7) ON CONFLICT (dc_id) DO UPDATE SET name=EXCLUDED.name, email=EXCLUDED.email, billing_period=EXCLUDED.billing_period'
      : 'INSERT OR REPLACE INTO customers (id, dc_id, name, email, created_at, billing_period, is_new_customer) VALUES (?, ?, ?, ?, ?, ?, ?)';
    await db.query(idCol, [c.id, c.dc_id, c.name, c.email || '', c.created_at, c.billing_period || 'weekly', isNew ? 1 : 0]);
  }

  // Save couriers
  for (const cr of couriers) {
    const crSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO couriers (id, name, code) VALUES ($1, $2, $3) ON CONFLICT (id) DO UPDATE SET name=EXCLUDED.name, code=EXCLUDED.code'
      : 'INSERT OR REPLACE INTO couriers (id, name, code) VALUES (?, ?, ?)';
    await db.query(crSql, [cr.id, cr.name, cr.code]);
  }

  // Save services
  for (const s of services) {
    const sSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO courier_services (id, courier_id, name, code) VALUES ($1, $2, $3, $4) ON CONFLICT (id) DO UPDATE SET name=EXCLUDED.name, code=EXCLUDED.code'
      : 'INSERT OR REPLACE INTO courier_services (id, courier_id, name, code) VALUES (?, ?, ?, ?)';
    await db.query(sSql, [s.id, s.client_courier_id, s.name, s.code]);
  }

  // Audit customer invoices (12-month inactivity exclusion)
  const auditResult = await auditCustomerInvoices(keptCustomers);

  // Populate baseline rates for active customers
  const activeCusts = keptCustomers.filter(c => c.is_inactive_excluded !== 1);
  await ensureRatesForCustomers(activeCusts);

  const nowIso = new Date().toISOString();
  const upsertSql = db.dbDriver === 'postgres'
    ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
    : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
  await db.query(upsertSql, ['last_sync_time', nowIso]);

  return {
    customersSynced: customers.length,
    activeInvoicedCustomers: auditResult.activeCount,
    excludedInactiveCustomers: auditResult.excludedCount,
    couriersSynced: couriers.length,
    servicesSynced: services.length,
    lastSyncTime: nowIso
  };
}

// 2. Full Sync from Billing API
app.post('/api/sync', async (req, res) => {
  try {
    const result = await syncFromBillingApi();
    res.json({ success: true, ...result });
  } catch (err) {
    console.error('[Sync] Failed:', err);
    res.status(500).json({ error: err.message });
  }
});

// 3. Customers List
app.get('/api/customers', async (req, res) => {
  try {
    const includeExcluded = req.query.include_excluded === '1' || req.query.include_excluded === 'true';
    const exclude12mSetting = await db.query("SELECT value FROM campaign_settings WHERE key = 'exclude_no_invoice_12m'");
    const exclude12m = exclude12mSetting[0]?.value !== '0';

    let list = await db.query('SELECT * FROM customers');
    if (!includeExcluded && exclude12m) {
      list = list.filter(c => !c.is_inactive_excluded || c.is_inactive_excluded === 0);
    }
    list.sort((a, b) => (a.name || '').localeCompare(b.name || ''));
    res.json(list);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Toggle 12-Month Inactivity Exclusion Gate
app.post('/api/settings/invoice-gate', async (req, res) => {
  try {
    const { enabled } = req.body;
    const val = enabled ? '1' : '0';
    const upsertSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
      : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
    await db.query(upsertSql, ['exclude_no_invoice_12m', val]);
    res.json({ success: true, excludeNoInvoice12m: Boolean(enabled) });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Toggle Exemption or Custom Percentage
app.post('/api/customers/:dcId/exempt', async (req, res) => {
  try {
    const { is_exempt, custom_increase_pct } = req.body;
    await db.query(
      'UPDATE customers SET is_exempt = ?, custom_increase_pct = ? WHERE dc_id = ?',
      [is_exempt ? 1 : 0, custom_increase_pct !== undefined ? custom_increase_pct : null, req.params.dcId]
    );
    res.json({ success: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Bulk Exemption or Custom Percentage
app.post('/api/customers/bulk-exempt', async (req, res) => {
  try {
    const { dc_ids, is_exempt, custom_increase_pct } = req.body;
    if (Array.isArray(dc_ids)) {
      for (const dc_id of dc_ids) {
        await db.query(
          'UPDATE customers SET is_exempt = ?, custom_increase_pct = ? WHERE dc_id = ?',
          [is_exempt ? 1 : 0, custom_increase_pct !== undefined ? custom_increase_pct : null, dc_id]
        );
      }
    }
    res.json({ success: true, count: dc_ids?.length || 0 });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Add or Update Customer Rates
app.post('/api/customers/:dcId/rates', async (req, res) => {
  try {
    const { dcId } = req.params;
    const { rates } = req.body;
    if (Array.isArray(rates)) {
      for (const r of rates) {
        const sql = db.dbDriver === 'postgres'
          ? 'INSERT INTO customer_rates (customer_dc_id, courier_code, service_id, service_name, zone_id, zone_name, weight_class_id, weight_band, current_price_pence, current_sub_price_pence) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10) ON CONFLICT (customer_dc_id, service_id, zone_id, weight_class_id) DO UPDATE SET current_price_pence = EXCLUDED.current_price_pence, current_sub_price_pence = EXCLUDED.current_sub_price_pence'
          : 'INSERT OR REPLACE INTO customer_rates (customer_dc_id, courier_code, service_id, service_name, zone_id, zone_name, weight_class_id, weight_band, current_price_pence, current_sub_price_pence) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)';
        await db.query(sql, [
          dcId,
          r.courier_code || 'DPD',
          Number(r.service_id),
          r.service_name || 'Standard Service',
          Number(r.zone_id || 9527),
          r.zone_name || 'Mainland',
          Number(r.weight_class_id || 17516),
          r.weight_band || 'Standard',
          Math.round(Number(r.price)),
          (r.sub_price !== null && r.sub_price !== undefined && !isNaN(r.sub_price) && Number(r.sub_price) > 0) ? Math.round(Number(r.sub_price)) : null
        ]);
      }
    }
    res.json({ success: true, ratesCount: rates?.length || 0 });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Customer Exclusion Statistics
app.get('/api/customers/stats', async (req, res) => {
  try {
    const cutoffRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'cutoff_date'");
    const cutoffDate = cutoffRow[0]?.value || '2026-09-01';
    const cutoffTimestamp = new Date(cutoffDate).getTime();

    const list = await db.query('SELECT * FROM customers');
    const active = list.filter(c => !c.is_inactive_excluded || c.is_inactive_excluded === 0);
    const dormant = list.filter(c => c.is_inactive_excluded === 1);

    const isCutoffExempt = (c) => {
      const isTest = (c.dc_id || '').toLowerCase().includes('test') || (c.name || '').toLowerCase().includes('test');
      return !isTest && c.created_at && new Date(c.created_at).getTime() > cutoffTimestamp;
    };

    const introExempt = active.filter(c => isCutoffExempt(c));
    const manualExempt = active.filter(c => Number(c.is_exempt) === 1);
    const allExempt = active.filter(c => Number(c.is_exempt) === 1 || isCutoffExempt(c));
    const custom = active.filter(c => !isCutoffExempt(c) && !c.is_exempt && c.custom_increase_pct !== null && c.custom_increase_pct !== undefined);
    const standard = active.filter(c => !isCutoffExempt(c) && !c.is_exempt && (c.custom_increase_pct === null || c.custom_increase_pct === undefined));
    const pushed = active.filter(c => c.last_pushed_at && c.last_pushed_status === 'success');
    const pending = active.filter(c => !isCutoffExempt(c) && !c.is_exempt && !c.last_pushed_at);
    const newCustomers = active.filter(c => Number(c.is_new_customer) === 1);

    res.json({
      total: list.length,
      active: active.length,
      dormant: dormant.length,
      standard: standard.length,
      exempt: allExempt.length,
      manualExempt: manualExempt.length,
      introExempt: introExempt.length,
      custom: custom.length,
      pushed: pushed.length,
      pending: pending.length,
      newCustomers: newCustomers.length,
      cutoffDate
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Couriers List
app.get('/api/couriers', async (req, res) => {
  try {
    const list = await db.query('SELECT * FROM couriers ORDER BY name ASC');
    res.json(list);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 4. Rules
app.get('/api/rules', async (req, res) => {
  try {
    // Ensure all couriers in DB have a pricing rule
    const couriers = await db.query('SELECT * FROM couriers');
    let rules = await db.query('SELECT * FROM pricing_rules');
    const existingCodes = new Set(rules.map(r => r.carrier_code || r.carrier_name));

    const defaultPcts = {
      'DPD': 3.5,
      'YODC2C': 3.5,
      'RM': 3.5,
      'EvRi': 3.5,
      'DHL': 3.5,
      'DHLC2C': 3.5,
      'UPS': 3.5,
      'INPOST': 3.5,
      'PC': 3.5,
      'AGL': 3.5,
      'PPI': 3.5,
      'API TEST': 0.0
    };

    let addedNew = false;
    for (const c of couriers) {
      if (!existingCodes.has(c.code) && !existingCodes.has(c.name)) {
        const pct = defaultPcts[c.code] !== undefined ? defaultPcts[c.code] : 3.0;
        await db.query('INSERT INTO pricing_rules (carrier_name, carrier_code, increase_percent) VALUES (?, ?, ?)', [c.name, c.code, pct]);
        addedNew = true;
      }
    }
    if (addedNew) {
      rules = await db.query('SELECT * FROM pricing_rules');
    }
    rules = rules.map(r => ({
      ...r,
      courier_increase_percent: r.courier_increase_percent !== undefined && r.courier_increase_percent !== null ? Number(r.courier_increase_percent) : 0,
      courier_locked: Number(r.courier_locked || 0) ? 1 : 0
    }));
    rules.sort((a, b) => (a.carrier_name || '').localeCompare(b.carrier_name || ''));

    const cutoff = await db.query("SELECT value FROM campaign_settings WHERE key = 'cutoff_date'");
    res.json({
      rules,
      cutoffDate: cutoff[0]?.value || '2026-09-01'
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/rules', async (req, res) => {
  try {
    const { rules, cutoffDate } = req.body;
    if (Array.isArray(rules)) {
      for (const r of rules) {
        const sql = db.dbDriver === 'postgres'
          ? 'UPDATE pricing_rules SET increase_percent = $1, fixed_markup_pence = $2, active = $3, courier_increase_percent = $4, courier_locked = $5 WHERE carrier_name = $6'
          : 'UPDATE pricing_rules SET increase_percent = ?, fixed_markup_pence = ?, active = ?, courier_increase_percent = ?, courier_locked = ? WHERE carrier_name = ?';
        await db.query(sql, [
          Number(r.increase_percent || 0),
          Math.round(Number(r.fixed_markup_pence || 0)),
          r.active ? 1 : 0,
          Number(r.courier_increase_percent || 0),
          r.courier_locked ? 1 : 0,
          r.carrier_name || r.carrier_code
        ]);
      }
    }
    if (cutoffDate) {
      const upsertSql = db.dbDriver === 'postgres'
        ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
        : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
      await db.query(upsertSql, ['cutoff_date', cutoffDate]);
    }
    await logAuditAction(req, 'PRICING_RULES_UPDATED', 'RULES', `Updated ${Array.isArray(rules) ? rules.length : 0} carrier rules${cutoffDate ? ` (cutoff ${cutoffDate})` : ''}`);
    res.json({ success: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Lock/unlock or update a single courier's incoming cost increase immediately
app.post('/api/rules/courier-cost', async (req, res) => {
  try {
    const { carrier_code, carrier_name, courier_increase_percent, courier_locked } = req.body;
    const identifier = carrier_code || carrier_name;
    const pct = parseFloat(courier_increase_percent) || 0;
    const locked = courier_locked ? 1 : 0;
    const sql = db.dbDriver === 'postgres'
      ? 'UPDATE pricing_rules SET courier_increase_percent = $1, courier_locked = $2 WHERE carrier_code = $3 OR carrier_name = $3'
      : 'UPDATE pricing_rules SET courier_increase_percent = ?, courier_locked = ? WHERE carrier_code = ?';
    await db.query(sql, [pct, locked, identifier]);
    res.json({ success: true, carrier: identifier, courier_increase_percent: pct, courier_locked: locked });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Update a single courier percentage rule (instant sync from Tab 1 or Tab 3)
app.post('/api/rules/carrier', async (req, res) => {
  try {
    const { carrier_code, carrier_name, increase_percent } = req.body;
    const identifier = carrier_code || carrier_name;
    const pct = parseFloat(increase_percent) || 0;
    const sql = db.dbDriver === 'postgres'
      ? 'UPDATE pricing_rules SET increase_percent = $1, fixed_markup_pence = $2, active = $3 WHERE carrier_code = $4'
      : 'UPDATE pricing_rules SET increase_percent = ?, fixed_markup_pence = ?, active = ? WHERE carrier_code = ?';
    await db.query(sql, [pct, 0, 1, identifier]);
    res.json({ success: true, carrier: identifier, increase_percent: pct });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Apply uniform percentage markup to all couriers instantly
app.post('/api/rules/uniform', async (req, res) => {
  try {
    const pct = parseFloat(req.body.increase_percent) || 0;
    const rules = await db.query('SELECT * FROM pricing_rules');
    for (const r of rules) {
      if (r.carrier_code === 'API TEST') continue;
      const identifier = r.carrier_code || r.carrier_name;
      const sql = db.dbDriver === 'postgres'
        ? 'UPDATE pricing_rules SET increase_percent = $1, fixed_markup_pence = $2, active = $3 WHERE carrier_code = $4'
        : 'UPDATE pricing_rules SET increase_percent = ?, fixed_markup_pence = ?, active = ? WHERE carrier_code = ?';
      await db.query(sql, [pct, 0, 1, identifier]);
    }
    res.json({ success: true, increase_percent: pct });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 5. Rates Preview & Diff Calculation
app.get('/api/rates/preview', async (req, res) => {
  try {
    const customerDcId = req.query.customer_dc_id && req.query.customer_dc_id !== 'all' ? req.query.customer_dc_id : null;
    const carrier = req.query.carrier && req.query.carrier !== 'all' ? req.query.carrier : null;
    const search = (req.query.search || '').trim().toLowerCase();

    let rates = await scheduler.calculateCustomerRates(customerDcId);

    // Auto-pull live rates from Despatch Cloud Billing API when inspecting a customer with no local cached rates
    if (customerDcId && rates.length === 0) {
      try {
        const synced = await syncCustomerRatesFromBillingApi(customerDcId);
        if (synced.count > 0) {
          rates = await scheduler.calculateCustomerRates(customerDcId);
        }
      } catch (syncErr) {
        console.warn(`[RatesPreview] Live auto-sync fallback for "${customerDcId}" failed:`, syncErr.message);
      }
    }

    if (carrier) {
      rates = rates.filter(r => r.courier_code === carrier || (r.service_name && r.service_name.toLowerCase().includes(carrier.toLowerCase())));
    }

    if (search) {
      rates = rates.filter(r =>
        (r.customer_name && r.customer_name.toLowerCase().includes(search)) ||
        (r.customer_dc_id && r.customer_dc_id.toLowerCase().includes(search)) ||
        (r.service_name && r.service_name.toLowerCase().includes(search))
      );
    }

    let totalOldPence = 0;
    let totalNewPence = 0;
    let exemptCount = 0;
    const uniqueCustomers = new Set();

    for (const r of rates) {
      totalOldPence += r.old_price;
      totalNewPence += r.new_price;
      uniqueCustomers.add(r.customer_dc_id);
      if (r.is_exempt) exemptCount++;
    }

    const totalDiffPence = totalNewPence - totalOldPence;
    const avgPct = totalOldPence > 0 ? ((totalDiffPence / totalOldPence) * 100).toFixed(2) : '0.00';

    const limitParam = req.query.limit !== undefined ? Math.max(1, Number(req.query.limit)) : null;
    const offsetParam = req.query.offset !== undefined ? Math.max(0, Number(req.query.offset)) : 0;
    const returnedRates = limitParam !== null
      ? rates.slice(offsetParam, offsetParam + limitParam)
      : ((customerDcId || search) ? rates : rates.slice(0, 500));

    res.json({
      summary: {
        totalCustomers: uniqueCustomers.size,
        totalRates: rates.length,
        exemptRates: exemptCount,
        totalOldCost: (totalOldPence / 100).toFixed(2),
        totalNewCost: (totalNewPence / 100).toFixed(2),
        totalDifference: (totalDiffPence / 100).toFixed(2),
        averageIncreasePercent: avgPct
      },
      rates: returnedRates,
      totalCount: rates.length,
      limit: limitParam,
      offset: offsetParam,
      returnedCount: returnedRates.length
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 6. Sandbox Testing Lab
app.post('/api/sandbox/create-customer', async (req, res) => {
  try {
    const rawName = (req.body.name || 'test Jan').trim();
    const rawDcId = (req.body.dc_id || rawName).trim();

    let result;
    let alreadyExists = false;

    try {
      result = await billingApi.createCustomer({
        ...req.body,
        name: rawName,
        dc_id: rawDcId
      });
    } catch (err) {
      const errMsg = (err.data && typeof err.data === 'object' && err.data.error) || err.message || '';
      if (errMsg.toLowerCase().includes('already been registered')) {
        alreadyExists = true;
        result = { success: true, message: `Customer "${rawName}" is already registered in Billing API and ready to test!`, alreadyExists: true };
      } else {
        throw err;
      }
    }

    // Upsert into local database so customer is active and available immediately
    const upsertCustSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO customers (dc_id, name, email, created_at, is_inactive_excluded, is_exempt) VALUES ($1, $2, $3, $4, 0, 0) ON CONFLICT (dc_id) DO UPDATE SET name = EXCLUDED.name, is_inactive_excluded = 0'
      : 'INSERT OR REPLACE INTO customers (dc_id, name, email, created_at, is_inactive_excluded, is_exempt) VALUES (?, ?, ?, ?, 0, 0)';
    await db.query(upsertCustSql, [rawDcId, rawName, req.body.email || 'testing@despatchcloud.com', new Date().toISOString()]);

    // Pull live rates for this customer from Billing API immediately
    try {
      await syncCustomerRatesFromBillingApi(rawDcId);
    } catch (syncErr) {
      console.warn(`[Sandbox] Live rate sync for "${rawDcId}" warning:`, syncErr.message);
    }
    await ensureRatesForCustomers([{ dc_id: rawDcId, name: rawName }]);

    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['SANDBOX_CREATE_CUSTOMER', rawDcId, JSON.stringify(result), 'SUCCESS', new Date().toISOString()]
    );

    res.json({ success: true, customer_dc_id: rawDcId, name: rawName, alreadyExists, result });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message, data: err.data });
  }
});

async function handleSandboxPushRates(req, res) {
  let pricesToPush = req.body.prices;
  const testDcId = (req.body.customer_dc_id || 'test Jan').trim();
  try {
    const isTestCustomer = testDcId.toLowerCase().includes('test');
    
    // Safety lock enforcement: only sandbox test accounts can be pushed if locked
    const lockRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'safety_lock'");
    const isLocked = !lockRow[0] || lockRow[0].value !== 'UNLOCKED';
    if (isLocked && !isTestCustomer) {
      return res.status(403).json({
        error: `Deployment Blocked: System Safety Lock is ACTIVE (LOCKED). Live price updates to customer "${testDcId}" cannot occur while the safety lock is engaged. Please unlock the system first.`
      });
    }

    if (pricesToPush && Array.isArray(pricesToPush)) {
      pricesToPush = pricesToPush.map(p => ({
        service_id: Number(p.service_id),
        zone_id: Number(p.zone_id),
        weight_class_id: Number(p.weight_class_id),
        price: Math.round(Number(p.price)),
        sub_price: (p.sub_price !== null && p.sub_price !== undefined && !isNaN(p.sub_price)) ? Math.round(Number(p.sub_price)) : null
      }));
    }

    if (!pricesToPush || !Array.isArray(pricesToPush) || pricesToPush.length === 0) {
      // Calculate rates for this customer from our rules engine
      let calculated = await scheduler.calculateCustomerRates(testDcId);
      if (calculated.length === 0) {
        // Ensure customer exists and has sample rates seeded if none exist
        const custs = await db.query('SELECT * FROM customers WHERE dc_id = ?', [testDcId]);
        if (custs.length === 0) {
          const insertSql = db.dbDriver === 'postgres'
            ? 'INSERT INTO customers (dc_id, name, created_at, is_inactive_excluded, is_exempt) VALUES ($1, $2, $3, 0, 0) ON CONFLICT (dc_id) DO NOTHING'
            : 'INSERT OR IGNORE INTO customers (dc_id, name, created_at, is_inactive_excluded, is_exempt) VALUES (?, ?, ?, 0, 0)';
          await db.query(insertSql, [testDcId, testDcId, new Date().toISOString()]);
        }
        await ensureRatesForCustomers([{ dc_id: testDcId, name: testDcId }]);
        calculated = await scheduler.calculateCustomerRates(testDcId);
      }

      pricesToPush = calculated.map(r => ({
        service_id: Number(r.service_id),
        zone_id: Number(r.zone_id),
        weight_class_id: Number(r.weight_class_id),
        price: Math.round(Number(r.new_price)),
        sub_price: (r.new_sub_price !== null && r.new_sub_price !== undefined && !isNaN(r.new_sub_price)) ? Math.round(Number(r.new_sub_price)) : null
      }));
    }

    const result = await billingApi.updateCustomerPrices(testDcId, pricesToPush);
    const auditDetails = JSON.stringify({
      count: pricesToPush.length,
      payload: pricesToPush,
      response: result
    });
    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['PRICE_PUSH', testDcId, auditDetails, 'SUCCESS', new Date().toISOString()]
    );
    await db.query(
      'UPDATE customers SET last_pushed_at = ?, last_pushed_status = ? WHERE dc_id = ?',
      [new Date().toISOString(), 'success', testDcId]
    );
    res.json({ success: true, customer_dc_id: testDcId, ratesUpdated: pricesToPush.length, pricesSent: pricesToPush, result });
  } catch (err) {
    const errorDetails = JSON.stringify({
      count: pricesToPush ? pricesToPush.length : 0,
      payload: pricesToPush || [],
      error: err.message,
      data: err.data
    });
    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['PRICE_PUSH_FAILED', testDcId, errorDetails, 'FAILED', new Date().toISOString()]
    );
    await db.query(
      'UPDATE customers SET last_pushed_at = ?, last_pushed_status = ? WHERE dc_id = ?',
      [new Date().toISOString(), 'failed', testDcId]
    );
    res.status(err.status || 500).json({ error: err.message, data: err.data });
  }
}

app.post('/api/sandbox/push-rates', handleSandboxPushRates);
app.post('/api/sandbox/test-price-update', handleSandboxPushRates);

// Staging & Safety Lock Management Endpoints
app.get('/api/staging/status', async (req, res) => {
  try {
    const lockRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'safety_lock'");
    const statusRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'staging_status'");
    const stagedAtRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'staged_at'");

    const safetyLock = lockRow[0]?.value || 'LOCKED';
    const stagingStatus = statusRow[0]?.value || 'IDLE';
    const stagedAt = stagedAtRow[0]?.value || null;

    const stagedRates = await db.query('SELECT * FROM staged_rates');
    const uniqueCusts = new Set(stagedRates.map(r => r.customer_dc_id));
    const exemptRates = stagedRates.filter(r => r.is_exempt);

    let totalOld = 0, totalNew = 0;
    for (const r of stagedRates) {
      totalOld += (r.current_price || r.old_price || 0);
      totalNew += (r.staged_price || r.new_price || 0);
    }
    const totalDiff = totalNew - totalOld;
    const avgPct = totalOld > 0 ? ((totalDiff / totalOld) * 100).toFixed(2) : '0.00';

    res.json({
      safetyLock,
      stagingStatus,
      stagedAt,
      isLocked: safetyLock !== 'UNLOCKED',
      summary: {
        totalCustomers: uniqueCusts.size,
        totalRates: stagedRates.length,
        exemptRates: exemptRates.length,
        totalOldCost: (totalOld / 100).toFixed(2),
        totalNewCost: (totalNew / 100).toFixed(2),
        totalDifference: (totalDiff / 100).toFixed(2),
        averageIncreasePercent: avgPct
      }
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/staging/lock', async (req, res) => {
  try {
    const isLocked = req.body.locked === true || req.body.locked === 'true' || req.body.lock === 'LOCKED' || req.body.action === 'lock';
    const newLockState = isLocked ? 'LOCKED' : 'UNLOCKED';
    const upsertSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
      : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';

    await db.query(upsertSql, ['safety_lock', newLockState]);
    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['SAFETY_LOCK_TOGGLED', 'SYSTEM', `Lock set to ${newLockState}`, newLockState, new Date().toISOString()]
    );
    res.json({ success: true, safetyLock: newLockState, isLocked: newLockState !== 'UNLOCKED' });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/staging/generate', async (req, res) => {
  try {
    const calculated = await scheduler.calculateCustomerRates();
    await db.query('DELETE FROM staged_rates');

    const stagedList = calculated.map(r => ({
      customer_dc_id: r.customer_dc_id,
      customer_name: r.customer_name,
      service_id: r.service_id,
      service_name: r.service_name,
      courier_code: r.courier_code,
      zone_id: r.zone_id,
      zone_name: r.zone_name,
      weight_class_id: r.weight_class_id,
      weight_band: r.weight_band,
      current_price: r.old_price,
      staged_price: r.new_price,
      diff_pence: r.diff_pence,
      current_sub_price: r.old_sub_price,
      staged_sub_price: r.new_sub_price,
      diff_sub_pence: r.diff_sub_pence,
      applied_percent: r.applied_percent,
      is_exempt: r.is_exempt ? 1 : 0,
      exemption_reason: r.exemption_reason || null
    }));

    if (db.dbDriver === 'json-store') {
      await db.query('INSERT INTO staged_rates', [stagedList]);
    } else {
      for (const r of stagedList) {
        await db.query(
          'INSERT INTO staged_rates (customer_dc_id, customer_name, service_id, service_name, courier_code, zone_id, zone_name, weight_class_id, weight_band, current_price, staged_price, diff_pence, current_sub_price, staged_sub_price, diff_sub_pence, applied_percent, is_exempt, exemption_reason) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, $13, $14, $15, $16, $17, $18)',
          [r.customer_dc_id, r.customer_name, r.service_id, r.service_name, r.courier_code, r.zone_id, r.zone_name, r.weight_class_id, r.weight_band, r.current_price, r.staged_price, r.diff_pence, r.current_sub_price, r.staged_sub_price, r.diff_sub_pence, r.applied_percent, r.is_exempt, r.exemption_reason]
        );
      }
    }

    const stagedAt = new Date().toISOString();
    const upsertSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
      : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';

    await db.query(upsertSql, ['staging_status', 'STAGED']);
    await db.query(upsertSql, ['staged_at', stagedAt]);

    const uniqueCusts = new Set(stagedList.map(r => r.customer_dc_id));
    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['STAGING_GENERATED', 'SYSTEM', `Staged ${uniqueCusts.size} customers across ${stagedList.length} rates`, 'STAGED', stagedAt]
    );

    res.json({
      success: true,
      stagingStatus: 'STAGED',
      stagedAt,
      totalCustomers: uniqueCusts.size,
      totalRates: stagedList.length
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/staging/discard', async (req, res) => {
  try {
    await db.query('DELETE FROM staged_rates');
    const upsertSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
      : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
    await db.query(upsertSql, ['staging_status', 'IDLE']);
    await db.query(upsertSql, ['staged_at', '']);
    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['STAGING_DISCARDED', 'SYSTEM', 'Staged proposals discarded', 'IDLE', new Date().toISOString()]
    );
    res.json({ success: true, stagingStatus: 'IDLE' });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/staging/customer-rates', async (req, res) => {
  try {
    const dcId = req.query.customer_dc_id;
    if (!dcId) return res.status(400).json({ error: 'customer_dc_id required' });

    let staged = await db.query('SELECT * FROM staged_rates WHERE customer_dc_id = ?', [dcId]);
    if (staged.length === 0) {
      const calculated = await scheduler.calculateCustomerRates(dcId);
      staged = calculated.map(r => ({
        customer_dc_id: r.customer_dc_id,
        customer_name: r.customer_name,
        service_id: r.service_id,
        service_name: r.service_name,
        courier_code: r.courier_code,
        zone_id: r.zone_id,
        zone_name: r.zone_name,
        weight_class_id: r.weight_class_id,
        weight_band: r.weight_band,
        current_price: r.old_price,
        staged_price: r.new_price,
        diff_pence: r.diff_pence,
        current_sub_price: r.old_sub_price,
        staged_sub_price: r.new_sub_price,
        diff_sub_pence: r.diff_sub_pence,
        applied_percent: r.applied_percent,
        is_exempt: r.is_exempt ? 1 : 0,
        exemption_reason: r.exemption_reason || null
      }));
    }
    res.json({ customer_dc_id: dcId, rates: staged });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/staging/release', async (req, res) => {
  try {
    const lockRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'safety_lock'");
    const isLocked = !lockRow[0] || lockRow[0].value !== 'UNLOCKED';
    if (isLocked) {
      return res.status(403).json({
        error: 'Deployment Blocked: System Safety Lock is ACTIVE (LOCKED). You must explicitly unlock the system before any live rate changes can occur.'
      });
    }

    const statusRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'staging_status'");
    if (statusRow[0]?.value !== 'STAGED') {
      return res.status(400).json({
        error: 'No rates currently staged. Please stage rates for review first.'
      });
    }

    const result = await scheduler.executeCampaign('STAGED_RELEASE');

    // Automatically re-lock system for safety
    const upsertSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
      : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
    await db.query(upsertSql, ['safety_lock', 'LOCKED']);
    await db.query(upsertSql, ['staging_status', 'DEPLOYED']);

    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['SAFETY_LOCK_AUTO_RELOCKED', 'SYSTEM', 'System automatically re-locked following rate deployment', 'LOCKED', new Date().toISOString()]
    );

    res.json({ success: true, message: 'Staged rates deployed successfully to Despatch Cloud Billing API. System re-locked.', result });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 7. Execution & Scheduling
app.post('/api/campaign/arm', async (req, res) => {
  try {
    const { scheduledDate } = req.body;
    const target = scheduledDate || '2027-01-01T00:01:00Z';
    const upsertSql = db.dbDriver === 'postgres'
      ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
      : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';

    await db.query(upsertSql, ['campaign_status', 'ARMED']);
    await db.query(upsertSql, ['scheduled_date', target]);

    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      ['CAMPAIGN_ARMED', 'SYSTEM', `Target Date: ${target}`, 'ARMED', new Date().toISOString()]
    );

    res.json({ success: true, status: 'ARMED', scheduledDate: target });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/campaign/run-now', async (req, res) => {
  try {
    if (scheduler.isRunning) {
      return res.status(409).json({ error: 'Campaign is already running.' });
    }
    // Fire asynchronously in background
    scheduler.executeCampaign('MANUAL_RUN_BUTTON').catch(err => {
      console.error('[Manual Run] Background failure:', err);
    });
    res.json({ success: true, message: 'Execution initiated in background.' });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/campaign/progress', (req, res) => {
  res.json(scheduler.progress);
});

// 8. Audit Logs
app.get('/api/audit-logs', async (req, res) => {
  try {
    const logs = await db.query('SELECT * FROM audit_logs ORDER BY id DESC LIMIT 50');
    res.json(logs);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 9. Export CSV
app.get('/api/export-csv', async (req, res) => {
  try {
    const rates = await scheduler.calculateCustomerRates();
    const headers = [
      'Customer DC ID', 'Customer Name', 'Carrier', 'Service Name', 'Zone', 'Weight Band',
      '1st Box Live (£)', '1st Box Future (£)', '1st Box Diff (£)',
      'Sub Box Live (£)', 'Sub Box Future (£)', 'Sub Box Diff (£)',
      'Increase %', 'Exempt Reason'
    ];
    const rows = rates.map(r => {
      const hasSub = r.old_sub_price !== null && r.old_sub_price !== undefined && Number(r.old_sub_price) > 0;
      return [
        `"${r.customer_dc_id}"`,
        `"${r.customer_name}"`,
        `"${r.courier_code}"`,
        `"${r.service_name}"`,
        `"${r.zone_name}"`,
        `"${r.weight_band}"`,
        (r.old_price / 100).toFixed(2),
        (r.new_price / 100).toFixed(2),
        (r.diff_pence / 100).toFixed(2),
        hasSub ? (r.old_sub_price / 100).toFixed(2) : '—',
        hasSub ? (r.new_sub_price / 100).toFixed(2) : '—',
        hasSub ? (r.diff_sub_pence / 100).toFixed(2) : '—',
        r.applied_percent + '%',
        `"${r.exemption_reason || 'Eligible'}"`
      ];
    });

    const csvContent = [headers.join(','), ...rows.map(e => e.join(','))].join('\n');
    res.setHeader('Content-Type', 'text/csv');
    res.setHeader('Content-Disposition', 'attachment; filename="january_pricing_increase_diff.csv"');
    res.send(csvContent);
  } catch (err) {
    res.status(500).send('Failed to generate CSV: ' + err.message);
  }
});

// 10. Live Rate Sync Endpoints
async function syncCustomerRatesFromBillingApi(dcId) {
  const couriers = await db.query('SELECT * FROM couriers');
  const services = await db.query('SELECT * FROM courier_services');
  const courierMap = new Map();
  couriers.forEach(c => courierMap.set(Number(c.id), c.code));
  const serviceToCourier = new Map();
  services.forEach(s => serviceToCourier.set(Number(s.id), courierMap.get(Number(s.courier_id)) || 'UNKNOWN'));

  const liveRes = await billingApi.getCustomerPrices(dcId);
  const list = Array.isArray(liveRes) ? liveRes : (liveRes?.prices || liveRes?.data || []);

  const mapped = list.map(p => {
    const courierCode = serviceToCourier.get(Number(p.service_id)) || p.courier_code || 'OTHER';
    const hasSub = p.sub_price !== null && p.sub_price !== undefined && p.sub_price !== '';
    return {
      customer_dc_id: dcId,
      courier_code: courierCode,
      service_id: Number(p.service_id),
      service_name: p.service_name || '',
      zone_id: Number(p.zone_id),
      zone_name: p.zone_name || '',
      weight_class_id: Number(p.weight_class_id),
      weight_band: p.weight_class_name || p.weight_band || '',
      current_price_pence: Math.round(Number(p.price || 0)),
      current_sub_price_pence: hasSub ? Math.round(Number(p.sub_price)) : null
    };
  });

  if (mapped.length > 0) {
    await db.replaceCustomerRates(dcId, mapped);
  }
  return { count: mapped.length, rates: mapped };
}

app.post('/api/customers/:dcId/sync-rates', async (req, res) => {
  try {
    const { dcId } = req.params;
    const synced = await syncCustomerRatesFromBillingApi(dcId);
    const calculated = await scheduler.calculateCustomerRates(dcId);
    res.json({ success: true, count: synced.count, rates: calculated });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/rates/sync-live-billing', async (req, res) => {
  try {
    const { syncAllCustomerPrices } = require('../scripts/sync_live_rates');
    const result = await syncAllCustomerPrices();
    db.reloadStore();
    res.json({ success: true, result });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 11. Read-Only 2027 Customer Rate Card Generator (Zero writes to Billing API)
const RATE_CARD_BUILDERS = {
  dpd: {
    build: buildDpdRateCardData,
    toDocx: generateDpdRateCardDocxBuffer,
    toPdf: generateDpdRateCardPdfBuffer,
    prefix: 'Moov_Parcel_DPD_Rate_Sheet'
  },
  dhl: {
    build: buildDhlRateCardData,
    toDocx: generateDhlRateCardDocxBuffer,
    toPdf: generateDhlRateCardPdfBuffer,
    prefix: 'Moov_Parcel_DHL_Rate_Sheet'
  },
  inpost: {
    build: buildInpostRateCardData,
    toDocx: generateInpostRateCardDocxBuffer,
    toPdf: generateInpostRateCardPdfBuffer,
    prefix: 'Moov_Parcel_InPost_Rate_Sheet'
  },
  yodc2c: {
    build: buildYodelC2cRateCardData,
    toDocx: generateYodelC2cRateCardDocxBuffer,
    toPdf: generateYodelC2cRateCardPdfBuffer,
    prefix: 'Moov_Parcel_Yodel_C2C_Rate_Sheet'
  },
  dpddrop: {
    build: buildDpdDropRateCardData,
    toDocx: generateDpdDropRateCardDocxBuffer,
    toPdf: generateDpdDropRateCardPdfBuffer,
    prefix: 'Moov_Parcel_DPD_Parcelshop_Rate_Sheet'
  },
  yodel: {
    build: buildYodelRateCardData,
    toDocx: generateYodelRateCardDocxBuffer,
    toPdf: generateYodelRateCardPdfBuffer,
    prefix: 'Moov_Parcel_Yodel_Domestic_Rate_Sheet'
  }
};

async function resolveRateCardForCustomer(carrier, dcId, opts = {}) {
  const engine = RATE_CARD_BUILDERS[(carrier || 'dpd').toLowerCase()];
  if (!engine) throw new Error(`Unsupported rate card carrier: ${carrier}`);

  const custRows = await db.query('SELECT * FROM customers WHERE dc_id = ?', [dcId]);
  const customer = custRows[0] || { dc_id: dcId, name: dcId };

  let calculated = await scheduler.calculateCustomerRates(dcId);
  if (calculated.length === 0) {
    try {
      const synced = await syncCustomerRatesFromBillingApi(dcId);
      if (synced.count > 0) {
        calculated = await scheduler.calculateCustomerRates(dcId);
      }
    } catch (e) {
      console.warn(`[RateCard] Read-only fetch warning for "${dcId}":`, e.message);
    }
  }

  const card = engine.build({
    customer,
    calculatedRates: calculated,
    overridePct: opts.overridePct,
    mode: opts.mode || 'drivers_only',
    year: opts.year || 2027,
    priceOverridesPence: opts.priceOverridesPence || {}
  });

  // Read-only live Fuel Surcharge lookup via Billing API + Fuel Surcharge Groups
  const liveFuelData = await fetchCustomerLiveFuelSurcharges(dcId);
  const cKey = (carrier || 'dpd').toLowerCase();
  const targetSurcharges = Array.isArray(card.surcharges)
    ? (card.surcharges = card.surcharges.map(x => ({ ...x })))
    : (card.sheet && Array.isArray(card.sheet.surcharges) ? (card.sheet.surcharges = card.sheet.surcharges.map(x => ({ ...x }))) : null);

  if (targetSurcharges) {
    const fuelRow = targetSurcharges.find(x => (x.label || '').toLowerCase() === 'fuel surcharge');
    if (fuelRow) {
      const resolved = resolveFuelSurchargeDisplay({
        carrier: cKey,
        liveFuelData,
        fuelOverridePct: opts.fuelOverridePct,
        defaultPctLabel: fuelRow.value
      });
      fuelRow.value = resolved.value;
      card.fuel_surcharge_meta = resolved;
    }
  }

  return card;
}

function extractRateCardParams(req) {
  const src = req.method === 'POST' ? (req.body || {}) : (req.query || {});
  const overridePct = src.override_pct !== undefined && src.override_pct !== '' && src.override_pct !== null
    ? parseFloat(src.override_pct)
    : null;
  const fuelOverridePct = src.fuel_override_pct !== undefined && src.fuel_override_pct !== '' && src.fuel_override_pct !== null
    ? parseFloat(src.fuel_override_pct)
    : null;
  return {
    overridePct,
    fuelOverridePct,
    mode: src.mode || 'drivers_only',
    year: src.year ? Number(src.year) : 2027,
    priceOverridesPence: src.price_overrides_pence || {}
  };
}

// 11b. Fuel Surcharge Groups & Live Read-Only Billing API Pull
app.get('/api/fuel-groups', async (req, res) => {
  try {
    res.json(await getFuelGroupsConfig());
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/fuel-groups', async (req, res) => {
  try {
    const updated = await saveFuelGroupsConfig(req.body?.service_groups || {});
    await logAuditAction(req, 'FUEL_GROUPS_UPDATED', 'FUEL_GROUPS', 'Updated service-to-fuel-group assignments');
    res.json(updated);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/fuel-surcharges/live/:dcId', async (req, res) => {
  try {
    const data = await fetchCustomerLiveFuelSurcharges(req.params.dcId);
    res.json(data);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/rate-card-carriers/:dcId', async (req, res) => {
  try {
    const { dcId } = req.params;
    let rows = await db.query('SELECT * FROM customer_rates WHERE customer_dc_id = ?', [dcId]);
    if (rows.length === 0) {
      try {
        const synced = await syncCustomerRatesFromBillingApi(dcId);
        if (synced.count > 0) {
          rows = await db.query('SELECT * FROM customer_rates WHERE customer_dc_id = ?', [dcId]);
        }
      } catch (e) {}
    }

    const available = [];
    const hasDpdDom = rows.some(r => (r.courier_code || '').toUpperCase() === 'DPD' && !(r.service_name || '').toLowerCase().includes('drop'));
    const hasDpdDrop = rows.some(r => (r.courier_code || '').toUpperCase() === 'DPD' && (r.service_name || '').toLowerCase().includes('drop'));
    const hasDhl = rows.some(r => (r.courier_code || '').toUpperCase() === 'DHL');
    const hasInpost = rows.some(r => (r.courier_code || '').toUpperCase() === 'INPOST');
    const hasYod = rows.some(r => (r.courier_code || '').toUpperCase() === 'YODC2C');
    const hasYodelDom = rows.some(isYodelDomesticRate);

    if (hasDpdDom) available.push({ key: 'dpd', label: 'DPD Domestic' });
    if (hasDpdDrop) available.push({ key: 'dpddrop', label: 'DPD Drop to Shop (Parcelshop)' });
    if (hasDhl) available.push({ key: 'dhl', label: 'DHL Domestic' });
    if (hasInpost) available.push({ key: 'inpost', label: 'InPost Domestic' });
    if (hasYod) available.push({ key: 'yodc2c', label: 'Yodel C2C (Parcelshop)' });
    if (hasYodelDom) available.push({ key: 'yodel', label: 'Yodel Domestic (Xpect)' });

    res.json({ dc_id: dcId, carriers: available });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/rate-card/:carrier/:dcId', async (req, res) => {
  try {
    const { carrier, dcId } = req.params;
    const card = await resolveRateCardForCustomer(carrier, dcId, extractRateCardParams(req));
    res.json(card);
  } catch (err) {
    res.status(err.message.includes('Unsupported') ? 404 : 500).json({ error: err.message });
  }
});

async function handleRateCardExport(req, res, format) {
  try {
    const { carrier, dcId } = req.params;
    const engine = RATE_CARD_BUILDERS[(carrier || 'dpd').toLowerCase()];
    if (!engine) return res.status(404).json({ error: `Unsupported rate card carrier: ${carrier}` });

    const card = await resolveRateCardForCustomer(carrier, dcId, extractRateCardParams(req));
    const buffer = format === 'pdf' ? await engine.toPdf(card) : await engine.toDocx(card);
    const safeCust = (card.customer.name || dcId).replace(/[^a-zA-Z0-9_-]+/g, '_').replace(/^_+|_+$/g, '');
    const ext = format === 'pdf' ? 'pdf' : 'docx';
    const mime = format === 'pdf'
      ? 'application/pdf'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

    res.setHeader('Content-Type', mime);
    res.setHeader('Content-Disposition', `attachment; filename="${engine.prefix}_${card.year}_${safeCust}.${ext}"`);
    res.send(buffer);
  } catch (err) {
    console.error(`[RateCard ${format.toUpperCase()}] Error:`, err);
    res.status(500).json({ error: err.message });
  }
}

app.get('/api/rate-card/:carrier/:dcId/docx', (req, res) => handleRateCardExport(req, res, 'docx'));
app.post('/api/rate-card/:carrier/:dcId/docx', (req, res) => handleRateCardExport(req, res, 'docx'));
app.get('/api/rate-card/:carrier/:dcId/pdf', (req, res) => handleRateCardExport(req, res, 'pdf'));
app.post('/api/rate-card/:carrier/:dcId/pdf', (req, res) => handleRateCardExport(req, res, 'pdf'));

app.post('/api/db/migrate-to-postgres', async (req, res) => {
  try {
    if (db.dbDriver !== 'postgres') {
      return res.status(400).json({
        error: 'DATABASE_URL is not set on this service. Please add the DATABASE_URL variable in Railway first.',
        currentDriver: db.dbDriver
      });
    }
    await db.initDb();
    const custs = await db.query('SELECT count(*) as count FROM customers');
    const rates = await db.query('SELECT count(*) as count FROM customer_rates');
    res.json({
      success: true,
      message: 'PostgreSQL database initialized and populated.',
      customers: custs[0]?.count,
      rates: rates[0]?.count
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

async function auditCustomerInvoices(customers) {
  console.log(`[InvoiceGate] Auditing 12-month invoice activity for ${customers.length} customers...`);
  const now = Date.now();
  const twelveMonthsAgo = now - (365 * 24 * 3600 * 1000);

  const chunkSize = 10;
  let activeCount = 0;
  let excludedCount = 0;

  for (let i = 0; i < customers.length; i += chunkSize) {
    const chunk = customers.slice(i, i + chunkSize);
    await Promise.all(chunk.map(async c => {
      let lastInvDate = null;
      let totalInvs = 0;
      let isExcluded = 1;

      // Rule 1: All customers with DC ID starting with HOF are excluded
      const isHof = (c.dc_id || '').toUpperCase().startsWith('HOF');
      const isTest = (c.dc_id || '').toLowerCase().includes('test') || (c.name || '').toLowerCase().includes('test');

      if (isTest) {
        isExcluded = 0;
      } else if (!isHof) {
        try {
          const invRes = await billingApi.getCustomerInvoices(c.dc_id);
          const invs = invRes.data || (Array.isArray(invRes) ? invRes : []);
          totalInvs = invs.length;

          // Rule 2: Invoices must have total > 0 or subtotal > 0 (ignore £0 automated ledger dummies)
          const billedInvs = invs.filter(inv => {
            const tot = Number(inv.total || 0);
            const sub = Number(inv.subtotal || 0);
            return tot > 0 || sub > 0;
          });

          if (billedInvs.length > 0) {
            const last = billedInvs[billedInvs.length - 1];
            lastInvDate = last.generation_date || last.created_at || null;
            const lastTime = lastInvDate ? new Date(lastInvDate).getTime() : 0;
            if (lastTime >= twelveMonthsAgo) {
              isExcluded = 0;
            }
          }
        } catch (e) {
          isExcluded = 1;
        }
      }

      if (isExcluded === 0) activeCount++;
      else excludedCount++;

      const updateSql = db.dbDriver === 'postgres'
        ? 'UPDATE customers SET last_invoice_date = $1, total_invoices = $2, is_inactive_excluded = $3 WHERE dc_id = $4'
        : 'UPDATE customers SET last_invoice_date = ?, total_invoices = ?, is_inactive_excluded = ? WHERE dc_id = ?';
      await db.query(updateSql, [lastInvDate, totalInvs, isExcluded, c.dc_id]);
    }));
  }

  console.log(`[InvoiceGate] Audit complete: ${activeCount} active, ${excludedCount} excluded (>12m no non-zero invoice or HOF).`);
  return { activeCount, excludedCount, total: customers.length };
}

async function ensureRatesForCustomers(customers) {
  const existing = await db.query('SELECT count(*) as count FROM customer_rates');
  const count = Number(existing[0]?.count || 0);
  if (count === 0 && db.dbDriver === 'json-store') {
    console.log('[RateShift] Customer rates empty. Ingesting from prices.csv...');
    const { ingestPrices } = require('../scripts/ingest_prices');
    await ingestPrices();
    db.reloadStore();
  }
}

// 12. Potential Leavers (>=30 days without non-zero invoice) & Local Record Deletion
async function getDeletedCustomersSet() {
  try {
    const rows = await db.query("SELECT value FROM campaign_settings WHERE key = 'deleted_customers'");
    if (rows && rows[0] && rows[0].value) return new Set(JSON.parse(rows[0].value));
  } catch (e) {}
  return new Set();
}

async function addDeletedCustomers(dcIds) {
  const set = await getDeletedCustomersSet();
  for (const id of dcIds) {
    if (id) set.add(id);
  }
  const sql = db.dbDriver === 'postgres'
    ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
    : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
  await db.query(sql, ['deleted_customers', JSON.stringify([...set])]);
}

async function getLeaverMarksMap() {
  try {
    const rows = await db.query("SELECT value FROM campaign_settings WHERE key = 'leaver_marks'");
    if (rows && rows[0] && rows[0].value) return JSON.parse(rows[0].value);
  } catch (e) {}
  return {};
}

async function saveLeaverMarksMap(map) {
  const sql = db.dbDriver === 'postgres'
    ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
    : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
  await db.query(sql, ['leaver_marks', JSON.stringify(map || {})]);
}

app.get('/api/customers/potential-leavers', async (req, res) => {
  try {
    const days = Math.max(1, Number(req.query.days || 30));
    const refresh = req.query.refresh === '1' || req.query.refresh === 'true';

    let custs = await db.query('SELECT * FROM customers');
    if (refresh) {
      await auditCustomerInvoices(custs.filter(c => !c.is_inactive_excluded || c.is_inactive_excluded === 0));
      custs = await db.query('SELECT * FROM customers');
    }

    const marks = await getLeaverMarksMap();
    const cutoffMs = Date.now() - days * 24 * 60 * 60 * 1000;
    const nowMs = Date.now();

    const leavers = custs
      .filter(c => !c.is_inactive_excluded || c.is_inactive_excluded === 0)
      .filter(c => {
        if (!c.last_invoice_date) return true;
        return new Date(c.last_invoice_date).getTime() < cutoffMs;
      })
      .map(c => {
        const lastMs = c.last_invoice_date ? new Date(c.last_invoice_date).getTime() : null;
        const daysSince = lastMs ? Math.floor((nowMs - lastMs) / (24 * 60 * 60 * 1000)) : null;
        return {
          dc_id: c.dc_id,
          name: c.name || c.dc_id,
          email: c.email || '',
          last_invoice_date: c.last_invoice_date || null,
          total_invoices: Number(c.total_invoices || 0),
          days_since_invoice: daysSince,
          leaver_status: marks[c.dc_id] || 'potential'
        };
      })
      .filter(c => c.leaver_status !== 'dismissed')
      .sort((a, b) => (b.days_since_invoice ?? 99999) - (a.days_since_invoice ?? 99999));

    res.json({
      days_threshold: days,
      refreshed_from_billing_api: refresh,
      count: leavers.length,
      leavers
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/customers/:dcId/leaver-status', async (req, res) => {
  try {
    const { dcId } = req.params;
    const status = req.body?.status || 'marked';
    const marks = await getLeaverMarksMap();
    if (status === 'clear') {
      delete marks[dcId];
    } else {
      marks[dcId] = status;
    }
    await saveLeaverMarksMap(marks);
    await logAuditAction(req, 'LEAVER_STATUS_CHANGED', dcId, `Set leaver status to "${status}"`);
    res.json({ success: true, dc_id: dcId, leaver_status: marks[dcId] || 'potential' });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.delete('/api/customers/:dcId', async (req, res) => {
  try {
    const { dcId } = req.params;
    await db.deleteCustomer(dcId);
    await addDeletedCustomers([dcId]);
    const marks = await getLeaverMarksMap();
    if (marks[dcId]) {
      delete marks[dcId];
      await saveLeaverMarksMap(marks);
    }
    await logAuditAction(req, 'CUSTOMER_DELETED', dcId, `Permanently removed ${dcId} from RateShift records & sync`);
    res.json({ success: true, deleted_dc_id: dcId, permanently_ignored_on_sync: true, billing_api_mutated: false });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/customers/bulk-delete', async (req, res) => {
  try {
    const dcIds = Array.isArray(req.body?.dc_ids) ? req.body.dc_ids : [];
    const marks = await getLeaverMarksMap();
    let deletedCount = 0;
    for (const dcId of dcIds) {
      await db.deleteCustomer(dcId);
      if (marks[dcId]) delete marks[dcId];
      deletedCount++;
    }
    await addDeletedCustomers(dcIds);
    await saveLeaverMarksMap(marks);
    await logAuditAction(req, 'CUSTOMERS_BULK_DELETED', `${deletedCount}_CUSTOMERS`, `Deleted ${deletedCount} customers: ${dcIds.join(', ')}`);
    res.json({ success: true, deleted_count: deletedCount, permanently_ignored_on_sync: true, billing_api_mutated: false });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 13. Team Users, Invites & Audit Trail
app.get('/api/users', async (req, res) => {
  try {
    res.json({ users: await getTeamUsers() });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/users/invite', async (req, res) => {
  try {
    const { name, email, role } = req.body || {};
    const user = await inviteTeamUser({ name, email, role });
    const origin = `${req.protocol}://${req.get('host')}`;
    const invite_url = `${origin}/?invite=${encodeURIComponent(user.invite_token)}`;
    await logAuditAction(req, 'USER_INVITED', user.email, `Invited ${user.name} (${user.email}) as ${user.role}`);
    res.json({ success: true, user, invite_url });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.post('/api/users/accept-invite', async (req, res) => {
  try {
    const { token } = req.body || {};
    const user = await acceptTeamInvite(token);
    await logAuditAction(req, 'USER_JOINED', user.email, `${user.name} (${user.email}) accepted invite`);
    res.json({ success: true, user });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.delete('/api/users/:id', async (req, res) => {
  try {
    const removed = await removeTeamUser(req.params.id);
    await logAuditAction(req, 'USER_REMOVED', removed.email, `Removed team user ${removed.name} (${removed.email})`);
    res.json({ success: true, removed });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.get('/api/team-audit-logs', async (req, res) => {
  try {
    res.json({ logs: await getAuditLogs() });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 14. Fuel Surcharge Compliance Audit (Old vs New Customer Expected % by Group)
app.get('/api/fuel-audit/rules', async (req, res) => {
  try {
    res.json(await getFuelComplianceConfig());
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/fuel-audit/rules', async (req, res) => {
  try {
    const saved = await saveFuelComplianceConfig(req.body || {});
    await logAuditAction(req, 'FUEL_AUDIT_RULES_SAVED', 'FUEL_AUDIT', `Updated fuel compliance rules (new customer cutoff ${saved.new_customer_cutoff_date})`);
    res.json(saved);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/fuel-audit/scan', async (req, res) => {
  try {
    const config = req.body?.config || null;
    const report = await runFuelComplianceScan(config);
    await logAuditAction(req, 'FUEL_COMPLIANCE_SCAN', 'FUEL_AUDIT', `Scanned ${report.scanned_customers} customers; found ${report.total_exceptions} exceptions`);
    res.json(report);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/fuel-audit/push', async (req, res) => {
  try {
    const updates = Array.isArray(req.body?.updates) ? req.body.updates : [];
    const dryRun = Boolean(req.body?.dry_run);
    if (updates.length === 0) {
      return res.status(400).json({ error: 'No fuel surcharge updates selected.' });
    }

    const lockRow = await db.query("SELECT value FROM campaign_settings WHERE key = 'safety_lock'");
    const isLocked = !lockRow[0] || lockRow[0].value !== 'UNLOCKED';
    const hasLiveCustomer = updates.some(u => !String(u.dc_id || '').toLowerCase().includes('test'));

    if (!dryRun && isLocked && hasLiveCustomer) {
      return res.status(403).json({
        error: 'Deployment Blocked: System Safety Lock is ACTIVE (LOCKED). Please unlock the Safety Lock at the top of the dashboard before pushing live fuel surcharge changes to the Billing API.'
      });
    }

    const results = [];
    let pushedCount = 0;
    let failedCount = 0;

    for (const u of updates) {
      const dcId = String(u.dc_id || '').trim();
      const targetPct = Number(u.target_percent);
      const serviceIds = Array.isArray(u.service_ids) ? u.service_ids.map(Number).filter(n => !isNaN(n)) : [];

      if (!dcId || isNaN(targetPct) || serviceIds.length === 0) {
        failedCount++;
        results.push({ dc_id: dcId, group_key: u.group_key, ok: false, error: 'Missing dc_id, target_percent, or service_ids' });
        continue;
      }

      const payloadPrices = serviceIds.map(sid => ({
        service_id: sid,
        fuel_surcharge_percent: targetPct
      }));

      if (dryRun) {
        pushedCount++;
        results.push({ dc_id: dcId, group_key: u.group_key, target_percent: targetPct, service_count: payloadPrices.length, ok: true, dry_run: true });
        continue;
      }

      try {
        const apiRes = await billingApi.updateFuelSurcharges(dcId, payloadPrices);
        pushedCount++;
        results.push({ dc_id: dcId, group_key: u.group_key, target_percent: targetPct, service_count: payloadPrices.length, ok: true, apiRes });
        await logAuditAction(
          req,
          'FUEL_SURCHARGE_PUSHED',
          dcId,
          `Updated ${u.group_label || u.group_key} (${serviceIds.length} services) to ${targetPct}% in Billing API`
        );
      } catch (err) {
        failedCount++;
        results.push({ dc_id: dcId, group_key: u.group_key, target_percent: targetPct, ok: false, error: err.message });
        await logAuditAction(
          req,
          'FUEL_SURCHARGE_PUSH_FAILED',
          dcId,
          `Failed to update ${u.group_label || u.group_key} to ${targetPct}%: ${err.message}`,
          'FAILED'
        );
      }
    }

    res.json({
      success: failedCount === 0,
      dry_run: dryRun,
      pushed_count: pushedCount,
      failed_count: failedCount,
      results
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/rates/reload-csv', async (req, res) => {
  try {
    const { ingestPrices } = require('../scripts/ingest_prices');
    const count = await ingestPrices();
    db.reloadStore();
    res.json({ success: true, count, message: `Successfully reloaded ${count} rates from prices.csv` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Start Server
async function start() {
  await db.initDb();
  scheduler.init();

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`[RateShift] Server running on http://0.0.0.0:${PORT}`);
  });

  try {
    let custs = await db.query('SELECT * FROM customers');
    if (custs.length === 0) {
      console.log('[RateShift] Database empty. Running initial sync from Billing API...');
      syncFromBillingApi().then(res => {
        console.log(`[RateShift] Initial sync complete: ${res.customersSynced} customers loaded.`);
      }).catch(err => {
        console.warn('[RateShift] Initial auto-sync error:', err.message);
      });
    } else {
      const needsAudit = custs.some(c => 
        c.is_inactive_excluded === undefined || 
        c.is_inactive_excluded === null || 
        ((c.dc_id || '').toUpperCase().startsWith('HOF') && c.is_inactive_excluded !== 1)
      );
      if (needsAudit) {
        auditCustomerInvoices(custs).then(res => {
          console.log(`[InvoiceGate] Background audit complete: ${res.activeCount} active, ${res.excludedCount} excluded.`);
        }).catch(err => {
          console.warn('[InvoiceGate] Background audit error:', err.message);
        });
      }

      const activeCusts = custs.filter(c => c.is_inactive_excluded !== 1);
      ensureRatesForCustomers(activeCusts.length > 0 ? activeCusts : custs).then(() => {
        console.log(`[RateShift] Rate cards verified/seeded across ${custs.length} customers.`);
      }).catch(err => {
        console.warn('[RateShift] ensureRatesForCustomers error:', err.message);
      });
    }
  } catch (e) {
    console.warn('[RateShift] Initial rate verification warning:', e.message);
  }
}

start().catch(err => {
  console.error('[Fatal] Server failed to start:', err);
  process.exit(1);
});
