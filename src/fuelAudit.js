const db = require('./db');
const { FUEL_GROUPS, fetchCustomerLiveFuelSurcharges } = require('./fuelGroups');

function buildDefaultFuelComplianceConfig() {
  const rules = {};
  for (const g of FUEL_GROUPS) {
    const isDpdOrDhl = g.key === 'dpd_domestic' || g.key === 'dpd_dropoff' || g.key === 'dhl_domestic';
    rules[g.key] = {
      enabled: isDpdOrDhl,
      old_expected_pct: isDpdOrDhl ? 7.9 : null,
      new_expected_pct: isDpdOrDhl ? 9.5 : null,
      min_threshold_pct: null
    };
  }
  return {
    new_customer_cutoff_date: '2026-01-01',
    rules,
    updated_at: null
  };
}

async function getFuelComplianceConfig() {
  const defaults = buildDefaultFuelComplianceConfig();
  try {
    const rows = await db.query("SELECT value FROM campaign_settings WHERE key = 'fuel_compliance_rules'");
    if (rows && rows[0] && rows[0].value) {
      const parsed = JSON.parse(rows[0].value);
      return {
        new_customer_cutoff_date: parsed.new_customer_cutoff_date || defaults.new_customer_cutoff_date,
        rules: { ...defaults.rules, ...(parsed.rules || {}) },
        updated_at: parsed.updated_at || null
      };
    }
  } catch (e) {}
  return defaults;
}

async function saveFuelComplianceConfig(payload) {
  const current = await getFuelComplianceConfig();
  const next = {
    new_customer_cutoff_date: payload.new_customer_cutoff_date || current.new_customer_cutoff_date,
    rules: { ...current.rules, ...(payload.rules || {}) },
    updated_at: new Date().toISOString()
  };

  const sql = db.dbDriver === 'postgres'
    ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
    : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
  await db.query(sql, ['fuel_compliance_rules', JSON.stringify(next)]);
  return next;
}

/**
 * Read-only scan of all active customers' live Billing API fuel surcharges
 * against configured Old vs New customer expected % and minimum thresholds.
 */
async function runFuelComplianceScan(overrideConfig = null) {
  const config = overrideConfig || (await getFuelComplianceConfig());
  const cutoffMs = new Date(config.new_customer_cutoff_date || '2026-01-01').getTime();

  const allCusts = await db.query('SELECT * FROM customers');
  const activeCusts = allCusts.filter(c => !c.is_inactive_excluded || c.is_inactive_excluded === 0);

  const enabledGroups = FUEL_GROUPS.filter(g => config.rules[g.key]?.enabled);
  const exceptions = [];
  let scannedCount = 0;

  const batchSize = 6;
  for (let i = 0; i < activeCusts.length; i += batchSize) {
    const batch = activeCusts.slice(i, i + batchSize);
    await Promise.all(
      batch.map(async cust => {
        const live = await fetchCustomerLiveFuelSurcharges(cust.dc_id);
        scannedCount++;

        const createdMs = cust.created_at ? new Date(cust.created_at).getTime() : 0;
        const isNew = createdMs >= cutoffMs;
        const segment = isNew ? 'New' : 'Old';

        for (const g of enabledGroups) {
          const rule = config.rules[g.key];
          const groupData = live.by_group?.[g.key];
          if (!groupData || groupData.services.length === 0) continue;

          const expectedRaw = isNew ? rule.new_expected_pct : rule.old_expected_pct;
          const expectedPct = expectedRaw !== null && expectedRaw !== undefined && expectedRaw !== '' ? Number(expectedRaw) : null;
          const minThresh = rule.min_threshold_pct !== null && rule.min_threshold_pct !== undefined && rule.min_threshold_pct !== '' ? Number(rule.min_threshold_pct) : null;

          const livePct = groupData.percent;
          const reasons = [];

          if (minThresh !== null && livePct < minThresh - 0.001) {
            reasons.push(`Below min ${minThresh}%`);
          }
          if (expectedPct !== null && Math.abs(livePct - expectedPct) > 0.001) {
            reasons.push(`Expected ${expectedPct}% (${segment})`);
          }
          if (groupData.mixed) {
            reasons.push('Mixed service % in group');
          }

          if (reasons.length > 0) {
            exceptions.push({
              dc_id: cust.dc_id,
              name: cust.name || cust.dc_id,
              created_at: cust.created_at ? String(cust.created_at).slice(0, 10) : '',
              segment,
              group_key: g.key,
              group_label: g.label,
              live_percent: livePct,
              expected_percent: expectedPct,
              min_threshold_pct: minThresh,
              diff_pct: expectedPct !== null ? Number((livePct - expectedPct).toFixed(2)) : null,
              reason: reasons.join(' · '),
              services: groupData.services
            });
          }
        }
      })
    );
  }

  exceptions.sort((a, b) => (a.live_percent - b.live_percent) || a.name.localeCompare(b.name));

  return {
    read_only: true,
    scanned_at: new Date().toISOString(),
    cutoff_date: config.new_customer_cutoff_date,
    scanned_customers: scannedCount,
    total_exceptions: exceptions.length,
    exceptions
  };
}

module.exports = {
  getFuelComplianceConfig,
  saveFuelComplianceConfig,
  runFuelComplianceScan
};
