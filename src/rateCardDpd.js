const fs = require('fs');
const path = require('path');
const {
  Document,
  Packer,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  TextRun,
  ImageRun,
  Header,
  Footer,
  WidthType,
  AlignmentType,
  BorderStyle,
  ShadingType,
  VerticalAlign,
  HeadingLevel
} = require('docx');

// Safe retail fallbacks for key drivers (NEVER Moov cost prices) + Standard 2027 DPD Domestic Tariff (pence)
const STANDARD_2027_PENCE = {
  next_day: 550,
  multibox: 550,
  expresspack: 495,
  parcel_2kg: 495,
  timed_1030: 2075,
  timed_1200: 925,
  sat_1030: 2295,
  sat_1200: 1675,
  saturday: 995,
  sunday: 1095,
  swap_out: 895,
  ireland_2day: 1375,
  highlands_islands: 1225,
  ni_next_day: 3550,
  ni_2day: 1125,
  isle_of_man: 1425,
  channel_islands: 1575
};

const SURCHARGES = [
  { label: 'Fuel Surcharge', value: '9.5%' },
  { label: 'Emergency Fuel Charge', value: '£0.15' }
];

const SERVICE_DESCRIPTIONS = [
  {
    num: '1. DPD Next Day',
    body: 'A fully tracked parcel service to the UK Mainland to meet the needs of consumers and businesses. This service is suitable for parcels up to 30kg in weight and a maximum length of 100cm. Deliveries are made to consumers between 7am and 10pm with businesses being delivered between 9am and 6pm.'
  },
  {
    num: '2. DPD 2 Day',
    body: 'A fully tracked parcel service to the UK Mainland and out of areas to meet the needs of consumers and businesses. This service is suitable for parcels up to 30kg in weight and a maximum length of 100cm. Deliveries are made to consumers between 7am and 10pm with businesses being delivered between 9am and 6pm.'
  },
  {
    num: '3. DPD Timed Services',
    body: 'A fully tracked parcel service to the UK Mainland to meet the needs of consumers and businesses. This service is suitable for parcels up to 30kg in weight and a maximum length of 100cm. Deliveries are made to consumers between 7am and 10pm with businesses being delivered between 9am and 6pm. These services aim to deliver the parcels by 10.30 or 12.00 depending on the service chosen for the required day of delivery.'
  },
  {
    num: '4. DPD Weekend Services',
    body: 'A fully tracked parcel service to the UK Mainland to meet the needs of consumers who require a weekend delivery. This service is suitable for parcels up to 30kg in weight and a maximum length of 100cm.'
  },
  {
    num: '5. DPD Ireland',
    body: 'A fully tracked parcel service to the Republic of Ireland to meet the needs of consumers and businesses. This service is suitable for parcels up to 31.5kg in weight and a maximum length of 175cm and a maximum girth of 300cm. Girth is calculated as Length + 2 x (Width + Height). Deliveries are made to consumers between 7am and 10pm with businesses being delivered between 9am and 6pm. Although the Republic of Ireland is shipped within the DPD Domestic network you will require commodity data to send parcels here.'
  }
];

const SERVICES_OVERVIEW = [
  ['DPD Next Day', '1 Day', 'Monday - Friday', 'Yes', 'Yes', 'Yes'],
  ['DPD Two Day', '2-5 Days*', 'Monday - Friday', 'Yes', 'Yes', 'Yes'],
  ['DPD 10.30', '1 Day', 'Monday - Friday', 'Yes', 'Yes', 'Yes'],
  ['DPD 12.00', '1 Day', 'Monday - Friday', 'Yes', 'Yes', 'Yes'],
  ['DPD Saturday 10.30', '1 Day', 'Saturday', 'Yes', 'Yes', 'Yes'],
  ['DPD Saturday 12.00', '1 Day', 'Saturday', 'Yes', 'Yes', 'Yes'],
  ['DPD Saturday', '1 Day', 'Saturday', 'Yes', 'Yes', 'Yes'],
  ['DPD Sunday', '1 Day', 'Sunday', 'Yes', 'Yes', 'Yes'],
  ['DPD Ireland', '2-3 Days', 'Monday - Friday', 'Yes', 'Yes', 'Yes']
];

const OFFSHORE_NOTES = {
  lead: '*Delivery to the Scottish Islands is 2-5 days, Scottish Highlands, Northern Ireland, Isle of Man and Channel Islands are 2-3 days.',
  highlandsTitle: 'Scottish Highlands',
  highlandsPostcodes: 'FK17-21, IV1-39, IV52-54, IV63, KW1-14, PA21-40 (excluding PA38), PH19-26, PH30-41, PH49-50, AB31-38, AB41-56',
  islandsTitle: 'Scottish Islands',
  islandsPostcodes: 'HS1-9, IV40-51, IV55-56, KA27-28, KW15-17, PA20, PA38, PA41-49, PA60-78, PH42-44, ZE1-3'
};

const ADDITIONAL_CHARGES = [
  ['Congestion Surcharge', 'Delivery within London postcodes', '£0.95 per delivery'],
  ['Northern Ireland', 'Clearance Charge', '£0.75 Per Parcel'],
  ['Northern Ireland', 'Unsuccessful Clearance Charge - If the Shipment fails to clear customs due to a declaration error by the sender', '£1.00'],
  ['Handling Charge', 'For parcels exceeding the maximum weights and dimensions', '£9.95 per parcel'],
  ['Non-Conveyable', 'For parcels incompatible with our automated sortation', '£9.95 per parcel'],
  ['Return to Sender', 'Return of Undeliverable parcels', 'Same as base rate'],
  ['Extended Liability', 'Cover for up to £5000 per consignment', '£7.50 per consignment'],
  ['Nothing to Collect', 'When you have nothing to collect', '£16.00 per collection'],
  ['3rd and 4th Party Collections', '3rd party collections are made from somewhere other than your normal collection address and returned to you, 4th party collections will be collected from somewhere other than your normal collection address and delivered to an alternative address', '£13.50 Mainland UK / £15.75 Offshore and Remote'],
  ['Non Conveyable 2', 'Parcels with dimensions less than 5cm', '£9.95 per parcel'],
  ['Relabelling', 'When a new label needs to be applied', '£0.75'],
  ['Adult Verification', 'For shipments that require proof of age delivery', '£2.00']
];

const INSURANCE_NOTE =
  'Insurance: Standard Liability is £100 per parcel. Standard insurance covers DAMAGED and LOST items, up to a cost (cost price of item) of £100 per parcel. You must notify us in writing of any claim for Loss within 14 days of the date of the relevant Order entering the network otherwise your claim will be rejected, we may require you to back up your claim by providing us with any relevant information about the relevant Parcel and or Goods including but not limited to proof of the value of the Goods; the cost price of the Goods and related proof including receipts.';

function formatGbp(pence) {
  return '£' + (Number(pence || 0) / 100).toFixed(2);
}

/**
 * Build a read-only 2027 DPD Domestic Rate Card model for a given customer.
 * Zero writes to Billing API or database.
 *
 * @param {Object} opts
 * @param {Object} opts.customer - customer record ({ dc_id, name, ... })
 * @param {Array}  opts.calculatedRates - output of scheduler.calculateCustomerRates(dcId)
 * @param {number|null} opts.overridePct - optional manual % override for simulation
 * @param {string} opts.mode - 'drivers_only' (default: 3 key drivers bespoke + rest 2027 standard) or 'all_bespoke'
 * @param {Object} opts.priceOverridesPence - optional map of rowKey -> pence from inline UI edits
 */
function buildDpdRateCardData({
  customer,
  calculatedRates = [],
  overridePct = null,
  mode = 'drivers_only',
  year = 2027,
  priceOverridesPence = {}
}) {
  const dpdRates = calculatedRates.filter(r => (r.courier_code || '').toUpperCase() === 'DPD');

  const applyPrice = (basePence, defaultAppliedPct) => {
    if (basePence === null || basePence === undefined) return null;
    const pct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
      ? Number(overridePct)
      : Number(defaultAppliedPct || 0);
    return Math.round(Number(basePence) * (1 + pct / 100));
  };

  const findRow = (serviceName, zoneName, weightBand = null) => {
    return dpdRates.find(r => {
      const sMatch = (r.service_name || '').toLowerCase() === serviceName.toLowerCase();
      const zMatch = !zoneName || (r.zone_name || '').toLowerCase() === zoneName.toLowerCase();
      const wMatch = !weightBand || (r.weight_band || '').toLowerCase() === weightBand.toLowerCase();
      return sMatch && zMatch && wMatch;
    });
  };

  const sampleAppliedPct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
    ? Number(overridePct)
    : (dpdRates[0]?.applied_percent ?? 0);

  // --- Key Driver 1: DPD Next Day (Mainland) ---
  const nextDayRow = findRow('DPD Next Day', 'Mainland');
  const nextDayOldPence = nextDayRow ? Number(nextDayRow.old_price) : null;
  const nextDayNewPence = nextDayRow
    ? (overridePct !== null ? applyPrice(nextDayRow.old_price, sampleAppliedPct) : Number(nextDayRow.new_price))
    : STANDARD_2027_PENCE.next_day;

  // --- Key Driver 2: DPD Next Day Multibox (sub_price on DPD Next Day Mainland) ---
  const hasMultiboxSub = nextDayRow && nextDayRow.old_sub_price !== null && nextDayRow.old_sub_price !== undefined && Number(nextDayRow.old_sub_price) > 0;
  let multiboxOldPence = null;
  let multiboxNewPence = null;
  let multiboxSource = 'standard_2027';

  if (hasMultiboxSub) {
    multiboxOldPence = Number(nextDayRow.old_sub_price);
    multiboxNewPence = overridePct !== null
      ? applyPrice(nextDayRow.old_sub_price, sampleAppliedPct)
      : Number(nextDayRow.new_sub_price);
    multiboxSource = 'customer_bespoke';
  } else if (nextDayRow) {
    // Customer has DPD Next Day without a separate multibox sub_price -> match their Next Day rate rather than Moov cost
    multiboxOldPence = nextDayOldPence;
    multiboxNewPence = nextDayNewPence;
    multiboxSource = 'matched_next_day';
  } else {
    multiboxNewPence = STANDARD_2027_PENCE.multibox;
  }

  // --- Key Driver 3: DPD Next Day Parcel 2Kg (replaces ExpressPack if configured) OR DPD Expresspak (up to 5kg) ---
  const parcel2kgRow = findRow('DPD Next Day Parcel 2Kg', 'Mainland') || dpdRates.find(r => (r.service_name || '').toLowerCase() === 'dpd next day parcel 2kg');
  const expressPak5Row = findRow('DPD Expresspak', 'Mainland', 'Expresspak 5');
  const expressPak1Row = findRow('DPD Expresspak', 'Mainland', 'Expresspak 1');
  const expressPakRow = expressPak5Row || expressPak1Row;

  let thirdDriverRow;
  if (parcel2kgRow) {
    const p2New = overridePct !== null
      ? applyPrice(parcel2kgRow.old_price, sampleAppliedPct)
      : Number(parcel2kgRow.new_price);
    thirdDriverRow = {
      key: 'parcel_2kg',
      service: 'DPD Next Day Parcel (Up to 2kg)',
      price_pence: p2New,
      old_price_pence: Number(parcel2kgRow.old_price),
      max_weight: '2kg',
      dimensions: '100cm x 60cm x 70cm',
      source: 'customer_bespoke_2kg',
      note: 'Replaces ExpressPack for this account (DPD Next Day Parcel 2Kg)'
    };
  } else {
    const epNew = expressPakRow
      ? (overridePct !== null ? applyPrice(expressPakRow.old_price, sampleAppliedPct) : Number(expressPakRow.new_price))
      : STANDARD_2027_PENCE.expresspack;
    thirdDriverRow = {
      key: 'expresspack',
      service: 'DPD Next Day ExpressPack',
      price_pence: epNew,
      old_price_pence: expressPakRow ? Number(expressPakRow.old_price) : null,
      max_weight: '5kg',
      dimensions: '',
      source: expressPakRow ? (expressPak5Row ? 'customer_bespoke' : 'customer_bespoke_ep1_fallback') : 'standard_2027',
      note: expressPakRow && !expressPak5Row ? 'Mapped from Expresspak 1 (unified to 5kg)' : null
    };
  }

  // Helper for non-driver standard rows (uses 2027 Standard Tariff by default, or bespoke if mode === 'all_bespoke')
  const resolveSecondaryPrice = (stdKey, candidateBillingRow) => {
    const stdPence = STANDARD_2027_PENCE[stdKey];
    const billingOld = candidateBillingRow ? Number(candidateBillingRow.old_price) : null;
    const billingNew = candidateBillingRow
      ? (overridePct !== null ? applyPrice(candidateBillingRow.old_price, sampleAppliedPct) : Number(candidateBillingRow.new_price))
      : null;

    if (mode === 'all_bespoke' && billingNew !== null) {
      return {
        price_pence: billingNew,
        old_price_pence: billingOld,
        billing_new_pence: billingNew,
        standard_2027_pence: stdPence,
        source: 'customer_bespoke'
      };
    }
    return {
      price_pence: stdPence,
      old_price_pence: billingOld,
      billing_new_pence: billingNew,
      standard_2027_pence: stdPence,
      source: 'standard_2027'
    };
  };

  const mainlandRows = [
    {
      key: 'next_day',
      service: 'DPD Next Day',
      price_pence: nextDayNewPence,
      old_price_pence: nextDayOldPence,
      standard_2027_pence: STANDARD_2027_PENCE.next_day,
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm',
      source: nextDayRow ? 'customer_bespoke' : 'standard_2027',
      is_key_driver: true
    },
    {
      key: 'multibox',
      service: 'DPD Next Day Multibox',
      price_pence: multiboxNewPence,
      old_price_pence: multiboxOldPence,
      standard_2027_pence: STANDARD_2027_PENCE.multibox,
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm',
      source: multiboxSource,
      is_key_driver: true
    },
    {
      ...thirdDriverRow,
      standard_2027_pence: STANDARD_2027_PENCE.expresspack,
      is_key_driver: true
    },
    {
      key: 'timed_1030',
      service: 'DPD 10.30',
      ...resolveSecondaryPrice('timed_1030', findRow('DPD Next Day 10.30', 'Mainland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'timed_1200',
      service: 'DPD 12.00',
      ...resolveSecondaryPrice('timed_1200', findRow('DPD Next Day 12.00', 'Mainland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'sat_1030',
      service: 'DPD Saturday 10.30',
      ...resolveSecondaryPrice('sat_1030', findRow('DPD Saturday 10.30', 'Mainland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'sat_1200',
      service: 'DPD Saturday 12.00',
      ...resolveSecondaryPrice('sat_1200', findRow('DPD Saturday 12.00', 'Mainland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'saturday',
      service: 'DPD Saturday',
      ...resolveSecondaryPrice('saturday', findRow('DPD Saturday', 'Mainland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'sunday',
      service: 'DPD Sunday',
      ...resolveSecondaryPrice('sunday', findRow('DPD Sunday', 'Mainland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'swap_out',
      service: 'DPD Swap Out (per leg)',
      ...resolveSecondaryPrice('swap_out', findRow('DPD Swap IT Next Day', 'Mainland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    }
  ];

  const offshoreRows = [
    {
      key: 'ireland_2day',
      service: 'DPD Ireland (2Day)',
      ...resolveSecondaryPrice('ireland_2day', findRow('DPD Ireland', 'Ireland') || findRow('DPD Two Day', 'ROI')),
      max_weight: '30kg',
      dimensions: 'See Description'
    },
    {
      key: 'highlands_islands',
      service: 'Scottish Highlands & Islands (2Day+)',
      ...resolveSecondaryPrice(
        'highlands_islands',
        findRow('DPD Two Day', 'Scottish Highlands') || findRow('DPD Two Day', 'Scottish Islands') || findRow('DPD Next Day', 'Highlands and Islands')
      ),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'ni_next_day',
      service: 'Northern Ireland (Next Day)',
      ...resolveSecondaryPrice('ni_next_day', findRow('DPD Next Day', 'Northern Ireland') || findRow('DPD Next Day N Ireland', 'DPD Offshore')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'ni_2day',
      service: 'Northern Ireland (2Day+)',
      ...resolveSecondaryPrice('ni_2day', findRow('DPD Two Day', 'Northern Ireland') || findRow('DPD N Ireland At Risk', 'N Ireland')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'isle_of_man',
      service: 'Isle of Man (2Day+)',
      ...resolveSecondaryPrice('isle_of_man', findRow('DPD Two Day', 'Isle of Man')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    },
    {
      key: 'channel_islands',
      service: 'Channel Islands (2Day+)',
      ...resolveSecondaryPrice('channel_islands', findRow('DPD Two Day', 'Channel Islands')),
      max_weight: '30kg',
      dimensions: '100cm x 60cm x 70cm'
    }
  ];

  // Apply any inline manual overrides from the Rate Card Studio UI
  for (const row of [...mainlandRows, ...offshoreRows]) {
    if (priceOverridesPence && priceOverridesPence[row.key] !== undefined && priceOverridesPence[row.key] !== null) {
      row.price_pence = Math.round(Number(priceOverridesPence[row.key]));
      row.source = 'manual_override';
    }
    row.price_formatted = formatGbp(row.price_pence);
    row.old_price_formatted = row.old_price_pence !== null && row.old_price_pence !== undefined ? formatGbp(row.old_price_pence) : null;
  }

  return {
    carrier: 'DPD',
    title: 'DPD Domestic Rate Sheet',
    sheetTitle: `Moov Parcel DPD Domestic Rate Sheet ${year}`,
    year,
    mode,
    readOnlySimulation: true,
    customer: {
      dc_id: customer?.dc_id || '',
      name: customer?.name || customer?.dc_id || 'Customer',
      applied_percent: sampleAppliedPct,
      has_dpd_rates: dpdRates.length > 0,
      has_2kg_replacement: Boolean(parcel2kgRow)
    },
    mainlandRows,
    offshoreRows,
    surcharges: SURCHARGES,
    serviceDescriptions: SERVICE_DESCRIPTIONS,
    servicesOverview: SERVICES_OVERVIEW,
    offshoreNotes: OFFSHORE_NOTES,
    additionalCharges: ADDITIONAL_CHARGES,
    insuranceNote: INSURANCE_NOTE
  };
}

// ============================================================================
// Native Word (.docx) Document Builder — Moov Parcel Brand Identity
// (#26166F Deep Violet · #1DFB9D Electric Mint · #171B2D Navy · Jost & Mulish)
// ============================================================================
const MOOV_INDIGO = '26166F';
const MOOV_MINT = '1DFB9D';
const MOOV_NAVY = '171B2D';
const ZEBRA_BG = 'F6F5FB';

const BORDER_MOOV = {
  top: { style: BorderStyle.SINGLE, size: 4, color: 'D5D1EB' },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: 'D5D1EB' },
  left: { style: BorderStyle.SINGLE, size: 4, color: 'D5D1EB' },
  right: { style: BorderStyle.SINGLE, size: 4, color: 'D5D1EB' }
};

function makeCell(text, opts = {}) {
  const {
    bold = false,
    color = MOOV_NAVY,
    fill = null,
    align = AlignmentType.LEFT,
    widthPct = null,
    size = 19, // 9.5pt
    colSpan = 1,
    font = 'Mulish'
  } = opts;

  return new TableCell({
    columnSpan: colSpan,
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    borders: BORDER_MOOV,
    margins: { top: 90, bottom: 90, left: 130, right: 130 },
    children: [
      new Paragraph({
        alignment: align,
        spacing: { before: 0, after: 0 },
        children: [
          new TextRun({
            text: String(text ?? ''),
            bold,
            color,
            size,
            font
          })
        ]
      })
    ]
  });
}

async function generateDpdRateCardDocxBuffer(card) {
  const headerImgPath = path.join(__dirname, '../public/brand/moov-header.png');
  const footerImgPath = path.join(__dirname, '../public/brand/moov-footer.png');
  const hasHeaderImg = fs.existsSync(headerImgPath);
  const hasFooterImg = fs.existsSync(footerImgPath);

  // Customer Banner Table (matches sample .docx: Cell 0 #26166F + #1DFB9D Jost, Cell 1 white + #26166F)
  const bannerTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          makeCell(card.customer.name, { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 42, size: 22, font: 'Jost' }),
          makeCell(card.sheetTitle, { bold: true, color: MOOV_INDIGO, fill: 'FFFFFF', widthPct: 58, size: 21, align: AlignmentType.RIGHT, font: 'Jost' })
        ]
      })
    ]
  });

  // Table 1: UK Mainland
  const mainlandTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Service', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 38, font: 'Jost' }),
          makeCell('UK Mainland', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 18, align: AlignmentType.RIGHT, font: 'Jost' }),
          makeCell('Max Weight', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 16, align: AlignmentType.CENTER, font: 'Jost' }),
          makeCell('Max Length + Width + Height', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 28, font: 'Jost' })
        ]
      }),
      ...card.mainlandRows.map((r, idx) =>
        new TableRow({
          children: [
            makeCell(r.service, { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 38 }),
            makeCell(r.price_formatted, { bold: true, color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 18, align: AlignmentType.RIGHT }),
            makeCell(r.max_weight, { color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 16, align: AlignmentType.CENTER }),
            makeCell(r.dimensions, { color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 28 })
          ]
        })
      )
    ]
  });

  // Table 2: Offshore & 2-Day
  const offshoreTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Service', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 38, font: 'Jost' }),
          makeCell('Per Box', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 18, align: AlignmentType.RIGHT, font: 'Jost' }),
          makeCell('Max Weight', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 16, align: AlignmentType.CENTER, font: 'Jost' }),
          makeCell('Max Length + Width + Height', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 28, font: 'Jost' })
        ]
      }),
      ...card.offshoreRows.map((r, idx) =>
        new TableRow({
          children: [
            makeCell(r.service, { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 38 }),
            makeCell(r.price_formatted, { bold: true, color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 18, align: AlignmentType.RIGHT }),
            makeCell(r.max_weight, { color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 16, align: AlignmentType.CENTER }),
            makeCell(r.dimensions, { color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 28 })
          ]
        })
      )
    ]
  });

  // Surcharges Table
  const surchargesTable = new Table({
    width: { size: 56, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [makeCell('Surcharges', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, colSpan: 2, font: 'Jost' })]
      }),
      ...card.surcharges.map((s, idx) =>
        new TableRow({
          children: [
            makeCell(s.label, { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 65 }),
            makeCell(s.value, { bold: true, color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 35, align: AlignmentType.RIGHT })
          ]
        })
      )
    ]
  });

  // DPD Services Overview Table
  const overviewTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Service', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 24, size: 17, font: 'Jost' }),
          makeCell('Delivery', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 13, align: AlignmentType.CENTER, size: 17, font: 'Jost' }),
          makeCell('Delivery days', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 18, align: AlignmentType.CENTER, size: 17, font: 'Jost' }),
          makeCell('1 Hour Delivery Window', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 15, align: AlignmentType.CENTER, size: 17, font: 'Jost' }),
          makeCell('In-Flight Options', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 15, align: AlignmentType.CENTER, size: 17, font: 'Jost' }),
          makeCell('Notifications, Email, App & SMS', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 15, align: AlignmentType.CENTER, size: 17, font: 'Jost' })
        ]
      }),
      ...card.servicesOverview.map((row, idx) =>
        new TableRow({
          children: row.map((val, cIdx) =>
            makeCell(val, {
              bold: cIdx === 0,
              color: cIdx === 0 ? MOOV_INDIGO : MOOV_NAVY,
              fill: idx % 2 === 1 ? ZEBRA_BG : null,
              align: cIdx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
              size: 18
            })
          )
        })
      )
    ]
  });

  // Additional Charges Table
  const additionalChargesTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Charge Type', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 26, font: 'Jost' }),
          makeCell('Description', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 50, font: 'Jost' }),
          makeCell('Additional Rate (£)', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 24, align: AlignmentType.RIGHT, font: 'Jost' })
        ]
      }),
      ...card.additionalCharges.map((row, idx) =>
        new TableRow({
          children: [
            makeCell(row[0], { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 26, size: 18 }),
            makeCell(row[1], { color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 50, size: 18 }),
            makeCell(row[2], { bold: true, color: MOOV_NAVY, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 24, align: AlignmentType.RIGHT, size: 18 })
          ]
        })
      ),
      new TableRow({
        children: [
          makeCell(card.insuranceNote, { fill: 'FEF2F2', color: '7F1D1D', colSpan: 3, size: 17 })
        ]
      })
    ]
  });

  const children = [
    ...(hasHeaderImg
      ? [
          new Paragraph({
            spacing: { before: 0, after: 160 },
            children: [
              new ImageRun({
                data: fs.readFileSync(headerImgPath),
                transformation: { width: 680, height: 81 },
                type: 'png'
              })
            ]
          })
        ]
      : []),
    new Paragraph({
      spacing: { before: 40, after: 140 },
      children: [
        new TextRun({ text: card.title, bold: true, size: 34, color: MOOV_INDIGO, font: 'Jost' })
      ]
    }),
    bannerTable,
    new Paragraph({ spacing: { before: 180, after: 60 }, children: [] }),
    mainlandTable,
    new Paragraph({ spacing: { before: 180, after: 60 }, children: [] }),
    offshoreTable,
    new Paragraph({ spacing: { before: 180, after: 60 }, children: [] }),
    surchargesTable,
    new Paragraph({
      spacing: { before: 140, after: 180 },
      children: [new TextRun({ text: 'All prices shown exclude VAT.', italics: true, size: 18, color: '666666', font: 'Mulish' })]
    }),
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 200, after: 100 },
      children: [new TextRun({ text: 'Service Descriptions', bold: true, size: 24, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    ...card.serviceDescriptions.flatMap(d => [
      new Paragraph({
        spacing: { before: 100, after: 30 },
        children: [new TextRun({ text: d.num, bold: true, size: 20, color: MOOV_INDIGO, font: 'Jost' })]
      }),
      new Paragraph({
        spacing: { before: 0, after: 100 },
        children: [new TextRun({ text: d.body, size: 19, color: MOOV_NAVY, font: 'Mulish' })]
      })
    ]),
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 220, after: 100 },
      children: [new TextRun({ text: 'DPD Services Overview', bold: true, size: 24, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    overviewTable,
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 220, after: 80 },
      children: [new TextRun({ text: 'UK & Offshore Notes', bold: true, size: 24, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 100 },
      children: [new TextRun({ text: card.offshoreNotes.lead, italics: true, size: 19, color: MOOV_NAVY, font: 'Mulish' })]
    }),
    new Paragraph({
      spacing: { before: 60, after: 20 },
      children: [new TextRun({ text: card.offshoreNotes.highlandsTitle, bold: true, size: 19, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 90 },
      children: [new TextRun({ text: card.offshoreNotes.highlandsPostcodes, size: 18, color: MOOV_NAVY, font: 'Mulish' })]
    }),
    new Paragraph({
      spacing: { before: 60, after: 20 },
      children: [new TextRun({ text: card.offshoreNotes.islandsTitle, bold: true, size: 19, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 160 },
      children: [new TextRun({ text: card.offshoreNotes.islandsPostcodes, size: 18, color: MOOV_NAVY, font: 'Mulish' })]
    }),
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 200, after: 100 },
      children: [new TextRun({ text: 'Additional Charges', bold: true, size: 24, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    additionalChargesTable,
    ...(hasFooterImg
      ? [
          new Paragraph({
            spacing: { before: 220, after: 60 },
            children: [
              new ImageRun({
                data: fs.readFileSync(footerImgPath),
                transformation: { width: 680, height: 81 },
                type: 'png'
              })
            ]
          })
        ]
      : []),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 40, after: 0 },
      children: [
        new TextRun({ text: 'Moov Parcel | DPD Domestic Rate Sheet   •   www.moovparcel.co.uk', bold: true, size: 18, color: MOOV_INDIGO, font: 'Jost' })
      ]
    })
  ];

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            margin: { top: 640, right: 680, bottom: 640, left: 680 }
          }
        },
        children
      }
    ]
  });

  return Packer.toBuffer(doc);
}

// ============================================================================
// Crisp Vector PDF Builder (Headless Chromium — identical rounded web aesthetic)
// ============================================================================
let sharedBrowserPromise = null;

function resolveChromiumExecutable() {
  if (process.env.PUPPETEER_EXECUTABLE_PATH && fs.existsSync(process.env.PUPPETEER_EXECUTABLE_PATH)) {
    return process.env.PUPPETEER_EXECUTABLE_PATH;
  }
  const candidates = [
    // Linux / Alpine / Docker
    '/usr/bin/chromium-browser',
    '/usr/bin/chromium',
    '/usr/bin/google-chrome-stable',
    '/usr/bin/google-chrome',
    // Windows
    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
    // macOS
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge'
  ];
  for (const p of candidates) {
    if (fs.existsSync(p)) return p;
  }
  throw new Error('No Chromium/Chrome/Edge executable found for PDF rendering.');
}

async function getPdfBrowser() {
  if (sharedBrowserPromise) {
    try {
      const b = await sharedBrowserPromise;
      if (b && b.connected) return b;
    } catch (_) {}
    sharedBrowserPromise = null;
  }
  const puppeteer = require('puppeteer-core');
  const executablePath = resolveChromiumExecutable();
  sharedBrowserPromise = puppeteer.launch({
    executablePath,
    headless: true,
    args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage', '--font-render-hinting=none']
  });
  return sharedBrowserPromise;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fileToDataUri(filePath, mime) {
  if (!fs.existsSync(filePath)) return '';
  return `data:${mime};base64,${fs.readFileSync(filePath).toString('base64')}`;
}

function buildDpdRateCardPdfHtml(card) {
  const headerUri = fileToDataUri(path.join(__dirname, '../public/brand/moov-header.png'), 'image/png');
  const footerUri = fileToDataUri(path.join(__dirname, '../public/brand/moov-footer.png'), 'image/png');
  const dpdLogoUri = fileToDataUri(path.join(__dirname, '../public/logos/dpd.svg'), 'image/svg+xml');

  const renderRows = rows =>
    rows
      .map(
        (r, i) => `
      <tr class="${i % 2 === 1 ? 'zebra' : ''}">
        <td class="svc">${escapeHtml(r.service)}</td>
        <td class="price">${escapeHtml(r.price_formatted)}</td>
        <td class="weight">${escapeHtml(r.max_weight)}</td>
        <td class="dims">${escapeHtml(r.dimensions || '')}</td>
      </tr>`
      )
      .join('');

  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Jost:wght@600;700&family=Mulish:wght@400;600;700;800&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    @page {
      size: A4;
      margin: 0;
    }
    body {
      font-family: 'Mulish', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
      color: #171b2d;
      background: #ffffff;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
      font-size: 10.5px;
      line-height: 1.4;
    }
    .page-pad {
      padding: 16px 28px 14px 28px;
    }
    .page-pad-top {
      padding: 28px 28px 16px 28px;
    }
    .hero-banner {
      width: 100%;
      background: #171b2d;
      overflow: hidden;
      margin: 0;
    }
    .hero-banner img {
      width: 100%;
      height: auto;
      display: block;
    }
    .title-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      margin-bottom: 10px;
    }
    .title-row h1 {
      font-family: 'Jost', sans-serif;
      font-size: 22px;
      font-weight: 700;
      color: #26166f;
      letter-spacing: -0.01em;
    }
    .dpd-tile {
      width: 38px;
      height: 38px;
      border-radius: 9px;
      overflow: hidden;
      box-shadow: 0 2px 6px rgba(23, 27, 45, 0.12);
    }
    .dpd-tile img { width: 100%; height: 100%; object-fit: cover; display: block; }

    .cust-pill {
      display: flex;
      border: 1.5px solid #26166f;
      border-radius: 10px;
      overflow: hidden;
      margin-bottom: 16px;
      font-family: 'Jost', sans-serif;
      font-size: 13px;
      font-weight: 600;
    }
    .cust-pill .cust-name {
      width: 42%;
      background: #26166f;
      color: #1dfb9d;
      padding: 9px 14px;
    }
    .cust-pill .sheet-name {
      width: 58%;
      background: #ffffff;
      color: #26166f;
      padding: 9px 14px;
      text-align: right;
    }

    .table-card {
      border: 1px solid rgba(38, 22, 111, 0.35);
      border-radius: 10px;
      overflow: hidden;
      margin-bottom: 14px;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .table-card.narrow {
      width: 52%;
      margin-bottom: 6px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 11px;
    }
    thead tr {
      background: #26166f;
      color: #1dfb9d;
      font-family: 'Jost', sans-serif;
    }
    thead th {
      padding: 8.5px 12px;
      font-weight: 600;
      text-align: left;
      font-size: 11.5px;
    }
    tbody tr {
      border-top: 1px solid #d5d1eb;
      background: #ffffff;
    }
    tbody tr.zebra {
      background: #f6f5fb;
    }
    tbody td {
      padding: 6.5px 12px;
      color: #171b2d;
    }
    td.svc {
      font-weight: 800;
      color: #26166f;
      width: 38%;
    }
    td.price, th.price {
      text-align: right;
      font-weight: 700;
      width: 18%;
      white-space: nowrap;
    }
    td.weight, th.weight {
      text-align: center;
      width: 16%;
    }
    td.dims {
      width: 28%;
    }
    .vat-note {
      font-size: 10px;
      font-style: italic;
      color: #64748b;
      margin-bottom: 16px;
    }
    .section-title {
      font-family: 'Jost', sans-serif;
      font-size: 15px;
      font-weight: 700;
      color: #26166f;
      margin: 14px 0 8px 0;
      break-after: avoid;
      page-break-after: avoid;
    }
    .desc-block {
      margin-bottom: 14px;
    }
    .page2-wrap {
      break-before: page;
      page-break-before: always;
      padding: 28px 28px 16px 28px;
    }
    .charges-page {
      break-before: page;
      page-break-before: always;
      min-height: 296.5mm;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
    }
    .charges-section {
      padding: 28px 28px 16px 28px;
    }
    .desc-item {
      margin-bottom: 9px;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .desc-item .num {
      font-family: 'Jost', sans-serif;
      font-weight: 600;
      font-size: 12.5px;
      color: #26166f;
      margin-bottom: 2px;
    }
    .desc-item p {
      font-size: 10.8px;
      color: #171b2d;
    }
    .notes-box {
      background: #f6f5fb;
      border: 1px solid #d5d1eb;
      border-radius: 10px;
      padding: 12px 14px;
      margin-bottom: 14px;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .notes-box .sub {
      font-family: 'Jost', sans-serif;
      font-weight: 600;
      color: #26166f;
      margin-top: 6px;
      font-size: 11.5px;
    }
    .insurance-cell {
      background: #fef2f2;
      border-top: 1.5px solid #fca5a5;
      padding: 10px 12px !important;
      font-size: 10px;
      line-height: 1.45;
      color: #7f1d1d;
    }
    .footer-banner {
      position: relative;
      width: 100%;
      background: #171b2d;
      overflow: hidden;
      margin: 0;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .footer-banner img {
      width: 100%;
      height: auto;
      display: block;
    }
    .footer-overlay {
      position: absolute;
      inset: 0;
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 0 22px;
      font-family: 'Jost', sans-serif;
      font-size: 11.5px;
      font-weight: 600;
      color: #1dfb9d;
    }
  </style>
</head>
<body>
  ${headerUri ? `<div class="hero-banner"><img src="${headerUri}" alt="Moov Parcel" /></div>` : ''}

  <div class="page-pad">
    <div class="title-row">
      <h1>${escapeHtml(card.title)}</h1>
      ${dpdLogoUri ? `<div class="dpd-tile"><img src="${dpdLogoUri}" alt="DPD" /></div>` : ''}
    </div>

    <div class="cust-pill">
      <div class="cust-name">${escapeHtml(card.customer.name)}</div>
      <div class="sheet-name">${escapeHtml(card.sheetTitle)}</div>
    </div>

    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th>Service</th>
            <th class="price">UK Mainland</th>
            <th class="weight">Max Weight</th>
            <th>Max Length + Width + Height</th>
          </tr>
        </thead>
        <tbody>
          ${renderRows(card.mainlandRows)}
        </tbody>
      </table>
    </div>

    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th>Service</th>
            <th class="price">Per Box</th>
            <th class="weight">Max Weight</th>
            <th>Max Length + Width + Height</th>
          </tr>
        </thead>
        <tbody>
          ${renderRows(card.offshoreRows)}
        </tbody>
      </table>
    </div>

    <div class="table-card narrow">
      <table>
        <thead>
          <tr><th colspan="2">Surcharges</th></tr>
        </thead>
        <tbody>
          ${card.surcharges
            .map(
              (s, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td style="font-weight: 800; color: #26166f;">${escapeHtml(s.label)}</td>
              <td style="text-align: right; font-weight: 700;">${escapeHtml(s.value)}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>
    <div class="vat-note" style="margin-bottom: 0;">All prices shown exclude VAT.</div>
  </div>

  <div class="page2-wrap">
    <div class="desc-block">
    ${card.serviceDescriptions
      .map(
        d => `
      <div class="desc-item">
        <div class="num">${escapeHtml(d.num)}</div>
        <p>${escapeHtml(d.body)}</p>
      </div>`
      )
      .join('')}
  </div>

  <div class="section-title">DPD Services Overview</div>
  <div class="table-card">
    <table>
      <thead>
        <tr>
          <th style="width: 24%;">Service</th>
          <th style="text-align: center; width: 13%;">Delivery</th>
          <th style="text-align: center; width: 18%;">Delivery days</th>
          <th style="text-align: center; width: 15%;">1 Hour Delivery Window</th>
          <th style="text-align: center; width: 15%;">In-Flight Options</th>
          <th style="text-align: center; width: 15%;">Notifications, Email, App &amp; SMS</th>
        </tr>
      </thead>
      <tbody>
        ${card.servicesOverview
          .map(
            (row, i) => `
          <tr class="${i % 2 === 1 ? 'zebra' : ''}">
            <td style="font-weight: 800; color: #26166f;">${escapeHtml(row[0])}</td>
            <td style="text-align: center;">${escapeHtml(row[1])}</td>
            <td style="text-align: center;">${escapeHtml(row[2])}</td>
            <td style="text-align: center; font-weight: 700; color: #26166f;">${escapeHtml(row[3])}</td>
            <td style="text-align: center; font-weight: 700; color: #26166f;">${escapeHtml(row[4])}</td>
            <td style="text-align: center; font-weight: 700; color: #26166f;">${escapeHtml(row[5])}</td>
          </tr>`
          )
          .join('')}
      </tbody>
    </table>
  </div>

  <div class="notes-box">
    <div class="section-title" style="margin-top: 0; margin-bottom: 4px;">UK &amp; Offshore Notes</div>
    <p style="font-style: italic; margin-bottom: 6px;">${escapeHtml(card.offshoreNotes.lead)}</p>
    <div class="sub">${escapeHtml(card.offshoreNotes.highlandsTitle)}</div>
    <div style="font-size: 10.5px;">${escapeHtml(card.offshoreNotes.highlandsPostcodes)}</div>
    <div class="sub">${escapeHtml(card.offshoreNotes.islandsTitle)}</div>
    <div style="font-size: 10.5px;">${escapeHtml(card.offshoreNotes.islandsPostcodes)}</div>
  </div>
  </div>

  <div class="charges-page">
    <div class="charges-section">
      <div class="section-title" style="margin-top: 0;">Additional Charges</div>
      <div class="table-card">
      <table>
        <thead>
          <tr>
            <th style="width: 26%;">Charge Type</th>
            <th style="width: 50%;">Description</th>
            <th style="text-align: right; width: 24%;">Additional Rate (£)</th>
          </tr>
        </thead>
        <tbody>
          ${card.additionalCharges
            .map(
              (row, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td style="font-weight: 800; color: #26166f;">${escapeHtml(row[0])}</td>
              <td>${escapeHtml(row[1])}</td>
              <td style="text-align: right; font-weight: 700;">${escapeHtml(row[2])}</td>
            </tr>`
            )
            .join('')}
          <tr>
            <td colspan="3" class="insurance-cell">${escapeHtml(card.insuranceNote)}</td>
          </tr>
        </tbody>
      </table>
      </div>
    </div>

    ${
      footerUri
        ? `<div class="footer-banner">
            <img src="${footerUri}" alt="Moov Parcel Footer" />
            <div class="footer-overlay">
              <span>Moov Parcel | DPD Domestic Rate Sheet</span>
              <span>www.moovparcel.co.uk</span>
            </div>
          </div>`
        : ''
    }
  </div>
</body>
</html>`;
}

async function generateDpdRateCardPdfBuffer(card) {
  const browser = await getPdfBrowser();
  const page = await browser.newPage();
  try {
    const html = buildDpdRateCardPdfHtml(card);
    await page.setContent(html, { waitUntil: 'networkidle0', timeout: 15000 });
    await page.evaluateHandle('document.fonts.ready');
    const pdfUint8 = await page.pdf({
      format: 'A4',
      printBackground: true,
      preferCSSPageSize: true
    });
    return Buffer.from(pdfUint8);
  } finally {
    await page.close().catch(() => {});
  }
}

module.exports = {
  STANDARD_2027_PENCE,
  buildDpdRateCardData,
  generateDpdRateCardDocxBuffer,
  generateDpdRateCardPdfBuffer,
  getPdfBrowser
};
