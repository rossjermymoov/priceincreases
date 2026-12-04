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
  WidthType,
  AlignmentType,
  BorderStyle,
  ShadingType,
  VerticalAlign,
  HeadingLevel
} = require('docx');

// Safe retail fallbacks (NEVER Moov cost prices) + Standard 2027 Tariff for Zone C/D & Timed Services (pence)
const STANDARD_DHL_2027_PENCE = {
  zone_ab_first: 595,
  zone_ab_sub: 595,
  zone_c_first: 1595,
  zone_c_sub: 895,
  zone_d_first: 1595,
  zone_d_sub: 895,
  bagit_small: 475,
  bagit_medium: 475,
  bagit_large: 475,
  timed_pre_noon: 375,
  timed_1030: 675,
  timed_0900: 995,
  timed_sat: 650,
  timed_sat_1030: 1495,
  timed_sat_0900: 1995
};

const DHL_SURCHARGES = [
  { label: 'Fuel Surcharge', value: '9.5%' },
  { label: 'Emergency Fuel Surcharge', value: '£0.15 Per Parcel' }
];

const DHL_SECTIONS = [
  {
    title: 'DHL Parcel',
    body: 'A fully tracked parcel service to the UK Mainland to meet the needs of consumers and businesses. This service is suitable for parcels up to 30kg in weight and a maximum length of 120cm, with multiple BAGIT options. Customers will receive pre-delivery notifications with a defined delivery window and delivery confirmation.'
  },
  {
    title: 'Over-Sized Items',
    body: 'Out of gauge surcharge applies when 2 sides of a parcel are 80cm or over or the parcel exceeds a weight of 30kg. Long Length will apply when a single side of a parcel is over 1.2m.'
  },
  {
    title: 'Returns',
    body: 'Goods returned or sent on to a 3rd party carry a mandatory charge of £5.18 per shipment. This provides extended liability cover up to a maximum of £500 per shipment. 3rd party collections delivered to another 3rd party will be charged a collection price based on the collection zone alongside the delivery price for a particular zone and the £5.18 mandatory charge. Service Point returns have maximum dimensions of 120cm x 60cm x 90cm and will be collected by DHL the day after they have been dropped into store.'
  }
];

const DHL_ADDITIONAL_CHARGES = [
  ['HGV Surcharge', 'Per Parcel', '£0.13'],
  ['Congestion Surcharge', 'Delivery within London postcodes', '£0.85 per parcel'],
  ['Isle of Wight / Scilly Isles', 'Delivery Surcharge', '£8.25 per parcel'],
  ['Handling Charge', 'For parcels exceeding the maximum weights and dimensions', '£16.50 per parcel'],
  ['Long Length', 'For parcels with a length over 1.2m', '1.4m £5.75 · 1.6m £8.25 · 1.8m £12.00 · 2.0m £22.50 · 2.4m £29.50 · 2.8m £48.95 · 3.2m £72.25 · 3.4m £95.00'],
  ['Over Weight', 'For parcels in excess of 30kg', '30.00 - 31.99kg £25.95 · 31.99 - 33.99kg £30.55 · 33.99 - 35.99kg £44.95 · 36kg+ £57.25'],
  ['Return to Sender', 'Return of Undeliverable parcels', '£5.25 per parcel'],
  ['Extended Liability', 'Cover for up to £1000 per consignment', '£5.18 per consignment'],
  ['Delivery to BFPO', 'Deliveries to British Forces PO', '£11.49 per parcel'],
  ['Swap Out', 'Exchange on Delivery', '£5.75 per parcel'],
  ['Returns', 'Collected Returns', 'Zone Price x 2 + £5.25'],
  ['Returns', 'Drop to Shop Returns Zones A & B', '£4.95 + Fuel'],
  ['Manual Handling Charge', 'When total consignment weight exceeds 100kg', '£14.50'],
  ['Nothing to Collect', 'When you have nothing to collect', '£15.00 per collection']
];

const DHL_OFFSHORE_NOTES = {
  lead: '*Delivery to the Scottish Islands is 2-5 days, Scottish Highlands, Northern Ireland, Isle of Man and Channel Islands are 2-3 days.',
  highlandsTitle: 'Scottish Highlands',
  highlandsPostcodes: 'FK17-21, IV1-39, IV52-54, IV63, KW1-14, PA21-40 (excluding PA38), PH4-41, PH49-50, AB36-38, AB55-56',
  islandsTitle: 'Scottish Islands',
  islandsPostcodes: 'HS1-9, IV40-51, IV55-56, KA27-28, KW15-17, PA20, PA38, PA41-49, PA60-78, PH42-44, ZE1-3',
  congestionTitle: 'Congestion Zone',
  congestionPostcodes: 'E1 6, E1 7, E1 8, EC1, EC2, EC3, EC4, N1 9, NW1 2, NW1 3, NW1 5, SE1, SE11, SW1, W1, W2 2, WC1, WC2'
};

const DHL_INSURANCE_NOTE =
  'Insurance: Standard Liability is £75.00 per Shipment/Consignment. Standard insurance covers DAMAGED and LOST items, up to a cost (cost price of item) of £75.00 per consignment. You must notify us in writing of any claim for Loss within 7 days of the date of the relevant Order entering the network otherwise your claim will be rejected, we may require you to back up your claim by providing us with any relevant information about the relevant Parcel and or Goods including but not limited to proof of the value of the Goods; the cost price of the Goods and related proof including receipts.';

function formatGbp(pence) {
  if (pence === null || pence === undefined) return 'N/A';
  return '£' + (Number(pence || 0) / 100).toFixed(2);
}

function buildDhlRateCardData({
  customer,
  calculatedRates = [],
  overridePct = null,
  mode = 'drivers_only',
  year = 2027,
  priceOverridesPence = {}
}) {
  const dhlRates = calculatedRates.filter(r => {
    const cc = (r.courier_code || '').toUpperCase();
    return cc === 'DHL' || cc === 'DHLC2C';
  });

  const applyPrice = (basePence, defaultPct) => {
    if (basePence === null || basePence === undefined) return null;
    const pct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
      ? Number(overridePct)
      : Number(defaultPct || 0);
    return Math.round(Number(basePence) * (1 + pct / 100));
  };

  const findRow = (serviceName, zoneName) => {
    return dhlRates.find(r => {
      const sMatch = (r.service_name || '').toLowerCase() === serviceName.toLowerCase();
      const zMatch = !zoneName || (r.zone_name || '').toLowerCase() === zoneName.toLowerCase();
      return sMatch && zMatch;
    });
  };

  const sampleAppliedPct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
    ? Number(overridePct)
    : (dhlRates[0]?.applied_percent ?? 0);

  const getNewFirst = r => {
    if (!r) return null;
    return overridePct !== null ? applyPrice(r.old_price, sampleAppliedPct) : Number(r.new_price);
  };
  const getNewSub = r => {
    if (!r || r.old_sub_price === null || r.old_sub_price === undefined || Number(r.old_sub_price) <= 0) return null;
    return overridePct !== null ? applyPrice(r.old_sub_price, sampleAppliedPct) : Number(r.new_sub_price);
  };

  // Key Driver 1: DHL Next Day Zone A & B (1st + Sub)
  const zoneABRow = findRow('DHL Ecommerce Parcel', 'Zone A') || findRow('DHL Ecommerce Parcel', 'Zone B');
  const abFirstPence = zoneABRow ? getNewFirst(zoneABRow) : STANDARD_DHL_2027_PENCE.zone_ab_first;
  const abSubFromApi = zoneABRow ? getNewSub(zoneABRow) : null;
  const abSubPence = abSubFromApi !== null
    ? abSubFromApi
    : (zoneABRow ? abFirstPence : STANDARD_DHL_2027_PENCE.zone_ab_sub);

  // Zone C & D
  const zoneCRow = findRow('DHL Ecommerce Parcel', 'Zone C');
  const zoneDRow = findRow('DHL Ecommerce Parcel', 'Zone D');
  const resolveZone = (row, stdFirstKey, stdSubKey) => {
    if (mode === 'all_bespoke' && row) {
      const first = getNewFirst(row);
      const sub = getNewSub(row) ?? first;
      return { first_pence: first, sub_pence: sub };
    }
    return {
      first_pence: STANDARD_DHL_2027_PENCE[stdFirstKey],
      sub_pence: STANDARD_DHL_2027_PENCE[stdSubKey]
    };
  };
  const zoneCPrices = resolveZone(zoneCRow, 'zone_c_first', 'zone_c_sub');
  const zoneDPrices = resolveZone(zoneDRow, 'zone_d_first', 'zone_d_sub');

  // Key Drivers 2-4: BagIt Small / Medium / Large
  const bagSmallRow = findRow('DHL Ecommerce Bagit Small', 'Zone A') || findRow('DHL Ecommerce Bagit Small', 'Zone B');
  const bagMedRow = findRow('DHL Ecommerce Bagit Medium', 'Zone A') || findRow('DHL Ecommerce Bagit Medium', 'Zone B');
  const bagLargeRow = findRow('DHL Ecommerce Bagit Large', 'Zone A') || findRow('DHL Ecommerce Bagit Large', 'Zone B');

  const mainRows = [
    {
      key: 'zone_ab',
      service: 'DHL Next Day Zone A & B',
      first_pence: abFirstPence,
      sub_pence: abSubPence,
      has_sub: true,
      max_weight: '30kg',
      max_length: '120cm',
      extra_kg: '£0.32'
    },
    {
      key: 'zone_c',
      service: 'DHL Zone C',
      first_pence: zoneCPrices.first_pence,
      sub_pence: zoneCPrices.sub_pence,
      has_sub: true,
      max_weight: '30kg',
      max_length: '120cm',
      extra_kg: '£0.58'
    },
    {
      key: 'zone_d',
      service: 'DHL Zone D',
      first_pence: zoneDPrices.first_pence,
      sub_pence: zoneDPrices.sub_pence,
      has_sub: true,
      max_weight: '30kg',
      max_length: '120cm',
      extra_kg: '£0.58'
    },
    {
      key: 'bagit_small',
      service: 'DHL Small BagIt Zones A & B',
      first_pence: bagSmallRow ? getNewFirst(bagSmallRow) : STANDARD_DHL_2027_PENCE.bagit_small,
      sub_pence: null,
      has_sub: false,
      max_weight: '1kg',
      max_length: '',
      extra_kg: ''
    },
    {
      key: 'bagit_medium',
      service: 'DHL Medium BagIt Zones A & B',
      first_pence: bagMedRow ? getNewFirst(bagMedRow) : STANDARD_DHL_2027_PENCE.bagit_medium,
      sub_pence: null,
      has_sub: false,
      max_weight: '2kg',
      max_length: '',
      extra_kg: ''
    },
    {
      key: 'bagit_large',
      service: 'DHL Large BagIt Zones A & B',
      first_pence: bagLargeRow ? getNewFirst(bagLargeRow) : STANDARD_DHL_2027_PENCE.bagit_large,
      sub_pence: null,
      has_sub: false,
      max_weight: '5kg',
      max_length: '',
      extra_kg: ''
    }
  ];

  // Optional account-specific services: DHL Parcel Leave Safe & DHL Next Day Perishable
  const leaveSafeAB = findRow('DHL Parcel Leave Safe', 'Mainland') || findRow('DHL Parcel Leave Safe', 'Zone A') || findRow('DHL Parcel Leave Safe', 'Zone B');
  if (leaveSafeAB) {
    const lsSub = getNewSub(leaveSafeAB);
    mainRows.push({
      key: 'leave_safe_ab',
      service: 'DHL Leave Safe Zones A & B',
      first_pence: getNewFirst(leaveSafeAB),
      sub_pence: lsSub,
      has_sub: lsSub !== null,
      max_weight: '30kg',
      max_length: '120cm',
      extra_kg: '£0.32'
    });
  }

  const perishableAB = findRow('DHL Next Day Perishable', 'Zone A') || findRow('DHL Next Day Perishable', 'Zone B') || findRow('DHL Next Day Perishable', 'Mainland');
  if (perishableAB) {
    const perSub = getNewSub(perishableAB);
    mainRows.push({
      key: 'perishable_ab',
      service: 'DHL Next Day Perishable Zones A & B',
      first_pence: getNewFirst(perishableAB),
      sub_pence: perSub,
      has_sub: perSub !== null,
      max_weight: '30kg',
      max_length: '120cm',
      extra_kg: '£0.32'
    });
  }

  // Timed Services Surcharge Per Parcel
  const resolveTimed = (stdKey, svcName) => {
    if (mode === 'all_bespoke' && zoneABRow) {
      const r = findRow(svcName, 'Zone A') || findRow(svcName, 'Zone B');
      if (r) {
        const diff = getNewFirst(r) - abFirstPence;
        if (diff > 0) return diff;
      }
    }
    return STANDARD_DHL_2027_PENCE[stdKey];
  };

  const timedRows = [
    { key: 'timed_pre_noon', service: 'Next Day Pre Noon', price_pence: resolveTimed('timed_pre_noon', 'DHL Ecommerce Parcel 12.00') },
    { key: 'timed_1030', service: 'Next Day 10:30am', price_pence: resolveTimed('timed_1030', 'DHL Ecommerce Parcel 10.30') },
    { key: 'timed_0900', service: 'Next Day 09:00am', price_pence: resolveTimed('timed_0900', 'DHL Ecommerce Parcel 09.00') },
    { key: 'timed_sat', service: 'Saturday', price_pence: resolveTimed('timed_sat', 'DHL Ecommerce Saturday') },
    { key: 'timed_sat_1030', service: 'Saturday 10:30am', price_pence: resolveTimed('timed_sat_1030', 'DHL Ecommerce Saturday 10.30') },
    { key: 'timed_sat_0900', service: 'Saturday 09:00am', price_pence: resolveTimed('timed_sat_0900', 'DHL Ecommerce Saturday 09.00') }
  ];

  // Apply inline manual overrides (key for first/timed, key + '_sub' for sub box)
  for (const r of mainRows) {
    if (priceOverridesPence[r.key] !== undefined && priceOverridesPence[r.key] !== null) {
      r.first_pence = Math.round(Number(priceOverridesPence[r.key]));
    }
    const subKey = `${r.key}_sub`;
    if (r.has_sub && priceOverridesPence[subKey] !== undefined && priceOverridesPence[subKey] !== null) {
      r.sub_pence = Math.round(Number(priceOverridesPence[subKey]));
    }
    r.first_formatted = formatGbp(r.first_pence);
    r.sub_formatted = r.has_sub ? formatGbp(r.sub_pence) : 'N/A';
  }
  for (const t of timedRows) {
    if (priceOverridesPence[t.key] !== undefined && priceOverridesPence[t.key] !== null) {
      t.price_pence = Math.round(Number(priceOverridesPence[t.key]));
    }
    t.price_formatted = formatGbp(t.price_pence);
  }

  return {
    carrier: 'DHL',
    title: 'DHL Domestic Rate Sheet',
    sheetTitle: `Moov Parcel DHL Domestic First & Sub Rate Sheet ${year}`,
    year,
    mode,
    readOnlySimulation: true,
    customer: {
      dc_id: customer?.dc_id || '',
      name: customer?.name || customer?.dc_id || 'Customer',
      applied_percent: sampleAppliedPct,
      has_dhl_rates: dhlRates.length > 0
    },
    mainRows,
    timedRows,
    surcharges: DHL_SURCHARGES,
    sections: DHL_SECTIONS,
    additionalCharges: DHL_ADDITIONAL_CHARGES,
    offshoreNotes: DHL_OFFSHORE_NOTES,
    insuranceNote: DHL_INSURANCE_NOTE
  };
}

// ============================================================================
// Native Word (.docx) Document Builder — Moov Parcel Brand Identity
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
    size = 19,
    colSpan = 1,
    font = 'Mulish'
  } = opts;

  return new TableCell({
    columnSpan: colSpan,
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    borders: BORDER_MOOV,
    margins: { top: 85, bottom: 85, left: 120, right: 120 },
    children: [
      new Paragraph({
        alignment: align,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: String(text ?? ''), bold, color, size, font })]
      })
    ]
  });
}

async function generateDhlRateCardDocxBuffer(card) {
  const headerImgPath = path.join(__dirname, '../public/brand/moov-header.png');
  const footerImgPath = path.join(__dirname, '../public/brand/moov-footer.png');
  const dimImgPath = path.join(__dirname, '../public/brand/dhl-dim-weight.jpg');
  const mapImgPath = path.join(__dirname, '../public/brand/dhl-zone-map.jpg');

  const bannerTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          makeCell(card.customer.name, { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 40, size: 22, font: 'Jost' }),
          makeCell(card.sheetTitle, { bold: true, color: MOOV_INDIGO, fill: 'FFFFFF', widthPct: 60, size: 20, align: AlignmentType.RIGHT, font: 'Jost' })
        ]
      })
    ]
  });

  const mainTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Service', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 30, font: 'Jost' }),
          makeCell('UK Mainland', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 14, align: AlignmentType.RIGHT, font: 'Jost' }),
          makeCell('UK Mainland Sub Boxes', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 18, align: AlignmentType.RIGHT, font: 'Jost' }),
          makeCell('Max Weight', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 13, align: AlignmentType.CENTER, font: 'Jost' }),
          makeCell('Max Length', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 13, align: AlignmentType.CENTER, font: 'Jost' }),
          makeCell('Extra KG', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 12, align: AlignmentType.RIGHT, font: 'Jost' })
        ]
      }),
      ...card.mainRows.map((r, idx) =>
        new TableRow({
          children: [
            makeCell(r.service, { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 30 }),
            makeCell(r.first_formatted, { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 14, align: AlignmentType.RIGHT }),
            makeCell(r.sub_formatted, { bold: r.has_sub, color: r.has_sub ? MOOV_NAVY : '64748B', fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 18, align: AlignmentType.RIGHT }),
            makeCell(r.max_weight, { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 13, align: AlignmentType.CENTER }),
            makeCell(r.max_length, { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 13, align: AlignmentType.CENTER }),
            makeCell(r.extra_kg, { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 12, align: AlignmentType.RIGHT })
          ]
        })
      )
    ]
  });

  const timedTable = new Table({
    width: { size: 60, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Timed Services', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 60, font: 'Jost' }),
          makeCell('Surcharge Per Parcel', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 40, align: AlignmentType.RIGHT, font: 'Jost' })
        ]
      }),
      ...card.timedRows.map((t, idx) =>
        new TableRow({
          children: [
            makeCell(t.service, { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 60 }),
            makeCell(t.price_formatted, { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 40, align: AlignmentType.RIGHT })
          ]
        })
      )
    ]
  });

  const surchargesTable = new Table({
    width: { size: 60, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [makeCell('Surcharges', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, colSpan: 2, font: 'Jost' })] }),
      ...card.surcharges.map((s, idx) =>
        new TableRow({
          children: [
            makeCell(s.label, { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 60 }),
            makeCell(s.value, { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 40, align: AlignmentType.RIGHT })
          ]
        })
      )
    ]
  });

  const additionalChargesTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Charge Type', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 24, font: 'Jost' }),
          makeCell('Description', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 44, font: 'Jost' }),
          makeCell('Additional Rate (£)', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 32, align: AlignmentType.RIGHT, font: 'Jost' })
        ]
      }),
      ...card.additionalCharges.map((row, idx) =>
        new TableRow({
          children: [
            makeCell(row[0], { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 24, size: 18 }),
            makeCell(row[1], { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 44, size: 18 }),
            makeCell(row[2], { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 32, align: AlignmentType.RIGHT, size: 18 })
          ]
        })
      ),
      new TableRow({
        children: [makeCell(card.insuranceNote, { fill: 'FEF2F2', color: '7F1D1D', colSpan: 3, size: 17 })]
      })
    ]
  });

  const children = [
    ...(fs.existsSync(headerImgPath)
      ? [
          new Paragraph({
            spacing: { before: 0, after: 140 },
            children: [new ImageRun({ data: fs.readFileSync(headerImgPath), transformation: { width: 680, height: 81 }, type: 'png' })]
          })
        ]
      : []),
    new Paragraph({
      spacing: { before: 20, after: 120 },
      children: [new TextRun({ text: card.title, bold: true, size: 34, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    bannerTable,
    new Paragraph({ spacing: { before: 160, after: 40 }, children: [] }),
    mainTable,
    new Paragraph({ spacing: { before: 160, after: 40 }, children: [] }),
    timedTable,
    new Paragraph({ spacing: { before: 140, after: 40 }, children: [] }),
    surchargesTable,
    new Paragraph({
      spacing: { before: 100, after: 160 },
      children: [new TextRun({ text: 'All prices shown exclude VAT.', italics: true, size: 18, color: '666666', font: 'Mulish' })]
    }),
    ...(fs.existsSync(dimImgPath)
      ? [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 120, after: 160 },
            children: [new ImageRun({ data: fs.readFileSync(dimImgPath), transformation: { width: 520, height: 194 }, type: 'jpg' })]
          })
        ]
      : []),
    ...card.sections.flatMap(sec => [
      new Paragraph({
        spacing: { before: 120, after: 30 },
        children: [new TextRun({ text: sec.title, bold: true, size: 22, color: MOOV_INDIGO, font: 'Jost' })]
      }),
      new Paragraph({
        spacing: { before: 0, after: 100 },
        children: [new TextRun({ text: sec.body, size: 19, color: MOOV_NAVY, font: 'Mulish' })]
      })
    ]),
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 180, after: 90 },
      children: [new TextRun({ text: 'Additional Charges', bold: true, size: 24, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    additionalChargesTable,
    ...(fs.existsSync(mapImgPath)
      ? [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 200, after: 140 },
            children: [new ImageRun({ data: fs.readFileSync(mapImgPath), transformation: { width: 320, height: 392 }, type: 'jpg' })]
          })
        ]
      : []),
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 140, after: 60 },
      children: [new TextRun({ text: 'UK & Offshore Notes', bold: true, size: 22, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 80 },
      children: [new TextRun({ text: card.offshoreNotes.lead, italics: true, size: 18, color: MOOV_NAVY, font: 'Mulish' })]
    }),
    new Paragraph({
      spacing: { before: 40, after: 20 },
      children: [new TextRun({ text: card.offshoreNotes.highlandsTitle, bold: true, size: 18, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 70 },
      children: [new TextRun({ text: card.offshoreNotes.highlandsPostcodes, size: 17, color: MOOV_NAVY, font: 'Mulish' })]
    }),
    new Paragraph({
      spacing: { before: 40, after: 20 },
      children: [new TextRun({ text: card.offshoreNotes.islandsTitle, bold: true, size: 18, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 70 },
      children: [new TextRun({ text: card.offshoreNotes.islandsPostcodes, size: 17, color: MOOV_NAVY, font: 'Mulish' })]
    }),
    new Paragraph({
      spacing: { before: 40, after: 20 },
      children: [new TextRun({ text: card.offshoreNotes.congestionTitle, bold: true, size: 18, color: MOOV_INDIGO, font: 'Jost' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 140 },
      children: [new TextRun({ text: card.offshoreNotes.congestionPostcodes, size: 17, color: MOOV_NAVY, font: 'Mulish' })]
    }),
    ...(fs.existsSync(footerImgPath)
      ? [
          new Paragraph({
            spacing: { before: 180, after: 40 },
            children: [new ImageRun({ data: fs.readFileSync(footerImgPath), transformation: { width: 680, height: 81 }, type: 'png' })]
          })
        ]
      : []),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 30, after: 0 },
      children: [new TextRun({ text: 'Moov Parcel | DHL Domestic Rate Sheet   •   www.moovparcel.co.uk', bold: true, size: 18, color: MOOV_INDIGO, font: 'Jost' })]
    })
  ];

  const doc = new Document({
    sections: [
      {
        properties: { page: { margin: { top: 640, right: 680, bottom: 640, left: 680 } } },
        children
      }
    ]
  });

  return Packer.toBuffer(doc);
}

// ============================================================================
// Crisp Vector PDF Builder (Headless Chromium — full-bleed Moov styling)
// ============================================================================
const { getPdfBrowser } = require('./rateCardDpd');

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

function buildDhlRateCardPdfHtml(card) {
  const headerUri = fileToDataUri(path.join(__dirname, '../public/brand/moov-header.png'), 'image/png');
  const footerUri = fileToDataUri(path.join(__dirname, '../public/brand/moov-footer.png'), 'image/png');
  const dhlLogoUri = fileToDataUri(path.join(__dirname, '../public/logos/dhl.svg'), 'image/svg+xml');
  const dimUri = fileToDataUri(path.join(__dirname, '../public/brand/dhl-dim-weight.jpg'), 'image/jpeg');
  const mapUri = fileToDataUri(path.join(__dirname, '../public/brand/dhl-zone-map.jpg'), 'image/jpeg');

  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Jost:wght@600;700&family=Mulish:wght@400;600;700;800&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    @page { size: A4; margin: 0; }
    body {
      font-family: 'Mulish', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
      color: #171b2d;
      background: #ffffff;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
      font-size: 10.5px;
      line-height: 1.4;
    }
    .hero-banner { width: 100%; background: #171b2d; overflow: hidden; }
    .hero-banner img { width: 100%; height: auto; display: block; }
    .page-pad { padding: 14px 28px 14px 28px; }
    .page2-wrap { break-before: page; page-break-before: always; padding: 26px 28px 16px 28px; }
    .page3-wrap {
      break-before: page;
      page-break-before: always;
      min-height: 296.5mm;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
    }
    .page3-body { padding: 26px 28px 14px 28px; }
    .title-row { display: flex; align-items: center; justify-content: space-between; margin-bottom: 10px; }
    .title-row h1 { font-family: 'Jost', sans-serif; font-size: 22px; font-weight: 700; color: #26166f; }
    .logo-tile { width: 38px; height: 38px; border-radius: 9px; overflow: hidden; box-shadow: 0 2px 6px rgba(23,27,45,0.12); }
    .logo-tile img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .cust-pill {
      display: flex; border: 1.5px solid #26166f; border-radius: 10px; overflow: hidden;
      margin-bottom: 14px; font-family: 'Jost', sans-serif; font-size: 12.5px; font-weight: 600;
    }
    .cust-pill .cust-name { width: 38%; background: #26166f; color: #1dfb9d; padding: 8px 14px; }
    .cust-pill .sheet-name { width: 62%; background: #fff; color: #26166f; padding: 8px 14px; text-align: right; }
    .table-card {
      border: 1px solid rgba(38, 22, 111, 0.35); border-radius: 10px; overflow: hidden;
      margin-bottom: 13px; break-inside: avoid; page-break-inside: avoid;
    }
    .table-card.half { width: 58%; }
    table { width: 100%; border-collapse: collapse; font-size: 10.5px; }
    thead tr { background: #26166f; color: #1dfb9d; font-family: 'Jost', sans-serif; }
    thead th { padding: 7.5px 10px; font-weight: 600; text-align: left; font-size: 11px; }
    tbody tr { border-top: 1px solid #d5d1eb; background: #ffffff; }
    tbody tr.zebra { background: #f6f5fb; }
    tbody td { padding: 6px 10px; color: #171b2d; }
    .svc { font-weight: 800; color: #26166f; }
    .num-r { text-align: right; font-weight: 700; white-space: nowrap; }
    .num-c { text-align: center; }
    .muted { color: #64748b; font-weight: 600; }
    .vat-note { font-size: 10px; font-style: italic; color: #64748b; margin-top: -6px; margin-bottom: 10px; }
    .dim-wrap { text-align: center; margin-top: 8px; }
    .dim-wrap img { max-width: 82%; height: auto; border-radius: 10px; }
    .section-title { font-family: 'Jost', sans-serif; font-size: 15px; font-weight: 700; color: #26166f; margin: 12px 0 6px 0; }
    .info-card { margin-bottom: 10px; break-inside: avoid; page-break-inside: avoid; }
    .info-card h3 { font-family: 'Jost', sans-serif; font-size: 12.5px; font-weight: 700; color: #26166f; margin-bottom: 2px; }
    .info-card p { font-size: 10.5px; color: #171b2d; }
    .map-notes-grid { display: flex; gap: 18px; align-items: flex-start; }
    .map-col { width: 42%; text-align: center; }
    .map-col img { width: 100%; height: auto; border-radius: 10px; }
    .notes-col { width: 58%; background: #f6f5fb; border: 1px solid #d5d1eb; border-radius: 10px; padding: 12px 14px; }
    .notes-col .sub { font-family: 'Jost', sans-serif; font-weight: 600; color: #26166f; margin-top: 7px; font-size: 11px; }
    .insurance-cell {
      background: #fef2f2; border-top: 1.5px solid #fca5a5;
      padding: 10px 12px !important; font-size: 10px; line-height: 1.45; color: #7f1d1d;
    }
    .footer-banner { position: relative; width: 100%; background: #171b2d; overflow: hidden; }
    .footer-banner img { width: 100%; height: auto; display: block; }
    .footer-overlay {
      position: absolute; inset: 0; display: flex; align-items: center; justify-content: space-between;
      padding: 0 22px; font-family: 'Jost', sans-serif; font-size: 11.5px; font-weight: 600; color: #1dfb9d;
    }
  </style>
</head>
<body>
  ${headerUri ? `<div class="hero-banner"><img src="${headerUri}" alt="Moov Parcel" /></div>` : ''}

  <div class="page-pad">
    <div class="title-row">
      <h1>${escapeHtml(card.title)}</h1>
      ${dhlLogoUri ? `<div class="logo-tile"><img src="${dhlLogoUri}" alt="DHL" /></div>` : ''}
    </div>

    <div class="cust-pill">
      <div class="cust-name">${escapeHtml(card.customer.name)}</div>
      <div class="sheet-name">${escapeHtml(card.sheetTitle)}</div>
    </div>

    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th style="width: 28%;">Service</th>
            <th class="num-r" style="width: 14%;">UK Mainland</th>
            <th class="num-r" style="width: 20%;">UK Mainland Sub Boxes</th>
            <th class="num-c" style="width: 13%;">Max Weight</th>
            <th class="num-c" style="width: 13%;">Max Length</th>
            <th class="num-r" style="width: 12%;">Extra KG</th>
          </tr>
        </thead>
        <tbody>
          ${card.mainRows
            .map(
              (r, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc">${escapeHtml(r.service)}</td>
              <td class="num-r">${escapeHtml(r.first_formatted)}</td>
              <td class="num-r ${r.has_sub ? '' : 'muted'}">${escapeHtml(r.sub_formatted)}</td>
              <td class="num-c">${escapeHtml(r.max_weight)}</td>
              <td class="num-c">${escapeHtml(r.max_length)}</td>
              <td class="num-r">${escapeHtml(r.extra_kg)}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>

    <div class="table-card half">
      <table>
        <thead>
          <tr>
            <th style="width: 58%;">Timed Services</th>
            <th class="num-r" style="width: 42%;">Surcharge Per Parcel</th>
          </tr>
        </thead>
        <tbody>
          ${card.timedRows
            .map(
              (t, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc">${escapeHtml(t.service)}</td>
              <td class="num-r">${escapeHtml(t.price_formatted)}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>

    <div class="table-card half">
      <table>
        <thead><tr><th colspan="2">Surcharges</th></tr></thead>
        <tbody>
          ${card.surcharges
            .map(
              (s, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc" style="width: 58%;">${escapeHtml(s.label)}</td>
              <td class="num-r" style="width: 42%;">${escapeHtml(s.value)}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>
    <div class="vat-note">All prices shown exclude VAT.</div>

    ${dimUri ? `<div class="dim-wrap"><img src="${dimUri}" alt="Dimensional Weight Formula" /></div>` : ''}
  </div>

  <div class="page2-wrap">
    ${card.sections
      .map(
        sec => `
      <div class="info-card">
        <h3>${escapeHtml(sec.title)}</h3>
        <p>${escapeHtml(sec.body)}</p>
      </div>`
      )
      .join('')}

    <div class="section-title">Additional Charges</div>
    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th style="width: 24%;">Charge Type</th>
            <th style="width: 44%;">Description</th>
            <th class="num-r" style="width: 32%;">Additional Rate (£)</th>
          </tr>
        </thead>
        <tbody>
          ${card.additionalCharges
            .map(
              (row, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc">${escapeHtml(row[0])}</td>
              <td>${escapeHtml(row[1])}</td>
              <td class="num-r" style="white-space: normal;">${escapeHtml(row[2])}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>
  </div>

  <div class="page3-wrap">
    <div class="page3-body">
      <div class="map-notes-grid">
        ${mapUri ? `<div class="map-col"><img src="${mapUri}" alt="DHL UK Zones Map" /></div>` : ''}
        <div class="notes-col">
          <div class="section-title" style="margin-top: 0;">UK &amp; Offshore Notes</div>
          <p style="font-style: italic; margin-bottom: 6px;">${escapeHtml(card.offshoreNotes.lead)}</p>
          <div class="sub">${escapeHtml(card.offshoreNotes.highlandsTitle)}</div>
          <div style="font-size: 10px;">${escapeHtml(card.offshoreNotes.highlandsPostcodes)}</div>
          <div class="sub">${escapeHtml(card.offshoreNotes.islandsTitle)}</div>
          <div style="font-size: 10px;">${escapeHtml(card.offshoreNotes.islandsPostcodes)}</div>
          <div class="sub">${escapeHtml(card.offshoreNotes.congestionTitle)}</div>
          <div style="font-size: 10px;">${escapeHtml(card.offshoreNotes.congestionPostcodes)}</div>
        </div>
      </div>

      <div class="table-card" style="margin-top: 18px;">
        <table>
          <tbody>
            <tr>
              <td class="insurance-cell">${escapeHtml(card.insuranceNote)}</td>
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
              <span>Moov Parcel | DHL Domestic Rate Sheet</span>
              <span>www.moovparcel.co.uk</span>
            </div>
          </div>`
        : ''
    }
  </div>
</body>
</html>`;
}

async function generateDhlRateCardPdfBuffer(card) {
  const browser = await getPdfBrowser();
  const page = await browser.newPage();
  try {
    const html = buildDhlRateCardPdfHtml(card);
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
  STANDARD_DHL_2027_PENCE,
  buildDhlRateCardData,
  generateDhlRateCardDocxBuffer,
  generateDhlRateCardPdfBuffer
};
