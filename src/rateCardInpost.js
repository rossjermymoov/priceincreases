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

// Safe retail fallbacks (NEVER Moov cost prices £2.10 / £2.50 / £3.65)
const STANDARD_INPOST_2027_PENCE = {
  mini_48: 295,
  medium_48: 350,
  large_48: 475
};

const INPOST_SURCHARGES = [
  { label: 'Fuel Surcharge', value: '5%' }
];

const DELIVERY_EXPECTATIONS =
  'All of our InPost services come with photographic evidence of delivery and geo co-ordinates so that you can feel assured your parcels have arrived at the destination safely. All services offer these in-flight options at no additional cost: Nominate a safe place, preferred neighbour options, nominate a new delivery day, change delivery address, hold the parcel if you are on holiday, collect from depot or divert to a Yodel store. This means the receiver will be notified by SMS, email or Yodel app notifications about their parcel so that they can take control of their deliveries. Small / Medium Parcels will receive 3 delivery attempts, then redirect to the closest locker or select safeplace via Web / App. If delivered to a locker the parcel must be collected within 3 days.';

const INPOST_OVERVIEW = [
  ['Xpect Mini 48', '1-2 days', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Xpect Medium 48', '1-2 days', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Xpect Small 24', '1 day', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Xpect Medium 24', '1 day', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Highlands & Islands', '2-5 days', 'Monday - Friday', 'Yes', 'Yes', 'Yes'],
  ['Channel Islands', '2-5 days', 'Monday - Friday', 'No', 'No', 'No'],
  ['BFPO', '2-5 days', 'Monday - Friday', 'No', 'No', 'No'],
  ['Isle of Man', '2-5 days', 'Monday - Friday', 'Yes', 'Yes', 'Yes']
];

const CROSS_ZONAL_SURCHARGES = [
  ['Highlands & Islands', '£5.50'],
  ['Northern Ireland', '£2.50'],
  ['Isle of Man', '£5.50']
];

const INPOST_ADDITIONAL_CHARGES = [
  ['Aborted Van Collection', 'Attempted collection with nothing to collect', '£30.00'],
  ['Aborted Trailer Collection', 'Attempted collection with nothing to collect or cancellation post vehicles departure', '£450.00'],
  ['Repackaging', 'The packaging does not meet InPost Criteria', '£2.75'],
  ['Decarbonisation', 'Applies to all parcels', '£0.05'],
  ['Relabelling', 'If a label re-print is required', '£1.25'],
  ['Return to Sender', 'Return of Undeliverable parcels', '£4.25'],
  ['Non Machinable', 'Parcel can not be processed by automated sorting', '£1.50'],
  ['Prohibited and Restricted Items', 'Items entering the InPost Network', '£65.00'],
  ['Labels Cancelled', 'Labels cancelled and used after invoice raised', '£1.75'],
  ['Locker Expiry', 'Not Collected after 5 days', '£12.50'],
  ['ULEZ', 'Charge for deliveries to ULEZ postcodes', '£0.10']
];

const INPOST_OVERSIZE_CHARGES = [
  ['Out of Gauge 1', 'Parcels shipped above small dimension, weight or cube but within medium', '£3.25'],
  ['Out of Gauge 2', 'Parcels shipped above medium dimensions, weight or cube but within large', '£6.95'],
  ['Out of Gauge 3', 'Parcels shipped above 30kg, 120cm or above 0.16m³', '£25.00'],
  ['Incorrect Size / Weight Declaration', 'Where the actual weight or dimensions are greater than declared weight or dimensions and this moves the parcel to a higher pricing band for the product.', '£1.50']
];

const INPOST_TRANSIT_AREAS = [
  ['Aberdeen', 'AB10-16, AB21-25, AB30-34, AB39, AB41-43, AB51-53', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Sat'],
  ['Aberdeen', 'AB35, AB44-45, AB54', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Fri'],
  ['Aberdeen (Shetland)', 'ZE1-3', 'Xpect 2 hour advisory window, Inflight', '+5 working days', 'Mon to Fri'],
  ['Argyll', 'FK20, PA21-33, PA35-38, PA41, PH30-39, PH49-50', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Fri'],
  ['Argyll', 'PA20, PA34', 'Xpect 2 hour advisory window, Inflight', '+2 working days', 'Mon to Fri'],
  ['Argyll', 'HS9, PA42-49, PA60-78, PH40-44, PA80', 'Xpect 2 hour advisory window, Inflight', '+5 working days', 'Mon to Fri'],
  ['Carrickfergus', 'BT1-44, BT51-58, BT62-67', 'N/A', '+1 working day', 'Mon to Sat'],
  ['Channel Isles (Jersey & Guernsey)', 'All JE, GY1-8', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Sat'],
  ['Channel Isles (Sark)', 'GY10', 'N/A', '+5 working days', 'Wed & Fri'],
  ['Channel Isles (Alderney)', 'GY9', 'N/A', '+7 working days', 'Thursday'],
  ['Highlands', 'IV1-3, IV12, IV30-31, IV36', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Sat'],
  ['Highlands', 'AB36-38, AB55-56, AB99, IV4-11, IV13-20, IV28, IV32, IV63, KW1-4, KW5-14, PH20-26', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Fri'],
  ['Highlands', 'IV21-23, IV26-27, IV40, IV52-54', 'Xpect 2 hour advisory window, Inflight', '+2 working days', 'Mon to Fri'],
  ['Highlands', 'IV24-25', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Fri'],
  ['Highlands', 'HS1-8, IV41-49, IV51, IV55-56', 'Xpect 2 hour advisory window, Inflight', '+5 working days', 'Mon to Fri'],
  ['Isle of Man', 'All IM', 'Xpect 2 hour advisory window, Inflight', '+1 working day', 'Mon to Sat'],
  ['Isle of Wight', 'PO30-41', 'N/A', '+1 working day', 'Mon to Sat'],
  ['Kilmarnock', 'KA27-28', 'N/A', '+1 working day', 'Mon to Fri'],
  ['Livingston*', 'EH39-46, TD1-8, TD10-14', 'N/A', '+1 working day', 'Mon to Sat'],
  ['Omagh', 'BT45-49, BT60-61, BT68-71, BT74-82, BT92-94', 'N/A', '+1 working day', 'Mon to Fri'],
  ['Orkney', 'KW15-17', 'Xpect 2 hour advisory window, Inflight', '+5 working days', 'Mon to Fri'],
  ['Perth*', 'DD6-11, FK14, FK21, KY9-10, KY14-16, PH6-16', 'N/A', '+1 working day', 'Mon to Sat'],
  ['Perth', 'PH17-19, FK18-19', 'N/A', '+1 working day', 'Mon to Sat'],
  ['Truro (Scilly Isles)', 'TR21', 'Xpect 2 hour advisory window, Inflight', '+5 working days', 'Tues, Thurs & Sat'],
  ['Truro (Scilly Isles)', 'TR22-25', 'Xpect 2 hour advisory window, Inflight', '+6 working days', 'Mon to Fri']
];

const INPOST_INSURANCE_NOTE =
  'Insurance: Standard Liability is £25 per parcel. Standard insurance covers DAMAGED and LOST items, up to a cost (cost price of item) of £25 per parcel. You must notify us in writing of any claim for Loss within 14 days of the date of the relevant Order entering the network otherwise your claim will be rejected, we may require you to back up your claim by providing us with any relevant information about the relevant Parcel and or Goods including but not limited to proof of the value of the Goods; the cost price of the Goods and related proof including receipts.';

const INPOST_MIN_VOLUME_NOTE =
  'Minimum Volume Requirements: Your quote is based on the volumes as indicated above the quote using information that you provided to us. Should the minimum weekly volume not be met Moov Parcel reserves the right to apply additional charges relating to difference between quoted volumes and actual volumes. Please see terms and conditions for full details.';

function formatGbp(pence) {
  return '£' + (Number(pence || 0) / 100).toFixed(2);
}

function buildInpostRateCardData({
  customer,
  calculatedRates = [],
  overridePct = null,
  year = 2027,
  priceOverridesPence = {}
}) {
  const inpostRates = calculatedRates.filter(r => (r.courier_code || '').toUpperCase() === 'INPOST');

  const applyPrice = (basePence, defaultPct) => {
    if (basePence === null || basePence === undefined) return null;
    const pct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
      ? Number(overridePct)
      : Number(defaultPct || 0);
    return Math.round(Number(basePence) * (1 + pct / 100));
  };

  const findInpost = (svcPattern, zoneName = 'Mainland') => {
    return inpostRates.find(r => {
      const s = (r.service_name || '').toLowerCase();
      const z = (r.zone_name || '').toLowerCase();
      return s.includes(svcPattern) && z === zoneName.toLowerCase();
    });
  };

  const sampleAppliedPct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
    ? Number(overridePct)
    : (inpostRates[0]?.applied_percent ?? 0);

  const resolvePrice = (row, fallbackPence) => {
    if (!row) return fallbackPence;
    return overridePct !== null ? applyPrice(row.old_price, sampleAppliedPct) : Number(row.new_price);
  };

  const miniRow = findInpost('small', 'Mainland') || findInpost('mini', 'Mainland');
  const medRow = findInpost('medium', 'Mainland');
  const largeRow = findInpost('large', 'Mainland');

  const mainRows = [
    {
      key: 'mini_48',
      service: 'Mini 48',
      price_pence: resolvePrice(miniRow, STANDARD_INPOST_2027_PENCE.mini_48),
      max_weight: '3kg',
      max_dims: '19x25x40cm',
      max_cube: '0.019m³'
    },
    {
      key: 'medium_48',
      service: 'Medium 48',
      price_pence: resolvePrice(medRow, STANDARD_INPOST_2027_PENCE.medium_48),
      max_weight: '15kg',
      max_dims: '41x38x64cm',
      max_cube: '0.0997m³'
    },
    {
      key: 'large_48',
      service: 'Large 48',
      price_pence: resolvePrice(largeRow, STANDARD_INPOST_2027_PENCE.large_48),
      max_weight: '30kg',
      max_dims: '120cm L',
      max_cube: '0.16m³'
    }
  ];

  for (const r of mainRows) {
    if (priceOverridesPence[r.key] !== undefined && priceOverridesPence[r.key] !== null) {
      r.price_pence = Math.round(Number(priceOverridesPence[r.key]));
    }
    r.price_formatted = formatGbp(r.price_pence);
  }

  return {
    carrier: 'INPOST',
    title: 'InPost Domestic Rate Sheet',
    sheetTitle: `Moov Parcel InPost Domestic Rate Sheet ${year}`,
    year,
    readOnlySimulation: true,
    customer: {
      dc_id: customer?.dc_id || '',
      name: customer?.name || customer?.dc_id || 'Customer',
      applied_percent: sampleAppliedPct,
      has_inpost_rates: inpostRates.length > 0
    },
    mainRows,
    surcharges: INPOST_SURCHARGES,
    deliveryExpectations: DELIVERY_EXPECTATIONS,
    servicesOverview: INPOST_OVERVIEW,
    crossZonalSurcharges: CROSS_ZONAL_SURCHARGES,
    additionalCharges: INPOST_ADDITIONAL_CHARGES,
    oversizeCharges: INPOST_OVERSIZE_CHARGES,
    transitAreas: INPOST_TRANSIT_AREAS,
    insuranceNote: INPOST_INSURANCE_NOTE,
    minVolumeNote: INPOST_MIN_VOLUME_NOTE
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
    size = 18,
    colSpan = 1,
    font = 'Mulish'
  } = opts;

  return new TableCell({
    columnSpan: colSpan,
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    borders: BORDER_MOOV,
    margins: { top: 80, bottom: 80, left: 110, right: 110 },
    children: [
      new Paragraph({
        alignment: align,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: String(text ?? ''), bold, color, size, font })]
      })
    ]
  });
}

async function generateInpostRateCardDocxBuffer(card) {
  const headerImgPath = path.join(__dirname, '../public/brand/moov-header.png');
  const footerImgPath = path.join(__dirname, '../public/brand/moov-footer.png');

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

  const mainTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Service', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 26, font: 'Jost' }),
          makeCell('UK Mainland', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 18, align: AlignmentType.RIGHT, font: 'Jost' }),
          makeCell('Max Weight', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 16, align: AlignmentType.CENTER, font: 'Jost' }),
          makeCell('Max Dims', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 20, align: AlignmentType.CENTER, font: 'Jost' }),
          makeCell('Max Volume', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 20, align: AlignmentType.CENTER, font: 'Jost' })
        ]
      }),
      ...card.mainRows.map((r, idx) =>
        new TableRow({
          children: [
            makeCell(r.service, { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 26 }),
            makeCell(r.price_formatted, { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 18, align: AlignmentType.RIGHT }),
            makeCell(r.max_weight, { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 16, align: AlignmentType.CENTER }),
            makeCell(r.max_dims, { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 20, align: AlignmentType.CENTER }),
            makeCell(r.max_cube, { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 20, align: AlignmentType.CENTER })
          ]
        })
      )
    ]
  });

  const surchargesTable = new Table({
    width: { size: 52, type: WidthType.PERCENTAGE },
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

  const overviewTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('Service', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 24, size: 17, font: 'Jost' }),
          makeCell('Delivery', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 13, align: AlignmentType.CENTER, size: 17, font: 'Jost' }),
          makeCell('Delivery Days', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 18, align: AlignmentType.CENTER, size: 17, font: 'Jost' }),
          makeCell('2 Hour Delivery Window', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 15, align: AlignmentType.CENTER, size: 17, font: 'Jost' }),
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
              size: 17
            })
          )
        })
      )
    ]
  });

  const crossZonalTable = new Table({
    width: { size: 58, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [makeCell('Cross Zonal Surcharges Parcels', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, colSpan: 2, font: 'Jost' })] }),
      ...card.crossZonalSurcharges.map((row, idx) =>
        new TableRow({
          children: [
            makeCell(row[0], { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 65 }),
            makeCell(row[1], { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 35, align: AlignmentType.RIGHT })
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
          makeCell('Service', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 28, font: 'Jost' }),
          makeCell('Description', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 54, font: 'Jost' }),
          makeCell('Cost', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 18, align: AlignmentType.RIGHT, font: 'Jost' })
        ]
      }),
      ...card.additionalCharges.map((row, idx) =>
        new TableRow({
          children: [
            makeCell(row[0], { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 28, size: 17 }),
            makeCell(row[1], { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 54, size: 17 }),
            makeCell(row[2], { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 18, align: AlignmentType.RIGHT, size: 17 })
          ]
        })
      )
    ]
  });

  const oversizeTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [makeCell('Charges for Oversize Parcels', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, colSpan: 3, font: 'Jost' })] }),
      ...card.oversizeCharges.map((row, idx) =>
        new TableRow({
          children: [
            makeCell(row[0], { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 28, size: 17 }),
            makeCell(row[1], { fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 54, size: 17 }),
            makeCell(row[2], { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, widthPct: 18, align: AlignmentType.RIGHT, size: 17 })
          ]
        })
      )
    ]
  });

  const transitTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeCell('InPost Service Centre & Local Areas', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 20, size: 16, font: 'Jost' }),
          makeCell('Postcode District', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 32, size: 16, font: 'Jost' }),
          makeCell('Excluded Service Features', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 22, size: 16, font: 'Jost' }),
          makeCell('Transit Times', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 13, align: AlignmentType.CENTER, size: 16, font: 'Jost' }),
          makeCell('Delivery Days', { bold: true, color: MOOV_MINT, fill: MOOV_INDIGO, widthPct: 13, align: AlignmentType.CENTER, size: 16, font: 'Jost' })
        ]
      }),
      ...card.transitAreas.map((row, idx) =>
        new TableRow({
          children: [
            makeCell(row[0], { bold: true, color: MOOV_INDIGO, fill: idx % 2 === 1 ? ZEBRA_BG : null, size: 15 }),
            makeCell(row[1], { fill: idx % 2 === 1 ? ZEBRA_BG : null, size: 15 }),
            makeCell(row[2], { fill: idx % 2 === 1 ? ZEBRA_BG : null, size: 15 }),
            makeCell(row[3], { bold: true, fill: idx % 2 === 1 ? ZEBRA_BG : null, align: AlignmentType.CENTER, size: 15 }),
            makeCell(row[4], { fill: idx % 2 === 1 ? ZEBRA_BG : null, align: AlignmentType.CENTER, size: 15 })
          ]
        })
      ),
      new TableRow({
        children: [makeCell('No additional charges are applied for postcodes marked with an *', { fill: ZEBRA_BG, colSpan: 5, size: 15 })]
      }),
      new TableRow({
        children: [makeCell(card.insuranceNote, { fill: 'FEF2F2', color: '7F1D1D', colSpan: 5, size: 16 })]
      }),
      new TableRow({
        children: [makeCell(card.minVolumeNote, { fill: ZEBRA_BG, colSpan: 5, size: 16 })]
      })
    ]
  });

  const children = [
    ...(fs.existsSync(headerImgPath)
      ? [new Paragraph({ spacing: { before: 0, after: 140 }, children: [new ImageRun({ data: fs.readFileSync(headerImgPath), transformation: { width: 680, height: 81 }, type: 'png' })] })]
      : []),
    new Paragraph({ spacing: { before: 20, after: 120 }, children: [new TextRun({ text: card.title, bold: true, size: 34, color: MOOV_INDIGO, font: 'Jost' })] }),
    bannerTable,
    new Paragraph({ spacing: { before: 140, after: 40 }, children: [] }),
    mainTable,
    new Paragraph({ spacing: { before: 140, after: 40 }, children: [] }),
    surchargesTable,
    new Paragraph({ spacing: { before: 80, after: 120 }, children: [new TextRun({ text: 'All prices shown exclude VAT.', italics: true, size: 18, color: '666666', font: 'Mulish' })] }),
    new Paragraph({ spacing: { before: 80, after: 30 }, children: [new TextRun({ text: 'Delivery Expectations', bold: true, size: 22, color: MOOV_INDIGO, font: 'Jost' })] }),
    new Paragraph({ spacing: { before: 0, after: 120 }, children: [new TextRun({ text: card.deliveryExpectations, size: 18, color: MOOV_NAVY, font: 'Mulish' })] }),
    overviewTable,
    new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 180, after: 80 }, children: [new TextRun({ text: 'InPost Surcharges (Out of Area)', bold: true, size: 22, color: MOOV_INDIGO, font: 'Jost' })] }),
    crossZonalTable,
    new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 180, after: 80 }, children: [new TextRun({ text: 'Additional Charges', bold: true, size: 22, color: MOOV_INDIGO, font: 'Jost' })] }),
    additionalChargesTable,
    new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 180, after: 80 }, children: [new TextRun({ text: 'InPost Surcharges (Dimensions & Weight)', bold: true, size: 22, color: MOOV_INDIGO, font: 'Jost' })] }),
    oversizeTable,
    new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 180, after: 80 }, children: [new TextRun({ text: 'Additional Transit Days for All InPost UK Mainland, Remote Areas & Northern Ireland', bold: true, size: 21, color: MOOV_INDIGO, font: 'Jost' })] }),
    transitTable,
    ...(fs.existsSync(footerImgPath)
      ? [new Paragraph({ spacing: { before: 160, after: 40 }, children: [new ImageRun({ data: fs.readFileSync(footerImgPath), transformation: { width: 680, height: 81 }, type: 'png' })] })]
      : []),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 30, after: 0 }, children: [new TextRun({ text: 'Moov Parcel | InPost Domestic Rate Sheet   •   www.moovparcel.co.uk', bold: true, size: 18, color: MOOV_INDIGO, font: 'Jost' })] })
  ];

  const doc = new Document({
    sections: [{ properties: { page: { margin: { top: 640, right: 640, bottom: 640, left: 640 } } }, children }]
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

function buildInpostRateCardPdfHtml(card) {
  const headerUri = fileToDataUri(path.join(__dirname, '../public/brand/moov-header.png'), 'image/png');
  const footerUri = fileToDataUri(path.join(__dirname, '../public/brand/moov-footer.png'), 'image/png');
  const logoUri = fileToDataUri(path.join(__dirname, '../public/logos/inpost.svg'), 'image/svg+xml');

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
      font-size: 10px;
      line-height: 1.38;
    }
    .hero-banner { width: 100%; background: #171b2d; overflow: hidden; }
    .hero-banner img { width: 100%; height: auto; display: block; }
    .page-pad { padding: 14px 26px 12px 26px; }
    .page-break { break-before: page; page-break-before: always; padding: 24px 26px 14px 26px; }
    .last-page {
      break-before: page; page-break-before: always;
      min-height: 296.5mm; display: flex; flex-direction: column; justify-content: space-between;
    }
    .last-body { padding: 22px 26px 12px 26px; }
    .title-row { display: flex; align-items: center; justify-content: space-between; margin-bottom: 10px; }
    .title-row h1 { font-family: 'Jost', sans-serif; font-size: 22px; font-weight: 700; color: #26166f; }
    .logo-tile { width: 38px; height: 38px; border-radius: 9px; overflow: hidden; box-shadow: 0 2px 6px rgba(23,27,45,0.12); background: #fff; }
    .logo-tile img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .cust-pill {
      display: flex; border: 1.5px solid #26166f; border-radius: 10px; overflow: hidden;
      margin-bottom: 12px; font-family: 'Jost', sans-serif; font-size: 12.5px; font-weight: 600;
    }
    .cust-pill .cust-name { width: 40%; background: #26166f; color: #1dfb9d; padding: 8px 14px; }
    .cust-pill .sheet-name { width: 60%; background: #fff; color: #26166f; padding: 8px 14px; text-align: right; }
    .table-card {
      border: 1px solid rgba(38, 22, 111, 0.35); border-radius: 10px; overflow: hidden;
      margin-bottom: 12px; break-inside: avoid; page-break-inside: avoid;
    }
    .table-card.half { width: 52%; }
    table { width: 100%; border-collapse: collapse; font-size: 10px; }
    thead tr { background: #26166f; color: #1dfb9d; font-family: 'Jost', sans-serif; }
    thead th { padding: 7px 10px; font-weight: 600; text-align: left; font-size: 10.5px; }
    tbody tr { border-top: 1px solid #d5d1eb; background: #ffffff; }
    tbody tr.zebra { background: #f6f5fb; }
    tbody td { padding: 5.5px 10px; color: #171b2d; }
    .svc { font-weight: 800; color: #26166f; }
    .num-r { text-align: right; font-weight: 700; white-space: nowrap; }
    .num-c { text-align: center; }
    .vat-note { font-size: 9.5px; font-style: italic; color: #64748b; margin-top: -6px; margin-bottom: 10px; }
    .section-title { font-family: 'Jost', sans-serif; font-size: 14px; font-weight: 700; color: #26166f; margin: 10px 0 6px 0; }
    .expect-box {
      background: #f6f5fb; border: 1px solid #d5d1eb; border-radius: 10px; padding: 10px 12px;
      margin-bottom: 12px; font-size: 10px; line-height: 1.42;
    }
    .expect-box h3 { font-family: 'Jost', sans-serif; font-size: 12.5px; color: #26166f; margin-bottom: 3px; }
    .transit-table td, .transit-table th { padding: 4px 7px; font-size: 8.8px; }
    .insurance-cell {
      background: #fef2f2; border-top: 1.5px solid #fca5a5;
      padding: 8px 10px !important; font-size: 9.2px; line-height: 1.4; color: #7f1d1d;
    }
    .minvol-cell {
      background: #f6f5fb; border-top: 1px solid #d5d1eb;
      padding: 8px 10px !important; font-size: 9.2px; line-height: 1.4; color: #171b2d;
    }
    .footer-banner { position: relative; width: 100%; background: #171b2d; overflow: hidden; }
    .footer-banner img { width: 100%; height: auto; display: block; }
    .footer-overlay {
      position: absolute; inset: 0; display: flex; align-items: center; justify-content: space-between;
      padding: 0 22px; font-family: 'Jost', sans-serif; font-size: 11px; font-weight: 600; color: #1dfb9d;
    }
  </style>
</head>
<body>
  ${headerUri ? `<div class="hero-banner"><img src="${headerUri}" alt="Moov Parcel" /></div>` : ''}

  <div class="page-pad">
    <div class="title-row">
      <h1>${escapeHtml(card.title)}</h1>
      ${logoUri ? `<div class="logo-tile"><img src="${logoUri}" alt="InPost" /></div>` : ''}
    </div>

    <div class="cust-pill">
      <div class="cust-name">${escapeHtml(card.customer.name)}</div>
      <div class="sheet-name">${escapeHtml(card.sheetTitle)}</div>
    </div>

    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th style="width: 26%;">Service</th>
            <th class="num-r" style="width: 18%;">UK Mainland</th>
            <th class="num-c" style="width: 16%;">Max Weight</th>
            <th class="num-c" style="width: 20%;">Max Dims</th>
            <th class="num-c" style="width: 20%;">Max Volume</th>
          </tr>
        </thead>
        <tbody>
          ${card.mainRows
            .map(
              (r, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc">${escapeHtml(r.service)}</td>
              <td class="num-r">${escapeHtml(r.price_formatted)}</td>
              <td class="num-c">${escapeHtml(r.max_weight)}</td>
              <td class="num-c">${escapeHtml(r.max_dims)}</td>
              <td class="num-c">${escapeHtml(r.max_cube)}</td>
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
              <td class="svc" style="width: 60%;">${escapeHtml(s.label)}</td>
              <td class="num-r" style="width: 40%;">${escapeHtml(s.value)}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>
    <div class="vat-note">All prices shown exclude VAT.</div>

    <div class="expect-box">
      <h3>Delivery Expectations</h3>
      <p>${escapeHtml(card.deliveryExpectations)}</p>
    </div>

    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th style="width: 24%;">Service</th>
            <th class="num-c" style="width: 13%;">Delivery</th>
            <th class="num-c" style="width: 18%;">Delivery Days</th>
            <th class="num-c" style="width: 15%;">2 Hour Window</th>
            <th class="num-c" style="width: 15%;">In-Flight Options</th>
            <th class="num-c" style="width: 15%;">Notifications (Email, App &amp; SMS)</th>
          </tr>
        </thead>
        <tbody>
          ${card.servicesOverview
            .map(
              (row, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc">${escapeHtml(row[0])}</td>
              <td class="num-c">${escapeHtml(row[1])}</td>
              <td class="num-c">${escapeHtml(row[2])}</td>
              <td class="num-c" style="font-weight: 700; color: #26166f;">${escapeHtml(row[3])}</td>
              <td class="num-c" style="font-weight: 700; color: #26166f;">${escapeHtml(row[4])}</td>
              <td class="num-c" style="font-weight: 700; color: #26166f;">${escapeHtml(row[5])}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>
  </div>

  <div class="page-break">
    <div class="section-title" style="margin-top: 0;">InPost Surcharges (Out of Area)</div>
    <div class="table-card half">
      <table>
        <thead><tr><th colspan="2">Cross Zonal Surcharges Parcels</th></tr></thead>
        <tbody>
          ${card.crossZonalSurcharges
            .map(
              (row, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc" style="width: 65%;">${escapeHtml(row[0])}</td>
              <td class="num-r" style="width: 35%;">${escapeHtml(row[1])}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>

    <div class="section-title">Additional Charges</div>
    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th style="width: 28%;">Service</th>
            <th style="width: 54%;">Description</th>
            <th class="num-r" style="width: 18%;">Cost</th>
          </tr>
        </thead>
        <tbody>
          ${card.additionalCharges
            .map(
              (row, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc">${escapeHtml(row[0])}</td>
              <td>${escapeHtml(row[1])}</td>
              <td class="num-r">${escapeHtml(row[2])}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>

    <div class="section-title">InPost Surcharges (Dimensions &amp; Weight)</div>
    <div class="table-card">
      <table>
        <thead><tr><th colspan="3">Charges for Oversize Parcels</th></tr></thead>
        <tbody>
          ${card.oversizeCharges
            .map(
              (row, i) => `
            <tr class="${i % 2 === 1 ? 'zebra' : ''}">
              <td class="svc" style="width: 28%;">${escapeHtml(row[0])}</td>
              <td style="width: 54%;">${escapeHtml(row[1])}</td>
              <td class="num-r" style="width: 18%;">${escapeHtml(row[2])}</td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>
  </div>

  <div class="last-page">
    <div class="last-body">
      <div class="section-title" style="margin-top: 0;">Additional Transit Days for All InPost UK Mainland, Remote Areas &amp; Northern Ireland</div>
      <div class="table-card">
        <table class="transit-table">
          <thead>
            <tr>
              <th style="width: 20%;">InPost Service Centre &amp; Local Areas</th>
              <th style="width: 32%;">Postcode District</th>
              <th style="width: 22%;">Excluded Service Features</th>
              <th class="num-c" style="width: 13%;">Transit Times</th>
              <th class="num-c" style="width: 13%;">Delivery Days</th>
            </tr>
          </thead>
          <tbody>
            ${card.transitAreas
              .map(
                (row, i) => `
              <tr class="${i % 2 === 1 ? 'zebra' : ''}">
                <td class="svc">${escapeHtml(row[0])}</td>
                <td>${escapeHtml(row[1])}</td>
                <td>${escapeHtml(row[2])}</td>
                <td class="num-c" style="font-weight: 700;">${escapeHtml(row[3])}</td>
                <td class="num-c">${escapeHtml(row[4])}</td>
              </tr>`
              )
              .join('')}
            <tr>
              <td colspan="5" class="minvol-cell" style="font-weight: 700;">No additional charges are applied for postcodes marked with an *</td>
            </tr>
            <tr>
              <td colspan="5" class="insurance-cell">${escapeHtml(card.insuranceNote)}</td>
            </tr>
            <tr>
              <td colspan="5" class="minvol-cell">${escapeHtml(card.minVolumeNote)}</td>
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
              <span>Moov Parcel | InPost Domestic Rate Sheet</span>
              <span>www.moovparcel.co.uk</span>
            </div>
          </div>`
        : ''
    }
  </div>
</body>
</html>`;
}

async function generateInpostRateCardPdfBuffer(card) {
  const browser = await getPdfBrowser();
  const page = await browser.newPage();
  try {
    const html = buildInpostRateCardPdfHtml(card);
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
  STANDARD_INPOST_2027_PENCE,
  buildInpostRateCardData,
  generateInpostRateCardDocxBuffer,
  generateInpostRateCardPdfBuffer
};
