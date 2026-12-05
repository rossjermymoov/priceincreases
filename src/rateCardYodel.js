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
const { getPdfBrowser } = require('./rateCardDpd');

// Safe retail fallbacks (NEVER Moov cost prices)
const STANDARD_YODEL_2027_PENCE = {
  mini_48: 295,
  medium_48: 345,
  large_48: 495,
  mini_24: 335,
  medium_24: 395,
  large_24: 525
};

const YODEL_SURCHARGES = [
  { label: 'Fuel Surcharge', value: '11.5%' }
];

const DELIVERY_EXPECTATIONS =
  'All of our Yodel services come with photographic evidence of delivery and geo co-ordinates so that you can feel assured your parcels have arrived at the destination safely. All services offer these in-flight options at no additional cost: Nominate a safe place, preferred neighbour options, nominate a new delivery day, change delivery address, hold the parcel if you are on holiday, collect from depot or divert to a Yodel store. This means the receiver will be notified by SMS, email or Yodel app notifications about their parcel so that they can take control of their deliveries. Small / Medium Parcels will receive 1 delivery attempt, then redirect to the closest locker or select safeplace via Web / App. If delivered to a locker the parcel must be collected within 3 days.';

const NON_MACHINABLE_CRITERIA = [
  ['Length', '150', '1200'],
  ['Width', '100', '720'],
  ['Height', '15', '720'],
  ['Length + Width', '250', '1700'],
  ['Weight', '0.5kg', '30kg']
];

const SERVICES_OVERVIEW = [
  ['Xpect Mini 48', '1-2 days', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Xpect Medium 48', '1-2 days', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Xpect Small 24', '1 day', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Xpect Medium 24', '1 day', 'Monday - Saturday', 'Yes', 'Yes', 'Yes'],
  ['Highlands & Islands', '2-5 days', 'Monday - Friday', 'Yes', 'Yes', 'Yes'],
  ['Channel Islands', '2-5 days', 'Monday - Friday', 'No', 'No', 'No'],
  ['BFPO', '2-5 days', 'Monday - Friday', 'No', 'No', 'No'],
  ['Isle of Man', '2-5 days', 'Monday - Friday', 'Yes', 'Yes', 'Yes']
];

const OUT_OF_AREA_SURCHARGES = [
  ['Highlands & Islands', '£6.00'],
  ['Northern Ireland', '£12.00'],
  ['Isle of Man', '£6.00']
];

const ADDITIONAL_CHARGES = [
  ['Aborted Van Collection', 'Attempted collection with nothing to collect', '£17.50'],
  ['Aborted Trailer Collection', 'Attempted collection with nothing to collect or cancellation post vehicles departure', '£255.00'],
  ['Repackaging', 'The packaging does not meet Yodel Criteria', '£2.75'],
  ['Relabelling', 'If a label re-print is required', '£1.25'],
  ['Return to Sender', 'Return of Undeliverable parcels', '£4.25'],
  ['Non Machinable', 'Parcel cannot be processed by automated sorting', '£2.50'],
  ['Prohibited and Restricted Items', 'Items entering the Yodel Network', '£65.00'],
  ['Labels Cancelled', 'Labels cancelled and used after invoice raised', '£1.75'],
  ['Locker Expiry', 'Not Collected after 5 days', '£12.50']
];

const OVERSIZE_CHARGES = [
  ['Out of Gauge 1', 'Parcels shipped above small dimension, weight or cube but within medium', '£3.25'],
  ['Out of Gauge 2', 'Parcels shipped above medium dimensions, weight or cube but within large.', '£6.95'],
  ['Out of Gauge 3', 'Parcels shipped above 30kg, 120cm or above 0.16m³', '£105.00'],
  ['Incorrect Size / Weight Declaration', 'Where the actual weight or dimensions are greater than declared weight or dimensions and this moves the parcel to a higher pricing band for the product.', '£1.50']
];

const TRANSIT_AREAS = [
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

const INSURANCE_NOTE =
  'Insurance: Standard Liability is £25 per parcel. Standard insurance covers DAMAGED and LOST items, up to a cost (cost price of item) of £25 per parcel. You must notify us in writing of any claim for Loss within 14 days of the date of the relevant Order entering the network otherwise your claim will be rejected, we may require you to back up your claim by providing us with any relevant information about the relevant Parcel and or Goods including but not limited to proof of the value of the Goods; the cost price of the Goods and related proof including receipts. Minimum claims value of £12.00 per parcel.';

const MIN_VOLUME_NOTE =
  'Minimum Volume Requirements: Your quote is based on the volumes as indicated above the quote using information that you provided to us. Should the minimum weekly volume not be met Moov Parcel reserves the right to apply additional charges relating to difference between quoted volumes and actual volumes. Please see terms and conditions for full details.';

function formatGbp(pence) {
  return '£' + (Number(pence || 0) / 100).toFixed(2);
}

function isYodelDomesticRate(r) {
  const c = (r.courier_code || '').toUpperCase();
  const s = (r.service_name || '').toLowerCase();
  if (c === 'YODC2C') return false;
  return s.includes('xpect') || s.includes('yodel');
}

function buildYodelRateCardData({
  customer,
  calculatedRates = [],
  overridePct = null,
  year = 2027,
  priceOverridesPence = {}
}) {
  const yodRates = calculatedRates.filter(isYodelDomesticRate);

  const applyPrice = (basePence, defaultPct) => {
    if (basePence === null || basePence === undefined) return null;
    const pct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
      ? Number(overridePct)
      : Number(defaultPct || 0);
    return Math.round(Number(basePence) * (1 + pct / 100));
  };

  // Prefer AGL over PC when both exist, and Mainland / United Kingdom zones
  const findService = (names) => {
    const isMainland = z => {
      const zl = (z || '').toLowerCase();
      return zl === 'mainland' || zl === 'united kingdom';
    };
    for (const courierPref of ['AGL', 'PC', null]) {
      for (const name of names) {
        const nLower = name.toLowerCase();
        const hit = yodRates.find(r =>
          (!courierPref || (r.courier_code || '').toUpperCase() === courierPref) &&
          (r.service_name || '').toLowerCase() === nLower &&
          isMainland(r.zone_name)
        );
        if (hit) return hit;
      }
    }
    return null;
  };

  const sampleAppliedPct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
    ? Number(overridePct)
    : (yodRates[0]?.applied_percent ?? 0);

  const resolvePrice = (row, fallbackPence) => {
    if (!row) return fallbackPence;
    return overridePct !== null ? applyPrice(row.old_price, sampleAppliedPct) : Number(row.new_price);
  };

  const mainRows = [
    {
      key: 'mini_48',
      service: 'Mini 48',
      price_pence: resolvePrice(findService(['Yodel Xpect Mini 48', 'Yodel Xpect 48 Mini']), STANDARD_YODEL_2027_PENCE.mini_48),
      max_weight: '3kg',
      max_dims: '19x25x40cm',
      max_cube: '0.019m³'
    },
    {
      key: 'medium_48',
      service: 'Medium 48',
      price_pence: resolvePrice(findService(['Yodel Xpect Medium 48']), STANDARD_YODEL_2027_PENCE.medium_48),
      max_weight: '15kg',
      max_dims: '41x38x64cm',
      max_cube: '0.0997m³'
    },
    {
      key: 'large_48',
      service: 'Large 48',
      price_pence: resolvePrice(findService(['Xpect Large 48', 'Yodel Xpect Large 48']), STANDARD_YODEL_2027_PENCE.large_48),
      max_weight: '30kg',
      max_dims: '120cm L',
      max_cube: '0.16m³'
    },
    {
      key: 'mini_24',
      service: 'Mini 24',
      price_pence: resolvePrice(findService(['Yodel Xpect Mini 24']), STANDARD_YODEL_2027_PENCE.mini_24),
      max_weight: '3kg',
      max_dims: '19x25x40cm',
      max_cube: '0.019m³'
    },
    {
      key: 'medium_24',
      service: 'Medium 24',
      price_pence: resolvePrice(findService(['Yodel Xpect Medium 24']), STANDARD_YODEL_2027_PENCE.medium_24),
      max_weight: '15kg',
      max_dims: '41x38x64cm',
      max_cube: '0.0997m³'
    },
    {
      key: 'large_24',
      service: 'Large 24',
      price_pence: resolvePrice(findService(['Xpect Large 24', 'Yodel Xpect Large 24']), STANDARD_YODEL_2027_PENCE.large_24),
      max_weight: '30kg',
      max_dims: '120cm L',
      max_cube: '0.16m³'
    }
  ];

  for (const row of mainRows) {
    if (priceOverridesPence && priceOverridesPence[row.key] !== undefined && priceOverridesPence[row.key] !== null) {
      row.price_pence = Number(priceOverridesPence[row.key]);
    }
    row.price_formatted = formatGbp(row.price_pence);
  }

  return {
    carrier: 'YODEL',
    year,
    read_only: true,
    billing_api_mutated: false,
    customer: {
      dc_id: customer?.dc_id || '',
      name: customer?.name || customer?.dc_id || 'Customer',
      applied_percent: Number(sampleAppliedPct.toFixed(2))
    },
    sheet: {
      title: 'Yodel Domestic Rate Sheet',
      subtitle: `Moov Parcel Yodel Domestic Rate Sheet ${year}`,
      volume_note: 'Prices based on weekly volume of: Drop In',
      main_rows: mainRows,
      surcharges: YODEL_SURCHARGES,
      vat_note: 'All prices shown exclude VAT.',
      delivery_expectations: DELIVERY_EXPECTATIONS,
      non_machinable_criteria: NON_MACHINABLE_CRITERIA,
      services_overview: SERVICES_OVERVIEW,
      out_of_area_surcharges: OUT_OF_AREA_SURCHARGES,
      additional_charges: ADDITIONAL_CHARGES,
      oversize_charges: OVERSIZE_CHARGES,
      transit_areas: TRANSIT_AREAS,
      insurance_note: INSURANCE_NOTE,
      min_volume_note: MIN_VOLUME_NOTE
    },
    simulation_meta: {
      yodel_rates_found: yodRates.length,
      applied_percent: Number(sampleAppliedPct.toFixed(2)),
      override_percent: overridePct
    }
  };
}

// ---------- Word (.docx) Generator ----------
const BRAND_PURPLE = '26166F';
const BRAND_MINT = '1DFB9D';
const BRAND_NAVY = '171B2D';
const ROW_ALT = 'F4F5FA';
const BORDER_HEX = 'D8DCF0';

function makeCell(text, opts = {}) {
  const {
    bold = false,
    color = BRAND_NAVY,
    fill = null,
    align = AlignmentType.LEFT,
    size = 17,
    colSpan = 1,
    widthPct = null
  } = opts;

  const cellOpts = {
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 70, bottom: 70, left: 110, right: 110 },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX },
      left: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX },
      right: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX }
    },
    children: [
      new Paragraph({
        alignment: align,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: String(text || ''), bold, color, size, font: 'Calibri' })]
      })
    ]
  };
  if (fill) cellOpts.shading = { type: ShadingType.CLEAR, color: 'auto', fill };
  if (colSpan > 1) cellOpts.columnSpan = colSpan;
  if (widthPct) cellOpts.width = { size: widthPct, type: WidthType.PERCENTAGE };
  return new TableCell(cellOpts);
}

async function generateYodelRateCardDocxBuffer(card) {
  const s = card.sheet;
  const children = [];

  const headerImgPath = path.join(__dirname, '..', 'public', 'brand', 'moov-header.png');
  if (fs.existsSync(headerImgPath)) {
    children.push(
      new Paragraph({
        spacing: { before: 0, after: 140 },
        children: [
          new ImageRun({
            data: fs.readFileSync(headerImgPath),
            transformation: { width: 640, height: 76 }
          })
        ]
      })
    );
  }

  children.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 40, after: 100 },
      children: [new TextRun({ text: s.title, bold: true, size: 32, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell(card.customer.name, { bold: true, color: BRAND_MINT, fill: BRAND_PURPLE, size: 22, widthPct: 42 }),
            makeCell(s.subtitle, { bold: true, color: BRAND_NAVY, fill: 'FFFFFF', align: AlignmentType.RIGHT, size: 20, widthPct: 58 })
          ]
        })
      ]
    }),
    new Paragraph({
      spacing: { before: 90, after: 90 },
      children: [new TextRun({ text: s.volume_note, italics: true, size: 18, color: BRAND_NAVY, font: 'Calibri' })]
    })
  );

  // Main Rates Table
  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell('Service', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, widthPct: 26 }),
            makeCell('UK Mainland', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.RIGHT, widthPct: 18 }),
            makeCell('Max Weight', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER, widthPct: 16 }),
            makeCell('Max Dims', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER, widthPct: 22 }),
            makeCell('Max dimensions', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER, widthPct: 18 })
          ]
        }),
        ...s.main_rows.map((r, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: [
              makeCell(r.service, { bold: true, fill }),
              makeCell(r.price_formatted, { bold: true, align: AlignmentType.RIGHT, fill }),
              makeCell(r.max_weight, { align: AlignmentType.CENTER, fill }),
              makeCell(r.max_dims, { align: AlignmentType.CENTER, fill }),
              makeCell(r.max_cube, { align: AlignmentType.CENTER, fill })
            ]
          });
        })
      ]
    }),
    new Paragraph({ spacing: { before: 90, after: 30 }, children: [] }),
    new Table({
      width: { size: 50, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({ children: [makeCell('Surcharges', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, colSpan: 2 })] }),
        ...s.surcharges.map((x, idx) =>
          new TableRow({
            children: [
              makeCell(x.label, { bold: true, fill: idx % 2 === 1 ? ROW_ALT : 'FFFFFF' }),
              makeCell(x.value, { bold: true, align: AlignmentType.RIGHT, fill: idx % 2 === 1 ? ROW_ALT : 'FFFFFF' })
            ]
          })
        )
      ]
    }),
    new Paragraph({
      spacing: { before: 70, after: 90 },
      children: [new TextRun({ text: s.vat_note, italics: true, size: 17, color: '64748B', font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 40, after: 30 },
      children: [new TextRun({ text: 'Delivery Expectations', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 90 },
      children: [new TextRun({ text: s.delivery_expectations, size: 17, color: BRAND_NAVY, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 40, after: 40 },
      children: [new TextRun({ text: 'Yodel Non Machinable and Dimension Restrictions', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 70, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell('Criteria', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE }),
            makeCell('Min (mm)', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('Max (mm)', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER })
          ]
        }),
        ...s.non_machinable_criteria.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: [
              makeCell(row[0], { bold: true, fill }),
              makeCell(row[1], { align: AlignmentType.CENTER, fill }),
              makeCell(row[2], { align: AlignmentType.CENTER, fill })
            ]
          });
        })
      ]
    }),
    new Paragraph({
      spacing: { before: 100, after: 40 },
      children: [new TextRun({ text: 'Yodel Services Overview', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell('Service', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE }),
            makeCell('Delivery', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('Delivery Days', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('2 Hour Delivery Window', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('In-Flight Options', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('Notifications, Email, App and SMS', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER })
          ]
        }),
        ...s.services_overview.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: row.map((cell, cIdx) =>
              makeCell(cell, { bold: cIdx === 0, align: cIdx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER, fill, size: 16 })
            )
          });
        })
      ]
    }),
    new Paragraph({
      spacing: { before: 100, after: 40 },
      children: [new TextRun({ text: 'Yodel Surcharges (Out of Area)', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 55, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({ children: [makeCell('Cross Zonal Surcharges Parcels', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, colSpan: 2 })] }),
        ...s.out_of_area_surcharges.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: [makeCell(row[0], { bold: true, fill }), makeCell(row[1], { bold: true, align: AlignmentType.RIGHT, fill })]
          });
        })
      ]
    }),
    new Paragraph({
      spacing: { before: 100, after: 40 },
      children: [new TextRun({ text: 'Additional Charges', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell('Service', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, widthPct: 28 }),
            makeCell('Description', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, widthPct: 54 }),
            makeCell('Cost', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.RIGHT, widthPct: 18 })
          ]
        }),
        ...s.additional_charges.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: [
              makeCell(row[0], { bold: true, fill, size: 16 }),
              makeCell(row[1], { fill, size: 16 }),
              makeCell(row[2], { bold: true, align: AlignmentType.RIGHT, fill, size: 16 })
            ]
          });
        })
      ]
    }),
    new Paragraph({
      spacing: { before: 100, after: 40 },
      children: [new TextRun({ text: 'Yodel Surcharges (Dimensions & Weight)', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({ children: [makeCell('Charges for Oversize Parcels', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, colSpan: 3 })] }),
        ...s.oversize_charges.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: [
              makeCell(row[0], { bold: true, fill, size: 16, widthPct: 28 }),
              makeCell(row[1], { fill, size: 16, widthPct: 54 }),
              makeCell(row[2], { bold: true, align: AlignmentType.RIGHT, fill, size: 16, widthPct: 18 })
            ]
          });
        })
      ]
    }),
    new Paragraph({
      spacing: { before: 100, after: 40 },
      children: [new TextRun({ text: 'Additional Transit Days for All Yodel UK Mainland, Remote Areas & Northern Ireland', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell('Yodel Service Centre & Local Areas', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE }),
            makeCell('Postcode District', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE }),
            makeCell('Excluded Service Features', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE }),
            makeCell('Transit Times', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE }),
            makeCell('Delivery Days', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE })
          ]
        }),
        ...s.transit_areas.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: row.map((cell, cIdx) => makeCell(cell, { bold: cIdx === 0, fill, size: 15 }))
          });
        }),
        new TableRow({ children: [makeCell(s.insurance_note, { colSpan: 5, fill: 'FEF2F2', color: '7F1D1D', size: 16 })] }),
        new TableRow({ children: [makeCell(s.min_volume_note, { colSpan: 5, fill: ROW_ALT, color: BRAND_NAVY, size: 16 })] })
      ]
    })
  );

  const doc = new Document({
    sections: [{ properties: { page: { margin: { top: 600, bottom: 600, left: 650, right: 650 } } }, children }]
  });
  return Packer.toBuffer(doc);
}

// ---------- Vector PDF Generator ----------
function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getAssetDataUri(relPath, mime) {
  const fullPath = path.join(__dirname, '..', 'public', relPath);
  if (!fs.existsSync(fullPath)) return '';
  return `data:${mime};base64,${fs.readFileSync(fullPath).toString('base64')}`;
}

function buildYodelRateCardPdfHtml(card) {
  const s = card.sheet;
  const headerBanner = getAssetDataUri('brand/moov-header.png', 'image/png');
  const footerBanner = getAssetDataUri('brand/moov-footer.png', 'image/png');
  const yodelLogo = getAssetDataUri('logos/yodel.svg', 'image/svg+xml');

  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <link href="https://fonts.googleapis.com/css2?family=Jost:wght@600;700;800&family=Mulish:wght@400;600;700;800&display=swap" rel="stylesheet" />
  <style>
    @page { size: A4; margin: 0; }
    * { box-sizing: border-box; }
    html, body {
      margin: 0; padding: 0;
      font-family: 'Mulish', 'Segoe UI', Arial, sans-serif;
      color: #171B2D; background: #ffffff;
      -webkit-print-color-adjust: exact; print-color-adjust: exact;
    }
    .header-banner { display: block; width: 100%; height: auto; }
    .page-body { padding: 12px 26px 8px 26px; }
    .page-two {
      break-before: page; page-break-before: always;
      padding: 16px 26px 10px 26px;
    }
    .last-page {
      break-before: page; page-break-before: always;
      min-height: 296.5mm; display: flex; flex-direction: column; justify-content: space-between;
    }
    .last-body { padding: 14px 26px 6px 26px; }
    .footer-banner { display: block; width: 100%; height: auto; margin-top: auto; }

    .title-row { display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px; }
    .title-row h1 {
      margin: 0; font-family: 'Jost', sans-serif; font-size: 20px; font-weight: 800; color: #26166F;
    }
    .carrier-pill {
      display: flex; align-items: center; padding: 4px 10px; border-radius: 10px;
      background: #F4F5FA; border: 1px solid #D8DCF0;
    }
    .carrier-pill img { height: 22px; width: auto; }

    .cust-pill {
      display: flex; border: 1.5px solid #26166F; border-radius: 10px; overflow: hidden; margin-bottom: 6px;
    }
    .cust-pill .left {
      width: 42%; background: #26166F; color: #1DFB9D; padding: 7px 13px;
      font-family: 'Jost', sans-serif; font-weight: 700; font-size: 13px;
    }
    .cust-pill .right {
      width: 58%; background: #ffffff; color: #171B2D; padding: 7px 13px;
      font-weight: 700; font-size: 11.5px; text-align: right;
    }

    .volume-note { font-size: 10px; color: #475569; margin: 0 0 7px 0; font-weight: 600; }

    .table-card {
      border: 1px solid #D8DCF0; border-radius: 10px; overflow: hidden; margin-bottom: 9px;
      break-inside: avoid; page-break-inside: avoid;
    }
    table { width: 100%; border-collapse: collapse; }
    th {
      background: #26166F; color: #ffffff; font-size: 9.5px; font-weight: 700;
      text-align: left; padding: 6px 9px;
    }
    td { padding: 5px 9px; font-size: 9.4px; border-bottom: 1px solid #E8EAF6; color: #171B2D; }
    tr:last-child td { border-bottom: none; }
    tbody tr:nth-child(even) td { background: #F4F5FA; }
    .num { text-align: right; font-weight: 700; font-variant-numeric: tabular-nums; }
    .center { text-align: center; }

    .surcharges-wrap { width: 48%; margin-bottom: 4px; }
    .vat-note { font-size: 9.2px; font-style: italic; color: #64748B; margin: 2px 0 8px 0; }

    .info-box {
      background: #F4F5FA; border: 1px solid #D8DCF0; border-radius: 10px;
      padding: 8px 12px; margin-bottom: 9px; break-inside: avoid;
    }
    .info-box h3 { margin: 0 0 3px 0; font-family: 'Jost', sans-serif; font-size: 11px; color: #26166F; }
    .info-box p { margin: 0; font-size: 9.2px; line-height: 1.4; color: #171B2D; }

    .section-title {
      font-family: 'Jost', sans-serif; font-size: 12px; font-weight: 700; color: #26166F;
      margin: 6px 0 4px 0;
    }

    .transit-table td, .transit-table th { padding: 2.8px 7px; font-size: 8.1px; line-height: 1.26; }
    .insurance-cell {
      background: #FEF2F2 !important; border-top: 1.5px solid #FCA5A5;
      padding: 7px 10px !important; font-size: 8.8px; line-height: 1.35; color: #7F1D1D;
    }
    .minvol-cell {
      background: #F4F5FA !important; padding: 6px 10px !important; font-size: 8.5px; line-height: 1.32; color: #171B2D;
    }
  </style>
</head>
<body>
  ${headerBanner ? `<img class="header-banner" src="${headerBanner}" alt="Moov Parcel" />` : ''}

  <div class="page-body">
    <div class="title-row">
      <h1>${escapeHtml(s.title)}</h1>
      ${yodelLogo ? `<div class="carrier-pill"><img src="${yodelLogo}" alt="Yodel" /></div>` : ''}
    </div>

    <div class="cust-pill">
      <div class="left">${escapeHtml(card.customer.name)}</div>
      <div class="right">${escapeHtml(s.subtitle)}</div>
    </div>

    <p class="volume-note">${escapeHtml(s.volume_note)}</p>

    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th>Service</th>
            <th class="num">UK Mainland</th>
            <th class="center">Max Weight</th>
            <th class="center">Max Dims</th>
            <th class="center">Max dimensions</th>
          </tr>
        </thead>
        <tbody>
          ${s.main_rows.map(r => `
            <tr>
              <td><strong>${escapeHtml(r.service)}</strong></td>
              <td class="num">${escapeHtml(r.price_formatted)}</td>
              <td class="center">${escapeHtml(r.max_weight)}</td>
              <td class="center">${escapeHtml(r.max_dims)}</td>
              <td class="center">${escapeHtml(r.max_cube)}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>

    <div class="table-card surcharges-wrap">
      <table>
        <thead><tr><th colspan="2">Surcharges</th></tr></thead>
        <tbody>
          ${s.surcharges.map(x => `
            <tr>
              <td><strong>${escapeHtml(x.label)}</strong></td>
              <td class="num">${escapeHtml(x.value)}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>
    <p class="vat-note">${escapeHtml(s.vat_note)}</p>

    <div class="info-box">
      <h3>Delivery Expectations</h3>
      <p>${escapeHtml(s.delivery_expectations)}</p>
    </div>

    <div class="section-title">Yodel Non Machinable and Dimension Restrictions</div>
    <div class="table-card" style="width: 68%;">
      <table>
        <thead>
          <tr>
            <th>Criteria</th>
            <th class="center">Min (mm)</th>
            <th class="center">Max (mm)</th>
          </tr>
        </thead>
        <tbody>
          ${s.non_machinable_criteria.map(row => `
            <tr>
              <td><strong>${escapeHtml(row[0])}</strong></td>
              <td class="center">${escapeHtml(row[1])}</td>
              <td class="center">${escapeHtml(row[2])}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>

    <div class="section-title">Yodel Surcharges (Out of Area)</div>
    <div class="table-card" style="width: 52%;">
      <table>
        <thead><tr><th colspan="2">Cross Zonal Surcharges Parcels</th></tr></thead>
        <tbody>
          ${s.out_of_area_surcharges.map(row => `
            <tr>
              <td><strong>${escapeHtml(row[0])}</strong></td>
              <td class="num">${escapeHtml(row[1])}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>
  </div>

  <div class="page-two">
    <div class="section-title" style="margin-top: 0;">Yodel Services Overview</div>
    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th>Service</th>
            <th class="center">Delivery</th>
            <th class="center">Delivery Days</th>
            <th class="center">2 Hour Delivery Window</th>
            <th class="center">In-Flight Options</th>
            <th class="center">Notifications, Email, App and SMS</th>
          </tr>
        </thead>
        <tbody>
          ${s.services_overview.map(row => `
            <tr>
              <td><strong>${escapeHtml(row[0])}</strong></td>
              <td class="center">${escapeHtml(row[1])}</td>
              <td class="center">${escapeHtml(row[2])}</td>
              <td class="center">${escapeHtml(row[3])}</td>
              <td class="center">${escapeHtml(row[4])}</td>
              <td class="center">${escapeHtml(row[5])}</td>
            </tr>
          `).join('')}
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
            <th class="num" style="width: 18%;">Cost</th>
          </tr>
        </thead>
        <tbody>
          ${s.additional_charges.map(row => `
            <tr>
              <td><strong>${escapeHtml(row[0])}</strong></td>
              <td>${escapeHtml(row[1])}</td>
              <td class="num">${escapeHtml(row[2])}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>

    <div class="section-title">Yodel Surcharges (Dimensions &amp; Weight)</div>
    <div class="table-card">
      <table>
        <thead><tr><th colspan="3">Charges for Oversize Parcels</th></tr></thead>
        <tbody>
          ${s.oversize_charges.map(row => `
            <tr>
              <td style="width: 28%;"><strong>${escapeHtml(row[0])}</strong></td>
              <td style="width: 54%;">${escapeHtml(row[1])}</td>
              <td class="num" style="width: 18%;">${escapeHtml(row[2])}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>
  </div>

  <div class="last-page">
    <div class="last-body">
      <div class="section-title" style="margin-top: 0;">Additional Transit Days for All Yodel UK Mainland, Remote Areas &amp; Northern Ireland</div>
      <div class="table-card">
        <table class="transit-table">
          <thead>
            <tr>
              <th>Yodel Service Centre &amp; Local Areas</th>
              <th>Postcode District</th>
              <th>Excluded Service Features</th>
              <th>Transit Times</th>
              <th>Delivery Days</th>
            </tr>
          </thead>
          <tbody>
            ${s.transit_areas.map(row => `
              <tr>
                <td><strong>${escapeHtml(row[0])}</strong></td>
                <td>${escapeHtml(row[1])}</td>
                <td>${escapeHtml(row[2])}</td>
                <td>${escapeHtml(row[3])}</td>
                <td>${escapeHtml(row[4])}</td>
              </tr>
            `).join('')}
            <tr>
              <td colspan="5" style="font-size: 8px; color: #64748B;">No additional charges are applied for postcodes marked with an *</td>
            </tr>
            <tr>
              <td colspan="5" class="insurance-cell">
                <strong>Insurance: Standard Liability is £25 per parcel.</strong> ${escapeHtml(s.insurance_note.replace(/^Insurance: Standard Liability is £25 per parcel\.\s*/, ''))}
              </td>
            </tr>
            <tr>
              <td colspan="5" class="minvol-cell">
                <strong>Minimum Volume Requirements:</strong> ${escapeHtml(s.min_volume_note.replace(/^Minimum Volume Requirements:\s*/, ''))}
              </td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>

    ${footerBanner ? `<img class="footer-banner" src="${footerBanner}" alt="Moov Parcel" />` : ''}
  </div>
</body>
</html>`;
}

async function generateYodelRateCardPdfBuffer(card) {
  const browser = await getPdfBrowser();
  const page = await browser.newPage();
  try {
    const html = buildYodelRateCardPdfHtml(card);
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
  buildYodelRateCardData,
  generateYodelRateCardDocxBuffer,
  generateYodelRateCardPdfBuffer,
  STANDARD_YODEL_2027_PENCE,
  isYodelDomesticRate
};
