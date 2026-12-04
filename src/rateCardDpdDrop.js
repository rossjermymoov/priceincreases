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

// Safe retail fallbacks (NEVER Moov cost price £3.44)
const STANDARD_DPDDROP_2027_PENCE = {
  next_day_20kg: 595,
  next_day_5kg: 525,
  next_day_2kg: 465,
  highlands_islands: 1332,
  northern_ireland: 1292,
  isle_of_man: 1519
};

const SURCHARGES = [
  { label: 'Fuel Surcharge', value: '9.5%' },
  { label: 'Emergency Fuel Charge', value: '£0.15' }
];

const PARCELSHOP_LOCATIONS = {
  lead: 'You can find a list of local drop off locations using this link - https://pickup.dpd.co.uk/',
  note: 'Please contact your nearest drop off point for their normal DPD collection times.'
};

const SERVICE_DESCRIPTIONS = [
  {
    num: '1. DPD Next Day',
    body: 'A fully tracked parcel service to the UK Mainland to meet the needs of consumers and businesses. This service is suitable for parcels up to 20kg in weight and a maximum length of 60cm. Deliveries are made to consumers between 7am and 10pm with businesses being delivered between 9am and 6pm.'
  },
  {
    num: '2. DPD 2 Day',
    body: 'A fully tracked parcel service to the UK Mainland and out of areas to meet the needs of consumers and businesses. This service is suitable for parcels up to 20kg in weight and a maximum length of 60cm. Deliveries are made to consumers between 7am and 10pm with businesses being delivered between 9am and 6pm.'
  }
];

const SERVICES_OVERVIEW = [
  ['DPD Next Day', '1 Day', 'Monday - Friday', 'Yes', 'Yes', 'Yes'],
  ['DPD Two Day', '2-5 Days*', 'Monday - Friday', 'Yes', 'Yes', 'Yes']
];

const OFFSHORE_NOTES = {
  lead: '*Delivery to the Scottish Islands is 2-5 days, Scottish Highlands, Northern Ireland, Isle of Man and Channel Islands are 2-3 days.',
  highlandsTitle: 'Scottish Highlands',
  highlandsPostcodes: 'FK17-21, IV1-39, IV52-54, IV63, KW1-14, PA21-40 (excluding PA38), PH19-26, PH30-41, PH49-50, AB36-38, AB55-56',
  islandsTitle: 'Scottish Islands',
  islandsPostcodes: 'HS1-9, IV40-51, IV55-56, KA27-28, KW15-17, PA20, PA38, PA41-49, PA60-78, PH42-44, ZE1-3'
};

const ADDITIONAL_CHARGES = [
  ['Congestion Surcharge', 'Delivery within London postcodes', '£0.95 per delivery'],
  ['Northern Ireland', 'Clearance Charge', '£0.75 Per Parcel'],
  ['Northern Ireland', 'Unsuccessful Clearance Charge - If the Shipment fails to clear customs due to a declaration error by the sender', '£1.00'],
  ['Handling Charge', 'For parcels exceeding the maximum weights and dimensions', '£9.50 per parcel'],
  ['Non-Conveyable', 'For parcels incompatible with our automated sortation', '£9.50 per parcel'],
  ['Return to Sender', 'Return of Undeliverable parcels', 'Same as base rate'],
  ['Extended Liability', 'Cover for up to £5000 per consignment', '£7.50 per consignment'],
  ['Non Conveyable 2', 'Parcels with dimensions less than 5cm', '£9.50 per parcel']
];

const INSURANCE_NOTE =
  'Insurance: Standard Liability is £100 per parcel. Standard insurance covers DAMAGED and LOST items, up to a cost (cost price of item) of £100 per parcel. You must notify us in writing of any claim for Loss within 14 days of the date of the relevant Order entering the network otherwise your claim will be rejected, we may require you to back up your claim by providing us with any relevant information about the relevant Parcel and or Goods including but not limited to proof of the value of the Goods; the cost price of the Goods and related proof including receipts.';

function formatGbp(pence) {
  return '£' + (Number(pence || 0) / 100).toFixed(2);
}

/**
 * Build a read-only 2027 DPD Drop to Shop (Parcelshop) Rate Card model.
 * Zero writes to Billing API or database.
 */
function buildDpdDropRateCardData({
  customer,
  calculatedRates = [],
  overridePct = null,
  year = 2027,
  priceOverridesPence = {}
}) {
  const dropRates = calculatedRates.filter(
    r => (r.courier_code || '').toUpperCase() === 'DPD' && (r.service_name || '').toLowerCase().includes('drop')
  );

  const applyPrice = (basePence, defaultPct) => {
    if (basePence === null || basePence === undefined) return null;
    const pct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
      ? Number(overridePct)
      : Number(defaultPct || 0);
    return Math.round(Number(basePence) * (1 + pct / 100));
  };

  const findRate = (servicePreference, zoneName, weightBand = null) => {
    const zLower = zoneName.toLowerCase();
    const wLower = weightBand ? weightBand.toLowerCase() : null;
    for (const svc of servicePreference) {
      const sLower = svc.toLowerCase();
      const exact = dropRates.find(r =>
        (r.service_name || '').toLowerCase() === sLower &&
        (r.zone_name || '').toLowerCase() === zLower &&
        (!wLower || (r.weight_band || '').toLowerCase() === wLower)
      );
      if (exact) return exact;
    }
    // Fallback to any drop rate matching zone + weight band
    return dropRates.find(r =>
      (r.zone_name || '').toLowerCase() === zLower &&
      (!wLower || (r.weight_band || '').toLowerCase() === wLower)
    ) || dropRates.find(r => (r.zone_name || '').toLowerCase() === zLower);
  };

  const sampleAppliedPct = overridePct !== null && overridePct !== undefined && !isNaN(overridePct)
    ? Number(overridePct)
    : (dropRates[0]?.applied_percent ?? 0);

  const resolvePrice = (row, fallbackPence) => {
    if (!row) return fallbackPence;
    return overridePct !== null ? applyPrice(row.old_price, sampleAppliedPct) : Number(row.new_price);
  };

  const nextDayServices = [
    'DPD Drop Off Next Day',
    'DPD Drop Off Next Day QR Code',
    'DPD Drop Off Two Day',
    'DPD Drop Off Two Day QR'
  ];
  const twoDayServices = [
    'DPD Drop Off Two Day',
    'DPD Drop Off Two Day QR',
    'DPD Drop Off Next Day'
  ];

  const mainRows = [
    {
      key: 'next_day_20kg',
      service: 'DPD Next Day',
      price_pence: resolvePrice(findRate(nextDayServices, 'Mainland', '20KG'), STANDARD_DPDDROP_2027_PENCE.next_day_20kg),
      max_weight: '20kg',
      max_length: '60cm',
      max_dims: '60x60x60cm'
    },
    {
      key: 'next_day_5kg',
      service: 'DPD Next Day',
      price_pence: resolvePrice(findRate(nextDayServices, 'Mainland', '5KG'), STANDARD_DPDDROP_2027_PENCE.next_day_5kg),
      max_weight: '5kg',
      max_length: '60cm',
      max_dims: '60x60x60cm'
    },
    {
      key: 'next_day_2kg',
      service: 'DPD Next Day',
      price_pence: resolvePrice(findRate(nextDayServices, 'Mainland', '2KG'), STANDARD_DPDDROP_2027_PENCE.next_day_2kg),
      max_weight: '2kg',
      max_length: '60cm',
      max_dims: '60x60x60cm'
    },
    {
      key: 'highlands_islands',
      service: 'Scottish Highlands & Islands (2Day+)',
      price_pence: resolvePrice(findRate(twoDayServices, 'Highlands and Islands', '20KG'), STANDARD_DPDDROP_2027_PENCE.highlands_islands),
      max_weight: '20kg',
      max_length: '60cm',
      max_dims: '60x60x60cm'
    },
    {
      key: 'northern_ireland',
      service: 'Northern Ireland (2Day+)',
      price_pence: resolvePrice(findRate(twoDayServices, 'Northern Ireland', '20KG'), STANDARD_DPDDROP_2027_PENCE.northern_ireland),
      max_weight: '20kg',
      max_length: '60cm',
      max_dims: '60x60x60cm'
    },
    {
      key: 'isle_of_man',
      service: 'Isle of Man (2Day+)',
      price_pence: resolvePrice(findRate(twoDayServices, 'Isle of Man', '20KG'), STANDARD_DPDDROP_2027_PENCE.isle_of_man),
      max_weight: '20kg',
      max_length: '60cm',
      max_dims: '60x60x60cm'
    }
  ];

  for (const row of mainRows) {
    if (priceOverridesPence && priceOverridesPence[row.key] !== undefined && priceOverridesPence[row.key] !== null) {
      row.price_pence = Number(priceOverridesPence[row.key]);
    }
    row.price_formatted = formatGbp(row.price_pence);
  }

  return {
    carrier: 'DPDDROP',
    year,
    read_only: true,
    billing_api_mutated: false,
    customer: {
      dc_id: customer?.dc_id || '',
      name: customer?.name || customer?.dc_id || 'Customer'
    },
    sheet: {
      title: 'DPD Domestic Rate Sheet',
      subtitle: `Moov Parcel DPD Parcelshop Rate Sheet ${year}`,
      volume_note: 'Prices based on weekly volume of: Parcelshop Rates',
      main_rows: mainRows,
      surcharges: SURCHARGES,
      vat_note: 'All prices shown exclude VAT.',
      parcelshop_locations: PARCELSHOP_LOCATIONS,
      service_descriptions: SERVICE_DESCRIPTIONS,
      services_overview: SERVICES_OVERVIEW,
      offshore_notes: OFFSHORE_NOTES,
      additional_charges: ADDITIONAL_CHARGES,
      insurance_note: INSURANCE_NOTE
    },
    simulation_meta: {
      drop_rates_found: dropRates.length,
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
    size = 18,
    colSpan = 1,
    widthPct = null
  } = opts;

  const cellOpts = {
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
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

async function generateDpdDropRateCardDocxBuffer(card) {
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
    })
  );

  children.push(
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
    })
  );

  children.push(
    new Paragraph({
      spacing: { before: 100, after: 100 },
      children: [new TextRun({ text: s.volume_note, italics: true, size: 18, color: BRAND_NAVY, font: 'Calibri' })]
    })
  );

  // Main Rates Table
  const mainTableRows = [
    new TableRow({
      children: [
        makeCell('Service', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, widthPct: 34 }),
        makeCell('UK Mainland', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.RIGHT, widthPct: 16 }),
        makeCell('Max Weight', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER, widthPct: 14 }),
        makeCell('Max Length', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER, widthPct: 14 }),
        makeCell('Max Length + Width + Height', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER, widthPct: 22 })
      ]
    })
  ];

  s.main_rows.forEach((r, idx) => {
    const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
    mainTableRows.push(
      new TableRow({
        children: [
          makeCell(r.service, { bold: true, fill }),
          makeCell(r.price_formatted, { bold: true, align: AlignmentType.RIGHT, fill }),
          makeCell(r.max_weight, { align: AlignmentType.CENTER, fill }),
          makeCell(r.max_length, { align: AlignmentType.CENTER, fill }),
          makeCell(r.max_dims, { align: AlignmentType.CENTER, fill })
        ]
      })
    );
  });

  children.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: mainTableRows }));
  children.push(new Paragraph({ spacing: { before: 100, after: 40 }, children: [] }));

  // Surcharges
  children.push(
    new Table({
      width: { size: 55, type: WidthType.PERCENTAGE },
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
    })
  );

  children.push(
    new Paragraph({
      spacing: { before: 80, after: 100 },
      children: [new TextRun({ text: s.vat_note, italics: true, size: 17, color: '64748B', font: 'Calibri' })]
    })
  );

  // Parcel Shop Locations
  children.push(
    new Paragraph({
      spacing: { before: 60, after: 40 },
      children: [new TextRun({ text: 'Parcel Shop Locations', bold: true, size: 20, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 30 },
      children: [new TextRun({ text: s.parcelshop_locations.lead, size: 17, color: BRAND_NAVY, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 100 },
      children: [new TextRun({ text: s.parcelshop_locations.note, size: 17, color: BRAND_NAVY, font: 'Calibri' })]
    })
  );

  for (const d of s.service_descriptions) {
    children.push(
      new Paragraph({
        spacing: { before: 40, after: 30 },
        children: [new TextRun({ text: d.num, bold: true, size: 18, color: BRAND_PURPLE, font: 'Calibri' })]
      }),
      new Paragraph({
        spacing: { before: 0, after: 80 },
        children: [new TextRun({ text: d.body, size: 17, color: BRAND_NAVY, font: 'Calibri' })]
      })
    );
  }

  // DPD Services Overview
  children.push(
    new Paragraph({
      spacing: { before: 80, after: 60 },
      children: [new TextRun({ text: 'DPD Services Overview', bold: true, size: 22, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell('Service', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE }),
            makeCell('Delivery', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('Delivery days', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('1 Hour Delivery Window', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('In-Flight Options', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER }),
            makeCell('Notifications, Email, App and SMS', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.CENTER })
          ]
        }),
        ...s.services_overview.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: row.map((cell, cIdx) =>
              makeCell(cell, { bold: cIdx === 0, align: cIdx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER, fill, size: 17 })
            )
          });
        })
      ]
    })
  );

  // UK & Offshore Notes
  children.push(
    new Paragraph({
      spacing: { before: 120, after: 40 },
      children: [new TextRun({ text: 'UK & Offshore Notes', bold: true, size: 22, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 60 },
      children: [new TextRun({ text: s.offshore_notes.lead, italics: true, size: 17, color: BRAND_NAVY, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 20, after: 20 },
      children: [new TextRun({ text: s.offshore_notes.highlandsTitle, bold: true, size: 18, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 60 },
      children: [new TextRun({ text: s.offshore_notes.highlandsPostcodes, size: 17, color: BRAND_NAVY, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 20, after: 20 },
      children: [new TextRun({ text: s.offshore_notes.islandsTitle, bold: true, size: 18, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Paragraph({
      spacing: { before: 0, after: 100 },
      children: [new TextRun({ text: s.offshore_notes.islandsPostcodes, size: 17, color: BRAND_NAVY, font: 'Calibri' })]
    })
  );

  // Additional Charges + Insurance danger zone
  children.push(
    new Paragraph({
      spacing: { before: 80, after: 60 },
      children: [new TextRun({ text: 'Additional Charges', bold: true, size: 22, color: BRAND_PURPLE, font: 'Calibri' })]
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell('Charge Type', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, widthPct: 24 }),
            makeCell('Description', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, widthPct: 54 }),
            makeCell('Additional Rate (£)', { bold: true, color: 'FFFFFF', fill: BRAND_PURPLE, align: AlignmentType.RIGHT, widthPct: 22 })
          ]
        }),
        ...s.additional_charges.map((row, idx) => {
          const fill = idx % 2 === 1 ? ROW_ALT : 'FFFFFF';
          return new TableRow({
            children: [
              makeCell(row[0], { bold: true, fill, size: 17 }),
              makeCell(row[1], { fill, size: 17 }),
              makeCell(row[2], { bold: true, align: AlignmentType.RIGHT, fill, size: 17 })
            ]
          });
        }),
        new TableRow({
          children: [makeCell(s.insurance_note, { colSpan: 3, fill: 'FEF2F2', color: '7F1D1D', size: 17 })]
        })
      ]
    })
  );

  const doc = new Document({
    sections: [
      {
        properties: { page: { margin: { top: 600, bottom: 600, left: 650, right: 650 } } },
        children
      }
    ]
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

const { getPdfBrowser } = require('./rateCardDpd');

function buildDpdDropRateCardPdfHtml(card) {
  const s = card.sheet;
  const headerBanner = getAssetDataUri('brand/moov-header.png', 'image/png');
  const footerBanner = getAssetDataUri('brand/moov-footer.png', 'image/png');
  const dpdLogo = getAssetDataUri('logos/dpd.svg', 'image/svg+xml');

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
    .page-body { padding: 14px 26px 8px 26px; }
    .last-page {
      break-before: page; page-break-before: always;
      min-height: 296.5mm; display: flex; flex-direction: column; justify-content: space-between;
    }
    .last-body { padding: 18px 26px 8px 26px; }
    .footer-banner { display: block; width: 100%; height: auto; margin-top: auto; }

    .title-row { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }
    .title-row h1 {
      margin: 0; font-family: 'Jost', sans-serif; font-size: 20px; font-weight: 800;
      color: #26166F; letter-spacing: -0.01em;
    }
    .carrier-pill {
      display: flex; align-items: center; padding: 5px 10px; border-radius: 10px;
      background: #F4F5FA; border: 1px solid #D8DCF0;
    }
    .carrier-pill img { height: 22px; width: auto; }

    .cust-pill {
      display: flex; border: 1.5px solid #26166F; border-radius: 10px; overflow: hidden; margin-bottom: 8px;
    }
    .cust-pill .left {
      width: 42%; background: #26166F; color: #1DFB9D; padding: 8px 13px;
      font-family: 'Jost', sans-serif; font-weight: 700; font-size: 13px;
    }
    .cust-pill .right {
      width: 58%; background: #ffffff; color: #171B2D; padding: 8px 13px;
      font-weight: 700; font-size: 11.5px; text-align: right;
    }

    .volume-note { font-size: 10.2px; color: #475569; margin: 0 0 8px 0; font-weight: 600; }

    .table-card {
      border: 1px solid #D8DCF0; border-radius: 10px; overflow: hidden; margin-bottom: 10px;
      break-inside: avoid; page-break-inside: avoid;
    }
    table { width: 100%; border-collapse: collapse; }
    th {
      background: #26166F; color: #ffffff; font-size: 9.8px; font-weight: 700;
      text-align: left; padding: 6.5px 9px;
    }
    td { padding: 5.5px 9px; font-size: 9.8px; border-bottom: 1px solid #E8EAF6; color: #171B2D; }
    tr:last-child td { border-bottom: none; }
    tbody tr:nth-child(even) td { background: #F4F5FA; }
    .num { text-align: right; font-weight: 700; font-variant-numeric: tabular-nums; }
    .center { text-align: center; }

    .surcharges-wrap { width: 52%; margin-bottom: 4px; }
    .vat-note { font-size: 9.5px; font-style: italic; color: #64748B; margin: 2px 0 9px 0; }

    .info-box {
      background: #F4F5FA; border: 1px solid #D8DCF0; border-radius: 10px;
      padding: 8px 12px; margin-bottom: 9px;
      break-inside: avoid; page-break-inside: avoid;
    }
    .info-box h3 {
      margin: 0 0 4px 0; font-family: 'Jost', sans-serif; font-size: 11px; color: #26166F;
    }
    .info-box p { margin: 0 0 3px 0; font-size: 9.4px; line-height: 1.4; color: #171B2D; }
    .info-box p:last-child { margin-bottom: 0; }
    .info-box a { color: #26166F; font-weight: 700; text-decoration: none; }

    .desc-item { margin-bottom: 7px; break-inside: avoid; }
    .desc-item h4 { margin: 0 0 2px 0; font-family: 'Jost', sans-serif; font-size: 10.8px; color: #26166F; }
    .desc-item p { margin: 0; font-size: 9.4px; line-height: 1.4; color: #171B2D; }

    .section-title {
      font-family: 'Jost', sans-serif; font-size: 12.5px; font-weight: 700; color: #26166F;
      margin: 8px 0 5px 0;
    }

    .insurance-cell {
      background: #FEF2F2 !important; border-top: 1.5px solid #FCA5A5;
      padding: 9px 11px !important; font-size: 9.4px; line-height: 1.45; color: #7F1D1D;
    }
  </style>
</head>
<body>
  ${headerBanner ? `<img class="header-banner" src="${headerBanner}" alt="Moov Parcel" />` : ''}

  <div class="page-body">
    <div class="title-row">
      <h1>${escapeHtml(s.title)}</h1>
      ${dpdLogo ? `<div class="carrier-pill"><img src="${dpdLogo}" alt="DPD" /></div>` : ''}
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
            <th class="center">Max Length</th>
            <th class="center">Max Length + Width + Height</th>
          </tr>
        </thead>
        <tbody>
          ${s.main_rows.map(r => `
            <tr>
              <td><strong>${escapeHtml(r.service)}</strong></td>
              <td class="num">${escapeHtml(r.price_formatted)}</td>
              <td class="center">${escapeHtml(r.max_weight)}</td>
              <td class="center">${escapeHtml(r.max_length)}</td>
              <td class="center">${escapeHtml(r.max_dims)}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>

    <div class="table-card surcharges-wrap">
      <table>
        <thead>
          <tr><th colspan="2">Surcharges</th></tr>
        </thead>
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
      <h3>Parcel Shop Locations</h3>
      <p>You can find a list of local drop off locations using this link - <a href="https://pickup.dpd.co.uk/">https://pickup.dpd.co.uk/</a></p>
      <p>${escapeHtml(s.parcelshop_locations.note)}</p>
    </div>

    ${s.service_descriptions.map(d => `
      <div class="desc-item">
        <h4>${escapeHtml(d.num)}</h4>
        <p>${escapeHtml(d.body)}</p>
      </div>
    `).join('')}

    <div class="section-title">DPD Services Overview</div>
    <div class="table-card">
      <table>
        <thead>
          <tr>
            <th>Service</th>
            <th class="center">Delivery</th>
            <th class="center">Delivery days</th>
            <th class="center">1 Hour Delivery Window</th>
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
  </div>

  <div class="last-page">
    <div class="last-body">
      <div class="section-title" style="margin-top: 0;">UK &amp; Offshore Notes</div>
      <div class="info-box">
        <p style="font-style: italic; margin-bottom: 6px;">${escapeHtml(s.offshore_notes.lead)}</p>
        <h3>${escapeHtml(s.offshore_notes.highlandsTitle)}</h3>
        <p style="margin-bottom: 6px;">${escapeHtml(s.offshore_notes.highlandsPostcodes)}</p>
        <h3>${escapeHtml(s.offshore_notes.islandsTitle)}</h3>
        <p>${escapeHtml(s.offshore_notes.islandsPostcodes)}</p>
      </div>

      <div class="section-title">Additional Charges</div>
      <div class="table-card">
        <table>
          <thead>
            <tr>
              <th style="width: 24%;">Charge Type</th>
              <th style="width: 54%;">Description</th>
              <th class="num" style="width: 22%;">Additional Rate (£)</th>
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
            <tr>
              <td colspan="3" class="insurance-cell">
                <strong>Insurance: Standard Liability is £100 per parcel.</strong> ${escapeHtml(s.insurance_note.replace(/^Insurance: Standard Liability is £100 per parcel\.\s*/, ''))}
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

async function generateDpdDropRateCardPdfBuffer(card) {
  const browser = await getPdfBrowser();
  const page = await browser.newPage();
  try {
    const html = buildDpdDropRateCardPdfHtml(card);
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
  buildDpdDropRateCardData,
  generateDpdDropRateCardDocxBuffer,
  generateDpdDropRateCardPdfBuffer,
  STANDARD_DPDDROP_2027_PENCE
};
