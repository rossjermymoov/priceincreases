# Moov Parcel RateShift — Project Handover & AI Context Guide

**Prepared for:** Josh (CEO, Moov Parcel)  
**Prepared by:** Ross Jermy (`ross.jermy@moovparcel.co.uk`)  
**Repository / Workspace:** `c:\Users\rossj\Projects\priceincreases`  
**Stack:** Node.js + Express (`src/server.js`), Tailwind CSS single-page UI (`public/index.html`), `docx` (Word `.docx` export), Headless Chromium via `getPdfBrowser()` (vector `.pdf` export), dual storage driver (`data/store.json` locally, PostgreSQL on Railway via `src/db.js`).

---

## 1. What RateShift Is Designed To Do

**RateShift** is Moov Parcel's internal **2027 Courier Price Increase, Fuel Surcharge & Customer Rate Card Studio** connected to the **Despatch Cloud Billing API** (`https://production.billingapi.co.uk`).

It solves five operational problems:
1. **Simulate & Generate Branded 2027 Customer Rate Cards** (`100%` read-only — zero writes to Billing API) across all 6 active domestic/parcelshop rate card formats, with live inline price tweaking, Word (`.docx`) export, and full-bleed vector A4 `.pdf` export.
2. **Group & Audit Customer Fuel Surcharges** using the Billing API's `GET /api/prices/customer-fuel-surcharges` endpoint, flagging customers not on valid rates (e.g. `7.9%` or `9.5%`) and allowing bulk selection & push back to Billing API (guarded by the System Safety Lock).
3. **Manage Annual Price Increases Safely** with customer-level exclusions, cutoff-date exemptions, custom `%` overrides, and a two-step **System Safety Lock** so live rates are never accidentally pushed.
4. **Identify & Clean Up Dormant / Departed Customers ("Potential Leavers")** via invoice-date checks (`>= 30 days` without a non-zero invoice) and remove test/departed companies permanently from RateShift without mutating Despatch Cloud.
5. **Multi-User Team Access & Audit Trail** so any team member invited to RateShift has every change stamped with their name, email, timestamp, target, and action details.

---

## 2. Non-Negotiable Business & Pricing Rules

> **Critical for any AI/developer continuing this project:**
> 1. **NEVER use Moov's cost prices as customer fallback rates.** Whenever a customer is missing a rate for a service/band on a rate card, fall back to a **safe retail price above cost** (never cost):
>    - **DPD Drop to Shop cost:** `£3.44` (never use — retail fallbacks are `£5.95` 20kg, `£5.25` 5kg, `£4.65` 2kg).
>    - **DHL cost prices:** `£4.36`, `£2.70`, `£3.94` (never use — retail fallbacks are above cost).
>    - **Yodel C2C cost prices:** `£2.45`, `£2.80`, `£3.70`, `£4.60` (never use — retail fallbacks are `£2.95`, `£3.30`, `£4.20`, `£5.10`).
> 2. **Rate Card Studio is strictly READ-ONLY.** Generating JSON previews, `.docx`, or `.pdf` rate cards must **never** mutate the Despatch Cloud Billing API.
> 3. **Keep Rate Cards Customer-Facing.** Never show internal tags like `"2027 Standard"` or `"% Increase"` columns on the exported customer rate sheet.
> 4. **Courier Mappings Specific to Moov Parcel:**
>    - **`AGL` = Yodel Domestic (`Xpect`)** (NOT Yodel C2C, NOT InPost). Currently `Yodel Domestic` is the only courier under `AGL`, so it takes `AGL`'s price increase.
>    - **`PC` (Pro Carrier)** is retired/inactive — excluded from Fuel Groups and ignored by Yodel Domestic rate cards.
>    - **`RM` (Royal Mail)** is API label-fee only — ignored in Fuel Groups.
> 5. **Safety Lock Enforcement:** Live pushes (rates or fuel surcharges) to non-test customers in the Billing API are blocked (`HTTP 403`) whenever `safety_lock !== 'UNLOCKED'`.
> 6. **`db.dbDriver === 'postgres'`:** Always check `db.dbDriver === 'postgres'` (never `db.usePostgres`) when writing SQL queries that differ between PostgreSQL and `JSON-STORE`.

---

## 3. What We Have Built So Far

### A. 2027 Customer Rate Card Studio (6 Formats)
- **Customer-First Selection:** Picking a customer dynamically filters the **Carrier** dropdown (`GET /api/rate-card-carriers/:dcId`) to only show rate cards that actually exist for that customer.
- **Moov Parcel Branding:** Official `#26166F` / `#2F1956` violet, `#1DFB9D` electric mint, `#171B2D` navy, `Jost` & `Mulish` fonts, full-bleed edge-to-edge header/footer banners (`public/brand/moov-header.png`, `public/brand/moov-footer.png`), rounded tables, and a red danger-zone **Insurance** callout (`#FEF2F2` / `#FCA5A5` / `#7F1D1D`).
- **Live Fuel Surcharge Integration:** All 6 rate cards automatically pull the customer's live Billing API fuel surcharge for that courier group (cached 5 minutes), with a **Fuel %** simulation box in the Studio to preview new fuel percentages without pushing.

| Carrier Key | Rate Card | Builder File | Key Logic |
| :--- | :--- | :--- | :--- |
| `dpd` | DPD Domestic | `src/rateCardDpd.js` | 3 key drivers bespoke (`DPD Next Day`, `Multibox` sub-price, `Expresspak` or `Parcel 2Kg`), remaining rows standard 2027 tariff (or `all_bespoke` mode). |
| `dpddrop` | DPD Drop to Shop (Parcelshop) | `src/rateCardDpdDrop.js` | Maps `DPD Drop Off Next Day` (`20kg`, `5kg`, `2kg`) and `DPD Drop Off Two Day` (`Highlands & Islands`, `Northern Ireland`, `Isle of Man`), avoiding `£3.44` cost. |
| `dhl` | DHL Domestic (First & Sub) | `src/rateCardDhl.js` | Zones A & B bespoke first/sub + Bagit; Zones C & D static; handles missing sub-prices (shows `N/A`); adds separate `Leave Safe` & `Perishable` lines when configured. |
| `inpost` | InPost Domestic | `src/rateCardInpost.js` | Maps `InPost 2Door Small`, `InPost 2 Door Medium`, `InPost 2Door Large` + Out of Area & Oversize surcharges. |
| `yodc2c` | Yodel C2C (Parcelshop) | `src/rateCardYodelC2c.js` | Maps by weight band (`0-1kg` → `Xpect Mini 1kg`, `1-2kg` → `2kg`, `2-5kg` → `Medium 5kg`, `5-10kg` → `10kg`), preferring `Yodel C2C` over `Print in Store`. |
| `yodel` | Yodel Domestic (`AGL` Xpect) | `src/rateCardYodel.js` | Maps `Mini 48`, `Medium 48`, `Large 48`, `Mini 24`, `Medium 24`, `Large 24` exclusively from `AGL` (ignoring retired `PC`), with Non-Machinable, OOG 1–3, and Transit Days tables. |

---

### B. Fuel Surcharge Service Groups (`src/fuelGroups.js`)
- Groups 107 active courier services (with `RM` and `PC` excluded) under clean headers:
  - `DPD Domestic`, `DPD Drop Off`, `DHL Domestic`, `InPost`, `Yodel C to C`, `Yodel Domestic`, `DPD International Road`, `DPD International Air`, `UPS Standard`, `UPS Express`, plus `Other / Unassigned`.
- Accessible via **Settings → Fuel Surcharge Groups**, supporting **drag-and-drop** (`⋮⋮` handles) and dropdown reassignment, plus a **Live Customer Check** bar (`GET /api/fuel-surcharges/live/:dcId`).
- Live Billing API fuel pulls are cached for **5 minutes** per customer (`LIVE_FUEL_CACHE`).

---

### C. Fuel Surcharge Compliance Audit & Push (`src/fuelAudit.js`)
- Accessible via **Settings → Fuel Compliance Audit**.
- Lets you configure per Fuel Group:
  - **Valid Old Rate %** (e.g. `7.9%` for DPD & DHL)
  - **Valid New Rate %** (e.g. `9.5%` for DPD & DHL)
  - Optional **Flag If Less Than (%)** threshold
- **Rule:** Customers on **either** the Valid Old Rate (`7.9%`) **or** Valid New Rate (`9.5%`) pass cleanly; anyone on a different rate (e.g. `5%`, `5.2%`, `6%`) or with mixed service `%`s is flagged.
- **Bulk Fix & Push:** Checkboxes (`Select All` or individual rows) + target `%` input (`7.9%` / `9.5%` quick chips) + **Push Selected to Billing API** (`POST /api/fuel-audit/push`). Includes an inline **Safety Lock Unlock/Re-Lock** button right in the modal header so you don't have to leave the page.

---

### D. Potential Leavers & Permanent Local Deletion (`src/db.js`, `src/server.js`)
- Accessible via **Settings → Potential Leavers**.
- Lists customers with no non-zero invoice in `30+` days (`30 / 60 / 90 / 180` day threshold) with a live **Scan Billing API Invoices** button.
- Supports **Mark Left**, **Keep** (dismiss), **Delete**, and **Delete Selected** (`DELETE /api/customers/:dcId`, `POST /api/customers/bulk-delete`).
- Deleted customers are added to a persistent `deleted_customers` blocklist in `campaign_settings` so **Sync API** never re-imports them (while leaving Despatch Cloud untouched).

---

### E. Team Users, Invites & Audit Trail (`src/teamAudit.js`)
- Accessible via **Settings → Team Users & Audit Trail**.
- Primary Admin is **Ross Jermy (`ross.jermy@moovparcel.co.uk`)** (all earlier placeholder records migrated).
- Supports inviting users (`Admin` / `Editor` / `Viewer`) with a copyable `?invite=<token>` link, switching active user (`Act As`), and viewing the latest 100 audited actions (`audit_logs`) stamped with `X-Actor-Name` and `X-Actor-Email`.

---

### F. Moov Parcel UI Rebrand & Performance Fix (`public/index.html`)
- Rebranded the entire web app to match `www.moovparcel.co.uk` and your live Moov Parcel portal (`#080631` midnight blue, `#26166F` / `#2F1956` violet, `#1DFB9D` electric mint pill buttons, `Jost` + `Mulish` fonts, official `/brand/moov-logo.svg`, zero emojis on action buttons).
- Consolidated admin tools into a clean **Settings** modal so the top header bar only shows **2027 Rate Card Studio**, **Settings**, **Billing API Live**, and **Theme Toggle**.
- Fixed browser crashes on large accounts like **Bessette (`MOOV-0144`, `37,919` rate rows)** by adding `limit`/`offset` pagination (`200` rows/page) + search filtering to `GET /api/rates/preview` and `#rate-modal`.

---

## 4. Key Files & Endpoints Reference

| File | Responsibility |
| :--- | :--- |
| `src/server.js` | Express server, API routes, Safety Lock, Rate Card routing, Leavers, Team/Fuel Audit endpoints |
| `src/db.js` | Dual DB abstraction (`JSON-STORE` via `data/store.json` + PostgreSQL), `deleteCustomer()` |
| `src/billingApi.js` | Despatch Cloud Billing API client (`https://production.billingapi.co.uk`) |
| `src/scheduler.js` | Rate increase calculation engine (`calculateCustomerRates`) & cron scheduler |
| `src/fuelGroups.js` | 10 Fuel Surcharge Groups, `RM`/`PC` exclusions, 5-min cached live fuel pull |
| `src/fuelAudit.js` | Fuel compliance rules (`campaign_settings`) & read-only Billing API scan |
| `src/teamAudit.js` | Team users, invite tokens, `audit_logs` actor stamping & retrieval |
| `src/rateCard*.js` | 6 rate card generators (`Dpd`, `DpdDrop`, `Dhl`, `Inpost`, `YodelC2c`, `Yodel`) |
| `public/index.html` | Full Moov Parcel UI, Rate Card Studio, Settings, Fuel Groups, Fuel Audit, Leavers, Team Audit |

---

## 5. Remaining Work / Next Steps for Josh

1. **Test & Sign Off Sample Rate Cards (Manual Comparison):**
   - Compare generated 2027 `.pdf` / `.docx` outputs against manual calculations across your test customers (e.g. `MOOV-0144` Bessette, `MOOV-0106` Boori, `MOOV-0141` JST Supplies, `MOOV-0169` Xplore, `MOOV-0212` Truck Cranes, `MOOV-0177` My Shadow, `MOOV-0015` Green Footprint).
2. **Run Potential Leavers Cleanup:**
   - Open **Settings → Potential Leavers**, run **Scan Billing API Invoices**, and delete any remaining test accounts or departed customers (`Isoclean`, `Xplore Brands`, `test Jan`, etc.).
3. **Run Fuel Compliance Audit & Fix Mismatches:**
   - Open **Settings → Fuel Compliance Audit**, verify your Valid Old (`7.9%`) & New (`9.5%`) rules for DPD, DHL, and Yodel, run the live scan, select customers who should be on `7.9%` (or `9.5%`), unlock Safety Lock, and push updates to Billing API.
4. **Invite Team Members:**
   - Open **Settings → Team Users & Audit Trail** to invite colleagues so every future change is logged under their own name.
5. **Railway Deployment Settings:**
   - Ensure `BILLING_API_TOKEN` and `DATABASE_URL` are set in Railway Variables, and disable **Wait for CI** / **Deployment Approvals** in Railway **Service → Settings** if you want automatic deploys on every `git push`.
6. **Optional Future Enhancements:**
   - Bulk-generate / ZIP download rate cards for all active customers for email distribution.
   - Add automated rate-card email dispatch once 2027 pricing is finalised.
