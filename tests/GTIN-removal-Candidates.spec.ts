// GTIN-removal-Candidates.spec.ts
import { test } from '@playwright/test';
import fs from 'fs';
import ExcelJS from 'exceljs';

const STORAGE_FILE = 'auth.json';
const EXCEL_FILE = 'data-test.xlsx'; // Excel file (first worksheet will be used)

if (!fs.existsSync(STORAGE_FILE)) {
  throw new Error(`${STORAGE_FILE} storage state file not found.`);
}
if (!fs.existsSync(EXCEL_FILE)) {
  throw new Error(`${EXCEL_FILE} not found. Place data-test.xlsx in the same folder.`);
}

test.use({ storageState: STORAGE_FILE });

// Set whole-file timeout to 2 minutes
test.setTimeout(400000);

function escapeRegex(str: string) {
  return str.replace(/[.*+?^${}()|[\\]\\]/g, '\\$&');
}

/**
 * Reads workbook and returns { workbook, worksheet, rows, commentCol }
 * rows: [{ client, retailer, presentGTIN, gtin, productNumber, rowNumber }]
 * Logic:
 *  - Only uses "Present GTIN" column from Excel.
 *  - Only keeps rows where Present GTIN is present (non-empty).
 *  - Ensures a "Comment" column exists and returns its column index.
 */
async function readRowsFromExcel(path: string) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(path);
  const worksheet = workbook.worksheets[0]; // Use first sheet (index 0)
  if (!worksheet) return { workbook: null, worksheet: null, rows: [], commentCol: -1 };

  // read headers from first row
  const headerRow = worksheet.getRow(1);
  const headers: string[] = [];
  headerRow.eachCell({ includeEmpty: true }, (cell) => {
    const t = (cell && cell.text) ? String(cell.text).trim() : '';
    headers.push(t);
  });

  // build lowercase header map
  const keyMap: Record<string, { header: string; index: number }> = {};
  headers.forEach((h, idx) => {
    if (h) keyMap[h.toLowerCase().trim()] = { header: h, index: idx + 1 };
  });

  const findHeaderIndex = (pred: (h: string) => boolean) => {
    const found = headers.findIndex(h => !!h && pred(h.toLowerCase().trim()));
    return found >= 0 ? found + 1 : -1;
  };

  const clientIdx =
    (keyMap['client'] && keyMap['client'].index) ||
    findHeaderIndex(h => h.includes('client'));

  const retailerIdx =
    (keyMap['retailer'] && keyMap['retailer'].index) ||
    findHeaderIndex(h => h.includes('retailer'));

  // Present GTIN ONLY (no Correct GTIN usage now)
  const presentGtinIdx =
    (keyMap['present gtin'] && keyMap['present gtin'].index) ||
    findHeaderIndex(h => h.includes('present gtin'));

  if (presentGtinIdx === -1 || presentGtinIdx == null) {
    throw new Error(
      `Present GTIN column not found. Expected 'Present GTIN'. Available headers: ${headers.join(', ')}`
    );
  }

  // Product Number detection: explicitly include "pd num"
  const productNumberIdx =
    (keyMap['pd num'] && keyMap['pd num'].index) ||
    (keyMap['product number'] && keyMap['product number'].index) ||
    (keyMap['product no'] && keyMap['product no'].index) ||
    (keyMap['product_id'] && keyMap['product_id'].index) ||
    (keyMap['product id'] && keyMap['product id'].index) ||
    findHeaderIndex(h =>
      h === 'pd num' ||
      h.includes('product number') ||
      h.includes('product no') ||
      h.includes('product#') ||
      h.includes('product_id') ||
      h.includes('product id')
    );

  // ensure Comment column exists (case-insensitive)
  let commentCol =
    (keyMap['comment'] && keyMap['comment'].index) ||
    findHeaderIndex(h => h === 'comment' || h === 'comments');

  if (commentCol === -1) {
    // add header in next column
    commentCol = headers.length + 1;
    worksheet.getRow(1).getCell(commentCol).value = 'Comment';
    headers[commentCol - 1] = 'Comment';
  }

  const rows: {
    client: string;
    retailer: string;
    presentGTIN: string;
    gtin: string;
    productNumber: string;
    rowNumber: number;
  }[] = [];

  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return; // skip header

    const get = (idx: number | undefined) => {
      if (!idx || idx === -1) return '';
      const cell = row.getCell(idx);
      return (cell && cell.text) ? String(cell.text).trim() : '';
    };

    const client = get(clientIdx);
    const retailer = get(retailerIdx);
    const presentGTIN = get(presentGtinIdx);
    const productNumber = get(productNumberIdx);

    // Only use Present GTIN and only keep rows where Present GTIN exists
    const gtin = presentGTIN || '';

    if (gtin) {
      rows.push({
        client,
        retailer,
        presentGTIN,
        gtin,          // this is what the script uses for search and updates
        productNumber,
        rowNumber
      });
    }
    // If Present GTIN is empty, row is ignored completely (no GTIN entry in ITools)
  });

  return { workbook, worksheet, rows, commentCol };
}

async function waitForEnabled(locator: any, timeoutMs = 15000, pollMs = 200) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const disabled = await locator.evaluate((el: any) => !!(el.disabled || el.getAttribute('aria-disabled') === 'true'));
      if (!disabled) return true;
    } catch (e) { }
    await new Promise(r => setTimeout(r, pollMs));
  }
  return false;
}

/*
  Strict product detection:
  - Wait up to waitMs for either:
    * the explicit "No Products Found" empty state, OR
    * a product-card-like container (article, .product-card, [data-testid*="product"]) that contains the exact GTIN text.
*/
async function waitForProductCardWithGTIN(page: any, gtin: string, waitMs = 7000, pollMs = 300) {
  const deadline = Date.now() + waitMs;
  const noProducts = page.locator('text=No Products Found');

  const cardSelectors = [
    `article:has-text("${gtin}")`,
    `.product-card:has-text("${gtin}")`,
    `[data-testid*="product"]:has-text("${gtin}")`,
    `.MuiCard-root:has-text("${gtin}")`,
    `:has(img):has-text("${gtin}")`
  ];

  while (Date.now() < deadline) {
    try {
      if (await noProducts.isVisible().catch(() => false)) {
        return { found: false, reason: 'no-products-text' };
      }

      for (const sel of cardSelectors) {
        const loc = page.locator(sel);
        const count = await loc.count().catch(() => 0);
        if (count > 0) {
          for (let i = 0; i < count; i++) {
            if (await loc.nth(i).isVisible().catch(() => false)) {
              return { found: true, reason: 'product-card', selector: sel };
            }
          }
        }
      }
    } catch (e) {
      // ignore and retry
    }
    await new Promise(r => setTimeout(r, pollMs));
  }

  if (await noProducts.isVisible().catch(() => false)) {
    return { found: false, reason: 'no-products-text' };
  }

  return { found: false, reason: 'timeout-no-evidence' };
}

// Globals populated in beforeAll
let workbook: any, worksheet: any, rows: any[], commentCol: number;

test.beforeAll(async () => {
  const result = await readRowsFromExcel(EXCEL_FILE);
  workbook = result.workbook;
  worksheet = result.worksheet;
  rows = result.rows;
  commentCol = result.commentCol;

  console.log(`Found ${rows.length} rows with Present GTIN in ${EXCEL_FILE}. Using comment column: ${commentCol}`);

  // save immediately if we added the Comment header
  if (workbook) {
    await workbook.xlsx.writeFile(EXCEL_FILE);
  } else {
    console.warn(`Workbook is null - sheet 2 may not exist in ${EXCEL_FILE}`);
  }
});

test('process rows from Excel (Client, Retailer, Present GTIN, PD NUM) - write results to Comment column', async ({ page }) => {
  if (!rows.length) {
    test.skip(true, 'No Present GTIN rows found in Excel.');
    return;
  }

  // Reuse same page; track previous client/retailer & first-time init
  let prevClient: string | null = null;
  let prevRetailer: string | null = null;
  let initialized = false;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const { client, retailer, gtin, presentGTIN, productNumber, rowNumber } = row;

    await test.step(
      `Client:${client || '<none>'} Retailer:${retailer || '<none>'} PresentGTIN(for search & update):${presentGTIN || '<none>'} PD_NUM:${productNumber || '<none>'}`,
      async () => {
        const p = page;
        let clientChanged = false;

        try {
          // -----------------------------
          // Initial navigation (first row)
          // -----------------------------
          if (!initialized) {
            await p.goto('https://itools-prod.ef.uk.com/www/clientView/products', {
              waitUntil: 'domcontentloaded',
              timeout: 60000,
            });

            const openBtn = p.getByRole('button', { name: 'Open' }).first();
            await openBtn.waitFor({ state: 'visible', timeout: 15015 });

            const enabled = await waitForEnabled(openBtn, 15000);
            if (!enabled) throw new Error('Open button remained disabled after wait');

            await openBtn.click({ timeout: 10000 });
            initialized = true;
          }

          // =========================
          // Client selection - only if changed
          // =========================
          if (client && client !== prevClient) {
            clientChanged = true;
            try {
              const clientCombo = p.getByRole('combobox', { name: 'Client', exact: true });
              await clientCombo.waitFor({ timeout: 7000 });
              await clientCombo.click();

              // From 2nd Excel row onwards, clear previous client selection
              if (i > 0) {
                try {
                  await p.getByRole('button', { name: 'Clear' }).click({ timeout: 2000 });
                  console.log('✓ Cleared previous client selection');
                } catch {
                  console.warn('Clear button not found for Client – continuing without clearing');
                }
              }

              await clientCombo.fill(client);

              const rxClient = new RegExp(`^${escapeRegex(client)}$`, 'i');
              const clientOption = p.getByRole('option', { name: rxClient }).first();
              const optionAppeared = await clientOption
                .waitFor({ state: 'visible', timeout: 2000 })
                .then(() => true)
                .catch(() => false);

              if (optionAppeared) {
                await clientOption.click();
              } else {
                await clientCombo.press('Enter');
              }

              prevClient = client;
              console.log(`✓ Selected client: ${client}`);
            } catch (e: unknown) {
              const message = e instanceof Error ? e.message : String(e);
              console.warn(`Client selection failed for "${client}": ${message}`);
            }
          } else if (client) {
            console.log(`↻ Reusing same client: ${client}`);
          }

          // =========================
          // Retailer selection - only if changed
          // =========================
          if (retailer && retailer !== prevRetailer) {
            try {
              const retailersCombo = p.getByRole('combobox', { name: 'Retailers' });
              await retailersCombo.waitFor({ timeout: 7000 });
              await retailersCombo.click();

              // From 2nd Excel row onwards, clear previous retailer selection
              if (i > 0 && !clientChanged) {
                try {
                  await p.getByRole('button', { name: 'Clear' }).click({ timeout: 2000 });
                  console.log('✓ Cleared previous retailer selection');
                } catch {
                  console.warn('Clear button not found for Retailers – continuing without clearing');
                }
              }

              await retailersCombo.fill(retailer);

              const rx = new RegExp(`^${escapeRegex(retailer)}$`, 'i');
              const opt = p.getByRole('option', { name: rx }).first();
              const optionAppeared = await opt
                .waitFor({ state: 'visible', timeout: 2000 })
                .then(() => true)
                .catch(() => false);

              if (optionAppeared) {
                await opt.click();
              } else {
                await retailersCombo.press('Enter');
              }

              prevRetailer = retailer;
              console.log(`✓ Selected retailer: ${retailer}`);
            } catch (e: unknown) {
              const message = e instanceof Error ? e.message : String(e);
              console.warn('Retailer selection failed:', message);
            }
          } else if (retailer) {
            console.log(`↻ Reusing same retailer: ${retailer}`);
          }

          // =========================
          // GTIN entry (Present GTIN)
          // =========================
          if (gtin) {
            const gtinCombo = p.getByRole('combobox', { name: 'GTIN' });
            await gtinCombo.waitFor({ timeout: 7000 });

            // Clear previous GTIN in search panel from 2nd row onwards
            if (i > 0 && !clientChanged) {
              try {
                await gtinCombo.click();
                await p.locator('#menu-id').first().click();
                await p.getByText('Clear').click();
                await p.waitForTimeout(200);
                console.log('✓ Cleared previous GTIN');
              } catch {
                // ignore if clear menu not available
              }
            }

            await gtinCombo.click();
            await gtinCombo.fill(gtin);
            await gtinCombo.press('Enter');
          }

          // --- Clear previous Product Number from 2nd row onwards (if same client) ---
          // --- Clear previous Product Number from 2nd row onwards (optional) ---
          if (i > 0 && !clientChanged) {
            try {
              // Always try to focus the Product Number combobox
              const prodCombo = p.getByRole('combobox', { name: 'Product Number' });
              await prodCombo.waitFor({ timeout: 3000 });
              await prodCombo.click();

              // Try to open the menu and click "Clear" – if THIS fails, just log and move on
              try {
                const menu = p.locator('#menu-id').nth(1);
                const menuVisible = await menu
                  .isVisible({ timeout: 1000 })
                  .catch(() => false);

                if (menuVisible) {
                  await menu.click();
                  const clearOption = p.getByText('Clear');
                  await clearOption.click({ timeout: 1000 });
                  await p.waitForTimeout(150);
                  console.log('✓ Cleared previous Product Number');
                } else {
                  console.log('⚠ Product Number clear menu not found – continuing without clearing');
                }
              } catch (e) {
                console.log('⚠ Failed to click Clear for Product Number – continuing to next step');
              }
            } catch {
              // Combobox itself not found – nothing to clear, continue
              console.log('⚠ Product Number combobox not found – continuing without clearing');
            }
          }


          // --- Product Number (PD NUM) entry from Excel ---
          if (productNumber) {
            try {
              const prodCombo = p.getByRole('combobox', { name: 'Product Number' });
              await prodCombo.waitFor({ timeout: 5000 });

              await prodCombo.click();
              await prodCombo.fill(productNumber);
              await prodCombo.press('Enter');
              console.log(`Filled PD NUM: ${productNumber}`);
            } catch (e: unknown) {
              const message = e instanceof Error ? e.message : String(e);
              console.warn(`PD NUM entry failed for "${productNumber}": ${message}`);
            }
          }

          // =========================
          // Detection by GTIN
          // =========================
          const detection = await waitForProductCardWithGTIN(p, gtin, 7000, 300);
          if (!detection.found) {
            const msg = `product not found`;
            console.log(`❌ ${msg} for Present GTIN used for search ${gtin || 'N/A'}`);
            try {
              worksheet.getRow(rowNumber).getCell(commentCol).value = msg;
              await workbook.xlsx.writeFile(EXCEL_FILE);
            } catch (e: unknown) {
              const message = e instanceof Error ? e.message : String(e);
              console.warn('Failed to write comment to Excel:', message);
            }

            try {
              const safe = (gtin || 'no_gtin').replace(/[^a-z0-9]/gi, '_').slice(0, 40);
              await p.screenshot({ path: `not_found_${safe}.png`, fullPage: true }).catch(() => { });
            } catch { }

            return;
          }

          // Product found -> open details
          try {
            await p.getByRole('img').click({ modifiers: ['ControlOrMeta'] });
            await p.keyboard.press('r');
          } catch { }

          try {
            const productNumberTextbox = p.getByRole('textbox', { name: 'Product Number' });
            await productNumberTextbox.waitFor({ timeout: 5000 });
            await productNumberTextbox.dblclick();
            await productNumberTextbox.press('ControlOrMeta+c');
          } catch { }

          const noProductsFound2 = await p
            .getByText('No Products Found')
            .isVisible({ timeout: 2000 })
            .catch(() => false);
          if (noProductsFound2) {
            console.log(`❌ product not found for GTIN ${gtin}`);
            try {
              worksheet.getRow(rowNumber).getCell(commentCol).value = ' product not found';
              await workbook.xlsx.writeFile(EXCEL_FILE);
            } catch (e: unknown) {
              const message = e instanceof Error ? e.message : String(e);
              console.warn('Failed to write comment to Excel:', message);
            }
            return;
          }

          // Retailers Navigation
          {
            const tabs = ['Retailers'];
            for (const t of tabs) {
              try {
                await p.getByRole('tab', { name: t }).click({ timeout: 3000 });
              } catch { }
            }
          }

          // Handle retailer split & GTIN removal
          if (retailer && productNumber) {
            try {
              const testId = `${retailer}_${productNumber}`;

              const retailerRows = p.getByRole('textbox', { name: 'Product Number' });
              const rowCount = await retailerRows.count();

              if (rowCount > 1) {
                console.log(`✓ ${rowCount} retailer rows found for ${testId} - performing split...`);

                await p.getByTestId(testId).locator('#menu-id').click();
                await p.waitForTimeout(300);

                const splitOption = p.getByText('Split Retailer Product');
                await splitOption.waitFor({ state: 'visible', timeout: 2000 });
                await splitOption.click({ force: true, timeout: 2000 });

                const confirmButton = p.getByRole('button', { name: /split retailer product/i });
                await confirmButton.waitFor({ state: 'visible', timeout: 5000 });
                await confirmButton.click({ timeout: 5000 });
                console.log(`✓ Split completed for ${testId}`);

                await p.getByRole('combobox', { name: 'PDB ID' }).click({ timeout: 3000 });
                await p.locator('#menu-id').first().click({ timeout: 3000 });
                await p.getByText('Clear').click({ timeout: 3000 });

                await p.reload({ timeout: 10000 });
                console.log('✓ Page refreshed successfully after split');
                await p.waitForTimeout(300);
              } else {
                console.log(`✓ Only one retailer row found for ${testId} - no split needed`);
              }

              // After split/no-split: open product again & go back to Retailers tab
              try {
                await p.getByRole('img').click({ modifiers: ['ControlOrMeta'] });
                await p.keyboard.press('r');
              } catch { }

              {
                const tabs = ['Retailers'];
                for (const t of tabs) {
                  try {
                    await p.getByRole('tab', { name: t }).click({ timeout: 3000 });
                  } catch { }
                }
              }

              const retailerRowsAfter = await p.getByRole('textbox', { name: 'Product Number' }).count();

              if (retailerRowsAfter > 1) {
                console.log("❌ Split didn't work properly — multiple retailer rows still present. Need to split again.");
                return;
              }

              console.log("✓ Only one retailer row present — safe to proceed to next process.");

              // ========================
              // General tab (GTIN removal)
              // ========================
              try {
                await p.getByRole('tab', { name: 'General' }).click({ timeout: 3000 });
                console.log("✓ Navigated to General tab successfully.");

                if (presentGTIN) {
                  const gtinTextbox = p.getByRole('textbox', { name: 'GTIN' });

                  await gtinTextbox.click();
                  await gtinTextbox.dblclick();
                  await p.keyboard.press('Delete');

                  try {
                    await p.getByRole('button', { name: 'Save' }).click({ timeout: 3000 });
                    await p.waitForTimeout(300);
                    console.log("✓ Saved GTIN removal in General tab");
                  } catch (e) {
                    const msg = "❌ Something went wrong while removing GTIN in General tab (Save failed)";
                    console.log(msg);

                    try {
                      worksheet.getRow(rowNumber).getCell(commentCol).value = msg;
                      await workbook.xlsx.writeFile(EXCEL_FILE);
                    } catch { }

                    return;
                  }

                  const searchGtinCombo = p.getByRole('combobox', { name: 'GTIN' });
                  await searchGtinCombo.click();
                  await p.locator('#menu-id').first().click();
                  await p.getByText('Clear').click();
                  await p.waitForTimeout(300);

                  await searchGtinCombo.click();
                  await searchGtinCombo.fill(presentGTIN);
                  await searchGtinCombo.press('Enter');

                  await p.waitForTimeout(1500);

                  const noProductsFoundAfterUpdate = await p
                    .getByText('No Products Found')
                    .isVisible({ timeout: 2000 })
                    .catch(() => false);

                  if (noProductsFoundAfterUpdate) {
                    console.log(`✓ GTIN removal verification successful for product ${productNumber}`);
                  } else {
                    console.log(`❌ GTIN removal verification failed for product ${productNumber}`);
                  }
                } else {
                  console.log("ℹ No Present GTIN in Excel for this row - skipping General tab GTIN update.");
                }
              } catch (e) {
                const msg = "❌ Something went wrong while removal GTIN in General tab";
                console.log(msg);

                try {
                  worksheet.getRow(rowNumber).getCell(commentCol).value = msg;
                  await workbook.xlsx.writeFile(EXCEL_FILE);
                } catch { }

                return;
              }

            } catch (e: unknown) {
              const message = e instanceof Error ? e.message : String(e);
              console.warn(`Failed to handle retailer menu for ${retailer}_${productNumber}:`, message);
            }
          }

          // ========================
          // Move Product back to Candidate
          // ========================
          try {

            await p.getByRole('combobox', { name: 'GTIN' }).click();
            await p.locator('#menu-id').first().click();
            await p.getByText('Clear').click();
            console.log('✓ Cleared previous GTIN');
            await p.getByRole('img').click({
              modifiers: ['ControlOrMeta']
            });
            await p.getByRole('button', { name: 'Actions' }).click();
            await p.getByText('Move Product back to Candidate').click();
            await p.getByRole('button', { name: 'Move' }).click();
            await p.waitForTimeout(300);
            console.log('✓ Moved Product back to Candidate');
          } catch (e) {
            const msg = "❌ Something went wrong while moving product back to candidate";
            console.log(msg);

            try {
              worksheet.getRow(rowNumber).getCell(commentCol).value = msg;
              await workbook.xlsx.writeFile(EXCEL_FILE);
            } catch { }

            return;
          }

          // ========================
          // Verification: search by product number (after irrelevant)
          // ========================
          try {
            const verifyProdCombo = p.getByRole('combobox', { name: 'Product Number' });

            await verifyProdCombo.click();
            await p.locator('#menu-id').click();
            await p.getByText('Clear').click();
            await p.waitForTimeout(150);
            console.log('✓ Cleared previous Product Number');

            await verifyProdCombo.click();
            await verifyProdCombo.fill(productNumber);
            await verifyProdCombo.press('Enter');

            await p.waitForTimeout(1500);

            const noProductsFoundAfterUpdate = await p
              .getByText('No Products Found')
              .isVisible({ timeout: 2000 })
              .catch(() => false);

            if (noProductsFoundAfterUpdate) {
              console.log(`✓ moving back to candidate success for product number ${productNumber}`);
            } else {
              console.log(`❌ moving back to candidate failed for product number ${productNumber}`);
            }

          } catch (e) {
            console.warn('Failed during verification search by product number', e);
          }

          // ========================
          // Final success update
          // ========================
          try {
            worksheet.getRow(rowNumber).getCell(commentCol).value = 'completed';
            await workbook.xlsx.writeFile(EXCEL_FILE);
          } catch (e: unknown) {
            const message = e instanceof Error ? e.message : String(e);
            console.warn('Failed to write completion comment to Excel:', message);
          }

          console.log(`✅ Completed GTIN ${gtin}`);
        } catch (err: unknown) {
          const errMsg = `Error: ${err instanceof Error ? err.message : String(err)}`;
          console.error(`❌ ${errMsg} for GTIN ${gtin}`);
          try {
            worksheet.getRow(rowNumber).getCell(commentCol).value = errMsg;
            await workbook.xlsx.writeFile(EXCEL_FILE);
          } catch (e: unknown) {
            const message = e instanceof Error ? e.message : String(e);
            console.warn('Failed to write error comment to Excel:', message);
          }
        }
      }
    );
  }

  console.log('All rows finished.');
});
