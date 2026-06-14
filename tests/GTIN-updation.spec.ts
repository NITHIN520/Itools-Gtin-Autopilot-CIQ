// GTIN-updation.spec.js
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
test.setTimeout(9000000);

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\\]\\]/g, '\\$&');
}

/**
 * Reads workbook and returns { workbook, worksheet, rows }
 * rows: [{ client, retailer, presentGTIN, correctGTIN, gtin, productNumber, rowNumber }]
 * Also ensures a "Comment" column exists and returns its column index.
 */
async function readRowsFromExcel(path) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(path);
  const worksheet = workbook.worksheets[0]; // Use first sheet (index 0)
  if (!worksheet) return { workbook: null, worksheet: null, rows: [], commentCol: -1 };

  // read headers from first row
  const headerRow = worksheet.getRow(1);
  const headers = [];
  headerRow.eachCell({ includeEmpty: true }, (cell) => {
    const t = (cell && cell.text) ? String(cell.text).trim() : '';
    headers.push(t);
  });

  // build lowercase header map
  const keyMap = {};
  headers.forEach((h, idx) => {
    if (h) keyMap[h.toLowerCase().trim()] = { header: h, index: idx + 1 };
  });

  const findHeaderIndex = (pred) => {
    const found = headers.findIndex(h => !!h && pred(h.toLowerCase().trim()));
    return found >= 0 ? found + 1 : -1;
  };

  const clientIdx =
    (keyMap['client'] && keyMap['client'].index) ||
    findHeaderIndex(h => h.includes('client'));

  const retailerIdx =
    (keyMap['retailer'] && keyMap['retailer'].index) ||
    findHeaderIndex(h => h.includes('retailer'));

  // Separate indices for Present GTIN and Correct GTIN
  const presentGtinIdx =
    (keyMap['present gtin'] && keyMap['present gtin'].index) ||
    findHeaderIndex(h => h.includes('present gtin'));

  const correctGtinIdx =
    (keyMap['correct gtin'] && keyMap['correct gtin'].index) ||
    findHeaderIndex(h => h.includes('correct gtin'));

  // At least one GTIN column must exist
  if ((presentGtinIdx === -1 || presentGtinIdx == null) &&
    (correctGtinIdx === -1 || correctGtinIdx == null)) {
    throw new Error(`GTIN columns not found. Expected 'Present GTIN' and/or 'Correct GTIN'. Available headers: ${headers.join(', ')}`);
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

  // helper to get cell text
  const rows = [];
  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return; // skip header

    const get = (idx) => {
      if (!idx || idx === -1) return '';
      const cell = row.getCell(idx);
      return (cell && cell.text) ? String(cell.text).trim() : '';
    };

    const client = get(clientIdx);
    const retailer = get(retailerIdx);

    const presentGTIN = (presentGtinIdx && presentGtinIdx !== -1) ? get(presentGtinIdx) : '';
    const correctGTIN = (correctGtinIdx && correctGtinIdx !== -1) ? get(correctGtinIdx) : '';

    // gtin used for searching -> Prefer Present GTIN, fallback to Correct GTIN
    const gtin = presentGTIN || correctGTIN || '';

    const productNumber = get(productNumberIdx);

    // Only add rows where we have at least some GTIN to search with
    if (gtin) {
      rows.push({
        client,
        retailer,
        presentGTIN,
        correctGTIN,
        gtin,          // this is what the script uses for search
        productNumber,
        rowNumber
      });
    }
  });

  return { workbook, worksheet, rows, commentCol };
}

async function waitForEnabled(locator, timeoutMs = 15000, pollMs = 200) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const disabled = await locator.evaluate(el => !!(el.disabled || el.getAttribute('aria-disabled') === 'true'));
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
async function waitForProductCardWithGTIN(page, gtin, waitMs = 7000, pollMs = 300) {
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
let workbook, worksheet, rows, commentCol;

test.beforeAll(async () => {
  const result = await readRowsFromExcel(EXCEL_FILE);
  workbook = result.workbook;
  worksheet = result.worksheet;
  rows = result.rows;
  commentCol = result.commentCol;

  console.log(`Found ${rows.length} rows with GTIN in ${EXCEL_FILE}. Using comment column: ${commentCol}`);

  // save immediately if we added the Comment header
  if (workbook) {
    await workbook.xlsx.writeFile(EXCEL_FILE);
  } else {
    console.warn(`Workbook is null - sheet 2 may not exist in ${EXCEL_FILE}`);
  }
});

test('process rows from Excel (Client, Retailer, Present/Correct GTIN, PD NUM) - write results to Comment column', async ({ page }) => {
  if (!rows.length) {
    test.skip(true, 'No GTIN rows found in Excel.');
    return;
  }

  // Reuse same page; track previous client/retailer & first-time init
  let prevClient = null;
  let prevRetailer = null;
  let initialized = false;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const { client, retailer, gtin, presentGTIN, correctGTIN, productNumber, rowNumber } = row;

    await test.step(
      `Client:${client || '<none>'} Retailer:${retailer || '<none>'} GTIN(for search):${gtin} PresentGTIN:${presentGTIN || '<none>'} CorrectGTIN:${correctGTIN || '<none>'} PD_NUM:${productNumber || '<none>'}`,
      async () => {
        const p = page;
        // track if client changed in this iteration
        let clientChanged = false;

        try {
          // Only for the first row: navigate and open the filter panel
          if (!initialized) {
            await p.goto('https://itools-prod.ef.uk.com/www/clientView/products', {
              waitUntil: 'domcontentloaded',
              timeout: 60000,
            });

            const openBtn = p.getByRole('button', { name: 'Open' }).first();
            await openBtn.waitFor({ state: 'visible', timeout: 15000 });

            const enabled = await waitForEnabled(openBtn, 15000);
            if (!enabled) throw new Error('Open button remained disabled after wait');

            await openBtn.click({ timeout: 10000 });
            initialized = true;
          }

          // =========================
          // Client selection - only if changed (with clear from 2nd row)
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
            } catch (e) {
              console.warn(`Client selection failed for "${client}": ${e.message}`);
            }
          } else if (client) {
            // Same client as previous row – reuse it
            console.log(`↻ Reusing same client: ${client}`);
          }

          // =========================
          // Retailer selection - only if changed (with clear from 2nd row)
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
            } catch (e) {
              console.warn('Retailer selection failed:', e.message);
            }
          } else if (retailer) {
            console.log(`↻ Reusing same retailer: ${retailer}`);
          }

          // =========================
          // GTIN entry (uses row.gtin -> Present GTIN preferred, else Correct GTIN)
          // =========================
          const gtinCombo = p.getByRole('combobox', { name: 'GTIN' });
          await gtinCombo.waitFor({ timeout: 7000 });

          // Clear previous GTIN in search panel from 2nd row onwards
          // BUT do NOT clear if client changed in this row
          if (i > 0 && !clientChanged) {
            try {
              await gtinCombo.click();
              await p.locator('#menu-id').first().click();
              await p.getByText('Clear').click();
              await p.waitForTimeout(200);
              console.log('✓ Cleared previous GTIN');
            } catch (_) {
              // ignore if clear menu not available
            }
          }

          // Enter new GTIN
          await gtinCombo.click();
          await gtinCombo.fill(gtin);
          await gtinCombo.press('Enter');

          // --- Clear previous Product Number from 2nd row onwards ---
          // BUT do NOT clear if client changed in this row
          if (i > 0 && !clientChanged) {
            try {
              await p.getByRole('combobox', { name: 'Product Number' }).click();
              await p.locator('#menu-id').nth(1).click();
              await p.getByText('Clear').click();
              await p.waitForTimeout(150);
              console.log('✓ Cleared previous Product Number');
            } catch (_) {
              // ignore clearing errors if field doesn't exist
            }
          }

          // --- Product Number (PD NUM) entry from Excel ---
          if (productNumber) {
            try {
              const prodCombo = p.getByRole('combobox', { name: 'Product Number' });
              await prodCombo.waitFor({ timeout: 5000 });

              // Enter new Product Number
              await prodCombo.click();
              await prodCombo.fill(productNumber);
              await prodCombo.press('Enter');
              console.log(`Filled PD NUM: ${productNumber}`);

            } catch (e) {
              console.warn(`PD NUM entry failed for "${productNumber}": ${e.message}`);
            }
          }

          // Detection
          const detection = await waitForProductCardWithGTIN(p, gtin, 7000, 300);
          if (!detection.found) {
            const msg = `product not found`;
            console.log(`❌ ${msg} for GTIN used for search ${gtin} (Present: ${presentGTIN || 'N/A'}, Correct: ${correctGTIN || 'N/A'})`);
            // write comment into Excel
            try {
              worksheet.getRow(rowNumber).getCell(commentCol).value = msg;
              await workbook.xlsx.writeFile(EXCEL_FILE);
            } catch (e) {
              console.warn('Failed to write comment to Excel:', e.message);
            }

            // optional screenshot
            try {
              const safe = gtin.replace(/[^a-z0-9]/gi, '_').slice(0, 40);
              await p.screenshot({ path: `not_found_${safe}.png`, fullPage: true }).catch(() => { });
            } catch (e) { }

            return; // exit this iteration only
          }

          // Product found -> perform actions

          // Initial product selection
          try {
            await p.getByRole('img').click({ modifiers: ['ControlOrMeta'] });
            await p.keyboard.press('r');
          } catch (_) { }

          try {
            const productNumberTextbox = p.getByRole('textbox', { name: 'Product Number' });
            await productNumberTextbox.waitFor({ timeout: 5000 });
            await productNumberTextbox.dblclick();
            await productNumberTextbox.press('ControlOrMeta+c');
          } catch (_) { }

          // Check again if product was actually found after opening details
          const noProductsFound2 = await p
            .getByText('No Products Found')
            .isVisible({ timeout: 2000 })
            .catch(() => false);
          if (noProductsFound2) {
            console.log(`❌ product not found for GTIN ${gtin} after opening`);
            try {
              worksheet.getRow(rowNumber).getCell(commentCol).value = 'product not found';
              await workbook.xlsx.writeFile(EXCEL_FILE);
            } catch (e) {
              console.warn('Failed to write comment to Excel:', e.message);
            }
            return; // exit this iteration
          }

          // Retailers Navigation
          {
            const tabs = ['Retailers'];
            for (const t of tabs) {
              try {
                await p.getByRole('tab', { name: t }).click({ timeout: 3000 });
              } catch (_) { }
            }
          }

          // Handle retailer split:
          // - If multiple retailers -> split, clear menu, refresh page
          // - If only one retailer -> log and do NOT split
          if (retailer && productNumber) {
            try {
              const testId = `${retailer}_${productNumber}`;

              // Count retailer rows in the Retailers tab (each row has a "Product Number" textbox)
              const retailerRows = p.getByRole('textbox', { name: 'Product Number' });
              const rowCount = await retailerRows.count();

              if (rowCount > 1) {
                console.log(`✓ ${rowCount} retailer rows found for ${testId} - performing split...`);

                // Open retailer menu for the specific row from Excel
                await p.getByTestId(testId).locator('#menu-id').click();
                await p.waitForTimeout(300);

                // Click "Split Retailer Product"
                const splitOption = p.getByText('Split Retailer Product');
                await splitOption.waitFor({ state: 'visible', timeout: 2000 });
                await splitOption.click({ force: true, timeout: 2000 });

                // Confirm split in dialog
                const confirmButton = p.getByRole('button', { name: /split retailer product/i });
                await confirmButton.waitFor({ state: 'visible', timeout: 5000 });
                await confirmButton.click({ timeout: 5000 });
                console.log(`✓ Split completed for ${testId}`);

                // Clear the menu after split
                await p.getByRole('combobox', { name: 'PDB ID' }).click({ timeout: 3000 });
                await p.locator('#menu-id').first().click({ timeout: 3000 });
                await p.getByText('Clear').click({ timeout: 3000 });

                // Refresh the page
                await p.reload({ timeout: 10000 });
                console.log('✓ Page refreshed successfully after split');
                await p.waitForTimeout(300);
              } else {
                // Only one retailer row -> no split needed
                console.log(`✓ Only one retailer row found for ${testId} - no split needed`);
              }

              // After split/no-split: open product again & go back to Retailers tab
              try {
                await p.getByRole('img').click({ modifiers: ['ControlOrMeta'] });
                await p.keyboard.press('r');
              } catch (_) { }

              {
                const tabs = ['Retailers'];
                for (const t of tabs) {
                  try {
                    await p.getByRole('tab', { name: t }).click({ timeout: 3000 });
                  } catch (_) { }
                }
              }

              // Re-count retailer rows to confirm split result
              const retailerRowsAfter = await p.getByRole('textbox', { name: 'Product Number' }).count();

              if (retailerRowsAfter > 1) {
                console.log("❌ Split didn't work properly — multiple retailer rows still present. Need to split again.");
                // Stop processing further for this product
                return;
              }

              console.log("✓ Only one retailer row present — safe to proceed to next process.");

              // ========================
              // Next General Navigation (GTIN update using Correct GTIN)
              // ========================
              // ========================
              // Next General Navigation (GTIN update using Correct GTIN)
              // ========================
              try {
                const generalTab = p.getByRole('tab', { name: /general/i });

                // Give it a bit more time, just in case UI is slow
                await generalTab.click({ timeout: 8000 });
                console.log("✓ Navigated to General tab successfully.");

                // Clear GTIN field in General tab
                const gtinTextbox = p.getByRole('textbox', { name: 'GTIN' });
                await gtinTextbox.click();
                await gtinTextbox.dblclick();
                await p.keyboard.press('Delete');

                // Fill Correct GTIN from Excel
                await gtinTextbox.fill(correctGTIN || '');
                console.log(`✓ Filled Correct GTIN in General tab: ${correctGTIN || 'EMPTY'}`);

                // Save General tab changes
                await p.getByRole('button', { name: 'Save' }).click();
                await p.waitForTimeout(300);

                // === your verification block goes here (GTIN + Product Number) ===
                // (keep the version we just wrote earlier that fills both GTIN & Product Number)

              } catch (e) {
                // ✅ Friendly message instead of full stack dump
                const msg = '❌ Something went wrong while updating GTIN in General tab';
                console.log(msg);

                // (Optional but useful) – write to Excel comment for that row
                try {
                  worksheet.getRow(rowNumber).getCell(commentCol).value = msg;
                  await workbook.xlsx.writeFile(EXCEL_FILE);
                } catch (_) {
                  // ignore Excel write failure
                }

                // Stop processing this row and move to next
                return;
              }

              try {
                // Clear old GTIN in search panel
                const searchGtinCombo = p.getByRole('combobox', { name: 'GTIN' });
                await searchGtinCombo.click();
                await p.locator('#menu-id').first().click();
                await p.getByText('Clear').click();
                await p.waitForTimeout(300);

                // Enter Correct GTIN in search
                await searchGtinCombo.click();
                await searchGtinCombo.fill(correctGTIN || "");
                await searchGtinCombo.press('Enter');

                // Check if product is found after Correct GTIN entry
                await p.waitForTimeout(1500); // small wait for results to render

                const noProductsFoundAfterUpdate = await p
                  .getByText('No Products Found')
                  .isVisible({ timeout: 2000 })
                  .catch(() => false);

                if (noProductsFoundAfterUpdate) {
                  console.log(`❌ GTIN update failed for Correct GTIN ${correctGTIN || gtin}`);
                } else {
                  console.log(`✓ GTIN update successful for Correct GTIN ${correctGTIN || gtin}`);
                }

              } catch (e) {
                console.warn('Failed during General tab GTIN update:', e);
              }

            } catch (e) {
              console.warn(`Failed to handle retailer menu for ${retailer}_${productNumber}:`, e);
            }
          }

          // final success update for the row: "completed"
          try {
            worksheet.getRow(rowNumber).getCell(commentCol).value = 'completed';
            await workbook.xlsx.writeFile(EXCEL_FILE);
          } catch (e) {
            console.warn('Failed to write completion comment to Excel:', e.message);
          }

          console.log(`✅ Completed GTIN ${gtin}`);
        } catch (err) {
          const errMsg = `Error: ${err.message}`;
          console.error(`❌ ${errMsg} for GTIN ${gtin}`);
          try {
            worksheet.getRow(rowNumber).getCell(commentCol).value = errMsg;
            await workbook.xlsx.writeFile(EXCEL_FILE);
          } catch (e) {
            console.warn('Failed to write error comment to Excel:', e.message);
          }
        }
      }
    );
  }

  console.log('All rows finished.');
});
