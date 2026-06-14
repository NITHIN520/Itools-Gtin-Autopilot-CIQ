# test_GTIN_adding.py
import os
import re
import time
import pytest
import openpyxl

from config import EXCEL_FILE, PRODUCTS_URL

if not os.path.exists(EXCEL_FILE):
    raise FileNotFoundError(f"{EXCEL_FILE} not found. Place data-test.xlsx in the same folder.")


def get_cell_text(cell):
    if cell is None or cell.value is None:
        return ''
    v = cell.value
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def read_rows_from_excel(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    if ws is None:
        return {'workbook': None, 'worksheet': None, 'rows': [], 'comment_col': -1}

    headers = []
    for cell in ws[1]:
        t = str(cell.value).strip() if cell.value is not None else ''
        headers.append(t)

    key_map = {}
    for idx, h in enumerate(headers):
        if h:
            key_map[h.lower().strip()] = idx + 1

    def find_header_index(pred):
        for idx, h in enumerate(headers):
            if h and pred(h.lower().strip()):
                return idx + 1
        return -1

    client_idx = key_map.get('client') or find_header_index(lambda h: 'client' in h)
    retailer_idx = key_map.get('retailer') or find_header_index(lambda h: 'retailer' in h)
    present_gtin_idx = key_map.get('present gtin') or find_header_index(lambda h: 'present gtin' in h)
    correct_gtin_idx = key_map.get('correct gtin') or find_header_index(lambda h: 'correct gtin' in h)

    if (not present_gtin_idx or present_gtin_idx == -1) and (not correct_gtin_idx or correct_gtin_idx == -1):
        raise ValueError(
            f"GTIN columns not found. Expected 'Present GTIN' and/or 'Correct GTIN'. Available headers: {', '.join(headers)}"
        )

    product_number_idx = (
        key_map.get('pd num') or
        key_map.get('product number') or
        key_map.get('product no') or
        key_map.get('product_id') or
        key_map.get('product id') or
        find_header_index(lambda h: (
            h == 'pd num' or 'product number' in h or 'product no' in h or
            'product#' in h or 'product_id' in h or 'product id' in h
        ))
    )

    comment_col = key_map.get('comment') or find_header_index(lambda h: h == 'comment' or h == 'comments')
    if not comment_col or comment_col == -1:
        comment_col = len(headers) + 1
        ws.cell(row=1, column=comment_col).value = 'Comment'
        headers.append('Comment')

    def get_val(row_num, col_idx):
        if not col_idx or col_idx == -1:
            return ''
        return get_cell_text(ws.cell(row=row_num, column=col_idx))

    rows = []
    for row_num in range(2, ws.max_row + 1):
        client = get_val(row_num, client_idx)
        retailer = get_val(row_num, retailer_idx)
        present_gtin = get_val(row_num, present_gtin_idx) if present_gtin_idx and present_gtin_idx != -1 else ''
        correct_gtin = get_val(row_num, correct_gtin_idx) if correct_gtin_idx and correct_gtin_idx != -1 else ''
        gtin = correct_gtin or ''
        product_number = get_val(row_num, product_number_idx)

        if gtin:
            rows.append({
                'client': client,
                'retailer': retailer,
                'present_gtin': present_gtin,
                'correct_gtin': correct_gtin,
                'gtin': gtin,
                'product_number': product_number,
                'row_number': row_num,
            })

    return {'workbook': wb, 'worksheet': ws, 'rows': rows, 'comment_col': comment_col}


def wait_for_enabled(locator, timeout_ms=15000, poll_ms=200):
    deadline = time.time() + timeout_ms / 1000
    while time.time() < deadline:
        try:
            disabled = locator.evaluate(
                'el => !!(el.disabled || el.getAttribute("aria-disabled") === "true")'
            )
            if not disabled:
                return True
        except Exception:
            pass
        time.sleep(poll_ms / 1000)
    return False


def wait_for_product_card(page, identifier, wait_ms=7000, poll_ms=300):
    deadline = time.time() + wait_ms / 1000
    no_products = page.locator('text=No Products Found')
    text = str(identifier).strip() if identifier else None

    if text:
        card_selectors = [
            f'article:has-text("{text}")',
            f'.product-card:has-text("{text}")',
            f'[data-testid*="product"]:has-text("{text}")',
            f'.MuiCard-root:has-text("{text}")',
            f':has(img):has-text("{text}")',
        ]
    else:
        card_selectors = [
            '[data-testid*="product"]',
            '.product-card',
            '.MuiCard-root',
            'article:has(img)',
        ]

    while time.time() < deadline:
        try:
            if no_products.is_visible():
                return {'found': False, 'reason': 'no-products-text'}
            for sel in card_selectors:
                loc = page.locator(sel)
                try:
                    count = loc.count()
                    if count > 0:
                        for i in range(count):
                            try:
                                if loc.nth(i).is_visible():
                                    return {'found': True, 'reason': 'product-card', 'selector': sel}
                            except Exception:
                                pass
                except Exception:
                    pass
        except Exception:
            pass
        time.sleep(poll_ms / 1000)

    try:
        if no_products.is_visible():
            return {'found': False, 'reason': 'no-products-text'}
    except Exception:
        pass
    return {'found': False, 'reason': 'timeout-no-evidence'}


_wb = None
_ws = None
_rows = []
_comment_col = -1


@pytest.fixture(scope='module', autouse=True)
def setup_excel():
    global _wb, _ws, _rows, _comment_col
    result = read_rows_from_excel(EXCEL_FILE)
    _wb = result['workbook']
    _ws = result['worksheet']
    _rows = result['rows']
    _comment_col = result['comment_col']
    print(f"Found {len(_rows)} rows with Correct GTIN in {EXCEL_FILE}. Using comment column: {_comment_col}")
    if _wb:
        _wb.save(EXCEL_FILE)
    else:
        print(f"WARNING: Workbook is null - sheet may not exist in {EXCEL_FILE}")



def test_process_rows_from_excel(page):
    if not _rows:
        pytest.skip('No GTIN rows found in Excel.')

    prev_client = None
    prev_retailer = None
    initialized = False

    for i, row in enumerate(_rows):
        client = row['client']
        retailer = row['retailer']
        gtin = row['gtin']
        present_gtin = row['present_gtin']
        correct_gtin = row['correct_gtin']
        product_number = row['product_number']
        row_number = row['row_number']

        print(
            f"Step: Client:{client or '<none>'} Retailer:{retailer or '<none>'} "
            f"CorrectGTIN(for update/verify):{gtin or '<none>'} PresentGTIN:{present_gtin or '<none>'} "
            f"PD_NUM:{product_number or '<none>'}"
        )

        client_changed = False

        try:
            if not initialized:
                page.goto(
                    PRODUCTS_URL,
                    wait_until='domcontentloaded',
                    timeout=60000,
                )
                open_btn = page.get_by_role('button', name='Open').first
                open_btn.wait_for(state='visible', timeout=25000)
                enabled = wait_for_enabled(open_btn, 25000)
                if not enabled:
                    raise Exception('Open button remained disabled after wait')
                open_btn.click(timeout=10000)
                initialized = True

            # Client selection
            if client and client != prev_client:
                client_changed = True
                try:
                    client_combo = page.get_by_role('combobox', name='Client', exact=True)
                    client_combo.wait_for(timeout=7000)
                    client_combo.click()
                    if i > 0:
                        try:
                            page.get_by_role('button', name='Clear').click(timeout=2000)
                            print('✓ Cleared previous client selection')
                        except Exception:
                            print('Clear button not found for Client – continuing without clearing')
                    client_combo.fill(client)
                    rx_client = re.compile(f'^{re.escape(client)}$', re.IGNORECASE)
                    client_option = page.get_by_role('option', name=rx_client).first
                    try:
                        client_option.wait_for(state='visible', timeout=2000)
                        option_appeared = True
                    except Exception:
                        option_appeared = False
                    if option_appeared:
                        client_option.click()
                    else:
                        client_combo.press('Enter')
                    prev_client = client
                    print(f'✓ Selected client: {client}')
                except Exception as e:
                    print(f'Client selection failed for "{client}": {e}')
            elif client:
                print(f'↻ Reusing same client: {client}')

            # Retailer selection
            if retailer and retailer != prev_retailer:
                try:
                    retailers_combo = page.get_by_role('combobox', name='Retailers')
                    retailers_combo.wait_for(timeout=7000)
                    retailers_combo.click()
                    if i > 0 and not client_changed:
                        try:
                            page.get_by_role('button', name='Clear').click(timeout=2000)
                            print('✓ Cleared previous retailer selection')
                        except Exception:
                            print('Clear button not found for Retailers – continuing without clearing')
                    retailers_combo.fill(retailer)
                    rx = re.compile(f'^{re.escape(retailer)}$', re.IGNORECASE)
                    opt = page.get_by_role('option', name=rx).first
                    try:
                        opt.wait_for(state='visible', timeout=2000)
                        option_appeared = True
                    except Exception:
                        option_appeared = False
                    if option_appeared:
                        opt.click()
                    else:
                        retailers_combo.press('Enter')
                    prev_retailer = retailer
                    print(f'✓ Selected retailer: {retailer}')
                except Exception as e:
                    print(f'Retailer selection failed: {e}')
            elif retailer:
                print(f'↻ Reusing same retailer: {retailer}')

            # GTIN entry
            gtin_combo = page.get_by_role('combobox', name='GTIN')
            gtin_combo.wait_for(timeout=7000)
            gtin_combo.click()

            if i > 0 and not client_changed:
                try:
                    page.locator('#menu-id').first.click()
                    page.get_by_text('Clear').click()
                    page.wait_for_timeout(200)
                    print('✓ Cleared previous GTIN')
                except Exception:
                    print('⚠ Could not clear previous GTIN – continuing')

            # Clear Product Number
            if i > 0 and not client_changed:
                try:
                    page.locator('#productNumbersFilter-label').click()
                    try:
                        page.locator('#menu-id').click()
                        page.get_by_role('menuitem', name='Clear').click()
                        print('✓ Cleared previous Product Number')
                    except Exception:
                        print('⚠ Could not clear Product Number – skipping clear and continuing')
                except Exception:
                    print('⚠ Product Number filter not found – continuing without clearing')

            # Product Number entry
            try:
                prod_combo = page.get_by_role('combobox', name='Product Number')
                prod_combo.wait_for(timeout=5000)
                prod_combo.click()
                prod_combo.fill(product_number)
                prod_combo.press('Enter')
                print(f'Filled PD NUM: {product_number}')
            except Exception as e:
                print(f'PD NUM entry failed for "{product_number}": {e}')

            # Detection
            detection = wait_for_product_card(page, product_number or None, 7000, 300)
            if not detection['found']:
                msg = 'product not found'
                print(f"❌ {msg} for Client:{client or 'N/A'} Retailer:{retailer or 'N/A'} PD_NUM:{product_number or 'N/A'}")
                try:
                    _ws.cell(row=row_number, column=_comment_col).value = msg
                    _wb.save(EXCEL_FILE)
                except Exception as e:
                    print(f'Failed to write comment to Excel: {e}')
                continue

            # Product found
            try:
                page.get_by_role('img').click(modifiers=['ControlOrMeta'])
                page.keyboard.press('r')
            except Exception:
                pass

            try:
                pn_textbox = page.get_by_role('textbox', name='Product Number')
                pn_textbox.wait_for(timeout=5000)
                pn_textbox.dblclick()
                pn_textbox.press('ControlOrMeta+c')
            except Exception:
                pass

            try:
                no_products_found2 = page.get_by_text('No Products Found').is_visible()
            except Exception:
                no_products_found2 = False

            if no_products_found2:
                print(f'❌ product not found for PD_NUM {product_number or "N/A"}')
                try:
                    _ws.cell(row=row_number, column=_comment_col).value = 'product not found'
                    _wb.save(EXCEL_FILE)
                except Exception as e:
                    print(f'Failed to write comment to Excel: {e}')
                continue

            # Retailers tab
            for t in ['Retailers']:
                try:
                    page.get_by_role('tab', name=t).click(timeout=3000)
                except Exception:
                    pass

            if retailer and product_number:
                try:
                    test_id = f'{retailer}_{product_number}'
                    retailer_rows_loc = page.get_by_role('textbox', name='Product Number')
                    row_count = retailer_rows_loc.count()

                    if row_count > 1:
                        print(f'✓ {row_count} retailer rows found for {test_id} - performing split...')
                        page.get_by_test_id(test_id).locator('#menu-id').click()
                        page.wait_for_timeout(300)
                        split_option = page.get_by_text('Split Retailer Product')
                        split_option.wait_for(state='visible', timeout=2000)
                        split_option.click(force=True, timeout=2000)
                        confirm_button = page.get_by_role('button', name=re.compile('split retailer product', re.IGNORECASE))
                        confirm_button.wait_for(state='visible', timeout=5000)
                        confirm_button.click(timeout=5000)
                        print(f'✓ Split completed for {test_id}')
                        page.get_by_role('combobox', name='PDB ID').click(timeout=3000)
                        page.locator('#menu-id').first.click(timeout=3000)
                        page.get_by_text('Clear').click(timeout=3000)
                        page.reload(timeout=10000)
                        print('✓ Page refreshed successfully after split')
                        page.wait_for_timeout(300)
                    else:
                        print(f'✓ Only one retailer row found for {test_id} - no split needed')

                    try:
                        page.get_by_role('img').click(modifiers=['ControlOrMeta'])
                        page.keyboard.press('r')
                    except Exception:
                        pass

                    for t in ['Retailers']:
                        try:
                            page.get_by_role('tab', name=t).click(timeout=3000)
                        except Exception:
                            pass

                    retailer_rows_after = page.get_by_role('textbox', name='Product Number').count()
                    if retailer_rows_after > 1:
                        print("❌ Split didn't work properly — multiple retailer rows still present. Need to split again.")
                        continue

                    print("✓ Only one retailer row present — safe to proceed to next process.")

                    # General tab – GTIN update
                    try:
                        page.get_by_role('tab', name='General').click(timeout=3000)
                        print("✓ Navigated to General tab successfully.")

                        gtin_textbox = page.get_by_role('textbox', name='GTIN')
                        gtin_textbox.click()
                        gtin_textbox.dblclick()
                        page.keyboard.press('Delete')
                        gtin_textbox.fill(correct_gtin or '')
                        print(f'✓ Filled Correct GTIN in General tab: {correct_gtin or "EMPTY"}')

                        try:
                            page.get_by_role('button', name='Save').click(timeout=10000)
                            page.wait_for_timeout(300)
                            print('✓ Save button clicked successfully')
                        except Exception:
                            try:
                                page.get_by_role('button', name='Cancel').click()
                            except Exception:
                                pass
                            msg = '❌ Something went wrong while saving GTIN in General tab (Save button timeout or not found)'
                            print(msg)
                            try:
                                _ws.cell(row=row_number, column=_comment_col).value = msg
                                _wb.save(EXCEL_FILE)
                            except Exception:
                                pass
                            continue

                    except Exception:
                        msg = '❌ Something went wrong while adding GTIN in General tab'
                        print(msg)
                        try:
                            _ws.cell(row=row_number, column=_comment_col).value = msg
                            _wb.save(EXCEL_FILE)
                        except Exception:
                            pass
                        continue

                    # Verification
                    try:
                        search_gtin_combo = page.get_by_role('combobox', name='GTIN')
                        search_gtin_combo.click()
                        page.locator('#menu-id').first.click()
                        page.get_by_text('Clear').click()
                        page.wait_for_timeout(300)

                        search_gtin_combo.click()
                        search_gtin_combo.fill(correct_gtin or '')
                        search_gtin_combo.press('Enter')

                        search_prod_combo = page.get_by_role('combobox', name='Product Number')
                        search_prod_combo.click()
                        search_prod_combo.fill(product_number)
                        search_prod_combo.press('Enter')

                        page.wait_for_timeout(1500)

                        try:
                            no_products_after = page.get_by_text('No Products Found').is_visible()
                        except Exception:
                            no_products_after = False

                        if no_products_after:
                            print(f'❌ GTIN adding failed for Correct GTIN {correct_gtin or gtin}')
                        else:
                            print(f'✓ GTIN adding successful for Correct GTIN {correct_gtin or gtin}')

                    except Exception as e:
                        print(f'Failed during General tab GTIN adding verification: {e}')

                except Exception as e:
                    print(f'Failed to handle retailer menu for {retailer}_{product_number}: {e}')

            # Final success
            try:
                _ws.cell(row=row_number, column=_comment_col).value = 'completed'
                _wb.save(EXCEL_FILE)
            except Exception as e:
                print(f'Failed to write completion comment to Excel: {e}')

            print(f'✅ Completed Correct GTIN {gtin} for PD_NUM {product_number or "N/A"}')

        except Exception as err:
            err_msg = f'Error: {err}'
            print(f'❌ {err_msg} for Correct GTIN {gtin} / PD_NUM {product_number or "N/A"}')
            try:
                _ws.cell(row=row_number, column=_comment_col).value = err_msg
                _wb.save(EXCEL_FILE)
            except Exception as e:
                print(f'Failed to write error comment to Excel: {e}')

    print('All rows finished.')
