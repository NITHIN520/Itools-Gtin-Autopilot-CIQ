import { test, expect } from '@playwright/test';

test.beforeEach(async ({ page }) => {
  await page.goto('https://accounts.google.com/v3/signin/identifier?opparams=%253Fcred_ref%253Dtrue&dsh=S1862383664%3A1762511698332485&client_id=726183744667-gf2jdu1gl9c8otpak97q79ovjk25qbp0.apps.googleusercontent.com&code_challenge=xT6xD8ldCB0r3h1FaTfLWn_v1iq4bh8IdHw1VeCYEGY&code_challenge_method=S256&o2v=2&redirect_uri=https%3A%2F%2Fiap.googleapis.com%2Fv1%2Foauth%2FclientIds%2F726183744667-gf2jdu1gl9c8otpak97q79ovjk25qbp0.apps.googleusercontent.com%3AhandleRedirect&response_type=code&scope=openid+email&service=lso&state=ASIvTlYEvmlBiU1Xb2Pv0rxQXCeIpYykWhvdV3_OVAtLxJ6btgKWzQC_S_BWTGUL-XyLcQS9rYSKjK_zW8WJ1bSQX6By9ybpHxCjzazVVVJIom-KfLuDJx7FiT7DsE3egyMOHa8iYcu8fdBrXs8EW2nE8vf0RW7inxkM86K5IWPQeRp5L6EdEVkZBmduwlFZWq6r3OoMK86oZMy-bPIRofP4_Zx1oJc9sT9f9NoaSgkDU9hhNrWSzXyUc2D5rv1oWoHF_EQ-i-hbOlmDVRspNNBR42biLaijNpU1Q0G_l_jtMuIuGBW3Tdt2mNFK0PnddluXIFm5z_4akEfitl1PJHiKMdCgMTItx_7DyMeWPBSpSImjNHvUbZf5nVIkttzff81_UXtIqh4TMi0F3Ue1e5FcBxAbZMpkGebGI0S9-qz8Ng0crzVuZsqWep0zg-50T6DvSlOqEjcQwq81NP7CIxxaZixV80JwL10A_gfVSgU9xn2FTbPm8uUm0M8D_7vuQN9KIjhCIsrsgrRlBZXhOoz4-zzjMufDZ27bQ6l_EY60quvb2LIqGcN3Y9iHwbjN92hMLCvSup_LCczw0pAQ2jdKCXnGgRrDuU4CXW-vfui_Rp7sRrQigYB3m9TUCAI4rOcg6sTz27UQTtFdDeOyLMRjYbjVYjfUaAcETOhr8UGGSDTBRSu6kdCyY_I-Je0Z4_kGOx-76BsrvdTl7BZnkmS01Iq4ZMitL2lQ3pkqU5gjc2Q3P1dPW4wTZnGmzMCbn95vs8GtheQknrPNxCumxwXrbS0hZtT6deTDmib0O7Co1P5tBMCzLKFEs48HEHKjLHfImCRhQt0c4Hy_wHcX7i5Bt_BoBdY0dxy68tLuTlt03w8Kq1v7Pq3xCZeK_RtKkdVr9h_iHBR1loJl0hH2h5eQSR60V25maJNlDd7YHj0sLj3-dpIA5k5MEB1qRDNe2qmZBs7wPIV_xgPlqkIzcQ3rCgIt4iCWI158IrWhuiVFBvuf8VaeCLV0fjhvgyp-zyVoZ-gcP9HoXkkTLJSppN7-hKTa__iJFo1kQlRkhKFwfwRLFaVB-xwc3TkswpVV1JzZVZb6M-VpOsoVhsxHIqdgdOefLxUmwn5hpNtAjUiQPiB_ftcjyi8BqLYqoNtjL6mkfWq2oaHUkceaUKveH5gLwjb1f8NgWFFr1GA&flowName=GeneralOAuthFlow&continue=https%3A%2F%2Faccounts.google.com%2Fsignin%2Foauth%2Fconsent%3Fauthuser%3Dunknown%26part%3DAJi8hAP96hPs_BQGNjVNprm0HEuokdcFuJzuavzbq72afpRgBx1o6wYkrhlmzmyEmLhHNYYFy_L2o115jaPqj_q0hx7d6TI8w7imRuUSLe-oBCp-3f3r0_8bjsC3UBxn-TdylLX58i5_5e5Mf8m27Ll8xi0ryGw4ei1-N1LdQIVL3MASLtPC5j7_bA7tPRlutUY-9TfllfVUoWSAoNZT5y9grnraSvc5ytpJR-glaNu04WLsf2I6Tse-6lz2pePubmX231-C9kjPQkFlh2B24WXcj74hldijTlzLVzQ2bu4EOOSFc-8HWI_DQ1Mm1RlnMd53s9i1xaebF75suo-oPbPzar_MshhqTebw43vW5fcemtbAW2WZL-bu4S8ag5KDbSEszaNG6bI5KZCeL3TpoQIyWlHgDtZgMbfzm1K61_wM0hXVwTymLxkN7GY6UmWfQJI8_Tf5l7JxCvL8wHOoTSsXqW5Wdo5O3w%26flowName%3DGeneralOAuthFlow%26as%3DS1862383664%253A1762511698332485%26client_id%3D726183744667-gf2jdu1gl9c8otpak97q79ovjk25qbp0.apps.googleusercontent.com%23&app_domain=https%3A%2F%2Fiap.googleapis.com&rart=ANgoxcfa07ObGNSF8IOHDbOsGuoNiGEGKvyrTjP_09t3Pxy_8fcprm-l0Lm9aNdel5mUbW01V7zJ9h4kNIO2sk0s02zacDpDuvcsX1M7RlV8lSVoSetTYB8');
  await page.getByRole('textbox', { name: 'Email or phone' }).click();
  await page.getByRole('textbox', { name: 'Email or phone' }).fill('nithin.g@commerceiq.ai');
  await page.getByRole('textbox', { name: 'Email or phone' }).press('Enter');
  await page.getByRole('textbox', { name: 'Enter your password' }).fill('143523aA@');
  await page.getByRole('textbox', { name: 'Enter your password' }).press('Enter');
  await page.goto('https://itools-prod.ef.uk.com/www/');
  await page.getByRole('list').filter({ hasText: 'Client ViewProductsCandidates' }).locator('#Products').click();
  await page.locator('div').filter({ hasText: /^Client$/ }).first().click();
  await page.locator('.MuiAutocomplete-endAdornment').first().click();
  await page.locator('.MuiInputBase-root').first().click();
  await page.locator('.MuiInputBase-root').first().click();
  await page.getByRole('combobox', { name: 'Client' }).fill('coc');
  await page.getByRole('option', { name: 'Coca-Cola GB' }).click();
  await page.getByRole('combobox', { name: 'Retailers' }).click();
  await page.getByRole('option', { name: 'Aldi-UK' }).click();
});

test('has title', async ({ page }) => {
  await page.goto('https://playwright.dev/');

  // Expect a title "to contain" a substring.
  await expect(page).toHaveTitle(/Playwright/);
});

test('get started link', async ({ page }) => {
  await page.goto('https://playwright.dev/');

  // Click the get started link.
  await page.getByRole('link', { name: 'Get started' }).click();

  // Expects page to have a heading with the name of Installation.
  await expect(page.getByRole('heading', { name: 'Installation' })).toBeVisible();
});
