import { test, expect } from '@playwright/test';
import ExcelJS from 'exceljs';

interface ItemData {
  itemCode: string;
  itemType: string;
  itemGroup: string;
  defaultUOM: string;
  itemName: string;
  materialGroup: string;
  company: string;
  plant: string;
  hsnSac: string;
}

async function getTestData(): Promise<ItemData[]> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile('Item.xlsx');
  const sheet = workbook.getWorksheet(1);

  if (!sheet) {
    throw new Error('Worksheet not found');
  }

   const rows: ItemData[] = [];
   sheet.eachRow((row, rowNumber) => {
    if (rowNumber !== 1) {
      rows.push({
        itemCode: String(row.getCell(1).value || ''),
        itemType: String(row.getCell(2).value || ''),
        itemGroup: String(row.getCell(3).value || ''),
        defaultUOM: String(row.getCell(4).value || ''),
        itemName: String(row.getCell(5).value || ''),
        materialGroup: String(row.getCell(6).value || ''),
        company: String(row.getCell(7).value || ''),
        plant: String(row.getCell(8).value || ''),
        hsnSac: String(row.getCell(9).value || '')
      });
    }
  });
  return rows;
}

test('test', async ({ page }) => {
  await page.goto('https://uatp2p.bluspring.com/login#login');
  await page.getByRole('textbox', { name: 'Email' }).fill('sreelakshmi.k@carvewing.com');
  await page.getByRole('textbox', { name: 'Password' }).click();
  await page.getByRole('textbox', { name: 'Password' }).fill('Bluspring@123');
  await page.getByRole('button', { name: 'Login' }).click();
  await page.getByRole('combobox', { name: 'Search or type a command (' }).click();
  await page.getByRole('combobox', { name: 'Search or type a command (' }).fill('item list');
  await page.getByRole('listitem').filter({ hasText: /^Item List$/ }).click();
  await page.getByRole('button', { name: 'Add Item' }).click();
  await page.getByRole('button', { name: 'Edit Full Form' }).click();

  const testData = await getTestData();
  for (const data of testData) {
    await page.getByRole('textbox').first().click();
    await page.getByRole('textbox').first().fill(data.itemCode);

    await page.getByRole('textbox').nth(1).click();
    await page.getByRole('textbox').nth(1).fill(data.itemName);

    await page.getByRole('combobox').nth(1).click();
    await page.locator('a').filter({ hasText: data.itemGroup }).click();

    await page.getByRole('textbox').nth(3).click();
    await page.getByRole('textbox').nth(3).fill(data.defaultUOM);

    await page.getByRole('button', { name: 'Add Row' }).click();

    await page.getByRole('combobox', { name: 'Company' }).fill(data.company);
    await page.locator('a').filter({ hasText: data.company }).click();

    await page.getByRole('combobox', { name: 'Plant' }).fill(data.plant);
    await page.locator('a').filter({ hasText: data.plant }).click();

    await page.getByRole('button', { name: 'Save' }).click();
  }
});

  // await page.getByRole('textbox').first().click();
  // await page.getByRole('textbox').first().fill('90008902');
  // await page.getByRole('textbox').nth(1).click();
  // await page.getByRole('textbox').nth(1).fill('Testitem2');
  // await page.getByRole('combobox').nth(1).click();
  // await page.getByRole('combobox').nth(1).click();
  // await page.locator('a').filter({ hasText: 'ZSER' }).click();
  // await page.getByRole('textbox').nth(3).click();
  // await page.getByRole('textbox').nth(3).fill('P001');
  
  // await page.getByRole('button', { name: 'Add Row' }).click();
  // await page.locator('.rows > .grid-row > .data-row > div:nth-child(3)').click();
  // await page.getByRole('combobox', { name: 'Company' }).fill('1000');
  // await page.locator('a').filter({ hasText: '-Bluspring Enterprises Ltd' }).click();
  // await page.getByRole('combobox', { name: 'Plant' }).fill('11');
  // await page.locator('a').filter({ hasText: '1100-Bluspring-IFMS - 1EL1100' }).click();
//   await page.getByRole('button', { name: 'Save' }).click();
//   await page.getByRole('listitem').filter({ hasText: 'Item' }).locator('a').click();
// });