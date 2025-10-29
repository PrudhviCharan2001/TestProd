const { test, chromium } = require("@playwright/test");
import path from "path";
import fs from "fs";
import * as XLSX from "xlsx";

test.describe('Login and Send Envelope', () => {

  test('@priority=1 Login and Download envelopes', async () => {

    const browser = await chromium.launch({
      headless: false,
      timeout: 60000,
      slowMo: 1000,
      channel: 'msedge',
    });

    const context = await browser.newContext({ acceptDownloads: true });
    const page = await context.newPage();

    // 📨 Step 1: Login to Outlook
    await page.goto("https://outlook.office.com/mail/");
    // await page.pause(); // optional: keep for debugging

    await page.locator(`#i0116`).fill("prudhvi.vu@rpostlabs.com");
    await page.locator(`#idSIButton9`).click();
    await page.waitForTimeout(2000);
    await page.locator(`#i0118`).fill("Charan@2001");
    await page.locator(`#idSIButton9`).click();
    await page.locator(`#idSIButton9`).click();
    await page.locator(`//*[text()='rsignmail']`).click();
    // Open the specific mail
    await page.locator(`(//*[text()='Error Notification - Signed Document Error Report'])[1]`).click();
    await page.waitForTimeout(6000);

    // 🧾 Step 2: Extract envelope IDs
    const tableLocator = page.locator(`//*[text()='This is the signed document error report.']/../../../div/table`);
    const rowCount = await tableLocator.locator('tbody tr').count();
    console.log(`Total number of rows found: ${rowCount}`);

    const envelopeIds = [];
    for (let i = 2; i <= rowCount; i++) {
      let envelopeid = await page.locator(`//*[text()='This is the signed document error report.']/../../../div/table/tbody/tr[${i}]/td[1]`).textContent();
      envelopeid = envelopeid.trim();
      envelopeIds.push(envelopeid);//*[text()='This is the signed document error report.']/../../../div/table/tbody/tr[2]/td

      console.log(`📦 Found envelope ID: ${envelopeid}`);
    }
    // envelopeIds.push("ac896115-2304-403b-a8a4-90502f0a25d6");

    // 🧑‍💻 Step 3: Login to RSign
    await page.goto(`https://download.rsign.org/`, { timeout: 60000 });
    await page.click("//*[@id='btnSingleSignin']", { timeout: 60000 });

    const [Microsoftloginpage] = await Promise.all([
      page.waitForEvent("popup", { timeout: 60000 }),
      page.click("//*[@id='btnAzureLogin']", { timeout: 60000 }),
    ]);
    await Microsoftloginpage.locator("#otherTileText").click();
    await Microsoftloginpage.locator("//*[@type='email']").fill("prudhvi.vu@rpostlabs.com");
    await Microsoftloginpage.click("//*[@type='submit']", { timeout: 60000 });
    await Microsoftloginpage.waitForSelector("//*[@id='idA_PWD_ForgotPassword']");
    await Microsoftloginpage.locator("//*[@type='password']").evaluate((el, val) => el.value = val, "Charan@2001");
    await Microsoftloginpage.click("//*[@type='submit']", { timeout: 60000 });
    await Microsoftloginpage.click("//*[@type='submit']", { timeout: 60000 });

    await page.waitForSelector("//*[@href='/Home/Index']", { timeout: 60000 });
    console.log("✅ Logged in to RSign successfully.");

    // 📁 Step 4: Prepare download and failure tracking
    const downloadPath = path.resolve('./downloads/myReports');
    if (!fs.existsSync(downloadPath)) fs.mkdirSync(downloadPath, { recursive: true });

    const failedDownloads = [];
    const excelFile = path.resolve('./downloads/Signed Document Error Report.xlsx');

    // 📥 Step 5: Loop through envelope IDs & download
    for (const envelopeid of envelopeIds) {
      console.log(`\n⬇️ Attempting to download envelope: ${envelopeid}`);
      try {
        
        const downloadUrl = `https://download.rsign.org/DocumentPackage/DownloadPDF/${envelopeid}?IsEnvelopeArichived=0&getDatatype=0`;

        const [download] = await Promise.all([
  page.waitForEvent('download',{ timeout: 10000 }),
  page.evaluate((url) => window.location.href = url, downloadUrl) // Trigger download
]);
const filename = `${envelopeid}.pdf`;
await download.saveAs(`${downloadPath}/${filename}`);
console.log(`✅ File saved to: ${downloadPath}/${filename}`);
failedDownloads.push([envelopeid, "Passed"]);
   
      } catch (error) {
        console.error(`❌ Failed to download envelope ${envelopeid}: ${error.message}`);
        failedDownloads.push([envelopeid, "Failed"]);
      }
    }
    // 📊 Step 6: Write failed downloads to Excel
    if (failedDownloads.length > 0) {
      console.log(`⚠️ Writing ${failedDownloads.length} failed downloads to Excel...`);

      const data = [['Envelope ID', 'Status'], ...failedDownloads];
      const workbook = XLSX.utils.book_new();
      const worksheet = XLSX.utils.aoa_to_sheet(data);
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Signed Document Error Report');

      XLSX.writeFile(workbook, excelFile);
      console.log(`💾 Failed downloads saved at: ${excelFile}`);
    } else {
      console.log('🎉 All downloads completed successfully. No failures.');
    }
    await browser.close();
  });
});
