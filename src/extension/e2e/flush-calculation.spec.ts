import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { expect, test, type Page } from "@playwright/test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

type Bridge = {
  directory: { getFile(name: string, create: boolean): Promise<{ writeExclusive(): Promise<{ write(bytes: Uint8Array): Promise<void>; close(): Promise<void> }> }> };
  setCell(sheetName: string, a1: string, value: string | number): void;
  getRawCell(sheetName: string, a1: string): unknown;
  flushCalculation(): Promise<void>;
};

const WORKBOOK = "Slide Sheet - Demo.xlsm";
const DATA_XML = "xl/worksheets/sheet3.xml";
const DEMO = readFileSync(fileURLToPath(new URL(`../../../${WORKBOOK}`, import.meta.url)));

/** The Demo workbook as Excel would save it after Data!Q4, the day's circulating hours, was edited. */
function demoWithCircHours(hours: number): Uint8Array {
  const files = unzipSync(DEMO);
  const xml = strFromU8(files[DATA_XML] ?? new Uint8Array());
  const edited = xml.replace(/(<c r="Q4"[^>]*><v>)[^<]*(<\/v>)/, `$1${hours}$2`);
  if (edited === xml) throw new Error("The Demo workbook has no number in Data!Q4.");
  return zipSync({ ...files, [DATA_XML]: strToU8(edited) }, { level: 1 });
}

async function saveWorkbook(page: Page, bytes: Uint8Array) {
  await page.evaluate(async ({ name, base64 }) => {
    const bridge = (window as unknown as { __phx: Bridge }).__phx;
    const writer = await (await bridge.directory.getFile(name, true)).writeExclusive();
    await writer.write(Uint8Array.from(atob(base64), (char) => char.charCodeAt(0)));
    await writer.close();
  }, { name: WORKBOOK, base64: Buffer.from(bytes).toString("base64") });
}

async function importDemo(page: Page) {
  await page.goto("/app.html?adapter=opfs");
  await page.waitForFunction(() => Boolean((window as Window & { __phx?: { directory?: unknown } }).__phx?.directory));
  await page.evaluate(async () => {
    const root = await navigator.storage.getDirectory();
    const names: string[] = [];
    for await (const [name] of root.entries()) names.push(name);
    for (const name of names) await root.removeEntry(name, { recursive: true });
  });
  await saveWorkbook(page, DEMO);
  await page.getByRole("combobox", { name: "Job" }).selectOption({ label: "Open another job folder…" });
  await expect(page.getByRole("button", { name: "Continue" })).toBeVisible({ timeout: 90_000 });
  await page.getByRole("button", { name: "Continue" }).click();
  await expect(page.getByRole("status").first()).toContainText("folder-safe", { timeout: 120_000 });
}

function readCells(page: Page, cells: Array<[string, string]>) {
  return page.evaluate((list) => {
    const bridge = (window as unknown as { __phx: Bridge }).__phx;
    return list.map(([sheet, a1]) => bridge.getRawCell(sheet, a1));
  }, cells);
}

// One import serves all three, since the Demo workbook takes a while to calculate. The checks are
// soft so each one reports on its own. None of them waits for a value: it must already be there.
test("calculated values are on the sheet before the next step reads them", async ({ page }) => {
  test.setTimeout(420_000);
  page.on("pageerror", (error) => process.stdout.write(`PAGEERROR ${error.message}\n`));
  await page.setViewportSize({ width: 1600, height: 900 });
  await importDemo(page);

  await test.step("an edit made while the import is still calculating", async () => {
    const read = await page.evaluate(async () => {
      const bridge = (window as unknown as { __phx: Bridge }).__phx;
      bridge.setCell("Data", "C27", 60);
      await bridge.flushCalculation();
      return { input: bridge.getRawCell("Data", "C26"), total: bridge.getRawCell("Data", "C28") };
    });
    // C26 = C27 + C24 * C25 * 1000, and C28 = C26.
    expect.soft(read).toEqual({ input: 349.5, total: 349.5 });
  });

  await test.step("Excel sync stores tool hours from the new circulating total", async () => {
    await saveWorkbook(page, demoWithCircHours(30));
    await page.getByRole("button", { name: "Sync with Excel" }).first().click();
    await expect(page.getByText(/^Synced /).first()).toBeVisible({ timeout: 180_000 });
    // _TH_Hours row 6 is the current BHA's motor, PHX-525200-PTS. Its hours are stored, not calculated.
    expect.soft(await readCells(page, [["Data", "Q4"], ["Data", "Q24"], ["_TH_Hours", "D6"]])).toEqual([30, 30, 30]);
  });

  await test.step("an OpenCap load keeps the new BHA it brought", async () => {
    await page.evaluate(async () => {
      const root = await navigator.storage.getDirectory();
      const folder = await root.getDirectoryHandle("OpenCap", { create: true });
      const file = await (await folder.getFileHandle("fieldcap-job-99001-bha-equipment.csv", { create: true })).createWritable();
      const header = "Job ID,BHA #,Metres Drilled,BHA Mtrs Slid,BHA Mtrs Rot,BHA Total Hrs,BHA Hrs Slid,BHA Hrs Rot,BHA Hrs Circ,Serial #,Description";
      await file.write([
        header,
        "99001,7,100,20,80,10,3,5,2,PHX-525201-PTS,Mud Motor 525 ML PHX",
        "99001,6,1234.42,94,1140.42,52.66,11.58,28.33,12.75,PHX-525200-PTS,Mud Motor 525 ML PHX",
      ].join("\n"));
      await file.close();
    });
    await page.getByText("Setup", { exact: true }).last().click();
    await page.getByLabel("Setup sheet controls").getByRole("button", { name: /refresh/i }).click();
    await expect(page.getByText(/OpenCap: 1 of 6 files loaded/).first()).toBeVisible({ timeout: 180_000 });
    // The BHA list in H36:H47 is calculated from the loaded file. If it is read too early, BHA 7 looks unknown and H3 goes back to 6.
    expect.soft(await readCells(page, [["Data", "H3"], ["Data", "H36"], ["Data", "H37"]])).toEqual([7, 6, 7]);
  });
});
