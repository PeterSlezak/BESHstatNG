import { mkdir, readFile, writeFile } from "node:fs/promises";
import { resolve, join } from "node:path";
import { kruskalWallisScenario } from "./kruskal-wallis-browser.mjs";

const [repository, origin, output] = process.argv.slice(2);
if (!repository || !origin || !output)
    throw new Error("Usage: node replay-office-browser.mjs REPOSITORY ORIGIN OUTPUT_DIRECTORY");

const screenshotDirectory = resolve(output);
await mkdir(screenshotDirectory, { recursive: true });
const workbookSource = await readFile(join(repository, "BESHStat.OfficeAddin/tests/helpers/pilotWorkbook.mjs"), "utf8");
const { chromium } = await import(process.env.BESH_PLAYWRIGHT_MODULE || "playwright");
const browser = await chromium.launch({ channel: 'chrome' });
try {
    const results = [];
    for (const locale of ["en", "sk"]) {
        const page = await browser.newPage();
        const start = Date.now();
        const result = await kruskalWallisScenario(page, workbookSource, origin, locale, screenshotDirectory);
        results.push({ ...result, elapsedMilliseconds: Date.now() - start });
        await page.close();
    }
    const [en, sk] = results;
    const identicalNumericAndTextWorksheetPairRows = JSON.stringify(en.pairs) === JSON.stringify(sk.pairs);
    if (!identicalNumericAndTextWorksheetPairRows) throw new Error("Worksheet pair cells changed with the interface language.");
    await writeFile(join(screenshotDirectory, "browser-after-en-sk.json"),
        JSON.stringify({ results, identicalNumericAndTextWorksheetPairRows }, null, 2) + "\n");
    console.log(JSON.stringify(results.map(({locale, browser, checks, maxima, elapsedMilliseconds}) =>
        ({locale, browser, checks: checks.length, maxima, elapsedMilliseconds})), null, 2));
} finally {
    await browser.close();
}
