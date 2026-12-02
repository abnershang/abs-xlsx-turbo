import { constants } from "node:fs";
import { chmod, link, lstat, mkdir, mkdtemp, open, readFile, rename, rm, unlink, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import AdmZip from "adm-zip";
import { localManifestPath, makeLocalTestManifest, ownerMarker, testId } from "./make-local-test-manifest.mjs";

export const startupWorkbookName = "ABS XLSX Turbo Startup.xlsx";

const manifestUrl = new URL("../manifest.json", import.meta.url);
const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8"?>';
const packageNamespace = "http://schemas.openxmlformats.org/package/2006/";
const relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const extensionRelationships = "http://schemas.microsoft.com/office/2011/relationships";
const spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const webExtensions = "http://schemas.microsoft.com/office/webextensions";
const referencePath = "xl/webextensions/webextension.xml";
const versionPattern = /^\d{1,5}\.\d{1,5}\.\d{1,5}$/;
const maxLocalFileBytes = 1_048_576n;
const zipStored = 0;

function rels(...entries) {
  return `<Relationships xmlns="${packageNamespace}relationships">
${entries.map(([id, type, target]) => `  <Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join("\n")}
</Relationships>`;
}

// Use the same package structure and developer catalog as OfficeDev's
// ExcelWorkbookWithTaskPane.xlsx. The hidden view and background runtime
// entry follow the settings Excel saves for a workbook with startup load enabled.
export function generateStartupWorkbook(version) {
  if (!versionPattern.test(version)) throw new Error("Expected a three-part add-in version.");
  const parts = {
    "[Content_Types].xml": `<Types xmlns="${packageNamespace}content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>
  <Override PartName="/xl/webextensions/webextension.xml" ContentType="application/vnd.ms-office.webextension+xml"/>
</Types>`,
    "_rels/.rels": rels(
      ["rId1", relationships + "/officeDocument", "/xl/workbook.xml"],
      ["rId2", extensionRelationships + "/webextensiontaskpanes", "/xl/webextensions/taskpanes.xml"],
    ),
    "xl/workbook.xml": `<x:workbook xmlns:x="${spreadsheet}" xmlns:r="${relationships}">
  <x:bookViews><x:workbookView visibility="hidden"/></x:bookViews>
  <x:sheets><x:sheet name="Sheet1" sheetId="1" r:id="rId1"/></x:sheets>
</x:workbook>`,
    "xl/_rels/workbook.xml.rels": rels(
      ["rId1", relationships + "/worksheet", "/xl/worksheets/sheet.xml"],
    ),
    "xl/worksheets/sheet.xml": `<x:worksheet xmlns:x="${spreadsheet}"><x:sheetData/></x:worksheet>`,
    "xl/webextensions/taskpanes.xml": `<wetp:taskpanes xmlns:wetp="${webExtensions}/taskpanes/2010/11" xmlns:r="${relationships}">
  <wetp:taskpane dockstate="right" visibility="0" width="350" row="0">
    <wetp:webextensionref r:id="rId1"/>
  </wetp:taskpane>
</wetp:taskpanes>`,
    "xl/webextensions/_rels/taskpanes.xml.rels": rels(
      ["rId1", extensionRelationships + "/webextension", "/xl/webextensions/webextension.xml"],
    ),
    [referencePath]: `${ownerMarker}
<we:webextension xmlns:we="${webExtensions}/webextension/2010/11" xmlns:r="${relationships}" id="{${testId}}">
  <we:reference id="${testId}" version="${version}.0" store="developer" storeType="Registry"/>
  <we:alternateReferences/>
  <we:properties/>
  <we:bindings/>
  <we:snapshot/>
  <we:extLst>
    <a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uri="{0858819E-0033-43BF-8937-05EC82904868}">
      <we:backgroundApp state="1" runtimeId="Runtime.Url"/>
    </a:ext>
  </we:extLst>
</we:webextension>`,
  };

  const zip = new AdmZip();
  for (const [name, data] of Object.entries(parts)) {
    const entry = zip.addFile(name, Buffer.from(xmlDeclaration + "\n" + data + "\n"));
    entry.header.time = new Date(2000, 0, 1);
    // Stored entries make the bytes independent of the Node/zlib version.
    entry.header.method = zipStored;
  }
  return zip.toBuffer();
}

async function fileInfo(path) {
  return lstat(path, { bigint: true }).catch(error => {
    if (error.code !== "ENOENT") throw error;
  });
}

function sameFile(first, second) {
  return first?.isFile() && second?.isFile() && first.dev === second.dev && first.ino === second.ino &&
    first.size === second.size && first.mtimeNs === second.mtimeNs && first.ctimeNs === second.ctimeNs;
}

async function readRegular(path, info) {
  if (!info?.isFile() || info.size > maxLocalFileBytes) return undefined;
  const file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW);
  try {
    if (!sameFile(info, await file.stat({ bigint: true }))) return undefined;
    const bytes = await file.readFile();
    if (sameFile(info, await file.stat({ bigint: true }))) return bytes;
  } finally {
    await file.close();
  }
}

function isOriginalWorkbook(bytes) {
  if (!bytes) return false;
  try {
    const part = new AdmZip(bytes).getEntry(referencePath);
    if (part?.header.method !== zipStored || part.header.size > 2048) return false;
    const reference = part.getData().toString("utf8");
    if (!reference.includes(ownerMarker)) return false;
    const version = reference.match(/<we:reference [^>]*version="([0-9.]{5,17})\.0"/)?.[1];
    return versionPattern.test(version) && bytes.equals(generateStartupWorkbook(version));
  } catch {
    return false;
  }
}

async function requireInstalledManifest(folder) {
  const path = join(folder, testId + ".abs-local-test.xml");
  const info = await fileInfo(path);
  if (!info?.isFile()) {
    throw new Error("Install the local add-in with npm run sideload:local before adding its startup workbook.");
  }
  await makeLocalTestManifest();
  const [installed, generated] = await Promise.all([readRegular(path, info), readFile(localManifestPath)]);
  if (!installed?.equals(generated) || !sameFile(info, await fileInfo(path))) {
    throw new Error("The installed local manifest does not match this checkout. Refresh it with npm run sideload:local.");
  }
}

export async function updateLocalStartup(action, { startupFolder, wefFolder }) {
  if (action !== "add" && action !== "remove") throw new Error("Expected add or remove.");
  const destination = join(startupFolder, startupWorkbookName);
  const target = await fileInfo(destination);
  const previous = target && await readRegular(destination, target);
  const rejected = () => new Error("The startup workbook is foreign or has changed. It has been preserved at " + destination);
  if (target && !isOriginalWorkbook(previous)) throw rejected();

  if (action === "remove") {
    if (!target) return undefined;
    if (!sameFile(target, await fileInfo(destination))) throw rejected();
    await unlink(destination);
    return destination;
  }

  await requireInstalledManifest(wefFolder);
  const { version } = JSON.parse(await readFile(manifestUrl, "utf8"));
  const next = generateStartupWorkbook(version);
  if (target && previous.equals(next)) {
    if (!sameFile(target, await fileInfo(destination))) throw rejected();
    return destination;
  }

  await mkdir(startupFolder, { recursive: true });
  // Keep staging files outside Excel's scanned folder and on the same volume.
  const staging = await mkdtemp(join(dirname(startupFolder), ".abs-startup-"));
  try {
    const source = join(staging, startupWorkbookName);
    await writeFile(source, next, { flag: "wx", mode: 0o600 });
    await chmod(source, 0o444);
    if (target) {
      if (!sameFile(target, await fileInfo(destination))) throw rejected();
      await rename(source, destination);
    } else {
      await link(source, destination);
    }
  } finally {
    await rm(staging, { recursive: true, force: true });
  }
  return destination;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  if (process.platform !== "darwin") throw new Error("This startup workbook setup is for Excel on macOS.");
  const excelData = join(homedir(), "Library", "Containers", "com.microsoft.Excel", "Data");
  const userContent = join(homedir(), "Library", "Group Containers", "UBF8T346G9.Office", "User Content.localized");
  try {
    const action = process.argv[2];
    const destination = await updateLocalStartup(action, {
      startupFolder: join(userContent, "Startup.localized", "Excel"),
      wefFolder: join(excelData, "Documents", "wef"),
    });
    if (destination) console.log(action === "add" ? "Installed" : "Removed", destination);
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
