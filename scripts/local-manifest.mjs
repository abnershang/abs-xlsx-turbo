import { randomUUID } from "node:crypto";
import { constants } from "node:fs";
import { link, lstat, mkdir, open, rename, rm, unlink } from "node:fs/promises";
import { homedir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { localManifestPath, makeLocalTestManifest, ownerMarker, testId } from "./make-local-test-manifest.mjs";

async function manifestInfo(path) {
  return lstat(path, { bigint: true }).catch(error => {
    if (error.code !== "ENOENT") throw error;
  });
}

function sameFile(first, second) {
  return first?.isFile() && second?.isFile() && first.ino === second.ino && first.dev === second.dev;
}

async function hasOwnerMarker(path, expected) {
  if (!expected.isFile()) return false;

  const header = Buffer.from('<?xml version="1.0" encoding="UTF-8"?>\n' + ownerMarker + "\n");
  const file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW);
  try {
    if (!sameFile(expected, await file.stat({ bigint: true }))) return false;
    const bytes = Buffer.alloc(header.length);
    const { bytesRead } = await file.read(bytes, 0, bytes.length, 0);
    return bytesRead === header.length && bytes.equals(header);
  } finally {
    await file.close();
  }
}

export async function updateLocalManifest(action, folder) {
  if (!["add", "remove"].includes(action)) throw new Error("Expected add or remove.");
  const destination = join(folder, testId + ".abs-local-test.xml");
  const target = await manifestInfo(destination);
  const rejected = () => new Error("A different file already owns " + destination + ". It has been preserved.");

  if (target) {
    // The inode check also migrates unmarked hard links made by an earlier build.
    const original = await manifestInfo(localManifestPath);
    const owned = sameFile(target, original) || await hasOwnerMarker(destination, target);
    if (!owned) throw rejected();
  }

  if (action === "remove" && !target) return undefined;
  if (action === "add") await makeLocalTestManifest();

  if (action === "remove") {
    if (!sameFile(target, await manifestInfo(destination))) throw rejected();
    await unlink(destination);
    return destination;
  }
  if (!target) {
    await mkdir(folder, { recursive: true });
    await link(localManifestPath, destination);
    return destination;
  }

  const generated = await manifestInfo(localManifestPath);
  if (sameFile(target, generated)) {
    if (!sameFile(target, await manifestInfo(destination))) throw rejected();
    return destination;
  }

  const temporary = localManifestPath + "." + randomUUID() + ".link";
  await link(localManifestPath, temporary);
  try {
    if (!sameFile(target, await manifestInfo(destination))) throw rejected();
    await rename(temporary, destination);
  } finally {
    await rm(temporary, { force: true });
  }
  return destination;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  if (process.platform !== "darwin") throw new Error("The local Excel manifest folder is specific to macOS.");
  const action = process.argv[2];
  const folder = join(homedir(), "Library/Containers/com.microsoft.Excel/Data/Documents/wef");
  const destination = await updateLocalManifest(action, folder);
  if (action === "add") {
    console.log("Local Office.js test add-in linked at", destination);
    console.log("Restart Excel, open a workbook, and select Home > Add-ins > ABS XLSX Turbo (Local Test).");
  } else if (destination) {
    console.log("Removed this checkout’s local manifest link.");
  }
}
