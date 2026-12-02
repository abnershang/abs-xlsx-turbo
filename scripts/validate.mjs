import { readFile } from "node:fs/promises";
import Ajv from "ajv-draft-04";
import addFormats from "ajv-formats";

const manifest = JSON.parse(await readFile("manifest.json", "utf8"));
const { version } = JSON.parse(await readFile("package.json", "utf8"));
const officialSchema = "https://developer.microsoft.com/json-schemas/teams/v" +
  manifest.manifestVersion + "/MicrosoftTeams.schema.json";
if (!/^1\.\d+$/.test(manifest.manifestVersion) ||
    ![officialSchema, officialSchema + "#"].includes(manifest.$schema)) {
  throw new Error("Use a stable versioned Microsoft 365 unified manifest schema.");
}
if (manifest.version !== version) {
  throw new Error("The manifest version must match package.json.");
}

const response = await fetch(officialSchema, { signal: AbortSignal.timeout(20_000) });
if (!response.ok) {
  throw new Error("Could not fetch Microsoft 365 manifest schema (HTTP " + response.status + ").");
}
const validator = new Ajv({ allErrors: true, strict: false });
addFormats(validator);
const validate = validator.compile(await response.json());
if (!validate(manifest)) {
  throw new Error(validator.errorsText(validate.errors, { separator: "\n" }));
}
console.log("Microsoft 365 unified manifest " + manifest.manifestVersion + " is valid.");
