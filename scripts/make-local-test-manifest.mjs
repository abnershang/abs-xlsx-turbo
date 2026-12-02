// Excel for Mac's local WEF folder accepts the add-in-only manifest format.
// This test wrapper loads the same assets and actions as the unified app package.
import { createHash, randomUUID } from "node:crypto";
import { realpathSync } from "node:fs";
import { mkdir, readFile, rename, rm, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

export const testId = "3905b8ac-e187-4d33-bba9-4756dc9f3baf";
const checkout = realpathSync(fileURLToPath(new URL("../", import.meta.url)));
const owner = createHash("sha256").update(checkout).digest("hex");
export const ownerMarker = `<!-- ABS XLSX Turbo local test checkout: ${owner} -->`;
const output = new URL("../dist/local-test/", import.meta.url);
export const localManifestPath = fileURLToPath(new URL("manifest.xml", output));

async function writeGeneratedFile(name, content) {
  const path = new URL(name, output);
  const current = await readFile(path, "utf8").catch(error => {
    if (error.code !== "ENOENT") throw error;
  });
  if (current === content) return;

  // Replacing the generated file preserves the existing WEF hard link until relinked.
  const temporary = new URL(`.${name}.${randomUUID()}.tmp`, output);
  try {
    await writeFile(temporary, content, { flag: "wx" });
    await rename(temporary, path);
  } finally {
    await rm(temporary, { force: true });
  }
}

export async function makeLocalTestManifest() {
  const manifest = JSON.parse(await readFile(new URL("../manifest.json", import.meta.url), "utf8"));
  const [extension] = manifest.extensions;
  const [runtime] = extension.runtimes;
  const tabs = extension.ribbons.flatMap(ribbon => ribbon.tabs);
  const origin = new URL(runtime.code.page).origin;
  const actionById = new Map(runtime.actions.map((action) => [action.id, action]));
  const runtimeResource = "Runtime.Url";
  const shortStrings = new Map();
  const longStrings = new Map();
  const images = new Map();

  function xml(value) {
    return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;").replaceAll('"', "&quot;");
  }

  function iconBlock(icons) {
    const elements = icons.map(({ size, url }) => {
      const resourceId = new URL(url).pathname.split("/").at(-1).replace(".png", "");
      images.set(resourceId, url);
      return `<bt:Image size="${size}" resid="${xml(resourceId)}"/>`;
    });
    return `<Icon>${elements.join("")}</Icon>`;
  }

  function ribbonButton(control) {
    const labelId = `${control.id}.Label`;
    const titleId = control.supertip.title === control.label ? labelId : `${control.id}.Title`;
    const tipId = `${control.id}.Tip`;
    const action = actionById.get(control.actionId);
    shortStrings.set(labelId, control.label);
    shortStrings.set(titleId, control.supertip.title);
    longStrings.set(tipId, control.supertip.description);
    const markup = action.type === "openPage"
      ? `<Action xsi:type="ShowTaskpane"><SourceLocation resid="${runtimeResource}"/></Action>`
      : `<Action xsi:type="ExecuteFunction"><FunctionName>${xml(action.id)}</FunctionName></Action>`;
    return `<Control xsi:type="Button" id="${xml(control.id)}">
      <Label resid="${xml(labelId)}"/>
      <Supertip><Title resid="${xml(titleId)}"/><Description resid="${xml(tipId)}"/></Supertip>
      ${iconBlock(control.icons)}
      ${markup}
    </Control>`;
  }

  function ribbonGroup(group) {
    const labelId = `${group.id}.Label`;
    shortStrings.set(labelId, group.label);
    return `<Group id="${xml(group.id)}">
      <Label resid="${xml(labelId)}"/>
      ${iconBlock(group.icons)}
      ${group.controls.map(ribbonButton).join("\n")}
    </Group>`;
  }

  // Microsoft requires built-in and custom tabs in separate extension points.
  const commandSurfaces = tabs.map(tab => {
    const groups = tab.groups.map(ribbonGroup).join("\n");
    let markup;
    if (tab.builtInTabId) {
      markup = `<OfficeTab id="${xml(tab.builtInTabId)}">${groups}</OfficeTab>`;
    } else {
      const label = `${tab.id}.Label`;
      shortStrings.set(label, tab.label);
      markup = `<CustomTab id="${xml(tab.id)}">${groups}<Label resid="${xml(label)}"/></CustomTab>`;
    }
    return `<ExtensionPoint xsi:type="PrimaryCommandSurface">${markup}</ExtensionPoint>`;
  });

  function resources(elementName, entries) {
    return Array.from(entries, ([id, value]) =>
      `<bt:${elementName} id="${xml(id)}" DefaultValue="${xml(value)}"/>`,
    ).join("\n");
  }

  const requirements = extension.requirements.capabilities.map(({ name, minVersion }) =>
    `<Set Name="${xml(name)}" MinVersion="${xml(minVersion)}"/>`,
  ).join("");
  const catalogIcons = tabs.find(tab => tab.id).groups[0].icons;
  const icon32 = catalogIcons.find(({ size }) => size === 32).url;
  const icon80 = catalogIcons.find(({ size }) => size === 80).url;
  const packageName = `${manifest.name.short} (Local Test)`;
  const shortcuts = extension.keyboardShortcuts.flatMap((section) => section.shortcuts);
  const mapping = {
    actions: shortcuts.map(({ actionId }) => {
      const action = actionById.get(actionId);
      return { id: action.id, type: "ExecuteFunction", name: action.displayName };
    }),
    shortcuts: shortcuts.map(({ actionId, key }) => ({ action: actionId, key })),
  };

  const localManifest = `<?xml version="1.0" encoding="UTF-8"?>
${ownerMarker}
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xsi:type="TaskPaneApp">
  <Id>${testId}</Id>
  <Version>${xml(manifest.version)}.0</Version>
  <ProviderName>${xml(manifest.developer.name)}</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="${xml(packageName)}"/>
  <Description DefaultValue="${xml(manifest.description.short)}"/>
  <IconUrl DefaultValue="${xml(icon32)}"/>
  <HighResolutionIconUrl DefaultValue="${xml(icon80)}"/>
  <SupportUrl DefaultValue="${xml(manifest.developer.websiteUrl)}"/>
  <Hosts><Host Name="Workbook"/></Hosts>
  <Requirements><Sets>${requirements}</Sets></Requirements>
  <DefaultSettings><SourceLocation DefaultValue="${xml(runtime.code.page)}"/></DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Workbook">
        <Runtimes><Runtime resid="${runtimeResource}" lifetime="${xml(runtime.lifetime)}"/></Runtimes>
        <DesktopFormFactor>
          <FunctionFile resid="${runtimeResource}"/>
          ${commandSurfaces.join("\n")}
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>${resources("Image", images)}</bt:Images>
      <bt:Urls>${resources("Url", [[runtimeResource, runtime.code.page]])}</bt:Urls>
      <bt:ShortStrings>${resources("String", shortStrings)}</bt:ShortStrings>
      <bt:LongStrings>${resources("String", longStrings)}</bt:LongStrings>
    </Resources>
  </VersionOverrides>
  <ExtendedOverrides Url="${xml(origin)}/shortcuts.json?v=${xml(manifest.version)}"/>
</OfficeApp>
`;

  await mkdir(output, { recursive: true });
  await Promise.all([
    writeGeneratedFile("manifest.xml", localManifest),
    writeGeneratedFile("shortcuts.json", JSON.stringify(mapping, null, 2) + "\n"),
  ]);
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  await makeLocalTestManifest();
  console.log("Wrote dist/local-test/manifest.xml and dist/local-test/shortcuts.json");
}
