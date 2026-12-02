import manifest from "../manifest.json";
import { executeFormatting, type FormatCommand } from "./formatting";

// Capture each target on dispatch, then serialize formatting reads and writes.
let pending = Promise.resolve();
const ribbonActions: Record<FormatCommand, string> = {
  font: "ribbonFont", fill: "ribbonFill", border: "ribbonBorder",
  number: "ribbonNumber", align: "ribbonAlign", decimalUp: "ribbonDecimalUp",
  decimalDown: "ribbonDecimalDown", zoomIn: "ribbonZoomIn", zoomOut: "ribbonZoomOut",
};
const extension = manifest.extensions[0];
const shortcuts = extension.keyboardShortcuts[0].shortcuts;
const buttons = extension.ribbons[0].tabs.flatMap(tab => tab.groups.flatMap(group => group.controls));
const shortcutList = document.querySelector<HTMLDListElement>("#shortcuts")!;
const commandError = document.querySelector<HTMLParagraphElement>("#command-error")!;
const version = document.querySelector<HTMLParagraphElement>("#version")!;
version.textContent = `Version ${manifest.version}`;

function isCommand(id: string): id is FormatCommand {
  return Object.hasOwn(ribbonActions, id);
}

function enqueue(command: FormatCommand): Promise<void> {
  const previous = pending;
  const execution = executeFormatting(command, previous);
  pending = (async () => {
    try {
      await execution;
      commandError.hidden = true;
    } catch (error) {
      await previous;
      const detail = error instanceof Error ? error.message : "Excel could not complete this command.";
      const label = buttons.find(button => button.actionId === ribbonActions[command])?.label ?? command;
      commandError.textContent = `${label}: ${detail}`;
      commandError.hidden = false;
      try {
        await Office.addin.showAsTaskpane();
      } catch (paneError) {
        console.error("Unable to display the ABS command error", error, paneError);
      }
    }
  })();
  return pending;
}

function renderShortcuts(active: Record<string, string | null> = {}, mac = false): void {
  const fragment = document.createDocumentFragment();
  for (const { actionId, key } of shortcuts) {
    if (!isCommand(actionId)) continue;
    const row = document.createElement("div");
    row.className = "shortcut";
    const name = document.createElement("dt");
    name.textContent = buttons.find(button => button.actionId === ribbonActions[actionId])?.label ?? actionId;
    const binding = Object.hasOwn(active, actionId) ? active[actionId] : (mac ? key.mac : key.default);
    const value = document.createElement("dd");
    if (binding) {
      for (const part of binding.split("+")) {
        const chip = document.createElement("kbd");
        chip.textContent = mac && part === "Alt" ? "Option" : part;
        value.append(chip);
      }
      value.setAttribute("aria-label", binding.replaceAll("+", " plus "));
    } else {
      value.textContent = "Unassigned";
    }
    row.append(name, value);
    fragment.append(row);
  }
  shortcutList.replaceChildren(fragment);
}

async function refreshShortcuts(mac: boolean): Promise<void> {
  if (!Office.context.requirements.isSetSupported("KeyboardShortcuts", "1.1")) return;
  try {
    renderShortcuts(await Office.actions.getShortcuts(), mac);
  } catch (error) {
    // The manifest defaults remain visible when the host cannot resolve user overrides.
    console.warn("Excel could not read the active shortcuts", error);
  }
}

renderShortcuts();
const detail = document.getElementById(location.hash.slice(1));
if (detail instanceof HTMLDetailsElement) detail.open = true;

if (typeof Office !== "undefined") {
  // A Home ribbon command also activates the shared runtime for this workbook.
  Office.actions.associate("openAbsHome", async (event: Office.AddinCommands.Event) => {
    try {
      await Office.addin.showAsTaskpane();
    } finally {
      event.completed();
    }
  });
  for (const { actionId } of shortcuts) {
    if (!isCommand(actionId)) continue;
    Office.actions.associate(actionId, () => enqueue(actionId));
    Office.actions.associate(ribbonActions[actionId], async (event: Office.AddinCommands.Event) => {
      try {
        await enqueue(actionId);
      } finally {
        event.completed();
      }
    });
  }
  void Office.onReady(async ({ host, platform }) => {
    if (host !== Office.HostType.Excel) return;
    const mac = platform === Office.PlatformType.Mac;
    renderShortcuts({}, mac);
    await refreshShortcuts(mac);
    await Office.addin.onVisibilityModeChanged(({ visibilityMode }) => {
      if (visibilityMode === Office.VisibilityMode.taskpane) void refreshShortcuts(mac);
    });
  }).catch(error => console.warn("Excel could not initialize shortcut discovery", error));
}
