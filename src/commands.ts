type RibbonEvent = Office.AddinCommands.Event;

const COMMAND_EVENT_KEY = "asset-eval-command-event";

type CommandName =
  | "health"
  | "health-verbose"
  | "scan"
  | "scan-preview"
  | "stamp"
  | "stamp-iso"
  | "word-stamp";

function dispatchCommand(command: CommandName): void {
  const payload = {
    command,
    id: `${Date.now()}-${Math.random().toString(16).slice(2)}`
  };
  localStorage.setItem(COMMAND_EVENT_KEY, JSON.stringify(payload));
  if (typeof window !== "undefined") {
    window.dispatchEvent(new CustomEvent("asset-eval-command", { detail: payload }));
  }
}

async function runHealthCheckFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    dispatchCommand("health");
  } finally {
    event.completed();
  }
}

async function runHealthCheckVerboseFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    dispatchCommand("health-verbose");
  } finally {
    event.completed();
  }
}

async function scanProjectFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    dispatchCommand("scan");
  } finally {
    event.completed();
  }
}

async function scanProjectPreviewFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    dispatchCommand("scan-preview");
  } finally {
    event.completed();
  }
}

async function writeExcelStampFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    dispatchCommand("stamp");
  } finally {
    event.completed();
  }
}

async function writeExcelIsoStampFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    dispatchCommand("stamp-iso");
  } finally {
    event.completed();
  }
}

async function insertWordStampFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    dispatchCommand("word-stamp");
  } finally {
    event.completed();
  }
}

Office.onReady(() => {
  Office.actions.associate("runHealthCheckFromRibbon", runHealthCheckFromRibbon);
  Office.actions.associate("runHealthCheckVerboseFromRibbon", runHealthCheckVerboseFromRibbon);
  Office.actions.associate("scanProjectFromRibbon", scanProjectFromRibbon);
  Office.actions.associate("scanProjectPreviewFromRibbon", scanProjectPreviewFromRibbon);
  Office.actions.associate("writeExcelStampFromRibbon", writeExcelStampFromRibbon);
  Office.actions.associate("writeExcelIsoStampFromRibbon", writeExcelIsoStampFromRibbon);
  Office.actions.associate("insertWordStampFromRibbon", insertWordStampFromRibbon);
});
