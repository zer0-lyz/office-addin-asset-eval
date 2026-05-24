import type { OfficeHostInfo, OfficeHostKind } from "../types/office";

declare global {
  interface Window {
    Office?: typeof Office;
  }
}

const HOST_MAP: Record<string, OfficeHostKind> = {
  Excel: "excel",
  Word: "word",
  Office: "office",
  Outlook: "outlook",
  PowerPoint: "powerpoint",
};

function mapHost(hostName?: string): OfficeHostKind {
  if (!hostName) {
    return "unknown";
  }

  return HOST_MAP[hostName] ?? "unknown";
}

export function hasOfficeRuntime(): boolean {
  return typeof window !== "undefined" && typeof window.Office !== "undefined";
}

export function waitForOfficeReady(): Promise<OfficeHostInfo> {
  if (!hasOfficeRuntime()) {
    return Promise.resolve({
      host: "unknown",
      platform: "web",
      officeReady: false,
      isSupported: false,
    });
  }

  return new Promise((resolve) => {
    window.Office!.onReady((info) => {
      const hostName = info.host ? String(info.host) : undefined;
      const platform = info.platform ? String(info.platform) : "unknown";
      const host = mapHost(hostName);
      resolve({
        host,
        platform,
        officeReady: true,
        isSupported: host === "excel" || host === "word",
      });
    });
  });
}

export function getHostDisplayName(host: OfficeHostKind): string {
  switch (host) {
    case "excel":
      return "Excel";
    case "word":
      return "Word";
    case "office":
      return "Office";
    case "outlook":
      return "Outlook";
    case "powerpoint":
      return "PowerPoint";
    default:
      return "未识别";
  }
}
