import { getExcelContext } from "./excel";
import { getWordContext } from "./word";
import { waitForOfficeReady } from "./officeRuntime";
import type { HostDiagnosticsSnapshot } from "../types/office";

export async function getHostDiagnosticsSnapshot(): Promise<HostDiagnosticsSnapshot> {
  const host = await waitForOfficeReady();

  const excel = host.host === "excel" ? await getExcelContext() : null;
  const word = host.host === "word" ? await getWordContext() : null;

  return {
    host,
    excel,
    word,
    refreshedAt: new Date().toISOString(),
  };
}
