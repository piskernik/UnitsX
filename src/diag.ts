/* global console, OfficeRuntime */

/**
 * Diagnoseprotokoll über alle Laufzeit-Instanzen des Add-ins hinweg.
 * OfficeRuntime.storage ist pro Add-in gemeinsam – so wird sichtbar, ob z. B. Ribbon-Befehle
 * in einer anderen Instanz laufen als die Taskpane.
 */

/** Kennung dieser Laufzeit-Instanz. */
export const INSTANCE = Math.random().toString(36).slice(2, 6);

const KEY = "ux-diag";
const MAX_LINES = 40;

let queue: Promise<void> = Promise.resolve();

export function diag(message: string): void {
  const line = `${new Date().toLocaleTimeString()} [${INSTANCE}] ${message}`;
  console.log("UnitsX", line);
  // Schreibvorgänge dieser Instanz nacheinander ausführen
  queue = queue.then(async () => {
    try {
      const raw = await OfficeRuntime.storage.getItem(KEY);
      const lines: string[] = raw ? JSON.parse(raw) : [];
      lines.push(line);
      await OfficeRuntime.storage.setItem(KEY, JSON.stringify(lines.slice(-MAX_LINES)));
    } catch (e) {
      console.warn("UnitsX: Diagnose nicht gespeichert", e);
    }
  });
}

export async function readDiag(): Promise<string[]> {
  try {
    const raw = await OfficeRuntime.storage.getItem(KEY);
    return raw ? JSON.parse(raw) : [];
  } catch {
    return [];
  }
}

export async function clearDiag(): Promise<void> {
  try {
    await OfficeRuntime.storage.removeItem(KEY);
  } catch {
    // ignorieren
  }
}
