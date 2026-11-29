import { SuperDoc } from "superdoc";

let editor: SuperDoc | undefined;
let currentUrl: string | undefined;
export async function openEditor(base64: string): Promise<void> {
  editor?.destroy();
  if (currentUrl) URL.revokeObjectURL(currentUrl);
  const bytes = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
  currentUrl = URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  const touch = navigator.maxTouchPoints > 0;
  await new Promise<void>((resolve, reject) => {
    const timeout = setTimeout(() => reject(new Error("The browser editor did not become ready.")), 30_000);
    editor = new SuperDoc({ selector: "#editor", toolbar: "#toolbar", document: currentUrl!, documentMode: "editing", zoom: { mode: "fit-width", fitWidth: { min: 20, max: 100 } }, interaction: { writingAssistance: { spellcheck: true, autocorrect: touch, autocapitalize: touch ? "sentences" : "off" } }, user: { name: "Application reviewer", email: "reviewer@example.test" }, telemetry: { enabled: false }, onReady: () => { clearTimeout(timeout); resolve(); }, onException: () => { clearTimeout(timeout); reject(new Error("The browser editor could not open this DOCX.")); } });
  });
}
export function setReadOnly(value: boolean): void { editor?.setDocumentMode(value ? "viewing" : "editing"); }
export async function capture(): Promise<string> {
  if (!editor) throw new Error("Open a document first.");
  const result: unknown = await editor.export({ exportType: ["docx"], commentsType: "external", triggerDownload: false });
  if (!(result instanceof Blob)) throw new Error("The editor did not export a DOCX.");
  const bytes = new Uint8Array(await result.arrayBuffer());
  let encoded = "";
  for (let i = 0; i < bytes.length; i += 8192) encoded += String.fromCharCode(...bytes.subarray(i, i + 8192));
  return btoa(encoded);
}
