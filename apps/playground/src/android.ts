import type { DesktopBridge } from "./desktop";

interface AndroidChannel {
  postMessage(message: string): void;
  onmessage: ((event: MessageEvent<string>) => void) | null;
}

const chunkSize = 128 * 1024;
export const MAX_ANDROID_FILE_BYTES = 64 * 1024 * 1024;

export function createAndroidBridge(): DesktopBridge | null {
  const channel = (globalThis as { OfflixAndroid?: AndroidChannel }).OfflixAndroid;
  if (!channel) return null;

  let sequence = 0;
  let saving = false;
  const pending = new Map<number, { resolve: (result: unknown) => void; reject: (error: Error) => void }>();

  channel.onmessage = (event) => {
    const { id, error, result } = JSON.parse(event.data);
    const request = pending.get(id);
    if (!request) return;
    pending.delete(id);
    if (error) request.reject(new Error(error));
    else request.resolve(result);
  };

  function send(op: string, data: Record<string, unknown> = {}): Promise<unknown> {
    return new Promise((resolve, reject) => {
      const id = ++sequence;
      pending.set(id, { resolve, reject });
      try {
        channel!.postMessage(JSON.stringify({ id, op, ...data }));
      } catch (error) {
        pending.delete(id);
        reject(error);
      }
    });
  }

  const saveFile: DesktopBridge["saveFile"] = async ({ bytes, ...request }) => {
    if (saving) throw new Error("Finish the current save first.");
    if (bytes.length > MAX_ANDROID_FILE_BYTES) throw new Error("Android saves files up to 64 MB.");
    saving = true;
    let started = false;
    try {
      await send("begin", request);
      started = true;
      for (let offset = 0; offset < bytes.length; offset += chunkSize) {
        const chunk = bytes.subarray(offset, offset + chunkSize);
        let text = "";
        for (const byte of chunk) text += String.fromCharCode(byte);
        await send("chunk", { data: btoa(text) });
      }
      return await send("finish") as Awaited<ReturnType<DesktopBridge["saveFile"]>>;
    } catch (error) {
      if (started) await send("abort").catch(() => {});
      throw error;
    } finally {
      saving = false;
    }
  };

  document.addEventListener("click", (event) => {
    const target = event.target instanceof Element ? event.target.closest<HTMLAnchorElement>("a[href]") : null;
    if (!target) return;
    if (target.download && target.href.startsWith(`blob:${location.origin}/`)) {
      event.preventDefault();
      void fetch(target.href)
        .then((response) => response.arrayBuffer())
        .then((bytes) => saveFile({ bytes: new Uint8Array(bytes), name: target.download, saveAs: true }))
        .catch((error: Error) => window.alert(error.message));
    } else if (event.isTrusted && target.target === "_blank" && target.protocol === "https:") {
      event.preventDefault();
      channel.postMessage(JSON.stringify({ op: "external", url: target.href }));
    }
  }, true);

  return {
    platform: "android",
    takeOpenFiles: async () => ({ files: [], refused: [], commands: [] }),
    onFilesWaiting: () => () => {},
    onCommand: () => () => {},
    showOpenDialog: async () => {},
    openDropped: async () => 0,
    setEdited: (value) => channel.postMessage(JSON.stringify({ op: "edited", value })),
    saveFile,
  };
}
