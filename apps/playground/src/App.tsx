/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Download, FileText, FolderOpen, Moon, Plus, Save, Sun, X } from "lucide-react";
import { Component, Suspense, lazy, memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type ComponentType, type DragEvent, type KeyboardEvent, type ReactNode } from "react";
import { DESKTOP_DOWNLOAD_URL, EDITOR_LOCALES, browserDownloadHost, type EditorDefinition, type EditorProps, type LocalFile, type SavedFile } from "@mrnote/core";
import { OFFICE_EDITOR_IDS, OFFICE_FORMATS, isOfficeFile } from "@mrnote/core/office/formats";
import { useToast } from "@mrnote/core/web/hooks/use-toast.ts";
import { desktopBridge, refusedMessage } from "./desktop";
import { MAX_ANDROID_FILE_BYTES } from "./android";
import { EDITOR_LOADERS, type EditorId } from "./editors.generated";
import { MAX_RECENT_BYTES, listRecent, readRecent, rememberRecent, removeRecent, setRecentPinned, type RecentEntry } from "./recent";
import { Brand, EDITOR_ORDER, EditorIcon, Workspace } from "./Workspace";

const DESKTOP = desktopBridge();
const ANDROID = DESKTOP?.platform === "android";
const SOURCE_URL = "https://github.com/Mohammed-razin-cr/ms-offlix";
const UPSTREAM_URL = "https://mroffice.ai";
const MAINTAINER = "Mohammed-razin-cr";
const loadEditorRuntime = () => import("./EditorRuntime");
const EditorRuntime = lazy(loadEditorRuntime);
const LOCALE_KEY = "mrnote-editors:locale";
const THEME_KEY = "ms-offlix:theme";
const OTHER_OFFICE_FORMATS = /\.(doc|docm|dotx?|dotm|xls|xlsm|xlsb|xltx?|xltm|ppt|pptm|potx?|potm|ppsx?|ppsm|odt|ods|odp)$/i;
const ACCEPT = [...new Set(Object.values(EDITOR_LOADERS).flatMap((entry) => entry.extensions))].join(",");
const SHORTCUT = /Mac/.test(navigator.userAgent) ? "⌘" : "Ctrl";

interface OpenTab {
  file: LocalFile;
  editor: EditorId;
  dirty: boolean;
  recentId: string;
  handle?: string | null;
  title?: string;
}

type Link = { label: string; href: string };
type Notice = { text: string; action?: Link; secondary?: Link; alternative?: { file: LocalFile; editor: EditorId }; error?: boolean };
type Theme = "light" | "dark";

function readSetting(key: string) {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}

function writeSetting(key: string, value: string) {
  try {
    localStorage.setItem(key, value);
  } catch {
    // The editors can still be used when storage is disabled.
  }
}

function initialLocale() {
  return [readSetting(LOCALE_KEY), navigator.language, navigator.language.split("-")[0]].find(
    (value): value is string => Boolean(value && EDITOR_LOCALES.includes(value)),
  ) ?? "en";
}

const definitions = new Map<EditorId, Promise<EditorDefinition>>();
const components = new Map<EditorId, ComponentType<EditorProps>>();
const RETRY_DELAYS = [400, 1200, 3000];

async function loadWithRetry(id: EditorId): Promise<EditorDefinition> {
  for (const delay of RETRY_DELAYS) {
    try {
      return await EDITOR_LOADERS[id].load();
    } catch {
      await new Promise((resolve) => setTimeout(resolve, delay));
    }
  }
  return EDITOR_LOADERS[id].load();
}

function loadDefinition(id: EditorId) {
  let definition = definitions.get(id);
  if (!definition) {
    definition = loadWithRetry(id);
    definitions.set(id, definition);
    definition.catch(() => {
      definitions.delete(id);
      components.delete(id);
    });
  }
  return definition;
}

function editorComponent(id: EditorId) {
  let component = components.get(id);
  if (!component) {
    component = lazy(async () => ({ default: (await loadDefinition(id)).Component }));
    components.set(id, component);
  }
  return component;
}

const EditorSurface = memo(function EditorSurface({ file, editor, register, save, dirty }: {
  file: LocalFile;
  editor: EditorId;
  register: (id: string, saver: () => Promise<SavedFile> | SavedFile) => () => void;
  save: (id: string) => void;
  dirty: (id: string) => void;
}) {
  const Editor = editorComponent(editor);
  const registerSave = useCallback((saver: () => Promise<SavedFile> | SavedFile) => register(file.id, saver), [file.id, register]);
  const onSaveRequest = useCallback(() => save(file.id), [file.id, save]);
  const onDirty = useCallback(() => dirty(file.id), [file.id, dirty]);
  return <Editor file={file} registerSave={registerSave} onSaveRequest={onSaveRequest} onDirty={onDirty} />;
});

class EditorError extends Component<{ close?: () => void; children: ReactNode }, { failed: boolean }> {
  state = { failed: false };

  static getDerivedStateFromError() {
    return { failed: true };
  }

  render() {
    if (!this.state.failed) return this.props.children;
    return (
      <div className="pg-loading" role="alert">
        {this.props.close ? (
          <>
            <p>This file could not be opened. Check its format and try again.</p>
            <button type="button" className="pg-button" onClick={this.props.close}>Close file</button>
          </>
        ) : <p>The editor workspace could not load. Reload ms-Offlix to try again.</p>}
      </div>
    );
  }
}

function editorsFor(name: string) {
  const lower = name.toLowerCase();
  return EDITOR_ORDER.filter((id) => EDITOR_LOADERS[id].extensions.some((extension) => lower.endsWith(extension)));
}

function lastError(error: unknown) {
  return error instanceof Error ? error.message : String(error);
}

function availableName(name: string, tabs: OpenTab[]) {
  const names = new Set(tabs.map((tab) => (tab.title ?? tab.file.name).toLowerCase()));
  if (!names.has(name.toLowerCase())) return name;
  const dot = name.lastIndexOf(".");
  const stem = dot > 0 ? name.slice(0, dot) : name;
  const extension = dot > 0 ? name.slice(dot) : "";
  let number = 2;
  while (names.has(`${stem} ${number}${extension}`.toLowerCase())) number += 1;
  return `${stem} ${number}${extension}`;
}

function isFileDrag(event: DragEvent) {
  return Array.from(event.dataTransfer.types).includes("Files");
}

let sequence = 0;
const nextId = () => globalThis.crypto?.randomUUID?.() ?? Date.now().toString(36) + "-" + Math.random().toString(36).slice(2) + "-" + (++sequence);

export function App() {
  const [locale, setLocale] = useState(initialLocale);
  const [theme, setTheme] = useState<Theme>(() => {
    const saved = readSetting(THEME_KEY);
    if (saved === "light" || saved === "dark") return saved;
    return "light";
  });
  const [tabs, setTabs] = useState<OpenTab[]>([]);
  const [editorStarted, setEditorStarted] = useState(false);
  const [active, setActive] = useState<string | null>(null);
  const [notice, setNotice] = useState<Notice | null>(null);
  const [recent, setRecent] = useState<RecentEntry[]>([]);
  const [historyUnavailable, setHistoryUnavailable] = useState(false);
  const [loadingEditors, setLoadingEditors] = useState<EditorId[]>([]);
  const [saveReadyTabs, setSaveReadyTabs] = useState<string[]>([]);
  const [savingTabs, setSavingTabs] = useState<string[]>([]);
  const [dragging, setDragging] = useState(false);
  const [focusSearch, setFocusSearch] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  const pdfInput = useRef<HTMLInputElement>(null);
  const help = useRef<HTMLDialogElement>(null);
  const createDialog = useRef<HTMLDialogElement>(null);
  const about = useRef<HTMLElement>(null);
  const search = useRef<HTMLInputElement>(null);
  const dragDepth = useRef(0);
  const revisions = useRef(new Map<string, number>());
  const savers = useRef(new Map<string, () => Promise<SavedFile> | SavedFile>());
  const loading = useRef(new Set<EditorId>());
  const saving = useRef(new Set<string>());
  const mountedTabs = useRef(new Set<string>());
  const nativeTabs = useRef(new Map<string, string>());
  const prepareTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  const activeNow = useRef(active);
  const tabsNow = useRef(tabs);
  activeNow.current = active;
  tabsNow.current = tabs;

  // When several files are opened, initialize only the selected editor.
  // Previously visited editors stay mounted so their unsaved changes survive.
  useLayoutEffect(() => {
    if (!active) return;
    const tab = tabsNow.current.find((entry) => entry.file.id === active);
    if (!tab) return;
    mountedTabs.current.add(active);
    void loadDefinition(tab.editor).catch(() => {});
  }, [active]);

  useEffect(() => () => clearTimeout(prepareTimer.current), []);

  const prepareEditor = useCallback((id: EditorId) => {
    clearTimeout(prepareTimer.current);
    prepareTimer.current = setTimeout(() => {
      void loadEditorRuntime().then((runtime) => runtime.prepareEditorMessages(locale)).catch(() => {});
      void loadDefinition(id).catch(() => {});
    }, 220);
  }, [locale]);

  const refreshRecent = useCallback(async () => {
    try {
      setRecent(await listRecent());
      setHistoryUnavailable(false);
    } catch {
      setHistoryUnavailable(true);
    }
  }, []);

  useEffect(() => {
    const refresh = () => void refreshRecent();
    refresh();
    window.addEventListener("focus", refresh);
    return () => window.removeEventListener("focus", refresh);
  }, [refreshRecent]);

  const remember = useCallback(async (id: string, editor: EditorId, name: string, bytes: Blob) => {
    try {
      await rememberRecent({ id, editor, name, bytes, openedAt: Date.now() });
      await refreshRecent();
    } catch {
      setHistoryUnavailable(true);
    }
  }, [refreshRecent]);

  const dismissRecent = useCallback(async (id: string) => {
    try {
      await removeRecent(id);
      await refreshRecent();
    } catch {
      setNotice({ text: "Could not remove this file from Recent.", error: true });
    }
  }, [refreshRecent]);

  const pinRecent = useCallback(async (id: string, pinned: boolean) => {
    try {
      await setRecentPinned(id, pinned);
      await refreshRecent();
    } catch {
      setNotice({ text: "Could not update this favorite.", error: true });
    }
  }, [refreshRecent]);

  const desktopNoticeAt = useRef(0);
  const host = useMemo(
    () => ({
      ...browserDownloadHost,
      notify({ title, description, action, secondary }: { title?: string; description?: string; action?: Link; secondary?: Link }) {
        if (action) desktopNoticeAt.current = Date.now();
        setNotice({ text: [title, description].filter(Boolean).join(" — "), action, secondary });
      },
    }),
    [],
  );
  const { toasts } = useToast();
  const shownToast = useRef<string | null>(null);
  useEffect(() => {
    const latest = toasts.find((toast) => toast.open !== false);
    if (!latest || shownToast.current === latest.id) return;
    shownToast.current = latest.id;
    const text = [latest.title, latest.description].filter((part) => typeof part === "string" && part.trim()).join(" — ");
    if (!text || (latest.variant === "destructive" && Date.now() - desktopNoticeAt.current < 3000)) return;
    setNotice({ text, error: latest.variant === "destructive" });
  }, [toasts]);

  useEffect(() => {
    writeSetting(LOCALE_KEY, locale);
    document.documentElement.lang = locale;
  }, [locale]);

  useEffect(() => {
    const root = document.documentElement;
    // The shared editor styles use the absence of this attribute for light mode.
    if (theme === "light") delete root.dataset.themeMode;
    else root.dataset.themeMode = theme;
    root.style.colorScheme = theme;
  }, [theme]);

  function toggleTheme() {
    const next = theme === "dark" ? "light" : "dark";
    writeSetting(THEME_KEY, next);
    setTheme(next);
  }

  const openFile = useCallback((file: LocalFile, { chosen, handle, recentId, record }: {
    chosen?: EditorId;
    handle?: string | null;
    recentId?: string;
    record?: boolean;
  } = {}) => {
    if (handle) {
      const existing = nativeTabs.current.get(handle);
      if (existing) {
        setActive(existing);
        setNotice(null);
        return;
      }
    }
    const editors = editorsFor(file.name);
    const editor = chosen ?? editors[0];
    if (!editor) {
      if (OTHER_OFFICE_FORMATS.test(file.name)) {
        setNotice({
          text: file.name + " needs an editor with Microsoft Office format support.",
          action: { label: "Get MR Office", href: DESKTOP_DOWNLOAD_URL },
        });
      } else {
        setNotice({ text: "No editor here opens " + file.name + ".", error: true });
      }
      return;
    }

    const entryId = recentId ?? file.id;
    if (handle) nativeTabs.current.set(handle, file.id);
    clearTimeout(prepareTimer.current);
    void loadEditorRuntime().catch(() => {});
    setEditorStarted(true);
    setTabs((current) => [...current, { file, editor, dirty: false, handle, recentId: entryId }]);
    setActive(file.id);
    if (record && file.bytes.byteLength <= MAX_RECENT_BYTES) {
      void remember(entryId, editor, file.name, new Blob([file.bytes as BlobPart]));
    }
    const other = editors.find((id) => id !== editor);
    setNotice(isOfficeFile(file.name) ? {
      text: "Office compatibility mode. Text and basic formatting are editable. Some advanced content may change when saved.",
    } : other ? {
      text: "Opened " + file.name + " in the " + EDITOR_LOADERS[editor].label + " editor.",
      alternative: { file, editor: other },
    } : null);
  }, [remember]);

  const openFromDisk = useCallback(async (files: File[], chosen?: EditorId) => {
    const unreadable: string[] = [];
    const unsupported: string[] = [];
    const opened: LocalFile[] = [];
    for (const picked of files) {
      if (chosen && !editorsFor(picked.name).includes(chosen)) {
        unsupported.push(picked.name);
        continue;
      }
      if (!chosen && files.length > 1 && !editorsFor(picked.name).length) {
        unsupported.push(picked.name);
        continue;
      }
      if (ANDROID && picked.size > MAX_ANDROID_FILE_BYTES) {
        unreadable.push(picked.name + " (over 64 MB)");
        continue;
      }
      try {
        opened.push({ id: nextId(), name: picked.name, bytes: new Uint8Array(await picked.arrayBuffer()) });
      } catch {
        unreadable.push(picked.name);
      }
    }
    opened.forEach((file) => openFile(file, { chosen, record: true }));
    const messages = [
      unsupported.length ? "Unsupported format: " + unsupported.join(", ") + "." : "",
      unreadable.length ? "Could not read " + unreadable.join(", ") + "." : "",
    ].filter(Boolean);
    if (messages.length) setNotice({ text: messages.join(" "), error: true });
  }, [openFile]);

  const showOpen = useCallback((format?: "pdf") => {
    if (!DESKTOP || ANDROID) {
      (format === "pdf" ? pdfInput : input).current?.click();
      return;
    }
    void DESKTOP.showOpenDialog(format).catch((error) => setNotice({ text: lastError(error), error: true }));
  }, []);

  const openRecent = useCallback(async (id: string) => {
    const tab = tabsNow.current.find((entry) => entry.recentId === id);
    if (tab) {
      setActive(tab.file.id);
      return;
    }
    try {
      const entry = await readRecent(id);
      if (!entry) {
        await refreshRecent();
        setNotice({ text: "This local copy is no longer available.", error: true });
        return;
      }
      openFile({ id: nextId(), name: entry.name, bytes: new Uint8Array(await entry.bytes.arrayBuffer()) }, {
        chosen: entry.editor, recentId: id, record: true,
      });
    } catch {
      setNotice({ text: "Could not read this local copy.", error: true });
    }
  }, [openFile, refreshRecent]);

  const newFile = useCallback(async (id: EditorId, office = false) => {
    if (loading.current.has(id)) return;
    loading.current.add(id);
    clearTimeout(prepareTimer.current);
    setEditorStarted(true);
    setLoadingEditors([...loading.current]);
    try {
      const definition = await loadDefinition(id);
      const created = office ? definition.newOfficeFile?.() : definition.newFile?.();
      if (created) openFile({ id: nextId(), ...created, name: availableName(created.name, tabsNow.current) }, { chosen: id });
    } catch {
      setNotice({ text: "The " + EDITOR_LOADERS[id].label + " editor could not load. Try again.", error: true });
    } finally {
      loading.current.delete(id);
      setLoadingEditors([...loading.current]);
    }
  }, [openFile]);

  const save = useCallback(async (tabId: string | null, saveAs = false) => {
    if (!tabId || saving.current.has(tabId)) return;
    const tab = tabsNow.current.find((entry) => entry.file.id === tabId);
    const saver = savers.current.get(tabId);
    if (!tab || !saver) {
      setNotice({ text: "This editor has nothing to save yet." });
      return;
    }
    const revision = revisions.current.get(tabId);
    saving.current.add(tabId);
    setSavingTabs([...saving.current]);
    try {
      const saved = await saver();
      const data = saved.bytes instanceof Blob ? saved.bytes : new Blob([saved.bytes as BlobPart], { type: saved.type });
      let name = saved.name;
      let handle = tab.handle;
      let recentId = tab.recentId;
      let message: string;
      if (DESKTOP) {
        const bytes = saved.bytes instanceof Blob ? new Uint8Array(await data.arrayBuffer()) : saved.bytes;
        const officeCopy = !!tab.handle && !tab.title && isOfficeFile(tab.file.name);
        const result = await DESKTOP.saveFile({ handle, name: officeCopy ? name.replace(/(\.[^.]+)$/, " - edited$1") : name, bytes, saveAs: saveAs || officeCopy, preferSuggestedName: officeCopy });
        if (!result) return;
        name = result.name;
        handle = result.handle;
        if ((tab.handle && tab.handle !== handle) || (!tab.handle && saveAs && tab.recentId !== tab.file.id)) {
          recentId = nextId();
          if (tab.handle && nativeTabs.current.get(tab.handle) === tabId) nativeTabs.current.delete(tab.handle);
        }
        nativeTabs.current.set(handle, tabId);
        message = result.written ? "Saved " + name + "." : name + " has no changes to write.";
      } else {
        await browserDownloadHost.saveFile({ name, type: saved.type, data });
        message = "Saved " + name + " to your downloads.";
      }
      setTabs((current) => current.map((entry) => entry.file.id === tabId
        ? { ...entry, dirty: revisions.current.get(tabId) !== revision, title: name, handle, recentId }
        : entry));
      setNotice({ text: message });
      void remember(recentId, tab.editor, name, data);
    } catch (error) {
      setNotice({ text: lastError(error), error: true });
    } finally {
      saving.current.delete(tabId);
      setSavingTabs([...saving.current]);
    }
  }, [remember]);

  const register = useCallback((id: string, saver: () => Promise<SavedFile> | SavedFile) => {
    savers.current.set(id, saver);
    setSaveReadyTabs([...savers.current.keys()]);
    return () => {
      if (savers.current.get(id) === saver) {
        savers.current.delete(id);
        setSaveReadyTabs([...savers.current.keys()]);
      }
    };
  }, []);

  const markDirty = useCallback((id: string) => {
    revisions.current.set(id, (revisions.current.get(id) ?? 0) + 1);
    setTabs((current) => current.find((entry) => entry.file.id === id)?.dirty
      ? current
      : current.map((entry) => entry.file.id === id ? { ...entry, dirty: true } : entry));
  }, []);

  const close = useCallback((tabId: string) => {
    const index = tabsNow.current.findIndex((tab) => tab.file.id === tabId);
    const closing = tabsNow.current[index];
    if (!closing || saving.current.has(tabId)) return;
    if (closing.dirty && !window.confirm("Close " + (closing.title ?? closing.file.name) + " without saving your changes?")) return;
    if (savers.current.delete(tabId)) setSaveReadyTabs([...savers.current.keys()]);
    revisions.current.delete(tabId);
    mountedTabs.current.delete(tabId);
    if (closing.handle && nativeTabs.current.get(closing.handle) === tabId) nativeTabs.current.delete(closing.handle);
    const next = tabsNow.current[index + 1] ?? tabsNow.current[index - 1];
    setActive((was) => was === tabId ? next?.file.id ?? null : was);
    setTabs((current) => current.filter((tab) => tab.file.id !== tabId));
  }, []);

  useEffect(() => {
    if (!DESKTOP) return;
    const desktop = DESKTOP;
    const run = (command: string) => {
      if (command === "save") void save(activeNow.current);
      else if (command === "save-as") void save(activeNow.current, true);
      else if (command === "about") {
        if (!help.current?.open) help.current?.showModal();
        about.current?.focus();
      }
      else if (command.startsWith("new:") && EDITOR_ORDER.includes(command.slice(4) as EditorId)) void newFile(command.slice(4) as EditorId);
    };
    const take = async () => {
      try {
        const waiting = await desktop.takeOpenFiles();
        for (const file of waiting.files) {
          openFile({ id: nextId(), name: file.name, bytes: file.bytes }, { handle: file.handle, record: true });
        }
        const refused = refusedMessage(waiting.refused);
        if (refused) setNotice({ text: refused, error: true });
        waiting.commands.forEach(run);
      } catch (error) {
        setNotice({ text: lastError(error), error: true });
      }
    };
    void take();
    const stopFiles = desktop.onFilesWaiting(() => void take());
    const stopCommands = desktop.onCommand(run);
    return () => {
      stopFiles();
      stopCommands();
    };
  }, [newFile, openFile, save]);

  useEffect(() => {
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.altKey || event.shiftKey || help.current?.open || createDialog.current?.open) return;
      const key = event.key.toLowerCase();
      if (!DESKTOP && key === "o") {
        event.preventDefault();
        showOpen();
      } else if (key === "k" && !activeNow.current) {
        event.preventDefault();
        setFocusSearch(true);
      } else if (key === "f") {
        const button = document.querySelector<HTMLElement>('.pg-editor:not([hidden]) [data-testid$="command-search-open"]');
        if (!button) return;
        event.preventDefault();
        event.stopPropagation();
        button.click();
      }
    };
    const saveFromShell = (event: globalThis.KeyboardEvent) => {
      if (DESKTOP || help.current?.open || event.defaultPrevented || !activeNow.current) return;
      if (!(event.metaKey || event.ctrlKey) || event.shiftKey || event.altKey || event.key.toLowerCase() !== "s") return;
      event.preventDefault();
      void save(activeNow.current);
    };
    window.addEventListener("keydown", onKey, true);
    window.addEventListener("keydown", saveFromShell);
    return () => {
      window.removeEventListener("keydown", onKey, true);
      window.removeEventListener("keydown", saveFromShell);
    };
  }, [save, showOpen]);

  useEffect(() => {
    if (!focusSearch || active) return;
    search.current?.focus();
    setFocusSearch(false);
  }, [focusSearch, active]);

  const unsaved = tabs.some((tab) => tab.dirty);
  useEffect(() => {
    DESKTOP?.setEdited(unsaved);
    if (!unsaved) return;
    const stay = (event: BeforeUnloadEvent) => {
      event.preventDefault();
      event.returnValue = "";
    };
    window.addEventListener("beforeunload", stay);
    return () => window.removeEventListener("beforeunload", stay);
  }, [unsaved]);

  const activeTab = tabs.find((tab) => tab.file.id === active);
  const activeName = activeTab?.title ?? activeTab?.file.name;
  const activeDirty = activeTab?.dirty;
  useEffect(() => {
    document.title = activeName ? activeName + (activeDirty ? " •" : "") + " — ms-Offlix" : "ms-Offlix";
  }, [activeName, activeDirty]);

  useEffect(() => {
    if (active) document.getElementById("tab-" + active)?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [active]);

  function navigateTabs(event: KeyboardEvent<HTMLButtonElement>, index: number) {
    let next: number;
    switch (event.key) {
      case "ArrowRight": next = (index + 1) % tabs.length; break;
      case "ArrowLeft": next = (index + tabs.length - 1) % tabs.length; break;
      case "Home": next = 0; break;
      case "End": next = tabs.length - 1; break;
      case "Delete": close(tabs[index].file.id); return;
      default: return;
    }
    event.preventDefault();
    const id = tabs[next].file.id;
    setActive(id);
    document.getElementById("tab-" + id)?.focus();
  }

  function dropFiles(event: DragEvent) {
    if (!isFileDrag(event)) return;
    event.preventDefault();
    dragDepth.current = 0;
    setDragging(false);
    const files = Array.from(event.dataTransfer.files);
    if (DESKTOP) {
      void DESKTOP.openDropped(files).then((count) => {
        if (!count) return openFromDisk(files);
      }).catch((error) => setNotice({ text: lastError(error), error: true }));
      return;
    }
    void openFromDisk(files);
  }

  const ThemeIcon = theme === "dark" ? Sun : Moon;
  const SaveIcon = DESKTOP ? Save : Download;
  const isSaving = !!active && savingTabs.includes(active);
  const saveDisabled = !active || isSaving || !saveReadyTabs.includes(active);
  const editorLoading = active ? <div className="pg-loading" role="status">Loading editor…</div> : null;
  const languageNames = useMemo(() => new Intl.DisplayNames([locale], { type: "language" }), [locale]);

  return (
    <div
      className="pg-shell"
      data-platform={ANDROID ? "android" : undefined}
      lang="en"
      onDragEnter={(event) => {
        if (!isFileDrag(event)) return;
        event.preventDefault();
        dragDepth.current += 1;
        setDragging(true);
      }}
      onDragOver={(event) => {
        if (!isFileDrag(event)) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = "copy";
      }}
      onDragLeave={(event) => {
        if (!dragDepth.current) return;
        dragDepth.current -= 1;
        if (!dragDepth.current) setDragging(false);
      }}
      onDrop={dropFiles}
    >
      <header className="pg-bar">
        <Brand onHome={() => setActive(null)} />
        <span className="pg-header-location">{activeTab ? EDITOR_LOADERS[activeTab.editor].label : "Workspace"}</span>
        <div className="pg-actions">
          <button type="button" className="pg-button" onClick={() => createDialog.current?.showModal()}><Plus aria-hidden="true" /> New</button>
          <button type="button" className="pg-button" onClick={() => showOpen()} title={"Open (" + SHORTCUT + "+O)"}>
            <FolderOpen aria-hidden="true" /> Open<span className="pg-desktop-only"> file</span>
          </button>
          {active && (
            <button type="button" className="pg-button pg-primary" disabled={saveDisabled} onClick={() => void save(active)} title={"Save (" + SHORTCUT + "+S)"}>
              <SaveIcon aria-hidden="true" /> {isSaving ? "Saving…" : "Save"}
            </button>
          )}
          {DESKTOP && active && (
            <button type="button" className="pg-button pg-save-as" disabled={saveDisabled} aria-label="Save As" onClick={() => void save(active, true)} title={"Save As (" + SHORTCUT + "+Shift+S)"}>
              Save As
            </button>
          )}
          <button type="button" className="pg-icon-button pg-theme-button" onClick={toggleTheme} aria-label={theme === "dark" ? "Use light theme" : "Use dark theme"} title={theme === "dark" ? "Use light theme" : "Use dark theme"}>
            <ThemeIcon aria-hidden="true" />
          </button>
          <input ref={input} type="file" multiple hidden accept={ACCEPT} onChange={(event) => {
            const files = Array.from(event.currentTarget.files ?? []);
            event.currentTarget.value = "";
            void openFromDisk(files);
          }} />
          <input ref={pdfInput} type="file" multiple hidden accept=".pdf,application/pdf" onChange={(event) => {
            const files = Array.from(event.currentTarget.files ?? []);
            event.currentTarget.value = "";
            void openFromDisk(files, "pdf");
          }} />
        </div>
      </header>

      {tabs.length > 0 && (
        <div className="pg-tab-strip" role="tablist" aria-label="Open files">
          {tabs.map((tab, index) => {
            const id = tab.file.id;
            const name = tab.title ?? tab.file.name;
            const selected = id === active;
            return (
              <div key={id} className="pg-tab" data-active={selected || undefined} role="presentation">
                <button id={"tab-" + id} type="button" role="tab" aria-controls={"panel-" + id} aria-selected={selected} tabIndex={selected || (!active && index === 0) ? 0 : -1} onClick={() => setActive(id)} onKeyDown={(event) => navigateTabs(event, index)} title={name + (tab.dirty ? " (unsaved changes)" : "")}>
                  <EditorIcon id={tab.editor} /><span>{name}</span>{tab.dirty && <i className="pg-dirty" aria-label="Unsaved changes" />}
                </button>
                <button type="button" className="pg-icon-button" disabled={savingTabs.includes(id)} aria-label={"Close " + name} onClick={() => close(id)}><X aria-hidden="true" /></button>
              </div>
            );
          })}
        </div>
      )}

      {notice && (
        <div className="pg-notice" data-error={notice.error || undefined}>
          <span role={notice.error ? "alert" : "status"}>{notice.text}</span>
          {notice.action && <a href={notice.action.href} target="_blank" rel="noreferrer">{notice.action.label}</a>}
          {notice.secondary && <a href={notice.secondary.href} target="_blank" rel="noreferrer">{notice.secondary.label}</a>}
          {notice.alternative && (
            <button type="button" className="pg-button" onClick={() => {
              const { file, editor } = notice.alternative!;
              openFile({ ...file, id: nextId() }, { chosen: editor });
            }}>Open in {EDITOR_LOADERS[notice.alternative.editor].label}</button>
          )}
          <button type="button" className="pg-icon-button pg-dismiss" aria-label="Dismiss message" onClick={() => setNotice(null)}><X aria-hidden="true" /></button>
        </div>
      )}

      <main className="pg-stage" data-home={!active || undefined}>
        <Workspace
          hidden={Boolean(active)}
          recent={recent}
          historyUnavailable={historyUnavailable}
          loadingEditors={loadingEditors}
          onNew={(id) => void newFile(id)}
          onPrepareEditor={prepareEditor}
          onOpen={() => showOpen()}
          onOpenPdf={() => showOpen("pdf")}
          onOpenRecent={(id) => void openRecent(id)}
          onRemoveRecent={(id) => void dismissRecent(id)}
          onPinRecent={(id, pinned) => void pinRecent(id, pinned)}
          search={search}
          shortcut={SHORTCUT}
        />
        {editorStarted && (
          <EditorError>
            <Suspense fallback={editorLoading}>
              <EditorRuntime host={host} locale={locale} fallback={editorLoading}>
                {tabs.map((tab) => {
                  const id = tab.file.id;
                  return (
                    <section key={id} id={"panel-" + id} className="pg-editor" role="tabpanel" aria-labelledby={"tab-" + id} lang={locale} hidden={id !== active}>
                      <EditorError close={() => close(id)}>
                        {(id === active || mountedTabs.current.has(id)) && <Suspense fallback={<div className="pg-loading" role="status">Loading the {EDITOR_LOADERS[tab.editor].label} editor…</div>}>
                          <EditorSurface
                            file={tab.file}
                            editor={tab.editor}
                            register={register}
                            save={save}
                            dirty={markDirty}
                          />
                        </Suspense>}
                      </EditorError>
                    </section>
                  );
                })}
              </EditorRuntime>
            </Suspense>
          </EditorError>
        )}
      </main>

      <footer className="pg-foot">
        <span>ms-Offlix · Maintained by {MAINTAINER}</span>
        <a href={SOURCE_URL} target="_blank" rel="noreferrer">Source code · AGPL-3.0</a>
        <button type="button" onClick={() => help.current?.showModal()}>Help &amp; formats</button>
      </footer>

      <dialog className="pg-help" ref={help} aria-labelledby="help-title">
        <div className="pg-help-heading">
          <h2 id="help-title">Help &amp; formats</h2>
          <form method="dialog"><button type="submit" className="pg-icon-button" aria-label="Close help"><X aria-hidden="true" /></button></form>
        </div>
        <p>Open a file from your device or drag it into the workspace. {ANDROID ? "Choose where to save the first copy. Use Save As to pick a new location." : DESKTOP ? "Save writes to the original file when possible. Save As writes a separate copy." : "Save downloads a copy of your work."} Recent files keep up to 12 local copies, each up to 10 MB. Favorites are kept first.</p>
        <dl className="pg-format-list">
          {EDITOR_ORDER.map((id) => (
            <div key={id}>
              <dt><EditorIcon id={id} />{EDITOR_LOADERS[id].label}</dt>
              <dd>{EDITOR_LOADERS[id].extensions.join(", ")}</dd>
            </div>
          ))}
        </dl>
        <p>Word (.docx), Excel (.xlsx), and PowerPoint (.pptx) files can be opened, edited, and saved locally. Advanced formatting, charts, images, animations, and other complex content may change. The first desktop save of an opened Office file offers a separate copy.</p>
        <div className="pg-help-settings">
          <label htmlFor="editor-language">Editor language</label>
          <select id="editor-language" value={locale} onChange={(event) => setLocale(event.target.value)}>
            {EDITOR_LOCALES.map((code) => <option key={code} value={code}>{languageNames.of(code) ?? code}</option>)}
          </select>
        </div>
        <section className="pg-about" ref={about} tabIndex={-1} aria-labelledby="about-title">
          <h3 id="about-title">About ms-Offlix</h3>
          <img className="pg-about-logo" src="/offlix-logo.png" alt="ms-Offlix" width={126} height={126} loading="lazy" />
          <p>Maintained by <a href={"https://github.com/" + MAINTAINER} target="_blank" rel="noreferrer">{MAINTAINER}</a>. Based on the open-source editors from <a href={UPSTREAM_URL} target="_blank" rel="noreferrer">MR Office</a>.</p>
        </section>
      </dialog>
      <dialog className="pg-help pg-create-dialog" ref={createDialog} aria-labelledby="create-title">
        <div className="pg-help-heading">
          <h2 id="create-title">Create a new file</h2>
          <form method="dialog"><button type="submit" className="pg-icon-button" aria-label="Close create menu"><X aria-hidden="true" /></button></form>
        </div>
        <div className="pg-create-list">
          {EDITOR_ORDER.filter((id) => EDITOR_LOADERS[id].canCreate).map((id) => (
            <button type="button" key={id} onPointerEnter={() => prepareEditor(id)} onClick={() => { createDialog.current?.close(); void newFile(id); }}>
              <EditorIcon id={id} /><span>{EDITOR_LOADERS[id].label}</span><Plus aria-hidden="true" />
            </button>
          ))}
          {OFFICE_EDITOR_IDS.map((id) => (
            <button type="button" key={id + "-office"} onPointerEnter={() => prepareEditor(id)} onClick={() => { createDialog.current?.close(); void newFile(id, true); }}>
              <EditorIcon id={id} /><span>{OFFICE_FORMATS[id].label} ({OFFICE_FORMATS[id].extension})</span><Plus aria-hidden="true" />
            </button>
          ))}
        </div>
      </dialog>
      {dragging && <div className="pg-drop" aria-hidden="true"><span><FileText /> Drop files to open</span></div>}
    </div>
  );
}
