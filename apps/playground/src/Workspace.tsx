import {
  ArrowRight, ArrowUpRight, CodeXml, FileBadge, FileText, FolderOpen,
  Plus, Presentation, Search, Star, Table2, X,
} from "lucide-react";
import { useState, type RefObject } from "react";
import { EDITOR_LOADERS, type EditorId } from "./editors.generated";
import type { RecentEntry } from "./recent";

export const EDITOR_ORDER: EditorId[] = ["docs", "sheets", "slides", "pdf", "code"];

const EDITORS = {
  docs: { icon: FileText, title: "Documents", detail: "DOCX and rich text", action: "New document" },
  sheets: { icon: Table2, title: "Spreadsheets", detail: "XLSX, CSV and TSV", action: "New spreadsheet" },
  slides: { icon: Presentation, title: "Presentations", detail: "PPTX slides and notes", action: "New presentation" },
  pdf: { icon: FileBadge, title: "PDF viewer", detail: "Read and search PDFs", action: "Open PDF" },
  code: { icon: CodeXml, title: "Code editor", detail: "Code and plain text", action: "New code file" },
};

export function EditorIcon({ id }: { id: EditorId }) {
  const Icon = EDITORS[id].icon;
  return <span className="pg-editor-icon" data-editor={id}><Icon aria-hidden="true" /></span>;
}

interface WorkspaceProps {
  hidden: boolean;
  recent: RecentEntry[];
  historyUnavailable: boolean;
  loadingEditors: EditorId[];
  onNew: (id: EditorId) => void;
  onPrepareEditor: (id: EditorId) => void;
  onOpen: () => void;
  onOpenPdf: () => void;
  onOpenRecent: (id: string) => void;
  onRemoveRecent: (id: string) => void;
  onPinRecent: (id: string, pinned: boolean) => void;
  search: RefObject<HTMLInputElement | null>;
  shortcut: string;
}

export function Workspace({
  hidden, recent, historyUnavailable, loadingEditors, onNew, onPrepareEditor, onOpen, onOpenPdf, onOpenRecent, onRemoveRecent, onPinRecent, search, shortcut,
}: WorkspaceProps) {
  const [query, setQuery] = useState("");
  const [kind, setKind] = useState<EditorId | "all">("all");
  const [favoritesOnly, setFavoritesOnly] = useState(false);
  const [sort, setSort] = useState<"recent" | "name">("recent");
  const term = query.trim().toLocaleLowerCase();
  const visibleFiles = recent.filter((entry) =>
    (!favoritesOnly || entry.pinned) &&
    (kind === "all" || entry.editor === kind) &&
    [entry.name, EDITOR_LOADERS[entry.editor].label].some((value) => value.toLocaleLowerCase().includes(term)),
  ).sort((a, b) =>
    Number(Boolean(b.pinned)) - Number(Boolean(a.pinned)) ||
    (sort === "name" ? a.name.localeCompare(b.name, undefined, { numeric: true }) : b.openedAt - a.openedAt),
  );
  const newest = recent[0];

  return (
    <div className="pg-workspace" hidden={hidden}>
      <section className="pg-welcome" aria-labelledby="workspace-title">
        <div>
          <h1 id="workspace-title">Your workspace</h1>
          <p>Open and edit files directly on this device.</p>
        </div>
        <button type="button" className="pg-open-zone" onClick={onOpen}>
          <span className="pg-open-icon"><FolderOpen aria-hidden="true" /></span>
          <span><strong>Open a file</strong><small>Or drop it here</small></span>
          <kbd aria-hidden="true">{shortcut} O</kbd>
        </button>
      </section>

      <div className="pg-workspace-columns">
        <section className="pg-tools" aria-labelledby="tools-title">
          <div className="pg-section-title"><h2 id="tools-title">Editors</h2></div>
          <div className="pg-editor-list">
            {EDITOR_ORDER.map((id) => {
              const item = EDITORS[id];
              const busy = loadingEditors.includes(id);
              return (
                <button
                  key={id}
                  type="button"
                  className="pg-editor-launch"
                  aria-label={item.action}
                  aria-busy={busy}
                  disabled={busy}
                  onPointerEnter={() => onPrepareEditor(id)}
                  onFocus={() => onPrepareEditor(id)}
                  onClick={() => (id === "pdf" ? onOpenPdf() : onNew(id))}
                >
                  <EditorIcon id={id} />
                  <span className="pg-launch-copy"><strong>{item.title}</strong><small>{busy ? "Opening…" : item.detail}</small></span>
                  {id === "pdf" ? <ArrowUpRight aria-hidden="true" /> : <Plus aria-hidden="true" />}
                </button>
              );
            })}
          </div>
        </section>

        <section className="pg-recent" aria-labelledby="recent-title">
          <div className="pg-section-title">
            <h2 id="recent-title">Recent files</h2>
            {newest && <button type="button" className="pg-button pg-reopen" title={newest.name} onClick={() => onOpenRecent(newest.id)}>Reopen last <ArrowRight aria-hidden="true" /></button>}
          </div>
          <div className="pg-recent-toolbar">
            <div className="pg-search">
              <Search aria-hidden="true" />
              <input ref={search} aria-label="Search recent files" placeholder="Search recent files" value={query} onChange={(event) => setQuery(event.target.value)} />
              {query ? (
                <button type="button" aria-label="Clear search" onClick={() => { setQuery(""); search.current?.focus(); }}><X aria-hidden="true" /></button>
              ) : <kbd aria-hidden="true">{shortcut} K</kbd>}
            </div>
            <div className="pg-recent-controls">
              <button type="button" className="pg-button pg-favorites-filter" aria-pressed={favoritesOnly} onClick={() => setFavoritesOnly((only) => !only)}><Star aria-hidden="true" /> Favorites</button>
              <select aria-label="Sort recent files" value={sort} onChange={(event) => setSort(event.target.value as typeof sort)}>
                <option value="recent">Most recent</option>
                <option value="name">Name A–Z</option>
              </select>
            </div>
          </div>
          <div className="pg-filter-bar" aria-label="Filter file types">
            <button type="button" aria-pressed={kind === "all"} onClick={() => setKind("all")}>All files</button>
            {EDITOR_ORDER.map((id) => <button type="button" key={id} aria-pressed={kind === id} onClick={() => setKind(id)}>{EDITORS[id].title}</button>)}
          </div>
          <div className="pg-file-table">
            <div className="pg-file-table-head" aria-hidden="true"><span>File name</span><span>Last opened</span><span /></div>
            {visibleFiles.length > 0 ? (
              <ul className="pg-recent-list">
                {visibleFiles.map((file) => (
                  <li key={file.id}>
                    <button type="button" className="pg-recent-open" onClick={() => onOpenRecent(file.id)}>
                      <EditorIcon id={file.editor} />
                      <span><strong>{file.name}</strong><small>{EDITORS[file.editor].title}</small></span>
                      <time dateTime={new Date(file.openedAt).toISOString()}>{new Date(file.openedAt).toLocaleDateString(undefined, { month: "short", day: "numeric" })}</time>
                    </button>
                    <button type="button" className="pg-icon-button pg-pin" aria-label={`${file.pinned ? "Unfavorite" : "Favorite"} ${file.name}`} aria-pressed={Boolean(file.pinned)} title={file.pinned ? "Remove from favorites" : "Add to favorites"} onClick={() => onPinRecent(file.id, !file.pinned)}><Star aria-hidden="true" /></button>
                    <button type="button" className="pg-icon-button" aria-label={`Remove ${file.name} from recent files`} onClick={() => { onRemoveRecent(file.id); search.current?.focus(); }}><X aria-hidden="true" /></button>
                  </li>
                ))}
              </ul>
            ) : (
              <div className="pg-recent-empty" role="status">
                <span className="pg-empty-icon">{favoritesOnly ? <Star aria-hidden="true" /> : term || kind !== "all" ? <Search aria-hidden="true" /> : <FolderOpen aria-hidden="true" />}</span>
                <div>
                  <strong>{historyUnavailable ? "Recent files are unavailable" : term || kind !== "all" ? "No matching files" : favoritesOnly ? "No favorites yet" : "No recent files yet"}</strong>
                  <p>{historyUnavailable ? "File history needs local storage." : term || kind !== "all" ? "Try another file name or editor." : favoritesOnly ? "Use the star beside any recent file to keep it in favorites." : "Open a file to see it here."}</p>
                </div>
              </div>
            )}
          </div>
        </section>
      </div>
    </div>
  );
}

export function Brand({ onHome }: { onHome: () => void }) {
  return (
    <button type="button" className="pg-brand" onClick={onHome} aria-label="ms-Offlix home">
      <img className="pg-brand-mark" src="/offlix.png" alt="" width={34} height={34} />
      <span>ms-<strong>Offlix</strong></span>
    </button>
  );
}
