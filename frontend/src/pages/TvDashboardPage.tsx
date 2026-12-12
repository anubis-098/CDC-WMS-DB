import { FileSpreadsheet, FolderUp, History, KeyRound, LoaderCircle, Lock, LockOpen, Moon, Pencil, Plus, RefreshCw, Save, Settings, Sun, Trash2, X } from "lucide-react";
import { ChangeEvent, DragEvent, useEffect, useRef, useState } from "react";

import { BoxWorkspaceEditor } from "../components/workspace/BoxWorkspaceEditor";
import { computeDisplayScale, DISPLAY_SCALE_EVENT } from "../components/workspace/displayScale";
import { apiErrorDetail, deleteExcelUpload, EDIT_ACCESS_EXPIRED_EVENT, fetchExcelSheets, fetchExcelUploads, fetchFileServerSyncStatus, fetchWorkspaceLayout, getEditToken, lockEditAccess, replaceExcelUpload, switchWorkspaceUploadSheet, syncFileServerNow, uploadExcel, uploadToCentralFolder, verifyEditPin } from "../services/api";
import type { ExcelUploadRecord, FileServerSyncStatus } from "../services/api";

const AGENT_STALE_MINUTES = 70;

function minutesSince(serverTime: string | null | undefined) {
  if (!serverTime) return null;
  const time = new Date(serverTime.replace(" ", "T")).getTime();
  return Number.isNaN(time) ? null : (Date.now() - time) / 60000;
}

function formatDateTime(date: Date) {
  const hours = date.getHours().toString().padStart(2, "0");
  const minutes = date.getMinutes().toString().padStart(2, "0");

  return {
    day: date.getDate().toString().padStart(2, "0"),
    weekday: date.toLocaleDateString("en-GB", { weekday: "long" }),
    month: date.toLocaleDateString("en-GB", { month: "long" }),
    year: date.getFullYear(),
    hours,
    minutes,
  };
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
// Data older than this is shown in amber so a stalled upload is noticed on the TV.
const STALE_DATA_MINUTES = 180;

/** "2026-12-12 09:05:01" (server time) -> { text: "12 Dec 09:05", minutesAgo } */
function describeDataTime(value: string | null | undefined, now: Date) {
  const match = value?.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/);
  if (!match) return null;
  const [, year, month, day, hour, minute] = match;
  const time = new Date(Number(year), Number(month) - 1, Number(day), Number(hour), Number(minute));
  const sameDay = time.toDateString() === now.toDateString();
  return {
    text: sameDay ? `${hour}:${minute}` : `${Number(day)} ${MONTHS[Number(month) - 1]} ${hour}:${minute}`,
    minutesAgo: Math.max(0, Math.round((now.getTime() - time.getTime()) / 60000)),
  };
}

export function TvDashboardPage() {
  const [now, setNow] = useState(new Date());
  const [isEditMode, setIsEditMode] = useState(false);
  const [isCancellingEdit, setIsCancellingEdit] = useState(false);
  const [isSavingEdit, setIsSavingEdit] = useState(false);
  const [isPinPromptOpen, setIsPinPromptOpen] = useState(false);
  const [editPin, setEditPin] = useState("");
  const [pinError, setPinError] = useState("");
  const [isVerifyingPin, setIsVerifyingPin] = useState(false);
  const [pinPurpose, setPinPurpose] = useState<"edit" | "files">("edit");
  const [hasEditAccess, setHasEditAccess] = useState(() => Boolean(getEditToken()));
  const [centralUploadProgress, setCentralUploadProgress] = useState<number | null>(null);
  const [isDraggingCentralFile, setIsDraggingCentralFile] = useState(false);
  const centralFileInputRef = useRef<HTMLInputElement>(null);
  const isEditModeRef = useRef(false);
  isEditModeRef.current = isEditMode;
  const pinInputRef = useRef<HTMLInputElement>(null);
  const [cancelRequestId, setCancelRequestId] = useState(0);
  const [saveRequestId, setSaveRequestId] = useState(0);
  const [isSettingsOpen, setIsSettingsOpen] = useState(false);
  const [theme, setTheme] = useState<"light" | "dark">(() => window.localStorage.getItem("cj-wms-theme") === "dark" ? "dark" : "light");
  const [excelUploads, setExcelUploads] = useState<ExcelUploadRecord[]>([]);
  const [uploadStatus, setUploadStatus] = useState("Ready");
  const [isUploading, setIsUploading] = useState(false);
  const [deletingUploadId, setDeletingUploadId] = useState<string | null>(null);
  const [switchingSheetUploadId, setSwitchingSheetUploadId] = useState<string | null>(null);
  const [fileServerStatus, setFileServerStatus] = useState<FileServerSyncStatus | null>(null);
  const [isSyncingFileServer, setIsSyncingFileServer] = useState(false);
  const [uploadSheets, setUploadSheets] = useState<Record<string, string[]>>({});
  const [activeUploadSheets, setActiveUploadSheets] = useState<Record<string, string>>({});
  const [uploadTarget, setUploadTarget] = useState<{ category: ExcelUploadRecord["category"]; replaceId?: string } | null>(null);
  const settingsRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const { day, weekday, month, year, hours, minutes } = formatDateTime(now);

  useEffect(() => {
    const timer = window.setInterval(() => setNow(new Date()), 1000);
    return () => window.clearInterval(timer);
  }, []);

  useEffect(() => {
    if (!isPinPromptOpen) return;
    const timer = window.setTimeout(() => pinInputRef.current?.focus(), 0);
    return () => window.clearTimeout(timer);
  }, [isPinPromptOpen]);

  function closePinPrompt() {
    setIsPinPromptOpen(false);
    setEditPin("");
    setPinError("");
  }

  async function submitEditPin() {
    if (editPin.length !== 4 || isVerifyingPin) return;
    setIsVerifyingPin(true);
    try {
      await verifyEditPin(editPin);
      closePinPrompt();
      setHasEditAccess(true);
      if (pinPurpose === "edit") setIsEditMode(true);
      else setIsSettingsOpen(true);
    } catch (error) {
      setPinError(apiErrorDetail(error) ?? "Incorrect PIN");
      setEditPin("");
      window.setTimeout(() => pinInputRef.current?.focus(), 0);
    } finally {
      setIsVerifyingPin(false);
    }
  }

  function openPinPrompt(purpose: "edit" | "files") {
    setPinPurpose(purpose);
    setPinError("");
    setEditPin("");
    setIsPinPromptOpen(true);
  }

  useEffect(() => {
    function handleAccessExpired() {
      setHasEditAccess(false);
      setUploadStatus("PIN session expired. Unlock again to make changes.");
      // Keep unsaved layout edits: ask for the PIN again, then the user can press Save once more.
      if (isEditModeRef.current) {
        setIsSavingEdit(false);
        openPinPrompt("edit");
      }
    }
    window.addEventListener(EDIT_ACCESS_EXPIRED_EVENT, handleAccessExpired);
    return () => window.removeEventListener(EDIT_ACCESS_EXPIRED_EVENT, handleAccessExpired);
  }, []);

  useEffect(() => {
    // Re-lock a shared screen shortly after nobody is editing or managing files.
    // The delay lets the final layout save that runs on exit finish with its token.
    if (!hasEditAccess || isEditMode || isSettingsOpen || isPinPromptOpen) return;
    const timer = window.setTimeout(() => {
      lockEditAccess();
      setHasEditAccess(false);
    }, 10000);
    return () => window.clearTimeout(timer);
  }, [hasEditAccess, isEditMode, isSettingsOpen, isPinPromptOpen]);

  useEffect(() => {
    function updateDisplayScale() {
      document.documentElement.style.setProperty("--wms-display-scale", computeDisplayScale().toFixed(4));
      window.dispatchEvent(new Event(DISPLAY_SCALE_EVENT));
    }

    updateDisplayScale();
    window.addEventListener("resize", updateDisplayScale);
    window.visualViewport?.addEventListener("resize", updateDisplayScale);
    return () => {
      window.removeEventListener("resize", updateDisplayScale);
      window.visualViewport?.removeEventListener("resize", updateDisplayScale);
      document.documentElement.style.removeProperty("--wms-display-scale");
      window.dispatchEvent(new Event(DISPLAY_SCALE_EVENT));
    };
  }, []);

  useEffect(() => {
    document.documentElement.classList.toggle("dark", theme === "dark");
    window.localStorage.setItem("cj-wms-theme", theme);
    return () => document.documentElement.classList.remove("dark");
  }, [theme]);

  // Keep the "last update" badge current: on load, whenever a new workbook arrives, and every 5 minutes.
  useEffect(() => {
    let active = true;
    const refresh = () => {
      fetchFileServerSyncStatus()
        .then((status) => { if (active) setFileServerStatus(status); })
        .catch(() => undefined);
    };
    refresh();
    const timer = window.setInterval(refresh, 5 * 60 * 1000);
    // The server has just finished syncing when it announces the new workbook.
    window.addEventListener("excel-upload-replaced", refresh);
    return () => {
      active = false;
      window.clearInterval(timer);
      window.removeEventListener("excel-upload-replaced", refresh);
    };
  }, []);

  useEffect(() => {
    if (!isSettingsOpen) return;
    let active = true;
    Promise.all([fetchExcelUploads(), fetchWorkspaceLayout(), fetchFileServerSyncStatus().catch(() => null)])
      .then(async ([uploads, layout, serverStatus]) => {
        if (!active) return;
        setExcelUploads(uploads);
        setFileServerStatus(serverStatus);
        const sheetEntries = await Promise.all(uploads.map(async (upload) => {
          try {
            return [upload.id, (await fetchExcelSheets(upload.id)).data] as const;
          } catch {
            return [upload.id, []] as const;
          }
        }));
        if (!active) return;
        const availableSheets = Object.fromEntries(sheetEntries) as Record<string, string[]>;
        setUploadSheets(availableSheets);

        const currentSheets: Record<string, string> = {};
        const pages = layout.pages?.length ? layout.pages : [{ boxes: layout.boxes }];
        pages.forEach((page) => page.boxes.forEach((box) => box.widgets.forEach((widget) => {
          if (widget.sourceUploadId && widget.sheetName && !currentSheets[widget.sourceUploadId] && availableSheets[widget.sourceUploadId]?.includes(widget.sheetName)) {
            currentSheets[widget.sourceUploadId] = widget.sheetName;
          }
        })));
        setActiveUploadSheets(currentSheets);
      })
      .catch(() => setUploadStatus("Database unavailable"));

    function handleOutsidePointer(event: globalThis.PointerEvent) {
      if ((event.target as Element | null)?.closest?.("[data-keep-settings-open]")) return;
      if (!settingsRef.current?.contains(event.target as Node)) setIsSettingsOpen(false);
    }

    document.addEventListener("pointerdown", handleOutsidePointer);
    return () => {
      active = false;
      document.removeEventListener("pointerdown", handleOutsidePointer);
    };
  }, [isSettingsOpen]);

  async function handleExcelUpload(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      setUploadStatus("Only .xlsx files are supported");
      return;
    }

    setIsUploading(true);
    setUploadStatus(`Uploading ${file.name}...`);
    try {
      const replaceId = uploadTarget?.replaceId;
      if (replaceId) {
        await replaceExcelUpload(replaceId, file);
      } else {
        await uploadExcel(file, uploadTarget?.category ?? "inbound");
      }
      setExcelUploads(await fetchExcelUploads());
      if (replaceId) {
        const sheets = (await fetchExcelSheets(replaceId)).data;
        setUploadSheets((current) => ({ ...current, [replaceId]: sheets }));
        setActiveUploadSheets((current) => ({
          ...current,
          [replaceId]: sheets.includes(current[replaceId]) ? current[replaceId] : "",
        }));
        window.dispatchEvent(new CustomEvent("excel-upload-replaced", { detail: { uploadId: replaceId } }));
      }
      setUploadStatus(replaceId ? "File replaced" : "Upload completed");
    } catch {
      setUploadStatus("Upload failed");
    } finally {
      setIsUploading(false);
      setUploadTarget(null);
    }
  }

  function openExcelPicker(category: ExcelUploadRecord["category"], replaceId?: string) {
    setUploadTarget({ category, replaceId });
    fileInputRef.current?.click();
  }

  async function handleDeleteUpload(uploadId: string) {
    setDeletingUploadId(uploadId);
    try {
      await deleteExcelUpload(uploadId);
      setExcelUploads((current) => current.filter((upload) => upload.id !== uploadId));
      setUploadStatus("File deleted");
    } catch {
      setUploadStatus("Delete failed");
    } finally {
      setDeletingUploadId(null);
    }
  }

  async function handleSwitchUploadSheet(uploadId: string, sheet: string) {
    if (!sheet) return;
    const previousSheet = activeUploadSheets[uploadId] ?? "";
    setSwitchingSheetUploadId(uploadId);
    setActiveUploadSheets((current) => ({ ...current, [uploadId]: sheet }));
    setUploadStatus(`Switching widgets to ${sheet}...`);
    try {
      const result = await switchWorkspaceUploadSheet(uploadId, sheet);
      setActiveUploadSheets((current) => ({ ...current, [uploadId]: result.sheet }));
      setUploadStatus(`${result.updated_widgets} widget${result.updated_widgets === 1 ? "" : "s"} switched to ${result.sheet}`);
    } catch (error) {
      setActiveUploadSheets((current) => ({ ...current, [uploadId]: previousSheet }));
      const detail = (error as { response?: { data?: { detail?: string } } }).response?.data?.detail;
      setUploadStatus(detail ? `Sheet switch failed: ${detail}` : "Sheet switch failed");
    } finally {
      setSwitchingSheetUploadId(null);
    }
  }

  async function refreshUploadsAndSyncStatus() {
    const uploads = await fetchExcelUploads();
    const sheetEntries = await Promise.all(uploads.map(async (upload) => {
      try {
        return [upload.id, (await fetchExcelSheets(upload.id)).data] as const;
      } catch {
        return [upload.id, []] as const;
      }
    }));
    setExcelUploads(uploads);
    setUploadSheets(Object.fromEntries(sheetEntries));
    setFileServerStatus(await fetchFileServerSyncStatus());
  }

  async function handleFileServerSync() {
    setIsSyncingFileServer(true);
    setUploadStatus("Reloading latest Excel from the central folder...");
    try {
      const result = await syncFileServerNow();
      await refreshUploadsAndSyncStatus();
      setUploadStatus(result.changed ? `Synchronized ${result.filename}` : `${result.filename} is already up to date`);
    } catch (error) {
      setUploadStatus(apiErrorDetail(error) ?? "Central folder sync failed");
      setFileServerStatus(await fetchFileServerSyncStatus().catch(() => fileServerStatus));
    } finally {
      setIsSyncingFileServer(false);
    }
  }

  async function uploadCentralFile(file: File | undefined) {
    if (!file || centralUploadProgress !== null) return;
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      setUploadStatus("Only .xlsx files are supported");
      return;
    }
    setCentralUploadProgress(0);
    setUploadStatus(`Uploading ${file.name} to the central folder...`);
    try {
      const result = await uploadToCentralFolder(file, setCentralUploadProgress);
      await refreshUploadsAndSyncStatus().catch(() => undefined);
      setUploadStatus(`${result.uploaded_filename} saved to the central folder and loaded on the dashboard`);
    } catch (error) {
      setUploadStatus(apiErrorDetail(error) ?? "Upload to the central folder failed");
      setFileServerStatus(await fetchFileServerSyncStatus().catch(() => fileServerStatus));
    } finally {
      setCentralUploadProgress(null);
    }
  }

  function handleCentralDrop(event: DragEvent<HTMLDivElement>) {
    event.preventDefault();
    setIsDraggingCentralFile(false);
    if (!hasEditAccess) return;
    void uploadCentralFile(event.dataTransfer.files?.[0]);
  }

  function formatFileSize(bytes: number) {
    return bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(1)} KB` : `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  }

  // Time the newest workbook was written to the central folder (agent or web upload); a manual reload does not change it.
  const dataTime = describeDataTime(fileServerStatus?.source_modified_at ?? fileServerStatus?.data_updated_at, now);
  const isDataStale = Boolean(dataTime && dataTime.minutesAgo > STALE_DATA_MINUTES);

  return (
    <main className={`tv-dashboard h-screen bg-screen-bg ${isEditMode ? "overflow-y-auto" : "overflow-hidden"} ${theme === "dark" ? "theme-dark" : "theme-light"}`} aria-label="Workspace">
      <header className="cj-brand-header sticky top-0 z-50 flex h-20 shrink-0 items-center border-b border-slate-200 bg-white px-8 shadow-sm">
        <div className="flex items-center gap-2.5 text-lg font-black tracking-wide text-cj-navy">
          <img className="h-8 w-8 shrink-0 object-contain" src="/cj-mark.png" alt="" aria-hidden="true" />
          CJ Logistics Dashboard
        </div>
        <div className="absolute left-1/2 top-1/2 flex -translate-x-1/2 -translate-y-1/2 items-center gap-4">
          <div
            className="flex h-14 items-center font-black tabular-nums leading-none text-cj-navy"
            style={{
              fontSize: "calc(50px * var(--wms-display-scale, 1))",
              textShadow: "0 2px 10px rgba(18, 112, 219, 0.1)",
            }}
          >
            {hours}<span className="animate-clock-colon mx-1">:</span>{minutes}
          </div>
          <div className="flex h-12 flex-col justify-center border-l-2 border-slate-200 pl-4">
            <span className="text-sm font-black leading-tight tracking-wide text-slate-500">{day} {weekday}</span>
            <span className="mt-0.5 text-xs font-bold leading-tight tracking-widest text-slate-400">{month} {year}</span>
          </div>
        </div>
        <div className="ml-auto flex items-center gap-2">
          {dataTime ? (
            // Sits left of the Pages button, which the workspace editor places at right 7.5rem.
            <div
              className={`mr-[2.75rem] flex h-9 items-center gap-2 rounded-md border px-2.5 ${isDataStale ? "border-amber-300 bg-amber-50 text-amber-700" : "border-slate-200 bg-white text-slate-600"}`}
              title={[
                `File: ${fileServerStatus?.data_filename ?? "-"}`,
                `File updated: ${fileServerStatus?.source_modified_at ?? "-"}`,
                `Loaded into dashboard: ${fileServerStatus?.data_updated_at ?? "-"}`,
                `Last checked: ${fileServerStatus?.last_checked_at ?? "-"}`,
              ].join("\n")}
            >
              <History className="h-4 w-4 shrink-0" />
              <div className="flex flex-col leading-none">
                <span className={`text-[9px] font-black uppercase tracking-wider ${isDataStale ? "text-amber-600" : "text-slate-400"}`}>Updated</span>
                <span className={`mt-0.5 text-sm font-black tabular-nums ${isDataStale ? "text-amber-700" : "text-cj-navy"}`}>{dataTime.text}</span>
              </div>
            </div>
          ) : null}
          <div ref={settingsRef} className="relative">
            <button
              aria-label="Settings"
              className={`grid h-9 w-9 place-items-center rounded-md border bg-white transition ${isSettingsOpen ? "border-cj-blue text-cj-blue" : "border-slate-200 text-slate-600 hover:border-cj-blue hover:text-cj-blue"}`}
              title="Settings"
              type="button"
              onClick={() => setIsSettingsOpen((current) => !current)}
            >
              <Settings className="h-4 w-4" />
            </button>

            {isSettingsOpen ? (
              <div className="absolute right-0 top-12 z-[70] max-h-[calc(100vh-6rem)] w-96 overflow-y-auto rounded-md border border-slate-200 bg-white shadow-panel">
                <div className="flex items-center justify-between gap-3 border-b border-slate-100 px-4 py-3">
                  <div className="min-w-0">
                    <h2 className="text-sm font-black text-cj-navy">Excel files</h2>
                    <p className="text-[10px] font-bold text-slate-400">{excelUploads.length} file{excelUploads.length === 1 ? "" : "s"}</p>
                  </div>
                  <div className="flex shrink-0 items-center gap-1.5">
                  {hasEditAccess ? (isEditMode ? null : (
                    <button
                      aria-label="Lock file management"
                      className="grid h-8 w-8 place-items-center rounded-md border border-emerald-200 text-emerald-600 transition hover:border-slate-300 hover:text-slate-600"
                      title="Unlocked. Click to lock."
                      type="button"
                      onClick={() => {
                        lockEditAccess();
                        setHasEditAccess(false);
                      }}
                    >
                      <LockOpen className="h-4 w-4" />
                    </button>
                  )) : (
                    <button
                      aria-label="Unlock file management with PIN"
                      className="grid h-8 w-8 place-items-center rounded-md border border-cj-blue text-cj-blue transition hover:bg-blue-50"
                      title="Unlock with PIN"
                      type="button"
                      onClick={() => openPinPrompt("files")}
                    >
                      <Lock className="h-4 w-4" />
                    </button>
                  )}
                  <button
                    aria-label="Upload Excel"
                    className="grid h-8 w-8 shrink-0 place-items-center rounded-md bg-cj-navy text-white transition hover:bg-cj-blue disabled:cursor-not-allowed disabled:opacity-50"
                    disabled={isUploading || !hasEditAccess}
                    title="Upload Excel"
                    type="button"
                    onClick={() => openExcelPicker("inbound")}
                  >
                    {isUploading && !uploadTarget?.replaceId ? <LoaderCircle className="h-4 w-4 animate-spin" /> : <Plus className="h-4 w-4" />}
                  </button>
                  </div>
                  <input
                    ref={fileInputRef}
                    className="hidden"
                    type="file"
                    accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    onChange={handleExcelUpload}
                  />
                </div>

                <div className="max-h-[calc(100vh-24rem)] overflow-y-auto p-2">
                  <section className="overflow-hidden rounded-md border border-slate-200">
                    <div className="p-1">
                          {excelUploads.length > 0 ? excelUploads.map((upload) => (
                            <div key={upload.id} className="flex items-center gap-2 rounded-md px-2 py-2 hover:bg-slate-50">
                              <span className="grid h-9 w-9 shrink-0 place-items-center rounded bg-emerald-50 text-emerald-600">
                                <FileSpreadsheet className="h-4 w-4" />
                              </span>
                              <div className="min-w-0 flex-1">
                                <div className="flex min-w-0 items-center gap-1.5">
                                  <p className="truncate text-sm font-black text-cj-navy" title={upload.filename}>{upload.filename}</p>
                                  {upload.managed ? <span className="shrink-0 rounded bg-blue-50 px-1.5 py-0.5 text-[8px] font-black uppercase text-cj-blue">Auto Sync</span> : null}
                                </div>
                                <p className="text-[10px] font-bold text-slate-400">
                                  {formatFileSize(upload.file_size)}{upload.uploaded_at ? ` | ${new Date(upload.uploaded_at).toLocaleString("en-GB")}` : ""}
                                </p>
                                <select
                                  aria-label={`Sheet used by widgets for ${upload.filename}`}
                                  className="mt-1 h-8 w-full rounded border border-slate-200 bg-white px-2 text-[11px] font-bold text-cj-navy outline-none focus:border-cj-blue disabled:bg-slate-50 disabled:text-slate-400"
                                  disabled={!hasEditAccess || switchingSheetUploadId === upload.id || (uploadSheets[upload.id]?.length ?? 0) === 0}
                                  title="Switch every widget using this file to another Sheet"
                                  value={activeUploadSheets[upload.id] ?? ""}
                                  onChange={(event) => handleSwitchUploadSheet(upload.id, event.target.value)}
                                >
                                  <option value="">Sheet</option>
                                  {(uploadSheets[upload.id] ?? []).map((sheet) => <option key={sheet} value={sheet}>{sheet}</option>)}
                                </select>
                              </div>
                              {switchingSheetUploadId === upload.id ? <LoaderCircle className="h-4 w-4 shrink-0 animate-spin text-cj-blue" /> : null}
                              {!upload.managed && hasEditAccess ? <button
                                aria-label={`Replace ${upload.filename}`}
                                className="grid h-8 w-8 shrink-0 place-items-center rounded-md text-cj-blue transition hover:bg-blue-50 disabled:opacity-40"
                                disabled={isUploading}
                                title="Replace file"
                                type="button"
                                onClick={() => openExcelPicker(upload.category, upload.id)}
                              >
                                {isUploading && uploadTarget?.replaceId === upload.id ? <LoaderCircle className="h-4 w-4 animate-spin" /> : <RefreshCw className="h-4 w-4" />}
                              </button> : null}
                              {!upload.managed && hasEditAccess ? <button
                                aria-label={`Delete ${upload.filename}`}
                                className="grid h-8 w-8 shrink-0 place-items-center rounded-md text-red-500 transition hover:bg-red-50 hover:text-red-700 disabled:opacity-40"
                                disabled={deletingUploadId === upload.id || isUploading}
                                title="Delete file"
                                type="button"
                                onClick={() => handleDeleteUpload(upload.id)}
                              >
                                {deletingUploadId === upload.id ? <LoaderCircle className="h-4 w-4 animate-spin" /> : <Trash2 className="h-4 w-4" />}
                              </button> : null}
                            </div>
                          )) : <div className="px-3 py-4 text-center text-[10px] font-bold text-slate-400">No files</div>}
                    </div>
                  </section>
                </div>

                <section className="border-t border-slate-100 px-4 py-3">
                  <div className="flex items-start justify-between gap-3">
                    <div className="min-w-0">
                      <h2 className="text-sm font-black text-cj-navy">Central folder</h2>
                    </div>
                    <button
                      aria-label="Reload latest Excel from the central folder"
                      className="grid h-8 w-8 shrink-0 place-items-center rounded-md border border-cj-blue text-cj-blue transition hover:bg-blue-50 disabled:cursor-not-allowed disabled:opacity-40"
                      disabled={!fileServerStatus?.enabled || isSyncingFileServer || !hasEditAccess}
                      title="Reload latest Excel"
                      type="button"
                      onClick={handleFileServerSync}
                    >
                      <RefreshCw className={`h-4 w-4 ${isSyncingFileServer ? "animate-spin" : ""}`} />
                    </button>
                  </div>
                  <div
                    onDragLeave={() => setIsDraggingCentralFile(false)}
                    onDragOver={(event) => {
                      event.preventDefault();
                      if (hasEditAccess) setIsDraggingCentralFile(true);
                    }}
                    onDrop={handleCentralDrop}
                  >
                  <button
                    aria-label="Upload a new Excel file to the central folder"
                    className={`mt-2 flex w-full flex-col items-center justify-center gap-1 rounded-md border-2 border-dashed px-3 py-4 text-center transition disabled:cursor-not-allowed disabled:opacity-50 ${isDraggingCentralFile ? "border-cj-blue bg-blue-50" : "border-slate-300 bg-white hover:border-cj-blue hover:bg-blue-50/50"}`}
                    disabled={!hasEditAccess || !fileServerStatus?.enabled || centralUploadProgress !== null}
                    title={hasEditAccess ? "Replaces the dashboard data now. A file with the same name is backed up first." : "Unlock with PIN first"}
                    type="button"
                    onClick={() => centralFileInputRef.current?.click()}
                  >
                    {centralUploadProgress !== null ? <LoaderCircle className="h-5 w-5 animate-spin text-cj-blue" /> : <FolderUp className="h-5 w-5 text-cj-blue" />}
                    <span className="text-[11px] font-black text-cj-navy">
                      {centralUploadProgress !== null
                        ? centralUploadProgress < 100 ? `Uploading ${centralUploadProgress}%` : "Loading into dashboard..."
                        : hasEditAccess ? "Drop or choose .xlsx" : "Locked"}
                    </span>
                  </button>
                  </div>
                  <input
                    ref={centralFileInputRef}
                    className="hidden"
                    type="file"
                    accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    onChange={(event) => {
                      const file = event.target.files?.[0];
                      event.target.value = "";
                      void uploadCentralFile(file);
                    }}
                  />
                  <div className="mt-2 grid grid-cols-[72px_minmax(0,1fr)] gap-x-2 gap-y-1 rounded border border-slate-200 bg-slate-50 p-2 text-[10px] font-bold">
                    <span className="text-slate-400">Status</span>
                    <span className={fileServerStatus?.state === "error" ? "text-red-600" : fileServerStatus?.enabled ? "text-emerald-600" : "text-slate-500"}>{fileServerStatus?.message ?? "Unavailable"}</span>
                    <span className="text-slate-400">Latest file</span>
                    <span className="truncate text-cj-navy" title={fileServerStatus?.latest_filename ?? undefined}>{fileServerStatus?.latest_filename ?? "-"}</span>
                    <span className="text-slate-400">Last sync</span>
                    <span className="text-cj-navy">{fileServerStatus?.last_synced_at ?? "-"}</span>
                    <span className="text-slate-400">Interval</span>
                    <span className="text-cj-navy">{Math.round((fileServerStatus?.interval_seconds ?? 1800) / 60)} minutes</span>
                  </div>
                  {fileServerStatus?.agent ? (() => {
                    const agent = fileServerStatus.agent;
                    const silentMinutes = minutesSince(agent.last_seen_at);
                    const isStale = silentMinutes !== null && silentMinutes > AGENT_STALE_MINUTES;
                    const isProblem = isStale || agent.status === "error";
                    return (
                      <div className={`mt-2 grid grid-cols-[72px_minmax(0,1fr)] gap-x-2 gap-y-1 rounded border p-2 text-[10px] font-bold ${isProblem ? "border-red-200 bg-red-50" : "border-slate-200 bg-slate-50"}`}>
                        <span className="text-slate-400">Agent</span>
                        <span className={`truncate ${isProblem ? "text-red-600" : "text-emerald-600"}`} title={agent.message}>
                          {isStale ? `No contact for ${Math.round(silentMinutes ?? 0)} minutes` : agent.status === "error" ? agent.message : `OK (${agent.status})`}
                        </span>
                        <span className="text-slate-400">Computer</span>
                        <span className="truncate text-cj-navy">{agent.hostname ?? "-"}{agent.ip_address ? ` | ${agent.ip_address}` : ""}</span>
                        <span className="text-slate-400">Last contact</span>
                        <span className="text-cj-navy">{agent.last_seen_at ?? "-"}</span>
                        <span className="text-slate-400">Last upload</span>
                        <span className="text-cj-navy">{agent.last_upload_at ?? "-"}</span>
                      </div>
                    );
                  })() : null}
                </section>

                <section className="flex items-center justify-between gap-3 border-t border-slate-100 px-4 py-3">
                  <h2 className="text-sm font-black text-cj-navy">Theme</h2>
                  <div className="flex rounded-md border border-slate-200 p-0.5" role="group" aria-label="Theme">
                    <button
                      aria-label="Light theme"
                      aria-pressed={theme === "light"}
                      className={`grid h-8 w-8 place-items-center rounded transition ${theme === "light" ? "bg-cj-blue text-white" : "text-slate-500 hover:text-cj-blue"}`}
                      title="Light"
                      type="button"
                      onClick={() => setTheme("light")}
                    >
                      <Sun className="h-4 w-4" />
                    </button>
                    <button
                      aria-label="Dark theme"
                      aria-pressed={theme === "dark"}
                      className={`grid h-8 w-8 place-items-center rounded transition ${theme === "dark" ? "bg-cj-blue text-white" : "text-slate-500 hover:text-cj-blue"}`}
                      title="Dark"
                      type="button"
                      onClick={() => setTheme("dark")}
                    >
                      <Moon className="h-4 w-4" />
                    </button>
                  </div>
                </section>

                <div className="border-t border-slate-100 px-4 py-2 text-[10px] font-bold text-slate-500">{uploadStatus}</div>
              </div>
            ) : null}
          </div>
          {isEditMode ? (
            <div className="relative">
              <button
                aria-label="Save layout and exit"
                className="grid h-9 w-9 place-items-center rounded-md border border-cj-blue bg-cj-blue text-white transition hover:border-cj-navy hover:bg-cj-navy disabled:cursor-wait disabled:opacity-60"
                disabled={isSavingEdit}
                title="Save and exit"
                type="button"
                onClick={() => {
                  setIsSavingEdit(true);
                  setSaveRequestId((current) => current + 1);
                }}
              >
                {isSavingEdit ? <LoaderCircle className="h-4 w-4 animate-spin" /> : <Save className="h-4 w-4" />}
              </button>
              <button
                aria-label="Discard changes"
                className="absolute -right-2 -top-2 grid h-5 w-5 place-items-center rounded-full border border-slate-200 bg-white text-slate-500 shadow-sm transition hover:border-red-300 hover:text-red-600 disabled:cursor-wait disabled:opacity-50"
                disabled={isSavingEdit || isCancellingEdit}
                title="Discard changes"
                type="button"
                onClick={() => {
                  setIsCancellingEdit(true);
                  setCancelRequestId((current) => current + 1);
                }}
              >
                {isCancellingEdit ? <LoaderCircle className="h-3 w-3 animate-spin" /> : <X className="h-3 w-3" />}
              </button>
            </div>
          ) : (
            <button
              aria-label="Enter edit mode"
              className="grid h-9 w-9 place-items-center rounded-md border border-slate-200 bg-white text-slate-600 transition hover:border-cj-blue hover:text-cj-blue"
              title="Edit"
              type="button"
              onClick={() => {
                if (hasEditAccess) setIsEditMode(true);
                else openPinPrompt("edit");
              }}
            >
              <Pencil className="h-4 w-4" />
            </button>
          )}
        </div>
      </header>

      {isPinPromptOpen ? (
        <div data-keep-settings-open className="fixed inset-0 z-[100] grid place-items-center bg-slate-950/35 px-4" role="dialog" aria-modal="true" aria-labelledby="edit-pin-title">
          <form
            className="relative w-full max-w-sm rounded-lg border border-slate-200 bg-white p-5 shadow-panel"
              onSubmit={(event) => {
                event.preventDefault();
                void submitEditPin();
            }}
          >
            <button
              aria-label="Close PIN dialog"
              className="absolute right-3 top-3 grid h-7 w-7 place-items-center rounded-full bg-red-500 text-white transition hover:bg-red-600"
              title="Close"
              type="button"
              onClick={closePinPrompt}
            >
              <X className="h-4 w-4" />
            </button>
            <div className="flex items-center gap-3 pr-8">
              <span className="grid h-10 w-10 place-items-center rounded-md bg-blue-50 text-cj-blue"><KeyRound className="h-5 w-5" /></span>
              <div>
                <h2 id="edit-pin-title" className="text-base font-black text-cj-navy">Enter Edit PIN</h2>
                <p className="text-[10px] font-bold text-slate-400">{pinPurpose === "edit" ? "Enter the 4-digit PIN to customize the workspace." : "Enter the 4-digit PIN to manage Excel files."}</p>
              </div>
            </div>
            <label className="mt-5 block text-[10px] font-black uppercase tracking-wide text-slate-500">
              PIN
              <input
                ref={pinInputRef}
                aria-label="Edit mode PIN"
                className="mt-1 h-11 w-full rounded-md border border-slate-200 bg-white px-3 text-center text-xl font-black tracking-[0.5em] text-cj-navy outline-none focus:border-cj-blue focus:ring-2 focus:ring-blue-100"
                inputMode="numeric"
                maxLength={4}
                pattern="[0-9]{4}"
                type="password"
                value={editPin}
                onChange={(event) => {
                  setPinError("");
                  setEditPin(event.target.value.replace(/\D/g, "").slice(0, 4));
                }}
              />
            </label>
            {pinError ? <p className="mt-2 text-center text-xs font-bold text-red-600">{pinError}</p> : null}
            <button className="mt-4 h-10 w-full rounded-md bg-cj-blue text-sm font-black text-white transition hover:bg-cj-navy disabled:cursor-wait disabled:opacity-60" disabled={isVerifyingPin || editPin.length !== 4} type="submit">{isVerifyingPin ? "Checking..." : pinPurpose === "edit" ? "Unlock Edit Mode" : "Unlock File Management"}</button>
            <p className="mt-4 border-t border-slate-100 pt-3 text-[10px] font-bold leading-relaxed text-slate-400">
              To change this PIN, edit <code className="rounded bg-slate-100 px-1 text-cj-navy">EDIT_MODE_PIN</code> in the server <code className="rounded bg-slate-100 px-1 text-cj-navy">.env</code>, then restart the backend.
            </p>
          </form>
        </div>
      ) : null}

      <BoxWorkspaceEditor
        cancelRequestId={cancelRequestId}
        editable={isEditMode}
        saveRequestId={saveRequestId}
        onCancelComplete={() => {
          setIsCancellingEdit(false);
          setIsEditMode(false);
        }}
        onSaveComplete={(saved) => {
          setIsSavingEdit(false);
          if (saved) setIsEditMode(false);
        }}
      />
    </main>
  );
}
