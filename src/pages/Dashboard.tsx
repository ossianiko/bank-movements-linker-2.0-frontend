import React, { useEffect, useRef, useState } from "react";
import { Card } from "../components/Card";
import { Button } from "../components/Button";
import { Input } from "../components/Input";
import { Table } from "../components/Table";
import { logout } from "../auth/oauth";
import {
  Elaborazione,
  ImportSection,
  ImportedFile,
  Erogazione,
  Ordinante,
  Promessa,
  createOrdinante,
  downloadImportedFile,
  listErogazioni,
  listElaborazioni,
  listImportedFiles,
  listOrdinanti,
  listPromesse,
  patchErogazione,
  runCommand,
  uploadImportFile
} from "../api/ordinantiApi";

type Tab = "ordinanti" | "promesse" | "erogazioni";
type ImportCommandAction = "import-erogazioni" | "import-promesse" | "import-ordinanti";
type ImportActionBySection = Record<ImportSection, ImportCommandAction>;
type ImportFileProgress = { faseImportazione: string; statoImportazione: string };
type ElaborazioneTableRow = {
  fase: string;
  operazione: string;
  inizio: string;
  fine: string;
  stato: string;
  errore: string;
};

const importActionBySection: ImportActionBySection = {
  erogazioni: "import-erogazioni",
  promesse: "import-promesse",
  ordinanti: "import-ordinanti"
};

const importSections: ImportSection[] = ["erogazioni", "promesse", "ordinanti"];
const defaultImportProgress: ImportFileProgress = { faseImportazione: "-", statoImportazione: "-" };
const importPhaseLabel = "Fase 1 - Importazione Excel Movimenti";
const erogazioniImportBufferMs = 2 * 60 * 1000;

const initialOrd = { nome: "", cognome: "", telefono: "", email: "", gruppoAppartenenza: "" };

function toTimestamp(iso: string | null | undefined): number {
  if (!iso) return 0;
  const ts = Date.parse(iso);
  return Number.isFinite(ts) ? ts : 0;
}

function toMovementTimestamp(value: string | null | undefined): number {
  const parsed = toTimestamp(value);
  if (parsed > 0) return parsed;
  if (!value) return 0;

  const datePart = String(value).trim().split(" ")[0];
  const match = datePart.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
  if (!match) return 0;

  const day = Number(match[1]);
  const month = Number(match[2]);
  const rawYear = Number(match[3]);
  const year = rawYear < 100 ? 2000 + rawYear : rawYear;
  const ts = Date.UTC(year, Math.max(0, month - 1), day);
  return Number.isFinite(ts) ? ts : 0;
}

function pickLatestElaborazione(items: Elaborazione[]): Elaborazione | null {
  if (items.length === 0) return null;
  return [...items].sort((a, b) => {
    const aTs = Math.max(toTimestamp(a.updatedAt), toTimestamp(a.createdAt));
    const bTs = Math.max(toTimestamp(b.updatedAt), toTimestamp(b.createdAt));
    return bTs - aTs;
  })[0];
}

function matchElaborazioneToImportedFile(
  file: ImportedFile,
  section: ImportSection,
  elaborazioni: Elaborazione[]
): Elaborazione | null {
  const byS3Key = elaborazioni.filter(
    (item) => item.importKind === section && item.importS3Key === file.key
  );
  const byFileName = elaborazioni.filter(
    (item) => item.importKind === section && item.importFileName === file.fileName
  );
  return pickLatestElaborazione(byS3Key) || pickLatestElaborazione(byFileName);
}

function resolveImportProgress(
  file: ImportedFile,
  section: ImportSection,
  elaborazioni: Elaborazione[]
): ImportFileProgress {
  const match = matchElaborazioneToImportedFile(file, section, elaborazioni);
  if (!match) return defaultImportProgress;
  return {
    faseImportazione: importPhaseLabel,
    statoImportazione: match.fase1ImportazioneExcelMovimenti?.statoOperazione || "-"
  };
}

function toCellValue(value: string | null | undefined): string {
  return value && String(value).trim().length > 0 ? String(value) : "-";
}

function toErrorValue(error: { code: string; message: string } | null | undefined): string {
  if (!error) return "-";
  return JSON.stringify(error);
}

function toElaborazioneTableRows(elaborazione: Elaborazione): ElaborazioneTableRow[] {
  return [
    {
      fase: "1",
      operazione: "Importazione Excel Movimenti",
      inizio: toCellValue(elaborazione.fase1ImportazioneExcelMovimenti?.dataOraInizio),
      fine: toCellValue(elaborazione.fase1ImportazioneExcelMovimenti?.dataOraFine),
      stato: toCellValue(elaborazione.fase1ImportazioneExcelMovimenti?.statoOperazione),
      errore: toErrorValue(elaborazione.fase1ImportazioneExcelMovimenti?.error)
    },
    {
      fase: "2",
      operazione: "Riconoscimento Ordinante",
      inizio: toCellValue(elaborazione.fase2RiconoscimentoOrdinante?.dataOraInizio),
      fine: toCellValue(elaborazione.fase2RiconoscimentoOrdinante?.dataOraFine),
      stato: toCellValue(elaborazione.fase2RiconoscimentoOrdinante?.statoOperazione),
      errore: toErrorValue(elaborazione.fase2RiconoscimentoOrdinante?.error)
    },
    {
      fase: "3",
      operazione: "Validazione Esito Riconoscimento",
      inizio: toCellValue(elaborazione.fase3ValidazioneEsitoRiconoscimento?.dataOraInizio),
      fine: toCellValue(elaborazione.fase3ValidazioneEsitoRiconoscimento?.dataOraFine),
      stato: toCellValue(elaborazione.fase3ValidazioneEsitoRiconoscimento?.statoOperazione),
      errore: toErrorValue(elaborazione.fase3ValidazioneEsitoRiconoscimento?.error)
    },
    {
      fase: "4",
      operazione: "Riconciliazione Erogazioni Promesse",
      inizio: toCellValue(elaborazione.fase4RiconciliazioneErogazioniPromesse?.dataOraInizio),
      fine: toCellValue(elaborazione.fase4RiconciliazioneErogazioniPromesse?.dataOraFine),
      stato: toCellValue(elaborazione.fase4RiconciliazioneErogazioniPromesse?.statoOperazione),
      errore: toErrorValue(elaborazione.fase4RiconciliazioneErogazioniPromesse?.error)
    },
    {
      fase: "5",
      operazione: "Notifica a Inadempienti",
      inizio: toCellValue(elaborazione.fase5NotificaInadempienti?.dataOraInizio),
      fine: toCellValue(elaborazione.fase5NotificaInadempienti?.dataOraFine),
      stato: toCellValue(elaborazione.fase5NotificaInadempienti?.statoOperazione),
      errore: toErrorValue(elaborazione.fase5NotificaInadempienti?.error)
    }
  ];
}

export function Dashboard() {
  const [tab, setTab] = useState<Tab>("ordinanti");
  const [itemsOrd, setItemsOrd] = useState<Ordinante[]>([]);
  const [itemsProm, setItemsProm] = useState<Promessa[]>([]);
  const [itemsErog, setItemsErog] = useState<Erogazione[]>([]);
  const [itemsErogUnfiltered, setItemsErogUnfiltered] = useState<Erogazione[]>([]);
  const [loading, setLoading] = useState(false);
  const [importing, setImporting] = useState(false);
  const [err, setErr] = useState<string | null>(null);
  const [pendingImportSection, setPendingImportSection] = useState<ImportSection | null>(null);
  const [downloadingFileKey, setDownloadingFileKey] = useState<string | null>(null);
  const [savingValidationFileKey, setSavingValidationFileKey] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [importPanelOpen, setImportPanelOpen] = useState<Record<ImportSection, boolean>>({
    erogazioni: false,
    promesse: false,
    ordinanti: false
  });
  const [importFilesLoading, setImportFilesLoading] = useState<Record<ImportSection, boolean>>({
    erogazioni: false,
    promesse: false,
    ordinanti: false
  });
  const [importFilesBySection, setImportFilesBySection] = useState<Record<ImportSection, ImportedFile[]>>({
    erogazioni: [],
    promesse: [],
    ordinanti: []
  });
  const [importProgressBySection, setImportProgressBySection] = useState<
    Record<ImportSection, Record<string, ImportFileProgress>>
  >({
    erogazioni: {},
    promesse: {},
    ordinanti: {}
  });
  const [importElaborazioniBySection, setImportElaborazioniBySection] = useState<
    Record<ImportSection, Record<string, Elaborazione | null>>
  >({
    erogazioni: {},
    promesse: {},
    ordinanti: {}
  });
  const [expandedElaborazioneBySection, setExpandedElaborazioneBySection] = useState<
    Record<ImportSection, string | null>
  >({
    erogazioni: null,
    promesse: null,
    ordinanti: null
  });
  const [expandedValidationBySection, setExpandedValidationBySection] = useState<
    Record<ImportSection, string | null>
  >({
    erogazioni: null,
    promesse: null,
    ordinanti: null
  });

  const [ordForm, setOrdForm] = useState(initialOrd);
  const [sapFilter, setSapFilter] = useState<string>("");
  const [statoFilter, setStatoFilter] = useState<string>("");

  async function reloadAll(overrides?: { sapFilter?: string; statoFilter?: string }) {
    setErr(null);
    setLoading(true);
    try {
      const sapToUse = overrides?.sapFilter ?? sapFilter;
      const statoToUse = overrides?.statoFilter ?? statoFilter;
      const hasFilters = sapToUse.trim().length > 0 || statoToUse.trim().length > 0;
      const erogazioniFilteredPromise = listErogazioni({
        sap: sapToUse || undefined,
        statoValidazioneSap: statoToUse || undefined
      });
      const erogazioniAllPromise = hasFilters ? listErogazioni() : erogazioniFilteredPromise;
      const [o, p, eFiltered, eAll] = await Promise.all([
        listOrdinanti(),
        listPromesse(),
        erogazioniFilteredPromise,
        erogazioniAllPromise
      ]);
      setItemsOrd(o);
      setItemsProm(p);
      setItemsErog(eFiltered);
      setItemsErogUnfiltered(eAll);
    } catch (e: any) {
      setErr(e?.message ?? "Errore caricamento");
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    reloadAll();
  }, []);

  async function onCreateOrdinante() {
    try {
      const created = await createOrdinante(ordForm);
      setItemsOrd((prev) => [created, ...prev]);
      setOrdForm(initialOrd);
    } catch (e: any) {
      setErr(e?.message ?? "Errore creazione ordinante");
    }
  }

  async function onPatchErog(
    idErogazione: string,
    action: "VALIDA" | "ASSOCIA_MANUALE" | "ESCLUDI",
    idPromessa?: string
  ) {
    try {
      await patchErogazione(idErogazione, action, idPromessa);
      await reloadAll();
    } catch (e: any) {
      setErr(e?.message ?? "Errore aggiornamento erogazione");
    }
  }

  function onAssociateManuale(idErogazione: string) {
    const idPromessa = window.prompt("Inserisci ID promessa");
    if (!idPromessa || idPromessa.trim().length === 0) return;
    void onPatchErog(idErogazione, "ASSOCIA_MANUALE", idPromessa.trim());
  }

  async function onSaveValidation(fileKey: string) {
    try {
      setErr(null);
      setSavingValidationFileKey(fileKey);
      await runCommand("conclude-validation");
      await Promise.all([reloadAll(), loadImportFiles("erogazioni")]);
    } catch (e: any) {
      setErr(e?.message ?? "Errore salvataggio validazione");
    } finally {
      setSavingValidationFileKey(null);
    }
  }

  async function loadImportFiles(
    section: ImportSection,
    sharedElaborazioni?: Elaborazione[],
    options?: { silent?: boolean }
  ) {
    const silent = Boolean(options?.silent);
    if (!silent) {
      setImportFilesLoading((prev) => ({ ...prev, [section]: true }));
    }
    try {
      const [items, elaborazioni] = await Promise.all([
        listImportedFiles(section),
        sharedElaborazioni ? Promise.resolve(sharedElaborazioni) : listElaborazioni()
      ]);
      setImportFilesBySection((prev) => ({ ...prev, [section]: items }));
      const progressByKey = items.reduce<Record<string, ImportFileProgress>>((acc, file) => {
        acc[file.key] = resolveImportProgress(file, section, elaborazioni);
        return acc;
      }, {});
      setImportProgressBySection((prev) => ({ ...prev, [section]: progressByKey }));
      const elaborazioniByKey = items.reduce<Record<string, Elaborazione | null>>((acc, file) => {
        acc[file.key] = matchElaborazioneToImportedFile(file, section, elaborazioni);
        return acc;
      }, {});
      setImportElaborazioniBySection((prev) => ({ ...prev, [section]: elaborazioniByKey }));
      setExpandedElaborazioneBySection((prev) => {
        const current = prev[section];
        if (!current) return prev;
        const stillExists = items.some((x) => x.key === current);
        if (stillExists) return prev;
        return { ...prev, [section]: null };
      });
      setExpandedValidationBySection((prev) => {
        const current = prev[section];
        if (!current) return prev;
        const stillExists = items.some((x) => x.key === current);
        if (stillExists) return prev;
        return { ...prev, [section]: null };
      });
    } catch (e: any) {
      setErr(e?.message ?? "Errore caricamento file importati");
    } finally {
      if (!silent) {
        setImportFilesLoading((prev) => ({ ...prev, [section]: false }));
      }
    }
  }

  useEffect(() => {
    const openSections = importSections.filter(
      (section) => section === "erogazioni" || importPanelOpen[section]
    );
    if (openSections.length === 0) return;

    let cancelled = false;
    let inFlight = false;
    const poll = async () => {
      if (inFlight) return;
      inFlight = true;
      try {
        const elaborazioni = await listElaborazioni();
        if (cancelled) return;
        await Promise.all(
          openSections.map((section) => loadImportFiles(section, elaborazioni, { silent: true }))
        );
      } catch (e: any) {
        if (!cancelled) setErr(e?.message ?? "Errore aggiornamento stato import");
      } finally {
        inFlight = false;
      }
    };

    void poll();
    const intervalId = window.setInterval(() => {
      void poll();
    }, 3000);

    return () => {
      cancelled = true;
      window.clearInterval(intervalId);
    };
  }, [importPanelOpen.promesse, importPanelOpen.ordinanti]);

  function toggleImportPanel(section: ImportSection) {
    setImportPanelOpen((prev) => {
      const nextOpen = !prev[section];
      return { ...prev, [section]: nextOpen };
    });
  }

  function requestExcelImport(section: ImportSection) {
    setErr(null);
    setPendingImportSection(section);
    if (!fileInputRef.current) return;
    fileInputRef.current.value = "";
    fileInputRef.current.click();
  }

  async function onExcelFileSelected(event: React.ChangeEvent<HTMLInputElement>) {
    const section = pendingImportSection;
    const file = event.target.files?.[0];
    setPendingImportSection(null);
    event.target.value = "";
    if (!file || !section) return;

    try {
      setErr(null);
      setImporting(true);
      const uploaded = await uploadImportFile(section, file);
      const action = importActionBySection[section];
      await runCommand(action, { s3Key: uploaded.key, fileName: uploaded.fileName });
      await loadImportFiles(section);
      await reloadAll();
    } catch (e: any) {
      setErr(e?.message ?? "Errore import Excel");
    } finally {
      setImporting(false);
    }
  }

  async function onDownloadImportedFile(file: ImportedFile) {
    try {
      setErr(null);
      setDownloadingFileKey(file.key);
      await downloadImportedFile(file.key, file.fileName);
    } catch (e: any) {
      setErr(e?.message ?? "Errore download file");
    } finally {
      setDownloadingFileKey(null);
    }
  }

  function formatImportedSize(size: number) {
    if (!Number.isFinite(size) || size <= 0) return "-";
    const kb = size / 1024;
    if (kb < 1024) return `${kb.toFixed(1)} KB`;
    return `${(kb / 1024).toFixed(2)} MB`;
  }

  function formatImportedDate(iso: string) {
    if (!iso) return "-";
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleString("it-IT");
  }

  const filteredOrd = itemsOrd;
  const filteredProm = itemsProm;
  const filteredErog = itemsErog;
  const erogazioniAssociateOrdinate = [...filteredErog]
    .filter((item) => item.sar === "Associata")
    .sort((a, b) => toMovementTimestamp(b.dataMovimento) - toMovementTimestamp(a.dataMovimento));
  const hasAnyErogFilter = sapFilter.trim().length > 0 || statoFilter.trim().length > 0;
  const ordinantiById = itemsOrd.reduce<Record<string, Ordinante>>((acc, item) => {
    acc[item.idOrdinante] = item;
    return acc;
  }, {});
  const promesseById = itemsProm.reduce<Record<string, Promessa>>((acc, item) => {
    acc[item.idPromessa] = item;
    return acc;
  }, {});

  function nominativoFromOrdinante(ordinante: Ordinante | undefined): string {
    if (!ordinante) return "-";
    return `${ordinante.nome} ${ordinante.cognome}`.trim() || "-";
  }

  function nominativoPromessa(promessa: Promessa): string {
    return nominativoFromOrdinante(ordinantiById[promessa.idOrdinante]);
  }

  function ordinanteErogazione(erogazione: Erogazione): string {
    const stato = erogazione.statoValidazioneSap;
    const isFase3Ready = stato === "Validato" || stato === "Associato manualmente";
    if (!isFase3Ready || !erogazione.idPromessa) return "-";
    const promessa = promesseById[erogazione.idPromessa];
    if (!promessa) return "-";
    return nominativoFromOrdinante(ordinantiById[promessa.idOrdinante]);
  }

  function ordinanteErogazioneValidazione(erogazione: Erogazione): string {
    if (!erogazione.idPromessa) return "-";
    const promessa = promesseById[erogazione.idPromessa];
    if (!promessa) return "-";
    return nominativoFromOrdinante(ordinantiById[promessa.idOrdinante]);
  }

  function clearErogFilters() {
    setSapFilter("");
    setStatoFilter("");
    void reloadAll({ sapFilter: "", statoFilter: "" });
  }

  function resolveImportTimeWindow(
    file: ImportedFile,
    elaborazione: Elaborazione | null
  ): { start: number; end: number } | null {
    const fase1 = elaborazione?.fase1ImportazioneExcelMovimenti;
    const fileTs = toTimestamp(file.lastModified);
    const startTs = toTimestamp(fase1?.dataOraInizio || elaborazione?.createdAt) || fileTs;
    const endTs =
      toTimestamp(fase1?.dataOraFine || elaborazione?.updatedAt || fase1?.dataOraInizio) || fileTs;
    if (!startTs || !endTs) return null;
    return { start: Math.min(startTs, endTs), end: Math.max(startTs, endTs) };
  }

  function listErogazioniDaValidarePerFile(
    file: ImportedFile,
    elaborazione: Elaborazione | null
  ): Erogazione[] {
    const timeWindow = resolveImportTimeWindow(file, elaborazione);
    if (!timeWindow) return [];
    const fromTs = timeWindow.start - erogazioniImportBufferMs;
    const toTs = timeWindow.end + erogazioniImportBufferMs;
    const sapPriority = (sap: Erogazione["sap"]): number => {
      if (sap === "Proposto") return 0;
      if (sap === "Associato") return 1;
      if (sap === "Escluso da associazione") return 2;
      return 3;
    };
    return itemsErogUnfiltered
      .filter((item) => item.statoValidazioneSap === "Da validare")
      .filter((item) => item.sar !== "Associata")
      .filter((item) => {
        const importedAtTs = toTimestamp(item.dataImportazione);
        return importedAtTs >= fromTs && importedAtTs <= toTs;
      })
      .sort((a, b) => {
        const bySap = sapPriority(a.sap) - sapPriority(b.sap);
        if (bySap !== 0) return bySap;
        return toTimestamp(b.dataImportazione) - toTimestamp(a.dataImportazione);
      });
  }

  function renderImportPanel(section: ImportSection) {
    const isFixedPanel = section === "erogazioni";
    if (!isFixedPanel && !importPanelOpen[section]) return null;
    const items = importFilesBySection[section] ?? [];
    const loadingFiles = importFilesLoading[section];
    const progressByKey = importProgressBySection[section] ?? {};
    const elaborazioniByKey = importElaborazioniBySection[section] ?? {};
    const showValidationColumn = section === "erogazioni";
    const headers = showValidationColumn
      ? [
          "Nome file",
          "Data importazione",
          "Dimensione",
          "Stato importazione file",
          "Elaborazione",
          "Validazione"
        ]
      : ["Nome file", "Data importazione", "Dimensione", "Fase importazione", "Stato importazione"];
    const colSpan = showValidationColumn ? 6 : 5;
    const panelTitle = section === "erogazioni" ? "Importazioni" : "File Excel importati";
    const newButtonLabel = section === "erogazioni" ? "Nuova" : "Nuova Importazione";
    return (
      <div className="mt-3 border border-slate-200 rounded-2xl p-3 bg-slate-50">
        <div className="flex items-center justify-between mb-3">
          <div className="text-sm font-semibold text-slate-700">{panelTitle}</div>
          <Button
            className="bg-indigo-700 hover:bg-indigo-600"
            onClick={() => requestExcelImport(section)}
            disabled={importing || loading}
          >
            {newButtonLabel}
          </Button>
        </div>
        <Table headers={headers}>
          {loadingFiles ? (
            <tr>
              <td className="px-3 py-2 text-slate-500" colSpan={colSpan}>
                Caricamento file...
              </td>
            </tr>
          ) : items.length === 0 ? (
            <tr>
              <td className="px-3 py-2 text-slate-500" colSpan={colSpan}>
                Nessun file importato.
              </td>
            </tr>
          ) : (
            items.map((file) => {
              const progress = progressByKey[file.key] ?? defaultImportProgress;
              const elaborazione = elaborazioniByKey[file.key] ?? null;
              const erogazioniDaValidare = showValidationColumn
                ? listErogazioniDaValidarePerFile(file, elaborazione)
                : [];
              const isElaborazioneExpanded =
                showValidationColumn && expandedElaborazioneBySection[section] === file.key;
              const isValidationExpanded =
                showValidationColumn && expandedValidationBySection[section] === file.key;
              return (
                <React.Fragment key={file.key}>
                  <tr>
                    <td className="px-3 py-2">
                      <button
                        className="underline text-slate-900 disabled:text-slate-400"
                        onClick={() => onDownloadImportedFile(file)}
                        disabled={downloadingFileKey === file.key}
                      >
                        {file.fileName}
                      </button>
                    </td>
                    <td className="px-3 py-2">{formatImportedDate(file.lastModified)}</td>
                    <td className="px-3 py-2">{formatImportedSize(file.size)}</td>
                    {!showValidationColumn ? <td className="px-3 py-2">{progress.faseImportazione}</td> : null}
                    <td className="px-3 py-2">{progress.statoImportazione}</td>
                    {showValidationColumn ? (
                      <td className="px-3 py-2">
                        <button
                          className="underline text-slate-900 disabled:text-slate-400"
                          onClick={() =>
                            setExpandedElaborazioneBySection((prev) => ({
                              ...prev,
                              [section]: prev[section] === file.key ? null : file.key
                            }))
                          }
                        >
                          Elaborazione
                        </button>
                      </td>
                    ) : null}
                    {showValidationColumn ? (
                      <td className="px-3 py-2">
                        <button
                          className="underline text-slate-900 disabled:text-slate-400"
                          onClick={() =>
                            setExpandedValidationBySection((prev) => ({
                              ...prev,
                              [section]: prev[section] === file.key ? null : file.key
                            }))
                          }
                        >
                          Validazione
                        </button>
                      </td>
                    ) : null}
                  </tr>
                  {showValidationColumn && isElaborazioneExpanded ? (
                    <tr>
                      <td className="px-3 py-2 bg-white" colSpan={colSpan}>
                        {elaborazione ? (
                          <div className="overflow-auto border border-slate-200 rounded-xl">
                            <table className="min-w-full text-xs">
                              <thead className="bg-slate-100">
                                <tr>
                                  <th className="text-left px-3 py-2 font-semibold text-slate-700">Fase</th>
                                  <th className="text-left px-3 py-2 font-semibold text-slate-700">Operazione</th>
                                  <th className="text-left px-3 py-2 font-semibold text-slate-700">Inizio</th>
                                  <th className="text-left px-3 py-2 font-semibold text-slate-700">Fine</th>
                                  <th className="text-left px-3 py-2 font-semibold text-slate-700">Stato</th>
                                  <th className="text-left px-3 py-2 font-semibold text-slate-700">Errore</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-200">
                                {toElaborazioneTableRows(elaborazione).map((row) => (
                                  <tr key={`${file.key}-${row.fase}`}>
                                    <td className="px-3 py-2">{row.fase}</td>
                                    <td className="px-3 py-2">{row.operazione}</td>
                                    <td className="px-3 py-2">{row.inizio}</td>
                                    <td className="px-3 py-2">{row.fine}</td>
                                    <td className="px-3 py-2">{row.stato}</td>
                                    <td className="px-3 py-2 break-words">{row.errore}</td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        ) : (
                          <div className="text-sm text-slate-500">Elaborazione non trovata.</div>
                        )}
                      </td>
                    </tr>
                  ) : null}
                  {showValidationColumn && isValidationExpanded ? (
                    <tr>
                      <td className="px-3 py-2 bg-white" colSpan={colSpan}>
                        <div className="space-y-3">
                          <Button
                            className="bg-slate-700"
                            onClick={() => onSaveValidation(file.key)}
                            disabled={savingValidationFileKey === file.key || importing || loading}
                          >
                            {savingValidationFileKey === file.key ? "Salvo..." : "Salva validazione"}
                          </Button>
                          {erogazioniDaValidare.length === 0 ? (
                            <div className="text-sm text-slate-500">Nessuna erogazione da validare per questo file.</div>
                          ) : (
                            <div className="overflow-auto border border-slate-200 rounded-xl">
                              <table className="min-w-full text-xs">
                                <thead className="bg-slate-100">
                                  <tr>
                                    <th className="text-left px-3 py-2 font-semibold text-slate-700">Ordinante</th>
                                    <th className="text-left px-3 py-2 font-semibold text-slate-700">Descrizione operazione</th>
                                    <th className="text-left px-3 py-2 font-semibold text-slate-700">Stato associazione promessa</th>
                                    <th className="text-left px-3 py-2 font-semibold text-slate-700">Stato validazione associazione</th>
                                    <th className="text-left px-3 py-2 font-semibold text-slate-700">Stato associazione riconciliazione</th>
                                    <th className="text-left px-3 py-2 font-semibold text-slate-700">Azioni</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-200">
                                  {erogazioniDaValidare.map((erogazione) => (
                                    <tr key={`${file.key}-${erogazione.idErogazione}`}>
                                      <td className="px-3 py-2">{ordinanteErogazioneValidazione(erogazione)}</td>
                                      <td className="px-3 py-2">{erogazione.descrizioneOperazione || "-"}</td>
                                      <td className="px-3 py-2">{erogazione.sap ?? "-"}</td>
                                      <td className="px-3 py-2">{erogazione.statoValidazioneSap ?? "-"}</td>
                                      <td className="px-3 py-2">{erogazione.sar}</td>
                                      <td className="px-3 py-2">
                                        <div className="flex flex-wrap gap-2">
                                          <button
                                            className="underline text-slate-900"
                                            onClick={() => onPatchErog(erogazione.idErogazione, "VALIDA")}
                                          >
                                            Valida
                                          </button>
                                          <button
                                            className="underline text-slate-900"
                                            onClick={() => onAssociateManuale(erogazione.idErogazione)}
                                          >
                                            Associa manuale
                                          </button>
                                          <button
                                            className="underline text-rose-700"
                                            onClick={() => onPatchErog(erogazione.idErogazione, "ESCLUDI")}
                                          >
                                            Escludi
                                          </button>
                                        </div>
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          )}
                        </div>
                      </td>
                    </tr>
                  ) : null}
                </React.Fragment>
              );
            })
          )}
        </Table>
      </div>
    );
  }

  return (
    <div className="min-h-screen p-6 max-w-7xl mx-auto space-y-6">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
        className="hidden"
        onChange={onExcelFileSelected}
      />

      <div className="flex items-center justify-between gap-3">
        <div>
          <div className="text-2xl font-bold">Admin Dashboard</div>
          <div className="text-slate-600 text-sm">Import, LLM, validazione SAP, riconciliazione e notifiche</div>
        </div>
      </div>

      {err ? <div className="bg-rose-50 border border-rose-200 text-rose-700 rounded-xl p-3">{err}</div> : null}

      <div className="flex items-center justify-between gap-3 flex-wrap">
        <div className="flex gap-2">
          <Button className={tab === "ordinanti" ? "bg-slate-900" : "bg-slate-600"} onClick={() => setTab("ordinanti")}>
            Ordinanti
          </Button>
          <Button className={tab === "promesse" ? "bg-slate-900" : "bg-slate-600"} onClick={() => setTab("promesse")}>
            Promesse
          </Button>
          <Button className={tab === "erogazioni" ? "bg-slate-900" : "bg-slate-600"} onClick={() => setTab("erogazioni")}>
            Erogazioni
          </Button>
        </div>
        <div className="flex gap-2 flex-wrap">
          <Button className="bg-slate-700" onClick={() => reloadAll()} disabled={loading || importing}>
            {loading ? "Carico..." : "Ricarica"}
          </Button>
          <Button className="bg-rose-600 hover:bg-rose-500" onClick={() => logout()}>
            Logout
          </Button>
        </div>
      </div>

      {tab === "ordinanti" ? (
        <Card title="Ordinanti">
          <div className="mt-4">
            <Table headers={["Nome", "Cognome", "Email", "Telefono", "Gruppo"]}>
              {filteredOrd.map((o) => (
                <tr key={o.idOrdinante}>
                  <td className="px-3 py-2">{o.nome}</td>
                  <td className="px-3 py-2">{o.cognome}</td>
                  <td className="px-3 py-2">{o.email}</td>
                  <td className="px-3 py-2">{o.telefono}</td>
                  <td className="px-3 py-2">{o.gruppoAppartenenza || "-"}</td>
                </tr>
              ))}
            </Table>
          </div>
        </Card>
      ) : null}

      {tab === "promesse" ? (
        <Card title="Promesse">
          <div className="flex justify-end">
            <Button className="bg-indigo-700 hover:bg-indigo-600" onClick={() => toggleImportPanel("promesse")} disabled={importing || loading}>
              Import Excel
            </Button>
          </div>
          {renderImportPanel("promesse")}
          <div className="mt-4">
            <Table
              headers={[
                "Nominativo",
                "Attiva",
                "Importo minimo mensile",
                "Periodicita in mesi",
                "Giorno del mese",
                "Tolleranza in giorni",
                "Notifiche Email",
                "Notifiche WhatsApp",
                "Note Teca",
                "Data compilazione modulo",
                "Pronto a contribuire",
                "Modalita pagamento",
                "Modalita notifiche",
                "Scelta attuale",
                "Quando penso di essere pronto",
                "Voglio colloquio chiarimento",
                "Voglio comunicare qualcosa",
                "Comprendo impegno volontario",
                "Consenso trattamento dati personali"
              ]}
            >
              {filteredProm.map((p) => (
                <tr key={p.idPromessa}>
                  <td className="px-3 py-2">{nominativoPromessa(p)}</td>
                  <td className="px-3 py-2">{p.attiva}</td>
                  <td className="px-3 py-2">{p.importo}</td>
                  <td className="px-3 py-2">{p.periodicitaMesi}</td>
                  <td className="px-3 py-2">{p.giornoDelMese}</td>
                  <td className="px-3 py-2">{p.tolleranzaGiorni}</td>
                  <td className="px-3 py-2">{p.contattoEmail}</td>
                  <td className="px-3 py-2">{p.contattoWhatsApp}</td>
                  <td className="px-3 py-2">{p.note || "-"}</td>
                  <td className="px-3 py-2 text-xs">{p.dataOraCompilazione || "-"}</td>
                  <td className="px-3 py-2">{p.prontoAContribuire || "-"}</td>
                  <td className="px-3 py-2">{p.modalitaPagamento || "-"}</td>
                  <td className="px-3 py-2">{p.modalitaAvvisoVersamenti || "-"}</td>
                  <td className="px-3 py-2">{p.sceltaAttuale || "-"}</td>
                  <td className="px-3 py-2">{p.quandoPensaDiEsserePronto || "-"}</td>
                  <td className="px-3 py-2">{p.vuoleColloquioChiarimento || "-"}</td>
                  <td className="px-3 py-2">{p.vuoleComunicareQualcosa || "-"}</td>
                  <td className="px-3 py-2">{p.consensoImpegnoVolontario || "-"}</td>
                  <td className="px-3 py-2">{p.consensoTrattamentoDati || "-"}</td>
                </tr>
              ))}
            </Table>
          </div>
        </Card>
      ) : null}

      {tab === "erogazioni" ? (
        <Card title="Erogazioni - validazione SAP">
          {renderImportPanel("erogazioni")}
          <div className="grid grid-cols-1 md:grid-cols-4 gap-2">
            <Input placeholder="Filtro SAP" value={sapFilter} onChange={(e) => setSapFilter(e.target.value)} />
            <Input
              placeholder="Filtro stato validazione"
              value={statoFilter}
              onChange={(e) => setStatoFilter(e.target.value)}
            />
            <Button
              className="h-10 self-end bg-slate-500 hover:bg-slate-400"
              onClick={() => clearErogFilters()}
              disabled={!hasAnyErogFilter}
            >
              Pulisci filtri
            </Button>
            <Button className="h-10 self-end" onClick={() => reloadAll()}>
              Applica filtri
            </Button>
          </div>
          <div className="mt-4">
            <Table
              headers={[
                "#",
                "Ordinante",
                "Data movimento",
                "Descrizione operazione",
                "Importo versato"
              ]}
            >
              {erogazioniAssociateOrdinate.map((e, index) => (
                <tr key={e.idErogazione}>
                  <td className="px-3 py-2">{index + 1}</td>
                  <td className="px-3 py-2">{ordinanteErogazione(e)}</td>
                  <td className="px-3 py-2">{e.dataMovimento}</td>
                  <td className="px-3 py-2">{e.descrizioneOperazione}</td>
                  <td className="px-3 py-2">{e.importo}</td>
                </tr>
              ))}
            </Table>
          </div>
        </Card>
      ) : null}
    </div>
  );
}
