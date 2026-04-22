import { useEffect, useMemo, useRef, useState } from "react";
import * as pdfjsLib from "pdfjs-dist";
import pdfWorker from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import * as XLSX from "xlsx";
import { createWorker, type Worker as TWorker } from "tesseract.js";

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

type ParserType = "nouris" | "gnv" | "balearia" | "fondoq" | "flynbeds" | "unknown";

interface QueuedFile {
  id: string;
  file: File;
  status: string;
  state: "pending" | "processing" | "done" | "err";
  type: ParserType;
}

interface ParsedData {
  nouris: string[];
  gnv: string[];
  balearia: string[];
  fondoq: string[];
  flynbeds: string[];
  _flyTotal?: number;
}

const COLORS: Record<ParserType, string> = {
  nouris: "var(--nouris)",
  gnv: "var(--gnv)",
  balearia: "var(--balearia)",
  fondoq: "var(--fondoq)",
  flynbeds: "var(--flynbeds)",
  unknown: "var(--muted)",
};
const CHIPCLASS: Record<ParserType, string> = {
  nouris: "cn",
  gnv: "cg",
  balearia: "cb",
  fondoq: "cf",
  flynbeds: "cfly",
  unknown: "",
};
const LABELS: Record<string, string> = {
  nouris: "Nouris El Bahr",
  gnv: "GNV",
  balearia: "Balearia",
  fondoq: "Fondoq / Air Algerie",
  flynbeds: "Flynbeds",
};
const COLS: Record<string, string[]> = {
  nouris: ["Date", "Nom", "Téléphone + Email", "Date aller", "Date retour", "Montant DZD", "N° booking"],
  gnv: ["Date", "Nom", "Email / Téléphone", "Date départ", "Date retour", "N° billet", "N° réservation", "Total DZD"],
  balearia: ["Date", "Tarif DZD", "Calcul (×6%)", "Nom", "Localisateur", "Téléphone / Email"],
  fondoq: ["Date", "Nom", "Montant DZD"],
  flynbeds: ["Date", "Nom / Label", "Montant DZD"],
};

const SOLDE_KEY = "smt_flynbeds_solde";
const DEFAULT_SOLDE = 1669236.02;

function todayStr(): string {
  const d = new Date();
  return `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")}/${d.getFullYear()}`;
}

function fmtSolde(n: number): string {
  return n
    .toLocaleString("fr-FR", { minimumFractionDigits: 2, maximumFractionDigits: 2 })
    .replace(/\u202f/g, " ");
}

function guessType(name: string): ParserType {
  const n = name.toLowerCase();
  if (n.endsWith(".xlsx") || n.endsWith(".xls") || n.includes("flight") || n.includes("flynbeds")) return "flynbeds";
  if (/^booking[_.\-]/i.test(n) || n.includes("nouris")) return "nouris";
  if (/^gn[-_.\d]/i.test(n)) return "gnv";
  if (n.startsWith("bono-") || n.includes("balearia") || /\bdr[a-z0-9]{4,}\b/i.test(n)) return "balearia";
  if (/^fnd/i.test(n) || n.includes("fondoq") || n.includes("foundoq") || n.includes("foundog")) return "fondoq";
  return "unknown";
}

function detectFromText(text: string, name: string): ParserType {
  const t = text.toLowerCase();
  if (t.includes("nouriselbahrferries") || (t.includes("booking id") && t.includes("passenger name"))) return "nouris";
  if (t.includes("grandi navi veloci") || t.includes("numéro du billet") || t.includes("gnv")) return "gnv";
  if (t.includes("balearia") || t.includes("localisateur") || t.includes("votre localisateur")) return "balearia";
  if (t.includes("foundoq") || t.includes("fondoq") || t.includes("booking ref")) return "fondoq";
  return guessType(name);
}

async function pdfToText(file: File): Promise<string> {
  const ab = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: ab }).promise;
  let text = "";
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const ct = await page.getTextContent();
    text += ct.items.map((i: any) => i.str).join(" ") + "\n";
  }
  return text;
}

async function pdfToLines(file: File): Promise<string> {
  const ab = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: ab }).promise;
  const allLines: string[] = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const ct = await page.getTextContent();
    const byY: Record<number, { x: number; str: string }[]> = {};
    ct.items.forEach((item: any) => {
      const y = Math.round(item.transform[5] / 3) * 3;
      if (!byY[y]) byY[y] = [];
      byY[y].push({ x: item.transform[4], str: item.str });
    });
    Object.keys(byY)
      .sort((a, b) => Number(b) - Number(a))
      .forEach((y) => {
        const line = byY[Number(y)]
          .sort((a, b) => a.x - b.x)
          .map((i) => i.str)
          .join(" ")
          .replace(/\s+/g, " ")
          .trim();
        if (line) allLines.push(line);
      });
    allLines.push("---PAGE---");
  }
  return allLines.join("\n");
}

async function pdfPagesToImages(file: File, scale = 2.5): Promise<HTMLCanvasElement[]> {
  const ab = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: ab }).promise;
  const out: HTMLCanvasElement[] = [];
  const maxP = Math.min(pdf.numPages, 2);
  for (let p = 1; p <= maxP; p++) {
    const page = await pdf.getPage(p);
    const vp = page.getViewport({ scale });
    const canvas = document.createElement("canvas");
    canvas.width = vp.width;
    canvas.height = vp.height;
    const ctx = canvas.getContext("2d")!;
    await page.render({ canvasContext: ctx, viewport: vp, canvas } as any).promise;
    out.push(canvas);
  }
  return out;
}

// ── NOURIS PARSER ────────────────────────────────────────────────────────────
// A Date | B Nom | C Tél+Email (blank) | D Date aller | E Date retour | F Montant | G N° booking
function parseNouris(text: string, _lines: string): string[] {
  const today = todayStr();
  const bookingId =
    (text.match(/Booking ID\s*(\d{5,7})/i) || text.match(/\b(\d{6})\b\s+Password/i))?.[1] || "";

  // Name: pdf.js returns items in column order ("Passenger name Passenger name Vehicle Register Number ... AMAR ALMAS AMAR ALMAS BS313XD"),
  // so we scan the WHOLE document for the first all-uppercase 2-word combo not in our stoplist.
  let name = "";
  const NSTOP = new Set([
    "SAMA","MANAR","TRAVEL","BOOKING","ID","BOARDING","CARD","VEHICLE","VEHICLES","REGISTER",
    "NUMBER","PASSENGER","PASSENGERS","NAME","VESSEL","PRODUCT","BASIC","CABIN","FEES","PORT",
    "FUEL","PAYMENT","DETAILS","LEAD","CONFIRMATION","DEAR","CUSTOMER","ITINERARY","JOURNEY",
    "DATE","DEPARTURE","ARRIVAL","CHECK","INFO","HEADER","ALGIERS","MARSEILLE","DZD","ADULT",
    "CRACOVIA","HAUT","LONG","MALE","FEMALE","CATEGORY","PASSWORD","SECURITY","CODE","BED",
    "BATHROOM","PRIVET","CONFIRMED","MARSEILE","NOURIS","BAHR","FERRIES","EL","WITH","FOR",
    "AND","THE","SECTION","TOTAL","PAID","AMOUNT","REF","BOOK","SEAT",
  ]);
  const upPairs = Array.from(text.matchAll(/\b([A-Z]{2,}(?:[\-'][A-Z]+)?)\s+([A-Z]{2,}(?:[\-'][A-Z]+)?)\b/g));
  for (const m of upPairs) {
    const a = m[1];
    const b = m[2];
    if (NSTOP.has(a) || NSTOP.has(b)) continue;
    if (/\d/.test(a) || /\d/.test(b)) continue; // skip BS313XD etc.
    name = `${a} ${b}`;
    break;
  }

  // Journey dates: collect all "Date 23.04.2026" or "Date 23/04/2026" (capital D, then digits — excludes "Date issued ...")
  // Then dedupe to first 2 unique journey dates.
  const dateRe = /\bDate\s+(\d{1,2})[.\/\-\s](\d{1,2})[.\/\-\s](\d{4})\b/g;
  const seen = new Set<string>();
  const journeyDates: string[] = [];
  let dm: RegExpExecArray | null;
  while ((dm = dateRe.exec(text)) !== null) {
    const k = `${dm[1].padStart(2, "0")}/${dm[2].padStart(2, "0")}/${dm[3]}`;
    if (!seen.has(k)) {
      seen.add(k);
      journeyDates.push(k);
    }
  }
  // Fallback: also accept "Journey N\s*Date X.X.X" in case "Date" prefix is dropped by pdf.js.
  if (journeyDates.length < 2) {
    const chunks = text.split(/Journey\s+\d+/i).slice(1);
    for (const ch of chunks) {
      const m = ch.match(/(\d{1,2})[.\/\-](\d{1,2})[.\/\-](\d{4})/);
      if (m) {
        const k = `${m[1].padStart(2, "0")}/${m[2].padStart(2, "0")}/${m[3]}`;
        if (!seen.has(k)) {
          seen.add(k);
          journeyDates.push(k);
        }
      }
    }
  }
  const dAller = journeyDates[0] || "";
  const dRetour = journeyDates[1] || "/";

  // Booking total
  let amount = "";
  const tm =
    text.match(/Booking\s*total[^\d]{0,40}?([\d]{1,3}(?:,\d{3})*(?:\.\d{1,2})?)\s*DZD/i) ||
    text.match(/Booking\s*total[^\d]{0,40}?([\d]{1,3}(?:,\d{3})*(?:\.\d{1,2})?)/i);
  if (tm) {
    amount = tm[1].replace(/,/g, "").replace(/\.00$/, "");
  }

  if (!bookingId && !name) return [];
  return [[today, name, "", dAller, dRetour, amount, bookingId].join("\t")];
}

// ── GNV PARSER ───────────────────────────────────────────────────────────────
const MO_FR: Record<string, string> = {
  janvier: "01", février: "02", fevrier: "02", mars: "03", avril: "04", mai: "05",
  juin: "06", juillet: "07", août: "08", aout: "08", septembre: "09",
  octobre: "10", novembre: "11", décembre: "12", decembre: "12",
};

function parseGNV(text: string): string[] {
  const today = todayStr();
  const g = (re: RegExp) => {
    const m = text.match(re);
    return m ? (m[1] || "").trim() : "";
  };
  const name = g(/([A-Z]{2,}\s+[A-Z]{2,})\s+Email\s*:/i);
  const email = g(/Email\s*:\s*([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,})/i);
  const phone = g(/Téléphone\s*:\s*([+\d][\d\s]{7,})(?=\s+(?:DATE|N\s+PASS|1\s+adult|TARIF|[A-Z]{3}|Agence))/i).replace(/\s+/g, "");
  const ticketN = g(/(GN-\d{6,})/i);
  const resN = g(/N\s*réservation\s+(\d{8,})/i) || g(/réservation\s*\n?\s*(\d{9,})/i);
  let depDate = "";
  const dm = text.match(
    /(\d{1,2})\s+(janvier|février|fevrier|mars|avril|mai|juin|juillet|août|aout|septembre|octobre|novembre|décembre|decembre)[,\s]+(\d{4})/i,
  );
  if (dm) {
    const mo = MO_FR[dm[2].toLowerCase()] || "??";
    depDate = `${String(dm[1]).padStart(2, "0")}/${mo}/${dm[3]}`;
  }
  const totalDZD = g(/TOTALE?\s+DZD\s+([\d\s,\.]+)/i).replace(/\s/g, "").replace(/\.00$/, "").replace(/,00$/, "");
  return [[today, name, `${email} - Téléphone: ${phone}`, depDate, "/", ticketN, resN, totalDZD].join("\t")];
}

// ── BALEARIA PARSER (OCR) ────────────────────────────────────────────────────
// A Date | B Tarif DZD | C Calcul(×6%) | D Nom | E Localisateur | F Tél/Email
function parseBalearia(ocrText: string, fileName: string): string[] {
  const today = todayStr();
  const t = ocrText.replace(/\r/g, "");

  // Locator: extract from filename (most reliable) — e.g. "bono-DRPFG27.pdf" → "DRPFG27"
  let locator = "";
  const fileLoc = fileName.match(/bono[-_\s]+([A-Z0-9]{5,10})/i);
  if (fileLoc) {
    locator = fileLoc[1].toUpperCase();
  } else {
    const locM =
      t.match(/Votre\s+localisateur\s*[\r\n :]+([A-Z0-9]{5,10})/i) ||
      t.match(/\b(DR[A-Z0-9]{4,8})\b/);
    if (locM) locator = locM[1].trim().toUpperCase();
  }

  // Name from "Adulte PRENOM NOM <document...>" line. Take the first 2 uppercase tokens.
  let fullName = "";
  const adM = t.match(/Adulte\s+([A-ZÀ-ÿ][A-ZÀ-ÿ' \-]{2,80}?)\s+\d/);
  if (adM) {
    fullName = adM[1].trim().replace(/\s+/g, " ").split(" ").slice(0, 2).join(" ");
  }
  if (!fullName) {
    // Fallback: any 2 consecutive uppercase tokens of length≥3 not in a stoplist.
    const stop = new Set(["NOM", "PRENOM", "PRÉNOM", "DOCUMENT", "NATIONALITÉ", "NATIONALITE", "SEXE", "STATUT", "TYPE", "BALEARIA", "DZD", "ALGER", "BARCELONE", "VALENCIA", "ORAN", "ROSALIND", "FRANKLIN", "FERRY", "TOTAL", "SAMA", "MANAR", "TRAVEL", "AGENCE", "CACHET", "VOTRE", "TARIF", "PRIX", "DATE"]);
    const all = Array.from(t.matchAll(/\b([A-ZÀ-ÿ][A-ZÀ-ÿ'\-]{2,})\b/g)).map((m) => m[1]);
    for (let i = 0; i < all.length - 1; i++) {
      if (!stop.has(all[i]) && !stop.has(all[i + 1])) {
        fullName = `${all[i]} ${all[i + 1]}`;
        break;
      }
    }
  }

  // Phone — search by international prefix (handles OCR misreads of "Téléphone")
  // Algeria 213, France 33, Spain 34, Italy 39, Morocco 212, Tunisia 216, UK 44, etc.
  let phone = "";
  const phoneRe = /(\+|00)\s*(213|33|34|39|212|216|44|49|31|32|41|351)[\s\d\-]{6,16}/g;
  const phoneCandidates = Array.from(t.matchAll(phoneRe))
    .map((m) => m[0].replace(/[\s\-]/g, ""))
    .filter((p) => p.length >= 10 && p.length <= 18);
  if (phoneCandidates.length) phone = phoneCandidates[0];

  // Email — clean OCR slop around "@" then grab first non-agency email
  let email = "";
  const cleaned = t.replace(/\s*@\s*/g, "@").replace(/[‚„'‘’`]/g, "");
  const allEmails = Array.from(
    cleaned.matchAll(/([a-zA-Z0-9._%+\-]{2,}@[a-zA-Z0-9.\-]{2,}\.[a-zA-Z]{2,})/g),
  ).map((m) => m[1]);
  email = allEmails.find((e) => !/sama|manar|travel|agence/i.test(e)) || allEmails[0] || "";

  // Prix line looks like: "16.500 DZD 0 DZD 0 DZD 20 DZD 16.520 DZD"
  // Tarif (B column) = LAST DZD value (Prix total). Calc (C column) = FIRST DZD value × 6%.
  const dzdMatches = Array.from(
    t.matchAll(/([\d]{1,3}(?:[.\s]\d{3})+|\d{2,7})\s*DZD/gi),
  )
    .map((m) => parseInt(m[1].replace(/[.\s]/g, ""), 10))
    .filter((v) => !isNaN(v));

  // Filter implausible values (small line items)
  const bigVals = dzdMatches.filter((v) => v >= 1000);
  let prixTotal = 0;
  let baseTarif = 0;
  if (bigVals.length >= 2) {
    baseTarif = bigVals[0];
    prixTotal = bigVals[bigVals.length - 1];
  } else if (bigVals.length === 1) {
    baseTarif = bigVals[0];
    prixTotal = bigVals[0];
  }

  let calcStr = "";
  if (baseTarif) {
    const c = Math.round(baseTarif * 6) / 100; // tarif * 0.06, 2 decimals
    calcStr = (Number.isInteger(c) ? String(c) : c.toFixed(2).replace(/\.?0+$/, "")).replace(".", ",");
  }

  const phoneEmail = [phone, email ? `E-mail: ${email}` : ""].filter(Boolean).join(" ");

  if (!locator && !fullName && !prixTotal) return [];
  return [[today, prixTotal || "", calcStr, fullName, locator, phoneEmail].join("\t")];
}

// ── FONDOQ PARSER (OCR) ──────────────────────────────────────────────────────
// A Date | B Nom | C Montant DZD (blank if not detected)
function parseFondoq(ocrText: string): string[] {
  const today = todayStr();
  const t = ocrText.replace(/\r/g, "");

  // Name: "FULL NAME AHMED OUAHEB" then "DATE OF BIRTH ..."
  let name = "";
  const fnMatch =
    t.match(/FULL\s*NAME\s*[:\-]?\s*([A-Z][A-Z'\-]+(?:\s+[A-Z][A-Z'\-]+)+?)\s*(?:DATE\s*OF\s*BIRTH|PASSPORT|TICKET|\n)/i) ||
    t.match(/PASSENGERS\s*DETAILS[\s\S]{0,80}?\n\s*([A-Z][A-Z'\-]+\s+[A-Z][A-Z'\-]+)/i);
  if (fnMatch) name = fnMatch[1].trim().replace(/\s+/g, " ");

  // Amount (often not present in Foundoq PDFs — leave blank if not found)
  let amount = "";
  const priceMatch =
    t.match(/(?:TOTAL|PRICE|AMOUNT|FARE|TARIF)[\s:]*([\d\s,\.]+)\s*(?:DZD|DA)/i) ||
    t.match(/(?:DZD|DA)\s*([\d]{4,7})/i);
  if (priceMatch) {
    const cleaned = priceMatch[1].replace(/[\s,]/g, "").replace(/\.00$/, "");
    if (/^\d{4,7}$/.test(cleaned)) amount = cleaned;
  }

  if (!name && !amount) return [];
  return [[today, name, amount].join("\t")];
}

// ── FLYNBEDS XLSX ────────────────────────────────────────────────────────────
async function parseFlynbeds(file: File, solde: number): Promise<{ rows: string[]; total: number }> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
  const today = todayStr();
  const out: string[] = [];
  let totalCost = 0;

  let start = 1;
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (row && row.some((c: any) => String(c || "").toLowerCase().includes("passager"))) {
      start = i + 1;
      break;
    }
  }
  for (let i = start; i < rows.length; i++) {
    const row = rows[i];
    if (!row || !row[4]) continue;
    const rawName = String(row[4] || "").trim();
    if (!rawName || rawName.toLowerCase().includes("passager")) continue;
    const total = parseFloat(String(row[14] || "0").replace(/[^\d.]/g, "")) || 0;
    if (!total) continue;
    totalCost += total;
    out.push([today, rawName, total].join("\t"));
  }
  const newAvoir = solde - totalCost;
  out.push([today, "NOUVEL AVOIR", fmtSolde(newAvoir)].join("\t"));
  return { rows: out, total: totalCost };
}

// ── COMPONENT ────────────────────────────────────────────────────────────────
export default function App() {
  const [files, setFiles] = useState<QueuedFile[]>([]);
  const [parsed, setParsed] = useState<ParsedData>({ nouris: [], gnv: [], balearia: [], fondoq: [], flynbeds: [] });
  const [solde, setSolde] = useState<number>(() => {
    const v = localStorage.getItem(SOLDE_KEY);
    if (v) {
      const n = parseFloat(v);
      if (!isNaN(n)) return n;
    }
    return DEFAULT_SOLDE;
  });
  const [soldeInput, setSoldeInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [toast, setToast] = useState<string | null>(null);
  const tesseractRef = useRef<TWorker | null>(null);

  useEffect(() => {
    localStorage.setItem(SOLDE_KEY, String(solde));
  }, [solde]);

  useEffect(() => {
    return () => {
      tesseractRef.current?.terminate();
    };
  }, []);

  async function getOcrWorker(): Promise<TWorker> {
    if (!tesseractRef.current) {
      tesseractRef.current = await createWorker(["fra", "eng"]);
    }
    return tesseractRef.current;
  }

  function showToast(msg: string) {
    setToast(msg);
    setTimeout(() => setToast(null), 2500);
  }

  function addFiles(arr: File[]) {
    setFiles((prev) => {
      const next = [...prev];
      arr.forEach((f) => {
        const ext = f.name.toLowerCase().split(".").pop() || "";
        if (!["pdf", "xlsx", "xls"].includes(ext)) return;
        if (next.find((x) => x.file.name === f.name && x.file.size === f.size)) return;
        next.push({
          id: Math.random().toString(36).slice(2),
          file: f,
          status: "en attente",
          state: "pending",
          type: guessType(f.name),
        });
      });
      return next;
    });
  }

  function removeFile(id: string) {
    setFiles((prev) => prev.filter((f) => f.id !== id));
  }

  function clearAll() {
    setFiles([]);
    setParsed({ nouris: [], gnv: [], balearia: [], fondoq: [], flynbeds: [] });
  }

  function setItem(id: string, patch: Partial<QueuedFile>) {
    setFiles((prev) => prev.map((f) => (f.id === id ? { ...f, ...patch } : f)));
  }

  async function parseAll() {
    setBusy(true);
    const newData: ParsedData = { nouris: [], gnv: [], balearia: [], fondoq: [], flynbeds: [] };
    let flyTotal = 0;

    for (const item of files) {
      const { id, file } = item;
      setItem(id, { state: "processing", status: "lecture..." });
      try {
        const ext = file.name.toLowerCase().split(".").pop() || "";

        if (ext === "xlsx" || ext === "xls") {
          const { rows, total } = await parseFlynbeds(file, solde);
          newData.flynbeds = newData.flynbeds.concat(rows);
          flyTotal += total;
          setItem(id, { state: "done", status: `✓ ${rows.length - 1} passager(s) — FLYNBEDS`, type: "flynbeds" });
          continue;
        }

        // PDF: extract text first for type detection
        const flat = await pdfToText(file);
        const detected = detectFromText(flat, file.name);

        if (detected === "nouris") {
          const lines = await pdfToLines(file);
          const rows = parseNouris(flat, lines);
          if (rows.length) {
            newData.nouris = newData.nouris.concat(rows);
            setItem(id, { state: "done", status: `✓ NOURIS`, type: "nouris" });
          } else {
            setItem(id, { state: "err", status: "⚠ aucune donnée", type: "nouris" });
          }
        } else if (detected === "gnv") {
          const rows = parseGNV(flat);
          if (rows.length) {
            newData.gnv = newData.gnv.concat(rows);
            setItem(id, { state: "done", status: `✓ GNV`, type: "gnv" });
          } else {
            setItem(id, { state: "err", status: "⚠ aucune donnée", type: "gnv" });
          }
        } else if (detected === "balearia" || detected === "fondoq") {
          // Image PDFs — OCR
          setItem(id, { state: "processing", status: "OCR (peut prendre quelques secondes)...", type: detected });
          const canvases = await pdfPagesToImages(file, 2.5);
          const worker = await getOcrWorker();
          let ocrAll = "";
          for (const c of canvases) {
            const { data } = await worker.recognize(c);
            ocrAll += data.text + "\n";
          }
          const rows = detected === "balearia" ? parseBalearia(ocrAll, file.name) : parseFondoq(ocrAll);
          if (rows.length) {
            (newData as any)[detected] = (newData as any)[detected].concat(rows);
            setItem(id, { state: "done", status: `✓ ${detected.toUpperCase()}`, type: detected });
          } else {
            setItem(id, { state: "err", status: "⚠ OCR n'a rien trouvé", type: detected });
          }
        } else {
          setItem(id, { state: "err", status: "✗ type non reconnu", type: "unknown" });
        }
      } catch (err: any) {
        console.error(err);
        setItem(id, { state: "err", status: `✗ ${(err?.message || String(err)).slice(0, 60)}` });
      }
    }

    if (newData.flynbeds.length) newData._flyTotal = flyTotal;
    setParsed(newData);
    setBusy(false);
  }

  function updateSolde() {
    const v = parseFloat(soldeInput.replace(/\s/g, "").replace(",", "."));
    if (isNaN(v)) {
      showToast("❌ Valeur invalide");
      return;
    }
    setSolde(v);
    setSoldeInput("");
    showToast("✓ Solde mis à jour");
  }

  function copyText(text: string, btn: HTMLButtonElement) {
    navigator.clipboard
      .writeText(text)
      .then(() => {
        const old = btn.textContent;
        btn.textContent = "✓ Copié!";
        btn.classList.add("ok");
        showToast("✓ Copié !");
        setTimeout(() => {
          btn.textContent = old;
          btn.classList.remove("ok");
        }, 2000);
      })
      .catch(() => {
        const ta = document.createElement("textarea");
        ta.value = text;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        document.body.removeChild(ta);
        showToast("✓ Copié !");
      });
  }

  const allText = useMemo(() => {
    const types: (keyof ParsedData)[] = ["nouris", "gnv", "balearia", "fondoq", "flynbeds"];
    return types.flatMap((t) => (parsed[t] as string[]) || []).join("\n");
  }, [parsed]);
  const totalLines = useMemo(() => {
    const types: (keyof ParsedData)[] = ["nouris", "gnv", "balearia", "fondoq", "flynbeds"];
    return types.reduce((a, t) => a + ((parsed[t] as string[]) || []).length, 0);
  }, [parsed]);

  const hasResults = totalLines > 0;
  const types: ParserType[] = ["nouris", "gnv", "balearia", "fondoq", "flynbeds"];

  return (
    <>
      <header className="bp-header">
        <div>
          <div className="bp-logo">
            SAMA MANAR <em>TRAVEL</em>
          </div>
          <div className="bp-logo-sub">booking parser</div>
        </div>
        <div className="bp-chips">
          <span className="bp-chip cn">NOURIS</span>
          <span className="bp-chip cg">GNV</span>
          <span className="bp-chip cb">BALEARIA</span>
          <span className="bp-chip cf">FONDOQ</span>
          <span className="bp-chip cfly">FLYNBEDS</span>
        </div>
      </header>

      <main className="bp-main">
        <div className="solde-widget">
          <div className="solde-info">
            <div className="solde-label">Solde Flynbeds</div>
            <div className="solde-val">{fmtSolde(solde)} DZD</div>
          </div>
          <div className="solde-edit">
            <input
              className="solde-input"
              type="text"
              placeholder="Nouveau solde..."
              value={soldeInput}
              onChange={(e) => setSoldeInput(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && updateSolde()}
            />
            <button className="sbtn" onClick={updateSolde}>
              Mettre à jour
            </button>
          </div>
        </div>

        <label
          className="dropzone"
          onDragOver={(e) => {
            e.preventDefault();
            (e.currentTarget as HTMLElement).classList.add("over");
          }}
          onDragLeave={(e) => (e.currentTarget as HTMLElement).classList.remove("over")}
          onDrop={(e) => {
            e.preventDefault();
            (e.currentTarget as HTMLElement).classList.remove("over");
            addFiles(Array.from(e.dataTransfer.files));
          }}
        >
          <input
            type="file"
            multiple
            accept=".pdf,.xlsx,.xls"
            onChange={(e) => {
              addFiles(Array.from(e.target.files || []));
              e.currentTarget.value = "";
            }}
          />
          <span className="dz-icon">📂</span>
          <div className="dz-title">Déposer les fichiers ici</div>
          <div className="dz-sub">PDF · XLSX (Flynbeds) — 100% gratuit, traitement local</div>
          <div className="dz-chips">
            <span className="bp-chip cn">Nouris</span>
            <span className="bp-chip cg">GNV</span>
            <span className="bp-chip cb">Balearia (OCR)</span>
            <span className="bp-chip cf">Fondoq (OCR)</span>
            <span className="bp-chip cfly">Flynbeds XLSX</span>
          </div>
        </label>

        {files.length > 0 && (
          <div className="queue">
            {files.map((f) => {
              const co = COLORS[f.type] || "var(--muted)";
              return (
                <div key={f.id} className={`fitem ${f.state}`}>
                  <span className="fi-icon">{/\.xlsx?$/i.test(f.file.name) ? "📊" : "📄"}</span>
                  <span className="fi-name">{f.file.name}</span>
                  <span
                    className={`fi-type bp-chip ${CHIPCLASS[f.type]}`}
                    style={{ borderColor: co, color: co }}
                  >
                    {f.type.toUpperCase()}
                  </span>
                  <span className="fi-status">
                    {f.state === "processing" && <span className="spin" />}
                    {f.status}
                  </span>
                  <button className="fi-rm" onClick={() => removeFile(f.id)}>
                    ✕
                  </button>
                </div>
              );
            })}
          </div>
        )}

        {files.length > 0 && (
          <div className="controls">
            <button className="btn btn-p" disabled={busy} onClick={parseAll}>
              {busy ? (
                <>
                  <span className="spin" /> Extraction...
                </>
              ) : (
                <>⚡ Extraire les données</>
              )}
            </button>
            <button className="btn btn-g" onClick={clearAll}>
              ✕ Tout effacer
            </button>
          </div>
        )}

        {hasResults && (
          <div className="results">
            <div className="all-bar">
              <div className="all-info">
                <div className="all-title">📋 Copier tout pour Google Sheets</div>
                <div className="all-sub">{totalLines} ligne(s) · Ctrl+Shift+V pour coller dans Sheets</div>
              </div>
              <button className="cpbtn" onClick={(e) => copyText(allText, e.currentTarget)}>
                Copier tout
              </button>
            </div>

            {types.map((type) => {
              const rows = (parsed as any)[type] as string[];
              if (!rows || !rows.length) return null;
              const cols = COLS[type] || [];
              const co = COLORS[type];
              return (
                <div className="rblock" key={type}>
                  <div className="rb-head">
                    <span className="rb-dot" style={{ background: co }} />
                    <span className="rb-title">{LABELS[type]}</span>
                    <span className="rb-cnt">{rows.length} ligne(s)</span>
                    <span className="rb-sp" />
                    <button className="cpbtn" onClick={(e) => copyText(rows.join("\n"), e.currentTarget)}>
                      📋 Copier
                    </button>
                  </div>
                  {cols.length > 0 && (
                    <div className="colhint">
                      <div className="colhint-t">Colonnes</div>
                      <div className="colpills">
                        {cols.map((c, i) => (
                          <span className="cp" key={i}>
                            <span>{String.fromCharCode(65 + i)} </span>
                            {c}
                          </span>
                        ))}
                      </div>
                    </div>
                  )}
                  {type === "flynbeds" && parsed._flyTotal !== undefined && (
                    <div className="avoir-box">
                      <div>
                        <div className="avoir-label">NOUVEL AVOIR FLYNBEDS</div>
                        <div
                          style={{
                            fontFamily: "'DM Mono',monospace",
                            fontSize: 10,
                            color: "var(--muted2)",
                            marginTop: 3,
                          }}
                        >
                          {fmtSolde(solde)} − {fmtSolde(parsed._flyTotal)} =
                        </div>
                      </div>
                      <div className="avoir-val">{fmtSolde(solde - parsed._flyTotal)} DZD</div>
                    </div>
                  )}
                  <div className="rcard">
                    <div className="rtoolbar">
                      <span className="rhint">Sélectionner cellule dans Sheets → Ctrl+Shift+V</span>
                    </div>
                    <textarea className="rtext" readOnly spellCheck={false} value={rows.join("\n")} />
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </main>

      <div className={`toast ${toast ? "show" : ""}`}>{toast}</div>
    </>
  );
}
