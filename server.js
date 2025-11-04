// server.js — flujo conversacional + resumen por puntos + navegación + ACKs
// + ampliación de puntos + CHECKLIST + Inteligencia Contextual avanzada
// + Glosario (solo definiciones) + confirmación natural + micro-memoria de intención

import express from "express";
import cors from "cors";
import fetch from "node-fetch";
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";
import https from "node:https";
import XLSX from "xlsx";

dotenv.config();

const app = express();
app.use(express.json());
app.use(cors());
const agent = new https.Agent({ keepAlive: true });

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
app.use(express.static(path.join(__dirname, "public")));
const sessions = new Map(); // sessionId -> snapshot de estado

function getSession(id) {
  if (!sessions.has(id)) {
    sessions.set(id, {
      lastPrueba: null,
      lastModulo: null,
      lastStrategy: null,
      awaitingObjectives: false,
      lastPointIndex: null,
      pendingSuggestions: null,
      lastGlossaryHit: null,
    });
  }
  return sessions.get(id);
}

// ===== LIMPIADOR =====
function cleanText(text) {
  return String(text || "")
    .replace(/\*\*/g, "")
    .replace(/\*/g, "")
    .replace(/#+/g, "")
    .replace(/\s{2,}/g, " ")
    .trim();
}

// ===== CARGAR EXCEL =====
function loadExcelData() {
  try {
    const filePath = path.join(__dirname, "modulos y criterios.xlsx");
    const workbook = XLSX.readFile(filePath);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rawData = XLSX.utils.sheet_to_json(sheet, { defval: "" });

    const headers = Object.keys(rawData[0] || {});
    const colModulo = headers.find(h => h.toLowerCase().includes("módulo") || h.toLowerCase().includes("modulo"));
    const colIdNombre = headers.find(h => /id.*nombre|nombre.*id/i.test(h));
    const colDesc = headers.find(h => h.toLowerCase().includes("descrip"));
    const colFormula = headers.find(h => h.toLowerCase().includes("fórmula") || h.toLowerCase().includes("formula"));
    const colCorrectiva = headers.find(h => h.toLowerCase().includes("correctiva"));
    const colPreventiva = headers.find(h => h.toLowerCase().includes("preventiva"));

    const parseIdNombre = (val) => {
      const s = String(val || "").trim();
      const m = s.match(/\[?\s*([A-Za-z]-\d{2})\s*\]?\s*[-–]?\s*(.+)$/) || s.match(/^\s*([A-Za-z]-\d{2})\s+(.+)$/);
      if (m) return { id: m[1], nombre: m[2] };
      return { id: "", nombre: s };
    };

    return rawData.map(row => {
      const parsed = parseIdNombre(row[colIdNombre]);
      return {
        modulo: cleanText(row[colModulo] || "Sin módulo"),
        id: cleanText(parsed.id),
        nombre: cleanText(parsed.nombre),
        descripcion: cleanText(row[colDesc]),
        formula: cleanText(row[colFormula]),
        correctiva: cleanText(row[colCorrectiva]),
        preventiva: cleanText(row[colPreventiva]),
      };
    }).filter(p => p.id && p.nombre);
  } catch (err) {
    console.error("Error cargando Excel:", err);
    return [];
  }
}

const pruebasData = loadExcelData();

// ===== CONTEXTO =====
let lastPrueba = null;
let lastModulo = null;
let lastStrategy = null;        // "correctiva" | "preventiva" | null
let awaitingObjectives = false; // true si acabamos de ofrecer objetivos específicos
let lastPointIndex = null;      // último "punto N" mostrado
let pendingSuggestions = null;  // sugerencias de inteligencia contextual
let lastGlossaryHit = null;     // último concepto del glosario detectado

// ===== FUNCIONES AUXILIARES =====
function splitEnumeratedPoints(text = "") {
  const t = String(text || "").trim();
  if (!t) return [];
  const parts = t
    .split(/\n?\s*(?:\d+\s*[\.\-\)]|•)\s+/g)
    .map(s => s.trim())
    .filter(Boolean);
  if (parts.length <= 1) {
    return t.split(/(?<=\.)\s+(?=[A-ZÁÉÍÓÚÑ])/g).filter(Boolean);
  }
  return parts;
}

function shortSummary(s = "", max = 160) {
  const clean = s.replace(/\s+/g, " ").trim();
  if (clean.length <= max) return clean;
  const cut = clean.slice(0, max);
  const lastDot = cut.lastIndexOf(".");
  const lastSpace = cut.lastIndexOf(" ");
  const pos = Math.max(lastDot, lastSpace);
  return (pos > 60 ? cut.slice(0, pos) : cut) + "…";
}

function extractPointIndex(msg = "") {
  const m = String(msg || "").match(/\b(?:punto|solo\s*el|ampl[ií]a\s*el|el)\s*(\d+)\b/i);
  if (!m) return null;
  const n = Number(m[1]);
  return Number.isFinite(n) ? n : null;
}

function agruparPorModulo(data) {
  const map = {};
  data.forEach(p => {
    if (!map[p.modulo]) map[p.modulo] = [];
    map[p.modulo].push(p);
  });
  return map;
}

function findPruebaByIdOrName(query) {
  const qRaw = String(query || "");
  const q = qRaw.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  const idMatch = q.match(/\b([A-Za-z]-?\d{1,2})\b/);
  if (idMatch) {
    const id = idMatch[1].replace("-", "").toLowerCase();
    const byId = pruebasData.find(p => (p.id || "").replace("-", "").toLowerCase() === id);
    if (byId) return byId;
  }
  return pruebasData.find(p => {
    const nombre = (p.nombre || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    return nombre.includes(q) || q.includes(nombre.split(" ")[0]);
  });
}

// ===== UTILIDADES DE NAVEGACIÓN (NUEVAS) =====
const MODULOS_VALIDOS = ["proveedores", "contratos", "procedimientos", "avance financiero"];

function renderIndiceModulos() {
  return `
📚 <b>Módulos disponibles</b><br>
• Proveedores<br>
• Contratos<br>
• Procedimientos<br>
• Avance Financiero<br><br>
Dime: <b>"cambiar a proveedores"</b> (o contratos/procedimientos/avance financiero) para entrar a uno.
  `.trim();
}

function renderListadoModulo(mod) {
  const lista = pruebasData
    .filter(p => (p.modulo || "").toLowerCase().includes(mod))
    .map((p, i) => `${i + 1}. [${p.id}] ${p.nombre}`)
    .join("<br>");
  const total = lista ? lista.split("<br>").length : 0;
  return `
📋 <b>Pruebas del módulo ${mod}</b><br><br>
${lista || "—"}<br><br>
✅ Total: ${total} pruebas encontradas.<br><br>
💡 Pídeme la <b>descripción</b>, <b>fórmula</b> o <b>estrategias</b> de cualquiera diciendo su ID (ej. P-06) o nombre.
  `.trim();
}

function renderTodasLasPruebas() {
  const modulos = agruparPorModulo(pruebasData);
  let reply = "📋 <b>Estas son las 31 pruebas de auditoría agrupadas por módulo:</b><br><br>";
  Object.entries(modulos).forEach(([mod, pruebas]) => {
    reply += `<b>🔹 ${mod}</b><br>`;
    pruebas.forEach((p, i) => (reply += `&nbsp;&nbsp;${i + 1}. [${p.id}] ${p.nombre}<br>`));
    reply += "———————————————————————<br><br>";
  });
  reply += "✅ Listado completo generado correctamente.<br><br>💡 ¿Quieres que te muestre las pruebas de un módulo en particular?";
  return reply;
}

// ===== CHECKLIST HEURÍSTICO =====
const ACTION_HINTS = [
  "verificar","revisar","confirmar","comparar","solicitar","validar",
  "comprobar","documentar","registrar","modificar","aclarar","identificar","contar"
];
const EVIDENCE_HINTS = [
  "constancia","acta","contrato","reporte","anexo","evidencia","documento","comprobante","registro","formato","oficio"
];
function sentenceSplit(s) {
  return String(s||"")
    .replace(/\s+/g," ")
    .split(/(?<=\.)\s+|;\s+|\n+/g)
    .map(x=>x.trim())
    .filter(Boolean);
}
function lowerIncludesAny(s, arr) {
  const L = String(s||"").toLowerCase();
  return arr.some(x => L.includes(x));
}
function generateChecklistFromText(textoPunto) {
  const sents = sentenceSplit(textoPunto);
  const pasos = [];
  const evids = new Set();

  sents.forEach(raw => {
    const s = raw.replace(/^\d+\s*[\.\-\)]\s*/,"");
    const lower = s.toLowerCase();
    if (EVIDENCE_HINTS.some(k => lower.includes(k))) evids.add(s.replace(/\.$/, ""));
    if (ACTION_HINTS.some(v => lower.includes(v))) {
      pasos.push(s.replace(/\.$/, ""));
    } else {
      pasos.push(`Revisar: ${s.replace(/\.$/, "")}`);
    }
  });

  if (evids.size === 0) {
    if (lowerIncludesAny(textoPunto, ["constancia","sat"])) evids.add("Constancia de Situación Fiscal del proveedor (vigente).");
    if (lowerIncludesAny(textoPunto, ["acta","constitutiva"])) evids.add("Acta constitutiva u objeto social donde conste la actividad.");
    if (lowerIncludesAny(textoPunto, ["contrato"])) evids.add("Contrato(s) relacionado(s) y su concepto/objeto.");
  }

  const listaPasos = pasos.map((p,i)=>`${i+1}. ${p}`).join("<br>");
  const listaEvid = Array.from(evids).map(e=>`• ${e}`).join("<br>") || "• Evidencia documental que respalde la verificación.";

  return `
✅ <b>Checklist operativo</b><br>
<i>Pasos accionables</i><br>
${listaPasos}<br><br>
📎 <b>Evidencias sugeridas</b><br>
${listaEvid}
  `.trim();
}

// ===== INTELIGENCIA CONTEXTUAL =====
// Stopwords básicas para español
const STOP = new Set(("de,la,las,el,los,un,una,unos,unas,al,del,con,por,para,en,y,o,que,como,a,si,se,es,son,este,esta,estos,estas,lo,le,les,sus,su,mi,mis,tu,tus,ya,no,hay" ).split(","));
function tokenize(s) {
  return String(s||"")
    .toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g,"")
    .replace(/[^a-z0-9\s]/g, " ")
    .split(/\s+/)
    .filter(t=>t && !STOP.has(t) && t.length>2);
}
function toBigrams(arr) {
  const out = [];
  for (let i=0;i<arr.length-1;i++) out.push(`${arr[i]} ${arr[i+1]}`);
  return out;
}

// índice ampliado por prueba (nombre + descripción + alias/variantes del Excel)
const pruebaIndex = pruebasData.map(p => {
  const nameTokens = tokenize(p.nombre);
  const descTokens = tokenize(p.descripcion);
  const moduloTokens = tokenize(p.modulo);
  const bigrams = toBigrams(nameTokens);

  // alias dinámicos: título, bigrams del título, módulo, y el id normalizado (p06)
  const alias = new Set([
    ...nameTokens,
    ...bigrams,
    ...moduloTokens,
    (p.id || "").toLowerCase().replace("-", "")
  ]);

  const bag = new Set([...nameTokens, ...descTokens]);
  return { id: p.id, nombre: p.nombre, modulo: p.modulo, bag, alias };
});

// diccionario extra de sinónimos / frases con boost
const EXTRA_SYNONYMS = [
  { pattern: /(penaliza|penalizaci|multa|moras)/i, hint: "penalizacion" },
  { pattern: /\bgiro\b|\bactividad(es)?\b|\bnaturaleza\b|\bobjeto\s+social\b/i, hint: "giro" },
  { pattern: /(pago[s]? pendientes|sin pagos|no\s+se\s+ha\s+pagado)/i, hint: "pendiente" },
  { pattern: /\b(sat|sfp|sai|sancionad[oa]s?)\b/i, hint: "sancion" },
  { pattern: /\banexo\s*f0?6\b|\bf06\b/i, hint: "anexo_f06" },
  { pattern: /\bsoporte\s+de\s+pago(s)?\b|\bcomprobante(s)?\b/i, hint: "soporte_pago" },
  { pattern: /\banticipo(s)?\b|\bgarant[ií]a(s)?\b/i, hint: "garantia" },
  { pattern: /\bcontrato(s)?\s+con\s+penaliza/i, hint: "penalizacion" }
];
const PHRASE_BOOST = [
  { phrase: "sin pagos", points: 2 },
  { phrase: "pendientes de pago", points: 2 },
  { phrase: "avance financiero", points: 2 },
  { phrase: "giro coherente", points: 2 },
  { phrase: "anexo f06", points: 2 },
  { phrase: "soporte de pago", points: 2 }
];

function enrichTokens(msg) {
  const toks = new Set(tokenize(msg));
  EXTRA_SYNONYMS.forEach(({pattern, hint}) => { if (pattern.test(msg)) toks.add(hint); });
  const phraseScore = PHRASE_BOOST.reduce((s, p) => s + (msg.toLowerCase().includes(p.phrase) ? p.points : 0), 0);
  return { toks, phraseScore };
}

function detectPruebasFromFreeText(msg, topK=3) {
  const msgL = msg.toLowerCase();
  const { toks, phraseScore } = enrichTokens(msgL);
  if (toks.size === 0) return [];

  const tokensArr = Array.from(toks);
  const msgBigrams = toBigrams(tokensArr);

  const scored = pruebaIndex.map(pi => {
    let score = 0;

    // coincidencia con contenido general
    tokensArr.forEach(t => { if (pi.bag.has(t)) score += 1; });

    // coincidencia con alias (ID normalizado, módulo, bigrams del nombre) — más peso
    tokensArr.forEach(t => { if (pi.alias.has(t)) score += 2; });

    // si menciona el módulo textual
    if (msgL.includes((pi.modulo||"").toLowerCase())) score += 1;

    // bigrams del mensaje contra nombre+descripción
    const nameDesc = ((pi.nombre||"") + " " + (pruebasData.find(p=>p.id===pi.id)?.descripcion||""))
      .toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
    msgBigrams.forEach(bg => { if (nameDesc.includes(bg)) score += 1; });

    // boost por frases especiales
    score += phraseScore;

    return { p: pi, score };
  }).filter(x => x.score > 1);

  scored.sort((a,b)=> b.score - a.score);
  return scored.slice(0, topK).map(x => x.p.id);
}

// ===== GLOSARIO DE CONCEPTOS (solo definiciones) =====
const GLOSARIO = [
  {
    keys: ["dictamen negativo","dictamen desfavorable","resultado negativo"],
    def: "Resultado donde la evidencia indica un posible incumplimiento o falta de documentación suficiente. Implica aplicar una estrategia correctiva y documentar las acciones realizadas. En caso de que el documento en cuestión no exista, no se considerará un dictamen negativo; únicamente se procederá a gestionar su elaboración, obtención o registro, garantizando así la mejora continua y el cumplimiento documental."
  },
  {
    keys: ["dictamen positivo","dictamen favorable","resultado positivo"],
    def: "Resultado donde la evidencia demuestra cumplimiento de la prueba y respaldo documental suficiente. No requiere acciones correctivas, aunque si falta algún documento, deberá gestionarse su elaboración o actualización para mantener un expediente completo y vigente."
  },
  {
    keys: ["estrategia correctiva","atención correctiva","plan correctivo"],
    def: "Conjunto de acciones concretas y documentadas para corregir un incumplimiento detectado por una prueba. Incluye pasos verificables (qué hacer) y evidencias a generar/adjuntar (cómo demostrar), con el fin de restituir el cumplimiento y dejar trazabilidad de la gestión."
  },
  {
    keys: ["estrategia preventiva","atención preventiva","plan preventivo"],
    def: "Acciones orientadas a evitar que se materialicen incumplimientos, fortaleciendo controles y documentación por adelantado. Sirve para mantener el expediente completo, reducir riesgos y asegurar que, ante una revisión, la organización ya cuente con evidencias suficientes."
  }
];

function matchGlosario(msg) {
  const L = String(msg||"").toLowerCase();
  for (const item of GLOSARIO) if (item.keys.some(k => L.includes(k.toLowerCase()))) return item;
  return null;
}

// ===== TEXTOS GENERALES =====
const SAAS_INTRO = `
El sistema SAAS es una plataforma de control interno que brinda tranquilidad y certidumbre legal al servidor público mediante auditorías automáticas de adquisiciones, arrendamientos y servicios.
`;
const SAAS_OBJECTIVE_GENERAL = `
Objetivo General:
Ofrecer al servidor público tranquilidad y certidumbre legal (blindaje) en el proceso de Adquisiciones, Arrendamientos y Servicios mediante 31 pruebas de auditoría especializadas realizadas automáticamente a través del sistema SAAS.
`;
const SAAS_OBJECTIVE_SPECIFIC = `
Objetivos Específicos:
1) Evaluar el grado de cumplimiento respecto a la normatividad aplicable y mejores prácticas.
2) Identificar problemática relevante para atender durante la gestión del Servidor Público.
3) Generar un respaldo automático de su gestión que podrá llevarse para futuras auditorías.
`;
const SAAS_BENEFITS = `
Beneficios del SAAS:
1. Blindaje sin necesidad de auditores externos.
2. Respaldo digital automático.
3. Auditorías con precisión.
4. Uso sencillo y accesible para el servidor público.
`;
const SAAS_HOW = `
¿Cómo funciona el SAAS?
1. Carga los anexos requeridos por módulo.
2. El sistema valida la información automáticamente.
3. Ejecuta las 31 pruebas de auditoría especializadas.
4. Muestra los resultados, hallazgos y estrategias sugeridas.
`;

// ===== UTILIDADES DE NAVEGACIÓN NUEVAS =====
function breadcrumb() {
  const mod = lastModulo ? (lastModulo.charAt(0).toUpperCase() + lastModulo.slice(1)) : null;
  const pr = lastPrueba ? `[${lastPrueba.id}] ${lastPrueba.nombre}` : null;
  const strat = lastStrategy ? `Estrategia ${lastStrategy.charAt(0).toUpperCase() + lastStrategy.slice(1)}` : null;
  const trail = [mod, pr, strat].filter(Boolean).join(" → ");
  return trail ? `📍 <i>Estás en:</i> ${trail}.` : "";
}
function showStrategyPoint(prueba, strategy, index /* 1-based */) {
  const body = strategy === "correctiva" ? prueba.correctiva : prueba.preventiva;
  const puntos = splitEnumeratedPoints(body);
  const total = puntos.length || 0;
  if (!total) return { html: "Esta estrategia no tiene puntos desglosados.", total: 0, i: 0 };
  const i = Math.min(Math.max(index, 1), total);
  const html = `<b>Estrategia ${strategy} — Punto ${i}/${total}</b><br><br>${puntos[i-1]}<br><br>¿Quieres <b>ampliar este punto</b>, ver el <b>checklist</b> o <b>regresar al resumen</b>?`;
  return { html, total, i };
}
function showStrategySummary(prueba, strategy) {
  const body = strategy === "correctiva" ? prueba.correctiva : prueba.preventiva;
  const puntos = splitEnumeratedPoints(body);
  if (!puntos.length) return "No hay puntos enumerados en esta estrategia.";
  const resumen = puntos.map((p, idx) => `${idx+1}) ${shortSummary(p)}`).join("<br>");
  return `<b>Estrategia ${strategy} — ${puntos.length} puntos</b><br><br>${resumen}<br><br>Di por ejemplo: "<i>punto 1</i>", "<i>siguiente</i>", "<i>anterior</i>" o "<i>regresar</i>".`;
}
function helpForState() {
  if (lastPrueba && lastStrategy) {
    return `Puedes decir: <b>punto 1</b>, <b>siguiente</b>, <b>anterior</b>, <b>primer punto</b>, <b>último punto</b>, <b>checklist del 2</b>, <b>regresar</b>.`;
  }
  if (lastPrueba) {
    return `Puedes pedir: <b>descripción</b>, <b>fórmula</b>, <b>estrategia correctiva</b>, <b>estrategia preventiva</b>, <b>ver módulos</b>, <b>regresar</b>.`;
  }
  if (lastModulo) {
    return `Puedes decir: <b>ver pruebas</b> del módulo, o <b>cambiar de módulo</b>, o <b>regresar</b>.`;
  }
  return `Puedes decir: <b>ver módulos</b>, <b>mostrar todas las pruebas</b> o preguntar por una en específico (ej. "<i>P-06</i>").`;
}
function goBackCascade() {
  // punto -> resumen estrategia; estrategia -> menú de la prueba; prueba -> lista del módulo; módulo -> índice
  if (lastPrueba && lastStrategy && lastPointIndex != null) {
    lastPointIndex = null;
    return { type: "strategy-summary" };
  }
  if (lastPrueba && lastStrategy) {
    lastStrategy = null;
    return { type: "prueba-menu" };
  }
  if (lastPrueba) {
    const modulo = lastModulo;
    lastPrueba = null;
    return { type: "modulo-list", modulo };
  }
  if (lastModulo) {
    lastModulo = null;
    return { type: "root" };
  }
  return { type: "root" };
}

// ===== API PRINCIPAL =====
app.post("/api/chat", async (req, res) => {
  try {
    const { message, sessionId } = req.body;
    const sid = sessionId || req.headers["x-session-id"] || "anon";
    const S = getSession(sid);

    // 🔄 Cargar el estado de la sesión a las variables globales
    ({
      lastPrueba,
      lastModulo,
      lastStrategy,
      awaitingObjectives,
      lastPointIndex,
      pendingSuggestions,
      lastGlossaryHit
    } = S);

    const msg = (message || "").toLowerCase();

    // --- aquí continúa todo tu flujo igual ---
    // (no borres nada de lo que sigue)

    // === ATENDER "punto N" si hay contexto de estrategia ===
    const pedidoPunto = extractPointIndex(msg);
    if (pedidoPunto && lastPrueba && lastStrategy) {
      const texto = lastStrategy === "preventiva"
        ? (lastPrueba.preventiva || "")
        : (lastPrueba.correctiva || "");
      const puntos = splitEnumeratedPoints(texto);
      if (puntos.length) {
        const idx = Math.max(1, Math.min(pedidoPunto, puntos.length)) - 1;
        const body = puntos[idx] || "No encontré ese punto.";
        lastPointIndex = idx + 1;
        return res.json({
          reply: `
<b>Estrategia ${lastStrategy === "preventiva" ? "Preventiva" : "Correctiva"}</b> — <i>Punto ${idx + 1}/${puntos.length}</i><br>
${body}<br><br>
¿Quieres ampliar este punto, ver el <b>checklist</b> o regresar al resumen?
          `.trim()
        });
      }
    }

    // === AMPLIAR/DETALLAR (con o sin número) ===
    const mAmplia = msg.match(
      /\b(?:ampl(?:ía|ia|iar)|detalla(?:r)?|profundiza(?:r)?|expande(?:r)?|m(?:á|a)s)\s*(?:del|de|sobre)?\s*(?:el|la|este|éste|este\s*mismo|actual|último)?\s*(?:punto)?\s*(\d+)?\b/i
    );
    if (mAmplia && lastPrueba && lastStrategy) {
      const n = mAmplia[1] ? Number(mAmplia[1]) : (lastPointIndex || null);
      const texto = lastStrategy === "preventiva" ? (lastPrueba.preventiva || "") : (lastPrueba.correctiva || "");
      const puntos = splitEnumeratedPoints(texto);
      if (!n) {
        if (puntos.length) {
          return res.json({ reply: `¿Cuál punto deseas ampliar? Di: "punto 1", "amplía el 3" o "checklist del 2".` });
        }
      } else if (puntos.length) {
        const idx = Math.max(1, Math.min(n, puntos.length)) - 1;
        const body = puntos[idx] || "No encontré ese punto.";
        lastPointIndex = idx + 1;
        return res.json({
          reply: `
<b>Estrategia ${lastStrategy === "preventiva" ? "Preventiva" : "Correctiva"}</b> — <i>Punto ${idx + 1}/${puntos.length} (detalle)</i><br>
${body}<br><br>
Di "regresar" para volver al resumen, o pide "<b>checklist del ${idx + 1}</b>" para pasos accionables.
          `.trim()
        });
      }
    }

    // === CHECKLIST (con o sin número) ===
    const mChecklist = msg.match(
      /\b(?:checklist|pasos|acciones|tareas|qué\s+debo\s+hacer|que\s+debo\s+hacer)\b(?:.*?\b(?:punto)?\s*(\d+))?/i
    );
    if (mChecklist && lastPrueba && lastStrategy) {
      const n = mChecklist[1] ? Number(mChecklist[1]) : (lastPointIndex || null);
      const texto = lastStrategy === "preventiva" ? (lastPrueba.preventiva || "") : (lastPrueba.correctiva || "");
      const puntos = splitEnumeratedPoints(texto);
      if (!n) {
        if (puntos.length) {
          return res.json({ reply: `¿De qué punto quieres el checklist? Di: "checklist del 1" o "checklist del 3".` });
        }
      } else if (puntos.length) {
        const idx = Math.max(1, Math.min(n, puntos.length)) - 1;
        const body = puntos[idx] || "";
        lastPointIndex = idx + 1;
        const checklist = generateChecklistFromText(body);
        return res.json({
          reply: `
<b>Estrategia ${lastStrategy === "preventiva" ? "Preventiva" : "Correctiva"}</b> — <i>Punto ${idx + 1}/${puntos.length}</i><br><br>
${checklist}<br><br>
Di "regresar" para ver el resumen por puntos o "punto ${idx + 2}" para ir al siguiente.
          `.trim()
        });
      }
    }

    // === AYUDA CONTEXTUAL (NUEVO) ===
    if (/^ayuda$|^help$|qué puedo|que puedo/i.test(msg)) {
      const bc = breadcrumb();
      return res.json({ reply: `${bc ? bc + "<br><br>" : ""}🧭 ${helpForState()}` });
    }

    // === NAVEGACIÓN ENTRE PUNTOS (NUEVO) ===
    if (/^(siguiente|anterior|ultimo|último|primero|primer punto)$/i.test(msg) && lastPrueba && lastStrategy) {
      const body = lastStrategy === "correctiva" ? lastPrueba.correctiva : lastPrueba.preventiva;
      const puntos = splitEnumeratedPoints(body);
      if (!puntos.length) return res.json({ reply: "Esta estrategia no tiene puntos desglosados." });
      if (lastPointIndex == null) lastPointIndex = 1;

      if (/anterior/i.test(msg)) lastPointIndex = Math.max(1, lastPointIndex - 1);
      else if (/siguiente/i.test(msg)) lastPointIndex = Math.min(puntos.length, lastPointIndex + 1);
      else if (/primero|primer punto/i.test(msg)) lastPointIndex = 1;
      else if (/ultimo|último/i.test(msg)) lastPointIndex = puntos.length;

      const { html, total, i } = showStrategyPoint(lastPrueba, lastStrategy, lastPointIndex);
      const bc = breadcrumb();
      return res.json({ reply: `${html}<br><br>(${i}/${total}) • di: <b>siguiente</b>, <b>anterior</b> o <b>regresar</b>.<br><br>${bc}` });
    }

    // === NAVEGACIÓN: REGRESAR / VER MÓDULOS / CAMBIAR DE MÓDULO / RESET ===
    if (/\bregresar\b.*\b(31|todas)\b.*\bpruebas\b/i.test(msg) || /\b(ver|mostrar)\b.*\b(31|todas)\b.*\bpruebas\b/i.test(msg)) {
      lastModulo = null; lastPrueba = null; lastStrategy = null; lastPointIndex = null; pendingSuggestions = null; lastGlossaryHit = null;
      return res.json({ reply: renderTodasLasPruebas() });
    }
    // REGRESAR INTELIGENTE EN CASCADA (REEMPLAZA EL BÁSICO)
    if (/\b(regresar|volver|atr[aá]s|regresa|back|men[uú]|menu)\b/i.test(msg)) {
      const act = goBackCascade();
      if (act.type === "strategy-summary" && lastPrueba && lastStrategy) {
        const reply = showStrategySummary(lastPrueba, lastStrategy);
        const bc = breadcrumb();
        return res.json({ reply: `${reply}<br><br>${bc}` });
      }
      if (act.type === "prueba-menu" && lastPrueba) {
        const bc = breadcrumb();
        return res.json({ reply: `Seguimos con la prueba <b>[${lastPrueba.id}] ${lastPrueba.nombre}</b>.<br>Puedes pedirme su <b>descripción</b>, <b>fórmula</b>, <b>estrategia correctiva</b> o <b>preventiva</b>.<br><br>${bc}` });
      }
      if (act.type === "modulo-list" && act.modulo) {
        const pruebas = (pruebasData||[]).filter(p=> (p.modulo||"").toLowerCase() === String(act.modulo).toLowerCase());
        const lista = pruebas.map((p,i)=> `${i+1}. [${p.id}] ${p.nombre}`).join("<br>");
        return res.json({ reply: `<b>Pruebas del módulo ${act.modulo}</b><br>${lista}<br><br>¿Quieres abrir una prueba o <b>ver módulos</b>?` });
      }
      // root
      return res.json({ reply: `¿Qué módulo quieres revisar? (ej. <b>Proveedores</b>, <b>Contratos</b>).<br><br>${helpForState()}` });
    }
    if (/(ver|mostrar).*(m[óo]dulos)|\bmen[uú]\b|otro m[óo]dulo|ver otro m[óo]dulo/i.test(msg)) {
      return res.json({ reply: renderIndiceModulos() });
    }
    const mCambio = msg.match(/\b(cambiar|ir)\s+a\s+(proveedores|contratos|procedimientos|avance\s*financiero)\b/i);
    if (mCambio) {
      lastModulo = mCambio[2].toLowerCase();
      lastPrueba = null; lastStrategy = null; lastPointIndex = null; pendingSuggestions = null; lastGlossaryHit = null;
      return res.json({ reply: renderListadoModulo(lastModulo) });
    }
    if (/\b(reset|reiniciar|nuevo contexto|limpiar contexto)\b/i.test(msg)) {
      lastModulo = null; lastPrueba = null; lastStrategy = null; awaitingObjectives = false; lastPointIndex = null; pendingSuggestions = null; lastGlossaryHit = null;
      return res.json({ reply: `🔄 Contexto reiniciado.<br><br>${renderIndiceModulos()}` });
    }

    // === SALUDOS Y TEXTOS BÁSICOS ===
    if (/hola|buenas|qué tal|como estas/.test(msg))
      return res.json({ reply: "¡Hola! 😊 Estoy aquí para ayudarte. ¿Sobre qué módulo o tema del SAAS quieres saber más?" });
    if (/qué es el saas|que es el saas/.test(msg))
      return res.json({ reply: cleanText(SAAS_INTRO) });
    if (/objetivo/.test(msg) && !/específic/.test(msg)) {
      awaitingObjectives = true;
      return res.json({ reply: `${cleanText(SAAS_OBJECTIVE_GENERAL)}<br><br>¿Deseas que te muestre también los objetivos específicos del SAAS?` });
    }
    if (awaitingObjectives && (/^sí$|^si$|por favor|claro/.test(msg))) {
      awaitingObjectives = false;
      return res.json({ reply: cleanText(SAAS_OBJECTIVE_SPECIFIC) });
    }
    if (/beneficio/.test(msg)) return res.json({ reply: cleanText(SAAS_BENEFITS) });
    if (/funciona|proceso/.test(msg)) return res.json({ reply: cleanText(SAAS_HOW) });

    // === GLOSARIO (solo definición; SIN sugerir pruebas) ===
    {
      const wantsDefinition = /(qué es|que es|definición|definicion|define)/i.test(msg);
      const hit = matchGlosario(message);
      if (hit) {
        const isStrategyTerm = /estrategia\s+(correctiva|preventiva)/i.test(message);
        // Si pidió "estrategia correctiva/preventiva" y hay prueba activa,
        // o no pidió definición explícita, dejamos que responda la estrategia.
        if (isStrategyTerm && (lastPrueba || !wantsDefinition)) {
          // no devolvemos nada aquí; seguimos al flujo normal.
        } else {
          lastGlossaryHit = hit;
          return res.json({ reply: `<b>Definición:</b> ${hit.def}` });
        }
      }
    }

    // === ACKs cortos (con y sin intención previa) ===
    if (/^ok$|^ok\.?$|^gracias$|^gracias\.?$|^va$|^sale$/.test(msg)) {
      if (pendingSuggestions && pendingSuggestions.length) {
        const sug = pendingSuggestions[0];
        const pr = pruebasData.find(p=>p.id===sug);
        if (pr) {
          lastPrueba = pr; lastModulo = (pr.modulo||"").toLowerCase(); pendingSuggestions = null;
          return res.json({ reply: `Perfecto. Usaremos <b>[${pr.id}] ${pr.nombre}</b> del módulo <b>${pr.modulo}</b>.<br>¿Quieres <b>descripción</b>, <b>fórmula</b>, <b>estrategia correctiva</b>/preventiva o <b>checklist</b>?` });
        }
      }
      if (lastPrueba && lastStrategy && lastPointIndex) {
        return res.json({ reply: `👌 ¿Vemos otro <b>punto</b>, el <b>checklist</b> o volvemos al <b>resumen</b>? Di: "punto ${lastPointIndex + 1}", "checklist del ${lastPointIndex}" o "regresar".` });
      }
      if (lastPrueba && lastStrategy) {
        return res.json({ reply: `👌 ¿Quieres ver un <b>punto específico</b>, su <b>checklist</b> o el <b>resumen</b>? Di: "punto 1", "checklist del 1" o "regresar".` });
      }
      if (lastPrueba) {
        return res.json({ reply: `👌 ¿Qué parte de <b>[${lastPrueba.id}] ${lastPrueba.nombre}</b> quieres ver? Di: "descripción", "fórmula", "estrategia correctiva" o "preventiva".` });
      }
      if (lastModulo) {
        return res.json({ reply: `👌 ¿Quieres otra prueba de <b>${lastModulo}</b> o <b>cambiar de módulo</b>? Di: "otra prueba" o "cambiar a contratos/proveedores/etc."` });
      }
      return res.json({ reply: `👌 ¿Entramos a un módulo? ${renderIndiceModulos()}<br><br>${helpForState()}` });
    }

    // === CONFIRMACIÓN NATURAL DE SUGERENCIAS ===
    if (pendingSuggestions && pendingSuggestions.length) {
      const lower = message.toLowerCase();
      const mPos = lower.match(/\bla\s+(primera|segunda|tercera)\b/);
      if (/^s[ií]\b|esa\b|esa\s+misma\b/.test(lower) || mPos) {
        let sel = pendingSuggestions[0];
        if (mPos) {
          const idx = { "primera": 0, "segunda": 1, "tercera": 2 }[mPos[1]];
          if (idx != null && pendingSuggestions[idx]) sel = pendingSuggestions[idx];
        }
        const pr = pruebasData.find(p=>p.id===sel);
        if (pr) {
          lastPrueba = pr; lastModulo = (pr.modulo||"").toLowerCase(); pendingSuggestions = null;
          return res.json({ reply: `Perfecto. Usaremos <b>[${pr.id}] ${pr.nombre}</b> del módulo <b>${pr.modulo}</b>.<br>¿Quieres <b>descripción</b>, <b>fórmula</b>, <b>estrategia correctiva</b>/preventiva o <b>checklist</b>?` });
        }
      }
    }

    // === PETICIÓN DE PRUEBAS ===
    if (/31 pruebas|pruebas de auditoría|qué pruebas|auditorías realiza/.test(msg))
      return res.json({ reply: "💬 ¿Deseas ver todas las pruebas o prefieres iniciar con un módulo en específico (por ejemplo: <b>Proveedores</b> o <b>Contratos</b>)?" });
    if (/todas las pruebas|mu[eé]strame todas|ver las 31 pruebas|lista completa/i.test(msg)) {
      return res.json({ reply: renderTodasLasPruebas() });
    }

    // === LISTADO DEL MÓDULO ACTUAL ===
    if (lastModulo && /otra prueba|más pruebas|lista|del módulo|del mismo módulo|enséñame más/i.test(msg)) {
      const pruebasModulo = pruebasData.filter(p => (p.modulo || "").toLowerCase().includes(lastModulo));
      const total = pruebasModulo.length;
      let reply = `📋 <b>Pruebas del módulo ${lastModulo}</b><br><br>`;
      pruebasModulo.forEach((p, i) => { reply += `${i + 1}. [${p.id}] ${p.nombre}<br>`; });
      reply += `<br>✅ Total: ${total} pruebas encontradas.<br><br>💡 Puedes pedirme la descripción, fórmula o estrategias de cualquiera escribiendo su ID.`;
      return res.json({ reply });
    }

    // === ENTRAR A MÓDULO POR NOMBRE EN EL MENSAJE ===
    const moduloCoincide = MODULOS_VALIDOS.find(m => msg.includes(m));
    if (moduloCoincide) {
      lastModulo = moduloCoincide;
      lastPrueba = null; lastStrategy = null; lastPointIndex = null; pendingSuggestions = null; lastGlossaryHit = null;
      return res.json({ reply: renderListadoModulo(lastModulo) });
    }

    // === CONFIRMAR SUGERENCIA: "usar 1" / "usar P-06" / "elige la 2" ===
    const mUsar = msg.match(/\b(usar|elige|selecciona|toma)\s+(?:la\s*)?(?:opci[oó]n\s*)?(\d+|[a-z]-?\d{2})\b/i);
    if (mUsar && pendingSuggestions && pendingSuggestions.length) {
      let sel = null;
      const v = mUsar[2];
      if (/^\d+$/.test(v)) {
        const idx = Math.max(1, Math.min(Number(v), pendingSuggestions.length)) - 1;
        sel = pendingSuggestions[idx];
      } else {
        sel = pendingSuggestions.find(id => id.toLowerCase().replace("-","") === v.toLowerCase().replace("-",""));
      }
      if (sel) {
        const pr = pruebasData.find(p=>p.id===sel);
        if (pr) {
          lastPrueba = pr; lastModulo = (pr.modulo||"").toLowerCase(); pendingSuggestions = null;
          return res.json({ reply: `Perfecto. Usaremos <b>[${pr.id}] ${pr.nombre}</b> del módulo <b>${pr.modulo}</b>.<br>¿Quieres <b>descripción</b>, <b>fórmula</b>, <b>estrategia correctiva</b>/preventiva o <b>checklist</b>?` });
        }
      }
    }

    // === DETECTAR PRUEBA POR ID/NOMBRE EXPLÍCITO ===
    const pruebaDetectada = findPruebaByIdOrName(msg);
    if (pruebaDetectada && !(/f[oó]rmula|descripci[oó]n|correctiva|preventiva|estrategia/.test(msg))) {
      lastPrueba = pruebaDetectada;
      lastModulo = (pruebaDetectada.modulo || "").toLowerCase(); pendingSuggestions = null; lastGlossaryHit = null;
      const reply = `Claro 😊, te puedo explicar la prueba <b>[${pruebaDetectada.id}] ${pruebaDetectada.nombre}</b>.<br><br>¿Qué te interesa conocer?<br>📘 Descripción<br>🧮 Fórmula de Cálculo<br>🔧 Estrategia Correctiva<br>💡 Estrategia Preventiva`;
      return res.json({ reply });
    }

    // === INTELIGENCIA CONTEXTUAL: detectar pruebas por "caso real" ===
    const candidates = detectPruebasFromFreeText(message);
    if (candidates.length) {
      pendingSuggestions = candidates;
      const items = candidates.map((id, i) => {
        const p = pruebasData.find(pp=>pp.id===id);
        return `${i+1}. [${p.id}] ${p.nombre} — <i>${p.modulo}</i>`;
      }).join("<br>");
      return res.json({
        reply: `
🤖 <b>Creo que te refieres a estas pruebas</b>:<br>
${items}<br><br>
Di <b>"usar 1"</b> (o 2/3), <b>"usar ${candidates[0]}"</b>, o simplemente <b>"sí"</b> para tomar la primera.
        `.trim()
      });
    }

    // === DETALLES DE PRUEBA / CAMPOS ===
    const pideFormula = /(f[oó]rmula|c[aá]lculo)/.test(msg);
    const pideDesc = /(descripci[oó]n|qué es|que es|explicaci[oó]n|descríbela)/.test(msg);
    const pideCorr = /correctiv/.test(msg);
    const pidePrev = /preventiv/.test(msg);

    if (pideFormula || pideDesc || pideCorr || pidePrev || (lastPrueba && /(estrategia|explica|más|detalle|descríbeme)/.test(msg))) {
      const prueba = findPruebaByIdOrName(msg) || lastPrueba;
      if (!prueba) return res.json({ reply: "Aún no se ha seleccionado ninguna prueba. Indícame el nombre o ID para continuar." });

      lastPrueba = prueba;
      lastModulo = (prueba.modulo || "").toLowerCase();

      let campo = ""; let valor = "";
      if (pideFormula) { campo = "Fórmula de Cálculo"; valor = prueba.formula; }
      else if (pideDesc) { campo = "Descripción de la Prueba"; valor = prueba.descripcion; }
      else if (pideCorr || pidePrev) {
        const tipo  = pidePrev ? "Estrategia Preventiva" : "Estrategia Correctiva";
        const texto = pidePrev ? (prueba.preventiva || "") : (prueba.correctiva || "");
        const puntos = splitEnumeratedPoints(texto);
        const pedido = extractPointIndex(msg);
        lastStrategy = pidePrev ? "preventiva" : "correctiva";

        if (pedido && puntos.length) {
          const idx  = Math.max(1, Math.min(pedido, puntos.length)) - 1;
          const body = puntos[idx] || "No encontré ese punto.";
          lastPointIndex = idx + 1;
          return res.json({ reply: `<b>${tipo}</b> — <i>Punto ${idx + 1}/${puntos.length}</i><br>${body}<br><br>¿Quieres ampliar este punto, ver el <b>checklist</b> o el <b>resumen</b>?` });
        }
        if (puntos.length > 1) {
          const resumen = puntos.map((p, i) => `${i + 1}) ${shortSummary(p)}`).join("<br>");
          lastPointIndex = null;
          return res.json({ reply: `<b>${tipo}</b> — <i>${puntos.length} puntos</i><br><br>${resumen}<br><br>Di: <b>"punto 1"</b>, <b>"siguiente"</b>, <b>"anterior"</b> o <b>"checklist del 2"</b>.` });
        }
        campo = tipo; valor = texto; lastPointIndex = null;
      } else { campo = "Descripción"; valor = prueba.descripcion; lastPointIndex = null; }

      if (!valor) valor = "No hay información disponible en esta columna.";
      const reply = `Perfecto 😊, seguimos con la prueba <b>[${prueba.id}] ${prueba.nombre}</b> del módulo <b>${prueba.modulo}</b>.<br><br>📘 <b>${campo}</b><br>${valor}<br><br>💡 Puedes pedirme también su fórmula, estrategia correctiva o preventiva.<br><br>${breadcrumb()}`;
      return res.json({ reply });
    }

    // === CONTEXTO ACTIVO ===
    if (lastPrueba) {
      return res.json({ reply: `Seguimos con la prueba <b>[${lastPrueba.id}] ${lastPrueba.nombre}</b> del módulo <b>${lastPrueba.modulo}</b>.<br>Puedes pedirme su descripción, fórmula, estrategia correctiva o preventiva.<br><br>${breadcrumb()}` });
    }

    // === RESPUESTA GENERAL (fallback) ===
    const prompt = `Eres el asistente del sistema SAAS. Responde en español con tono profesional y cordial.`;
    const response = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      agent,
      headers: { "Authorization": `Bearer ${process.env.OPENAI_API_KEY}`, "Content-Type": "application/json" },
      body: JSON.stringify({ model: "gpt-4o-mini", temperature: 0.35, messages: [
        { role: "system", content: prompt },
        { role: "user", content: message },
      ]}),
    });
    const data = await response.json();
    const reply = data?.choices?.[0]?.message?.content?.trim() || "No tengo una respuesta disponible en este momento.";
    res.json({ reply: cleanText(reply) });

    } catch (err) {
    console.error("Error en el servidor:", err);
    res.status(500).json({ error: "Server error", detail: String(err) });
  } finally {
    const sid = (req.body?.sessionId) || req.headers["x-session-id"] || "anon";
    sessions.set(sid, {
      lastPrueba,
      lastModulo,
      lastStrategy,
      awaitingObjectives,
      lastPointIndex,
      pendingSuggestions,
      lastGlossaryHit
    });
  }
});

// ===== INICIO SERVIDOR =====
app.get("/", (req, res) => res.send("Servidor SAAS activo"));
const PORT = process.env.PORT || 3000;
app.listen(PORT, "0.0.0.0", () => {
  console.log(`Servidor corriendo en el puerto ${PORT}`);
});
