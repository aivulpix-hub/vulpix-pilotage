import React, { useState, useEffect, useMemo, useCallback, useRef } from "react";
import {
  LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  PieChart, Pie, Cell, ReferenceLine, ReferenceDot,
} from "recharts";
import * as XLSX from "xlsx";
import {
  Plus, X, Trash2, Clock, TrendingUp, Users, Settings as SettingsIcon,
  Download, ChevronRight, Bell, Check, Gauge as GaugeIcon, Wallet, MoreHorizontal, Cloud, CloudOff, RefreshCw,
} from "lucide-react";
import { loadData, saveData, downloadBackup, getLastExport, listSnapshots, readSnapshot } from "./lib/api.js";
import { initSync, subscribeSync, getSyncState, syncNow, resolveConflict, signIn, signUp, signOut } from "./lib/sync.js";

/* ============================== TOKENS ============================== */
const C = {
  // surfaces
  bg: "#F1F2F4",        // fond d'application, gris froid très clair
  card: "#FFFFFF",      // surfaces
  sunken: "#F6F7F9",    // lignes et zones internes aux surfaces
  line: "#E3E5EA",      // filets
  // texte
  ink: "#16182B",       // navy Vulpix, texte principal
  ink2: "#3B4054",
  gray: "#6A6F80",
  faint: "#9A9FAD",
  // marque
  orange: "#FF8C00",    // réservé aux marqueurs importants (onglet actif, progression, "en cours")
  orangeDeep: "#E67300",
  orangeText: "#A94F00",
  orangeBg: "#FFF3E3",
  // zones de performance (jauges, taux horaires)
  zRed: "#D64541",
  zOrange: "#F08A24",
  zGreen: "#2F9E5E",
  zBlue: "#3A6BD6",
  // statuts
  green: "#1F7A45",
  greenBg: "#E7F4EC",
  red: "#B8322C",
  redBg: "#FBEAE9",
  blue: "#2553C9",
  blueBg: "#E8EEFB",
};

const FONT = "'Geist', -apple-system, 'Segoe UI', Roboto, sans-serif";
const MONO = FONT; // chiffres : même police, en chiffres tabulaires (réglé globalement)

/* ============================== HELPERS ============================== */
const uid = () => Math.random().toString(36).slice(2, 10);
const euro = (n) =>
  (n || 0).toLocaleString("fr-FR", { maximumFractionDigits: 0 }) + "€";
const euro1 = (n) =>
  (n || 0).toLocaleString("fr-FR", { maximumFractionDigits: 1 }) + "€";
const monthKey = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
const monthLabel = (key) => {
  const [y, m] = key.split("-");
  const names = ["Jan", "Fév", "Mar", "Avr", "Mai", "Juin", "Juil", "Août", "Sep", "Oct", "Nov", "Déc"];
  return `${names[parseInt(m, 10) - 1]} ${y.slice(2)}`;
};
const daysBetween = (a, b) => Math.floor((b - a) / (1000 * 60 * 60 * 24));
const todayISO = () => new Date().toISOString().slice(0, 10);

/* ============================== SEED DATA ============================== */
const seedClients = () => [
  {
    id: uid(), name: "SCL / Sporting Club Luberon", sector: "Association sportive", zone: "Lauris",
    mrr: 209, status: "actif", payment: "virement", startDate: "2026-01-01",
    postsPerWeek: 3, lastContact: "", source: "", notes: "Fabien Guigues (DS), Nicolas Lespagnol (président)",
    upgrades: [], echeances: [], signal: "Florent a évoqué une possible hausse de fréquence de publication",
  },
  {
    id: uid(), name: "Jacky / JB Couverture", sector: "Couvreur", zone: "Aix-en-Provence / Corse",
    mrr: 149, status: "actif", payment: "virement", startDate: "2026-01-01",
    postsPerWeek: 3, lastContact: "", source: "", notes: "Déploiement Balagne puis Pays d'Aix",
    upgrades: [], echeances: [],
  },
  {
    id: uid(), name: "Loïc Champon (Help Services / Miroiterie / Trako)", sector: "Multi-entités BTP", zone: "Pertuis",
    mrr: 159, status: "actif", payment: "virement", startDate: "2026-01-01",
    postsPerWeek: 3, lastContact: "", source: "", notes: "",
    upgrades: [{ id: uid(), montant: 259, date: todayISO(), statut: "en attente", label: "Miroiterie Pertuisienne seule" }],
    echeances: [],
  },
  {
    id: uid(), name: "Jordan / JBM Rénovation", sector: "Couvreur/Rénovation", zone: "Lauris–Pertuis",
    mrr: 99, status: "actif", payment: "stripe", startDate: "2026-05-18",
    postsPerWeek: 2, lastContact: "", source: "", notes: "Toitu'rénov by JBM",
    upgrades: [], echeances: [{ id: uid(), label: "Fin période ferme 3 mois", date: "2026-08-18" }],
  },
  {
    id: uid(), name: "Yohann Serrurerie", sector: "Serrurier", zone: "Port-de-Bouc",
    mrr: 99, status: "actif", payment: "stripe", startDate: "2026-02-01",
    postsPerWeek: 2, lastContact: "", source: "", notes: "Label Serrurier de France, A2P",
    upgrades: [], echeances: [],
  },
  {
    id: uid(), name: "TMP / Philippe Fantini", sector: "Menuiserie PVC", zone: "Marseille",
    mrr: 59, status: "actif", payment: "stripe", startDate: "2026-01-01",
    postsPerWeek: 1, lastContact: "", source: "", notes: "Dossier Leasecom en négociation",
    upgrades: [{ id: uid(), montant: 149, date: todayISO(), statut: "en attente", label: "Upgrade proposé" }],
    echeances: [],
  },
  {
    id: uid(), name: "Charton Paysage & Piscine", sector: "Paysagiste", zone: "PACA",
    mrr: 59, status: "actif", payment: "virement", startDate: "2026-01-01",
    postsPerWeek: 2, lastContact: "", source: "", notes: "Facture manuelle le 1er du mois",
    upgrades: [{ id: uid(), montant: 99, date: todayISO(), statut: "en attente", label: "Upgrade proposé" }],
    echeances: [],
  },
  {
    id: uid(), name: "Sanchez", sector: "BTP", zone: "PACA",
    mrr: 59, status: "standby", payment: "virement", startDate: "2026-01-01",
    postsPerWeek: 0, lastContact: "", source: "", notes: "Client difficile, forte exigence pour peu d'investissement",
    upgrades: [], echeances: [],
  },
  {
    id: uid(), name: "Nexus / Antoine Baudon", sector: "Consultance métallerie-serrurerie B2B", zone: "PACA",
    mrr: 0, status: "prospect", payment: "", startDate: "", postsPerWeek: 0,
    lastContact: "", source: "Contact professionnel", notes: "GEO comme différenciateur B2B",
    upgrades: [{ id: uid(), montant: 199, date: todayISO(), statut: "en attente", label: "149€ ou 249€ selon scope site" }],
    echeances: [],
  },
  {
    id: uid(), name: "Pedro Buch / PB Toiture", sector: "Couvreur", zone: "Aix-en-Provence",
    mrr: 0, status: "prospect", payment: "", startDate: "", postsPerWeek: 0,
    lastContact: "", source: "Introduit par Jacky (beau-père)", notes: "Bloqué en contrat Linkeo 48 mois — clause Loi Hamon en piste",
    upgrades: [], echeances: [{ id: uid(), label: "Milestone légal / sortie contrat mois 13", date: "2027-06-01" }],
  },
];

const defaultSettings = {
  tjmSeuils: [25, 40, 60],
  mrrObjectifPrincipal: 1500,
  mrrObjectifPhase1: 1000,
  urssafRate: 23.1,
  coutsOutils: 34.98,
  stripeFeeRate: 2,
  tarifReferenceLivrable: 45,
  poidsCategories: { ads: 10, whatsapp: 10, gmb: 10, maintenance: 5, rapports: 5, autre: 0, posts: 60 },
  sessionsParMoisMaintenance: { ads: 4, whatsapp: 4, gmb: 2, maintenance: 2, rapports: 1, autre: 2 },
  rcProSouscrite: false,
  // Seuils fiscaux (CA annuel, en €) — à confirmer avec un expert-comptable
  // Calcul (nov. 2026, foyer 2,5 parts, salaires au pic 2024 = 45 300 € + conjoint 18 000 € + marge 1 200 €) :
  // RFR hors Vulpix ≈ 58 170 € ; RFR = 58 170 + 50 % du CA.
  // Repère prudent : (73 300 − 58 170) × 2 ≈ 30 300 € ; plafond haut : (73 948 − 58 170) × 2 ≈ 31 500 €.
  // Le plafond de 73 948 € = 29 579 € × 2,5 parts (option 2027, RFR 2025).
  caRepereLiberatoire: 30300,
  caPlafondMax: 31500,
  seuilTva: 37500,
};

const CATEGORIES = [
  { key: "posts", label: "Posts (réseaux)" },
  { key: "ads", label: "Ads (suivi/optim)" },
  { key: "whatsapp", label: "WhatsApp / photos" },
  { key: "gmb", label: "GMB / avis" },
  { key: "maintenance", label: "Maintenance site web" },
  { key: "rapports", label: "Rapports mensuels" },
  { key: "geoposts", label: "Google Posts géolocalisés" },
  { key: "livrable", label: "Site web / Livrable" },
  { key: "autre", label: "Autre" },
  { key: "rdv", label: "RDV / Visio (hors TJM)" },
];

/* ============================== STORAGE (localStorage via lib/api.js) ============================== */
function useVulpixData() {
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);
  const [lastSaved, setLastSaved] = useState(null);
  const [error, setError] = useState(null);
  const [saving, setSaving] = useState(false);

  const fetchData = useCallback(async (silent) => {
    if (silent !== true) setLoading(true);
    setError(null);
    try {
      const loaded = await loadData();
      const isEmpty = !loaded.clients || loaded.clients.length === 0;
      const merged = {
        clients: isEmpty ? seedClients() : loaded.clients,
        sessions: loaded.sessions || [],
        mrrHistory: loaded.mrrHistory && loaded.mrrHistory.length > 0 ? loaded.mrrHistory : [{ month: monthKey(new Date()), mrr: 813 }],
        reminders: loaded.reminders || [],
        tasks: loaded.tasks || [],
        taskTemplates: loaded.taskTemplates || [],
        encaissements: loaded.encaissements || [],
        projects: loaded.projects || [],
        caHistory: loaded.caHistory || [],
        settings: {
          ...defaultSettings,
          ...loaded.settings,
          poidsCategories: { ...defaultSettings.poidsCategories, ...(loaded.settings?.poidsCategories || {}) },
          sessionsParMoisMaintenance: { ...defaultSettings.sessionsParMoisMaintenance, ...(loaded.settings?.sessionsParMoisMaintenance || {}) },
        },
      };
      // Migration : anciens repères par défaut (28 000 / 34 000) remplacés par les nouveaux (29 000 / 33 000)
      if (merged.settings.caRepereLiberatoire === 28000 && merged.settings.caPlafondMax === 34000) {
        merged.settings.caRepereLiberatoire = 29000;
        merged.settings.caPlafondMax = 33000;
        await saveData(merged);
      }
      // Migration : repères 29 000 / 33 000 (nov. 2026) remplacés par 30 300 / 31 500 (calcul au pic de salaire 2024)
      if (merged.settings.caRepereLiberatoire === 29000 && merged.settings.caPlafondMax === 33000) {
        merged.settings.caRepereLiberatoire = 30300;
        merged.settings.caPlafondMax = 31500;
        await saveData(merged);
      }
      // Tâches récurrentes : création des tâches de la période en cours
      const gen = generateRecurring(merged);
      if (gen) {
        merged.tasks = gen.tasks;
        merged.taskTemplates = gen.taskTemplates;
        await saveData(merged);
      }
      setData(merged);
      if (isEmpty) await saveData(merged);
    } catch (e) {
      setError(e.message || "Erreur de chargement");
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => { fetchData(); }, [fetchData]);

  const save = useCallback(async (next) => {
    setData(next);
    setSaving(true);
    try {
      await saveData(next);
      setLastSaved(new Date());
      setError(null);
    } catch (e) {
      setError(e.message || "Échec de la sauvegarde");
    } finally {
      setSaving(false);
    }
  }, []);

  return { data, loading, save, lastSaved, error, saving, refetch: fetchData };
}

/* ============================== GAUGE ============================== */
function Gauge({ value, max, zones, label, sublabel, unit = "€" }) {
  const pct = Math.max(0, Math.min(100, (value / max) * 100));
  return (
    <div style={{ flex: 1, minWidth: 220 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 8 }}>
        <div style={{ fontSize: 11, fontWeight: 600, color: C.gray }}>{label}</div>
        <div style={{ fontSize: 11, color: C.gray }}>{sublabel}</div>
      </div>
      <div style={{ fontSize: 30, fontWeight: 600, color: C.ink, marginBottom: 10 }}>
        {unit === "€" ? euro(value) : euro1(value) + "/h"}
      </div>
      <div style={{ position: "relative", height: 10, borderRadius: 6, overflow: "hidden", background: "#eee", display: "flex" }}>
        {zones.map((z, i) => (
          <div key={i} style={{ width: `${z.width}%`, background: z.color }} />
        ))}
        <div
          style={{
            position: "absolute", left: `calc(${pct}% - 2px)`, top: -3, width: 4, height: 16,
            borderRadius: 2, background: C.ink, boxShadow: "0 0 0 2px #fff",
          }}
        />
      </div>
    </div>
  );
}

function zoneColorForTJM(value, seuils) {
  if (value < seuils[0]) return { color: C.zRed, label: "Rouge" };
  if (value < seuils[1]) return { color: C.zOrange, label: "Orange" };
  if (value < seuils[2]) return { color: C.zGreen, label: "Vert" };
  return { color: C.zBlue, label: "Bleu" };
}

function computeMonthStats(data, monthStr) {
  const { clients, sessions, settings } = data;
  const activeClients = clients.filter((c) => c.status === "actif");
  const mrrCourant = activeClients.reduce((s, c) => s + (Number(c.mrr) || 0), 0);
  // Un mois passé est évalué avec le MRR figé de ce mois (historique), pas avec le MRR d'aujourd'hui.
  const figé = (data.mrrHistory || []).find((h) => h.month === monthStr);
  const isCurrent = monthStr === monthKey(new Date());
  const mrrActif = !isCurrent && figé ? Number(figé.mrr) || 0 : mrrCourant;
  const mrrSource = isCurrent ? "courant" : figé ? "figé" : "courant (pas d'historique pour ce mois)";
  const monthSessions = sessions.filter((s) => s.date && s.date.startsWith(monthStr));
  const prodSessions = monthSessions.filter((s) => {
    if (s.category === "rdv") return false;
    if (s.category === "livrable" && (s.value || 0) === 0) return false;
    if (!s.clients || s.clients.length === 0) return true;
    return s.clients.some((sc) => {
      const cl = clients.find((x) => x.id === sc.id);
      return cl && cl.status === "actif";
    });
  });
  const totalMinutes = prodSessions.reduce((s, x) => s + (x.duration || 0), 0);
  const totalHours = totalMinutes / 60;
  const tjmHoraire = totalHours > 0 ? mrrActif / totalHours : 0;
  const rdvMinutes = monthSessions.filter((s) => s.category === "rdv").reduce((s, x) => s + (x.duration || 0), 0);
  const allMinutes = monthSessions.reduce((s, x) => s + (x.duration || 0), 0);
  const investMinutes = allMinutes - totalMinutes - rdvMinutes;

  const byCategory = {};
  prodSessions.forEach((s) => {
    if (!byCategory[s.category]) byCategory[s.category] = { minutes: 0, value: 0 };
    byCategory[s.category].minutes += s.duration || 0;
    byCategory[s.category].value += s.value || 0;
  });
  const categoryBreakdown = Object.entries(byCategory)
    .map(([key, v]) => ({
      key,
      label: (CATEGORIES.find((c) => c.key === key) || {}).label || key,
      hours: v.minutes / 60,
      value: v.value,
      rate: v.minutes > 0 ? v.value / (v.minutes / 60) : 0,
    }))
    .sort((a, b) => b.hours - a.hours);

  return { monthSessions, totalHours, tjmHoraire, investMinutes, rdvMinutes, allMinutes, mrrActif, mrrSource, categoryBreakdown };
}

/* ============================== RADIAL GAUGE ============================== */
function polarToCartesian(cx, cy, r, angleDeg) {
  const a = (angleDeg * Math.PI) / 180;
  return { x: cx + r * Math.cos(a), y: cy - r * Math.sin(a) };
}
function arcPath(cx, cy, r, angleStart, angleEnd) {
  const start = polarToCartesian(cx, cy, r, angleStart);
  const end = polarToCartesian(cx, cy, r, angleEnd);
  const largeArc = Math.abs(angleStart - angleEnd) > 180 ? 1 : 0;
  return `M ${start.x} ${start.y} A ${r} ${r} 0 ${largeArc} 1 ${end.x} ${end.y}`;
}

function RadialGauge({ value, max, segments, label, sublabel, displayValue }) {
  const cx = 110, cy = 112, r = 88, sw = 11, gap = 3;
  const clamped = Math.max(0, Math.min(max, value));
  const needleAngle = 180 - (clamped / max) * 180;
  const needleTip = polarToCartesian(cx, cy, r - 16, needleAngle);

  return (
    <div style={{ flex: "1 1 240px", minWidth: 0 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 8 }}>
        <div className="vx-g-label" style={{ fontSize: 13, fontWeight: 500, color: C.gray }}>{label}</div>
        <div className="vx-g-sub" style={{ fontSize: 12, color: C.faint, textAlign: "right" }}>{sublabel}</div>
      </div>
      <svg viewBox="0 0 220 122" role="img" aria-label={`${label} : ${displayValue}`}
        style={{ width: "100%", maxWidth: 280, display: "block", margin: "10px auto 0" }}>
        {segments.map((seg, k) => {
          const a0 = 180 - (seg.from / max) * 180;
          const a1 = 180 - (seg.to / max) * 180;
          const start = Math.min(180, a0 - (seg.from > 0 ? gap / 2 : 0));
          const end = Math.max(0, a1 + (seg.to < max ? gap / 2 : 0));
          if (start <= end) return null;
          return <path key={k} d={arcPath(cx, cy, r, start, end)} fill="none" stroke={seg.color} strokeWidth={sw} strokeLinecap="butt" />;
        })}
        <line x1={cx} y1={cy} x2={needleTip.x} y2={needleTip.y} stroke={C.ink} strokeWidth={2.5} strokeLinecap="round" />
        <circle cx={cx} cy={cy} r={6} fill={C.ink} />
        <circle cx={cx} cy={cy} r={2.2} fill={C.card} />
      </svg>
      <div className="vx-g-value" style={{ textAlign: "center", fontSize: 34, fontWeight: 600, letterSpacing: "-0.03em", color: C.ink, marginTop: 2 }}>{displayValue}</div>
    </div>
  );
}

/* ============================== CALCULS ============================== */
function useComputed(data) {
  return useMemo(() => {
    if (!data) return null;
    const { clients, sessions, settings } = data;
    const activeClients = clients.filter((c) => c.status === "actif");
    const mrrActif = activeClients.reduce((s, c) => s + (c.mrr || 0), 0);

    const now = new Date();
    const curMonth = monthKey(now);
    const monthSessions = sessions.filter((s) => s.date && s.date.startsWith(curMonth));
    const prodSessions = monthSessions.filter((s) => {
      if (s.category === "rdv") return false;
    if (s.category === "livrable" && (s.value || 0) === 0) return false;
      if (!s.clients || s.clients.length === 0) return true;
      return s.clients.some((sc) => {
        const cl = clients.find((x) => x.id === sc.id);
        return cl && cl.status === "actif";
      });
    });
    const totalMinutes = prodSessions.reduce((s, x) => s + (x.duration || 0), 0);
    const totalHours = totalMinutes / 60;
    const tjmHoraire = totalHours > 0 ? mrrActif / totalHours : 0;

    const prospectMinutes = monthSessions.reduce((s, x) => s + (x.duration || 0), 0) - totalMinutes;

    const mrrStripe = activeClients.filter((c) => c.payment === "stripe").reduce((s, c) => s + (c.mrr || 0), 0);
    const fraisStripe = mrrStripe * (settings.stripeFeeRate / 100);
    const netEstime = mrrActif * (1 - settings.urssafRate / 100) - settings.coutsOutils - fraisStripe;

    const upsidePotentiel = clients.reduce((s, c) => {
      const pending = (c.upgrades || []).filter((u) => u.statut === "en attente");
      // gain = nouveau tarif − tarif actuel ; un upgrade déjà atteint (ou à 0 €) ne compte pas
      return s + pending.reduce((s2, u) => s2 + Math.max(0, (Number(u.montant) || 0) - (Number(c.mrr) || 0)), 0);
    }, 0);

    const capacite = { actuel: activeClients.length, max: 13 };

    return { activeClients, mrrActif, totalHours, tjmHoraire, netEstime, upsidePotentiel, capacite, curMonth, fraisStripe, prospectMinutes };
  }, [data]);
}

function computeRecommendations(data, computed) {
  if (!data || !computed) return [];
  const recos = [];
  const now = new Date();
  data.clients.forEach((c) => {
    (c.upgrades || []).forEach((u) => {
      if (u.statut === "en attente") {
        const d = daysBetween(new Date(u.date), now);
        if (d >= 30) {
          recos.push({
            id: "up-" + u.id, priority: "orange", clientId: c.id,
            text: `Relancer ${c.name} — upgrade ${euro(u.montant)} proposé il y a ${d} jours`,
          });
        }
      }
    });
    (c.echeances || []).forEach((e) => {
      const d = daysBetween(now, new Date(e.date));
      if (d <= 30 && d >= -3) {
        recos.push({
          id: "ech-" + e.id, priority: d <= 7 ? "rouge" : "orange", clientId: c.id,
          text: `${c.name} — échéance "${e.label}" ${d < 0 ? "dépassée" : `dans ${d} jours`} (${new Date(e.date).toLocaleDateString("fr-FR")})`,
        });
      }
    });
    if (c.signal) {
      recos.push({ id: "sig-" + c.id, priority: "jaune", clientId: c.id, text: `${c.name} — signal : ${c.signal}` });
    }
  });

  if (!data.settings.rcProSouscrite && computed.mrrActif >= 900) {
    recos.push({ id: "rcpro", priority: "rouge", text: `RC Pro non souscrite — MRR à ${euro(computed.mrrActif)}, seuil 1000€ proche` });
  }
  if (computed.capacite.actuel >= 11) {
    recos.push({ id: "cap", priority: "orange", text: `Capacité : ${computed.capacite.actuel}/${computed.capacite.max} clients actifs — approche du plafond` });
  }
  data.reminders.filter((r) => !r.done).forEach((r) => {
    const cl = r.clientId && data.clients.find((c) => c.id === r.clientId);
    const text = cl ? `${cl.name.split(" / ")[0]} — ${r.text}` : r.text;
    recos.push({ id: "rem-" + r.id, priority: "jaune", clientId: r.clientId || null, text, manual: true, reminderId: r.id });
  });

  const order = { rouge: 0, orange: 1, jaune: 2 };
  return recos.sort((a, b) => order[a.priority] - order[b.priority]);
}

const PRIORITY_STYLE = {
  rouge: { accent: C.zRed, label: "Urgent" },
  orange: { accent: C.zOrange, label: "À traiter" },
  jaune: { accent: C.faint, label: "À noter" },
};

/* ============================== UI ATOMS ============================== */
function Card({ children, style }) {
  return (
    <div style={{ background: C.card, borderRadius: 14, border: `1px solid ${C.line}`, padding: 20, ...style }}>
      {children}
    </div>
  );
}
function SectionTitle({ children, right }) {
  return (
    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14, gap: 12 }}>
      <h2 style={{ margin: 0, fontSize: 15, fontWeight: 600, color: C.ink, letterSpacing: "-0.01em" }}>{children}</h2>
      {right}
    </div>
  );
}
function Badge({ children, color, bg }) {
  return (
    <span style={{
      fontSize: 11, fontWeight: 500, padding: "2px 9px 2px 7px", borderRadius: 999,
      background: bg, color, display: "inline-flex", alignItems: "center", gap: 6,
    }}>
      <span style={{ width: 6, height: 6, borderRadius: "50%", background: color, display: "inline-block" }} />
      {children}
    </span>
  );
}
function Btn({ children, onClick, variant = "primary", small, style, type }) {
  const base = {
    cursor: "pointer", fontFamily: FONT, fontWeight: 500,
    fontSize: small ? 12 : 13, padding: small ? "6px 11px" : "9px 15px",
    borderRadius: 10, display: "inline-flex", alignItems: "center", gap: 7, lineHeight: 1.2,
    border: "1px solid transparent",
  };
  const variants = {
    primary: { background: C.ink, color: "#fff" },
    ghost: { background: C.card, color: C.ink, border: `1px solid ${C.line}` },
    danger: { background: C.card, color: C.red, border: `1px solid ${C.redBg}` },
  };
  return (
    <button type={type || "button"} className="vx-btn" onClick={onClick} style={{ ...base, ...variants[variant], ...style }}>
      {children}
    </button>
  );
}
function Field({ label, children }) {
  return (
    <label style={{ display: "flex", flexDirection: "column", gap: 5, fontSize: 12, color: C.gray, fontWeight: 500 }}>
      {label}
      {children}
    </label>
  );
}
const inputStyle = {
  fontFamily: FONT, fontSize: 14, padding: "8px 11px", borderRadius: 10,
  border: `1px solid ${C.line}`, color: C.ink, background: C.card,
};

/* ============================== DASHBOARD TAB ============================== */
/* ============================== SEUILS FISCAUX ============================== */
// CA de l'année : mois passés = CA encaissé saisi (à défaut, MRR figé du mois) ;
// mois en cours et à venir = CA saisi, à défaut MRR actuel (projection à MRR constant).
function computeCaYear(data, year, curMonth, mrrActif) {
  const hist = data.caHistory || [];
  const mrrHist = data.mrrHistory || [];
  const encAll = data.encaissements || [];
  let passe = 0, estime = 0, restants = 0;
  for (let m = 1; m <= 12; m++) {
    const key = `${year}-${String(m).padStart(2, "0")}`;
    const saisi = hist.find((h) => h.month === key);
    const enc = encAll.filter((e) => e.month === key);
    if (key < curMonth) {
      // priorité : CA saisi à la main > paiements encaissés > MRR figé du mois
      const v = saisi ? Number(saisi.ca) || 0
        : enc.length ? enc.filter((e) => e.paid).reduce((s, e) => s + (Number(e.amount) || 0), 0)
        : Number((mrrHist.find((h) => h.month === key) || {}).mrr) || 0;
      passe += v;
      estime += v;
    } else {
      restants += 1;
      const lignes = enc.reduce((s, e) => s + (Number(e.amount) || 0), 0);
      estime += saisi ? Number(saisi.ca) || 0 : Math.max(lignes, mrrActif);
    }
  }
  return { passe, estime, restants };
}

function SeuilsFiscauxCard({ data, computed }) {
  const st = { ...defaultSettings, ...data.settings };
  const curYear = new Date().getFullYear();
  const years = [...new Set([curYear, curYear + 1])];
  const [year, setYear] = useState(years.includes(2027) ? 2027 : curYear);
  const { passe, estime, restants } = computeCaYear(data, year, computed.curMonth, computed.mrrActif);
  const rows = [
    { label: "Repère prudent (versement libératoire)", val: st.caRepereLiberatoire },
    { label: "Plafond haut estimé (versement libératoire)", val: st.caPlafondMax },
    { label: "Franchise de TVA", val: st.seuilTva },
  ];
  const mrrMoyenAutorise = restants > 0 ? Math.max(0, (st.caRepereLiberatoire - passe) / restants) : null;
  return (
    <Card>
      <SectionTitle right={
        <select style={inputStyle} value={year} onChange={(e) => setYear(parseInt(e.target.value, 10))} aria-label="Année">
          {years.map((y) => <option key={y} value={y}>{y}</option>)}
        </select>
      }>Seuils fiscaux</SectionTitle>
      <div style={{ fontSize: 12, color: C.gray, margin: "-6px 0 14px", lineHeight: 1.5 }}>
        CA estimé {year} : <b style={{ color: C.ink }}>{euro(estime)}</b>
        {" "}(CA déjà acquis {euro(passe)}, puis MRR actuel de {euro(computed.mrrActif)} pour les {restants} mois restants ou saisis dans Réglages).
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
        {rows.map((r) => {
          const pct = r.val > 0 ? (estime / r.val) * 100 : 0;
          const over = estime > r.val;
          // vert < 70 %, jaune 70-90 %, orange 90-100 %, rouge si dépassé
          const color = over ? C.zRed : pct >= 90 ? C.zOrange : pct >= 70 ? "#F2C230" : C.zGreen;
          const textColor = over ? C.zRed : pct >= 90 ? C.orangeText : pct >= 70 ? "#8A6500" : C.green;
          const status = over ? `dépassé de ${euro(estime - r.val)}` : `marge ${euro(r.val - estime)}`;
          return (
            <div key={r.label}>
              <div style={{ display: "flex", justifyContent: "space-between", gap: 10, flexWrap: "wrap", fontSize: 13, color: C.ink }}>
                <span style={{ fontWeight: 600 }}>{r.label}</span>
                <span style={{ color: textColor }}>{euro(estime)} / {euro(r.val)} · {status}</span>
              </div>
              <div style={{ height: 10, background: C.sunken, borderRadius: 6, marginTop: 6, overflow: "hidden" }}>
                <div style={{ width: `${Math.min(100, pct)}%`, height: 10, background: color, borderRadius: 6 }} />
              </div>
              <div style={{ fontSize: 11, color: C.faint, marginTop: 4 }}>Équivaut à {euro(r.val / 12)} de MRR constant sur 12 mois</div>
            </div>
          );
        })}
      </div>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", fontSize: 11, color: C.gray, marginTop: 14 }}>
        {[["Vert", C.zGreen, "moins de 70 %"], ["Jaune", "#F2C230", "70 à 90 %"], ["Orange", C.zOrange, "90 à 100 %"], ["Rouge", C.zRed, "dépassé"]].map(([n, col, t]) => (
          <span key={n} style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
            <span style={{ width: 10, height: 10, borderRadius: 3, background: col }} />{n} : {t}
          </span>
        ))}
      </div>
      {mrrMoyenAutorise !== null && (
        <div style={{ fontSize: 13, color: C.ink, marginTop: 16, padding: "10px 12px", background: C.sunken, borderRadius: 10, lineHeight: 1.5 }}>
          Pour rester sous le repère prudent, le CA moyen doit rester à <b>{euro(mrrMoyenAutorise)} par mois</b> sur les {restants} mois restants de {year}.
        </div>
      )}
      <div style={{ fontSize: 11, color: C.faint, marginTop: 12, lineHeight: 1.5 }}>
        Le CA de l'année N conditionne le versement libératoire de l'année N+2 (le CA 2027 joue sur 2029). Franchise de TVA : 37 500 € pour les prestations de services. Les repères sont des estimations à valider avec un expert-comptable ; ajustables dans Réglages.
      </div>
    </Card>
  );
}

const PIE_COLORS = ["#FF8C00", "#3A6BD6", "#2F9E5E", "#F2C230", "#8E5BD6", "#D64541", "#17A2B8", "#E667A0", "#7A8B3A", "#5B6275", "#B07A4A", "#2D4A8A"];

const clientColor = (clients, name) => {
  const i = (clients || []).findIndex((c) => c.name === name);
  return i >= 0 ? PIE_COLORS[i % PIE_COLORS.length] : "#B8BCC8";
};

function ConcentrationCard({ data, computed }) {
  const [view, setView] = useState("client");
  const colorOf = (sl, i) => (view === "client" ? clientColor(data.clients, sl.name) : PIE_COLORS[i % PIE_COLORS.length]);
  const actifs = (computed.activeClients || []).filter((c) => (Number(c.mrr) || 0) > 0);
  const total = actifs.reduce((s, c) => s + (Number(c.mrr) || 0), 0);
  const groups = {};
  actifs.forEach((c) => {
    const key = view === "client" ? c.name : ((c.sector || "").trim() || "Non renseigné");
    groups[key] = (groups[key] || 0) + (Number(c.mrr) || 0);
  });
  const slices = Object.entries(groups)
    .map(([name, value]) => ({ name, value, pct: total > 0 ? (value / total) * 100 : 0 }))
    .sort((a, b) => b.value - a.value);
  const top = slices[0];
  // vert < 20 %, jaune 20-25 %, orange 25-35 %, rouge au-delà
  const tone = (pct) => (pct > 35 ? [C.zRed, C.red] : pct > 25 ? [C.zOrange, C.orangeText] : pct >= 20 ? ["#F2C230", "#8A6500"] : [C.zGreen, C.green]);
  const [, topText] = top ? tone(top.pct) : [null, C.ink];
  const unit = view === "client" ? "client" : "secteur";
  return (
    <Card>
      <SectionTitle right={
        <select style={inputStyle} value={view} onChange={(e) => setView(e.target.value)} aria-label="Vue">
          <option value="client">Par client</option>
          <option value="secteur">Par secteur</option>
        </select>
      }>Dépendance du MRR</SectionTitle>
      {slices.length === 0 ? (
        <div style={{ fontSize: 12, color: C.gray, padding: "8px 0" }}>Aucun client actif avec un MRR : le camembert apparaîtra dès la première saisie.</div>
      ) : (
        <>
          <div style={{ display: "flex", gap: 20, flexWrap: "wrap", alignItems: "center" }}>
            <div style={{ width: 200, height: 200, flexShrink: 0 }}>
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={slices} dataKey="value" nameKey="name" innerRadius={52} outerRadius={92} paddingAngle={1} stroke={C.card} strokeWidth={2}>
                    {slices.map((sl, i) => <Cell key={sl.name} fill={colorOf(sl, i)} />)}
                  </Pie>
                  <Tooltip formatter={(v, n) => [`${euro(v)} (${total > 0 ? Math.round((v / total) * 100) : 0} %)`, n]} contentStyle={{ fontFamily: FONT, fontSize: 12, borderRadius: 10, border: `1px solid ${C.line}`, boxShadow: "none" }} />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div style={{ flex: 1, minWidth: 220, display: "flex", flexDirection: "column", gap: 6 }}>
              {slices.map((sl, i) => (
                <div key={sl.name} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, color: C.ink }}>
                  <span style={{ width: 10, height: 10, borderRadius: 3, background: colorOf(sl, i), flexShrink: 0 }} />
                  <span style={{ flex: 1, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{sl.name}</span>
                  <span style={{ color: C.gray }}>{euro(sl.value)}</span>
                  <span style={{ width: 44, textAlign: "right", fontWeight: 600, color: tone(sl.pct)[1] }}>{Math.round(sl.pct)} %</span>
                </div>
              ))}
            </div>
          </div>
          <div style={{ fontSize: 13, color: C.ink, marginTop: 14, padding: "10px 12px", background: C.sunken, borderRadius: 10, lineHeight: 1.5 }}>
            Le plus gros {unit} pèse <b style={{ color: topText }}>{Math.round(top.pct)} % du MRR</b> ({top.name}, {euro(top.value)} sur {euro(total)}).
            {" "}{top.pct > 35 ? "Dépendance forte : perdre ce poste ferait chuter le revenu." : top.pct > 25 ? "À surveiller : viser moins de 25 %." : top.pct >= 20 ? "Limite haute : au-delà de 25 %, la dépendance devient sensible." : "Répartition saine (moins de 20 %)."}
          </div>
          <div style={{ display: "flex", gap: 14, flexWrap: "wrap", fontSize: 11, color: C.gray, marginTop: 12 }}>
            {[["Vert", C.zGreen, "moins de 20 %"], ["Jaune", "#F2C230", "20 à 25 %"], ["Orange", C.zOrange, "25 à 35 %"], ["Rouge", C.zRed, "plus de 35 %"]].map(([n, col, t]) => (
              <span key={n} style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                <span style={{ width: 10, height: 10, borderRadius: 3, background: col }} />{n} : {t}
              </span>
            ))}
          </div>
        </>
      )}
      <div style={{ fontSize: 11, color: C.faint, marginTop: 12, lineHeight: 1.5 }}>
        Calculé sur les clients au statut « actif ». Le camembert se met à jour dès que vous modifiez un MRR, un statut ou un secteur dans la fiche client.
      </div>
    </Card>
  );
}

const fmtDuree = (min) => `${Math.floor(min / 60)} h ${String(Math.round(min % 60)).padStart(2, "0")}`;

function TempsClientCard({ data, computed }) {
  const months = useMemo(() => {
    const set = new Set([computed.curMonth]);
    data.sessions.forEach((s) => { if (s.date) set.add(s.date.slice(0, 7)); });
    return [...set].sort().reverse();
  }, [data.sessions, computed.curMonth]);
  const [period, setPeriod] = useState(computed.curMonth);
  const minutes = {};
  let total = 0;
  const add = (name, m) => { minutes[name] = (minutes[name] || 0) + m; };
  data.sessions
    .filter((s) => s.date && (period === "all" || s.date.startsWith(period)))
    .forEach((s) => {
      const d = Number(s.duration) || 0;
      if (d <= 0) return;
      total += d;
      const cl = s.clients || [];
      if (cl.length === 0) { add("Sans client précis", d); return; }
      // posts : répartition au prorata du nombre de posts ; sinon à parts égales entre les clients de la session
      const wts = cl.map((x) => ((s.category === "posts" || s.category === "geoposts") && x.count > 0 ? x.count : 1));
      const sum = wts.reduce((a, b) => a + b, 0);
      cl.forEach((x, i) => {
        const cur = data.clients.find((c) => c.id === x.id);
        add(cur ? cur.name : x.name || "Client supprimé", (d * wts[i]) / sum);
      });
    });
  const mrrTotal = computed.mrrActif || 0;
  const mrrPct = {};
  (computed.activeClients || []).forEach((c) => { if (mrrTotal > 0) mrrPct[c.name] = ((Number(c.mrr) || 0) / mrrTotal) * 100; });
  const slices = Object.entries(minutes)
    .map(([name, value]) => {
      const pct = total > 0 ? (value / total) * 100 : 0;
      return { name, value, pct, mrr: mrrPct[name], gap: mrrPct[name] !== undefined ? pct - mrrPct[name] : null };
    })
    .sort((a, b) => b.value - a.value);
  const heavy = slices.filter((x) => x.gap !== null && x.gap > 5).sort((a, b) => b.gap - a.gap)[0];
  const label = period === "all" ? "tous les mois" : monthLabel(period);
  return (
    <Card>
      <SectionTitle right={
        <select style={inputStyle} value={period} onChange={(e) => setPeriod(e.target.value)} aria-label="Période">
          {months.map((m) => <option key={m} value={m}>{monthLabel(m)}</option>)}
          <option value="all">Tous les mois</option>
        </select>
      }>Temps passé par client</SectionTitle>
      {slices.length === 0 ? (
        <div style={{ fontSize: 12, color: C.gray, padding: "8px 0" }}>Aucune session saisie sur cette période : le camembert apparaîtra dès la première saisie de temps.</div>
      ) : (
        <>
          <div style={{ display: "flex", gap: 20, flexWrap: "wrap", alignItems: "center" }}>
            <div style={{ width: 200, height: 200, flexShrink: 0 }}>
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={slices} dataKey="value" nameKey="name" innerRadius={52} outerRadius={92} paddingAngle={1} stroke={C.card} strokeWidth={2}>
                    {slices.map((sl) => <Cell key={sl.name} fill={clientColor(data.clients, sl.name)} />)}
                  </Pie>
                  <Tooltip formatter={(v, n) => [`${fmtDuree(v)} (${total > 0 ? Math.round((v / total) * 100) : 0} %)`, n]} contentStyle={{ fontFamily: FONT, fontSize: 12, borderRadius: 10, border: `1px solid ${C.line}`, boxShadow: "none" }} />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div style={{ flex: 1, minWidth: 240, display: "flex", flexDirection: "column", gap: 6 }}>
              {slices.map((sl) => (
                <div key={sl.name} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, color: C.ink }}>
                  <span style={{ width: 10, height: 10, borderRadius: 3, background: clientColor(data.clients, sl.name), flexShrink: 0 }} />
                  <span style={{ flex: 1, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{sl.name}</span>
                  <span style={{ color: C.gray }}>{fmtDuree(sl.value)}</span>
                  <span style={{ width: 44, textAlign: "right", fontWeight: 600, color: sl.gap !== null && sl.gap > 5 ? C.orangeText : C.ink }}>{Math.round(sl.pct)} %</span>
                  <span style={{ width: 62, textAlign: "right", fontSize: 11, color: C.faint }}>{sl.mrr !== undefined ? `MRR ${Math.round(sl.mrr)} %` : ""}</span>
                </div>
              ))}
            </div>
          </div>
          <div style={{ fontSize: 13, color: C.ink, marginTop: 14, padding: "10px 12px", background: C.sunken, borderRadius: 10, lineHeight: 1.5 }}>
            {fmtDuree(total)} saisies sur {label}.
            {heavy
              ? <> <b style={{ color: C.orangeText }}>{heavy.name}</b> prend {Math.round(heavy.pct)} % du temps pour {Math.round(heavy.mrr)} % du MRR : c'est le client le moins rentable en temps.</>
              : " Aucun client ne prend nettement plus de temps que sa part de MRR."}
          </div>
        </>
      )}
      <div style={{ fontSize: 11, color: C.faint, marginTop: 12, lineHeight: 1.5 }}>
        Toutes les sessions comptent, RDV compris. Une session partagée entre plusieurs clients est répartie à parts égales (au prorata du nombre de posts pour les posts). Le pourcentage en orange signale un client qui prend plus de 5 points de temps au-delà de sa part de MRR.
      </div>
    </Card>
  );
}

function DashboardTab({ data, computed, recos, onToggleReminder, onNavigate, save, notify }) {
  const tjmMax = Math.max(80, data.settings.tjmSeuils[2] * 1.5); // échelle fixe : au-delà, l'aiguille reste en butée
  const tjmZone = zoneColorForTJM(computed.tjmHoraire, data.settings.tjmSeuils);
  const [s0, s1, s2] = data.settings.tjmSeuils;

  const history = [...data.mrrHistory].sort((a, b) => (a.month > b.month ? 1 : -1));

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
      <FocusCard data={data} save={save} notify={notify} onNavigate={onNavigate} />
      <RevueCard data={data} computed={computed} onNavigate={onNavigate} />
      {/* JAUGES + INDICATEURS */}
      <Card style={{ padding: "22px 24px 20px" }}>
        <div className="vx-gauges" style={{ display: "flex", gap: 36, flexWrap: "wrap" }}>
          <RadialGauge
            value={computed.mrrActif}
            max={data.settings.mrrObjectifPrincipal}
            segments={[
              { from: 0, to: data.settings.mrrObjectifPhase1, color: C.zOrange },
              { from: data.settings.mrrObjectifPhase1, to: data.settings.mrrObjectifPrincipal, color: C.zGreen },
            ]}
            label="MRR actif"
            sublabel={`${Math.round((computed.mrrActif / data.settings.mrrObjectifPrincipal) * 100)} % de ${euro(data.settings.mrrObjectifPrincipal)}`}
            displayValue={euro(computed.mrrActif)}
          />
          <RadialGauge
            value={computed.tjmHoraire}
            max={tjmMax}
            segments={[
              { from: 0, to: s0, color: C.zRed },
              { from: s0, to: s1, color: C.zOrange },
              { from: s1, to: s2, color: C.zGreen },
              { from: s2, to: tjmMax, color: C.zBlue },
            ]}
            label="Taux horaire du mois"
            sublabel={`Zone ${{ Rouge: "rouge", Orange: "orange", Vert: "verte", Bleu: "bleue" }[tjmZone.label]}`}
            displayValue={`${euro1(computed.tjmHoraire)}/h`}
          />
        </div>

        <div className="vx-stats" style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", marginTop: 22, borderTop: `1px solid ${C.line}` }}>
          {(() => {
            const prev = [...data.mrrHistory].filter((h) => h.month < computed.curMonth).sort((a, b) => (a.month < b.month ? 1 : -1))[0];
            const delta = prev ? computed.mrrActif - Number(prev.mrr) : null;
            return [
              { label: "Net estimé", value: euro(computed.netEstime), sub: "par mois, après charges" },
              { label: "Upside potentiel", value: euro(computed.upsidePotentiel), sub: "upgrades en attente" },
              { label: "Capacité", value: `${computed.capacite.actuel} / ${computed.capacite.max}`, sub: "clients actifs" },
              {
                label: "Évolution",
                value: delta === null ? "–" : `${delta >= 0 ? "+" : "−"}${euro(Math.abs(delta))}`,
                sub: prev ? `vs ${monthLabel(prev.month)}` : "pas encore d'historique",
                color: delta === null ? C.ink : delta >= 0 ? C.green : C.red,
              },
            ];
          })().map((m, k) => (
            <div key={k} className="vx-stat" style={{ padding: "16px 16px 0", borderLeft: k > 0 ? `1px solid ${C.line}` : "none" }}>
              <div style={{ fontSize: 12, color: C.gray }}>{m.label}</div>
              <div style={{ fontSize: 21, fontWeight: 600, letterSpacing: "-0.02em", color: m.color || C.ink, marginTop: 3 }}>{m.value}</div>
              <div style={{ fontSize: 12, color: C.faint, marginTop: 2 }}>{m.sub}</div>
            </div>
          ))}
        </div>
      </Card>

      <SeuilsFiscauxCard data={data} computed={computed} />

      <ConcentrationCard data={data} computed={computed} />

      <TempsClientCard data={data} computed={computed} />

      {/* HISTORIQUE */}
      <Card>
        <SectionTitle>Évolution du MRR</SectionTitle>
        {history.length < 2 ? (
          <div style={{ fontSize: 12, color: C.gray, padding: "20px 0" }}>
            La courbe apparaîtra dès le deuxième mois : le MRR de chaque mois est désormais enregistré automatiquement.
          </div>
        ) : (
          <div style={{ height: 220 }}>
            <ResponsiveContainer width="100%" height="100%">
              <LineChart data={history.map((h) => ({ ...h, label: monthLabel(h.month) }))} margin={{ top: 8, right: 24, left: 0, bottom: 0 }}>
                <CartesianGrid stroke={C.line} vertical={false} />
                <XAxis dataKey="label" tick={{ fontSize: 11, fill: C.gray }} axisLine={{ stroke: C.line }} tickLine={false} />
                <YAxis tick={{ fontSize: 11, fill: C.gray }} axisLine={false} tickLine={false} width={50} />
                <Tooltip formatter={(v) => [euro(v), "MRR"]} contentStyle={{ fontFamily: FONT, fontSize: 12, borderRadius: 10, border: `1px solid ${C.line}`, boxShadow: "none" }} />
                <Line type="monotone" dataKey="mrr" stroke={C.orange} strokeWidth={2.5} dot={{ r: 3, fill: C.card, stroke: C.orange, strokeWidth: 2 }} activeDot={{ r: 5 }} />
              </LineChart>
            </ResponsiveContainer>
          </div>
        )}
      </Card>

      {/* RECOMMANDATIONS */}
      <Card>
        <SectionTitle right={<span style={{ fontSize: 12, color: C.faint }}>{recos.length} en cours</span>}>À traiter</SectionTitle>
        {recos.length === 0 ? (
          <div style={{ fontSize: 12, color: C.gray, padding: "8px 0" }}>Rien à traiter pour l'instant.</div>
        ) : (
          <div style={{ display: "flex", flexDirection: "column" }}>
            {recos.map((r, i) => {
              const style = PRIORITY_STYLE[r.priority];
              return (
                <div key={r.id} style={{
                  display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10,
                  padding: "11px 4px 11px 14px", borderLeft: `3px solid ${style.accent}`,
                  borderTop: i > 0 ? `1px solid ${C.line}` : "none",
                }}>
                  <div style={{ fontSize: 13.5, color: C.ink, lineHeight: 1.5 }}>
                    <span style={{ fontSize: 11, fontWeight: 600, color: style.accent, marginRight: 8 }}>{style.label}</span>
                    {r.text}
                  </div>
                  {r.manual && (
                    <button onClick={() => onToggleReminder(r.reminderId)} style={{ border: `1px solid ${C.line}`, background: "#fff", borderRadius: 8, padding: 5, cursor: "pointer", flexShrink: 0 }}>
                      <Check size={13} color={C.gray} />
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        )}
      </Card>
    </div>
  );
}

/* ============================== CLIENTS TAB ============================== */
const STATUS_STYLE = {
  actif: { bg: C.greenBg, text: C.green, label: "Actif" },
  prospect: { bg: C.blueBg, text: C.blue, label: "Prospect" },
  standby: { bg: "#fef9c3", text: "#854d0e", label: "Standby" },
  perdu: { bg: C.redBg, text: C.red, label: "Perdu" },
};

function ClientDrawer({ client, onSave, onClose, onDelete, data, save, notify }) {
  const [c, setC] = useState(client);
  const set = (k, v) => setC((prev) => ({ ...prev, [k]: v }));

  const addUpgrade = () => set("upgrades", [...(c.upgrades || []), { id: uid(), montant: 0, date: todayISO(), statut: "en attente", label: "" }]);
  const updUpgrade = (id, patch) => set("upgrades", c.upgrades.map((u) => (u.id === id ? { ...u, ...patch } : u)));
  const rmUpgrade = (id) => set("upgrades", c.upgrades.filter((u) => u.id !== id));

  const addEcheance = () => set("echeances", [...(c.echeances || []), { id: uid(), label: "", date: todayISO() }]);
  const updEcheance = (id, patch) => set("echeances", c.echeances.map((e) => (e.id === id ? { ...e, ...patch } : e)));
  const rmEcheance = (id) => set("echeances", c.echeances.filter((e) => e.id !== id));

  const addMeeting = () => set("meetings", [...(c.meetings || []), { id: uid(), date: todayISO(), subject: "" }]);
  const updMeeting = (id, patch) => set("meetings", c.meetings.map((m) => (m.id === id ? { ...m, ...patch } : m)));
  const rmMeeting = (id) => set("meetings", c.meetings.filter((m) => m.id !== id));

  return (
    <div style={{
      position: "fixed", inset: 0, background: "rgba(26,26,46,0.4)", zIndex: 50,
      display: "flex", justifyContent: "flex-end",
    }} onClick={onClose}>
      <div
        style={{ width: "min(480px, 100%)", background: "#fff", height: "100%", overflowY: "auto", padding: 24 }}
        onClick={(e) => e.stopPropagation()}
      >
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
          <div style={{ fontSize: 16, fontWeight: 600, color: C.ink }}>{client.id ? "Fiche client" : "Nouveau contact"}</div>
          <button onClick={onClose} style={{ border: "none", background: "transparent", cursor: "pointer" }}><X size={18} /></button>
        </div>

        {client.id && data && <ClientOverview client={client} data={data} save={save} notify={notify} />}

        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          <Field label="Nom / entreprise">
            <input style={inputStyle} value={c.name} onChange={(e) => set("name", e.target.value)} />
          </Field>
          <div style={{ display: "flex", gap: 10 }}>
            <Field label="Secteur"><input style={inputStyle} value={c.sector} onChange={(e) => set("sector", e.target.value)} /></Field>
            <Field label="Zone"><input style={inputStyle} value={c.zone} onChange={(e) => set("zone", e.target.value)} /></Field>
          </div>
          <div style={{ display: "flex", gap: 10 }}>
            <Field label="Statut">
              <select style={inputStyle} value={c.status} onChange={(e) => set("status", e.target.value)}>
                <option value="prospect">Prospect</option>
                <option value="actif">Actif</option>
                <option value="standby">Standby</option>
                <option value="perdu">Perdu</option>
              </select>
            </Field>
            <Field label="MRR (€)"><input type="number" style={inputStyle} value={c.mrr} onChange={(e) => set("mrr", parseFloat(e.target.value) || 0)} /></Field>
          </div>
          <div style={{ display: "flex", gap: 10 }}>
            <Field label="Paiement">
              <select style={inputStyle} value={c.payment} onChange={(e) => set("payment", e.target.value)}>
                <option value="">—</option>
                <option value="stripe">Stripe (CB)</option>
                <option value="virement">Virement</option>
              </select>
            </Field>
            <Field label="Posts / semaine">
              <input type="number" style={{ ...inputStyle, ...(c.status === "actif" && !(Number(c.postsPerWeek) > 0) ? { borderColor: C.zRed } : {}) }} value={c.postsPerWeek} onChange={(e) => set("postsPerWeek", parseFloat(e.target.value) || 0)} />
              {c.status === "actif" && !(Number(c.postsPerWeek) > 0) && <span style={{ fontSize: 11, color: C.red, fontWeight: 400 }}>Obligatoire pour valoriser ses posts</span>}
            </Field>
          </div>
          <Field label="Source (si prospect)"><input style={inputStyle} value={c.source || ""} onChange={(e) => set("source", e.target.value)} /></Field>
          <Field label="Dernier contact"><input type="date" style={inputStyle} value={c.lastContact || ""} onChange={(e) => set("lastContact", e.target.value)} /></Field>
          <Field label="Signal détecté"><input style={inputStyle} value={c.signal || ""} onChange={(e) => set("signal", e.target.value)} placeholder="ex: intérêt exprimé pour upgrade" /></Field>
          <Field label="Notes"><textarea style={{ ...inputStyle, minHeight: 60 }} value={c.notes || ""} onChange={(e) => set("notes", e.target.value)} /></Field>

          {/* UPGRADES */}
          <div style={{ marginTop: 8 }}>
            <SectionTitle right={<Btn small variant="ghost" onClick={addUpgrade}><Plus size={12} />Ajouter</Btn>}>Upgrades</SectionTitle>
            {(c.upgrades || []).map((u) => (
              <div key={u.id} style={{ display: "flex", gap: 6, marginBottom: 6, alignItems: "center" }}>
                <input style={{ ...inputStyle, flex: 1 }} placeholder="Libellé" value={u.label} onChange={(e) => updUpgrade(u.id, { label: e.target.value })} />
                <input type="number" style={{ ...inputStyle, width: 70 }} value={u.montant} onChange={(e) => updUpgrade(u.id, { montant: parseFloat(e.target.value) || 0 })} />
                <select style={{ ...inputStyle, width: 100 }} value={u.statut} onChange={(e) => updUpgrade(u.id, { statut: e.target.value })}>
                  <option value="en attente">En attente</option>
                  <option value="accepté">Accepté</option>
                  <option value="refusé">Refusé</option>
                </select>
                <button onClick={() => rmUpgrade(u.id)} style={{ border: "none", background: "transparent", cursor: "pointer" }}><Trash2 size={14} color={C.red} /></button>
              </div>
            ))}
          </div>

          {/* ECHEANCES */}
          <div style={{ marginTop: 8 }}>
            <SectionTitle right={<Btn small variant="ghost" onClick={addEcheance}><Plus size={12} />Ajouter</Btn>}>Échéances</SectionTitle>
            {(c.echeances || []).map((e) => (
              <div key={e.id} style={{ display: "flex", gap: 6, marginBottom: 6, alignItems: "center" }}>
                <input style={{ ...inputStyle, flex: 1 }} placeholder="Libellé" value={e.label} onChange={(ev) => updEcheance(e.id, { label: ev.target.value })} />
                <input type="date" style={{ ...inputStyle, width: 140 }} value={e.date} onChange={(ev) => updEcheance(e.id, { date: ev.target.value })} />
                <button onClick={() => rmEcheance(e.id)} style={{ border: "none", background: "transparent", cursor: "pointer" }}><Trash2 size={14} color={C.red} /></button>
              </div>
            ))}
          </div>

          {/* RENDEZ-VOUS */}
          <div style={{ marginTop: 8 }}>
            <SectionTitle right={<Btn small variant="ghost" onClick={addMeeting}><Plus size={12} />Ajouter</Btn>}>
              Rendez-vous / échanges (hors TJM)
            </SectionTitle>
            {(c.meetings || []).length === 0 && (
              <div style={{ fontSize: 11, color: C.gray, marginBottom: 6 }}>Aucun rdv tracé pour l'instant.</div>
            )}
            {(c.meetings || []).map((m) => (
              <div key={m.id} style={{ display: "flex", gap: 6, marginBottom: 6, alignItems: "center" }}>
                <input type="date" style={{ ...inputStyle, width: 140 }} value={m.date} onChange={(e) => updMeeting(m.id, { date: e.target.value })} />
                <input style={{ ...inputStyle, flex: 1 }} placeholder="Sujet échangé" value={m.subject} onChange={(e) => updMeeting(m.id, { subject: e.target.value })} />
                <button onClick={() => rmMeeting(m.id)} style={{ border: "none", background: "transparent", cursor: "pointer" }}><Trash2 size={14} color={C.red} /></button>
              </div>
            ))}
          </div>

          <div style={{ display: "flex", gap: 8, marginTop: 16 }}>
            <Btn onClick={() => onSave(c)}>Enregistrer</Btn>
            {client.id && <Btn variant="danger" onClick={() => onDelete(c.id)}><Trash2 size={13} />Supprimer</Btn>}
          </div>
        </div>
      </div>
    </div>
  );
}

function ClientsTab({ data, save, notify }) {
  const [filter, setFilter] = useState("tous");
  const [editing, setEditing] = useState(null);

  const filtered = data.clients.filter((c) => filter === "tous" || c.status === filter);

  const upsert = (c) => {
    const exists = data.clients.some((x) => x.id === c.id);
    const clients = exists ? data.clients.map((x) => (x.id === c.id ? c : x)) : [...data.clients, { ...c, id: uid() }];
    save({ ...data, clients });
    setEditing(null);
  };
  const remove = (id) => {
    save({ ...data, clients: data.clients.filter((c) => c.id !== id) });
    setEditing(null);
  };

  const exportExcel = () => {
    const wb = XLSX.utils.book_new();
    const clientsSheet = data.clients.map((c) => ({
      Nom: c.name, Statut: c.status, Secteur: c.sector, Zone: c.zone, MRR: c.mrr,
      Paiement: c.payment, "Posts/semaine": c.postsPerWeek, "Dernier contact": c.lastContact,
      Notes: c.notes, Signal: c.signal || "",
      Upgrades: (c.upgrades || []).map((u) => `${u.label} ${u.montant}€ (${u.statut})`).join(" | "),
      Echeances: (c.echeances || []).map((e) => `${e.label} — ${e.date}`).join(" | "),
      RDV: (c.meetings || []).map((m) => `${m.date} : ${m.subject}`).join(" | "),
    }));
    const sessionsSheet = data.sessions.map((s) => ({
      Date: s.date, Catégorie: s.category, "Durée (min)": s.duration, Valeur: s.value, Note: s.note || "",
      Clients: (s.clients || []).map((x) => x.name).join(", "),
    }));
    const mrrSheet = data.mrrHistory.map((h) => ({ Mois: h.month, MRR: h.mrr }));
    const remindersSheet = data.reminders.map((r) => ({ Texte: r.text, Date: r.date || "", Fait: r.done ? "Oui" : "Non" }));
    const settingsSheet = [
      { Paramètre: "Seuil TJM rouge/orange", Valeur: data.settings.tjmSeuils[0] },
      { Paramètre: "Seuil TJM orange/vert", Valeur: data.settings.tjmSeuils[1] },
      { Paramètre: "Seuil TJM vert/bleu", Valeur: data.settings.tjmSeuils[2] },
      { Paramètre: "Objectif MRR Phase 1", Valeur: data.settings.mrrObjectifPhase1 },
      { Paramètre: "Objectif MRR cible", Valeur: data.settings.mrrObjectifPrincipal },
      { Paramètre: "Taux URSSAF (%)", Valeur: data.settings.urssafRate },
      { Paramètre: "Coûts outils (€)", Valeur: data.settings.coutsOutils },
      { Paramètre: "Frais Stripe (%)", Valeur: data.settings.stripeFeeRate },
      { Paramètre: "RC Pro souscrite", Valeur: data.settings.rcProSouscrite ? "Oui" : "Non" },
    ];
    wb.SheetNames.push("Clients"); wb.Sheets["Clients"] = XLSX.utils.json_to_sheet(clientsSheet);
    wb.SheetNames.push("Temps"); wb.Sheets["Temps"] = XLSX.utils.json_to_sheet(sessionsSheet);
    wb.SheetNames.push("Historique MRR"); wb.Sheets["Historique MRR"] = XLSX.utils.json_to_sheet(mrrSheet);
    wb.SheetNames.push("Rappels"); wb.Sheets["Rappels"] = XLSX.utils.json_to_sheet(remindersSheet);
    wb.SheetNames.push("Réglages"); wb.Sheets["Réglages"] = XLSX.utils.json_to_sheet(settingsSheet);
    const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([out], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = `vulpix-export-${todayISO()}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const exportJSON = () => downloadBackup(data);


  const importJSON = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const parsed = JSON.parse(ev.target.result);
        if (parsed.clients && parsed.settings) {
          save(parsed);
          alert("Sauvegarde restaurée avec succès.");
        } else {
          alert("Fichier invalide.");
        }
      } catch {
        alert("Erreur de lecture du fichier.");
      }
    };
    reader.readAsText(file);
    e.target.value = "";
  };

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16, flexWrap: "wrap", gap: 10 }}>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
          {["tous", "actif", "prospect", "standby", "perdu"].map((f) => (
            <button
              key={f} onClick={() => setFilter(f)}
              style={{
                cursor: "pointer", padding: "6px 14px", borderRadius: 20, fontSize: 11, fontWeight: 600,
                fontFamily: FONT, background: filter === f ? C.ink : "#fff", color: filter === f ? "#fff" : C.ink,
                border: `1px solid ${filter === f ? C.ink : C.line}`, textTransform: "capitalize",
              }}
            >
              {f}
            </button>
          ))}
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <Btn variant="ghost" onClick={exportJSON}><Download size={13} />Sauvegarde JSON</Btn>
          <label style={{
            border: `1px solid ${C.line}`, borderRadius: 10, padding: "9px 16px", fontSize: 12, fontWeight: 600,
            fontFamily: FONT, color: C.ink, cursor: "pointer", display: "inline-flex", alignItems: "center", gap: 6,
          }}>
            Restaurer
            <input type="file" accept=".json" onChange={importJSON} style={{ display: "none" }} />
          </label>
          <Btn variant="ghost" onClick={exportExcel}><Download size={13} />Export Excel</Btn>
          <Btn onClick={() => setEditing({ name: "", sector: "", zone: "", status: "prospect", mrr: 0, payment: "", postsPerWeek: 0, upgrades: [], echeances: [] })}>
            <Plus size={13} />Ajouter
          </Btn>
        </div>
      </div>

      <div style={{ background: C.card, border: `1px solid ${C.line}`, borderRadius: 14, overflow: "hidden" }}>
        {filtered.length === 0 && (
          <div style={{ padding: 20, fontSize: 12, color: C.gray, textAlign: "center" }}>Aucun contact dans ce filtre.</div>
        )}
        {filtered.map((c, i) => {
          const st = STATUS_STYLE[c.status];
          const pendingUpgrade = (c.upgrades || []).find((u) => u.statut === "en attente");
          return (
            <div key={c.id} onClick={() => setEditing(c)} style={{
              display: "flex", alignItems: "center", gap: 14, cursor: "pointer",
              padding: "14px 16px", borderTop: i > 0 ? `1px solid ${C.line}` : "none",
            }}>
              <div style={{ width: 4, alignSelf: "stretch", borderRadius: 2, background: st.text, flexShrink: 0 }} />
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                  <div style={{ fontSize: 13, fontWeight: 600, color: C.ink }}>{c.name}</div>
                  <span style={{ fontSize: 11, color: st.text, fontWeight: 600 }}>{st.label}</span>
                </div>
                <div style={{ fontSize: 11, color: C.gray, marginTop: 2 }}>
                  {c.sector}{c.zone && `, ${c.zone}`}
                  {pendingUpgrade && <span style={{ color: C.orangeText, fontWeight: 600 }}> — upgrade {euro(pendingUpgrade.montant)} en attente</span>}
                </div>
              </div>
              {c.mrr > 0 && <div style={{ fontSize: 15, fontWeight: 600, fontFamily: FONT, color: C.ink, flexShrink: 0 }}>{euro(c.mrr)}</div>}
              <ChevronRight size={15} color={C.gray} style={{ flexShrink: 0 }} />
            </div>
          );
        })}
      </div>

      {editing && (
        <ClientDrawer client={editing} onSave={upsert} onClose={() => setEditing(null)} onDelete={remove} data={data} save={save} notify={notify} />
      )}
    </div>
  );
}

/* ============================== TEMPS TAB ============================== */
function SessionForm({ data, save }) {
  const [category, setCategory] = useState("posts");
  const [duration, setDuration] = useState(65);
  const [date, setDate] = useState(todayISO());
  const [postCounts, setPostCounts] = useState({});
  const [selectedClients, setSelectedClients] = useState([]);
  const [manualValue, setManualValue] = useState(null);
  const [note, setNote] = useState("");
  const [lastResult, setLastResult] = useState(null);

  const activeClients = data.clients.filter((c) => c.status === "actif" && c.mrr > 0);
  const billableClients = data.clients.filter((c) => c.status === "actif" || c.status === "prospect");
  const w = data.settings.poidsCategories;
  const div = data.settings.sessionsParMoisMaintenance;

  const computeValue = () => {
    if (category === "rdv") return 0;
    if (category === "posts" || category === "geoposts") {
      return activeClients.reduce((sum, c) => {
        const count = postCounts[c.id] || 0;
        if (!count) return sum;
        const postsPerMonth = (Number(c.postsPerWeek) || 0) * 4.33;
        const valuePerPost = postsPerMonth > 0 ? (Number(c.mrr) * (w.posts / 100)) / postsPerMonth : 0;
        return sum + count * valuePerPost;
      }, 0);
    }
    if (["ads", "whatsapp", "gmb", "maintenance", "rapports"].includes(category)) {
      return selectedClients.reduce((sum, id) => {
        const c = activeClients.find((x) => x.id === id);
        if (!c) return sum;
        const weight = w[category] || 0;
        const sessions = div[category] || 4;
        return sum + (c.mrr * (weight / 100)) / sessions;
      }, 0);
    }
    return manualValue !== null ? manualValue : (duration / 60) * data.settings.tarifReferenceLivrable;
  };

  const value = computeValue();
  const hours = duration / 60;
  const rate = hours > 0 ? value / hours : 0;
  const zone = zoneColorForTJM(rate, data.settings.tjmSeuils);

  const totalPosts = Object.values(postCounts).reduce((a, b) => a + (b || 0), 0);

  // Rythme de publication manquant : on le corrige ici, sans quitter le formulaire
  const [rhythmDraft, setRhythmDraft] = useState({});
  const valuePerPost = (c) => {
    const ppm = (Number(c.postsPerWeek) || 0) * 4.33;
    return ppm > 0 ? (Number(c.mrr) * (w.posts / 100)) / ppm : 0;
  };
  const saveRhythm = (c) => {
    const n = parseFloat(rhythmDraft[c.id]);
    if (!n || n <= 0) return;
    save({ ...data, clients: data.clients.map((x) => (x.id === c.id ? { ...x, postsPerWeek: n } : x)) });
    setRhythmDraft({ ...rhythmDraft, [c.id]: "" });
  };
  const blockedClients = (category === "posts" || category === "geoposts")
    ? activeClients.filter((c) => (postCounts[c.id] || 0) > 0 && valuePerPost(c) === 0)
    : [];

  const logSession = () => {
    const clientsInvolved =
      category === "posts" || category === "geoposts"
        ? Object.entries(postCounts).filter(([, n]) => n > 0).map(([id, n]) => ({ id, name: activeClients.find((c) => c.id === id)?.name, count: n }))
        : selectedClients.map((id) => ({ id, name: (data.clients.find((c) => c.id === id) || {}).name }));
    const session = { id: uid(), date, category, duration, value: Math.round(value * 100) / 100, note, clients: clientsInvolved };
    save({ ...data, sessions: [...data.sessions, session] });
    setLastResult({ value, rate, zone });
    setPostCounts({}); setSelectedClients([]); setManualValue(null); setNote("");
  };

  return (
    <Card>
      <SectionTitle>Loguer une session</SectionTitle>
      <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 12 }}>
        <Field label="Date"><input type="date" style={inputStyle} value={date} onChange={(e) => setDate(e.target.value)} /></Field>
        <Field label="Catégorie">
          <select style={inputStyle} value={category} onChange={(e) => setCategory(e.target.value)}>
            {CATEGORIES.map((c) => <option key={c.key} value={c.key}>{c.label}</option>)}
          </select>
        </Field>
        <Field label="Durée (min)"><input type="number" style={{ ...inputStyle, width: 90 }} value={duration} onChange={(e) => setDuration(parseFloat(e.target.value) || 0)} /></Field>
      </div>

      {(category === "posts" || category === "geoposts") && (
        <div style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600, marginBottom: 6 }}>Nombre de posts par client (détail optionnel)</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(180px,1fr))", gap: 8 }}>
            {activeClients.map((c) => {
              const vpp = valuePerPost(c);
              return (
              <div key={c.id} style={{ display: "flex", alignItems: "center", gap: 6 }}>
                <span style={{ fontSize: 12, flex: 1, lineHeight: 1.3 }}>
                  {c.name.split(" / ")[0]}
                  <br />
                  {vpp > 0
                    ? <span style={{ fontSize: 11, color: C.faint }}>{euro1(vpp)} / post</span>
                    : (
                      <span style={{ display: "inline-flex", alignItems: "center", gap: 4, marginTop: 2 }}>
                        <input type="number" min="1" placeholder="posts/sem."
                          aria-label={`Posts par semaine pour ${c.name}`}
                          style={{ ...inputStyle, width: 82, padding: "3px 6px", fontSize: 11, borderColor: C.zRed }}
                          value={rhythmDraft[c.id] || ""}
                          onChange={(e) => setRhythmDraft({ ...rhythmDraft, [c.id]: e.target.value })}
                          onKeyDown={(e) => { if (e.key === "Enter") saveRhythm(c); }} />
                        <button onClick={() => saveRhythm(c)} style={{ border: `1px solid ${C.line}`, background: C.card, borderRadius: 6, padding: "3px 7px", fontSize: 11, cursor: "pointer", fontFamily: FONT }}>OK</button>
                      </span>
                    )}
                </span>
                <input type="number" min="0" style={{ ...inputStyle, width: 50, padding: "5px 6px" }}
                  value={postCounts[c.id] || ""}
                  onChange={(e) => setPostCounts({ ...postCounts, [c.id]: parseFloat(e.target.value) || 0 })} />
              </div>
              );
            })}
          </div>
          <div style={{ fontSize: 11, color: C.gray, marginTop: 6 }}>Total : {totalPosts} posts</div>
        </div>
      )}

      {["ads", "whatsapp", "gmb", "maintenance", "rapports"].includes(category) && (
        <div style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600, marginBottom: 6 }}>Clients concernés</div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
            {activeClients.map((c) => {
              const on = selectedClients.includes(c.id);
              return (
                <button key={c.id}
                  onClick={() => setSelectedClients(on ? selectedClients.filter((x) => x !== c.id) : [...selectedClients, c.id])}
                  style={{
                    border: `1px solid ${on ? C.orange : C.line}`, background: on ? C.orangeBg : "#fff",
                    color: on ? C.orangeText : C.ink, borderRadius: 20, padding: "5px 12px", fontSize: 11,
                    fontFamily: FONT, fontWeight: 600, cursor: "pointer",
                  }}>
                  {c.name.split(" / ")[0]}
                </button>
              );
            })}
          </div>
        </div>
      )}

      {category === "rdv" && (
        <div style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600, marginBottom: 6 }}>Avec qui ? (optionnel — laisse vide pour un rdv réseau / nouveau contact)</div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 8 }}>
            {data.clients.filter((c) => c.status !== "perdu").map((c) => {
              const on = selectedClients.includes(c.id);
              return (
                <button key={c.id}
                  onClick={() => setSelectedClients(on ? selectedClients.filter((x) => x !== c.id) : [...selectedClients, c.id])}
                  style={{
                    border: `1px solid ${on ? C.orange : C.line}`, background: on ? C.orangeBg : "#fff",
                    color: on ? C.orangeText : C.ink, borderRadius: 20, padding: "5px 12px", fontSize: 11,
                    fontFamily: FONT, fontWeight: 600, cursor: "pointer",
                  }}>
                  {c.name.split(" / ")[0]} {c.status === "prospect" && "· prospect"}
                </button>
              );
            })}
          </div>
          <div style={{ fontSize: 10, color: C.gray }}>
            Compté dans ton temps total du mois, mais exclu du TJM. Mets le nom du contact et le sujet dans la note si la personne n'a pas de fiche.
          </div>
        </div>
      )}

      {(category === "livrable" || category === "autre") && (
        <div style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600, marginBottom: 6 }}>Client concerné (actif ou prospect)</div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 10 }}>
            {billableClients.map((c) => {
              const on = selectedClients.includes(c.id);
              return (
                <button key={c.id}
                  onClick={() => setSelectedClients(on ? selectedClients.filter((x) => x !== c.id) : [...selectedClients, c.id])}
                  style={{
                    border: `1px solid ${on ? C.orange : C.line}`, background: on ? C.orangeBg : "#fff",
                    color: on ? C.orangeText : C.ink, borderRadius: 20, padding: "5px 12px", fontSize: 11,
                    fontFamily: FONT, fontWeight: 600, cursor: "pointer",
                  }}>
                  {c.name.split(" / ")[0]} {c.status === "prospect" && "· prospect"}
                </button>
              );
            })}
          </div>
          <Field label={`Valeur de la tâche (€) — suggérée à ${data.settings.tarifReferenceLivrable}€/h, ajustable`}>
            <input type="number" style={{ ...inputStyle, width: 140 }}
              value={manualValue !== null ? manualValue : Math.round((duration / 60) * data.settings.tarifReferenceLivrable * 100) / 100}
              onChange={(e) => setManualValue(e.target.value === "" ? null : parseFloat(e.target.value))} />
          </Field>
          <div style={{ fontSize: 10, color: C.gray, marginTop: 4 }}>
            Mets 0€ uniquement si c'est un vrai geste offert (hors production) — sinon laisse la suggestion, elle compte dans ton TJM comme du vrai travail client.
          </div>
        </div>
      )}

      <Field label="Note (optionnel)"><input style={inputStyle} value={note} onChange={(e) => setNote(e.target.value)} /></Field>

      {category === "rdv" ? (
      <div style={{ marginTop: 14, background: C.bg, borderRadius: 10, padding: 12, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>Temps de rendez-vous</div>
          <div style={{ fontSize: 19, fontWeight: 600, letterSpacing: "-0.02em", color: C.ink }}>{(duration / 60).toFixed(1)}h</div>
        </div>
        <div style={{ fontSize: 11, color: C.gray, fontWeight: 600, textAlign: "right" }}>Hors TJM — n'affecte pas ton taux horaire</div>
      </div>
      ) : (
      <div style={{ marginTop: 14, background: C.bg, borderRadius: 10, padding: 12, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>Valeur session estimée</div>
          <div style={{ fontSize: 19, fontWeight: 600, letterSpacing: "-0.02em", color: C.ink }}>{euro1(value)}</div>
        </div>
        <div style={{ textAlign: "right" }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>Taux horaire session</div>
          <div style={{ fontSize: 19, fontWeight: 600, letterSpacing: "-0.02em", color: value > 0 ? zone.color : C.faint }}>{euro1(rate)}/h</div>
        </div>
      </div>
      )}

      <div style={{ marginTop: 12, display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
        <Btn onClick={logSession} style={blockedClients.length ? { opacity: 0.4, pointerEvents: "none" } : undefined}>
          <Clock size={13} />Enregistrer la session
        </Btn>
        {blockedClients.length > 0 && (
          <span style={{ fontSize: 12, color: C.red }}>
            Renseigne le nombre de posts par semaine de {blockedClients.map((c) => c.name.split(" / ")[0]).join(", ")} pour enregistrer.
          </span>
        )}
      </div>
    </Card>
  );
}

function TempsTab({ data, save, computed }) {
  const [selectedMonth, setSelectedMonth] = useState(computed.curMonth);

  const availableMonths = useMemo(() => {
    const set = new Set([computed.curMonth]);
    data.sessions.forEach((s) => { if (s.date) set.add(s.date.slice(0, 7)); });
    return Array.from(set).sort();
  }, [data.sessions, computed.curMonth]);

  const stats = useMemo(() => computeMonthStats(data, selectedMonth), [data, selectedMonth]);
  const monthSessions = stats.monthSessions.slice().sort((a, b) => (a.date < b.date ? 1 : -1));
  const isCurrentMonth = selectedMonth === computed.curMonth;

  const idx = availableMonths.indexOf(selectedMonth);
  const goPrev = () => { if (idx > 0) setSelectedMonth(availableMonths[idx - 1]); };
  const goNext = () => { if (idx < availableMonths.length - 1) setSelectedMonth(availableMonths[idx + 1]); };

  const deleteSession = (id) => save({ ...data, sessions: data.sessions.filter((s) => s.id !== id) });

  const [editingId, setEditingId] = useState(null);
  const [draft, setDraft] = useState({});
  const startEdit = (s) => { setEditingId(s.id); setDraft({ date: s.date, duration: s.duration, value: s.value, note: s.note || "", category: s.category }); };
  const cancelEdit = () => setEditingId(null);
  const saveEdit = (id) => {
    save({
      ...data,
      sessions: data.sessions.map((s) => (s.id === id ? {
        ...s, date: draft.date, category: draft.category,
        duration: Number(draft.duration) || 0,
        value: draft.category === "rdv" ? 0 : Number(draft.value) || 0,
        note: draft.note,
      } : s)),
    });
    setEditingId(null);
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
        <button onClick={goPrev} disabled={idx <= 0} style={{
          border: `1px solid ${C.line}`, background: "#fff", borderRadius: 8, width: 30, height: 30,
          cursor: idx <= 0 ? "default" : "pointer", opacity: idx <= 0 ? 0.3 : 1, fontFamily: FONT, fontSize: 14,
        }}>‹</button>
        <div style={{ fontSize: 13, fontWeight: 600, color: C.ink, minWidth: 90, textAlign: "center" }}>
          {monthLabel(selectedMonth)} {isCurrentMonth && <span style={{ color: C.orange, fontWeight: 600 }}>· en cours</span>}
        </div>
        <button onClick={goNext} disabled={idx >= availableMonths.length - 1} style={{
          border: `1px solid ${C.line}`, background: "#fff", borderRadius: 8, width: 30, height: 30,
          cursor: idx >= availableMonths.length - 1 ? "default" : "pointer", opacity: idx >= availableMonths.length - 1 ? 0.3 : 1, fontFamily: FONT, fontSize: 14,
        }}>›</button>
        {!isCurrentMonth && (
          <Btn small variant="ghost" onClick={() => setSelectedMonth(computed.curMonth)}>Revenir au mois en cours</Btn>
        )}
      </div>

      <div style={{ display: "flex", gap: 16, flexWrap: "wrap" }}>
        <Card style={{ flex: 1, minWidth: 200 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>Temps de prod</div>
          <div style={{ fontSize: 24, fontWeight: 600, letterSpacing: "-0.02em", color: C.ink }}>{stats.totalHours.toFixed(1)}h</div>
        </Card>
        <Card style={{ flex: 1, minWidth: 200 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>Taux horaire du mois</div>
          <div style={{ fontSize: 24, fontWeight: 600, letterSpacing: "-0.02em", color: C.ink }}>{euro1(stats.tjmHoraire)}/h</div>
          <div style={{ fontSize: 11, color: C.faint, marginTop: 2 }}>sur un MRR de {euro(stats.mrrActif)}{stats.mrrSource !== "courant" ? ` (${stats.mrrSource})` : ""}</div>
        </Card>
        <Card style={{ flex: 1, minWidth: 200 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>Sessions loguées</div>
          <div style={{ fontSize: 24, fontWeight: 600, letterSpacing: "-0.02em", color: C.ink }}>{monthSessions.length}</div>
        </Card>
        <Card style={{ flex: 1, minWidth: 200 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>Temps investissement (hors TJM)</div>
          <div style={{ fontSize: 24, fontWeight: 600, letterSpacing: "-0.02em", color: C.gray }}>{(stats.investMinutes / 60).toFixed(1)}h</div>
          <div style={{ fontSize: 10, color: C.gray, marginTop: 2 }}>Prospection + livrables offerts</div>
        </Card>
        <Card style={{ flex: 1, minWidth: 200 }}>
          <div style={{ fontSize: 11, color: C.gray, fontWeight: 600 }}>RDV / visio (hors TJM)</div>
          <div style={{ fontSize: 24, fontWeight: 600, letterSpacing: "-0.02em", color: C.gray }}>{(stats.rdvMinutes / 60).toFixed(1)}h</div>
          <div style={{ fontSize: 10, color: C.gray, marginTop: 2 }}>Temps total du mois : {(stats.allMinutes / 60).toFixed(1)}h</div>
        </Card>
      </div>

      {isCurrentMonth && <SessionForm data={data} save={save} />}

      <Card>
        <SectionTitle>Taux horaire par catégorie — {monthLabel(selectedMonth)}</SectionTitle>
        {stats.categoryBreakdown.length === 0 ? (
          <div style={{ fontSize: 12, color: C.gray }}>Aucune donnée pour ce mois.</div>
        ) : (
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {stats.categoryBreakdown.map((cat) => {
              const zone = zoneColorForTJM(cat.rate, data.settings.tjmSeuils);
              const barMax = Math.max(...stats.categoryBreakdown.map((c) => c.hours), 1);
              return (
                <div key={cat.key} style={{ display: "flex", alignItems: "center", gap: 12, padding: "8px 10px", borderRadius: 8, background: C.bg }}>
                  <div style={{ width: 150, fontSize: 12, fontWeight: 600, color: C.ink, flexShrink: 0 }}>{cat.label}</div>
                  <div style={{ flex: 1, height: 8, background: "#eee", borderRadius: 4, overflow: "hidden" }}>
                    <div style={{ width: `${(cat.hours / barMax) * 100}%`, height: "100%", background: zone.color, borderRadius: 4 }} />
                  </div>
                  <div style={{ width: 55, fontSize: 11, color: C.gray, textAlign: "right", flexShrink: 0 }}>{cat.hours.toFixed(1)}h</div>
                  <div style={{ width: 75, fontSize: 12, fontWeight: 600, color: zone.color, textAlign: "right", flexShrink: 0 }}>{euro1(cat.rate)}/h</div>
                </div>
              );
            })}
          </div>
        )}
      </Card>

      <Card>
        <SectionTitle>Historique — {monthLabel(selectedMonth)}</SectionTitle>
        {monthSessions.length === 0 ? (
          <div style={{ fontSize: 12, color: C.gray }}>Aucune session loguée ce mois-là.</div>
        ) : (
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {monthSessions.map((s) => {
              const rate = s.duration > 0 ? s.value / (s.duration / 60) : 0;
              const zone = zoneColorForTJM(rate, data.settings.tjmSeuils);
              const who = s.clients?.length > 0 ? s.clients.map((c) => c.name?.split(" / ")[0]).join(", ") : "";
              if (editingId === s.id) {
                return (
                  <div key={s.id} style={{ padding: 12, borderRadius: 10, background: C.sunken, border: `1px solid ${C.line}` }}>
                    <div style={{ fontSize: 12, color: C.gray, marginBottom: 8 }}>{who || "Sans client"}</div>
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "flex-end" }}>
                      <Field label="Date"><input type="date" style={inputStyle} value={draft.date} onChange={(e) => setDraft({ ...draft, date: e.target.value })} /></Field>
                      <Field label="Catégorie">
                        <select style={inputStyle} value={draft.category} onChange={(e) => setDraft({ ...draft, category: e.target.value })}>
                          {CATEGORIES.map((c) => <option key={c.key} value={c.key}>{c.label}</option>)}
                        </select>
                      </Field>
                      <Field label="Durée (min)"><input type="number" style={{ ...inputStyle, width: 80 }} value={draft.duration} onChange={(e) => setDraft({ ...draft, duration: e.target.value })} /></Field>
                      {draft.category !== "rdv" && (
                        <Field label="Valeur (€)"><input type="number" step="0.01" style={{ ...inputStyle, width: 90 }} value={draft.value} onChange={(e) => setDraft({ ...draft, value: e.target.value })} /></Field>
                      )}
                      <Field label="Note"><input style={{ ...inputStyle, width: 200 }} value={draft.note} onChange={(e) => setDraft({ ...draft, note: e.target.value })} /></Field>
                    </div>
                    <div style={{ display: "flex", gap: 8, marginTop: 10 }}>
                      <Btn small onClick={() => saveEdit(s.id)}><Check size={13} />Enregistrer</Btn>
                      <Btn small variant="ghost" onClick={cancelEdit}>Annuler</Btn>
                    </div>
                  </div>
                );
              }
              return (
                <div key={s.id} style={{
                  display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10,
                  padding: "8px 10px", borderRadius: 8, background: C.sunken, fontSize: 13,
                }}>
                  <div style={{ minWidth: 0 }}>
                    <strong style={{ fontWeight: 600 }}>{new Date(s.date).toLocaleDateString("fr-FR")}</strong> · {CATEGORIES.find((c) => c.key === s.category)?.label} · {s.duration} min
                    {who && <span style={{ color: C.gray }}> — {who}</span>}
                    {s.note && <span style={{ color: C.faint }}> · {s.note}</span>}
                  </div>
                  <div style={{ display: "flex", alignItems: "center", gap: 6, flexShrink: 0 }}>
                    {s.category === "rdv"
                      ? <span style={{ fontWeight: 500, color: C.gray, fontSize: 12 }}>hors TJM</span>
                      : <span style={{ fontWeight: 600, color: zone.color }}>{euro1(rate)}/h</span>}
                    <button onClick={() => startEdit(s)} aria-label="Modifier la session" style={{ border: "none", background: "transparent", cursor: "pointer", padding: 4, color: C.gray, fontSize: 12, fontFamily: FONT }}>Modifier</button>
                    <button onClick={() => deleteSession(s.id)} aria-label="Supprimer la session" style={{ border: "none", background: "transparent", cursor: "pointer", padding: 4 }}>
                      <Trash2 size={13} color={C.faint} />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </Card>
    </div>
  );
}

/* ============================== REGLAGES TAB ============================== */
/* ============================== OUTILS DATES / TÂCHES ============================== */
const localISO = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const addDaysISO = (iso, n) => { const d = new Date(`${iso}T12:00:00`); d.setDate(d.getDate() + n); return localISO(d); };
const isoWeekKey = (d) => {
  const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  t.setUTCDate(t.getUTCDate() + 4 - (t.getUTCDay() || 7));
  const y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
  return `${t.getUTCFullYear()}-W${String(Math.ceil(((t - y0) / 86400000 + 1) / 7)).padStart(2, "0")}`;
};
const fmtDateFR = (iso) => (iso ? new Date(`${iso}T12:00:00`).toLocaleDateString("fr-FR", { day: "numeric", month: "short" }) : "");
const shortName = (c) => (c && c.name ? c.name.split(" / ")[0].replace(/\s*\([^)]*$/, "").trim() : "");
const lsGet = (k, d = "") => { try { return localStorage.getItem(k) ?? d; } catch (e) { return d; } };
const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch (e) { /* ignoré */ } };

// Une tâche non urgente devient urgente automatiquement quand son échéance est dans moins de 3 jours.
const isUrgent = (t) => !!t.urgent || (!t.done && !!t.due && t.due <= addDaysISO(localISO(), 2));

function recurringDue(tpl, now = new Date()) {
  if (tpl.every === "week") {
    const monday = new Date(now);
    monday.setDate(now.getDate() - ((now.getDay() + 6) % 7));
    monday.setDate(monday.getDate() + (Number(tpl.day || 1) - 1));
    return localISO(monday);
  }
  return `${monthKey(now)}-${String(Math.min(28, Number(tpl.day || 1))).padStart(2, "0")}`;
}
const recurringKey = (tpl, now = new Date()) => (tpl.every === "week" ? isoWeekKey(now) : monthKey(now));

// Crée les tâches récurrentes de la période en cours (une seule fois par période et par modèle).
function generateRecurring(data) {
  const tpls = data.taskTemplates || [];
  if (!tpls.length) return null;
  const now = new Date();
  const tasks = [...(data.tasks || [])];
  let changed = false;
  const nextTpls = tpls.map((t) => {
    const key = recurringKey(t, now);
    if (t.lastKey === key) return t;
    changed = true;
    const due = recurringDue(t, now);
    let targets = [null];
    if (t.target === "__all") targets = data.clients.filter((c) => c.status === "actif" && c.mrr > 0).map((c) => c.id);
    else if (t.target === "__virement") targets = data.clients.filter((c) => c.status === "actif" && c.mrr > 0 && c.payment === "virement").map((c) => c.id);
    else if (t.target) targets = data.clients.some((c) => c.id === t.target) ? [t.target] : [];
    targets.forEach((cid) => tasks.push({
      id: uid(), text: t.text, clientId: cid, due, urgent: !!t.urgent, important: t.important !== false,
      done: false, sent: false, createdAt: new Date().toISOString(), recurring: t.id,
    }));
    return { ...t, lastKey: key };
  });
  return changed ? { tasks, taskTemplates: nextTpls } : null;
}

/* ============================== TÂCHES (MATRICE D'EISENHOWER) ============================== */
const QUADRANTS = [
  { key: "11", urgent: true, important: true, title: "Faire maintenant", sub: "Urgent et important", color: C.red, bg: C.redBg },
  { key: "01", urgent: false, important: true, title: "Planifier", sub: "Important, pas urgent", color: C.blue, bg: C.blueBg },
  { key: "10", urgent: true, important: false, title: "Expédier vite", sub: "Urgent, moins important", color: C.orangeText, bg: C.orangeBg },
  { key: "00", urgent: false, important: false, title: "Plus tard / éliminer", sub: "Ni urgent ni important", color: C.gray, bg: C.sunken },
];

const TEMPLATE_PRESETS = [
  { text: "Envoyer la facture du mois", every: "month", day: 1, target: "__virement", label: "Facture du mois (le 1er, clients au virement)" },
  { text: "Point mensuel client", every: "month", day: 15, target: "__all", label: "Point mensuel (le 15, tous les clients)" },
  { text: "Revue de la semaine du CRM", every: "week", day: 1, target: "", label: "Revue du lundi (sans client)" },
];

function RecurringCard({ data, save }) {
  const tpls = data.taskTemplates || [];
  const [text, setText] = useState("");
  const [target, setTarget] = useState("__all");
  const [every, setEvery] = useState("month");
  const [day, setDay] = useState(1);
  const DAYS = ["lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche"];
  const add = (tpl) => {
    const t = { id: uid(), urgent: false, important: true, ...tpl };
    // si l'échéance de cette période est déjà passée, on commence à la période suivante
    if (recurringDue(t) < localISO()) t.lastKey = recurringKey(t);
    save({ ...data, taskTemplates: [...tpls, t] });
  };
  const label = (t) => {
    const who = t.target === "__all" ? "tous les clients actifs" : t.target === "__virement" ? "clients au virement" : t.target ? shortName(data.clients.find((c) => c.id === t.target)) || "client supprimé" : "sans client";
    return `${t.text} · ${who} · ${t.every === "week" ? `chaque ${DAYS[(t.day || 1) - 1]}` : `le ${t.day} du mois`}`;
  };
  const missing = TEMPLATE_PRESETS.filter((p) => !tpls.some((t) => t.text === p.text && t.every === p.every));
  return (
    <Card>
      <details>
        <summary style={{ cursor: "pointer", fontSize: 15, fontWeight: 600, color: C.ink }}>Tâches récurrentes ({tpls.length})</summary>
        <div style={{ fontSize: 12, color: C.gray, margin: "10px 0" }}>Elles se créent toutes seules au début de chaque semaine ou de chaque mois, à l'ouverture du CRM.</div>
        {missing.length > 0 && (
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 10 }}>
            {missing.map((p) => <Btn key={p.label} small variant="ghost" onClick={() => add(p)}><Plus size={12} />{p.label}</Btn>)}
          </div>
        )}
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
          <input style={{ ...inputStyle, flex: "1 1 180px" }} placeholder="Ex : Valider les posts de la semaine" value={text} onChange={(e) => setText(e.target.value)} />
          <select style={inputStyle} value={target} onChange={(e) => setTarget(e.target.value)}>
            <option value="__all">Tous les clients actifs</option>
            <option value="__virement">Clients au virement</option>
            <option value="">Sans client</option>
            {data.clients.filter((c) => c.status === "actif").map((c) => <option key={c.id} value={c.id}>{shortName(c)}</option>)}
          </select>
          <select style={inputStyle} value={every} onChange={(e) => { setEvery(e.target.value); setDay(1); }}>
            <option value="month">Chaque mois</option>
            <option value="week">Chaque semaine</option>
          </select>
          {every === "week" ? (
            <select style={inputStyle} value={day} onChange={(e) => setDay(Number(e.target.value))}>{DAYS.map((d, i) => <option key={d} value={i + 1}>{d}</option>)}</select>
          ) : (
            <input type="number" min={1} max={28} style={{ ...inputStyle, width: 70 }} value={day} onChange={(e) => setDay(Math.min(28, Math.max(1, Number(e.target.value) || 1)))} aria-label="Jour du mois" />
          )}
          <Btn small onClick={() => { if (text.trim()) { add({ text: text.trim(), target, every, day }); setText(""); } }}><Plus size={13} />Ajouter</Btn>
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 6, marginTop: 12 }}>
          {tpls.map((t) => (
            <div key={t.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: C.sunken, borderRadius: 8, padding: "7px 10px", fontSize: 12 }}>
              <span>{label(t)}</span>
              <button aria-label="Supprimer le modèle" onClick={() => save({ ...data, taskTemplates: tpls.filter((x) => x.id !== t.id) })} style={{ border: "none", background: "transparent", cursor: "pointer" }}><Trash2 size={13} color={C.gray} /></button>
            </div>
          ))}
        </div>
      </details>
    </Card>
  );
}

/* ============================== DATES RAPIDES, AJOUT RAPIDE, ANNULATION ============================== */
const chipStyle = (on) => ({
  cursor: "pointer", fontFamily: FONT, fontSize: 12, padding: "5px 10px", borderRadius: 999,
  border: `1px solid ${on ? C.orange : C.line}`, background: on ? C.orangeBg : C.card, color: on ? C.orangeText : C.gray,
});
const nextMondayISO = () => { const d = new Date(); d.setDate(d.getDate() + (((8 - d.getDay()) % 7) || 7)); return localISO(d); };

function DateChips({ value, onChange }) {
  const today = localISO();
  const opts = [["Aujourd'hui", today], ["Demain", addDaysISO(today, 1)], ["Lundi", nextMondayISO()], ["+1 sem.", addDaysISO(today, 7)]]
    .filter(([, v], i, arr) => arr.findIndex(([, w]) => w === v) === i);
  return (
    <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
      {opts.map(([l, v]) => <button type="button" key={l} onClick={() => onChange(value === v ? "" : v)} style={chipStyle(value === v)}>{l}</button>)}
      <input type="date" value={value || ""} onChange={(e) => onChange(e.target.value)} style={{ ...inputStyle, width: "auto", fontSize: 12, padding: "4px 8px" }} aria-label="Autre date" />
    </div>
  );
}

function Toast({ toast, onUndo, onClose }) {
  if (!toast) return null;
  return (
    <div className="vx-toast" role="status" style={{ background: C.ink, color: "#fff", borderRadius: 12, padding: "10px 14px", fontSize: 13, display: "flex", gap: 14, alignItems: "center", boxShadow: "0 8px 24px rgba(0,0,0,0.25)", maxWidth: "min(460px, calc(100vw - 24px))" }}>
      <span style={{ flex: 1 }}>{toast.msg}</span>
      {toast.undoFn && <button onClick={onUndo} style={{ border: "none", background: "transparent", color: "#FFB066", fontWeight: 600, cursor: "pointer", fontFamily: FONT, fontSize: 13 }}>Annuler</button>}
      <button onClick={onClose} aria-label="Fermer" style={{ border: "none", background: "transparent", cursor: "pointer", padding: 0 }}><X size={14} color="#fff" /></button>
    </div>
  );
}

// Bouton « + » toujours disponible : ajouter une tâche en deux gestes depuis n'importe quel onglet.
function QuickAddFab({ data, save, notify }) {
  const [open, setOpen] = useState(false);
  const [text, setText] = useState("");
  const [clientId, setClientId] = useState(() => lsGet("vp-task-client"));
  const [due, setDue] = useState("");
  const [urgent, setUrgent] = useState(false);
  const [important, setImportant] = useState(true);
  useEffect(() => {
    if (!open) return undefined;
    const h = (e) => { if (e.key === "Escape") setOpen(false); };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [open]);
  const pickDue = (v) => { setDue(v); if (v && v <= addDaysISO(localISO(), 2)) setUrgent(true); };
  const add = () => {
    if (!text.trim()) return;
    const t = { id: uid(), text: text.trim(), clientId: clientId || null, due: due || "", urgent, important, done: false, sent: false, createdAt: new Date().toISOString() };
    save({ ...data, tasks: [...(data.tasks || []), t] });
    lsSet("vp-task-client", clientId);
    notify("Tâche ajoutée", (d) => ({ ...d, tasks: (d.tasks || []).filter((x) => x.id !== t.id) }));
    setText(""); setDue(""); setUrgent(false); setImportant(true); setOpen(false);
  };
  const toggle = (on, color, bg) => ({ cursor: "pointer", fontFamily: FONT, fontSize: 12, fontWeight: 500, padding: "6px 12px", borderRadius: 10, border: `1px solid ${on ? color : C.line}`, background: on ? bg : C.card, color: on ? color : C.gray });
  return (
    <>
      <button className="vx-fab" onClick={() => setOpen(true)} aria-label="Ajouter une tâche" title="Ajouter une tâche" style={{ width: 52, height: 52, borderRadius: 26, border: "none", background: C.ink, color: "#fff", cursor: "pointer", boxShadow: "0 8px 22px rgba(0,0,0,0.28)", display: open ? "none" : "flex", alignItems: "center", justifyContent: "center" }}>
        <Plus size={24} />
      </button>
      {open && (
        <div onClick={() => setOpen(false)} style={{ position: "fixed", inset: 0, background: "rgba(26,26,46,0.4)", zIndex: 55, display: "flex", alignItems: "flex-end", justifyContent: "center" }}>
          <div onClick={(e) => e.stopPropagation()} style={{ background: "#fff", width: "min(520px, 100%)", borderRadius: "18px 18px 0 0", padding: "18px 18px calc(18px + env(safe-area-inset-bottom))", display: "flex", flexDirection: "column", gap: 12 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ fontSize: 15, fontWeight: 600 }}>Nouvelle tâche</div>
              <button onClick={() => setOpen(false)} aria-label="Fermer" style={{ border: "none", background: "transparent", cursor: "pointer" }}><X size={18} /></button>
            </div>
            <input autoFocus style={inputStyle} placeholder="Que faut-il faire ?" value={text} onChange={(e) => setText(e.target.value)} onKeyDown={(e) => e.key === "Enter" && add()} />
            <select style={inputStyle} value={clientId} onChange={(e) => setClientId(e.target.value)} aria-label="Client">
              <option value="">Aucun client</option>
              {data.clients.filter((c) => c.status !== "perdu").map((c) => <option key={c.id} value={c.id}>{shortName(c)}</option>)}
            </select>
            <DateChips value={due} onChange={pickDue} />
            <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
              <button type="button" onClick={() => setUrgent(!urgent)} style={toggle(urgent, C.red, C.redBg)}>Urgent</button>
              <button type="button" onClick={() => setImportant(!important)} style={toggle(important, C.blue, C.blueBg)}>Important</button>
              <div style={{ flex: 1 }} />
              <Btn onClick={add}><Plus size={13} />Ajouter</Btn>
            </div>
          </div>
        </div>
      )}
    </>
  );
}

const quadrantOf = (t) => QUADRANTS.find((q) => q.urgent === isUrgent(t) && q.important === !!t.important);

function TachesTab({ data, save, notify }) {
  const [text, setText] = useState("");
  const [clientId, setClientId] = useState(() => lsGet("vp-task-client"));
  const [due, setDue] = useState("");
  const [urgent, setUrgent] = useState(false);
  const [important, setImportant] = useState(true);
  const [filter, setFilter] = useState("tous");
  const [showDone, setShowDone] = useState(false);
  const [copied, setCopied] = useState("");
  const [menuId, setMenuId] = useState(null);
  const [overKey, setOverKey] = useState(null);
  const inputRef = useRef(null);

  const tasks = data.tasks || [];
  const clientName = (id) => shortName(data.clients.find((c) => c.id === id));
  const setTasks = (next) => save({ ...data, tasks: next });
  const pickDue = (v) => { setDue(v); if (v && v <= addDaysISO(localISO(), 2)) setUrgent(true); };
  const pickClient = (v) => { setClientId(v); lsSet("vp-task-client", v); };
  const addTask = () => {
    if (!text.trim()) return;
    setTasks([...tasks, { id: uid(), text: text.trim(), clientId: clientId || null, due: due || "", urgent, important, done: false, sent: false, createdAt: new Date().toISOString() }]);
    setText(""); setDue(""); setUrgent(false); setImportant(true);
    if (inputRef.current) inputRef.current.focus();
  };
  const patch = (id, p) => setTasks(tasks.map((t) => (t.id === id ? { ...t, ...p } : t)));
  const toggleDone = (t) => {
    const done = !t.done;
    save(applyTaskDone(data, t, done));
    if (done) notify("Tâche terminée", (d) => applyTaskDone(d, t, false));
  };
  const removeTask = (t) => {
    setTasks(tasks.filter((x) => x.id !== t.id));
    setMenuId(null);
    notify("Tâche supprimée", (d) => ({ ...d, tasks: [...(d.tasks || []), t] }));
  };
  const moveTo = (t, key) => {
    const q = QUADRANTS.find((x) => x.key === key);
    if (!q || (q.urgent === isUrgent(t) && q.important === !!t.important)) return;
    patch(t.id, { urgent: q.urgent, important: q.important });
    if (!q.urgent && t.due && t.due <= addDaysISO(localISO(), 2)) notify("L'échéance est proche : la tâche reste urgente. Change son échéance pour la déplacer.");
  };

  const today = localISO();
  const visible = tasks.filter((t) => (filter === "tous" || (filter === "aucun" ? !t.clientId : t.clientId === filter)) && (showDone || !t.done));
  const sortTasks = (a, b) => (a.due || "9999").localeCompare(b.due || "9999");
  const pending = tasks.filter((t) => !t.done);
  const toSend = pending.filter((t) => !t.sent);
  const copyForTasks = async () => {
    const lines = toSend.map((t) => `- ${t.clientId ? `[${clientName(t.clientId)}] ` : ""}${t.text}${t.due ? ` | échéance ${t.due}` : ""} | ${quadrantOf(t).title}`);
    const out = `Tâches Vulpix à créer dans Google Tasks (${lines.length}) :\n${lines.join("\n")}`;
    try {
      await navigator.clipboard.writeText(out);
      setTasks(tasks.map((t) => (toSend.some((s) => s.id === t.id) ? { ...t, sent: true } : t)));
      setCopied(`${lines.length} tâche(s) copiée(s). Colle-les-moi dans le chat.`);
    } catch (e) { setCopied("Copie impossible sur ce navigateur."); }
    setTimeout(() => setCopied(""), 5000);
  };
  const toggleStyle = (on, color, bg) => ({
    cursor: "pointer", fontFamily: FONT, fontSize: 12, fontWeight: 500, padding: "7px 12px", borderRadius: 10,
    border: `1px solid ${on ? color : C.line}`, background: on ? bg : C.card, color: on ? color : C.gray,
  });
  const activeClients = data.clients.filter((c) => c.status !== "perdu");

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <Card>
        <SectionTitle right={
          <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
            {copied && <span style={{ fontSize: 12, color: C.green }}>{copied}</span>}
            <Btn small variant="ghost" onClick={copyForTasks}><Download size={13} />Copier pour Google Tasks ({toSend.length})</Btn>
          </div>
        }>Tâches par client</SectionTitle>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
          <input ref={inputRef} autoFocus style={{ ...inputStyle, flex: "1 1 220px" }} placeholder="Nouvelle tâche, puis Entrée" value={text}
            onChange={(e) => setText(e.target.value)} onKeyDown={(e) => e.key === "Enter" && addTask()} />
          <select style={inputStyle} value={clientId} onChange={(e) => pickClient(e.target.value)} aria-label="Client">
            <option value="">Aucun client</option>
            {activeClients.map((c) => <option key={c.id} value={c.id}>{shortName(c)}</option>)}
          </select>
          <button type="button" onClick={() => setUrgent(!urgent)} style={toggleStyle(urgent, C.red, C.redBg)}>Urgent</button>
          <button type="button" onClick={() => setImportant(!important)} style={toggleStyle(important, C.blue, C.blueBg)}>Important</button>
          <Btn onClick={addTask}><Plus size={13} />Ajouter</Btn>
        </div>
        <div style={{ marginTop: 10 }}><DateChips value={due} onChange={pickDue} /></div>
        <div style={{ fontSize: 11, color: C.faint, marginTop: 8 }}>Le client choisi reste sélectionné pour enchaîner. Une échéance dans moins de 3 jours rend la tâche urgente automatiquement. Glisse une tâche dans une autre case, ou ouvre « ⋯ » pour la déplacer.</div>
        <div style={{ display: "flex", gap: 8, marginTop: 10, alignItems: "center", flexWrap: "wrap" }}>
          <select style={{ ...inputStyle, fontSize: 12 }} value={filter} onChange={(e) => setFilter(e.target.value)} aria-label="Filtrer par client">
            <option value="tous">Tous les clients</option>
            <option value="aucun">Sans client</option>
            {activeClients.map((c) => <option key={c.id} value={c.id}>{shortName(c)}</option>)}
          </select>
          <label style={{ fontSize: 12, color: C.gray, display: "flex", gap: 6, alignItems: "center", cursor: "pointer" }}>
            <input type="checkbox" checked={showDone} onChange={(e) => setShowDone(e.target.checked)} />Afficher les tâches faites
          </label>
          <span style={{ fontSize: 12, color: C.faint }}>{pending.length} en cours</span>
        </div>
      </Card>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(min(380px, 100%), 1fr))", gap: 16 }}>
        {QUADRANTS.map((q) => {
          const list = visible.filter((t) => isUrgent(t) === q.urgent && !!t.important === q.important).sort(sortTasks);
          return (
            <div key={q.key}
              onDragOver={(e) => { e.preventDefault(); setOverKey(q.key); }}
              onDragLeave={() => setOverKey((k) => (k === q.key ? null : k))}
              onDrop={(e) => { e.preventDefault(); setOverKey(null); const t = tasks.find((x) => x.id === e.dataTransfer.getData("text/plain")); if (t) moveTo(t, q.key); }}
              style={{ outline: overKey === q.key ? `2px dashed ${q.color}` : "2px dashed transparent", outlineOffset: 2, borderRadius: 16, display: "flex", flexDirection: "column" }}>
              <Card style={{ padding: 16, flex: 1 }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 10 }}>
                  <div>
                    <div style={{ fontSize: 14, fontWeight: 600, color: q.color }}>{q.title}</div>
                    <div style={{ fontSize: 11, color: C.faint }}>{q.sub}</div>
                  </div>
                  <Badge color={q.color} bg={q.bg}>{list.filter((t) => !t.done).length}</Badge>
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                  {list.length === 0 && <div style={{ fontSize: 12, color: C.faint, padding: "6px 2px" }}>Rien ici.</div>}
                  {list.map((t) => {
                    const late = t.due && !t.done && t.due < today;
                    const auto = !t.urgent && isUrgent(t);
                    return (
                      <div key={t.id} draggable onDragStart={(e) => e.dataTransfer.setData("text/plain", t.id)} style={{ background: C.sunken, borderRadius: 8, padding: "8px 10px", cursor: "grab" }}>
                        <div style={{ display: "flex", gap: 8, alignItems: "flex-start" }}>
                          <input type="checkbox" checked={!!t.done} onChange={() => toggleDone(t)} style={{ marginTop: 3 }} aria-label="Fait" />
                          <div style={{ flex: 1, fontSize: 12, textDecoration: t.done ? "line-through" : "none", color: t.done ? C.gray : C.ink }}>
                            {t.clientId && <strong>{clientName(t.clientId)} — </strong>}{t.text}
                            {t.due && <span style={{ color: late ? C.red : C.gray }}> · {fmtDateFR(t.due)}{late ? " (en retard)" : ""}</span>}
                            {auto && <span style={{ color: C.orangeText }}> · urgent auto</span>}
                            {t.recurring && <span style={{ color: C.faint }}> · récurrente</span>}
                            {t.projectId && <span style={{ color: C.blue }}> · chantier</span>}
                            {t.sent && <span style={{ color: C.faint }}> · envoyée à Tasks</span>}
                          </div>
                          <button aria-label="Options de la tâche" title="Déplacer, changer l'échéance, supprimer" onClick={() => setMenuId(menuId === t.id ? null : t.id)} style={{ border: "none", background: "transparent", cursor: "pointer", padding: 2 }}>
                            <MoreHorizontal size={16} color={menuId === t.id ? C.ink : C.gray} />
                          </button>
                        </div>
                        {menuId === t.id && (
                          <div style={{ marginTop: 10, paddingTop: 10, borderTop: `1px solid ${C.line}`, display: "flex", flexDirection: "column", gap: 8 }}>
                            <div style={{ fontSize: 11, color: C.gray }}>Déplacer vers</div>
                            <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                              {QUADRANTS.filter((x) => x.key !== q.key).map((x) => (
                                <button key={x.key} onClick={() => { moveTo(t, x.key); setMenuId(null); }} style={{ cursor: "pointer", fontFamily: FONT, fontSize: 12, padding: "5px 10px", borderRadius: 999, border: `1px solid ${x.color}`, background: x.bg, color: x.color }}>{x.title}</button>
                              ))}
                            </div>
                            <div style={{ fontSize: 11, color: C.gray }}>Échéance</div>
                            <DateChips value={t.due} onChange={(v) => patch(t.id, { due: v })} />
                            <div><Btn small variant="danger" onClick={() => removeTask(t)}><Trash2 size={12} />Supprimer la tâche</Btn></div>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </Card>
            </div>
          );
        })}
      </div>
      <RecurringCard data={data} save={save} />
    </div>
  );
}

/* ============================== RENTABILITÉ PAR CLIENT (calcul partagé) ============================== */
function clientRates(data, nMonths) {
  const now = new Date();
  const monthsList = [];
  const firstSession = data.sessions.map((s) => (s.date || "").slice(0, 7)).filter(Boolean).sort()[0] || monthKey(now);
  for (let i = nMonths - 1; i >= 0; i--) {
    const k = monthKey(new Date(now.getFullYear(), now.getMonth() - i, 1));
    if (k >= firstSession) monthsList.push(k);
  }
  // le mois en cours ne compte qu'au prorata des jours écoulés
  const weightOf = (m) => (m === monthKey(now) ? now.getDate() / new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate() : 1);
  const minutes = {};
  data.sessions.filter((s) => s.date && monthsList.includes(s.date.slice(0, 7))).forEach((s) => {
    const d = Number(s.duration) || 0;
    const cl = s.clients || [];
    if (d <= 0 || cl.length === 0) return;
    const wts = cl.map((x) => ((s.category === "posts" || s.category === "geoposts") && x.count > 0 ? x.count : 1));
    const sum = wts.reduce((a, b) => a + b, 0);
    cl.forEach((x, i) => { minutes[x.id] = (minutes[x.id] || 0) + (d * wts[i]) / sum; });
  });
  const byId = {};
  data.clients.forEach((c) => {
    const active = monthsList.filter((m) => !c.startDate || c.startDate.slice(0, 7) <= m).reduce((a, m) => a + weightOf(m), 0);
    const hours = (minutes[c.id] || 0) / 60;
    const revenu = (Number(c.mrr) || 0) * active;
    byId[c.id] = { hours, revenu, rate: hours > 0 ? revenu / hours : null };
  });
  return byId;
}

/* ============================== FICHE CLIENT : VUE D'ENSEMBLE ============================== */
function ClientOverview({ client, data, save, notify }) {
  const [text, setText] = useState("");
  const tasks = (data.tasks || []).filter((t) => t.clientId === client.id && !t.done).sort((a, b) => (a.due || "9999").localeCompare(b.due || "9999"));
  const projects = (data.projects || []).filter((p) => p.clientId === client.id);
  const enc = (data.encaissements || []).filter((e) => e.clientId === client.id && e.month === monthKey(new Date()));
  const encState = enc.length === 0 ? ["Pas de ligne", C.gray] : enc.every((e) => e.paid) ? ["Payé", C.green] : ["À encaisser", C.orangeText];
  const r = clientRates(data, 3)[client.id];
  const addTask = () => {
    if (!text.trim()) return;
    const t = { id: uid(), text: text.trim(), clientId: client.id, due: "", urgent: false, important: true, done: false, sent: false, createdAt: new Date().toISOString() };
    save({ ...data, tasks: [...(data.tasks || []), t] });
    notify("Tâche ajoutée", (d) => ({ ...d, tasks: (d.tasks || []).filter((x) => x.id !== t.id) }));
    setText("");
  };
  const tile = (label, value, color) => (
    <div style={{ background: C.card, borderRadius: 10, padding: "8px 10px", flex: 1 }}>
      <div style={{ fontSize: 10, color: C.gray }}>{label}</div>
      <div style={{ fontSize: 14, fontWeight: 600, color: color || C.ink }}>{value}</div>
    </div>
  );
  return (
    <div style={{ background: C.sunken, borderRadius: 12, padding: 12, marginBottom: 18, display: "flex", flexDirection: "column", gap: 12 }}>
      <div style={{ fontSize: 12, fontWeight: 600, color: C.ink }}>Vue d'ensemble</div>
      <div style={{ display: "flex", gap: 8 }}>
        {tile("Encaissement du mois", encState[0], encState[1])}
        {tile("Rentabilité (3 mois)", r && r.rate ? `${euro1(r.rate)}/h` : "—")}
        {tile("Tâches ouvertes", String(tasks.length), tasks.length ? C.ink : C.gray)}
      </div>
      {projects.length > 0 && (
        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
          {projects.map((p) => (
            <div key={p.id}>
              <div style={{ fontSize: 12, color: C.ink2, marginBottom: 4 }}>{p.title}{nextStep(p) ? <span style={{ color: C.gray }}> · prochaine : {nextStep(p).label}</span> : <span style={{ color: C.green }}> · terminé</span>}</div>
              <ProgressBar project={p} />
            </div>
          ))}
        </div>
      )}
      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
        {tasks.slice(0, 5).map((t) => (
          <label key={t.id} style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 12, background: C.card, borderRadius: 8, padding: "6px 10px", cursor: "pointer" }}>
            <input type="checkbox" checked={false} onChange={() => { save(applyTaskDone(data, t, true)); notify("Tâche terminée", (d) => applyTaskDone(d, t, false)); }} />
            <span style={{ flex: 1 }}>{t.text}</span>
            {t.due && <span style={{ color: t.due < localISO() ? C.red : C.gray, fontSize: 11 }}>{fmtDateFR(t.due)}</span>}
          </label>
        ))}
        {tasks.length > 5 && <div style={{ fontSize: 11, color: C.faint }}>+ {tasks.length - 5} autre(s) dans l'onglet Tâches</div>}
        <div style={{ display: "flex", gap: 8 }}>
          <input style={{ ...inputStyle, flex: 1, fontSize: 12 }} placeholder={`Ajouter une tâche pour ${shortName(client)}`} value={text} onChange={(e) => setText(e.target.value)} onKeyDown={(e) => e.key === "Enter" && addTask()} />
          <Btn small onClick={addTask}><Plus size={12} /></Btn>
        </div>
      </div>
    </div>
  );
}

/* ============================== FOCUS DU JOUR ============================== */
function FocusCard({ data, save, notify, onNavigate }) {
  const open = (data.tasks || []).filter((t) => !t.done);
  const score = (t) => (isUrgent(t) && t.important ? 0 : t.important ? 1 : isUrgent(t) ? 2 : 3);
  const top = [...open].sort((a, b) => score(a) - score(b) || (a.due || "9999").localeCompare(b.due || "9999")).slice(0, 3);
  const today = localISO();
  return (
    <Card>
      <SectionTitle right={<Btn small variant="ghost" onClick={() => onNavigate("taches")}>Toutes les tâches ({open.length})<ChevronRight size={13} /></Btn>}>Focus du jour</SectionTitle>
      {top.length === 0 ? (
        <div style={{ fontSize: 13, color: C.gray }}>Aucune tâche en cours. Le bouton « + » en bas à droite en ajoute une en deux gestes.</div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
          {top.map((t) => {
            const q = quadrantOf(t);
            const cl = data.clients.find((c) => c.id === t.clientId);
            return (
              <label key={t.id} style={{ display: "flex", gap: 10, alignItems: "center", background: C.sunken, borderRadius: 10, padding: "10px 12px", cursor: "pointer", borderLeft: `4px solid ${q.color}` }}>
                <input type="checkbox" checked={false} aria-label="Fait" onChange={() => { save(applyTaskDone(data, t, true)); notify("Tâche terminée", (d) => applyTaskDone(d, t, false)); }} />
                <span style={{ flex: 1, fontSize: 14 }}>{cl && <b>{shortName(cl)} — </b>}{t.text}</span>
                {t.due && <span style={{ fontSize: 12, color: t.due < today ? C.red : C.gray }}>{t.due < today ? "en retard · " : ""}{fmtDateFR(t.due)}</span>}
              </label>
            );
          })}
        </div>
      )}
    </Card>
  );
}

/* ============================== FINANCES : ENCAISSEMENTS, STRIPE, SIMULATEUR, RENTABILITÉ ============================== */
const normTxt = (s) => String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
const toNum = (s) => {
  let v = String(s == null ? "" : s).replace(/[^\d.,-]/g, "");
  if (v.includes(",") && v.includes(".")) v = v.replace(/\./g, "");
  v = v.replace(",", ".");
  return parseFloat(v) || 0;
};

function parseCSV(text) {
  const first = text.split(/\r?\n/)[0] || "";
  const sep = (first.match(/;/g) || []).length > (first.match(/,/g) || []).length ? ";" : ",";
  const rows = [];
  let row = [], cur = "", q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch;
    } else if (ch === '"') q = true;
    else if (ch === sep) { row.push(cur); cur = ""; }
    else if (ch === "\n") { row.push(cur); rows.push(row); row = []; cur = ""; }
    else if (ch !== "\r") cur += ch;
  }
  if (cur !== "" || row.length) { row.push(cur); rows.push(row); }
  return rows.filter((r) => r.some((x) => x.trim() !== ""));
}

const clientAliases = (c) => (c.name || "").split(/[/()]/).map((x) => normTxt(x)).filter((x) => x.length >= 3);
const matchClient = (clients, hay) => {
  const h = ` ${normTxt(hay)} `;
  const compact = h.replace(/ /g, "");
  return clients.find((c) => clientAliases(c).some((a) => h.includes(` ${a} `) || (a.length >= 8 && compact.includes(a.replace(/ /g, ""))))) || null;
};

// Export « Paiements » de Stripe (CSV) → lignes d'encaissement. Aucune clé API n'est nécessaire.
function importStripeCSV(text, data) {
  const rows = parseCSV(text.replace(/^﻿/, ""));
  if (rows.length < 2) return { error: "Fichier vide ou illisible." };
  const head = rows[0].map(normTxt);
  const find = (...res) => head.findIndex((h) => res.some((r) => r.test(h)));
  const iId = find(/^id$/);
  const iDate = find(/created|cree|^date/);
  const iAmt = find(/^amount$/, /^montant$/);
  const iRef = find(/refunded|rembours/);
  const iStatus = find(/^status$/, /^statut$/);
  const iDesc = find(/^description$/);
  const iName = find(/customer description|description du client|customer name|nom du client/);
  const iMail = find(/customer email|e mail du client|email du client/);
  if (iAmt < 0 || iDate < 0) return { error: "Colonnes « Montant » et « Date » introuvables : exporte les paiements depuis Stripe (Paiements → Exporter)." };
  const known = new Set((data.encaissements || []).map((e) => e.ref).filter(Boolean));
  const lines = [];
  let doublons = 0, ignores = 0, sansClient = 0;
  rows.slice(1).forEach((r) => {
    const status = iStatus >= 0 ? normTxt(r[iStatus]) : "paid";
    if (!/paid|succeeded|reussi|paye|success/.test(status)) { ignores++; return; }
    const amount = toNum(r[iAmt]) - (iRef >= 0 ? toNum(r[iRef]) : 0);
    if (amount <= 0) { ignores++; return; }
    const d = String(r[iDate] || "").trim();
    let iso = "";
    const m1 = d.match(/^(\d{4})-(\d{2})-(\d{2})/), m2 = d.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
    if (m1) iso = `${m1[1]}-${m1[2]}-${m1[3]}`; else if (m2) iso = `${m2[3]}-${m2[2]}-${m2[1]}`;
    if (!iso) { ignores++; return; }
    const label = [iName >= 0 ? r[iName] : "", iMail >= 0 ? r[iMail] : "", iDesc >= 0 ? r[iDesc] : ""].filter(Boolean).join(" · ");
    const ref = iId >= 0 && r[iId] ? r[iId] : `${iso}|${amount}|${label}`;
    if (known.has(ref)) { doublons++; return; }
    known.add(ref);
    const cl = matchClient(data.clients, label);
    if (!cl) sansClient++;
    lines.push({ id: uid(), clientId: cl ? cl.id : null, month: iso.slice(0, 7), amount, invoiceNo: "", paid: true, paidDate: iso, mode: "stripe", ref, label });
  });
  return { lines, doublons, ignores, sansClient };
}

function EncaissementsCard({ data, save, computed }) {
  const cur = computed.curMonth;
  const months = useMemo(() => {
    const out = [];
    const base = new Date();
    for (let i = -5; i <= 1; i++) out.push(monthKey(new Date(base.getFullYear(), base.getMonth() + i, 1)));
    (data.encaissements || []).forEach((e) => { if (!out.includes(e.month)) out.push(e.month); });
    return out.sort().reverse();
  }, [data.encaissements]);
  const [month, setMonth] = useState(cur);
  const [msg, setMsg] = useState("");
  const [newClient, setNewClient] = useState("");
  const [newAmount, setNewAmount] = useState("");
  const enc = data.encaissements || [];
  const rows = enc.filter((e) => e.month === month).sort((a, b) => shortName(data.clients.find((c) => c.id === a.clientId)).localeCompare(shortName(data.clients.find((c) => c.id === b.clientId))));
  const facture = rows.reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const encaisse = rows.filter((e) => e.paid).reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const setEnc = (next) => save({ ...data, encaissements: next });
  const patch = (id, p) => setEnc(enc.map((e) => (e.id === id ? { ...e, ...p } : e)));

  const generate = () => {
    const todo = data.clients.filter((c) => c.status === "actif" && c.mrr > 0 && (!c.startDate || c.startDate.slice(0, 7) <= month) && !rows.some((e) => e.clientId === c.id));
    if (!todo.length) { setMsg("Toutes les lignes du mois existent déjà."); return; }
    setEnc([...enc, ...todo.map((c) => ({ id: uid(), clientId: c.id, month, amount: Number(c.mrr), invoiceNo: "", paid: false, paidDate: "", mode: c.payment || "" }))]);
    setMsg(`${todo.length} ligne(s) créée(s) à partir des MRR.`);
  };
  const addLine = () => {
    if (!newAmount) return;
    setEnc([...enc, { id: uid(), clientId: newClient || null, month, amount: Number(newAmount), invoiceNo: "", paid: false, paidDate: "", mode: "" }]);
    setNewAmount("");
  };
  const onFile = (e) => {
    const f = e.target.files && e.target.files[0];
    if (!f) return;
    const reader = new FileReader();
    reader.onload = () => {
      const res = importStripeCSV(String(reader.result || ""), data);
      if (res.error) { setMsg(res.error); return; }
      // une ligne Stripe remplace la ligne « à encaisser » du même client et du même mois (même montant)
      let next = [...enc];
      res.lines.forEach((l) => {
        const idx = next.findIndex((x) => !x.paid && x.clientId && x.clientId === l.clientId && x.month === l.month && Number(x.amount) === l.amount);
        if (idx >= 0) next[idx] = { ...next[idx], paid: true, paidDate: l.paidDate, mode: "stripe", ref: l.ref, label: l.label };
        else next.push(l);
      });
      setEnc(next);
      setMsg(`${res.lines.length} paiement(s) importé(s), ${res.doublons} déjà présent(s), ${res.ignores} ignoré(s) (échoués ou remboursés)${res.sansClient ? `, ${res.sansClient} à rattacher à un client ci-dessous` : ""}.`);
    };
    reader.readAsText(f);
    e.target.value = "";
  };
  const orphan = enc.filter((e) => !e.clientId && e.month === month).length;

  return (
    <Card>
      <SectionTitle right={
        <select style={inputStyle} value={month} onChange={(e) => setMonth(e.target.value)} aria-label="Mois">
          {months.map((m) => <option key={m} value={m}>{monthLabel(m)}</option>)}
        </select>
      }>Encaissements</SectionTitle>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 10, marginBottom: 14 }}>
        {[["Facturé", facture, C.ink], ["Encaissé", encaisse, C.green], ["Reste à encaisser", facture - encaisse, facture - encaisse > 0 ? C.orangeText : C.gray]].map(([l, v, col]) => (
          <div key={l} style={{ background: C.sunken, borderRadius: 10, padding: "10px 12px" }}>
            <div style={{ fontSize: 11, color: C.gray }}>{l}</div>
            <div style={{ fontSize: 18, fontWeight: 600, color: col }}>{euro(v)}</div>
          </div>
        ))}
      </div>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
        <Btn small onClick={generate}><Plus size={13} />Générer les lignes du mois</Btn>
        <label className="vx-btn" style={{ cursor: "pointer", fontFamily: FONT, fontWeight: 500, fontSize: 12, padding: "6px 11px", borderRadius: 10, display: "inline-flex", alignItems: "center", gap: 7, background: C.card, color: C.ink, border: `1px solid ${C.line}` }}>
          <Download size={13} />Importer un export Stripe (CSV)
          <input type="file" accept=".csv,text/csv" onChange={onFile} style={{ display: "none" }} />
        </label>
      </div>
      {msg && <div style={{ fontSize: 12, color: C.ink2, background: C.blueBg, borderRadius: 8, padding: "8px 10px", marginBottom: 12 }}>{msg}</div>}
      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
        {rows.length === 0 && <div style={{ fontSize: 12, color: C.faint }}>Aucune ligne pour {monthLabel(month)}. « Générer » crée une ligne par client actif, au montant de son MRR.</div>}
        {rows.map((e) => (
          <div key={e.id} style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap", background: e.paid ? C.greenBg : C.sunken, borderRadius: 8, padding: "7px 10px" }}>
            <input type="checkbox" checked={!!e.paid} aria-label="Encaissé" onChange={() => patch(e.id, { paid: !e.paid, paidDate: !e.paid ? localISO() : "" })} />
            <select style={{ ...inputStyle, fontSize: 12, padding: "5px 8px", flex: "1 1 150px" }} value={e.clientId || ""} onChange={(ev) => {
              const cid = ev.target.value || null;
              // un paiement rattaché remplace la ligne « à encaisser » identique du même client
              setEnc(enc.filter((x) => !(cid && e.paid && x.id !== e.id && !x.paid && x.clientId === cid && x.month === e.month && Number(x.amount) === Number(e.amount))).map((x) => (x.id === e.id ? { ...x, clientId: cid } : x)));
            }} aria-label="Client">
              <option value="">{e.label ? `À rattacher : ${e.label.slice(0, 40)}` : "Sans client"}</option>
              {data.clients.filter((c) => c.status !== "perdu").map((c) => <option key={c.id} value={c.id}>{shortName(c)}</option>)}
            </select>
            <input type="number" style={{ ...inputStyle, fontSize: 12, padding: "5px 8px", width: 90 }} value={e.amount} onChange={(ev) => patch(e.id, { amount: parseFloat(ev.target.value) || 0 })} aria-label="Montant" />
            <input style={{ ...inputStyle, fontSize: 12, padding: "5px 8px", width: 110 }} placeholder="N° facture" value={e.invoiceNo || ""} onChange={(ev) => patch(e.id, { invoiceNo: ev.target.value })} />
            <span style={{ fontSize: 11, color: C.gray, minWidth: 54 }}>{e.mode === "stripe" ? "Stripe" : e.mode === "virement" ? "Virement" : ""}{e.paid && e.paidDate ? ` · ${fmtDateFR(e.paidDate)}` : ""}</span>
            <button aria-label="Supprimer" onClick={() => setEnc(enc.filter((x) => x.id !== e.id))} style={{ border: "none", background: "transparent", cursor: "pointer" }}><Trash2 size={13} color={C.gray} /></button>
          </div>
        ))}
      </div>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 12 }}>
        <select style={{ ...inputStyle, fontSize: 12 }} value={newClient} onChange={(e) => setNewClient(e.target.value)} aria-label="Client de la ligne à ajouter">
          <option value="">Ligne libre (sans client)</option>
          {data.clients.filter((c) => c.status !== "perdu").map((c) => <option key={c.id} value={c.id}>{shortName(c)}</option>)}
        </select>
        <input type="number" style={{ ...inputStyle, fontSize: 12, width: 100 }} placeholder="Montant" value={newAmount} onChange={(e) => setNewAmount(e.target.value)} onKeyDown={(e) => e.key === "Enter" && addLine()} />
        <Btn small variant="ghost" onClick={addLine}><Plus size={12} />Ajouter une ligne</Btn>
      </div>
      {orphan > 0 && <div style={{ fontSize: 11, color: C.orangeText, marginTop: 10 }}>{orphan} ligne(s) sans client : rattache-les pour que le suivi par client soit juste.</div>}
      <div style={{ fontSize: 11, color: C.faint, marginTop: 12, lineHeight: 1.5 }}>
        Ces lignes alimentent le CA de la carte « Seuils fiscaux » : un mois passé compte pour les paiements encaissés ; le mois en cours pour le plus élevé entre les lignes et le MRR. Un CA saisi à la main dans Réglages reste prioritaire. L'import Stripe se fait par export CSV : une clé API Stripe n'a rien à faire dans une page web.
      </div>
    </Card>
  );
}

function SimulateurVL({ data, save, computed }) {
  const saved = (data.settings && data.settings.simu) || {};
  const [leg, setLeg] = useState(saved.leg ?? 44800);
  const [ep, setEp] = useState(saved.ep ?? 19310);
  const [per, setPer] = useState(saved.per ?? 0);
  const [limit, setLimit] = useState(saved.limit ?? 73948);
  const [changes, setChanges] = useState(saved.changes ?? [{ id: uid(), label: "Romy repasse à 149 € (janv. 2027)", delta: -110, on: true }]);
  const [ups, setUps] = useState(saved.ups ?? {});
  const [savedMsg, setSavedMsg] = useState("");

  const pendingUps = [];
  data.clients.filter((c) => c.status === "actif").forEach((c) => (c.upgrades || []).filter((u) => u.statut === "en attente").forEach((u) => {
    const delta = Math.max(0, (Number(u.montant) || 0) - (Number(c.mrr) || 0));
    if (delta > 0) pendingUps.push({ key: `${c.id}:${u.id}`, label: `Upgrade ${shortName(c)} → ${euro(u.montant)}`, delta });
  }));

  const outils = Number(data.settings.coutsOutils) || 35;
  const prudent = Number(data.settings.caRepereLiberatoire) / 12 || 2525;
  const mrr = computed.mrrActif + changes.filter((c) => c.on).reduce((s, c) => s + (Number(c.delta) || 0), 0) + pendingUps.filter((u) => ups[u.key]).reduce((s, u) => s + u.delta, 0);
  const ca = mrr * 12;
  const rfrHors = 0.9 * (leg + ep) + 1200 - per;
  const rfr = rfrHors + 0.5 * ca;
  const marge = limit - rfr;
  const hasVl = rfr <= limit;
  const maxCa = Math.max(0, (limit - rfrHors) * 2);
  const maxMrr = maxCa / 12;
  const maxLeg = (limit - 1200 + per - 0.5 * ca) / 0.9 - ep;
  const netOf = (caX, vl, p) => caX * (1 - (vl ? 0.231 : 0.269)) - outils * 12 + p * 0.11;
  const net = netOf(ca, hasVl, per);
  const capEff = Math.min(3125, maxMrr);
  const zmEnd = maxCa * 1.052;
  const needPer = Math.ceil((rfr - limit) / 100) * 100;
  const perPic = Math.max(0, Math.ceil((0.9 * (45300 + ep) + 1200 + 0.5 * ca - limit) / 100) * 100);

  let alert;
  if (!hasVl) alert = { kind: "bad", html: <><b>Perte du versement libératoire :</b> le RFR dépasse le plafond de {euro(-marge)}. Surcoût estimé : environ 1 100 €/an d'impôt. Un versement PER d'environ <b>{euro(needPer)}</b> avant le 31/12 rétablirait l'éligibilité (effet du PER sur le RFR à valider avec un comptable).</> };
  else if (ca > 37500) alert = { kind: "warn", html: <><b>Franchise de TVA dépassée</b> (3 125 €/mois) : tu gardes le versement libératoire mais tu passes en TVA.</> };
  else if (maxLeg < 45300) alert = { kind: "ok", html: <><b>Versement libératoire tenu</b> tant que ton net imposable Legallais reste sous <b>{euro(maxLeg)}</b>. Si les primes remontaient au pic 2024 (45 300 €), un PER d'environ <b>{euro(perPic)}</b> suffirait.</> };
  else alert = { kind: "ok", html: <><b>Marge confortable :</b> même au pic 2024 (45 300 €), le versement libératoire reste tenu.</> };
  const alertStyle = { bad: { bg: C.redBg, col: C.red }, warn: { bg: C.orangeBg, col: C.orangeText }, ok: { bg: C.greenBg, col: C.green } }[alert.kind];

  const worstMax = (((limit - (0.9 * (45300 + ep) + 1200)) * 2) / 12);
  const series = [];
  for (let m = 1800; m <= 3400; m += 20) series.push({ mrr: m, scenario: Math.round(netOf(m * 12, m <= maxMrr, per)), pire: Math.round(netOf(m * 12, m <= worstMax, 0)) });

  const memo = () => {
    save({ ...data, settings: { ...data.settings, simu: { leg, ep, per, limit, changes, ups } } });
    setSavedMsg("Hypothèses mémorisées."); setTimeout(() => setSavedMsg(""), 3000);
  };
  const Slide = ({ label, value, set, min, max, step, pills }) => (
    <div style={{ marginBottom: 14 }}>
      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, color: C.gray, fontWeight: 500, marginBottom: 4 }}><span>{label}</span><span style={{ color: C.ink, fontWeight: 600 }}>{euro(value)}</span></div>
      <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
        <input type="range" min={min} max={max} step={step} value={value} onChange={(e) => set(Number(e.target.value))} style={{ flex: 1, accentColor: C.orange }} />
        <input type="number" style={{ ...inputStyle, width: 92, padding: "5px 8px", fontSize: 13 }} value={value} onChange={(e) => set(Number(e.target.value) || 0)} />
      </div>
      <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginTop: 6 }}>
        {pills.map(([l, v]) => <button key={l} onClick={() => set(v)} style={{ cursor: "pointer", fontFamily: FONT, fontSize: 11, padding: "3px 9px", borderRadius: 999, border: `1px solid ${C.line}`, background: value === v ? C.sunken : C.card, color: C.gray }}>{l}</button>)}
      </div>
    </div>
  );
  const kpi = (title, val, sub, col) => (
    <div style={{ background: C.sunken, borderRadius: 10, padding: "10px 12px" }}>
      <div style={{ fontSize: 11, color: C.gray }}>{title}</div>
      <div style={{ fontSize: 19, fontWeight: 600, color: col || C.ink }}>{val}</div>
      <div style={{ fontSize: 11, color: C.faint }}>{sub}</div>
    </div>
  );

  return (
    <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(min(340px, 100%), 1fr))", gap: 16 }}>
      <Card>
        <SectionTitle right={<span style={{ fontSize: 12, color: C.green }}>{savedMsg}</span>}>Hypothèses du foyer</SectionTitle>
        <Slide label="Net imposable Legallais (par an)" value={leg} set={setLeg} min={32000} max={50000} step={100}
          pills={[["Est. 2026 · 39 000", 39000], ["Réel 2025 · 41 283", 41283], ["Pic corrigé · 44 800", 44800], ["Pic 2024 · 45 300", 45300]]} />
        <Slide label="Net imposable Laetitia (par an)" value={ep} set={setEp} min={15000} max={28000} step={50}
          pills={[["Avant promo · 18 000", 18000], ["Promo · 19 310", 19310], ["+150 € net · 19 800", 19800]]} />
        <Slide label="Versement PER annuel (hypothèse : déductible du RFR)" value={per} set={setPer} min={0} max={6000} step={100}
          pills={[["0", 0], ["1 000", 1000], ["2 000", 2000], ["3 000", 3000]]} />
        {per > 4800 && <div style={{ fontSize: 11, color: C.orangeText, marginBottom: 10 }}>Au-delà d'environ 4 800 €, le plafond de déduction peut être dépassé : à vérifier.</div>}
        <Field label="Plafond RFR du foyer">
          <select style={inputStyle} value={limit} onChange={(e) => setLimit(Number(e.target.value))}>
            <option value={73948}>73 948 € (2027, source secondaire)</option>
            <option value={73300}>73 300 € (prudent)</option>
            <option value={73288}>73 288 € (borne basse 2026)</option>
          </select>
        </Field>
        <div style={{ fontSize: 13, fontWeight: 600, margin: "16px 0 8px" }}>Changements de MRR à tester</div>
        <div style={{ fontSize: 11, color: C.faint, marginBottom: 8 }}>Base : MRR actuel du CRM ({euro(computed.mrrActif)}). Pour un même client, ne coche qu'une option.</div>
        <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
          {pendingUps.map((u) => (
            <label key={u.key} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: C.sunken, borderRadius: 8, padding: "7px 10px", fontSize: 12, cursor: "pointer" }}>
              <span><input type="checkbox" checked={!!ups[u.key]} onChange={() => setUps({ ...ups, [u.key]: !ups[u.key] })} /> {u.label}</span>
              <b style={{ color: C.green }}>+{euro(u.delta)}</b>
            </label>
          ))}
          {changes.map((c) => (
            <div key={c.id} style={{ display: "flex", gap: 6, alignItems: "center", background: C.sunken, borderRadius: 8, padding: "6px 10px" }}>
              <input type="checkbox" checked={c.on} onChange={() => setChanges(changes.map((x) => (x.id === c.id ? { ...x, on: !x.on } : x)))} aria-label="Activer" />
              <input style={{ ...inputStyle, flex: 1, fontSize: 12, padding: "4px 8px" }} value={c.label} onChange={(e) => setChanges(changes.map((x) => (x.id === c.id ? { ...x, label: e.target.value } : x)))} />
              <input type="number" style={{ ...inputStyle, width: 74, fontSize: 12, padding: "4px 8px" }} value={c.delta} onChange={(e) => setChanges(changes.map((x) => (x.id === c.id ? { ...x, delta: parseFloat(e.target.value) || 0 } : x)))} aria-label="Variation de MRR" />
              <button aria-label="Supprimer" onClick={() => setChanges(changes.filter((x) => x.id !== c.id))} style={{ border: "none", background: "transparent", cursor: "pointer" }}><Trash2 size={13} color={C.gray} /></button>
            </div>
          ))}
        </div>
        <div style={{ display: "flex", gap: 8, marginTop: 10, flexWrap: "wrap" }}>
          <Btn small variant="ghost" onClick={() => setChanges([...changes, { id: uid(), label: "Nouveau changement", delta: 0, on: true }])}><Plus size={12} />Ajouter un changement</Btn>
          <Btn small onClick={memo}>Mémoriser mes hypothèses</Btn>
        </div>
      </Card>

      <Card>
        <SectionTitle>Résultat</SectionTitle>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(2, 1fr)", gap: 10, marginBottom: 14 }}>
          {kpi("MRR simulé", euro(mrr), `${euro(ca)} de CA par an`, mrr > prudent ? C.orangeText : C.ink)}
          {kpi("RFR du foyer estimé", euro(rfr), hasVl ? `marge ${euro(marge)} sous le plafond` : `dépasse de ${euro(-marge)}`, hasVl ? C.green : C.red)}
          {kpi("MRR max (VL et TVA)", euro(capEff), `Legallais max à ce MRR : ${euro(Math.max(0, maxLeg))}`, mrr <= capEff ? C.green : C.red)}
          {kpi("Net Vulpix estimé", `${euro(net / 12)}/mois`, `${euro(net)} par an`, C.green)}
        </div>
        <div style={{ background: alertStyle.bg, color: alertStyle.col, borderRadius: 10, padding: "10px 12px", fontSize: 12, lineHeight: 1.55, marginBottom: 10 }}>{alert.html}</div>
        <div style={{ background: C.sunken, borderRadius: 10, padding: "10px 12px", fontSize: 12, color: C.ink2, lineHeight: 1.55, marginBottom: 10 }}>
          <b>Zone morte :</b> de {euro(maxCa)} ({euro(maxCa / 12)}/mois) à {euro(zmEnd)} de CA. {maxCa > 37500 ? "Ici la franchise de TVA arrive avant : la zone morte ne te concerne pas." : "Dedans, ton net est inférieur à celui de ton plafond ; au-delà, il le dépasse de nouveau."}
        </div>
        <div style={{ background: C.blueBg, color: C.blue, borderRadius: 10, padding: "10px 12px", fontSize: 12, lineHeight: 1.55, marginBottom: 14 }}>
          <b>Alerte d'avril 2027 :</b> compare ton net imposable Legallais cumulé à fin avril avec 2024 (17 047 €), 2025 (14 289 €) et 2026 (14 487 €). Au-dessus de ~16 500 €, tu es sur une trajectoire de pic : PER avant le 31/12 ou on limite les upgrades.
        </div>
        <div style={{ fontSize: 12, color: C.gray, marginBottom: 6 }}>Net annuel Vulpix selon le MRR (trait plein : ton scénario · pointillé : pire cas pic 2024 sans PER)</div>
        <div style={{ width: "100%", height: 240 }}>
          <ResponsiveContainer>
            <LineChart data={series} margin={{ top: 24, right: 14, bottom: 0, left: 0 }}>
              <CartesianGrid stroke={C.line} strokeDasharray="3 3" />
              <XAxis type="number" dataKey="mrr" domain={[1800, 3400]} ticks={[1800, 2200, 2600, 3000, 3400]} tick={{ fontSize: 11, fill: C.gray }} tickFormatter={(v) => `${v}€`} />
              <YAxis tick={{ fontSize: 11, fill: C.gray }} tickFormatter={(v) => `${Math.round(v / 1000)}k`} domain={["dataMin - 1000", "dataMax + 1000"]} width={38} />
              <Tooltip formatter={(v, n) => [euro(v), n === "scenario" ? "Ton scénario" : "Pire cas"]} labelFormatter={(l) => `MRR ${l} €`} />
              {maxMrr >= 1800 && maxMrr <= 3400 && <ReferenceLine x={Math.round(maxMrr / 20) * 20} stroke="#8E5BD6" strokeDasharray="4 3" label={{ value: "plafond VL", fontSize: 10, fill: "#8E5BD6", position: "top" }} />}
              <ReferenceLine x={3125} stroke={C.zRed} strokeDasharray="4 3" label={{ value: "TVA", fontSize: 10, fill: C.zRed, position: "top" }} />
              <Line type="linear" dataKey="pire" stroke="#E667A0" strokeDasharray="5 4" dot={false} strokeWidth={1.6} isAnimationActive={false} />
              <Line type="linear" dataKey="scenario" stroke={C.zGreen} dot={false} strokeWidth={2.4} isAnimationActive={false} />
              {mrr >= 1800 && mrr <= 3400 && <ReferenceDot x={Math.round(mrr / 20) * 20} y={Math.round(net)} r={5} fill={hasVl ? C.zGreen : C.zRed} stroke="#fff" />}
            </LineChart>
          </ResponsiveContainer>
        </div>
        <div style={{ fontSize: 11, color: C.faint, marginTop: 10, lineHeight: 1.5 }}>
          Hypothèses : foyer à 2,5 parts, abattement de 10 % sur les salaires, 50 % du CA Vulpix compté dans le RFR, 1 200 € de marge, impôt marginal de 11 % pour le PER. Les plafonds par part (29 315 € en 2026, 29 579 € en 2027) viennent de sources secondaires, à confirmer sur impots.gouv.fr. L'effet du PER sur le RFR est à valider avec un comptable. Estimations, pas un conseil financier.
        </div>
      </Card>
    </div>
  );
}

function RentabiliteCard({ data, computed }) {
  const [win, setWin] = useState("3");
  const nMonths = win === "1" ? 1 : win === "3" ? 3 : 6;
  const byId = clientRates(data, nMonths);
  const [s0, s1, s2] = data.settings.tjmSeuils;
  const rows = (computed.activeClients || []).map((c) => ({ c, ...byId[c.id] }))
    .filter((r) => r.revenu > 0).sort((a, b) => (a.rate ?? Infinity) - (b.rate ?? Infinity));
  const noTime = rows.filter((r) => r.rate === null).length;
  const maxRate = Math.max(1, ...rows.map((r) => r.rate || 0));
  return (
    <Card>
      <SectionTitle right={
        <select style={inputStyle} value={win} onChange={(e) => setWin(e.target.value)} aria-label="Période">
          <option value="1">Ce mois</option><option value="3">3 derniers mois</option><option value="6">6 derniers mois</option>
        </select>
      }>Rentabilité par client</SectionTitle>
      <div style={{ fontSize: 12, color: C.gray, marginBottom: 12, lineHeight: 1.5 }}>MRR perçu sur la période (le mois en cours au prorata des jours écoulés, les mois d’avant ta première session ignorés) divisé par le temps saisi pour ce client, rendez-vous inclus. Les plus faibles en haut : ce sont ceux à augmenter ou à lâcher.</div>
      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
        {rows.map(({ c, hours, revenu, rate }) => {
          const z = rate === null ? { color: C.faint } : zoneColorForTJM(rate, data.settings.tjmSeuils);
          const w = rate === null ? 0 : Math.min(100, (rate / maxRate) * 100);
          return (
            <div key={c.id} style={{ background: C.sunken, borderRadius: 8, padding: "8px 10px" }}>
              <div style={{ display: "flex", justifyContent: "space-between", gap: 10, fontSize: 12, flexWrap: "wrap" }}>
                <span><b>{shortName(c)}</b> <span style={{ color: C.gray }}>· {euro(c.mrr)}/mois</span></span>
                <span style={{ color: rate === null ? C.faint : z.color, fontWeight: 600 }}>{rate === null ? "pas de temps saisi" : `${euro1(rate)}/h`} <span style={{ color: C.faint, fontWeight: 400 }}>· {fmtDuree(hours * 60)}</span></span>
              </div>
              <div style={{ height: 6, background: C.card, borderRadius: 4, marginTop: 6 }}><div style={{ width: `${w}%`, height: 6, background: z.color, borderRadius: 4 }} /></div>
            </div>
          );
        })}
        {rows.length === 0 && <div style={{ fontSize: 12, color: C.faint }}>Pas encore de données sur cette période.</div>}
      </div>
      <div style={{ fontSize: 11, color: C.faint, marginTop: 10 }}>Seuils : rouge sous {s0} €/h, orange sous {s1} €/h, vert sous {s2} €/h, bleu au-delà (réglables dans Réglages).{noTime > 0 ? ` ${noTime} client(s) sans session saisie sur la période.` : ""}</div>
    </Card>
  );
}

function FinancesTab({ data, save, computed }) {
  const [sub, setSub] = useState("enc");
  const subs = [["enc", "Encaissements"], ["simu", "Simulateur VL"], ["renta", "Rentabilité"]];
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <div style={{ display: "flex", gap: 4, background: C.card, border: `1px solid ${C.line}`, borderRadius: 12, padding: 3, alignSelf: "flex-start" }}>
        {subs.map(([k, l]) => (
          <button key={k} onClick={() => setSub(k)} style={{ border: "none", cursor: "pointer", fontFamily: FONT, fontSize: 13, fontWeight: 500, padding: "7px 13px", borderRadius: 9, background: sub === k ? C.sunken : "transparent", color: sub === k ? C.ink : C.gray }}>{l}</button>
        ))}
      </div>
      {sub === "enc" && <EncaissementsCard data={data} save={save} computed={computed} />}
      {sub === "simu" && <SimulateurVL data={data} save={save} computed={computed} />}
      {sub === "renta" && <RentabiliteCard data={data} computed={computed} />}
    </div>
  );
}

/* ============================== PIPELINE PROSPECTS ============================== */
const PIPELINE_STAGES = [
  { key: "contact", label: "À contacter", p: 0.1 },
  { key: "devis", label: "Devis envoyé", p: 0.3 },
  { key: "relance", label: "En relance", p: 0.4 },
  { key: "negociation", label: "Négociation", p: 0.6 },
  { key: "signature", label: "Signature imminente", p: 0.85 },
];
const stageOf = (c) => PIPELINE_STAGES.find((s) => s.key === c.stage) || PIPELINE_STAGES[1];

function PipelineCard({ data, save, computed }) {
  const prospects = data.clients.filter((c) => c.status === "prospect");
  const [name, setName] = useState("");
  const [espere, setEspere] = useState("");
  const patch = (id, p) => save({ ...data, clients: data.clients.map((c) => (c.id === id ? { ...c, ...p } : c)) });
  const add = () => {
    if (!name.trim()) return;
    save({ ...data, clients: [...data.clients, { id: uid(), name: name.trim(), sector: "", zone: "", status: "prospect", mrr: 0, mrrEspere: Number(espere) || 0, stage: "devis", payment: "", postsPerWeek: 0, upgrades: [], echeances: [], startDate: "" }] });
    setName(""); setEspere("");
  };
  const espereOf = (c) => Number(c.mrrEspere) || Number(c.mrr) || 0;
  const pondere = prospects.reduce((s, c) => s + espereOf(c) * stageOf(c).p, 0);
  const tout = prospects.reduce((s, c) => s + espereOf(c), 0);
  const prudent = (Number(data.settings.caRepereLiberatoire) || 0) / 12;
  const today = localISO();
  return (
    <Card>
      <SectionTitle>Pipeline prospects</SectionTitle>
      {prospects.length > 0 && (
        <div style={{ fontSize: 12, color: C.ink2, background: C.sunken, borderRadius: 10, padding: "9px 12px", marginBottom: 12, lineHeight: 1.6 }}>
          MRR actuel <b>{euro(computed.mrrActif)}</b> · probable <b>{euro(computed.mrrActif + pondere)}</b> (pondéré par l'avancement, +{euro(pondere)}) · si tout signe <b style={{ color: computed.mrrActif + tout > prudent ? C.orangeText : C.ink }}>{euro(computed.mrrActif + tout)}</b>
          {prudent > 0 && <> · repère prudent {euro(prudent)}{computed.mrrActif + tout > prudent ? ". Au-dessus : arbitre avec le simulateur avant de tout signer." : "."}</>}
        </div>
      )}
      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
        {prospects.map((c) => {
          const late = c.relanceDate && c.relanceDate <= today;
          return (
            <div key={c.id} style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap", background: C.sunken, borderRadius: 8, padding: "7px 10px" }}>
              <b style={{ fontSize: 12, flex: "1 1 130px" }}>{shortName(c)}</b>
              <select style={{ ...inputStyle, fontSize: 12, padding: "5px 8px" }} value={stageOf(c).key} onChange={(e) => patch(c.id, { stage: e.target.value })} aria-label="Étape">
                {PIPELINE_STAGES.map((s) => <option key={s.key} value={s.key}>{s.label}</option>)}
              </select>
              <input type="number" style={{ ...inputStyle, fontSize: 12, padding: "5px 8px", width: 80 }} value={c.mrrEspere ?? ""} placeholder="MRR €" onChange={(e) => patch(c.id, { mrrEspere: parseFloat(e.target.value) || 0 })} aria-label="MRR espéré" />
              <input type="date" style={{ ...inputStyle, fontSize: 12, padding: "5px 8px", borderColor: late ? C.zRed : C.line }} value={c.relanceDate || ""} onChange={(e) => patch(c.id, { relanceDate: e.target.value })} aria-label="Date de relance" title="Date de relance" />
              <Btn small variant="ghost" onClick={() => patch(c.id, { status: "actif", mrr: espereOf(c), startDate: today, stage: "signe" })}><Check size={12} />Signé</Btn>
              <Btn small variant="danger" onClick={() => patch(c.id, { status: "perdu" })}>Perdu</Btn>
            </div>
          );
        })}
        {prospects.length === 0 && <div style={{ fontSize: 12, color: C.faint }}>Aucun prospect en cours.</div>}
      </div>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 12 }}>
        <input style={{ ...inputStyle, flex: "1 1 160px", fontSize: 13 }} placeholder="Nouveau prospect" value={name} onChange={(e) => setName(e.target.value)} onKeyDown={(e) => e.key === "Enter" && add()} />
        <input type="number" style={{ ...inputStyle, width: 100, fontSize: 13 }} placeholder="MRR espéré" value={espere} onChange={(e) => setEspere(e.target.value)} onKeyDown={(e) => e.key === "Enter" && add()} />
        <Btn small onClick={add}><Plus size={12} />Ajouter</Btn>
      </div>
      <div style={{ fontSize: 11, color: C.faint, marginTop: 10 }}>« Signé » passe le prospect en actif avec le MRR espéré et la date du jour. Probabilités : à contacter 10 %, devis 30 %, relance 40 %, négociation 60 %, signature 85 %.</div>
    </Card>
  );
}

/* ============================== REVUE DE LA SEMAINE ============================== */
const DORMANT_DAYS = 10;

function RevueCard({ data, computed, onNavigate }) {
  const today = localISO();
  const now = new Date();
  const tasks = (data.tasks || []).filter((t) => !t.done);
  const urgentTasks = tasks.filter((t) => isUrgent(t) && t.important).sort((a, b) => (a.due || "9999").localeCompare(b.due || "9999"));
  const overdue = tasks.filter((t) => t.due && t.due < today).length;
  const relances = data.clients.filter((c) => c.status === "prospect" && c.relanceDate && c.relanceDate <= today);
  const last = {};
  data.sessions.forEach((s) => (s.clients || []).forEach((x) => { if (s.date && (!last[x.id] || s.date > last[x.id])) last[x.id] = s.date; }));
  const dormants = (computed.activeClients || []).filter((c) => c.mrr > 0).map((c) => {
    const ref = [last[c.id], c.lastContact, c.startDate].filter(Boolean).sort().pop();
    return { c, days: ref ? daysBetween(new Date(`${ref}T12:00:00`), now) : null, hasSession: !!last[c.id] };
  }).filter((x) => x.days !== null && x.days > DORMANT_DAYS).sort((a, b) => b.days - a.days);
  const chantiers = (data.projects || []).filter((p) => nextStep(p)).sort((a, b) => projectPct(b) - projectPct(a));
  const cur = computed.curMonth;
  const impayes = (data.encaissements || []).filter((e) => !e.paid && (e.month < cur || (e.month === cur && now.getDate() >= 8)));
  const horizon = addDaysISO(today, 14);
  const echeances = [];
  data.clients.filter((c) => c.status !== "perdu").forEach((c) => (c.echeances || []).forEach((e) => { if (e.date && e.date <= horizon && e.date >= addDaysISO(today, -30)) echeances.push({ c, e }); }));
  echeances.sort((a, b) => a.e.date.localeCompare(b.e.date));
  const blocks = [
    { show: urgentTasks.length > 0, title: `Tâches urgentes et importantes (${urgentTasks.length})${overdue ? ` · ${overdue} en retard` : ""}`, go: "taches",
      items: urgentTasks.slice(0, 5).map((t) => `${t.clientId ? shortName(data.clients.find((c) => c.id === t.clientId)) + " — " : ""}${t.text}${t.due ? ` (${fmtDateFR(t.due)})` : ""}`) },
    { show: impayes.length > 0, title: `À encaisser (${impayes.length}) · ${euro(impayes.reduce((s, e) => s + (Number(e.amount) || 0), 0))}`, go: "finances",
      items: impayes.slice(0, 5).map((e) => `${shortName(data.clients.find((c) => c.id === e.clientId)) || e.label || "Sans client"} — ${euro(e.amount)} (${monthLabel(e.month)})`) },
    { show: chantiers.length > 0, title: `Chantiers en cours (${chantiers.length})`, go: "clients",
      items: chantiers.slice(0, 5).map((p) => `${shortName(data.clients.find((c) => c.id === p.clientId)) || "Sans client"} — ${p.title} : ${projectPct(p)} % (prochaine : ${nextStep(p).label})${projectState(p).late ? " — en retard" : ""}`) },
    { show: relances.length > 0, title: `Relances prospects (${relances.length})`, go: "clients",
      items: relances.map((c) => `${shortName(c)} — ${stageOf(c).label}, relance prévue le ${fmtDateFR(c.relanceDate)}`) },
    { show: dormants.length > 0, title: `Clients sans activité depuis plus de ${DORMANT_DAYS} jours (${dormants.length})`, go: "temps",
      items: dormants.slice(0, 5).map((x) => `${shortName(x.c)} — ${x.days} j${x.hasSession ? " sans session" : ", aucune session saisie"}`) },
    { show: echeances.length > 0, title: `Échéances clients (${echeances.length})`, go: "clients",
      items: echeances.slice(0, 5).map(({ c, e }) => `${shortName(c)} — ${e.label} (${fmtDateFR(e.date)})`) },
  ].filter((b) => b.show);
  return (
    <Card>
      <SectionTitle>Revue de la semaine</SectionTitle>
      {blocks.length === 0 ? (
        <div style={{ fontSize: 13, color: C.green }}>Rien d'urgent : pas de tâche critique, d'impayé, de relance ni de client dormant.</div>
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(min(280px, 100%), 1fr))", gap: 12 }}>
          {blocks.map((b) => (
            <div key={b.title} style={{ background: C.sunken, borderRadius: 10, padding: "10px 12px" }}>
              <div style={{ display: "flex", justifyContent: "space-between", gap: 8, alignItems: "flex-start" }}>
                <div style={{ fontSize: 12, fontWeight: 600, color: C.ink }}>{b.title}</div>
                {onNavigate && <button onClick={() => onNavigate(b.go)} aria-label="Ouvrir" style={{ border: "none", background: "transparent", cursor: "pointer", padding: 0 }}><ChevronRight size={15} color={C.faint} /></button>}
              </div>
              <ul style={{ margin: "6px 0 0", paddingLeft: 16, fontSize: 12, color: C.ink2, lineHeight: 1.55 }}>
                {b.items.map((it, i) => <li key={i}>{it}</li>)}
              </ul>
            </div>
          ))}
        </div>
      )}
    </Card>
  );
}

/* ============================== CHANTIERS CLIENTS (BARRES D'AVANCEMENT) ============================== */
const PROJECT_TEMPLATES = [
  { key: "site", label: "Site web + référencement", steps: [["Création du site", 50], ["Transfert du domaine", 20], ["Search Console et sitemap", 30]] },
  { key: "gbp", label: "Fiche Google Business Profile", steps: [["Création ou revendication de la fiche", 40], ["Optimisation (catégories, photos, description)", 40], ["Premiers avis clients", 20]] },
  { key: "social", label: "Lancement réseaux sociaux", steps: [["Accès aux pages", 20], ["Charte et canevas", 25], ["Premiers posts publiés", 35], ["Validation du client", 20]] },
  { key: "ads", label: "Campagne Meta Ads", steps: [["Brief et budget", 20], ["Créations", 30], ["Paramétrage", 20], ["Mise en ligne", 15], ["Bilan", 15]] },
  { key: "vide", label: "Chantier vide (je définis les étapes)", steps: [] },
];
const projectPct = (p) => {
  const tot = (p.steps || []).reduce((s, x) => s + (Number(x.weight) || 0), 0);
  if (!tot) return 0;
  return Math.round(((p.steps || []).filter((x) => x.done).reduce((s, x) => s + (Number(x.weight) || 0), 0) / tot) * 100);
};
// Code couleur de l'avancement : rouge < 34 %, orange 34-66 %, jaune 67-99 %, vert = terminé
const pctColor = (pct) => (pct >= 100 ? C.zGreen : pct >= 67 ? "#F2C230" : pct >= 34 ? C.zOrange : C.zRed);
const pctText = (pct) => (pct >= 100 ? C.green : pct >= 67 ? "#8A6500" : pct >= 34 ? C.orangeText : C.red);
const nextStep = (p) => (p.steps || []).find((x) => !x.done);

// Liaison chantier <-> tâches : la tâche de la prochaine étape existe dans la matrice, cocher l'une coche l'autre.
function ensureStepTask(data, pid, sid) {
  const p = (data.projects || []).find((x) => x.id === pid);
  if (!p) return data;
  const st = sid ? p.steps.find((x) => x.id === sid) : nextStep(p);
  if (!st || st.done) return data;
  if ((data.tasks || []).some((t) => t.id === st.taskId && !t.done)) return data;
  const t = { id: uid(), text: `${p.title} : ${st.label}`, clientId: p.clientId || null, due: "", urgent: false, important: true, done: false, sent: false, createdAt: new Date().toISOString(), projectId: p.id, stepId: st.id };
  return {
    ...data,
    tasks: [...(data.tasks || []), t],
    projects: data.projects.map((q) => (q.id !== pid ? q : { ...q, steps: q.steps.map((x) => (x.id === st.id ? { ...x, taskId: t.id } : x)) })),
  };
}
function applyStepDone(data, pid, sid, done) {
  let d = { ...data, projects: data.projects.map((p) => (p.id !== pid ? p : { ...p, steps: p.steps.map((x) => (x.id !== sid ? x : { ...x, done, doneDate: done ? localISO() : "" })) })) };
  const st = d.projects.find((p) => p.id === pid).steps.find((x) => x.id === sid);
  if (st.taskId) d = { ...d, tasks: (d.tasks || []).map((t) => (t.id === st.taskId ? { ...t, done, doneDate: done ? localISO() : "" } : t)) };
  return done ? ensureStepTask(d, pid) : d;
}
function applyTaskDone(data, task, done) {
  if (task.projectId && task.stepId && (data.projects || []).some((p) => p.id === task.projectId)) {
    const d = applyStepDone(data, task.projectId, task.stepId, done);
    return { ...d, tasks: d.tasks.map((t) => (t.id === task.id ? { ...t, done, doneDate: done ? localISO() : "" } : t)) };
  }
  return { ...data, tasks: (data.tasks || []).map((t) => (t.id === task.id ? { ...t, done, doneDate: done ? localISO() : "" } : t)) };
}

function ProgressBar({ project }) {
  const tot = project.steps.reduce((s, x) => s + (Number(x.weight) || 0), 0) || 1;
  const pct = projectPct(project);
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 10, flex: 1, minWidth: 160 }}>
      <div style={{ display: "flex", gap: 2, flex: 1, height: 10 }}>
        {project.steps.length === 0 && <div style={{ flex: 1, background: C.line, borderRadius: 5 }} />}
        {project.steps.map((x) => (
          <div key={x.id} title={`${x.label} · ${x.weight}%`} style={{ flex: Math.max(1, Number(x.weight) || 0) / tot, background: x.done ? pctColor(pct) : C.line, borderRadius: 5, transition: "background .2s" }} />
        ))}
      </div>
      <b style={{ fontSize: 13, color: pct === 0 ? C.gray : pctText(pct), minWidth: 38, textAlign: "right" }}>{pct} %</b>
    </div>
  );
}

// État d'un chantier par rapport à sa date cible
function projectState(p) {
  const pct = projectPct(p);
  if (!p.targetDate || pct >= 100) return { late: false, risk: false, days: 0 };
  const today = localISO();
  const over = Math.round((new Date(`${today}T12:00:00`) - new Date(`${p.targetDate}T12:00:00`)) / 86400000);
  return { late: over > 0, risk: over <= 0 && over >= -3 && pct < 67, days: over };
}

function ProjetsCard({ data, save, notify, focus }) {
  const projects = data.projects || [];
  const [clientId, setClientId] = useState("");
  const [tpl, setTpl] = useState("site");
  const [title, setTitle] = useState("");
  const [hideDone, setHideDone] = useState(false);
  const [newStep, setNewStep] = useState({});
  const [openIds, setOpenIds] = useState([]);
  const setProjects = (next) => save({ ...data, projects: next });
  const patchProject = (id, fn) => setProjects(projects.map((p) => (p.id === id ? fn(p) : p)));
  const clients = data.clients.filter((c) => c.status === "actif" || c.status === "prospect");

  // ouverture directe d'un chantier depuis la bande du haut
  useEffect(() => {
    if (!focus) return undefined;
    setOpenIds((ids) => (ids.includes(focus.id) ? ids : [...ids, focus.id]));
    const t = setTimeout(() => { const el = document.getElementById(`proj-${focus.id}`); if (el) el.scrollIntoView({ behavior: "smooth", block: "center" }); }, 80);
    return () => clearTimeout(t);
  }, [focus]);

  const create = () => {
    const t = PROJECT_TEMPLATES.find((x) => x.key === tpl);
    const np = {
      id: uid(), clientId: clientId || null, title: title.trim() || t.label, createdAt: new Date().toISOString(), targetDate: "",
      steps: t.steps.map(([label, weight]) => ({ id: uid(), label, weight, done: false, doneDate: "" })),
    };
    save(ensureStepTask({ ...data, projects: [...projects, np] }, np.id));
    setTitle("");
    setOpenIds((ids) => [...ids, np.id]);
  };
  const toggle = (p, sid) => {
    const done = !p.steps.find((x) => x.id === sid).done;
    save(applyStepDone(data, p.id, sid, done));
    if (done) notify("Étape terminée", (d) => applyStepDone(d, p.id, sid, false));
  };
  const addStep = (p) => {
    const label = (newStep[p.id] || "").trim();
    if (!label) return;
    patchProject(p.id, (q) => ({ ...q, steps: [...q.steps, { id: uid(), label, weight: 10, done: false, doneDate: "" }] }));
    setNewStep({ ...newStep, [p.id]: "" });
  };

  const sorted = [...projects].sort((a, b) => projectPct(a) - projectPct(b));
  const visible = sorted.filter((p) => !hideDone || projectPct(p) < 100 || p.steps.length === 0);
  const doneCount = projects.filter((p) => p.steps.length > 0 && projectPct(p) === 100).length;

  return (
    <Card>
      <SectionTitle right={doneCount > 0 ? (
        <label style={{ fontSize: 12, color: C.gray, display: "flex", gap: 6, alignItems: "center", cursor: "pointer" }}>
          <input type="checkbox" checked={hideDone} onChange={(e) => setHideDone(e.target.checked)} />Masquer les terminés ({doneCount})
        </label>
      ) : null}>Chantiers en cours</SectionTitle>
      <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
        {visible.length === 0 && <div style={{ fontSize: 12, color: C.faint }}>Aucun chantier. Crée-en un ci-dessous : il se découpe en étapes, et la barre monte quand tu les coches.</div>}
        {visible.map((p) => {
          const cl = data.clients.find((c) => c.id === p.clientId);
          const nx = nextStep(p);
          const pct = projectPct(p);
          const st = projectState(p);
          return (
            <details key={p.id} id={`proj-${p.id}`} open={openIds.includes(p.id)}
              onToggle={(e) => { const o = e.currentTarget.open; setOpenIds((ids) => (o ? (ids.includes(p.id) ? ids : [...ids, p.id]) : ids.filter((i) => i !== p.id))); }}
              style={{ background: C.sunken, borderRadius: 10, padding: "10px 12px", borderLeft: `4px solid ${st.late ? C.zRed : pct === 0 ? C.line : pctColor(pct)}` }}>
              <summary style={{ cursor: "pointer", listStyle: "none" }}>
                <div style={{ display: "flex", justifyContent: "space-between", gap: 10, flexWrap: "wrap", fontSize: 13, marginBottom: 6 }}>
                  <span><b>{cl ? shortName(cl) : "Sans client"}</b> <span style={{ color: C.gray }}>· {p.title}</span></span>
                  <span style={{ fontSize: 12, color: pct === 100 ? C.green : C.gray }}>{pct === 100 ? "✓ Terminé" : nx ? `Prochaine étape : ${nx.label}` : "Aucune étape"}</span>
                </div>
                <ProgressBar project={p} />
                {p.targetDate && pct < 100 && (
                  <div style={{ marginTop: 6, fontSize: 11, fontWeight: 600, color: st.late ? C.red : st.risk ? C.orangeText : C.gray }}>
                    {st.late ? `En retard de ${st.days} j (cible ${fmtDateFR(p.targetDate)})` : st.risk ? `À risque : cible dans ${-st.days} j (${fmtDateFR(p.targetDate)})` : `Cible : ${fmtDateFR(p.targetDate)}`}
                  </div>
                )}
              </summary>
              <div style={{ marginTop: 12, display: "flex", flexDirection: "column", gap: 6 }}>
                <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap", fontSize: 12, color: C.gray }}>
                  Date cible
                  <DateChips value={p.targetDate} onChange={(v) => patchProject(p.id, (q) => ({ ...q, targetDate: v }))} />
                </div>
                {p.steps.map((x) => (
                  <div key={x.id} style={{ display: "flex", gap: 8, alignItems: "center", background: C.card, borderRadius: 8, padding: "6px 10px" }}>
                    <input type="checkbox" checked={!!x.done} onChange={() => toggle(p, x.id)} aria-label="Étape terminée" />
                    <input style={{ ...inputStyle, flex: 1, fontSize: 12, padding: "4px 8px", border: "none", background: "transparent", textDecoration: x.done ? "line-through" : "none", color: x.done ? C.gray : C.ink }}
                      value={x.label} onChange={(e) => patchProject(p.id, (q) => ({ ...q, steps: q.steps.map((s) => (s.id === x.id ? { ...s, label: e.target.value } : s)) }))} />
                    {x.done && x.doneDate && <span style={{ fontSize: 11, color: C.faint }}>{fmtDateFR(x.doneDate)}</span>}
                    {!x.done && ((data.tasks || []).some((t) => t.id === x.taskId && !t.done)
                      ? <span style={{ fontSize: 11, color: C.blue }} title="Cette étape est dans la matrice des tâches">tâche liée</span>
                      : <button onClick={() => save(ensureStepTask(data, p.id, x.id))} style={{ border: `1px solid ${C.line}`, background: C.card, borderRadius: 8, fontSize: 11, color: C.gray, padding: "2px 8px", cursor: "pointer", fontFamily: FONT }}>+ Tâche</button>)}
                    <input type="number" min={1} style={{ ...inputStyle, width: 58, fontSize: 12, padding: "4px 6px" }} value={x.weight}
                      onChange={(e) => patchProject(p.id, (q) => ({ ...q, steps: q.steps.map((s) => (s.id === x.id ? { ...s, weight: parseFloat(e.target.value) || 0 } : s)) }))} aria-label="Poids de l'étape (%)" title="Poids de l'étape" />
                    <button aria-label="Supprimer l'étape" onClick={() => patchProject(p.id, (q) => ({ ...q, steps: q.steps.filter((s) => s.id !== x.id) }))} style={{ border: "none", background: "transparent", cursor: "pointer" }}><X size={13} color={C.gray} /></button>
                  </div>
                ))}
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <input style={{ ...inputStyle, flex: "1 1 180px", fontSize: 12 }} placeholder="Ajouter une étape" value={newStep[p.id] || ""} onChange={(e) => setNewStep({ ...newStep, [p.id]: e.target.value })} onKeyDown={(e) => e.key === "Enter" && addStep(p)} />
                  <Btn small variant="ghost" onClick={() => addStep(p)}><Plus size={12} />Étape</Btn>
                  <Btn small variant="danger" onClick={() => save({ ...data, projects: projects.filter((x) => x.id !== p.id), tasks: (data.tasks || []).filter((t) => !(t.projectId === p.id && !t.done)) })}><Trash2 size={12} />Supprimer le chantier</Btn>
                </div>
                <div style={{ fontSize: 11, color: C.faint }}>Le poids de chaque étape sert au calcul : la barre vaut la somme des poids des étapes cochées, rapportée au total.</div>
              </div>
            </details>
          );
        })}
      </div>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", fontSize: 11, color: C.gray, marginTop: 12 }}>
        {[["Rouge", C.zRed, "moins de 34 %"], ["Orange", C.zOrange, "34 à 66 %"], ["Jaune", "#F2C230", "67 à 99 %"], ["Vert", C.zGreen, "terminé"]].map(([n, col, t]) => (
          <span key={n} style={{ display: "inline-flex", alignItems: "center", gap: 6 }}><span style={{ width: 10, height: 10, borderRadius: 3, background: col }} />{n} : {t}</span>
        ))}
      </div>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 14 }}>
        <select style={{ ...inputStyle, fontSize: 13 }} value={clientId} onChange={(e) => setClientId(e.target.value)} aria-label="Client du chantier">
          <option value="">Sans client</option>
          {clients.map((c) => <option key={c.id} value={c.id}>{shortName(c)}</option>)}
        </select>
        <select style={{ ...inputStyle, fontSize: 13 }} value={tpl} onChange={(e) => setTpl(e.target.value)} aria-label="Modèle de chantier">
          {PROJECT_TEMPLATES.map((t) => <option key={t.key} value={t.key}>{t.label}</option>)}
        </select>
        <input style={{ ...inputStyle, flex: "1 1 160px", fontSize: 13 }} placeholder="Titre (facultatif)" value={title} onChange={(e) => setTitle(e.target.value)} onKeyDown={(e) => e.key === "Enter" && create()} />
        <Btn small onClick={create}><Plus size={12} />Créer le chantier</Btn>
      </div>
    </Card>
  );
}

/* ============================== BANDE D'AVANCEMENT (TOUJOURS VISIBLE) ============================== */
function ProgressStrip({ data, onNavigate }) {
  const tasks = data.tasks || [];
  const weekStart = addDaysISO(localISO(), -6);
  const open = tasks.filter((t) => !t.done);
  const doneWeek = tasks.filter((t) => t.done && t.doneDate && t.doneDate >= weekStart).length;
  const total = open.length + doneWeek;
  const pct = total ? Math.round((doneWeek / total) * 100) : 0;
  const urgent = open.filter((t) => isUrgent(t) && t.important).length;
  const late = open.filter((t) => t.due && t.due < localISO()).length;
  const chantiers = (data.projects || []).filter((p) => nextStep(p)).sort((a, b) => projectPct(a) - projectPct(b));
  if (total === 0 && chantiers.length === 0) return null;
  const chip = { border: "none", cursor: "pointer", fontFamily: FONT, background: "transparent", padding: 0, textAlign: "left" };
  return (
    <div style={{ position: "sticky", top: 0, zIndex: 30, background: "rgba(241,242,244,0.94)", backdropFilter: "blur(10px)", WebkitBackdropFilter: "blur(10px)", margin: "0 -20px 16px", padding: "8px 20px", borderBottom: `1px solid ${C.line}` }}>
      <div style={{ display: "flex", gap: 18, alignItems: "center", overflowX: "auto", whiteSpace: "nowrap" }}>
        <button onClick={() => onNavigate("taches")} style={{ ...chip, display: "flex", alignItems: "center", gap: 8, flex: "none" }} title="Ouvrir les tâches">
          <span style={{ fontSize: 12, color: C.gray }}>Tâches de la semaine</span>
          <span style={{ width: 70, height: 8, background: C.line, borderRadius: 4, overflow: "hidden", display: "inline-block" }}>
            <span style={{ display: "block", width: `${pct}%`, height: 8, background: total ? pctColor(pct === 0 ? 1 : pct) : C.line, borderRadius: 4, transition: "width .3s" }} />
          </span>
          <b style={{ fontSize: 12, color: C.ink }}>{doneWeek}/{total}</b>
          {urgent > 0 && <span style={{ fontSize: 11, fontWeight: 600, color: C.red, background: C.redBg, borderRadius: 999, padding: "1px 7px" }}>{urgent} urgente{urgent > 1 ? "s" : ""}</span>}
          {late > 0 && <span style={{ fontSize: 11, fontWeight: 600, color: C.orangeText, background: C.orangeBg, borderRadius: 999, padding: "1px 7px" }}>{late} en retard</span>}
        </button>
        {chantiers.length > 0 && <span style={{ width: 1, height: 16, background: C.line, flex: "none" }} />}
        {chantiers.map((p) => {
          const v = projectPct(p);
          const cl = data.clients.find((c) => c.id === p.clientId);
          return (
            <button key={p.id} onClick={() => onNavigate("clients", p.id)} style={{ ...chip, display: "flex", alignItems: "center", gap: 7, flex: "none" }} title={`${p.title} · prochaine étape : ${nextStep(p).label}`}>
              <span style={{ fontSize: 12, color: C.ink2 }}>{projectState(p).late && <span title="En retard sur la date cible" style={{ color: C.red }}>⚠ </span>}{cl ? shortName(cl) : p.title}</span>
              <span style={{ width: 44, height: 8, background: C.line, borderRadius: 4, overflow: "hidden", display: "inline-block" }}>
                <span style={{ display: "block", width: `${v}%`, height: 8, background: pctColor(v === 0 ? 1 : v), borderRadius: 4, transition: "width .3s" }} />
              </span>
              <b style={{ fontSize: 12, color: v === 0 ? C.gray : pctText(v) }}>{v} %</b>
            </button>
          );
        })}
      </div>
    </div>
  );
}

function useSync() {
  const [st, setSt] = useState(getSyncState());
  useEffect(() => subscribeSync(setSt), []);
  return st;
}

function SyncDot({ sync }) {
  const map = {
    off: { c: C.faint, t: "Synchro désactivée", I: CloudOff },
    idle: { c: C.green, t: "Synchronisé", I: Cloud },
    syncing: { c: C.orange, t: "Synchronisation…", I: RefreshCw },
    error: { c: C.red, t: "Erreur de synchro", I: CloudOff },
    conflict: { c: C.red, t: "Choix requis", I: CloudOff },
  };
  const m = map[sync.status] || map.off;
  const I = m.I;
  return <span title={m.t} aria-label={m.t} style={{ display: "inline-flex", alignItems: "center", padding: 6 }}><I size={16} color={m.c} /></span>;
}

function ConflictModal({ sync }) {
  const c = sync.conflict;
  if (!c) return null;
  const line = (s) => s ? `${s.clients} clients · ${s.tasks} tâches en cours · ${s.projects} chantiers` : "—";
  const big = { width: "100%", minHeight: 48, borderRadius: 12, border: `1px solid ${C.line}`, background: C.card, fontFamily: FONT, fontSize: 14, fontWeight: 600, cursor: "pointer", padding: "10px 14px", textAlign: "left" };
  return (
    <div role="dialog" aria-modal="true" style={{ position: "fixed", inset: 0, background: "rgba(10,12,30,.5)", zIndex: 80, display: "flex", alignItems: "flex-end", justifyContent: "center" }}>
      <div style={{ background: C.card, width: "100%", maxWidth: 480, borderRadius: "18px 18px 0 0", padding: "20px 18px calc(20px + env(safe-area-inset-bottom))", display: "flex", flexDirection: "column", gap: 10 }}>
        <div style={{ fontSize: 17, fontWeight: 700 }}>Deux versions différentes</div>
        <div style={{ fontSize: 13, color: C.gray, lineHeight: 1.5 }}>Cet appareil et le cloud n'ont pas les mêmes données. Choisis celle à garder : l'autre sera remplacée (une copie de sécurité reste dans ce navigateur).</div>
        <button style={big} onClick={() => resolveConflict("remote")}>Garder le cloud<div style={{ fontWeight: 400, fontSize: 12, color: C.gray }}>{line(c.remoteSummary)}</div></button>
        <button style={big} onClick={() => resolveConflict("local")}>Garder cet appareil<div style={{ fontWeight: 400, fontSize: 12, color: C.gray }}>{line(c.localSummary)}</div></button>
      </div>
    </div>
  );
}

function SyncCard({ sync }) {
  const [email, setEmail] = useState("");
  const [pw, setPw] = useState("");
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);
  const run = async (fn, okMsg) => {
    setBusy(true); setMsg("");
    try { const r = await fn(); setMsg(typeof okMsg === "function" ? okMsg(r) : okMsg || ""); } catch (e) { setMsg(e.message || "Erreur"); }
    setBusy(false);
  };
  const fld = { ...inputStyle, minHeight: 46, fontSize: 16 };
  return (
    <Card>
      <SectionTitle>Synchronisation (PC + téléphone)</SectionTitle>
      {sync.email ? (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <div style={{ fontSize: 13, color: C.gray, lineHeight: 1.55 }}>
            Connecté : <b style={{ color: C.ink }}>{sync.email}</b>. {sync.status === "error" ? `Erreur : ${sync.error}` : sync.lastSync ? `Dernière synchro à ${sync.lastSync.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}.` : ""}
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <Btn small onClick={() => syncNow()}><RefreshCw size={13} />Synchroniser maintenant</Btn>
            <Btn small variant="ghost" onClick={() => signOut()}>Se déconnecter</Btn>
          </div>
        </div>
      ) : (
        <form onSubmit={(e) => { e.preventDefault(); run(() => signIn(email, pw)); }} style={{ display: "flex", flexDirection: "column", gap: 10, maxWidth: 420 }}>
          <div style={{ fontSize: 13, color: C.gray, lineHeight: 1.55 }}>Connecte-toi avec le même compte sur chaque appareil : tes données sont partagées et privées. Première fois : « Créer le compte », puis valide l'e-mail reçu.</div>
          <input style={fld} type="email" autoComplete="email" placeholder="E-mail" value={email} onChange={(e) => setEmail(e.target.value)} />
          <input style={fld} type="password" autoComplete="current-password" placeholder="Mot de passe (8 caractères min.)" value={pw} onChange={(e) => setPw(e.target.value)} />
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <Btn type="submit" onClick={() => {}} style={{ minHeight: 46 }}>{busy ? "…" : "Se connecter"}</Btn>
            <Btn variant="ghost" style={{ minHeight: 46 }} onClick={() => run(() => signUp(email, pw), (hasSession) => hasSession ? "Compte créé et connecté." : "Compte créé : clique sur le lien reçu par e-mail, puis reviens ici et connecte-toi.")}>Créer le compte</Btn>
          </div>
          {msg && <div role="status" style={{ fontSize: 13, color: C.orangeText }}>{msg}</div>}
        </form>
      )}
    </Card>
  );
}

function ReglagesTab({ data, save, lastExport, onBackup, sync }) {
  const [s, setS] = useState(data.settings);
  const [newMonth, setNewMonth] = useState(monthKey(new Date()));
  const [newMrr, setNewMrr] = useState(data.mrrHistory[data.mrrHistory.length - 1]?.mrr || 0);
  const [reminderText, setReminderText] = useState("");
  const [reminderDate, setReminderDate] = useState("");
  const [reminderClient, setReminderClient] = useState("");
  const [mrrConfirm, setMrrConfirm] = useState("");
  const [caMonth, setCaMonth] = useState(monthKey(new Date()));
  const [caAmount, setCaAmount] = useState(0);
  const [caConfirm, setCaConfirm] = useState("");

  const commit = (patch) => {
    const next = { ...s, ...patch };
    setS(next);
    save({ ...data, settings: next });
  };

  const addMrrPoint = () => {
    if (!newMonth || !newMrr) {
      setMrrConfirm("Renseigne un mois et un montant valides.");
      return;
    }
    const exists = data.mrrHistory.find((h) => h.month === newMonth);
    const history = exists
      ? data.mrrHistory.map((h) => (h.month === newMonth ? { ...h, mrr: newMrr } : h))
      : [...data.mrrHistory, { month: newMonth, mrr: newMrr }];
    save({ ...data, mrrHistory: history });
    setMrrConfirm(`✅ ${monthLabel(newMonth)} enregistré à ${euro(newMrr)}`);
    setTimeout(() => setMrrConfirm(""), 3000);
  };

  const addCaPoint = () => {
    if (!caMonth) {
      setCaConfirm("Renseigne un mois valide.");
      return;
    }
    const hist = data.caHistory || [];
    const exists = hist.find((h) => h.month === caMonth);
    const next = exists
      ? hist.map((h) => (h.month === caMonth ? { ...h, ca: caAmount } : h))
      : [...hist, { month: caMonth, ca: caAmount }];
    save({ ...data, caHistory: next });
    setCaConfirm(`✅ ${monthLabel(caMonth)} enregistré à ${euro(caAmount)}`);
    setTimeout(() => setCaConfirm(""), 3000);
  };
  const removeCaPoint = (month) => save({ ...data, caHistory: (data.caHistory || []).filter((h) => h.month !== month) });

  const addReminder = () => {
    if (!reminderText.trim()) return;
    save({ ...data, reminders: [...data.reminders, { id: uid(), text: reminderText, date: reminderDate, clientId: reminderClient || null, done: false }] });
    setReminderText(""); setReminderDate(""); setReminderClient("");
  };
  const removeReminder = (id) => save({ ...data, reminders: data.reminders.filter((r) => r.id !== id) });

  const [snapshots] = useState(() => listSnapshots());
  const restoreSnapshot = (day) => {
    const snap = readSnapshot(day);
    if (!snap) return;
    const ok = window.confirm(`Revenir à l'état du ${new Date(day).toLocaleDateString("fr-FR")} ? Les modifications faites depuis seront perdues.`);
    if (ok) save(snap);
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <SyncCard sync={sync} />
      <Card>
        <SectionTitle right={<Btn small onClick={onBackup}><Download size={13} />Sauvegarder maintenant</Btn>}>Sauvegardes</SectionTitle>
        <p style={{ margin: "0 0 14px", fontSize: 13, color: C.gray, lineHeight: 1.55, maxWidth: 620 }}>
          {lastExport
            ? `Dernière sauvegarde téléchargée le ${lastExport.toLocaleDateString("fr-FR")}. `
            : "Aucune sauvegarde téléchargée pour l'instant. "}
          Seul un fichier téléchargé te protège d'un vidage du navigateur ou d'un changement d'appareil.
        </p>
        <div style={{ fontSize: 13, fontWeight: 500, color: C.ink, marginBottom: 8 }}>Instantanés automatiques (7 derniers jours)</div>
        {snapshots.length === 0 ? (
          <div style={{ fontSize: 13, color: C.faint }}>Le premier instantané sera créé à ta prochaine modification.</div>
        ) : (
          <div style={{ display: "flex", flexDirection: "column" }}>
            {snapshots.map((sn, k) => (
              <div key={sn.day} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10,
                padding: "9px 0", borderTop: k > 0 ? `1px solid ${C.line}` : "none", fontSize: 13 }}>
                <span>
                  {new Date(sn.day).toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long" })}
                  <span style={{ color: C.faint }}>{`, ${sn.clients} fiches, ${sn.sessions} sessions`}</span>
                </span>
                <Btn small variant="ghost" onClick={() => restoreSnapshot(sn.day)}>Restaurer</Btn>
              </div>
            ))}
          </div>
        )}
      </Card>

      <Card>
        <SectionTitle>Seuils du taux horaire (€/h brut)</SectionTitle>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <Field label="Rouge → orange"><input type="number" style={{ ...inputStyle, width: 90 }} value={s.tjmSeuils[0]} onChange={(e) => commit({ tjmSeuils: [parseFloat(e.target.value) || 0, s.tjmSeuils[1], s.tjmSeuils[2]] })} /></Field>
          <Field label="Orange → vert"><input type="number" style={{ ...inputStyle, width: 90 }} value={s.tjmSeuils[1]} onChange={(e) => commit({ tjmSeuils: [s.tjmSeuils[0], parseFloat(e.target.value) || 0, s.tjmSeuils[2]] })} /></Field>
          <Field label="Vert → bleu"><input type="number" style={{ ...inputStyle, width: 90 }} value={s.tjmSeuils[2]} onChange={(e) => commit({ tjmSeuils: [s.tjmSeuils[0], s.tjmSeuils[1], parseFloat(e.target.value) || 0] })} /></Field>
        </div>
      </Card>

      <Card>
        <SectionTitle>Objectifs MRR</SectionTitle>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <Field label="Seuil Phase 1 (€)"><input type="number" style={{ ...inputStyle, width: 110 }} value={s.mrrObjectifPhase1} onChange={(e) => commit({ mrrObjectifPhase1: parseFloat(e.target.value) || 0 })} /></Field>
          <Field label="Cible stabilisation (€)"><input type="number" style={{ ...inputStyle, width: 110 }} value={s.mrrObjectifPrincipal} onChange={(e) => commit({ mrrObjectifPrincipal: parseFloat(e.target.value) || 0 })} /></Field>
        </div>
      </Card>

      <Card>
        <SectionTitle>Finances</SectionTitle>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "flex-end" }}>
          <Field label="Taux URSSAF (%)"><input type="number" step="0.1" style={{ ...inputStyle, width: 100 }} value={s.urssafRate} onChange={(e) => commit({ urssafRate: parseFloat(e.target.value) || 0 })} /></Field>
          <Field label="Coûts outils (€/mois)"><input type="number" style={{ ...inputStyle, width: 100 }} value={s.coutsOutils} onChange={(e) => commit({ coutsOutils: parseFloat(e.target.value) || 0 })} /></Field>
          <Field label="Frais Stripe (%)"><input type="number" step="0.1" style={{ ...inputStyle, width: 90 }} value={s.stripeFeeRate} onChange={(e) => commit({ stripeFeeRate: parseFloat(e.target.value) || 0 })} /></Field>
          <Field label="Tarif réf. livrables (€/h)"><input type="number" style={{ ...inputStyle, width: 100 }} value={s.tarifReferenceLivrable} onChange={(e) => commit({ tarifReferenceLivrable: parseFloat(e.target.value) || 0 })} /></Field>
          <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, fontWeight: 500, color: C.ink, paddingBottom: 9 }}>
            <input type="checkbox" checked={s.rcProSouscrite} onChange={(e) => commit({ rcProSouscrite: e.target.checked })} />
            RC Pro souscrite
          </label>
        </div>
      </Card>

      <Card>
        <SectionTitle>Seuils fiscaux et CA encaissé</SectionTitle>
        <p style={{ margin: "-6px 0 12px", fontSize: 13, color: C.gray, lineHeight: 1.55, maxWidth: 640 }}>
          Les seuils sont des estimations à valider avec un expert-comptable. Saisis ici le CA réellement encaissé chaque mois : sans saisie, le tableau de bord projette le MRR actuel.
        </p>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "flex-end" }}>
          <Field label="Repère prudent (€ de CA/an)"><input type="number" style={{ ...inputStyle, width: 120, background: "#FFF9C4" }} value={s.caRepereLiberatoire ?? 29000} onChange={(e) => commit({ caRepereLiberatoire: parseFloat(e.target.value) || 0 })} /></Field>
          <Field label="Plafond haut estimé (€)"><input type="number" style={{ ...inputStyle, width: 120, background: "#FFF9C4" }} value={s.caPlafondMax ?? 33000} onChange={(e) => commit({ caPlafondMax: parseFloat(e.target.value) || 0 })} /></Field>
          <Field label="Franchise de TVA (€)"><input type="number" style={{ ...inputStyle, width: 120, background: "#FFF9C4" }} value={s.seuilTva ?? 37500} onChange={(e) => commit({ seuilTva: parseFloat(e.target.value) || 0 })} /></Field>
        </div>
        <div style={{ display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap", marginTop: 16 }}>
          <Field label="Mois"><input type="month" style={inputStyle} value={caMonth} onChange={(e) => setCaMonth(e.target.value)} /></Field>
          <Field label="CA encaissé (€)"><input type="number" style={{ ...inputStyle, width: 120 }} value={caAmount} onChange={(e) => setCaAmount(parseFloat(e.target.value) || 0)} /></Field>
          <Btn onClick={addCaPoint}><Plus size={13} />Enregistrer</Btn>
          {caConfirm && <span style={{ fontSize: 12, color: C.green, fontWeight: 600 }}>{caConfirm}</span>}
        </div>
        {(data.caHistory || []).length > 0 && (
          <div style={{ marginTop: 14, display: "flex", flexDirection: "column", gap: 4 }}>
            {[...(data.caHistory || [])].sort((a, b) => (a.month < b.month ? 1 : -1)).map((h) => (
              <div key={h.month} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 12, padding: "6px 10px", background: C.bg, borderRadius: 8 }}>
                <span style={{ color: C.gray }}>{monthLabel(h.month)}</span>
                <span style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <b style={{ color: C.ink }}>{euro(h.ca)}</b>
                  <button onClick={() => removeCaPoint(h.month)} aria-label={`Supprimer ${monthLabel(h.month)}`} style={{ border: "none", background: "transparent", cursor: "pointer", padding: 2 }}><Trash2 size={13} color={C.gray} /></button>
                </span>
              </div>
            ))}
          </div>
        )}
      </Card>

      <Card>
        <SectionTitle>Pondération du temps par catégorie (% du MRR client)</SectionTitle>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          {Object.entries(s.poidsCategories).map(([k, v]) => (
            <Field key={k} label={k}>
              <input type="number" style={{ ...inputStyle, width: 80 }} value={v}
                onChange={(e) => commit({ poidsCategories: { ...s.poidsCategories, [k]: parseFloat(e.target.value) || 0 } })} />
            </Field>
          ))}
        </div>
        <div style={{ fontSize: 11, color: C.gray, marginTop: 8 }}>Total actuel : {Object.values(s.poidsCategories).reduce((a, b) => a + b, 0)}%</div>
      </Card>

      <Card>
        <SectionTitle>Historique MRR</SectionTitle>
        <p style={{ margin: "-6px 0 12px", fontSize: 13, color: C.gray }}>Le MRR du mois en cours est enregistré automatiquement. Utilise ce formulaire seulement pour corriger ou compléter un mois passé.</p>
        <div style={{ display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap" }}>
          <Field label="Mois"><input type="month" style={inputStyle} value={newMonth} onChange={(e) => setNewMonth(e.target.value)} /></Field>
          <Field label="MRR (€)"><input type="number" style={{ ...inputStyle, width: 110 }} value={newMrr} onChange={(e) => setNewMrr(parseFloat(e.target.value) || 0)} /></Field>
          <Btn onClick={addMrrPoint}><Plus size={13} />Ajouter</Btn>
          {mrrConfirm && <span style={{ fontSize: 12, color: C.green, fontWeight: 600 }}>{mrrConfirm}</span>}
        </div>
        {data.mrrHistory.length > 0 && (
          <div style={{ marginTop: 14, display: "flex", flexDirection: "column", gap: 4 }}>
            {[...data.mrrHistory].sort((a, b) => (a.month < b.month ? 1 : -1)).map((h) => (
              <div key={h.month} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, padding: "6px 10px", background: C.bg, borderRadius: 8 }}>
                <span style={{ color: C.gray }}>{monthLabel(h.month)}</span>
                <span style={{ fontWeight: 600, color: C.ink }}>{euro(h.mrr)}</span>
              </div>
            ))}
          </div>
        )}
      </Card>

      <Card>
        <SectionTitle>Rappels manuels</SectionTitle>
        <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
          <input style={{ ...inputStyle, flex: 1, minWidth: 200 }} placeholder="ex : penser à relancer Nexus" value={reminderText} onChange={(e) => setReminderText(e.target.value)} />
          <select style={inputStyle} value={reminderClient} onChange={(e) => setReminderClient(e.target.value)}>
            <option value="">Aucun client lié</option>
            {data.clients.map((c) => <option key={c.id} value={c.id}>{c.name.split(" / ")[0]}</option>)}
          </select>
          <input type="date" style={inputStyle} value={reminderDate} onChange={(e) => setReminderDate(e.target.value)} />
          <Btn onClick={addReminder}><Plus size={13} />Ajouter</Btn>
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
          {data.reminders.map((r) => {
            const cl = r.clientId && data.clients.find((c) => c.id === r.clientId);
            return (
              <div key={r.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: C.bg, borderRadius: 8, padding: "8px 10px" }}>
                <span style={{ fontSize: 12, textDecoration: r.done ? "line-through" : "none", color: r.done ? C.gray : C.ink }}>
                  {cl && <strong>{cl.name.split(" / ")[0]} — </strong>}
                  {r.text} {r.date && <span style={{ color: C.gray }}> · {new Date(r.date).toLocaleDateString("fr-FR")}</span>}
                </span>
                <button onClick={() => removeReminder(r.id)} style={{ border: "none", background: "transparent", cursor: "pointer" }}>
                  <Trash2 size={13} color={C.gray} />
                </button>
              </div>
            );
          })}
        </div>
      </Card>

      <div style={{ fontSize: 12, color: C.faint, textAlign: "center", padding: "4px 0 8px" }}>
        Version du 10/10/2026, mise à jour automatique via GitHub
      </div>
    </div>
  );
}

/* ============================== APP ============================== */
export default function VulpixPilotage() {
  const { data, loading, save, lastSaved, error, saving, refetch } = useVulpixData();
  const sync = useSync();
  useEffect(() => { initSync(() => refetch(true)); }, [refetch]);
  const [tab, setTab] = useState("dashboard");
  const [lastExport, setLastExport] = useState(() => getLastExport());
  const computed = useComputed(data);

  // Message d'annulation (« Tâche terminée · Annuler ») et ouverture directe d'un chantier
  const dataRef = useRef(null);
  dataRef.current = data;
  const [toast, setToast] = useState(null);
  const toastTimer = useRef(null);
  const notify = useCallback((msg, undoFn) => {
    clearTimeout(toastTimer.current);
    setToast({ msg, undoFn });
    toastTimer.current = setTimeout(() => setToast(null), 6500);
  }, []);
  const undoToast = () => {
    if (toast && toast.undoFn && dataRef.current) save(toast.undoFn(dataRef.current));
    clearTimeout(toastTimer.current);
    setToast(null);
  };
  const [focusProject, setFocusProject] = useState(null);
  const goTo = (t, projectId) => {
    setTab(t);
    if (projectId) setFocusProject({ id: projectId, n: Date.now() });
  };

  // Fige automatiquement le MRR du mois en cours dans l'historique.
  // Au changement de mois, la dernière valeur du mois précédent reste figée.
  useEffect(() => {
    if (!data || !computed) return;
    const cur = computed.curMonth;
    const entry = (data.mrrHistory || []).find((h) => h.month === cur);
    if (entry && Number(entry.mrr) === computed.mrrActif) return;
    const mrrHistory = entry
      ? data.mrrHistory.map((h) => (h.month === cur ? { ...h, mrr: computed.mrrActif } : h))
      : [...(data.mrrHistory || []), { month: cur, mrr: computed.mrrActif }];
    save({ ...data, mrrHistory });
  }, [data, computed, save]);

  const toggleReminder = (id) => {
    save({ ...data, reminders: data.reminders.map((r) => (r.id === id ? { ...r, done: true } : r)) });
  };

  if (loading || !data || !computed) {
    return (
      <div style={{ fontFamily: FONT, minHeight: "100vh", background: C.bg, display: "flex", alignItems: "center", justifyContent: "center" }}>
        <div style={{ color: C.gray, fontSize: 13 }}>Chargement…</div>
      </div>
    );
  }

  const recos = computeRecommendations(data, computed);

  const tabs = [
    { key: "dashboard", label: "Pilotage", icon: GaugeIcon },
    { key: "clients", label: "Clients", icon: Users },
    { key: "temps", label: "Temps", icon: Clock },
    { key: "taches", label: "Tâches", icon: Check },
    { key: "finances", label: "Finances", icon: Wallet },
    { key: "reglages", label: "Réglages", icon: SettingsIcon },
  ];

  const daysSinceExport = lastExport ? Math.floor((Date.now() - lastExport.getTime()) / 86400000) : null;
  const backupDue = !sync.email && (daysSinceExport === null || daysSinceExport >= 7);
  const backupNow = () => { downloadBackup(data); setLastExport(getLastExport()); };

  return (
    <div className="vx-app" style={{ fontFamily: FONT, minHeight: "100vh", background: C.bg, color: C.ink }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Geist:wght@400;500;600;700&display=swap');
        .vx-app { font-variant-numeric: tabular-nums; -webkit-font-smoothing: antialiased; }
        .vx-app input, .vx-app select, .vx-app textarea { outline: none; transition: border-color .15s, box-shadow .15s; }
        .vx-app input:focus, .vx-app select:focus, .vx-app textarea:focus { border-color: ${C.ink2} !important; box-shadow: 0 0 0 3px rgba(22,24,43,.08); }
        .vx-app button:focus-visible { outline: 2px solid ${C.orange}; outline-offset: 2px; }
        .vx-btn { transition: filter .15s, background .15s; }
        .vx-btn:hover { filter: brightness(0.94); }
        .vx-bottomnav { display: none; }
        .vx-fab { position: fixed; right: 20px; bottom: 24px; z-index: 35; }
        .vx-toast { position: fixed; left: 50%; transform: translateX(-50%); bottom: 24px; z-index: 60; }
        @media (max-width: 640px) {
          .vx-topnav { display: none !important; }
          .vx-bottomnav { display: flex; }
          .vx-fab { right: 16px; bottom: calc(80px + env(safe-area-inset-bottom)); }
          .vx-toast { bottom: calc(144px + env(safe-area-inset-bottom)); }
          .vx-main { padding-bottom: 96px !important; padding-left: 14px !important; padding-right: 14px !important; }
          .vx-app button.vx-btn { min-height: 44px; padding-left: 16px; padding-right: 16px; font-size: 14px; }
          .vx-app input:not([type=checkbox]):not([type=radio]), .vx-app select { min-height: 44px; font-size: 16px !important; }
          .vx-app input[type=checkbox] { width: 22px; height: 22px; }
          .vx-bottomnav button { min-height: 56px; }
          .vx-stats { grid-template-columns: repeat(2, 1fr) !important; }
          .vx-stat:nth-child(3) { border-left: none !important; }
          .vx-gauges { flex-wrap: nowrap !important; gap: 14px !important; }
          .vx-gauges > div { flex: 1 1 0 !important; }
          .vx-g-sub { display: none; }
          .vx-g-label { font-size: 12px !important; }
          .vx-g-value { font-size: 21px !important; }
        }
        @media (prefers-reduced-motion: reduce) { .vx-app * { transition: none !important; } }
      `}</style>

      <div className="vx-main" style={{ maxWidth: 1000, margin: "0 auto", padding: "20px 20px 60px" }}>
        <header style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 16, marginBottom: 20 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 11 }}>
            <img src="/favicon.png" alt="" width={34} height={34} style={{ borderRadius: 9, display: "block" }} />
            <div>
              <div style={{ fontSize: 16, fontWeight: 600, letterSpacing: "-0.01em", lineHeight: 1.2, display: "flex", alignItems: "center", gap: 4 }}>Vulpix<SyncDot sync={sync} /></div>
              <div style={{ fontSize: 12, color: C.faint }}>
                {saving ? "Enregistrement…" : lastSaved ? `Enregistré à ${lastSaved.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}` : "Pilotage"}
              </div>
            </div>
          </div>
          <nav className="vx-topnav" style={{ display: "flex", gap: 2, background: C.card, border: `1px solid ${C.line}`, borderRadius: 12, padding: 3 }}>
            {tabs.map((t) => {
              const Icon = t.icon;
              const active = tab === t.key;
              return (
                <button key={t.key} onClick={() => setTab(t.key)} aria-current={active ? "page" : undefined} style={{
                  border: "none", cursor: "pointer", fontFamily: FONT, fontSize: 13, fontWeight: 500,
                  padding: "7px 13px", borderRadius: 9, display: "flex", alignItems: "center", gap: 7,
                  background: active ? C.sunken : "transparent", color: active ? C.ink : C.gray,
                }}>
                  <Icon size={15} color={active ? C.orange : C.faint} />{t.label}
                </button>
              );
            })}
          </nav>
        </header>
        <ProgressStrip data={data} onNavigate={goTo} />

        {error && (
          <div role="alert" style={{ background: C.redBg, borderRadius: 12, padding: "11px 14px", marginBottom: 16, fontSize: 13, color: C.red }}>
            {error}. Tes modifications restent affichées mais ne sont peut-être pas enregistrées.
          </div>
        )}

        {backupDue && (
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, flexWrap: "wrap",
            background: C.orangeBg, borderRadius: 12, padding: "10px 12px 10px 14px", marginBottom: 16 }}>
            <div style={{ fontSize: 13, color: C.orangeText }}>
              {daysSinceExport === null
                ? "Tes données n'existent que dans ce navigateur. Fais une première sauvegarde."
                : `Dernière sauvegarde il y a ${daysSinceExport} jours.`}
            </div>
            <Btn small onClick={backupNow}><Download size={13} />Sauvegarder maintenant</Btn>
          </div>
        )}

        {tab === "dashboard" && <DashboardTab data={data} computed={computed} recos={recos} onToggleReminder={toggleReminder} onNavigate={goTo} save={save} notify={notify} />}
        {tab === "clients" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
            <ProjetsCard data={data} save={save} notify={notify} focus={focusProject} />
            <PipelineCard data={data} save={save} computed={computed} />
            <ClientsTab data={data} save={save} notify={notify} />
          </div>
        )}
        {tab === "temps" && <TempsTab data={data} save={save} computed={computed} />}
        {tab === "taches" && <TachesTab data={data} save={save} notify={notify} />}
        {tab === "finances" && <FinancesTab data={data} save={save} computed={computed} />}
        {tab === "reglages" && <ReglagesTab data={data} save={save} lastExport={lastExport} onBackup={backupNow} sync={sync} />}
      </div>

      <nav className="vx-bottomnav" style={{
        position: "fixed", left: 0, right: 0, bottom: 0, zIndex: 40, background: "rgba(255,255,255,0.94)",
        backdropFilter: "blur(12px)", WebkitBackdropFilter: "blur(12px)", borderTop: `1px solid ${C.line}`,
        padding: "6px 8px calc(6px + env(safe-area-inset-bottom))", justifyContent: "space-around",
      }}>
        {tabs.map((t) => {
          const Icon = t.icon;
          const active = tab === t.key;
          return (
            <button key={t.key} onClick={() => setTab(t.key)} aria-current={active ? "page" : undefined} style={{
              border: "none", background: "transparent", cursor: "pointer", fontFamily: FONT,
              display: "flex", flexDirection: "column", alignItems: "center", gap: 3, padding: "6px 6px",
              fontSize: 11, fontWeight: 500, color: active ? C.ink : C.faint, minWidth: 52,
            }}>
              <Icon size={20} color={active ? C.orange : C.faint} />
              {t.label}
            </button>
          );
        })}
      </nav>

      <QuickAddFab data={data} save={save} notify={notify} />
      <Toast toast={toast} onUndo={undoToast} onClose={() => setToast(null)} />
      <ConflictModal sync={sync} />
    </div>
  );
}
