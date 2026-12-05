// Synchronisation multi-appareils via Supabase (une ligne JSON par utilisateur, protégée par RLS).
// Le navigateur reste la source de travail : tout fonctionne hors ligne, la synchro se fait en arrière-plan.
// Sécurité anti-perte : verrou optimiste (on n'écrase jamais une version serveur qu'on n'a pas vue),
// et en cas de divergence on demande quelle version garder (une copie locale est gardée avant tout remplacement).
import { createClient } from "@supabase/supabase-js";

const URL = "https://wmqogvjpfxyqemxvxqwr.supabase.co";
const KEY = "sb_publishable_Cyec-ER1vC2LwHUH_vtLaA_o_uUVbww"; // clé publique, protégée par les règles RLS
const STORAGE_KEY = "vulpix-pilotage-data-v1";
const META_KEY = "vulpix-sync-meta-v1";
const BACKUP_KEY = "vulpix-pilotage-pre-sync-backup";

export const sb = createClient(URL, KEY, { auth: { persistSession: true, autoRefreshToken: true } });

let state = { status: "off", email: null, error: null, conflict: null, lastSync: null };
const listeners = new Set();
let onApplied = () => {};
let timer = null;
let version = 0;
let busy = false;

const emit = (patch) => { state = { ...state, ...patch }; listeners.forEach((l) => l(state)); };
export const getSyncState = () => state;
export const subscribeSync = (fn) => { listeners.add(fn); return () => listeners.delete(fn); };

const readMeta = () => { try { return JSON.parse(localStorage.getItem(META_KEY) || "{}"); } catch (e) { return {}; } };
const writeMeta = (m) => { try { localStorage.setItem(META_KEY, JSON.stringify({ ...readMeta(), ...m })); } catch (e) { /* quota */ } };
const localRaw = () => localStorage.getItem(STORAGE_KEY);
const parse = (raw) => { try { return raw ? JSON.parse(raw) : null; } catch (e) { return null; } };
// « Contenu réel » = au-delà des clients d'exemple créés automatiquement sur un appareil neuf
const hasContent = (d) => !!d && ["sessions", "tasks", "projects", "encaissements", "caHistory", "reminders"].some((k) => (d[k] || []).length > 0);

export function summarize(d) {
  if (!d) return null;
  return { clients: (d.clients || []).length, tasks: (d.tasks || []).filter((t) => !t.done).length, projects: (d.projects || []).length, sessions: (d.sessions || []).length };
}

async function uid() {
  const { data } = await sb.auth.getSession();
  return data.session ? data.session.user.id : null;
}

async function fetchRemote() {
  const { data, error } = await sb.from("crm_data").select("data, updated_at").maybeSingle();
  if (error) throw error;
  return data; // null si aucune ligne
}

function applyRemote(row) {
  const cur = localRaw();
  if (cur) { try { localStorage.setItem(BACKUP_KEY, cur); } catch (e) { /* quota */ } }
  localStorage.setItem(STORAGE_KEY, JSON.stringify(row.data));
  writeMeta({ serverAt: row.updated_at, dirty: false });
  emit({ status: "idle", conflict: null, error: null, lastSync: new Date() });
  onApplied();
}

async function writeLocal(userId, expectedAt) {
  const raw = localRaw();
  const payload = parse(raw);
  const v = version;
  const now = new Date().toISOString();
  let q;
  if (expectedAt === undefined) q = sb.from("crm_data").insert({ user_id: userId, data: payload, updated_at: now }).select("updated_at");
  else if (expectedAt === null) q = sb.from("crm_data").update({ data: payload, updated_at: now }).eq("user_id", userId).select("updated_at");
  else q = sb.from("crm_data").update({ data: payload, updated_at: now }).eq("user_id", userId).eq("updated_at", expectedAt).select("updated_at");
  const { data, error } = await q;
  if (error) throw error;
  if (!data || data.length === 0) return false; // quelqu'un d'autre a écrit entre-temps
  writeMeta({ serverAt: data[0].updated_at, dirty: version !== v });
  emit({ status: "idle", error: null, lastSync: new Date() });
  return true;
}

async function conflictWith(remote) {
  emit({ status: "conflict", conflict: { remote: remote, remoteSummary: summarize(remote.data), localSummary: summarize(parse(localRaw())) } });
}

export async function syncNow() {
  if (busy) return;
  busy = true;
  try {
    const id = await uid();
    if (!id) { emit({ status: "off" }); return; }
    if (state.conflict) return;
    emit({ status: "syncing" });
    const meta = readMeta();
    const remote = await fetchRemote();
    const local = parse(localRaw());
    if (!remote) {
      if (hasContent(local)) await writeLocal(id, undefined);
      else emit({ status: "idle", lastSync: new Date() });
      return;
    }
    if (!meta.serverAt) {
      // Premier rapprochement sur cet appareil
      if (!hasContent(local)) return applyRemote(remote);
      return conflictWith(remote);
    }
    if (meta.serverAt === remote.updated_at) {
      if (meta.dirty) { const ok = await writeLocal(id, remote.updated_at); if (!ok) { const r2 = await fetchRemote(); if (r2) await conflictWith(r2); } }
      else emit({ status: "idle", lastSync: new Date() });
      return;
    }
    // Le serveur a une version plus récente
    if (!meta.dirty) return applyRemote(remote);
    return conflictWith(remote);
  } catch (e) {
    emit({ status: "error", error: e.message || "Erreur de synchronisation" });
  } finally { busy = false; }
}

export function markDirty() {
  version++;
  writeMeta({ dirty: true });
  if (state.status === "off" || state.conflict) return;
  clearTimeout(timer);
  timer = setTimeout(syncNow, 1500);
}

export async function resolveConflict(choice) {
  const c = state.conflict;
  if (!c) return;
  try {
    if (choice === "remote") return applyRemote(c.remote);
    const id = await uid();
    emit({ status: "syncing", conflict: null });
    // On garde l'appareil : on écrase explicitement le serveur
    await writeLocal(id, c.remote.updated_at) || await writeLocal(id, null);
  } catch (e) { emit({ status: "error", error: e.message }); }
}

export async function signIn(email, password) {
  const { error } = await sb.auth.signInWithPassword({ email, password });
  if (error) throw error;
}
export async function signUp(email, password) {
  const { data, error } = await sb.auth.signUp({ email, password });
  if (error) throw error;
  return !!data.session; // false : confirmation par e-mail requise
}
export async function signOut() {
  await sb.auth.signOut();
  writeMeta({ serverAt: null, dirty: true });
  emit({ status: "off", email: null, conflict: null, lastSync: null });
}

export async function initSync(applied) {
  onApplied = applied;
  sb.auth.onAuthStateChange((_evt, session) => {
    if (session) { emit({ email: session.user.email, status: state.status === "off" ? "idle" : state.status }); setTimeout(syncNow, 0); }
  });
  const { data } = await sb.auth.getSession();
  if (data.session) { emit({ email: data.session.user.email, status: "idle" }); syncNow(); }
  const onVis = () => { if (document.visibilityState === "visible") syncNow(); };
  document.addEventListener("visibilitychange", onVis);
  window.addEventListener("online", syncNow);
  setInterval(() => { if (document.visibilityState === "visible") syncNow(); }, 60000);
}
