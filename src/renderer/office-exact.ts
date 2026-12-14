/**
 * Virtual Office — EXACT-image static version.
 * Ari's reference image (embedded in office-backdrop.ts) is the scene
 * 100% as-is; the six baked-in voxel characters each represent one
 * logged-in account in stable order. Characters do not move — only a
 * live marker pill above each head (status + name + quota), animated
 * by status. Click a character to switch account (data-select-account,
 * handled in main.ts). Pure presentation over ManagerSnapshot.
 */
import { evaluateAccountQuota } from "../shared/quota";
import type { GroupChatRecord, ManagerSnapshot, MemberKey, MuseAccountRecord } from "../shared/types";
import { createNativeMuseApi } from "./bridge";
import { backdropUrl } from "./office-backdrop";

function esc(s: unknown): string {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

type OfficeStatus = "working" | "syncing" | "needs_auth" | "error" | "quota_low" | "logged_out" | "idle";
type PanelId = "misi" | "karakter" | "konek";
interface DeskState { status: OfficeStatus; bubble: string; remainingPct: number | null; needsAttention: boolean; }

/** Mission Dashboard model. Upstream has no mission/task feed yet, so
 *  missions are derived honestly from real snapshot state (bot state,
 *  syncing, errors, downloads) and labelled "status akun". A real task
 *  feed can plug in by producing OfficeMission[] from another source. */
export type MissionStatus = "berjalan" | "menunggu" | "selesai" | "gagal" | "butuh_persetujuan";
export interface OfficeMission {
  id: string; title: string; accountId: string | null; owner: string;
  status: MissionStatus; detail: string; progressPct: number | null; sinceMs: number | null;
}
const MISSION_LABEL: Record<MissionStatus, string> = {
  berjalan: "Berjalan", menunggu: "Menunggu", selesai: "Selesai",
  gagal: "Gagal", butuh_persetujuan: "Butuh persetujuan",
};
const runningSince = new Map<string, number>();
function trackSince(id: string, running: boolean): number | null {
  if (!running) { runningSince.delete(id); return null; }
  if (!runningSince.has(id)) runningSince.set(id, Date.now());
  return runningSince.get(id)!;
}
function deriveMissions(snapshot: ManagerSnapshot, states: DeskState[]): OfficeMission[] {
  const missions: OfficeMission[] = snapshot.accounts.map((acc, i) => {
    const st = states[i];
    const owner = acc.alias || acc.displayName || acc.email || `Akun ${i + 1}`;
    const map: Record<OfficeStatus, [MissionStatus, string]> = {
      working: ["berjalan", "Agent sedang bekerja"],
      syncing: ["berjalan", "Menyinkronkan data akun"],
      needs_auth: ["butuh_persetujuan", "Menunggu persetujuan / login ulang"],
      error: ["gagal", snapshot.accountErrors.find((e) => e.accountId === acc.id)?.message || "Ada kendala di halaman akun"],
      quota_low: ["menunggu", st.bubble],
      logged_out: ["menunggu", "Belum login"],
      idle: ["menunggu", "Siap menerima tugas"],
    };
    const [status, title] = map[st.status];
    return { id: `acc-${acc.id}`, title, accountId: acc.id, owner, status,
      detail: `${st.bubble}${st.remainingPct !== null ? ` · sisa kuota ${st.remainingPct}%` : ""}`,
      progressPct: st.remainingPct, sinceMs: trackSince(`acc-${acc.id}`, status === "berjalan") };
  });
  for (const d of snapshot.downloads || []) {
    if (d.status === "downloading") missions.unshift({
      id: `dl-${d.id}`, title: `Mengunduh ${d.filename}`, accountId: null, owner: "Unduhan",
      status: "berjalan", detail: d.totalBytes > 0 ? `${Math.round((d.receivedBytes / d.totalBytes) * 100)}%` : "Berjalan",
      progressPct: d.totalBytes > 0 ? Math.round((d.receivedBytes / d.totalBytes) * 100) : null,
      sinceMs: trackSince(`dl-${d.id}`, true) });
  }
  return missions;
}
function elapsedLabel(sinceMs: number | null): string {
  if (!sinceMs) return "";
  const sec = Math.max(0, Math.floor((Date.now() - sinceMs) / 1000));
  if (sec < 60) return `${sec} dtk`;
  const min = Math.floor(sec / 60);
  return min < 60 ? `${min} mnt` : `${Math.floor(min / 60)} jam ${min % 60} mnt`;
}

/** Group Chat — upstream already has real multi-account group chat:
 *  snapshot.groupChats (members, messages, workflow mode) and the
 *  selectGroupChat action, which opens the thread in the "groups"
 *  section. This panel is a window onto that data: list groups,
 *  participants as character chips, click a participant to highlight
 *  their character, click a group to open the real thread. No new
 *  network calls and no relay involvement (mobile relay stays off
 *  unless Ari enables it himself). Upstream has no unread counter,
 *  so the badge counts messages needing attention instead. */
const WORKFLOW_LABEL: Record<GroupChatRecord["workflowMode"], string> = {
  parallel: "Paralel", review: "Review", a2a_relay: "Relay antar-agent",
};
function memberName(member: MemberKey): string {
  if (member.kind === "muse") {
    const acc = latest.accounts.find((a) => a.id === member.id);
    return acc ? (acc.alias || acc.displayName || acc.email || acc.id) : "Akun terhapus";
  }
  return latest.agentNames.get(member.id) || (member.kind === "api" ? "Agent API" : "Agent CLI");
}
function groupAttention(g: GroupChatRecord): number {
  return g.messages.filter((m) => m.status === "needs_auth" || m.status === "error").length;
}
function groupBusy(g: GroupChatRecord): boolean {
  return g.messages.some((m) => m.status === "streaming" || m.status === "sending" || m.status === "queued");
}
function timeLabel(ms: number): string {
  const d = new Date(ms);
  const today = new Date();
  const hh = String(d.getHours()).padStart(2, "0"), mm = String(d.getMinutes()).padStart(2, "0");
  return d.toDateString() === today.toDateString() ? `${hh}:${mm}`
    : `${d.getDate()}/${d.getMonth() + 1} ${hh}:${mm}`;
}
let officeApi: ReturnType<typeof createNativeMuseApi> | null = null;
function openGroupThread(groupId: string): void {
  try {
    officeApi = officeApi || createNativeMuseApi();
    void officeApi.selectGroupChat(groupId).catch(() => { /* snapshot push re-renders */ });
  } catch { /* preview / no native bridge */ }
}
/** Right-column group chat state (outside the office image). */
let groupColOpen = true;
let selectedGroupId: string | null = null;
let groupDraft = "";
function sendGroupDraft(groupId: string): void {
  const content = groupDraft.trim();
  if (!content) return;
  groupDraft = "";
  try {
    officeApi = officeApi || createNativeMuseApi();
    void officeApi.sendGroupMessage({ groupId, content }).catch(() => { /* snapshot push re-renders */ });
  } catch { /* preview / no native bridge */ }
}

function deskState(snapshot: ManagerSnapshot, acc: MuseAccountRecord): DeskState {
  const bot = (snapshot.accountBotStates || []).find((b) => b.accountId === acc.id)?.status || "idle";
  const pageErr = snapshot.accountErrors.find((e) => e.accountId === acc.id);
  const syncing = (snapshot.syncingAccountIds || []).includes(acc.id);
  const quota = evaluateAccountQuota(acc);
  const quotaKnown = typeof acc.quotaDetail?.planUsedPercent === "number" || typeof acc.quotaPercent === "number";
  const usedPct = quotaKnown ? Math.max(0, Math.min(100, Math.round(quota.effectiveUsedPercent))) : null;
  const remainingPct = usedPct === null ? null : 100 - usedPct;
  if (acc.authState === "logged_out") return { status: "logged_out", bubble: "Belum login", remainingPct, needsAttention: true };
  if (bot === "needs_auth") return { status: "needs_auth", bubble: "Butuh persetujuan", remainingPct, needsAttention: true };
  if (pageErr) return { status: "error", bubble: "Ada kendala", remainingPct, needsAttention: true };
  if (bot === "working") return { status: "working", bubble: "Sedang bekerja", remainingPct, needsAttention: false };
  if (syncing) return { status: "syncing", bubble: "Menyinkronkan", remainingPct, needsAttention: false };
  if (quota.depleted || (usedPct !== null && usedPct >= 85))
    return { status: "quota_low", bubble: quota.depleted ? "Kuota habis" : "Kuota menipis", remainingPct, needsAttention: true };
  return { status: "idle", bubble: acc.authState === "authenticated" ? "Siap" : "Menunggu", remainingPct, needsAttention: false };
}

function proxyLabel(acc: MuseAccountRecord): string {
  if (!acc.proxyUrl) return "Tanpa proxy (langsung)";
  try { const u = new URL(acc.proxyUrl); return `${u.protocol}//${u.hostname}${u.port ? `:${u.port}` : ""}`; }
  catch { return "Proxy terpasang"; }
}

/** Baked characters in Ari's image (1672x941 fractions, grid-verified).
 *  head = top-centre of head (marker anchor); body = click-zone centre. */
const SEATS = [
  { role: "Resepsionis", head: { u: 0.285, v: 0.272 }, body: { u: 0.29, v: 0.345 }, w: 0.075, h: 0.16 },
  { role: "Meja tengah · kacamata", head: { u: 0.472, v: 0.332 }, body: { u: 0.475, v: 0.415 }, w: 0.075, h: 0.17 },
  { role: "Meja tengah-kanan", head: { u: 0.612, v: 0.402 }, body: { u: 0.615, v: 0.485 }, w: 0.075, h: 0.17 },
  { role: "Meja depan-kiri", head: { u: 0.382, v: 0.492 }, body: { u: 0.39, v: 0.575 }, w: 0.08, h: 0.18 },
  { role: "Meja depan · headphone", head: { u: 0.535, v: 0.572 }, body: { u: 0.54, v: 0.665 }, w: 0.08, h: 0.19 },
  { role: "Berdiri · tablet", head: { u: 0.782, v: 0.292 }, body: { u: 0.785, v: 0.405 }, w: 0.07, h: 0.24 },
];

const STATUS_ICON: Record<OfficeStatus, string> = {
  working: "●", syncing: "◌", needs_auth: "✋", error: "⚠", quota_low: "⚠", logged_out: "○", idle: "●",
};

let latest: { accounts: MuseAccountRecord[]; states: DeskState[]; activeId: string | null; missions: OfficeMission[];
  groups: GroupChatRecord[]; activeGroupId: string | null; agentNames: Map<string, string> } =
  { accounts: [], states: [], activeId: null, missions: [], groups: [], activeGroupId: null, agentNames: new Map() };

function markerHtml(acc: MuseAccountRecord, st: DeskState, i: number, active: boolean): string {
  const seat = SEATS[i];
  const name = acc.alias || acc.displayName || acc.email || `Akun ${i + 1}`;
  const quota = st.remainingPct === null ? "" :
    `<span class="ex-qbar"><i style="width:${st.remainingPct}%"></i></span><span class="ex-qpct">${st.remainingPct}%</span>`;
  const typing = st.status === "working" ? `<span class="ex-dots"><i></i><i></i><i></i></span>` : "";
  return `
  <div class="ex-dim ${st.status === "logged_out" ? "on" : ""}" style="left:${seat.body.u * 100}%;top:${seat.body.v * 100}%"></div>
  <button type="button" class="ex-zone ${active ? "active" : ""}" data-select-account="${esc(acc.id)}"
    title="${esc(name)} — ${esc(st.bubble)} · klik untuk pindah akun"
    style="left:${seat.body.u * 100}%;top:${seat.body.v * 100}%;width:${seat.w * 100}%;height:${seat.h * 100}%"></button>
  <div class="ex-marker st-${st.status} ${active ? "active" : ""}" style="left:${seat.head.u * 100}%;top:${seat.head.v * 100}%">
    <span class="ex-ico">${STATUS_ICON[st.status]}</span>
    <span class="ex-name">${active ? "● AKTIF · " : ""}${esc(name)}</span>${typing}${quota}
    <span class="ex-tip">${esc(st.bubble)}${acc.email ? ` · ${esc(acc.email)}` : ""} · ${esc(seat.role)}</span>
  </div>`;
}

function emptySeatHtml(i: number): string {
  const seat = SEATS[i];
  return `
  <div class="ex-dim on" style="left:${seat.body.u * 100}%;top:${seat.body.v * 100}%"></div>
  <div class="ex-marker st-empty" style="left:${seat.head.u * 100}%;top:${seat.head.v * 100}%">
    <span class="ex-ico">○</span><span class="ex-name">Kursi kosong</span>
  </div>`;
}

function panelHtml(panel: PanelId): string {
  const { accounts, states, activeId } = latest;
  if (panel === "misi") {
    const missions = latest.missions;
    const running = missions.filter((m) => m.status === "berjalan");
    const counts = (st: MissionStatus) => missions.filter((m) => m.status === st).length;
    const item = (m: OfficeMission) => `
      <button type="button" class="ex-mission ms-${m.status}" ${m.accountId ? `data-mission-account="${esc(m.accountId)}"` : ""}>
        <span class="ex-mdot ${m.status === "berjalan" ? "pulse" : ""}"></span>
        <span class="ex-mmain"><b>${esc(m.title)}</b>
        <small>${esc(m.owner)} · ${MISSION_LABEL[m.status]}${m.sinceMs ? ` · ${elapsedLabel(m.sinceMs)}` : ""} · ${esc(m.detail)}</small>
        ${m.progressPct !== null ? `<span class="ex-mbar"><i style="width:${m.progressPct}%"></i></span>` : ""}</span>
      </button>`;
    return `<h3>🎯 Mission Dashboard</h3>
      <div class="ex-msum">
        <span class="ms-berjalan">● ${counts("berjalan")} berjalan</span>
        <span class="ms-butuh_persetujuan">✋ ${counts("butuh_persetujuan")} persetujuan</span>
        <span class="ms-menunggu">○ ${counts("menunggu")} menunggu</span>
        <span class="ms-gagal">⚠ ${counts("gagal")} gagal</span>
      </div>
      <h4 class="ex-mhead">▶ Task Berjalan (${running.length})</h4>
      ${running.length ? running.map(item).join("") : `<p class="ex-note">Tidak ada task yang sedang berjalan.</p>`}
      <h4 class="ex-mhead">📋 Semua Misi / Status Akun</h4>
      ${missions.map(item).join("")}
      <p class="ex-note">Misi diturunkan dari status akun nyata (bot, sinkronisasi, error, unduhan). Klik task untuk menyorot karakternya.</p>`;
  }
  if (panel === "karakter") {
    return `<h3>🧑 Karakter / Akun</h3>` + accounts.map((acc, i) => `
      <button type="button" class="ex-acc ${acc.id === activeId ? "active" : ""}" data-select-account="${esc(acc.id)}">
        <span class="ex-dot st-${states[i].status}"></span>
        <span class="ex-acc-main"><b>${esc(acc.alias || acc.displayName || acc.email || `Akun ${i + 1}`)}</b>
        <small>${i < SEATS.length ? esc(SEATS[i].role) : "Di panel saja (kursi penuh)"} · ${esc(states[i].bubble)}${states[i].remainingPct !== null ? ` · sisa ${states[i].remainingPct}%` : ""}</small></span>
      </button>`).join("") +
      (accounts.length > SEATS.length ? `<p class="ex-note">Kantor punya ${SEATS.length} kursi; akun selebihnya tampil di panel ini saja.</p>` : "");
  }
  return `<h3>🔌 Koneksi / Proxy</h3>` + accounts.map((acc) => `
    <div class="ex-row"><span>${esc(acc.alias || acc.email || acc.id)}</span><b>${esc(proxyLabel(acc))}</b></div>`).join("") +
    `<p class="ex-note">Hanya host proxy yang ditampilkan; kredensial tidak pernah ditampilkan.</p>`;
}

/** Group Chat right column — always visible beside (outside) the
 *  office image, per Ari's request. Group list on top, selected
 *  conversation below with real messages and a real send box
 *  (upstream sendGroupMessage). Collapsible to a slim rail. */
function groupColumnHtml(): string {
  const { accounts, states } = latest;
  const groups = [...latest.groups].sort((a, b) =>
    (b.messages[b.messages.length - 1]?.createdAtMs || b.createdAtMs) -
    (a.messages[a.messages.length - 1]?.createdAtMs || a.createdAtMs));
  const attnTotal = groups.reduce((n, g) => n + groupAttention(g), 0);
  if (!groupColOpen) {
    return `<aside class="ex-groupcol collapsed">
      <button type="button" class="ex-gtoggle" data-office-group-toggle title="Buka Grup Chat">💬${attnTotal ? `<i class="ex-sidebadge">${attnTotal}</i>` : ""}<span>Grup</span></button>
    </aside>`;
  }
  const selected = groups.find((g) => g.id === selectedGroupId)
    || groups.find((g) => g.id === latest.activeGroupId) || groups[0] || null;
  const chip = (m: MemberKey) => {
    const idx = m.kind === "muse" ? accounts.findIndex((a) => a.id === m.id) : -1;
    const dot = idx >= 0 ? `<span class="ex-dot st-${states[idx].status}"></span>` : `<span class="ex-dot st-agent"></span>`;
    const label = `${dot}${esc(memberName(m))}`;
    return idx >= 0 && idx < SEATS.length
      ? `<button type="button" class="ex-chipbtn" data-highlight-account="${esc(m.id)}" title="Sorot karakternya di kantor">${label}</button>`
      : `<span class="ex-chipbtn static">${label}</span>`;
  };
  const listItem = (g: GroupChatRecord) => {
    const last = g.messages[g.messages.length - 1];
    const attn = groupAttention(g);
    return `<button type="button" class="ex-glist ${selected && g.id === selected.id ? "active" : ""}" data-office-select-group="${esc(g.id)}">
      <span class="ex-gmain"><b>💬 ${esc(g.name)}</b>
      ${attn ? `<span class="ex-gbadge">⚠ ${attn}</span>` : ""}
      ${groupBusy(g) ? `<span class="ex-gtyping">mengetik<span class="ex-dots"><i></i><i></i><i></i></span></span>` : ""}
      <small>${g.members.length} peserta · ${WORKFLOW_LABEL[g.workflowMode]}${last ? ` · ${timeLabel(last.createdAtMs)}` : ""}</small>
      <small class="ex-gprev">${last ? `${esc(last.senderName || "Kamu")}: ${esc(last.content.slice(0, 70))}${last.content.length > 70 ? "…" : ""}` : "Belum ada pesan"}</small></span>
    </button>`;
  };
  const msgHtml = (g: GroupChatRecord) => g.messages.slice(-40).map((m) => {
    const mine = m.role === "user";
    const statusNote = m.status === "needs_auth" ? " · ✋ butuh persetujuan"
      : m.status === "error" ? ` · ⚠ ${esc(m.error || "gagal")}`
      : (m.status === "streaming" || m.status === "sending" || m.status === "queued") ? " · mengetik…" : "";
    return `<div class="ex-msg ${mine ? "mine" : ""}">
      <small>${esc(m.senderName || (mine ? "Kamu" : "Agent"))} · ${timeLabel(m.createdAtMs)}${statusNote}</small>
      <p>${esc(m.content)}</p>
    </div>`;
  }).join("");
  return `<aside class="ex-groupcol">
    <div class="ex-ghead"><h3>💬 Grup Chat Antar-Akun</h3>
      <button type="button" class="ex-gtoggle" data-office-group-toggle title="Sembunyikan kolom grup">›</button></div>
    ${groups.length ? `<div class="ex-glistbox">${groups.map(listItem).join("")}</div>` : ""}
    ${selected ? `
    <div class="ex-gconv">
      <div class="ex-chips">${selected.members.map(chip).join("")}</div>
      <div class="ex-gmsgs-wrap">
        <div class="ex-gmsgs" data-office-group-msgs>${selected.messages.length ? msgHtml(selected) : `<p class="ex-note">Belum ada pesan di grup ini. Sapa duluan di bawah.</p>`}</div>
        <button type="button" class="ex-scrollbtn up" data-office-scroll-msgs="up" aria-label="Gulir pesan ke atas" title="Gulir pesan ke atas"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 15l7-7 7 7"/></svg></button>
        <button type="button" class="ex-scrollbtn down" data-office-scroll-msgs="down" aria-label="Gulir pesan ke bawah" title="Gulir pesan ke bawah"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 9l7 7 7-7"/></svg></button>
      </div>
      <div class="ex-gcomposer">
        <textarea data-office-group-input rows="2" placeholder="Tulis pesan ke grup… (Enter kirim)">${esc(groupDraft)}</textarea>
        <button type="button" class="ex-gsend" data-office-group-send="${esc(selected.id)}">Kirim</button>
      </div>
      <button type="button" class="ex-goto ghost" data-office-open-group="${esc(selected.id)}">Buka di bagian Grup →</button>
    </div>` : `<p class="ex-note">Belum ada grup. Buat grup pertama di bagian Grup — pilih akun-akun yang mau disatukan, lalu mereka bisa saling terhubung di satu percakapan.</p>`}
    <button type="button" class="ex-goto" data-office-goto-groups>${groups.length ? "Kelola / buat grup baru" : "Buat grup"} →</button>
    <p class="ex-note">Grup chat bawaan aplikasi. Klik nama peserta untuk menyorot karakternya. Badge ⚠ = pesan butuh persetujuan/gagal.</p>
  </aside>`;
}

function bindUi(): void {
  // Mission column (permanent, left) + Karakter/Konek row (below image):
  // bind account/mission click handlers in both.
  document.querySelectorAll<HTMLElement>("[data-office-bind]").forEach((box) => bindPanelAccounts(box));
  bindGroupColumn();
  const board = document.querySelector<HTMLElement>("[data-office-board]");
  if (board) board.onclick = () => {
    const col = document.querySelector<HTMLElement>(".ex-missioncol");
    if (col) { col.scrollIntoView({ behavior: "smooth", block: "nearest" });
      col.classList.add("ex-flash"); setTimeout(() => col.classList.remove("ex-flash"), 1600); }
  };
}
function bindGroupColumn(): void {
  document.querySelectorAll<HTMLElement>("[data-office-group-toggle]").forEach((el) => {
    el.addEventListener("click", () => {
      groupColOpen = !groupColOpen;
      const col = document.querySelector<HTMLElement>(".ex-groupcol");
      if (col) { col.outerHTML = groupColumnHtml(); bindGroupColumn(); }
    });
  });
  document.querySelectorAll<HTMLElement>("[data-office-select-group]").forEach((el) => {
    el.addEventListener("click", () => {
      selectedGroupId = el.dataset.officeSelectGroup || null;
      const col = document.querySelector<HTMLElement>(".ex-groupcol");
      if (col) { col.outerHTML = groupColumnHtml(); bindGroupColumn(); }
    });
  });
  const input = document.querySelector<HTMLTextAreaElement>("[data-office-group-input]");
  if (input) {
    // Auto-grow instead of native textarea scrollbar (white up/down
    // arrows beside Kirim in Ari's screenshot): grow to 96px, then
    // scroll internally with the scrollbar hidden by global rules.
    const grow = () => {
      input.style.height = "auto";
      const h = Math.min(input.scrollHeight, 96);
      input.style.height = `${Math.max(h, 36)}px`;
      input.style.overflowY = input.scrollHeight > 96 ? "auto" : "hidden";
    };
    grow();
    input.addEventListener("input", () => { groupDraft = input.value; grow(); });
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        const btn = document.querySelector<HTMLElement>("[data-office-group-send]");
        if (btn) btn.click();
      }
    });
  }
  document.querySelectorAll<HTMLElement>("[data-office-group-send]").forEach((el) => {
    el.addEventListener("click", () => {
      sendGroupDraft(el.dataset.officeGroupSend || "");
      if (input) { input.value = ""; input.style.height = "36px"; input.style.overflowY = "hidden"; }
    });
  });
  const msgs = document.querySelector<HTMLElement>("[data-office-group-msgs]");
  if (msgs) {
    msgs.scrollTop = msgs.scrollHeight;
    // Custom gold chevrons inside the chat column replace the native
    // scrollbar arrows (white background in Ari's screenshot).
    const wrap = msgs.closest<HTMLElement>(".ex-gmsgs-wrap");
    const up = document.querySelector<HTMLButtonElement>('[data-office-scroll-msgs="up"]');
    const down = document.querySelector<HTMLButtonElement>('[data-office-scroll-msgs="down"]');
    const updateArrows = () => {
      const max = msgs.scrollHeight - msgs.clientHeight;
      wrap?.classList.toggle("no-overflow", max <= 1);
      if (up) up.disabled = msgs.scrollTop <= 1;
      if (down) down.disabled = msgs.scrollTop >= max - 1;
    };
    const scrollMsgs = (dir: 1 | -1) => {
      const reduced = window.matchMedia("(prefers-reduced-motion: reduce)").matches;
      msgs.scrollBy({ top: dir * Math.max(120, msgs.clientHeight * 0.8),
        behavior: reduced ? "auto" : "smooth" });
    };
    up?.addEventListener("click", () => scrollMsgs(-1));
    down?.addEventListener("click", () => scrollMsgs(1));
    msgs.addEventListener("scroll", updateArrows, { passive: true });
    requestAnimationFrame(updateArrows);
    setTimeout(updateArrows, 60);
  }
  const col = document.querySelector<HTMLElement>(".ex-groupcol");
  if (col) bindPanelAccounts(col);
}

function bindPanelAccounts(box: HTMLElement): void {
  box.querySelectorAll<HTMLElement>("[data-office-open-group]").forEach((el) => {
    el.addEventListener("click", () => openGroupThread(el.dataset.officeOpenGroup || ""));
  });
  box.querySelectorAll<HTMLElement>("[data-office-goto-groups]").forEach((el) => {
    el.addEventListener("click", () =>
      document.querySelector<HTMLElement>('[data-nav="groups"]')?.click());
  });
  box.querySelectorAll<HTMLElement>("[data-mission-account],[data-highlight-account]").forEach((el) => {
    el.addEventListener("click", () => {
      const id = el.dataset.missionAccount || el.dataset.highlightAccount || "";
      document.querySelectorAll(".ex-marker.ex-hl").forEach((m) => m.classList.remove("ex-hl"));
      const zone = document.querySelector<HTMLElement>(`.ex-zone[data-select-account="${CSS.escape(id)}"]`);
      const marker = zone?.nextElementSibling;
      if (marker) { marker.classList.add("ex-hl"); setTimeout(() => marker.classList.remove("ex-hl"), 2600); }
    });
  });
  // Account buttons inside the panel reuse main.ts handler via a
  // synthetic click on the matching scene zone when present.
  box.querySelectorAll<HTMLElement>("[data-select-account]").forEach((el) => {
    el.addEventListener("click", () => {
      const zone = document.querySelector<HTMLElement>(`.ex-zone[data-select-account="${CSS.escape(el.dataset.selectAccount || "")}"]`);
      if (zone && zone !== el) zone.click();
    });
  });
}

const OFFICE_CSS = `
/* Viewport-fit (Ari: "1 halaman jangan sampai geser"): shell fills
   the app content area exactly, page never scrolls; the centre
   column is sized via container units to the aspect-fit image
   width so image + Karakter/Konek row always fit one page with
   flush edges; panels scroll internally only. */
.ex-shell,.ex-shell *{box-sizing:border-box}
.ex-shell{position:relative;height:100%;max-height:100%;min-height:0;overflow:hidden;display:flex;flex-direction:column;background:#14100c;font-family:inherit}
/* No native scrollbars anywhere in the office (white arrow buttons
   in Ari's screenshot); chat gets custom gold chevrons instead.
   Global within the office shell — the earlier container-scoped
   rules missed the composer textarea and the page itself, which
   still showed a white classic scrollbar on Windows Chrome.
   This <style> only exists while the office stage is mounted. */
html,body,.ex-shell,.ex-shell *{scrollbar-width:none!important;-ms-overflow-style:none!important}
html::-webkit-scrollbar,body::-webkit-scrollbar,.ex-shell::-webkit-scrollbar,.ex-shell *::-webkit-scrollbar{width:0!important;height:0!important;display:none!important;background:transparent!important}
/* Centre column sized to the rendered image (Ari: Karakter panel
   left edge flush with image left edge, Konek panel right edge
   flush with image right edge): the inner wrapper width is the
   aspect-fit image width, and the Karakter/Konek row below spans
   exactly that width. */
.ex-center{grid-area:tengah;min-width:0;min-height:0;container-type:size;display:flex;justify-content:center}
.ex-center-inner{--ex-bottom-h:clamp(158px,23.5dvh,224px);width:min(100cqw,calc((100cqh - var(--ex-bottom-h) - 8px)*1.7765));height:100%;display:flex;flex-direction:column;gap:8px}
.ex-wrap{position:relative;flex:1;min-width:0;min-height:0;display:flex;align-items:center;justify-content:center}
.ex-scene{position:relative;width:100%;aspect-ratio:1672/941;max-height:100%}
.ex-bg{position:absolute;inset:0;width:100%;height:100%;object-fit:cover;border-radius:14px;box-shadow:0 18px 50px rgba(0,0,0,.55)}
.ex-dim{position:absolute;width:9%;aspect-ratio:1;transform:translate(-50%,-50%);border-radius:50%;pointer-events:none;opacity:0;transition:opacity .4s;background:radial-gradient(circle,rgba(10,8,6,.62) 0%,rgba(10,8,6,.35) 55%,transparent 72%)}
.ex-dim.on{opacity:1}
.ex-zone{position:absolute;transform:translate(-50%,-50%);background:transparent;border:2px solid transparent;border-radius:50%;cursor:pointer;padding:0;z-index:3}
.ex-zone:hover{border-color:rgba(232,184,75,.9);box-shadow:0 0 0 4px rgba(232,184,75,.25),inset 0 0 24px rgba(232,184,75,.18)}
.ex-zone.active{border-color:rgba(232,184,75,.55)}
.ex-marker{position:absolute;transform:translate(-50%,calc(-100% - 6px));z-index:4;display:flex;align-items:center;gap:5px;max-width:190px;padding:3px 9px;border-radius:999px;background:rgba(18,14,10,.88);color:#f5ead2;border:1px solid rgba(232,184,75,.45);font-size:11px;line-height:1.25;white-space:nowrap;pointer-events:none;box-shadow:0 4px 14px rgba(0,0,0,.45)}
.ex-marker .ex-name{font-weight:700;overflow:hidden;text-overflow:ellipsis}
.ex-marker .ex-tip{display:none;position:absolute;left:50%;bottom:calc(100% + 5px);transform:translateX(-50%);background:rgba(18,14,10,.95);border:1px solid rgba(232,184,75,.5);border-radius:8px;padding:4px 8px;font-size:10px;color:#f5ead2}
.ex-zone:hover + .ex-marker .ex-tip{display:block}
.ex-qbar{width:34px;height:5px;border-radius:3px;background:rgba(255,255,255,.22);overflow:hidden;display:inline-block}
.ex-qbar i{display:block;height:100%;background:#7fc97f;border-radius:3px}
.ex-qpct{font-size:10px;opacity:.85}
.ex-marker.st-working{border-color:rgba(127,201,127,.8);animation:exPulse 1.6s ease-in-out infinite}
.ex-marker.st-working .ex-ico{color:#7fc97f}
.ex-marker.st-idle .ex-ico{color:#9fd08a}
.ex-marker.st-needs_auth{border-color:#e8b84b;box-shadow:0 0 16px rgba(232,184,75,.75);animation:exBounce .7s ease-in-out infinite}
.ex-marker.st-quota_low,.ex-marker.st-error{border-color:#e08a4b}
.ex-marker.st-quota_low .ex-qbar i{background:#e8a84b}
.ex-marker.st-quota_low .ex-ico,.ex-marker.st-error .ex-ico{color:#f0a35e}
.ex-marker.st-syncing .ex-ico{display:inline-block;animation:exSpin 1s linear infinite;color:#8fc7e8}
.ex-marker.st-logged_out,.ex-marker.st-empty{opacity:.55;border-color:rgba(255,255,255,.25);color:#cfc8ba}
.ex-marker.active{border-color:#e8b84b;box-shadow:0 0 0 2px rgba(232,184,75,.55),0 4px 14px rgba(0,0,0,.45)}
.ex-dots{display:inline-flex;gap:2px}.ex-dots i{width:4px;height:4px;border-radius:50%;background:#7fc97f;animation:exDot 1.2s infinite}
.ex-dots i:nth-child(2){animation-delay:.2s}.ex-dots i:nth-child(3){animation-delay:.4s}
@keyframes exPulse{0%,100%{box-shadow:0 0 0 0 rgba(127,201,127,.0)}50%{box-shadow:0 0 14px 2px rgba(127,201,127,.55)}}
@keyframes exBounce{0%,100%{transform:translate(-50%,calc(-100% - 6px))}50%{transform:translate(-50%,calc(-100% - 13px))}}
@keyframes exSpin{to{transform:rotate(360deg)}}
@keyframes exDot{0%,60%,100%{opacity:.25;transform:translateY(0)}30%{opacity:1;transform:translateY(-3px)}}
.ex-plaque{position:absolute;top:2.2%;left:1.6%;z-index:5;display:flex;gap:9px;align-items:center;max-width:46%;background:rgba(18,14,10,.9);backdrop-filter:blur(3px);color:#f5ead2;border:1px solid rgba(232,184,75,.55);border-radius:14px;padding:6px 11px 6px 6px;pointer-events:none;box-shadow:0 8px 24px rgba(0,0,0,.45)}
.ex-plaque strong{font-size:clamp(12px,1.5vw,15px);letter-spacing:.02em;white-space:nowrap}
.ex-plaque small{display:block;color:#d8b96a;font-size:10px;white-space:nowrap}
.ex-plaque .ex-pstatus{color:#f5ead2;font-size:11px;margin-top:1px}
.ex-plaque .ex-pattn{color:#f0a35e;font-weight:700}
.ex-avatar{width:26px;height:26px;flex:none;border-radius:50%;background:linear-gradient(135deg,#e8b84b,#b8862e);color:#1a1409;font-weight:800;display:flex;align-items:center;justify-content:center}
.ex-live{display:inline-block;width:8px;height:8px;border-radius:50%;background:#7fc97f;margin-right:7px;animation:exPulse 1.6s infinite}
/* Grid layout (Ari): Mission Dashboard permanent left column,
   Group Chat right column, centre column = office image on top +
   Karakter/Konek row below it at exactly the image width (panel
   outer edges flush with the image edges); centre column is full
   height so all bottom edges align with the side columns. */
.ex-body{flex:1;min-height:0;display:grid;gap:6px;padding:6px 8px 6px;grid-template-columns:320px minmax(0,1fr) 320px;grid-template-rows:minmax(0,1fr);grid-template-areas:"misi tengah grup"}
.ex-missioncol{grid-area:misi;overflow:auto;min-height:0;height:100%;scrollbar-width:none}
.ex-missioncol.ex-flash{border-color:#e8b84b;box-shadow:0 0 0 3px rgba(232,184,75,.7),0 18px 44px rgba(0,0,0,.55)}
.ex-bottom{flex:none;height:var(--ex-bottom-h);max-height:46cqh;display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:8px;min-width:0;min-height:0}
.ex-bottom .ex-panel{width:auto;height:100%;min-height:0;overflow:auto;scrollbar-width:none}
/* Left Mission Dashboard column and right Group Chat column share
   one panel style (Ari: "kolom chat samakan dengan kolom mission
   dashboard") — same 320px width (widened from 288px in v4, gaps tightened so less empty space beside the image), background, border, radius,
   padding, shadow and header, symmetric flanking the image. */
.ex-panel,.ex-groupcol{width:320px;flex:none;background:rgba(20,16,11,.96);color:#f5ead2;border:1px solid rgba(232,184,75,.55);border-radius:14px;padding:10px 12px;box-shadow:0 14px 36px rgba(0,0,0,.55);font-size:11.5px}
.ex-panel h3,.ex-ghead h3{margin:0 0 7px;font-size:13px}
.ex-row{display:flex;justify-content:space-between;gap:10px;padding:4px 0;border-bottom:1px solid rgba(232,184,75,.16);font-size:11.5px;line-height:1.3}
.ex-row span,.ex-row b{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.ex-attn{color:#f0a35e;font-size:12px}.ex-ok{color:#9fd08a;font-size:12px}.ex-note{color:#cbbd9d;font-size:10.5px;line-height:1.4;margin:5px 0 0}
.ex-acc{display:flex;gap:8px;align-items:center;width:100%;text-align:left;background:transparent;border:1px solid rgba(232,184,75,.22);border-radius:10px;color:#f5ead2;padding:4px 9px;margin-bottom:4px;cursor:pointer;line-height:1.3}
.ex-acc:hover,.ex-acc.active{background:rgba(232,184,75,.16)}
.ex-acc-main{min-width:0;display:flex;align-items:baseline;gap:7px}
.ex-acc-main b{font-size:12px;white-space:nowrap}
.ex-acc small{color:#cbbd9d;font-size:10.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.ex-dot{width:10px;height:10px;border-radius:50%;background:#9fd08a;flex:none}
.ex-dot.st-working{background:#7fc97f}.ex-dot.st-needs_auth{background:#e8b84b}.ex-dot.st-quota_low,.ex-dot.st-error{background:#f0a35e}
.ex-dot.st-syncing{background:#8fc7e8}.ex-dot.st-logged_out{background:#777}
.ex-board{position:absolute;right:1.6%;bottom:3%;z-index:6;background:linear-gradient(135deg,#e8b84b,#c99a35);color:#1a1409;font-weight:800;border:0;border-radius:999px;padding:8px 15px;font-size:12px;cursor:pointer;box-shadow:0 10px 26px rgba(0,0,0,.45)}
.ex-footer{flex:none;display:flex;justify-content:space-between;gap:12px;padding:3px 14px 7px;color:#cbbd9d;font-size:11px;line-height:1.3;white-space:nowrap;overflow:hidden}
.ex-marker.ex-hl{border-color:#e8b84b;box-shadow:0 0 0 3px rgba(232,184,75,.8),0 0 26px rgba(232,184,75,.9);transform:translate(-50%,calc(-100% - 10px)) scale(1.12)}
.ex-msum{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:6px;font-size:11px}
.ex-msum span{border:1px solid rgba(232,184,75,.35);border-radius:999px;padding:3px 9px}
.ex-msum .ms-berjalan{color:#9fd08a}.ex-msum .ms-butuh_persetujuan{color:#e8b84b}
.ex-msum .ms-gagal{color:#f0a35e}.ex-msum .ms-menunggu{color:#cbbd9d}
.ex-mhead{margin:9px 0 5px;font-size:11.5px;color:#e8b84b}
.ex-mission{display:flex;gap:8px;align-items:flex-start;width:100%;text-align:left;background:transparent;border:1px solid rgba(232,184,75,.22);border-radius:10px;color:#f5ead2;padding:6px 9px;margin-bottom:5px;cursor:pointer;line-height:1.3}
.ex-mission:hover{background:rgba(232,184,75,.14)}
.ex-mmain{min-width:0}.ex-mission small{display:block;color:#cbbd9d;font-size:10.5px;margin-top:1px}
.ex-mdot{width:10px;height:10px;border-radius:50%;background:#cbbd9d;flex:none;margin-top:4px}
.ex-mission.ms-berjalan .ex-mdot{background:#7fc97f}
.ex-mission.ms-butuh_persetujuan .ex-mdot{background:#e8b84b}
.ex-mission.ms-gagal .ex-mdot{background:#f0a35e}
.ex-mdot.pulse{animation:exPulse 1.4s ease-in-out infinite}
.ex-mbar{display:block;height:4px;border-radius:3px;background:rgba(255,255,255,.18);overflow:hidden;margin-top:4px}
.ex-mbar i{display:block;height:100%;background:linear-gradient(90deg,#b8862e,#e8b84b)}
.ex-group{border:1px solid rgba(232,184,75,.22);border-radius:12px;padding:8px 10px;margin-bottom:8px}
.ex-group.active{background:rgba(232,184,75,.14);border-color:rgba(232,184,75,.6)}
.ex-group-main{display:block;width:100%;text-align:left;background:transparent;border:0;color:#f5ead2;padding:0;cursor:pointer}
.ex-group-main small{display:block;color:#cbbd9d;font-size:11px;margin-top:1px}
.ex-gprev{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.ex-gbadge{background:#e8b84b;color:#1a1409;font-weight:800;font-size:10px;border-radius:999px;padding:1px 7px;margin-left:6px}
.ex-gtyping{color:#9fd08a;font-size:11px;margin-left:6px}
.ex-chips{flex:none;display:flex;flex-wrap:wrap;gap:5px;margin-top:0}
.ex-chipbtn{display:inline-flex;align-items:center;gap:6px;background:rgba(232,184,75,.1);border:1px solid rgba(232,184,75,.35);color:#f5ead2;border-radius:999px;padding:3px 10px 3px 7px;font-size:11px;cursor:pointer}
.ex-chipbtn:hover{background:rgba(232,184,75,.25)}
.ex-chipbtn.static{cursor:default;opacity:.85}
.ex-chipbtn .ex-dot{width:8px;height:8px}
.ex-dot.st-agent{background:#c9a86a}
.ex-goto{flex:none;width:100%;background:linear-gradient(135deg,#e8b84b,#c99a35);color:#1a1409;font-weight:800;border:0;border-radius:999px;padding:7px 12px;font-size:12px;cursor:pointer;margin:2px 0 4px}
.ex-sidebadge{position:absolute;top:2px;right:2px;background:#e8b84b;color:#1a1409;font-weight:800;font-size:9px;border-radius:999px;padding:0 5px;line-height:1.5}

.ex-groupcol{grid-area:grup;display:flex;flex-direction:column;gap:6px;overflow:hidden;min-height:0;height:100%}
.ex-groupcol.collapsed{width:auto;justify-self:end;padding:10px 8px;align-items:center;background:rgba(18,14,10,.92);border-color:rgba(232,184,75,.45);border-radius:18px;align-self:start}
.ex-ghead{display:flex;align-items:flex-start;justify-content:space-between;gap:8px}
.ex-gtoggle{position:relative;background:rgba(232,184,75,.12);border:1px solid rgba(232,184,75,.4);color:#f5ead2;border-radius:10px;min-width:30px;height:30px;cursor:pointer;font-size:15px}
.ex-groupcol.collapsed .ex-gtoggle{width:40px;height:auto;padding:10px 0;display:flex;flex-direction:column;align-items:center;gap:4px;font-size:16px}
.ex-groupcol.collapsed .ex-gtoggle span{font-size:10px}
.ex-glistbox{display:flex;flex-direction:column;gap:5px;flex:none;max-height:27%;overflow:auto;scrollbar-width:none}
.ex-glist{display:block;width:100%;text-align:left;background:transparent;border:1px solid rgba(232,184,75,.22);border-radius:10px;color:#f5ead2;padding:6px 9px;cursor:pointer;line-height:1.3}
.ex-glist:hover{background:rgba(232,184,75,.1)}
.ex-glist.active{background:rgba(232,184,75,.16);border-color:rgba(232,184,75,.65)}
.ex-glist small{display:block;color:#cbbd9d;font-size:11px;margin-top:1px}
.ex-gconv{display:flex;flex-direction:column;gap:8px;flex:1;min-height:0}
.ex-gmsgs-wrap{position:relative;flex:1;min-height:0;display:flex}
.ex-gmsgs{flex:1;min-height:0;overflow:auto;display:flex;flex-direction:column;gap:6px;padding:2px 18px 2px 2px;scrollbar-width:none}
/* Ari: arrows inside the chat column, no white background, arrow
   colour matching the Kirim (Send) button gold. */
.ex-scrollbtn{position:absolute;right:0;z-index:2;width:16px;height:22px;display:flex;align-items:center;justify-content:center;background:transparent;border:0;box-shadow:none;color:#e8b84b;cursor:pointer;padding:0;opacity:.95}
.ex-scrollbtn.up{top:0}.ex-scrollbtn.down{bottom:0}
.ex-scrollbtn svg{width:14px;height:14px;fill:none;stroke:currentColor;stroke-width:2.6;stroke-linecap:round;stroke-linejoin:round}
.ex-scrollbtn:hover:not(:disabled){color:#f5cd6b}
.ex-scrollbtn.up:hover:not(:disabled){transform:translateY(-1px)}
.ex-scrollbtn.down:hover:not(:disabled){transform:translateY(1px)}
.ex-scrollbtn:focus-visible{outline:1px solid rgba(232,184,75,.8);outline-offset:1px;border-radius:4px}
.ex-scrollbtn:disabled{opacity:.22;cursor:default}
.ex-gmsgs-wrap.no-overflow .ex-scrollbtn{display:none}
.ex-msg{max-width:92%;background:rgba(232,184,75,.09);border:1px solid rgba(232,184,75,.22);border-radius:12px;padding:6px 10px}
.ex-msg.mine{align-self:flex-end;background:rgba(232,184,75,.22)}
.ex-msg small{color:#d8b96a;font-size:10px}
.ex-msg p{margin:2px 0 0;font-size:12px;line-height:1.45;white-space:pre-wrap;word-break:break-word}
.ex-gcomposer{display:flex;gap:7px;align-items:stretch}
.ex-gcomposer{flex:none}.ex-gcomposer textarea{flex:1;min-width:0;height:36px;min-height:36px;max-height:96px;overflow:hidden;resize:none;scrollbar-width:none!important;-ms-overflow-style:none!important;background:rgba(255,255,255,.06);border:1px solid rgba(232,184,75,.4);border-radius:10px;color:#f5ead2;padding:7px 9px;font-family:inherit;font-size:12px;line-height:1.35}
.ex-gcomposer textarea::-webkit-scrollbar{width:0!important;height:0!important;display:none!important;background:transparent!important}
.ex-gsend{background:linear-gradient(135deg,#e8b84b,#c99a35);color:#1a1409;font-weight:800;border:0;border-radius:12px;padding:0 16px;cursor:pointer}
.ex-goto.ghost{background:transparent;border:1px solid rgba(232,184,75,.45);color:#f5ead2}
@media (max-width:1440px){.ex-body{grid-template-columns:288px minmax(0,1fr) 288px}.ex-panel,.ex-groupcol{width:288px}.ex-bottom .ex-panel{width:auto}}
@media (max-width:1180px){.ex-body{grid-template-columns:248px minmax(0,1fr) 248px}.ex-panel,.ex-groupcol{width:248px}.ex-bottom .ex-panel{width:auto}.ex-marker{font-size:10px;padding:2px 7px}}
@media (max-height:820px){.ex-center-inner{--ex-bottom-h:clamp(164px,26dvh,208px)}.ex-panel,.ex-groupcol{padding:8px 10px}.ex-acc{padding:3px 8px;margin-bottom:3px}.ex-row{padding:3px 0}.ex-mission{padding:5px 8px;margin-bottom:4px}}
@media (max-width:900px){.ex-body{grid-template-columns:minmax(0,1fr);grid-template-rows:minmax(0,2fr) minmax(0,1fr) minmax(0,1fr);grid-template-areas:"tengah" "misi" "grup";overflow:hidden}.ex-panel,.ex-groupcol{width:auto}.ex-bottom{grid-template-columns:minmax(0,1fr) minmax(0,1fr)}.ex-groupcol.collapsed{justify-self:start;flex-direction:row}}
@media (prefers-reduced-motion: reduce){.ex-marker,.ex-dots i,.ex-live,.ex-marker.st-syncing .ex-ico{animation:none!important}}
`;

export function renderOfficeStage(snapshot: ManagerSnapshot): string {
  const accounts = snapshot.accounts;
  const states = accounts.map((acc) => deskState(snapshot, acc));
  latest = { accounts, states, activeId: snapshot.activeAccountId, missions: deriveMissions(snapshot, states),
    groups: snapshot.groupChats || [], activeGroupId: snapshot.activeGroupId,
    agentNames: new Map((snapshot.externalAgents || []).map((a) => [a.id, a.name])) };
  const login = states.filter((s) => s.status !== "logged_out").length;
  const working = states.filter((s) => s.status === "working" || s.status === "syncing").length;
  const attn = states.filter((s) => s.needsAttention).length;
  const known = states.map((s) => s.remainingPct).filter((v): v is number => v !== null);
  const avg = known.length ? Math.round(known.reduce((a, b) => a + b, 0) / known.length) : null;
  const activeAcc = accounts.find((a) => a.id === snapshot.activeAccountId);
  queueMicrotask(bindUi);
  const seats = SEATS.map((_, i) =>
    i < accounts.length ? markerHtml(accounts[i], states[i], i, accounts[i].id === snapshot.activeAccountId) : emptySeatHtml(i),
  ).join("");
  return `
  <main class="stage office-stage">
    <style>${OFFICE_CSS}</style>
    <div class="ex-shell">
     <div class="ex-body">
      <aside class="ex-panel ex-missioncol" data-office-bind aria-label="Mission Dashboard">${panelHtml("misi")}</aside>
      <div class="ex-center"><div class="ex-center-inner">
      <div class="ex-wrap" aria-label="Kantor virtual semua akun">
        <div class="ex-scene">
          <img class="ex-bg" src="${backdropUrl}" alt="Kantor virtual AI Innovation Hub" draggable="false">
          <div class="ex-plaque"><span class="ex-avatar">${esc((activeAcc?.alias || activeAcc?.email || "M").charAt(0).toUpperCase())}</span>
            <span><strong>Kantor Muse</strong><small>AI Innovation Hub · Voxel</small>
            <small class="ex-pstatus"><span class="ex-live"></span>${login}/${accounts.length} akun aktif · ${working} bekerja${attn ? ` · <span class="ex-pattn">⚠ ${attn} butuh perhatian</span>` : ""}</small></span></div>
          ${seats}
          <button type="button" class="ex-board" data-office-board>📋 Baca Papan</button>
        </div>
      </div>
      <div class="ex-bottom">
        <section class="ex-panel" data-office-bind aria-label="Karakter dan akun">${panelHtml("karakter")}</section>
        <section class="ex-panel" data-office-bind aria-label="Koneksi dan proxy">${panelHtml("konek")}</section>
      </div>
      </div></div>
      ${groupColumnHtml()}
     </div>
      <div class="ex-footer"><span>${accounts.length} akun · ${login} login · ${working} bekerja · rata-rata sisa kuota ${avg === null ? "—" : avg + "%"}</span>
      <span>Klik karakter untuk pindah akun · v4</span></div>
    </div>
  </main>`;
}
