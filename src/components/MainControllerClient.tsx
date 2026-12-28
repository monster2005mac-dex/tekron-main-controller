"use client";

import { useState, useEffect, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import { PinGate } from "@/components/tekron/PinGate";
import { PixelGuideWidget } from "@/components/tekron/PixelGuideWidget";
import { TekronCard3D } from "@/components/tekron/TekronCard3D";
import { GameHudShell } from "@/components/tekron/GameHudShell";

type Tab = "overview" | "import" | "feeders" | "inspection" | "devices" | "backups";

interface BranchPin {
  id: string;
  operator_name: string;
  assigned_device_id: string | null;
  active: boolean;
  last_used_at: string | null;
  revoked_at: string | null;
  created_at: string;
}

interface Enrollment {
  enrollment_id: string;
  event_slug: string;
  team_code: string;
  team_name: string;
  checked_in: boolean;
  inspection: "pending" | "passed" | "failed";
}

interface DeviceRow {
  device_id: string;
  role: string;
  event_slug: string | null;
  lat: number | null;
  lng: number | null;
  location_label: string | null;
  last_seen_at: string | null;
  active: boolean;
}

interface ArenaStatus {
  slug: string;
  active: boolean;
  last_login_at: string | null;
  last_logout_at: string | null;
}

export function MainControllerClient({ initialAuthenticated }: { initialAuthenticated: boolean }) {
  const [authed, setAuthed] = useState(initialAuthenticated);
  const [tab, setTab] = useState<Tab>("overview");
  const [pins, setPins] = useState<BranchPin[]>([]);
  const [enrollments, setEnrollments] = useState<Enrollment[]>([]);
  const [devices, setDevices] = useState<DeviceRow[]>([]);
  const [arenaStatuses, setArenaStatuses] = useState<ArenaStatus[]>([]);
  const [notice, setNotice] = useState<string | null>(null);

  // Import state
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [importFile, setImportFile] = useState("sheet.xlsx");
  const [importRows, setImportRows] = useState<Record<string, unknown>[]>([]);
  const [importReport, setImportReport] = useState<Record<string, unknown> | null>(null);

  function clearImportFile() {
    setImportFile("sheet.xlsx");
    setImportRows([]);
    setImportReport(null);
    if (fileInputRef.current) fileInputRef.current.value = "";
    setNotice("Excel file removed.");
  }

  // Branch PIN create state
  const [opName, setOpName] = useState("");
  const [opPin, setOpPin] = useState("");
  const [opDevice, setOpDevice] = useState("");
  const [createdPinBanner, setCreatedPinBanner] = useState<{ name: string; pin: string } | null>(null);

  // Restore state
  const [restoreJson, setRestoreJson] = useState("");
  const [restoreReport, setRestoreReport] = useState<Record<string, unknown> | null>(null);

  // Inspection desk search & event filter
  const [inspectQuery, setInspectQuery] = useState("");
  const [inspectEvent, setInspectEvent] = useState("all");

  // Expandable Server Log modal
  const [logExpanded, setLogExpanded] = useState(false);
  const [logFilter, setLogFilter] = useState<"ALL" | "OK" | "INFO" | "WAIT" | "PIN" | "DEV">("ALL");

  useEffect(() => {
    if (!logExpanded) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") setLogExpanded(false);
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [logExpanded]);

  const loadAll = useCallback(async () => {
    const [pRes, iRes, dRes, aRes] = await Promise.all([
      fetch("/api/admin/branch-pins"),
      fetch("/api/admin/inspection"),
      fetch("/api/admin/devices"),
      fetch("/api/admin/arenas"),
    ]);
    if (pRes.status === 401) {
      setAuthed(false);
      return;
    }
    if (pRes.ok) setPins((await pRes.json()).pins ?? []);
    if (iRes.ok) setEnrollments((await iRes.json()).enrollments ?? []);
    if (dRes.ok) setDevices((await dRes.json()).devices ?? []);
    if (aRes.ok) setArenaStatuses((await aRes.json()).arenas ?? []);
  }, []);

  useEffect(() => {
    if (authed) loadAll();
  }, [authed, loadAll]);

  if (!authed) {
    return (
      <PinGate
        title="Main Hub & Controller"
        subtitle="Command center: Excel bulk import, Tag-Feeder PINs, inspection desk, backups & live device map."
        accentClass="bg-cyan-500 hover:bg-cyan-400 text-slate-950"
        accentHex="#00f0ff"
        modelKind="core"
        badgeText="TEKRON 3.0 • COMMAND HUB"
        onSuccess={() => setAuthed(true)}
      />
    );
  }

  async function handleFileSelect(file: File) {
    setImportFile(file.name);
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const raw = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: "" });
    const normalized = raw.map((r) => {
      const slugsRaw = String(r.event_slugs ?? r.events ?? r.event ?? "");
      const event_slugs = slugsRaw
        .split(/[,;|]/)
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean);
      return {
        team_name: String(r.team_name ?? r.Team ?? "").trim(),
        team_code: r.team_code ? String(r.team_code).trim().toUpperCase() : undefined,
        leader_name: String(r.leader_name ?? r.Leader ?? "").trim(),
        leader_email: String(r.leader_email ?? r.Email ?? "").trim().toLowerCase(),
        leader_phone: String(r.leader_phone ?? r.Phone ?? "").trim(),
        college: String(r.college ?? r.College ?? "").trim(),
        event_slugs,
      };
    });
    setImportRows(normalized);
    setImportReport(null);
    setNotice(`Parsed ${normalized.length} row(s) from ${file.name}. Run Dry-Run Preview first.`);
  }

  async function runImport(dryRun: boolean) {
    const res = await fetch("/api/admin/import", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ filename: importFile, dry_run: dryRun, rows: importRows }),
    });
    const data = await res.json();
    setImportReport(data);
    if (!dryRun && res.ok) {
      setNotice(`Import complete: ${data.rows_inserted} inserted, ${data.rows_updated} updated, ${data.rows_skipped} skipped.`);
      loadAll();
    }
  }

  async function handleCreatePin() {
    if (!opName.trim()) return;
    const res = await fetch("/api/admin/branch-pins", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        operator_name: opName.trim(),
        pin: opPin.trim() || undefined,
        assigned_device_id: opDevice.trim() || undefined,
      }),
    });
    const data = await res.json();
    if (!res.ok) {
      setNotice(data.error ?? "Failed to create holder PIN.");
      return;
    }
    setCreatedPinBanner({ name: data.pin_record.operator_name, pin: data.plain_pin });
    setOpName("");
    setOpPin("");
    setOpDevice("");
    loadAll();
  }

  async function togglePin(pin: BranchPin) {
    await fetch(`/api/admin/branch-pins/${pin.id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ active: !pin.active }),
    });
    loadAll();
  }

  async function setInspection(enrollmentId: string, inspection: "pending" | "passed" | "failed") {
    await fetch("/api/admin/inspection", {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ enrollment_id: enrollmentId, inspection }),
    });
    loadAll();
  }

  function pinMyMacBookLocation(deviceId: string) {
    if (!navigator.geolocation) {
      setNotice("Geolocation not supported in this browser.");
      return;
    }
    navigator.geolocation.getCurrentPosition(
      async (pos) => {
        const res = await fetch("/api/devices/location", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            device_id: deviceId,
            lat: pos.coords.latitude,
            lng: pos.coords.longitude,
            location_label: "MacBook Browser Pin",
          }),
        });
        if (res.ok) {
          setNotice(`Updated live GPS pin for ${deviceId}.`);
          loadAll();
        }
      },
      (err) => setNotice(`Location error: ${err.message}`)
    );
  }

  async function runRestore(dryRun: boolean) {
    try {
      const parsed = JSON.parse(restoreJson);
      const res = await fetch("/api/admin/restore", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ dry_run: dryRun, backup: parsed }),
      });
      setRestoreReport(await res.json());
      if (!dryRun && res.ok) loadAll();
    } catch {
      setNotice("Invalid JSON backup payload.");
    }
  }

  async function logout() {
    await fetch("/api/auth/logout", { method: "POST" });
    setAuthed(false);
  }

  const tabs: Array<{ id: Tab; label: string; icon: string; color: string }> = [
    { id: "overview", label: "Overview", icon: "⌂", color: "#22d3ee" },
    { id: "import", label: "Import", icon: "⇪", color: "#a855f7" },
    { id: "feeders", label: "Feeders", icon: "◈", color: "#2dd4bf" },
    { id: "inspection", label: "Inspect", icon: "✓", color: "#10b981" },
    { id: "devices", label: "Devices", icon: "⌖", color: "#facc15" },
    { id: "backups", label: "Backup", icon: "⛁", color: "#ff6b00" },
  ];

  const hotbar = tabs.map((t) => ({
    id: t.id,
    label: t.label,
    code: t.id.toUpperCase(),
    icon: t.icon,
    color: t.color,
    active: tab === t.id,
    onSelect: () => setTab(t.id),
  }));

  const mapsKey = process.env.NEXT_PUBLIC_GOOGLE_MAPS_API_KEY;

  return (
    <GameHudShell
      siteName="MAIN HUB"
      subtitle="COMMAND CONTROLLER • 5 ARENAS & TAG DESKS"
      badge="TEKRON 3.0 // NODE_06"
      accentHex="#22d3ee"
      hotbar={hotbar}
      headerRight={
        <>
          <button onClick={loadAll} className="mc-stone-btn px-3 py-2 font-pixel text-[9px] text-lime-300 cursor-pointer">
            SYNC
          </button>
          <button onClick={logout} className="mc-stone-btn px-3 py-2 font-pixel text-[9px] text-slate-200 cursor-pointer">
            LOCK
          </button>
        </>
      }
    >
      <main className="mx-auto max-w-6xl p-4 sm:p-6 space-y-5">
        {notice && (
          <div className="mc-panel px-4 py-2.5 font-terminal text-sm text-lime-200 flex justify-between items-center border-l-4 border-l-lime-400">
            <span>&gt; [SERVER] {notice}</span>
            <button onClick={() => setNotice(null)} className="mc-stone-btn px-2.5 py-1 font-pixel text-[8px] text-white cursor-pointer">OK</button>
          </div>
        )}

        {tab === "overview" && (() => {
          const totalEnroll = enrollments.length;
          const totalPassed = enrollments.filter((e) => e.inspection === "passed").length;
          const activePins = pins.filter((p) => p.active).length;
          const activeDevices = devices.filter((d) => d.active).length;
          const passPct = totalEnroll > 0 ? Math.round((totalPassed / totalEnroll) * 100) : 0;
          const activeArenaCount = arenaStatuses.filter((a) => a.active).length;
          const ARENAS = [
            { slug: "robo-soccer", name: "ROBO SOCCER", biome: "EMERALD PITCH", color: "#4ade80", icon: "⚽" },
            { slug: "line-follower", name: "LINE FOLLOWER", biome: "DIAMOND TRACK", color: "#38bdf8", icon: "⚡" },
            { slug: "drone-havoc", name: "DRONE HAVOC", biome: "AMETHYST SKY", color: "#c084fc", icon: "✦" },
            { slug: "throttle-x", name: "THROTTLE X", biome: "GOLD CIRCUIT", color: "#fb923c", icon: "◉" },
            { slug: "hardware-hack", name: "HW HACKATHON", biome: "REDSTONE LAB", color: "#fb7185", icon: "⌘" },
          ];
          return (
            <div className="space-y-5 tk-perspective">
              {/* Clean Command Citadel Header Banner (Zero Duplicate Controls) */}
              <div className="mc-panel overflow-hidden">
                <div className="mc-grass-strip" />
                <div className="p-4 sm:p-5 flex flex-wrap items-center justify-between gap-4">
                  <div className="space-y-1">
                    <div className="flex items-center gap-2 font-terminal text-[11px] uppercase tracking-[0.2em] text-lime-300">
                      <span className="h-2.5 w-2.5 bg-lime-400 border border-black mc-beacon-dot" />
                      CITADEL ONLINE // TEKRON 3.0 OVERWORLD
                    </div>
                    <h2 className="font-pixel text-base sm:text-xl text-white tk-title-3d">
                      COMMAND <span className="text-lime-400">CITADEL</span>
                    </h2>
                    <p className="font-terminal text-xs text-slate-300">
                      Central event console for intake, Tag-Feeder PINs, inspection, backups &amp; ESP32 nodes.
                    </p>
                  </div>
                  <div className="flex items-center gap-2.5">
                    <div className="mc-slot px-4 py-2 text-center min-w-[132px]">
                      <div className="font-terminal text-[9px] text-slate-400">ACTIVE ARENAS</div>
                      <div className={`font-pixel text-xs mt-1 ${activeArenaCount > 0 ? "text-lime-300" : "text-amber-300"}`}>
                        {activeArenaCount} / 5
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              {/* 4 Beveled Ore KPI Cards with Live XP Meters */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                <TekronCard3D className="p-4 space-y-2" intensity={10} glowColor="rgba(168,85,247,0.28)">
                  <div className="flex items-center justify-between">
                    <span className="font-terminal text-[10px] uppercase tracking-[0.16em] text-purple-300">ENROLLMENTS</span>
                    <span className="h-3 w-3 bg-purple-400 border border-black" />
                  </div>
                  <div className="font-pixel text-2xl sm:text-3xl text-white tabular-nums drop-shadow-[2px_2px_0_#000]">
                    {String(totalEnroll).padStart(2, "0")}
                  </div>
                  <div className="h-2 mc-xp-track overflow-hidden">
                    <div className="h-full bg-purple-500 transition-all" style={{ width: totalEnroll > 0 ? "100%" : "6%" }} />
                  </div>
                  <div className="font-terminal text-[11px] text-slate-400">5 arenas synced</div>
                </TekronCard3D>

                <TekronCard3D className="p-4 space-y-2" intensity={10} glowColor="rgba(74,222,128,0.28)">
                  <div className="flex items-center justify-between">
                    <span className="font-terminal text-[10px] uppercase tracking-[0.16em] text-lime-300">INSPECTED</span>
                    <span className="h-3 w-3 bg-lime-400 border border-black" />
                  </div>
                  <div className="font-pixel text-2xl sm:text-3xl text-lime-300 tabular-nums drop-shadow-[2px_2px_0_#000]">
                    {String(totalPassed).padStart(2, "0")}
                  </div>
                  <div className="h-2 mc-xp-track overflow-hidden">
                    <div className="h-full mc-xp-fill transition-all" style={{ width: `${Math.max(4, passPct)}%` }} />
                  </div>
                  <div className="font-terminal text-[11px] text-slate-400">{passPct}% gate cleared</div>
                </TekronCard3D>

                <TekronCard3D className="p-4 space-y-2" intensity={10} glowColor="rgba(56,232,255,0.28)">
                  <div className="flex items-center justify-between">
                    <span className="font-terminal text-[10px] uppercase tracking-[0.16em] text-cyan-300">FEEDER PINS</span>
                    <span className="h-3 w-3 bg-cyan-400 border border-black" />
                  </div>
                  <div className="font-pixel text-2xl sm:text-3xl text-cyan-300 tabular-nums drop-shadow-[2px_2px_0_#000]">
                    {String(activePins).padStart(2, "0")}
                  </div>
                  <div className="h-2 mc-xp-track overflow-hidden">
                    <div
                      className="h-full bg-cyan-400 transition-all"
                      style={{ width: `${pins.length > 0 ? Math.max(8, Math.round((activePins / pins.length) * 100)) : 4}%` }}
                    />
                  </div>
                  <div className="font-terminal text-[11px] text-slate-400">{pins.length} total issued</div>
                </TekronCard3D>

                <TekronCard3D className="p-4 space-y-2" intensity={10} glowColor="rgba(250,204,21,0.28)">
                  <div className="flex items-center justify-between">
                    <span className="font-terminal text-[10px] uppercase tracking-[0.16em] text-amber-300">IOT NODES</span>
                    <span className="h-3 w-3 bg-amber-400 border border-black" />
                  </div>
                  <div className="font-pixel text-2xl sm:text-3xl text-amber-300 tabular-nums drop-shadow-[2px_2px_0_#000]">
                    {String(devices.length).padStart(2, "0")}
                  </div>
                  <div className="h-2 mc-xp-track overflow-hidden">
                    <div
                      className="h-full bg-amber-400 transition-all"
                      style={{ width: `${devices.length > 0 ? Math.max(8, Math.round((activeDevices / devices.length) * 100)) : 4}%` }}
                    />
                  </div>
                  <div className="font-terminal text-[11px] text-slate-400">{activeDevices} active ESP32s</div>
                </TekronCard3D>
              </div>

              {/* 2-Column Command Stage */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-5 items-stretch">
                <TekronCard3D className="p-5 flex flex-col justify-between" intensity={6}>
                  <div>
                    <div className="font-terminal text-[11px] uppercase tracking-[0.18em] text-lime-300 border-b-2 border-[#121318] pb-2 mb-3.5">
                      // QUICK_COMMANDS.MC
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                      <button onClick={() => setTab("import")} className="tk-explore-btn p-4 text-left cursor-pointer space-y-1.5">
                        <div className="font-pixel text-[10px]">⇪ IMPORT</div>
                        <div className="font-terminal text-xs opacity-95">Excel / CSV</div>
                      </button>
                      <button onClick={() => setTab("feeders")} className="mc-amethyst-btn p-4 text-left cursor-pointer space-y-1.5">
                        <div className="font-pixel text-[10px]">+ PIN</div>
                        <div className="font-terminal text-xs opacity-95">Tag Desk</div>
                      </button>
                      <button onClick={() => setTab("inspection")} className="mc-diamond-btn p-4 text-left cursor-pointer space-y-1.5">
                        <div className="font-pixel text-[10px]">✓ INSPECT</div>
                        <div className="font-terminal text-xs opacity-95">Clear Bots</div>
                      </button>
                      <a href="/api/admin/backup" className="mc-gold-btn p-4 text-left space-y-1.5 block">
                        <div className="font-pixel text-[10px]">⛁ BACKUP</div>
                        <div className="font-terminal text-xs opacity-95">Save JSON</div>
                      </a>
                    </div>
                  </div>
                </TekronCard3D>

                <TekronCard3D className="p-5 flex flex-col gap-2.5 cursor-pointer" intensity={6}>
                  <button
                    type="button"
                    onClick={() => setLogExpanded(true)}
                    className="text-left flex flex-col gap-2.5 flex-1 w-full cursor-pointer"
                    title="Click to expand full server log"
                  >
                    <div className="flex items-center justify-between font-terminal text-[11px] uppercase tracking-[0.18em] text-cyan-300 border-b-2 border-[#121318] pb-2 w-full">
                      <span>// SERVER_LOG.MC</span>
                      <span className="text-[10px] text-amber-300 font-bold">⤢ EXPAND</span>
                    </div>
                    <div className="mc-slot p-3 space-y-2 font-terminal text-xs flex-1 overflow-y-auto w-full">
                      <div className="text-lime-300">[OK] Database connected (RLS active)</div>
                      <div className="text-cyan-300">[INFO] {totalEnroll} enrollments loaded</div>
                      <div className={activePins > 0 ? "text-lime-300" : "text-amber-300"}>
                        [{activePins > 0 ? "OK" : "WAIT"}] {activePins} Tag-Feeder PIN(s) active
                      </div>
                      <div className={devices.length > 0 ? "text-lime-300" : "text-amber-300"}>
                        [{devices.length > 0 ? "OK" : "WAIT"}] {devices.length} ESP32 node(s) registered
                      </div>
                      {pins.slice(0, 3).map((p) => (
                        <div key={p.id} className="text-slate-300 truncate">
                          [PIN] {p.operator_name} — <span className={p.active ? "text-lime-300" : "text-red-400"}>{p.active ? "ONLINE" : "REVOKED"}</span>
                        </div>
                      ))}
                      {totalEnroll === 0 && (
                        <div className="text-slate-400">[TIP] Upload .xlsx under IMPORT tab to populate arenas.</div>
                      )}
                    </div>
                  </button>
                </TekronCard3D>
              </div>

              {/* 5-Arena Live Biome Breakdown Grid */}
              <div className="space-y-2.5">
                <div className="flex items-center justify-between">
                  <div className="font-pixel text-[10px] sm:text-xs text-white drop-shadow-[2px_2px_0_#000]">
                    ARENA <span className="text-lime-400">BIOMES</span>
                  </div>
                  <span className="font-terminal text-[11px] text-slate-400">
                    {activeArenaCount} / 5 ONLINE AFTER LOGIN
                  </span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
                  {ARENAS.map((a) => {
                    const list = enrollments.filter((e) => e.event_slug === a.slug);
                    const passed = list.filter((e) => e.inspection === "passed").length;
                    const checked = list.filter((e) => e.checked_in).length;
                    const checkedPct = list.length > 0 ? Math.round((checked / list.length) * 100) : 0;
                    const pct = list.length > 0 ? Math.round((passed / list.length) * 100) : 0;
                    const status = arenaStatuses.find((s) => s.slug === a.slug);
                    const isOnline = Boolean(status?.active);
                    return (
                      <TekronCard3D key={a.slug} className="overflow-hidden" intensity={10} glowColor={`${a.color}33`}>
                        <div className="h-1.5 w-full" style={{ backgroundColor: a.color }} />
                        <div className="p-3.5 space-y-2">
                          <div className="flex items-center justify-between gap-1">
                            <span className="text-base">{a.icon}</span>
                            <span
                              className={`inline-flex items-center gap-1 font-terminal text-[9px] font-bold px-1.5 py-0.5 border ${
                                isOnline
                                  ? "border-lime-400/60 bg-lime-950/60 text-lime-300"
                                  : "border-slate-600/60 bg-slate-900/70 text-slate-400"
                              }`}
                            >
                              <span className={`h-1.5 w-1.5 ${isOnline ? "bg-lime-400 animate-pulse" : "bg-slate-500"}`} />
                              {isOnline ? "ONLINE" : "OFFLINE"}
                            </span>
                          </div>
                          <div className="font-pixel text-[9px] text-white leading-snug">{a.name}</div>
                          <div className="font-terminal text-[11px] text-slate-300 flex justify-between">
                            <span>{list.length} teams</span>
                            <span className="text-lime-300">{passed} ok</span>
                          </div>
                          <div className="h-1.5 mc-xp-track overflow-hidden">
                            <div className="h-full transition-all" style={{ width: `${Math.max(4, pct)}%`, backgroundColor: a.color }} />
                          </div>
                          <div className="flex items-center justify-between font-terminal text-[9px] text-cyan-300">
                            <span>CHECKED IN</span>
                            <span>{checkedPct}% ({checked}/{list.length})</span>
                          </div>
                        </div>
                      </TekronCard3D>
                    );
                  })}
                </div>
              </div>
            </div>
          );
        })()}

        {tab === "import" && (
          <section className="mc-panel overflow-hidden">
            <div className="mc-grass-strip" />
            <div className="p-5 sm:p-6 space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b-2 border-[#121318] pb-3">
                <div>
                  <div className="font-terminal text-[10px] uppercase tracking-[0.2em] text-lime-300">// BULK_INTAKE.MC</div>
                  <h2 className="font-pixel text-sm sm:text-base text-white mt-1">EXCEL / CSV TEAM IMPORT</h2>
                </div>
                <span className="mc-slot px-3 py-1 font-terminal text-[11px] text-amber-300">
                  AUTO PRE-IMPORT BACKUP
                </span>
              </div>

              <div className="flex flex-wrap gap-2">
                {["team_name", "leader_name", "leader_email", "leader_phone", "event_slugs", "team_code (opt)", "college (opt)"].map((col) => (
                  <span key={col} className="mc-slot px-2.5 py-1 font-terminal text-[11px] text-cyan-300">
                    {col}
                  </span>
                ))}
              </div>

              <label className="block mc-slot border-dashed p-6 text-center cursor-pointer hover:border-lime-400 transition">
                <div className="font-pixel text-[10px] text-lime-300">⇪ SELECT .XLSX / .XLS / .CSV FILE</div>
                <div className="font-terminal text-xs text-slate-400 mt-1">
                  {importRows.length > 0 ? `Loaded: ${importFile} (${importRows.length} rows)` : "Example event_slugs: robo-soccer,line-follower"}
                </div>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={(e) => e.target.files?.[0] && handleFileSelect(e.target.files[0])}
                  className="hidden"
                />
              </label>

              {importRows.length > 0 && (
                <>
                  <div className="flex flex-wrap items-center gap-3">
                    <button onClick={() => runImport(true)} className="mc-gold-btn px-4 py-2.5 font-pixel text-[9px] cursor-pointer">
                      DRY-RUN PREVIEW ({importRows.length})
                    </button>
                    <button onClick={() => runImport(false)} className="tk-explore-btn px-5 py-2.5 font-pixel text-[9px] cursor-pointer">
                      ✓ COMMIT IMPORT
                    </button>
                    <button onClick={clearImportFile} className="mc-stone-btn px-4 py-2.5 font-pixel text-[9px] text-red-300 cursor-pointer">
                      × REMOVE FILE
                    </button>
                  </div>
                  <div className="mc-slot overflow-x-auto">
                    <table className="w-full text-left font-terminal text-xs">
                      <thead className="bg-[#1b1d24] text-lime-300 border-b border-[#3f4450]">
                        <tr>
                          <th className="px-3 py-2">Team</th>
                          <th className="px-3 py-2">Leader</th>
                          <th className="px-3 py-2">Events</th>
                        </tr>
                      </thead>
                      <tbody>
                        {importRows.slice(0, 5).map((r, i) => (
                          <tr key={i} className="border-t border-[#2c303a]">
                            <td className="px-3 py-2 text-white">{String(r.team_name ?? "")}</td>
                            <td className="px-3 py-2 text-slate-300">{String(r.leader_name ?? "")}</td>
                            <td className="px-3 py-2 text-cyan-300">{Array.isArray(r.event_slugs) ? r.event_slugs.join(", ") : ""}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </>
              )}

              {importReport && (
                <pre className="mc-slot p-4 font-terminal text-xs text-lime-200 overflow-x-auto">
                  {JSON.stringify(importReport, null, 2)}
                </pre>
              )}
            </div>
          </section>
        )}

        {tab === "feeders" && (
          <section className="mc-panel overflow-hidden">
            <div className="h-1.5 w-full bg-purple-500" />
            <div className="p-5 sm:p-6 space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b-2 border-[#121318] pb-3">
                <div>
                  <div className="font-terminal text-[10px] uppercase tracking-[0.2em] text-purple-300">// TAG_DESK_ACCESS.MC</div>
                  <h2 className="font-pixel text-sm sm:text-base text-white mt-1">TAG-FEEDER HOLDER PINS</h2>
                </div>
                <span className="mc-slot px-3 py-1 font-terminal text-[11px] text-lime-300">
                  {pins.filter((p) => p.active).length} ACTIVE
                </span>
              </div>

              {createdPinBanner && (
                <div className="mc-slot border-l-4 border-l-lime-400 p-4 flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <div className="font-pixel text-[9px] text-lime-300">NEW ONE-TIME 6-DIGIT PIN (SAVE NOW)</div>
                    <div className="mt-1.5 font-terminal text-base text-white">
                      {createdPinBanner.name} &rarr;{" "}
                      <span className="font-pixel text-lg text-amber-300 tracking-[0.2em]">{createdPinBanner.pin}</span>
                    </div>
                  </div>
                  <button
                    onClick={() => navigator.clipboard?.writeText(createdPinBanner.pin)}
                    className="mc-stone-btn px-3 py-2 font-pixel text-[8px] text-white cursor-pointer"
                  >
                    COPY PIN
                  </button>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <input
                  value={opName}
                  onChange={(e) => setOpName(e.target.value)}
                  placeholder="Holder name (Desk A)"
                  className="cyber-input px-3 py-2.5 text-sm font-terminal"
                />
                <input
                  value={opPin}
                  onChange={(e) => setOpPin(e.target.value.replace(/\D/g, "").slice(0, 6))}
                  placeholder="6-digit PIN (optional)"
                  className="cyber-input px-3 py-2.5 text-sm font-terminal tracking-widest"
                />
                <input
                  value={opDevice}
                  onChange={(e) => setOpDevice(e.target.value)}
                  placeholder="Device ID (optional)"
                  className="cyber-input px-3 py-2.5 text-sm font-terminal"
                />
                <button onClick={handleCreatePin} className="mc-amethyst-btn px-4 py-2.5 font-pixel text-[9px] cursor-pointer whitespace-nowrap">
                  + ADD PIN
                </button>
              </div>

              <div className="mc-slot overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead className="bg-[#1b1d24] font-terminal text-[11px] uppercase tracking-[0.14em] text-purple-300 border-b-2 border-[#0e0f14]">
                    <tr>
                      <th className="px-4 py-2.5">Operator</th>
                      <th className="px-4 py-2.5">Device</th>
                      <th className="px-4 py-2.5">Status</th>
                      <th className="px-4 py-2.5">Last Used</th>
                      <th className="px-4 py-2.5 text-right">Action</th>
                    </tr>
                  </thead>
                  <tbody>
                    {pins.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="px-4 py-6 text-center font-terminal text-xs text-slate-400">
                          No Tag-Feeder PINs created yet. Add one above to unlock parallel NFC desks.
                        </td>
                      </tr>
                    ) : (
                      pins.map((p) => (
                        <tr key={p.id} className="border-t border-[#2c303a]">
                          <td className="px-4 py-2.5 font-display text-xs font-bold text-white">{p.operator_name}</td>
                          <td className="px-4 py-2.5 font-terminal text-xs text-cyan-300">{p.assigned_device_id ?? "—"}</td>
                          <td className="px-4 py-2.5">
                            <span className={`font-pixel text-[8px] px-2 py-1 border ${p.active ? "border-lime-400/60 bg-lime-950/60 text-lime-300" : "border-red-400/60 bg-red-950/60 text-red-300"}`}>
                              {p.active ? "ACTIVE" : "REVOKED"}
                            </span>
                          </td>
                          <td className="px-4 py-2.5 font-terminal text-xs text-slate-400">
                            {p.last_used_at ? new Date(p.last_used_at).toLocaleString() : "Never"}
                          </td>
                          <td className="px-4 py-2.5 text-right">
                            <button
                              onClick={() => togglePin(p)}
                              className={`mc-stone-btn px-3 py-1.5 font-pixel text-[8px] cursor-pointer ${p.active ? "text-red-300" : "text-lime-300"}`}
                            >
                              {p.active ? "REVOKE" : "RESTORE"}
                            </button>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </section>
        )}

        {tab === "inspection" && (() => {
          const q = inspectQuery.trim().toLowerCase();
          const filtered = enrollments.filter((e) => {
            const matchEvent = inspectEvent === "all" || e.event_slug === inspectEvent;
            const matchQ = !q || e.team_name.toLowerCase().includes(q) || e.team_code.toLowerCase().includes(q);
            return matchEvent && matchQ;
          });
          return (
            <section className="mc-panel overflow-hidden">
              <div className="h-1.5 w-full bg-cyan-400" />
              <div className="p-5 sm:p-6 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2 border-b-2 border-[#121318] pb-3">
                  <div>
                    <div className="font-terminal text-[10px] uppercase tracking-[0.2em] text-cyan-300">// TECH_INSPECTION.MC</div>
                    <h2 className="font-pixel text-sm sm:text-base text-white mt-1">INSPECTION DESK</h2>
                  </div>
                  <span className="mc-slot px-3 py-1 font-terminal text-[11px] text-lime-300">
                    {filtered.length} SHOWN
                  </span>
                </div>

                <div className="flex flex-wrap gap-3 items-center">
                  <input
                    value={inspectQuery}
                    onChange={(e) => setInspectQuery(e.target.value)}
                    placeholder="Search team or TK3 code..."
                    className="cyber-input flex-1 min-w-[200px] px-3 py-2 text-sm font-terminal"
                  />
                  <div className="flex flex-wrap gap-1.5">
                    {["all", "robo-soccer", "line-follower", "drone-havoc", "throttle-x", "hardware-hack"].map((slug) => (
                      <button
                        key={slug}
                        onClick={() => setInspectEvent(slug)}
                        className={`px-2.5 py-1.5 font-pixel text-[8px] uppercase cursor-pointer ${
                          inspectEvent === slug ? "tk-explore-btn" : "mc-stone-btn text-slate-200"
                        }`}
                      >
                        {slug === "all" ? "ALL" : slug.split("-")[0]}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="mc-slot overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead className="bg-[#1b1d24] font-terminal text-[11px] uppercase tracking-[0.14em] text-cyan-300 border-b-2 border-[#0e0f14]">
                      <tr>
                        <th className="px-4 py-2.5">Team</th>
                        <th className="px-4 py-2.5">Event</th>
                        <th className="px-4 py-2.5">Status</th>
                        <th className="px-4 py-2.5 text-right">Clearance</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.length === 0 ? (
                        <tr>
                          <td colSpan={4} className="px-4 py-6 text-center font-terminal text-xs text-slate-400">
                            No matching teams found.
                          </td>
                        </tr>
                      ) : (
                        filtered.map((e) => (
                          <tr key={e.enrollment_id} className="border-t border-[#2c303a]">
                            <td className="px-4 py-2.5">
                              <span className="font-display text-xs font-bold text-white">{e.team_name}</span>{" "}
                              <span className="font-terminal text-xs text-cyan-300">{e.team_code}</span>
                            </td>
                            <td className="px-4 py-2.5 font-terminal text-xs text-slate-300 uppercase">{e.event_slug}</td>
                            <td className="px-4 py-2.5">
                              <span className={`font-pixel text-[8px] uppercase ${e.inspection === "passed" ? "text-lime-300" : e.inspection === "failed" ? "text-red-400" : "text-amber-300"}`}>
                                {e.inspection}
                              </span>
                            </td>
                            <td className="px-4 py-2.5 text-right space-x-1.5 whitespace-nowrap">
                              <button onClick={() => setInspection(e.enrollment_id, "passed")} className="tk-explore-btn px-2.5 py-1 font-pixel text-[8px] cursor-pointer">PASS</button>
                              <button onClick={() => setInspection(e.enrollment_id, "failed")} className="mc-stone-btn px-2.5 py-1 font-pixel text-[8px] text-red-300 cursor-pointer">FAIL</button>
                              <button onClick={() => setInspection(e.enrollment_id, "pending")} className="mc-stone-btn px-2.5 py-1 font-pixel text-[8px] text-amber-300 cursor-pointer">WAIT</button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </section>
          );
        })()}

        {tab === "devices" && (
          <section className="mc-panel overflow-hidden">
            <div className="h-1.5 w-full bg-amber-400" />
            <div className="p-5 sm:p-6 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b-2 border-[#121318] pb-3">
                <div>
                  <div className="font-terminal text-[10px] uppercase tracking-[0.2em] text-amber-300">// DEVICE_TRACKER.MC</div>
                  <h2 className="font-pixel text-sm sm:text-base text-white mt-1">LIVE DEVICE MAP</h2>
                </div>
                <span className="mc-slot px-3 py-1 font-terminal text-[11px] text-amber-300">
                  {devices.length} NODES
                </span>
              </div>
              <p className="font-terminal text-xs text-slate-300">
                No GPS modules needed — click <strong>PIN MACBOOK LOCATION</strong> to save browser coordinates for any ESP32 node.
              </p>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {devices.length === 0 && (
                  <div className="mc-slot p-4 font-terminal text-xs text-slate-400">
                    No devices seeded yet. Use <code>node tekron-infra/scripts/hash-pin.mjs device ...</code>
                  </div>
                )}
                {devices.map((d) => (
                  <div key={d.device_id} className="mc-slot p-4 space-y-3">
                    <div className="flex justify-between items-center">
                      <span className="font-pixel text-[10px] text-white">{d.device_id}</span>
                      <span className="border border-cyan-400/50 bg-cyan-950/50 px-2 py-0.5 font-terminal text-[10px] text-cyan-300 uppercase">
                        {d.role}
                      </span>
                    </div>
                    <div className="font-terminal text-xs text-slate-300">
                      ARENA: <span className="text-lime-300">{d.event_slug ?? "desk"}</span> &bull;{" "}
                      {d.lat !== null && d.lng !== null ? `${d.lat.toFixed(5)}, ${d.lng.toFixed(5)}` : "Not pinned"}
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button onClick={() => pinMyMacBookLocation(d.device_id)} className="mc-diamond-btn px-3 py-2 font-pixel text-[8px] cursor-pointer">
                        ⌖ PIN MACBOOK LOCATION
                      </button>
                      {d.lat !== null && d.lng !== null && (
                        <a
                          href={`https://www.google.com/maps/dir/?api=1&destination=${d.lat},${d.lng}`}
                          target="_blank"
                          rel="noreferrer"
                          className="mc-stone-btn px-3 py-2 font-pixel text-[8px] text-amber-300"
                        >
                          DIRECTIONS ↗
                        </a>
                      )}
                    </div>
                    {d.lat !== null && d.lng !== null && mapsKey && (
                      <iframe
                        title={`Map ${d.device_id}`}
                        className="mt-2 h-40 w-full border-2 border-[#121318]"
                        src={`https://www.google.com/maps/embed/v1/place?key=${mapsKey}&q=${d.lat},${d.lng}&zoom=18`}
                      />
                    )}
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {tab === "backups" && (
          <section className="mc-panel overflow-hidden">
            <div className="h-1.5 w-full bg-amber-500" />
            <div className="p-5 sm:p-6 space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b-2 border-[#121318] pb-3">
                <div>
                  <div className="font-terminal text-[10px] uppercase tracking-[0.2em] text-amber-300">// DISASTER_RECOVERY.MC</div>
                  <h2 className="font-pixel text-sm sm:text-base text-white mt-1">BACKUP &amp; RESTORE</h2>
                </div>
                <a href="/api/admin/backup" className="mc-gold-btn px-4 py-2 font-pixel text-[9px]">
                  ⛁ DOWNLOAD JSON
                </a>
              </div>
              <p className="font-terminal text-xs text-slate-300">
                One-click full checksummed snapshot (zero plain-text PINs) plus safe dry-run restore preview.
              </p>
              <div className="space-y-3">
                <label className="block font-pixel text-[9px] text-cyan-300 uppercase">
                  PASTE BACKUP JSON FOR DRY-RUN / RESTORE
                </label>
                <textarea
                  rows={6}
                  value={restoreJson}
                  onChange={(e) => setRestoreJson(e.target.value)}
                  placeholder='{"exported_at": "...", "data": { ... }}'
                  className="cyber-input w-full p-3 font-terminal text-xs"
                />
                <div className="flex flex-wrap gap-3">
                  <button onClick={() => runRestore(true)} className="mc-diamond-btn px-4 py-2.5 font-pixel text-[9px] cursor-pointer">
                    DRY-RUN RESTORE
                  </button>
                  <button onClick={() => runRestore(false)} className="tk-explore-btn px-4 py-2.5 font-pixel text-[9px] cursor-pointer">
                    EXECUTE RESTORE
                  </button>
                </div>
                {restoreReport && (
                  <pre className="mc-slot p-4 font-terminal text-xs text-lime-200 overflow-x-auto">
                    {JSON.stringify(restoreReport, null, 2)}
                  </pre>
                )}
              </div>
            </div>
          </section>
        )}
      </main>

      {logExpanded && (() => {
        const entries: Array<{ level: "OK" | "INFO" | "WAIT" | "PIN" | "DEV"; text: string; color: string }> = [
          { level: "OK", text: "Database connected (PostgreSQL + strict RLS active)", color: "text-lime-300" },
          { level: "INFO", text: `${enrollments.length} total team enrollments loaded across 5 arenas`, color: "text-cyan-300" },
          { level: "INFO", text: `${enrollments.filter((e) => e.inspection === "passed").length} inspected & cleared, ${enrollments.filter((e) => e.checked_in).length} checked in at gates`, color: "text-cyan-300" },
          pins.filter((p) => p.active).length > 0
            ? { level: "OK", text: `${pins.filter((p) => p.active).length} active Tag-Feeder PIN(s) online`, color: "text-lime-300" }
            : { level: "WAIT", text: "0 active Tag-Feeder PIN(s) — add one in FEEDERS tab", color: "text-amber-300" },
          devices.length > 0
            ? { level: "OK", text: `${devices.length} ESP32 node(s) registered (${devices.filter((d) => d.active).length} active)`, color: "text-lime-300" }
            : { level: "WAIT", text: "0 ESP32 node(s) registered — seed via hash-pin.mjs device", color: "text-amber-300" },
          ...pins.map((p) => ({
            level: "PIN" as const,
            text: `${p.operator_name} | device=${p.assigned_device_id ?? "unassigned"} | status=${p.active ? "ONLINE" : "REVOKED"} | last_used=${p.last_used_at ? new Date(p.last_used_at).toLocaleString() : "never"}`,
            color: p.active ? "text-purple-200" : "text-red-300",
          })),
          ...devices.map((d) => ({
            level: "DEV" as const,
            text: `${d.device_id} | role=${d.role} | arena=${d.event_slug ?? "desk"} | coords=${d.lat !== null && d.lng !== null ? `${d.lat.toFixed(5)},${d.lng.toFixed(5)}` : "unpinned"}`,
            color: d.active ? "text-amber-200" : "text-slate-400",
          })),
        ];
        const visible = logFilter === "ALL" ? entries : entries.filter((e) => e.level === logFilter);

        return (
          <div
            className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm"
            role="dialog"
            aria-modal="true"
            aria-label="Expanded Server Log"
            onClick={() => setLogExpanded(false)}
          >
            <div
              className="w-full max-w-4xl max-h-[88vh] flex flex-col mc-panel overflow-hidden"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="mc-grass-strip" />
              <div className="p-4 sm:p-5 border-b-2 border-[#121318] flex flex-wrap items-center justify-between gap-3">
                <div>
                  <div className="font-terminal text-[10px] uppercase tracking-[0.2em] text-cyan-300">// SERVER_LOG.MC — EXPANDED VIEW</div>
                  <h3 className="font-pixel text-sm sm:text-base text-white mt-1">LIVE SERVER LOG ({visible.length})</h3>
                </div>
                <div className="flex items-center gap-2">
                  <button onClick={loadAll} className="mc-stone-btn px-3 py-1.5 font-pixel text-[8px] text-lime-300 cursor-pointer">
                    REFRESH
                  </button>
                  <button onClick={() => setLogExpanded(false)} className="mc-stone-btn px-3 py-1.5 font-pixel text-[8px] text-white cursor-pointer">
                    [ESC] CLOSE
                  </button>
                </div>
              </div>

              <div className="px-4 sm:px-5 pt-3 flex flex-wrap gap-1.5">
                {(["ALL", "OK", "INFO", "WAIT", "PIN", "DEV"] as const).map((lvl) => (
                  <button
                    key={lvl}
                    onClick={() => setLogFilter(lvl)}
                    className={`px-2.5 py-1 font-pixel text-[8px] cursor-pointer ${
                      logFilter === lvl ? "tk-explore-btn" : "mc-stone-btn text-slate-200"
                    }`}
                  >
                    {lvl}
                  </button>
                ))}
              </div>

              <div className="p-4 sm:p-5 flex-1 overflow-y-auto">
                <div className="mc-slot p-3.5 space-y-2 font-terminal text-xs leading-relaxed">
                  {visible.length === 0 ? (
                    <div className="text-slate-400">No entries match filter [{logFilter}].</div>
                  ) : (
                    visible.map((e, i) => (
                      <div key={i} className={`${e.color} border-b border-[#252832] pb-1.5 last:border-b-0 break-words`}>
                        <span className="font-bold">[{e.level}]</span> {e.text}
                      </div>
                    ))
                  )}
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      <PixelGuideWidget
        defaultOpen={false}
        slides={[
          "Main Hub unlocked! Use [M] for the World Map or [1]-[6] on the bottom hotbar.",
          "Download a JSON backup snapshot before major Excel imports.",
        ]}
      />
    </GameHudShell>
  );
}
