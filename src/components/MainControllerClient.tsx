"use client";

import { useState, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import { PinGate } from "@/components/tekron/PinGate";
import { PixelGuideWidget } from "@/components/tekron/PixelGuideWidget";
import { TekronCard3D } from "@/components/tekron/TekronCard3D";
import { TekronCoreScene3D } from "@/components/tekron/TekronCoreScene3D";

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

export function MainControllerClient({ initialAuthenticated }: { initialAuthenticated: boolean }) {
  const [authed, setAuthed] = useState(initialAuthenticated);
  const [tab, setTab] = useState<Tab>("overview");
  const [pins, setPins] = useState<BranchPin[]>([]);
  const [enrollments, setEnrollments] = useState<Enrollment[]>([]);
  const [devices, setDevices] = useState<DeviceRow[]>([]);
  const [notice, setNotice] = useState<string | null>(null);

  // Import state
  const [importFile, setImportFile] = useState("sheet.xlsx");
  const [importRows, setImportRows] = useState<Record<string, unknown>[]>([]);
  const [importReport, setImportReport] = useState<Record<string, unknown> | null>(null);

  // Branch PIN create state
  const [opName, setOpName] = useState("");
  const [opPin, setOpPin] = useState("");
  const [opDevice, setOpDevice] = useState("");
  const [createdPinBanner, setCreatedPinBanner] = useState<{ name: string; pin: string } | null>(null);

  // Restore state
  const [restoreJson, setRestoreJson] = useState("");
  const [restoreReport, setRestoreReport] = useState<Record<string, unknown> | null>(null);

  const loadAll = useCallback(async () => {
    const [pRes, iRes, dRes] = await Promise.all([
      fetch("/api/admin/branch-pins"),
      fetch("/api/admin/inspection"),
      fetch("/api/admin/devices"),
    ]);
    if (pRes.status === 401) {
      setAuthed(false);
      return;
    }
    if (pRes.ok) setPins((await pRes.json()).pins ?? []);
    if (iRes.ok) setEnrollments((await iRes.json()).enrollments ?? []);
    if (dRes.ok) setDevices((await dRes.json()).devices ?? []);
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

  const tabs: Array<{ id: Tab; label: string }> = [
    { id: "overview", label: "Overview" },
    { id: "import", label: "Excel Import" },
    { id: "feeders", label: "Tag-Feeder PINs" },
    { id: "inspection", label: "Inspection Desk" },
    { id: "devices", label: "Live Device Map" },
    { id: "backups", label: "Backup & Restore" },
  ];

  const mapsKey = process.env.NEXT_PUBLIC_GOOGLE_MAPS_API_KEY;

  return (
    <div className="cyber-bg min-h-screen text-slate-100">
      <header className="border-b-2 border-purple-500/50 bg-[#0d0a24]/92 backdrop-blur-md px-6 py-4 flex flex-wrap items-center justify-between gap-4 sticky top-0 z-20">
        <div>
          <div className="font-terminal text-[10px] uppercase tracking-[0.22em] text-cyan-300">
            &gt; TEKRON 3.0 // SYSTEM_VERSION_3.0 &lt;
          </div>
          <h1 className="font-pixel text-base sm:text-lg text-[#f5f2ff] mt-1">
            MAIN <span className="text-[#8b5cf6]">HUB</span>
          </h1>
        </div>
        <div className="flex items-center gap-2">
          <button onClick={loadAll} className="rounded border-2 border-purple-400/60 bg-purple-950/60 px-3 py-1.5 font-pixel text-[9px] text-purple-100 hover:bg-purple-800/70 transition cursor-pointer">
            SYNC
          </button>
          <button onClick={logout} className="rounded border-2 border-slate-500/60 bg-slate-900/80 px-3 py-1.5 font-pixel text-[9px] text-slate-200 hover:bg-slate-800 transition cursor-pointer">
            LOCK
          </button>
        </div>
      </header>

      <nav className="border-b-2 border-purple-500/30 bg-[#09061a]/85 backdrop-blur px-6 flex gap-1 overflow-x-auto">
        {tabs.map((t) => (
          <button
            key={t.id}
            onClick={() => setTab(t.id)}
            className={`px-4 py-3 font-terminal text-xs uppercase tracking-[0.16em] border-b-2 transition whitespace-nowrap cursor-pointer ${
              tab === t.id ? "border-[#8b5cf6] text-cyan-300 bg-purple-950/35" : "border-transparent text-violet-300/70 hover:text-white"
            }`}
          >
            {t.label}
          </button>
        ))}
      </nav>

      <main className="mx-auto max-w-6xl p-6 pb-24 space-y-6">
        {notice && (
          <div className="rounded-lg border-2 border-cyan-400/50 bg-[#0d0a24]/92 px-4 py-2.5 font-terminal text-sm text-cyan-100 flex justify-between items-center">
            <span>&gt; {notice}</span>
            <button onClick={() => setNotice(null)} className="font-pixel text-[9px] text-cyan-300 hover:underline cursor-pointer">OK</button>
          </div>
        )}

        {tab === "overview" && (
          <div className="space-y-5 tk-perspective">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <TekronCard3D className="p-5" intensity={10}>
                <div className="font-terminal text-[10px] uppercase tracking-[0.18em] text-purple-300">ENROLLMENTS</div>
                <div className="mt-2 font-pixel text-2xl sm:text-3xl text-white tabular-nums">{String(enrollments.length).padStart(2, "0")}</div>
                <div className="mt-2 font-terminal text-xs text-violet-300/75">5 arenas synced</div>
              </TekronCard3D>
              <TekronCard3D className="p-5" intensity={10} glowColor="rgba(16,185,129,0.28)">
                <div className="font-terminal text-[10px] uppercase tracking-[0.18em] text-emerald-300">INSPECTED</div>
                <div className="mt-2 font-pixel text-2xl sm:text-3xl text-emerald-300 tabular-nums">
                  {String(enrollments.filter((e) => e.inspection === "passed").length).padStart(2, "0")}
                </div>
                <div className="mt-2 font-terminal text-xs text-violet-300/75">Gate cleared</div>
              </TekronCard3D>
              <TekronCard3D className="p-5" intensity={10} glowColor="rgba(34,211,238,0.28)">
                <div className="font-terminal text-[10px] uppercase tracking-[0.18em] text-cyan-300">FEEDER PINS</div>
                <div className="mt-2 font-pixel text-2xl sm:text-3xl text-cyan-300 tabular-nums">
                  {String(pins.filter((p) => p.active).length).padStart(2, "0")}
                </div>
                <div className="mt-2 font-terminal text-xs text-violet-300/75">Parallel desks</div>
              </TekronCard3D>
              <TekronCard3D className="p-5" intensity={10} glowColor="rgba(250,204,21,0.25)">
                <div className="font-terminal text-[10px] uppercase tracking-[0.18em] text-amber-300">IOT NODES</div>
                <div className="mt-2 font-pixel text-2xl sm:text-3xl text-amber-300 tabular-nums">{String(devices.length).padStart(2, "0")}</div>
                <div className="mt-2 font-terminal text-xs text-violet-300/75">ESP32 readers</div>
              </TekronCard3D>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-5 items-stretch">
              <TekronCard3D className="p-5 space-y-3" intensity={6}>
                <div className="font-terminal text-[11px] uppercase tracking-[0.2em] text-cyan-300 border-b border-purple-500/35 pb-2">
                  // QUICK_COMMANDS.EXE
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <button onClick={() => setTab("import")} className="tk-explore-btn rounded px-4 py-3 font-pixel text-[9px] text-center cursor-pointer">
                    IMPORT EXCEL
                  </button>
                  <button onClick={() => setTab("feeders")} className="rounded border-2 border-purple-400/70 bg-purple-950/70 px-4 py-3 font-pixel text-[9px] text-purple-100 hover:bg-purple-800/80 transition cursor-pointer">
                    + FEEDER PIN
                  </button>
                  <button onClick={() => setTab("inspection")} className="rounded border-2 border-emerald-400/60 bg-emerald-950/50 px-4 py-3 font-pixel text-[9px] text-emerald-200 hover:bg-emerald-900/60 transition cursor-pointer">
                    INSPECTION
                  </button>
                  <a href="/api/admin/backup" className="rounded border-2 border-amber-400/60 bg-amber-950/50 px-4 py-3 font-pixel text-[9px] text-amber-200 hover:bg-amber-900/60 transition text-center">
                    BACKUP JSON
                  </a>
                </div>
              </TekronCard3D>

              <TekronCard3D className="p-5 space-y-2.5" intensity={6}>
                <div className="font-terminal text-[11px] uppercase tracking-[0.2em] text-purple-300 border-b border-purple-500/35 pb-2">
                  // ARENA_BREAKDOWN.SYS
                </div>
                {["robo-soccer", "line-follower", "drone-havoc", "throttle-x", "hardware-hack"].map((slug) => {
                  const list = enrollments.filter((e) => e.event_slug === slug);
                  const passed = list.filter((e) => e.inspection === "passed").length;
                  return (
                    <div key={slug} className="flex items-center justify-between text-xs font-terminal border-b border-purple-500/15 pb-1.5">
                      <span className="uppercase text-violet-100">{slug.replace("-", " ")}</span>
                      <span className="text-cyan-300">
                        {list.length} teams &bull; <span className="text-emerald-300">{passed} passed</span>
                      </span>
                    </div>
                  );
                })}
              </TekronCard3D>

              <TekronCoreScene3D
                kind="hub"
                accentHex="#22d3ee"
                label="MAIN_CORE_ISLAND.3D"
                sublabel="DRAG TO ORBIT"
                height={220}
              />
            </div>
          </div>
        )}

        {tab === "import" && (
          <section className="rounded-xl border border-slate-800 bg-slate-900 p-6 space-y-4">
            <h2 className="text-lg font-bold">Excel / CSV Bulk Team Import</h2>
            <p className="text-sm text-slate-400">
              Expected columns: <code>team_name</code>, <code>leader_name</code>, <code>leader_email</code>, <code>leader_phone</code>, <code>event_slugs</code> (comma-separated: <code>robo-soccer,line-follower</code>), optional <code>team_code</code> &amp; <code>college</code>.
            </p>
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={(e) => e.target.files?.[0] && handleFileSelect(e.target.files[0])}
              className="block w-full text-sm text-slate-300 file:mr-4 file:rounded-lg file:border-0 file:bg-blue-600 file:px-4 file:py-2 file:text-sm file:font-semibold file:text-white hover:file:bg-blue-500"
            />
            {importRows.length > 0 && (
              <div className="flex gap-3">
                <button onClick={() => runImport(true)} className="rounded-lg border border-amber-500/40 bg-amber-500/15 px-4 py-2 text-sm font-semibold text-amber-300">
                  Dry-Run Preview ({importRows.length} rows)
                </button>
                <button onClick={() => runImport(false)} className="rounded-lg bg-emerald-600 px-4 py-2 text-sm font-semibold text-white hover:bg-emerald-500">
                  Commit Import (Auto Pre-Backup)
                </button>
              </div>
            )}
            {importReport && (
              <pre className="rounded-lg bg-slate-950 p-4 text-xs text-slate-300 overflow-x-auto">
                {JSON.stringify(importReport, null, 2)}
              </pre>
            )}
          </section>
        )}

        {tab === "feeders" && (
          <section className="rounded-xl border border-slate-800 bg-slate-900 p-6 space-y-5">
            <h2 className="text-lg font-bold">Tag-Feeder Branch Holders &amp; 6-Digit PINs</h2>
            {createdPinBanner && (
              <div className="rounded-xl border border-emerald-500/40 bg-emerald-500/10 p-4 text-sm">
                <div className="font-bold text-emerald-300">Share this 6-digit PIN once (not stored in plain text):</div>
                <div className="mt-1 font-mono text-xl text-white">
                  {createdPinBanner.name} &rarr; <span className="tracking-widest font-bold">{createdPinBanner.pin}</span>
                </div>
              </div>
            )}
            <div className="grid grid-cols-1 sm:grid-cols-4 gap-3">
              <input
                value={opName}
                onChange={(e) => setOpName(e.target.value)}
                placeholder="Holder name (e.g. Desk A - Riya)"
                className="rounded-lg border border-slate-700 bg-slate-950 px-3 py-2 text-sm"
              />
              <input
                value={opPin}
                onChange={(e) => setOpPin(e.target.value.replace(/\D/g, "").slice(0, 6))}
                placeholder="Custom 6-digit PIN (optional)"
                className="rounded-lg border border-slate-700 bg-slate-950 px-3 py-2 text-sm font-mono"
              />
              <input
                value={opDevice}
                onChange={(e) => setOpDevice(e.target.value)}
                placeholder="Desk device ID (optional)"
                className="rounded-lg border border-slate-700 bg-slate-950 px-3 py-2 text-sm font-mono"
              />
              <button onClick={handleCreatePin} className="rounded-lg bg-teal-600 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-500">
                + Add Holder PIN
              </button>
            </div>
            <div className="overflow-x-auto rounded-lg border border-slate-800">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-800/80 text-xs uppercase text-slate-400">
                  <tr>
                    <th className="px-4 py-2">Operator</th>
                    <th className="px-4 py-2">Device</th>
                    <th className="px-4 py-2">Status</th>
                    <th className="px-4 py-2">Last Used</th>
                    <th className="px-4 py-2 text-right">Action</th>
                  </tr>
                </thead>
                <tbody>
                  {pins.map((p) => (
                    <tr key={p.id} className="border-t border-slate-800">
                      <td className="px-4 py-2.5 font-medium">{p.operator_name}</td>
                      <td className="px-4 py-2.5 font-mono text-xs text-slate-400">{p.assigned_device_id ?? "—"}</td>
                      <td className="px-4 py-2.5">
                        <span className={`rounded-full px-2 py-0.5 text-xs font-semibold ${p.active ? "bg-emerald-500/15 text-emerald-400" : "bg-red-500/15 text-red-400"}`}>
                          {p.active ? "Active" : "Revoked"}
                        </span>
                      </td>
                      <td className="px-4 py-2.5 text-xs text-slate-400">{p.last_used_at ? new Date(p.last_used_at).toLocaleString() : "Never"}</td>
                      <td className="px-4 py-2.5 text-right">
                        <button
                          onClick={() => togglePin(p)}
                          className={`rounded px-3 py-1 text-xs font-semibold ${p.active ? "bg-red-600/20 text-red-300 hover:bg-red-600/30" : "bg-emerald-600/20 text-emerald-300 hover:bg-emerald-600/30"}`}
                        >
                          {p.active ? "Revoke" : "Restore"}
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {tab === "inspection" && (
          <section className="rounded-xl border border-slate-800 bg-slate-900 p-6 space-y-4">
            <h2 className="text-lg font-bold">Technical Inspection Desk</h2>
            <div className="overflow-x-auto rounded-lg border border-slate-800">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-800/80 text-xs uppercase text-slate-400">
                  <tr>
                    <th className="px-4 py-2">Team</th>
                    <th className="px-4 py-2">Event</th>
                    <th className="px-4 py-2">Inspection</th>
                    <th className="px-4 py-2 text-right">Set Status</th>
                  </tr>
                </thead>
                <tbody>
                  {enrollments.map((e) => (
                    <tr key={e.enrollment_id} className="border-t border-slate-800">
                      <td className="px-4 py-2">
                        <span className="font-semibold">{e.team_name}</span>{" "}
                        <span className="font-mono text-xs text-slate-400">{e.team_code}</span>
                      </td>
                      <td className="px-4 py-2 font-mono text-xs">{e.event_slug}</td>
                      <td className="px-4 py-2 uppercase text-xs font-bold">
                        <span className={e.inspection === "passed" ? "text-emerald-400" : e.inspection === "failed" ? "text-red-400" : "text-amber-400"}>
                          {e.inspection}
                        </span>
                      </td>
                      <td className="px-4 py-2 text-right space-x-1.5">
                        <button onClick={() => setInspection(e.enrollment_id, "passed")} className="rounded bg-emerald-600/20 px-2.5 py-1 text-xs text-emerald-300 hover:bg-emerald-600/30">Pass</button>
                        <button onClick={() => setInspection(e.enrollment_id, "failed")} className="rounded bg-red-600/20 px-2.5 py-1 text-xs text-red-300 hover:bg-red-600/30">Fail</button>
                        <button onClick={() => setInspection(e.enrollment_id, "pending")} className="rounded bg-slate-700 px-2.5 py-1 text-xs text-slate-200 hover:bg-slate-600">Pending</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {tab === "devices" && (
          <section className="rounded-xl border border-slate-800 bg-slate-900 p-6 space-y-4">
            <h2 className="text-lg font-bold">Live Device Tracker (Google Maps)</h2>
            <p className="text-sm text-slate-400">
              No GPS modules needed — click <strong>Pin My MacBook Location</strong> to save browser coordinates for any device in <code>iot_devices</code>.
            </p>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {devices.length === 0 && (
                <div className="text-sm text-slate-400">No devices seeded yet. Use <code>node tekron-infra/scripts/hash-pin.mjs device ...</code></div>
              )}
              {devices.map((d) => (
                <div key={d.device_id} className="rounded-xl border border-slate-800 bg-slate-950 p-4 space-y-2">
                  <div className="flex justify-between items-center">
                    <span className="font-mono font-bold text-white">{d.device_id}</span>
                    <span className="rounded bg-slate-800 px-2 py-0.5 text-xs text-slate-300">{d.role}</span>
                  </div>
                  <div className="text-xs text-slate-400">
                    Event: <code>{d.event_slug ?? "desk"}</code> &bull; Coords:{" "}
                    {d.lat !== null && d.lng !== null ? `${d.lat.toFixed(5)}, ${d.lng.toFixed(5)}` : "Not pinned"}
                  </div>
                  <div className="flex flex-wrap gap-2 pt-1">
                    <button onClick={() => pinMyMacBookLocation(d.device_id)} className="rounded-lg bg-blue-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-blue-500">
                      Pin My MacBook Location
                    </button>
                    {d.lat !== null && d.lng !== null && (
                      <a
                        href={`https://www.google.com/maps/dir/?api=1&destination=${d.lat},${d.lng}`}
                        target="_blank"
                        rel="noreferrer"
                        className="rounded-lg border border-slate-700 px-3 py-1.5 text-xs font-medium text-slate-200 hover:bg-slate-800"
                      >
                        Open Directions &nearr;
                      </a>
                    )}
                  </div>
                  {d.lat !== null && d.lng !== null && mapsKey && (
                    <iframe
                      title={`Map ${d.device_id}`}
                      className="mt-2 h-40 w-full rounded-lg border border-slate-800"
                      src={`https://www.google.com/maps/embed/v1/place?key=${mapsKey}&q=${d.lat},${d.lng}&zoom=18`}
                    />
                  )}
                </div>
              ))}
            </div>
          </section>
        )}

        {tab === "backups" && (
          <section className="rounded-xl border border-slate-800 bg-slate-900 p-6 space-y-5">
            <div>
              <h2 className="text-lg font-bold">Backup &amp; Disaster Recovery</h2>
              <p className="text-sm text-slate-400">One-click full JSON snapshot (checksummed, no plain-text PINs) plus verified dry-run restore.</p>
            </div>
            <a
              href="/api/admin/backup"
              className="inline-flex rounded-lg bg-blue-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-blue-500"
            >
              Download Full Backup (.json)
            </a>
            <div className="space-y-2 border-t border-slate-800 pt-4">
              <label className="text-xs font-semibold uppercase text-slate-400">Paste Backup JSON for Dry-Run / Restore</label>
              <textarea
                rows={6}
                value={restoreJson}
                onChange={(e) => setRestoreJson(e.target.value)}
                placeholder='{"exported_at": "...", "data": { ... }}'
                className="w-full rounded-lg border border-slate-700 bg-slate-950 p-3 font-mono text-xs text-slate-200"
              />
              <div className="flex gap-3">
                <button onClick={() => runRestore(true)} className="rounded-lg border border-amber-500/40 bg-amber-500/15 px-4 py-2 text-sm font-semibold text-amber-300">
                  Dry-Run Restore
                </button>
                <button onClick={() => runRestore(false)} className="rounded-lg bg-emerald-600 px-4 py-2 text-sm font-semibold text-white hover:bg-emerald-500">
                  Execute Restore
                </button>
              </div>
              {restoreReport && (
                <pre className="rounded-lg bg-slate-950 p-4 text-xs text-slate-300 overflow-x-auto">
                  {JSON.stringify(restoreReport, null, 2)}
                </pre>
              )}
            </div>
          </section>
        )}
      </main>
      <PixelGuideWidget
        slides={[
          "Main Hub unlocked! Use QUICK_COMMANDS to import Excel sheets or create Tag-Feeder PINs.",
          "Remember to download a JSON backup snapshot before major imports.",
        ]}
      />
    </div>
  );
}
