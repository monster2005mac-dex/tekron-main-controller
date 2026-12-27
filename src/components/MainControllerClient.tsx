"use client";

import { useState, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import { PinGate } from "@/components/tekron/PinGate";
import { CyberHero3D } from "@/components/tekron/CyberHero3D";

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
      <header className="border-b border-cyan-500/20 bg-slate-950/75 backdrop-blur-md px-6 py-4 flex flex-wrap items-center justify-between gap-4 sticky top-0 z-20">
        <div>
          <div className="font-mono text-[10px] font-bold uppercase tracking-[0.2em] text-cyan-400">
            TEKRON 3.0 &bull; 6TH SITE &bull; ADMIN COMMAND
          </div>
          <h1 className="text-xl font-black tracking-tight text-white">Main Hub &amp; Controller</h1>
        </div>
        <div className="flex items-center gap-2">
          <button onClick={loadAll} className="rounded-lg border border-cyan-500/30 bg-cyan-500/10 px-3 py-1.5 font-mono text-xs font-bold text-cyan-300 hover:bg-cyan-500/20 transition">
            SYNC
          </button>
          <button onClick={logout} className="rounded-lg border border-slate-700 bg-slate-900 px-3 py-1.5 font-mono text-xs font-bold text-slate-300 hover:bg-slate-800 transition">
            LOCK
          </button>
        </div>
      </header>

      <nav className="border-b border-slate-800/80 bg-slate-900/50 backdrop-blur px-6 flex gap-1 overflow-x-auto">
        {tabs.map((t) => (
          <button
            key={t.id}
            onClick={() => setTab(t.id)}
            className={`px-4 py-3 font-mono text-xs font-bold uppercase tracking-wider border-b-2 transition whitespace-nowrap ${
              tab === t.id ? "border-cyan-400 text-cyan-300" : "border-transparent text-slate-400 hover:text-slate-200"
            }`}
          >
            {t.label}
          </button>
        ))}
      </nav>

      <main className="mx-auto max-w-6xl p-6 space-y-6">
        {notice && (
          <div className="rounded-lg border border-cyan-500/40 bg-cyan-500/10 px-4 py-2.5 text-sm text-cyan-100 flex justify-between items-center">
            <span>{notice}</span>
            <button onClick={() => setNotice(null)} className="font-mono text-xs text-cyan-300 hover:underline">DISMISS</button>
          </div>
        )}

        {tab === "overview" && (
          <div className="grid grid-cols-1 lg:grid-cols-5 gap-5 items-stretch">
            <div className="lg:col-span-3 grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div className="cyber-card p-5">
                <div className="font-mono text-[10px] uppercase tracking-[0.18em] text-slate-400">Enrollments</div>
                <div className="mt-2 text-4xl font-black font-mono text-white tabular-nums">{enrollments.length}</div>
                <div className="mt-2 text-xs text-slate-400">Synced across 5 arenas</div>
              </div>
              <div className="cyber-card p-5">
                <div className="font-mono text-[10px] uppercase tracking-[0.18em] text-slate-400">Inspection Passed</div>
                <div className="mt-2 text-4xl font-black font-mono text-emerald-400 tabular-nums">
                  {enrollments.filter((e) => e.inspection === "passed").length}
                </div>
                <div className="mt-2 text-xs text-slate-400">Cleared for gate entry</div>
              </div>
              <div className="cyber-card p-5">
                <div className="font-mono text-[10px] uppercase tracking-[0.18em] text-slate-400">Active Feeder PINs</div>
                <div className="mt-2 text-4xl font-black font-mono text-teal-300 tabular-nums">
                  {pins.filter((p) => p.active).length}
                </div>
                <div className="mt-2 text-xs text-slate-400">Parallel tag desks online</div>
              </div>
              <div className="cyber-card p-5">
                <div className="font-mono text-[10px] uppercase tracking-[0.18em] text-slate-400">IoT Nodes</div>
                <div className="mt-2 text-4xl font-black font-mono text-cyan-300 tabular-nums">{devices.length}</div>
                <div className="mt-2 text-xs text-slate-400">ESP32 readers &amp; sensors</div>
              </div>
            </div>
            <div className="lg:col-span-2">
              <CyberHero3D
                kind="core"
                accent="#00f0ff"
                secondary="#8b5cf6"
                label="COMMAND CORE • 3D"
                sublabel="ALL 8 NODES SYNCHRONIZED"
                height={215}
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
    </div>
  );
}
