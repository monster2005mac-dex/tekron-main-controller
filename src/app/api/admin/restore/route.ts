import { NextResponse } from "next/server";
import { getSession, sha256Hex } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";

export async function POST(req: Request) {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const body = await req.json();
  const dryRun = body.dry_run !== false;
  const expectedChecksum = typeof body.expected_sha256 === "string" ? body.expected_sha256.trim() : "";
  const backupData = body.backup?.data as Record<string, unknown[]> | undefined;

  if (!backupData || typeof backupData !== "object") {
    return NextResponse.json({ error: "Invalid backup JSON format." }, { status: 400 });
  }

  const rawString = JSON.stringify(body.backup);
  const actualChecksum = sha256Hex(rawString);
  if (expectedChecksum && expectedChecksum !== actualChecksum) {
    return NextResponse.json({ error: "Checksum mismatch! Restore aborted." }, { status: 400 });
  }

  const counts: Record<string, number> = {};
  for (const [k, v] of Object.entries(backupData)) {
    counts[k] = Array.isArray(v) ? v.length : 0;
  }

  if (dryRun) {
    return NextResponse.json({
      dry_run: true,
      sha256: actualChecksum,
      row_counts: counts,
    });
  }

  const db = getAdminSupabase();
  const order = [
    "event_configs",
    "participants",
    "teams",
    "team_members",
    "event_enrollments",
    "spec_sheets",
    "matches",
  ];
  const restored: Record<string, number> = {};

  for (const tbl of order) {
    const rows = backupData[tbl];
    if (!Array.isArray(rows) || rows.length === 0) continue;
    const { error } = await db.from(tbl).upsert(rows);
    if (error) {
      return NextResponse.json({ error: `Restore failed on ${tbl}: ${error.message}` }, { status: 500 });
    }
    restored[tbl] = rows.length;
  }

  await db.from("backup_logs").insert({
    type: "pre_restore",
    row_counts: restored,
    sha256: actualChecksum,
    size_bytes: Buffer.byteLength(rawString, "utf8"),
    created_by: session.operator_name ?? "Main Admin",
  });

  return NextResponse.json({ ok: true, dry_run: false, restored });
}
