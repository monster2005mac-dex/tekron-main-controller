import { NextResponse } from "next/server";
import { getSession, sha256Hex } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";

const TABLES = [
  "event_configs",
  "participants",
  "teams",
  "team_members",
  "event_enrollments",
  "spec_sheets",
  "matches",
  "telemetry_events",
  "rfid_tags",
  "iot_devices",
  "rfid_logs",
  "import_batches",
  "audit_logs",
] as const;

export async function GET() {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const db = getAdminSupabase();
  const payload: Record<string, unknown[]> = {};
  const rowCounts: Record<string, number> = {};

  for (const tbl of TABLES) {
    const { data, error } = await db.from(tbl).select("*");
    if (error) {
      return NextResponse.json({ error: `Failed exporting ${tbl}: ${error.message}` }, { status: 500 });
    }
    const rows = data ?? [];
    payload[tbl] = rows;
    rowCounts[tbl] = rows.length;
  }

  const bodyString = JSON.stringify({
    exported_at: new Date().toISOString(),
    version: "3.0",
    row_counts: rowCounts,
    data: payload,
  });
  const checksum = sha256Hex(bodyString);

  await db.from("backup_logs").insert({
    type: "manual",
    row_counts: rowCounts,
    sha256: checksum,
    size_bytes: Buffer.byteLength(bodyString, "utf8"),
    created_by: session.operator_name ?? "Main Admin",
  });

  return new NextResponse(bodyString, {
    status: 200,
    headers: {
      "Content-Type": "application/json",
      "Content-Disposition": `attachment; filename="tekron-backup-${new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-")}.json"`,
      "X-Backup-SHA256": checksum,
    },
  });
}
