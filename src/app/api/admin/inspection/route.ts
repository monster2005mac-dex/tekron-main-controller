import { NextResponse } from "next/server";
import { getSession } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";

export async function GET() {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const db = getAdminSupabase();
  const { data, error } = await db
    .from("public_leaderboard")
    .select("enrollment_id, event_slug, team_code, team_name, checked_in, inspection, updated_at")
    .order("team_code", { ascending: true });

  if (error) return NextResponse.json({ error: error.message }, { status: 500 });
  return NextResponse.json({ enrollments: data ?? [] });
}

export async function PATCH(req: Request) {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const body = await req.json();
  const enrollmentId = String(body.enrollment_id ?? "");
  const inspection = String(body.inspection ?? "");

  if (!enrollmentId || !["pending", "passed", "failed"].includes(inspection)) {
    return NextResponse.json({ error: "Invalid enrollment_id or inspection status." }, { status: 400 });
  }

  const db = getAdminSupabase();
  const { data, error } = await db
    .from("event_enrollments")
    .update({ inspection })
    .eq("id", enrollmentId)
    .select("id, event_slug, inspection")
    .single();

  if (error) return NextResponse.json({ error: error.message }, { status: 500 });

  await db.from("audit_logs").insert({
    actor: session.operator_name ?? "Main Admin",
    action: "inspection_updated",
    entity: `event_enrollments:${enrollmentId}`,
    diff: { inspection },
  });

  return NextResponse.json({ enrollment: data });
}
