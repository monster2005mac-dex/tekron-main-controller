import { NextResponse } from "next/server";
import { getSession } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";

export async function PATCH(
  req: Request,
  context: { params: Promise<{ id: string }> }
) {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const { id } = await context.params;
  const body = await req.json();
  const active = Boolean(body.active);

  const db = getAdminSupabase();
  const { data, error } = await db
    .from("branch_pins")
    .update({
      active,
      revoked_at: active ? null : new Date().toISOString(),
    })
    .eq("id", id)
    .select("id, operator_name, active, revoked_at")
    .single();

  if (error) return NextResponse.json({ error: error.message }, { status: 500 });

  await db.from("audit_logs").insert({
    actor: session.operator_name ?? "Main Admin",
    action: active ? "branch_pin_restored" : "branch_pin_revoked",
    entity: `branch_pins:${id}`,
    diff: { operator_name: data.operator_name, active },
  });

  return NextResponse.json({ pin_record: data });
}
