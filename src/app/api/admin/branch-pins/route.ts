import crypto from "node:crypto";
import { NextResponse } from "next/server";
import { getSession, hashPin } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";
import { BranchPinCreateSchema } from "@/lib/tekron/types";

export async function GET() {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const db = getAdminSupabase();
  const { data, error } = await db
    .from("branch_pins")
    .select("id, operator_name, assigned_device_id, active, last_used_at, revoked_at, created_at")
    .order("created_at", { ascending: false });

  if (error) return NextResponse.json({ error: error.message }, { status: 500 });
  return NextResponse.json({ pins: data ?? [] });
}

export async function POST(req: Request) {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const body = await req.json();
  const parsed = BranchPinCreateSchema.safeParse(body);
  if (!parsed.success) {
    return NextResponse.json({ error: parsed.error.issues[0]?.message ?? "Invalid input" }, { status: 400 });
  }

  const plainPin =
    parsed.data.pin ?? String(crypto.randomInt(100000, 999999));
  const pinHash = hashPin(plainPin);

  const db = getAdminSupabase();
  const { data, error } = await db
    .from("branch_pins")
    .insert({
      operator_name: parsed.data.operator_name,
      pin_hash: pinHash,
      assigned_device_id: parsed.data.assigned_device_id ?? null,
      active: true,
    })
    .select("id, operator_name, assigned_device_id, active, created_at")
    .single();

  if (error) {
    return NextResponse.json({ error: error.message }, { status: 409 });
  }

  await db.from("audit_logs").insert({
    actor: session.operator_name ?? "Main Admin",
    action: "branch_pin_created",
    entity: `branch_pins:${data.id}`,
    diff: { operator_name: data.operator_name },
  });

  // Return plain-text PIN ONCE so the admin can hand it to the volunteer.
  return NextResponse.json({ pin_record: data, plain_pin: plainPin }, { status: 201 });
}
