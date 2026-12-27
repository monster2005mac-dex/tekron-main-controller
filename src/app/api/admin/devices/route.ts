import { NextResponse } from "next/server";
import { getSession } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";

export async function GET() {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const db = getAdminSupabase();
  const { data, error } = await db
    .from("iot_devices")
    .select("device_id, role, event_slug, lat, lng, location_label, last_seen_at, active")
    .order("device_id", { ascending: true });

  if (error) return NextResponse.json({ error: error.message }, { status: 500 });
  return NextResponse.json({ devices: data ?? [] });
}
