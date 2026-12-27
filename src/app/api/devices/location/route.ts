import { NextResponse } from "next/server";
import { getSession } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";
import { DeviceLocationSchema } from "@/lib/tekron/types";

export async function POST(req: Request) {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const body = await req.json();
  const parsed = DeviceLocationSchema.safeParse(body);
  if (!parsed.success) {
    return NextResponse.json({ error: "Invalid device location payload." }, { status: 400 });
  }

  const db = getAdminSupabase();
  const { data, error } = await db
    .from("iot_devices")
    .update({
      lat: parsed.data.lat,
      lng: parsed.data.lng,
      location_label: parsed.data.location_label ?? null,
      last_seen_at: new Date().toISOString(),
    })
    .eq("device_id", parsed.data.device_id)
    .select("device_id, lat, lng, location_label, last_seen_at")
    .maybeSingle();

  if (error) return NextResponse.json({ error: error.message }, { status: 500 });
  if (!data) return NextResponse.json({ error: "Device not found." }, { status: 404 });
  return NextResponse.json({ device: data });
}
