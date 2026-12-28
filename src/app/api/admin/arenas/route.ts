import { NextResponse } from "next/server";
import { getSession } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";
import { EVENT_SLUGS } from "@/lib/tekron/types";

const SESSION_WINDOW_MS = 12 * 60 * 60 * 1000; // matches 12h cookie TTL

export async function GET() {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const db = getAdminSupabase();
  const since = new Date(Date.now() - SESSION_WINDOW_MS).toISOString();

  const [{ data: logins }, { data: logouts }] = await Promise.all([
    db
      .from("pin_attempts")
      .select("scope_key, attempted_at")
      .eq("success", true)
      .gte("attempted_at", since)
      .order("attempted_at", { ascending: false })
      .limit(500),
    db
      .from("audit_logs")
      .select("entity, created_at")
      .eq("action", "arena_logout")
      .gte("created_at", since)
      .order("created_at", { ascending: false })
      .limit(200),
  ]);

  const lastLogin = new Map<string, string>();
  for (const row of logins ?? []) {
    const slug = String(row.scope_key ?? "").split(":")[0];
    if (EVENT_SLUGS.includes(slug as (typeof EVENT_SLUGS)[number]) && !lastLogin.has(slug)) {
      lastLogin.set(slug, row.attempted_at);
    }
  }

  const lastLogout = new Map<string, string>();
  for (const row of logouts ?? []) {
    const slug = String(row.entity ?? "").replace("arena:", "");
    if (EVENT_SLUGS.includes(slug as (typeof EVENT_SLUGS)[number]) && !lastLogout.has(slug)) {
      lastLogout.set(slug, row.created_at);
    }
  }

  const arenas = EVENT_SLUGS.map((slug) => {
    const loginAt = lastLogin.get(slug) ?? null;
    const logoutAt = lastLogout.get(slug) ?? null;
    const active = Boolean(loginAt && (!logoutAt || new Date(loginAt) > new Date(logoutAt)));
    return { slug, active, last_login_at: loginAt, last_logout_at: logoutAt };
  });

  return NextResponse.json({ arenas });
}
