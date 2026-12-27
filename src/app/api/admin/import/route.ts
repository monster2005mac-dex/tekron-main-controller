import crypto from "node:crypto";
import { NextResponse } from "next/server";
import { getSession, sha256Hex } from "@/lib/tekron/auth";
import { getAdminSupabase } from "@/lib/tekron/supabase-server";
import { ExcelImportRowSchema, type EventSlug } from "@/lib/tekron/types";

function generateTeamCode(): string {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  let code = "TK3-";
  const bytes = crypto.randomBytes(4);
  for (let i = 0; i < 4; i++) {
    code += chars[bytes[i] % chars.length];
  }
  return code;
}

export async function POST(req: Request) {
  const session = await getSession("main");
  if (!session) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });

  const body = await req.json();
  const filename = String(body.filename ?? "import.xlsx");
  const dryRun = Boolean(body.dry_run);
  const rawRows: unknown[] = Array.isArray(body.rows) ? body.rows : [];

  if (rawRows.length === 0) {
    return NextResponse.json({ error: "No rows provided." }, { status: 400 });
  }

  const valid: Array<ReturnType<typeof ExcelImportRowSchema.parse>> = [];
  const errors: Array<{ row: number; message: string }> = [];

  rawRows.forEach((raw, idx) => {
    const parsed = ExcelImportRowSchema.safeParse(raw);
    if (!parsed.success) {
      errors.push({
        row: idx + 1,
        message: parsed.error.issues.map((i) => `${i.path.join(".")}: ${i.message}`).join("; "),
      });
    } else {
      valid.push(parsed.data);
    }
  });

  if (dryRun) {
    return NextResponse.json({
      dry_run: true,
      rows_total: rawRows.length,
      rows_valid: valid.length,
      rows_invalid: errors.length,
      errors: errors.slice(0, 50),
      preview: valid.slice(0, 10),
    });
  }

  const db = getAdminSupabase();

  // Auto pre-import backup snapshot metadata
  const [{ count: tCount }, { count: eCount }] = await Promise.all([
    db.from("teams").select("id", { count: "exact", head: true }),
    db.from("event_enrollments").select("id", { count: "exact", head: true }),
  ]);
  const snapshotMeta = { teams: tCount ?? 0, event_enrollments: eCount ?? 0, filename };
  await db.from("backup_logs").insert({
    type: "pre_import",
    row_counts: snapshotMeta,
    sha256: sha256Hex(JSON.stringify(snapshotMeta) + Date.now()),
    size_bytes: JSON.stringify(snapshotMeta).length,
    created_by: session.operator_name ?? "Main Admin",
  });

  let inserted = 0;
  let updated = 0;
  let skipped = errors.length;

  for (const row of valid) {
    try {
      // 1. Upsert participant by unique email
      const { data: existingP } = await db
        .from("participants")
        .select("id")
        .eq("email", row.leader_email)
        .maybeSingle();

      let participantId: string;
      if (existingP) {
        participantId = existingP.id;
        await db
          .from("participants")
          .update({ full_name: row.leader_name, phone: row.leader_phone, college: row.college || null })
          .eq("id", participantId);
      } else {
        const { data: createdP, error: pErr } = await db
          .from("participants")
          .insert({
            full_name: row.leader_name,
            email: row.leader_email,
            phone: row.leader_phone,
            college: row.college || null,
          })
          .select("id")
          .single();
        if (pErr || !createdP) {
          skipped++;
          errors.push({ row: 0, message: `Participant ${row.leader_email}: ${pErr?.message ?? "failed"}` });
          continue;
        }
        participantId = createdP.id;
      }

      // 2. Upsert team by team_code or (leader_id + team_name)
      const { data: existingT } = await db
        .from("teams")
        .select("id, team_code")
        .or(
          row.team_code
            ? `team_code.eq.${row.team_code}`
            : `and(leader_id.eq.${participantId},team_name.eq.${row.team_name.replace(/,/g, "")})`
        )
        .maybeSingle();

      let teamId: string;
      if (existingT) {
        teamId = existingT.id;
        await db
          .from("teams")
          .update({ team_name: row.team_name, leader_name: row.leader_name, college: row.college || null })
          .eq("id", teamId);
        updated++;
      } else {
        const code = row.team_code ?? generateTeamCode();
        const { data: createdT, error: tErr } = await db
          .from("teams")
          .insert({
            team_code: code,
            team_name: row.team_name,
            leader_name: row.leader_name,
            leader_id: participantId,
            college: row.college || null,
          })
          .select("id")
          .single();
        if (tErr || !createdT) {
          skipped++;
          errors.push({ row: 0, message: `Team ${row.team_name}: ${tErr?.message ?? "failed"}` });
          continue;
        }
        teamId = createdT.id;
        inserted++;
      }

      await db.from("team_members").upsert(
        { team_id: teamId, participant_id: participantId, role: "leader" },
        { onConflict: "team_id,participant_id" }
      );

      // 3. Upsert event enrollments
      const enrollmentRows = row.event_slugs.map((slug: EventSlug) => ({
        team_id: teamId,
        event_slug: slug,
      }));
      await db.from("event_enrollments").upsert(enrollmentRows, {
        onConflict: "team_id,event_slug",
        ignoreDuplicates: true,
      });
    } catch (e) {
      skipped++;
      errors.push({ row: 0, message: String(e) });
    }
  }

  await db.from("import_batches").insert({
    filename,
    rows_total: rawRows.length,
    rows_inserted: inserted,
    rows_updated: updated,
    rows_skipped: skipped,
    uploaded_by: session.operator_name ?? "Main Admin",
  });

  return NextResponse.json({
    dry_run: false,
    rows_total: rawRows.length,
    rows_inserted: inserted,
    rows_updated: updated,
    rows_skipped: skipped,
    errors: errors.slice(0, 50),
  });
}
