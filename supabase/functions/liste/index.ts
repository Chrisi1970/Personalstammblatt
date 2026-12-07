import "jsr:@supabase/functions-js/edge-runtime.d.ts";
import { createClient } from "jsr:@supabase/supabase-js@2";
import ExcelJS from "npm:exceljs@4.4.0";
import { bauen } from "./bauen.js";

// Liefert die aktuelle Excel-Liste aller Personalstammblaetter.
// Der Browser fragt nach einem Passwort (Benutzername beliebig).
const SCHLUESSEL = "HIER_SCHLUESSEL_EINSETZEN"; // echter Wert nur in Supabase
const PASSWORT = "HIER_PASSWORT_EINSETZEN"; // echter Wert nur in Supabase

async function token(p: string) {
  const key = await crypto.subtle.importKey("raw", new TextEncoder().encode(SCHLUESSEL), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  const sig = new Uint8Array(await crypto.subtle.sign("HMAC", key, new TextEncoder().encode("datei:" + p)));
  return [...sig].map(b => b.toString(16).padStart(2, "0")).join("").slice(0, 40);
}
const nein = () => new Response("Bitte Passwort eingeben.", { status: 401, headers: { "WWW-Authenticate": 'Basic realm="AAAB Personalstammblaetter", charset="UTF-8"', "Content-Type": "text/plain; charset=utf-8" } });

Deno.serve(async (req: Request) => {
  const auth = req.headers.get("authorization") ?? "";
  let pw = "";
  if (auth.startsWith("Basic ")) { try { const s = new TextDecoder().decode(Uint8Array.from(atob(auth.slice(6)), c => c.charCodeAt(0))); pw = s.slice(s.indexOf(":") + 1); } catch { /* */ } }
  if (pw !== PASSWORT) return nein();
  const sb = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);
  const { data, error } = await sb.from("einsendungen").select("eingegangen_am, vorname, nachname, eintritt, sprache, offene_punkte, dateien, angaben").order("eingegangen_am", { ascending: false });
  if (error) return new Response("Fehler beim Lesen: " + error.message, { status: 500 });
  const basis = Deno.env.get("SUPABASE_URL") + "/functions/v1/foto?p=";
  const { buffer } = await bauen(ExcelJS, data ?? [], async (p: string) => basis + encodeURIComponent(p) + "&t=" + await token(p), new Date().toISOString());
  const heute = new Intl.DateTimeFormat("sv-SE", { timeZone: "Europe/Zurich" }).format(new Date());
  return new Response(buffer, { headers: {
    "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "Content-Disposition": `attachment; filename="AAAB_Personalstammblaetter_${heute}.xlsx"`,
    "Cache-Control": "no-store" } });
});
