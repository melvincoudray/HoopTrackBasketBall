// Fonction Netlify — Recrutement : lit une équipe de la LKL (Lituanie) sur le site officiel
// lkl.lt. robots.txt de lkl.lt : "User-agent: * / Disallow:" (rien d'interdit) — site HTML simple,
// pas de rendu JavaScript nécessaire. Deux étapes : la page équipe donne la liste des joueurs
// (liens "/zaidejai/<slug>"), puis chaque fiche joueur donne poste, âge, taille et moyennes de
// la saison (PTS/REB/AST/EFF). Limite connue : la page équipe n'expose dans son HTML statique que
// les joueurs les plus en vue (~7 par équipe, pas l'effectif complet) — le reste de l'effectif est
// chargé par une interaction JS non reproduite ici.
// Appel : /.netlify/functions/lkl-team?slug=<slug équipe>, ex. "zalgiris".
// Aucune dépendance externe ; résultat mis en cache 30 minutes côté Netlify.

const ROOT = "https://lkl.lt";
const UA = { "User-Agent": "HoopTrack/1.0 (recruitment sync)", "Accept": "text/html" };

function decodeEntities(s) {
  return String(s)
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'")
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">");
}
function num(v) {
  if (v == null) return null;
  const n = parseFloat(String(v).replace(",", "."));
  return isNaN(n) ? null : n;
}

export function parseTeamPlayers(html) {
  const out = [];
  const seen = new Set();
  for (const m of html.matchAll(/href="https:\/\/lkl\.lt\/zaidejai\/([^"]+)"[^>]*>([^<]*)</g)) {
    const slug = m[1];
    if (seen.has(slug)) continue;
    seen.add(slug);
    out.push({ slug, name: decodeEntities(m[2]).trim().replace(/^\d+\.\s*/, "") });
  }
  return out.filter(p => p.name);
}

export function parsePlayerPage(html) {
  const position = (html.match(/font-medium opacity-60">\s*([^<]+?)\s*<\/div>/) || [])[1] || "";
  const bio = {};
  for (const m of html.matchAll(/font-medium text-sm">\s*([^<]+?)\s*<\/div>\s*<div class="font-semibold">\s*([\s\S]*?)<\/div>/g)) {
    bio[m[1].trim()] = decodeEntities(m[2].replace(/<[^>]+>/g, "")).replace(/\s+/g, " ").trim();
  }
  const ageMatch = (bio["Amžius"] || "").match(/\((\d+)\s*m\.\)/);
  const heightMatch = (bio["Ūgis"] || "").match(/(\d+)/);
  const stats = {};
  for (const m of html.matchAll(/font-semibold[^>]*>\s*([A-Za-z+\/.\-]+)\s*<\/div>\s*<div class="text-xl[^"]*font-bold text-primary">\s*([^<]+?)\s*<\/div>/g)) {
    stats[m[1]] = num(m[2]);
  }
  return {
    position, age: ageMatch ? Number(ageMatch[1]) : null, height: heightMatch ? Number(heightMatch[1]) : null,
    pts: stats.PTS ?? null, reb: stats.REB ?? null, ast: stats.AST ?? null, eff: stats.EFF ?? null,
  };
}

export const handler = async (event) => {
  try {
    const slug = ((event.queryStringParameters || {}).slug || "").trim();
    if (!slug) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?slug=" }) };
    const tres = await fetch(`${ROOT}/komandos/${encodeURIComponent(slug)}`, { headers: UA });
    if (!tres.ok) return { statusCode: 502, body: JSON.stringify({ error: "lkl.lt a répondu " + tres.status }) };
    const teamHtml = await tres.text();
    const teamName = decodeEntities((teamHtml.match(/<title>([^<|]*)/i) || [])[1] || slug).replace(/- LKL\.LT/i, "").trim();
    const roster = parseTeamPlayers(teamHtml);
    const players = await Promise.all(roster.map(async (p) => {
      try {
        const pres = await fetch(`${ROOT}/zaidejai/${encodeURIComponent(p.slug)}`, { headers: UA });
        if (!pres.ok) return { ...p, stats: null };
        const info = parsePlayerPage(await pres.text());
        return { ...p, position: info.position, age: info.age, height: info.height, stats: { pts: info.pts, reb: info.reb, ast: info.ast, eff: info.eff } };
      } catch { return { ...p, stats: null }; }
    }));
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" },
      body: JSON.stringify({ team: teamName, slug, fetchedAt: new Date().toISOString(), players }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
