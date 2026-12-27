// Fonction Netlify — Recrutement : lit une équipe de la Liga Endesa (ACB, Espagne) sur le site
// officiel acb.com. Deux pages lues : "/plantilla" (effectif : taille, âge, poste — JSON intégré
// dans la page) et "/estadisticas" (tableau de stats saison par joueur). acb.com autorise
// explicitement les robots (robots.txt : "User-agent: * / Allow: /", avec "ClaudeBot" nommément)
// et son "Aviso Legal" ne restreint pas l'extraction automatisée.
// Particularité technique de ce site (Next.js) : le HTML servi (y compris aux robots, sans JS)
// contient les guillemets échappés par un antislash (ex. class=\"...\"), comme dans un JSON
// sérialisé — on les "déséchappe" une fois globalement avant de parser. La page "/estadisticas"
// contient aussi des tableaux "squelettes" (chargement) vides : on ne garde que celui qui contient
// vraiment des liens vers des fiches joueurs.
// Appel : /.netlify/functions/acb-team?slug=<slug-id>, ex. "real-madrid-9".
// Aucune dépendance externe ; résultat mis en cache 30 minutes côté Netlify.

const ROOT = "https://acb.com/es/liga/equipos";
const UA = { "User-Agent": "HoopTrack/1.0 (recruitment sync)", "Accept": "text/html" };

function decodeEntities(s) {
  return String(s)
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'")
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">");
}
function num(v) {
  if (v == null) return null;
  const n = parseFloat(String(v).replace("%", "").replace(",", "."));
  return isNaN(n) ? null : n;
}
function unescapeQuotes(html) { return html.replace(/\\"/g, '"'); }

// Effectif (bio) : le payload React Server Components embarque le JSON du roster en clair dans le
// HTML (id / firstInitialAndLastName / nickname / gameRole / age / nationalityCountry / height),
// avec des espacements variables entre les champs d'un joueur à l'autre — d'où les quantificateurs
// paresseux assez larges plutôt que des distances fixes.
export function parseRoster(html) {
  const out = [];
  const re = /\\*"id\\*":(\d+),\\*"firstInitialAndLastName\\*":\\*"([^"\\]*)[\s\S]{0,250}?\\*"nickname\\*":\\*"([^"\\]*)[\s\S]{0,700}?\\*"gameRole\\*":\\*"([^"\\]*)[\s\S]{0,300}?\\*"age\\*":(\d+),\\*"nationalityCountry\\*":\\*"([^"\\]*)[\s\S]{0,80}?\\*"height\\*":(\d+)/g;
  let m;
  while ((m = re.exec(html))) {
    out.push({
      id: m[1], name: decodeEntities(m[3] || m[2]).trim(), position: m[4] || "", age: Number(m[5]),
      nationality: m[6] || "", height: Number(m[7]),
    });
  }
  return out;
}

// Table de stats saison (page "/estadisticas") : cellule 0 = "<numéro> <nom>", puis dans l'ordre
// Par, MIN, 5i%, PT, [3R,3T,3%], [2R,2T,2%], [LFR,LFT,LF%], [RO,RD,RT], AS, [REC,PER], [TAPF,TAPC],
// MAT, [FALTES_COM,FALTES_REC], +/-, VAL (27 cellules au total — vérifié en direct sur une fiche
// équipe). Plusieurs <table class="...estadisticasTable..."> existent sur la page (squelettes de
// chargement vides) : on garde celle qui contient de vrais liens vers des fiches joueurs.
export function parseStatsTable(htmlRaw) {
  const html = unescapeQuotes(htmlRaw);
  const tables = [...html.matchAll(/<table class="[^"]*estadisticasTable[^"]*">([\s\S]*?)<\/table>/gi)];
  const real = tables.find(t => t[1].includes("/liga/jugadores/"));
  if (!real) return {};
  const bodyMatch = real[1].match(/<tbody[^>]*>([\s\S]*?)<\/tbody>/i);
  if (!bodyMatch) return {};
  const out = {};
  for (const tr of bodyMatch[1].matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/gi)) {
    const idMatch = tr[1].match(/\/liga\/jugadores\/[^"]*-(\d+)"/);
    if (!idMatch) continue;
    const cells = [...tr[1].matchAll(/<td[^>]*>([\s\S]*?)<\/td>/gi)].map(m => decodeEntities(m[1].replace(/<[^>]+>/g, "")).trim());
    if (cells.length < 27) continue;
    out[idMatch[1]] = {
      mj: num(cells[1]), pts: num(cells[4]),
      r3: num(cells[5]), t3: num(cells[6]),
      r2: num(cells[8]), t2: num(cells[9]),
      lfr: num(cells[11]), lft: num(cells[12]),
      ro: num(cells[14]), rd: num(cells[15]), reb: num(cells[16]),
      ast: num(cells[17]), stl: num(cells[18]), tov: num(cells[19]),
      blk: num(cells[20]), eff: num(cells[26]),
    };
  }
  return out;
}

async function fetchPage(slug, path) {
  const r = await fetch(`${ROOT}/${encodeURIComponent(slug)}/${path}`, { headers: UA });
  if (!r.ok) throw new Error(`acb.com (${path}) a répondu ${r.status}`);
  return r.text();
}

export const handler = async (event) => {
  try {
    const slug = ((event.queryStringParameters || {}).slug || "").trim();
    if (!slug) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?slug=" }) };
    const [rosterHtml, statsHtml] = await Promise.all([fetchPage(slug, "plantilla"), fetchPage(slug, "estadisticas")]);
    const roster = parseRoster(rosterHtml);
    const stats = parseStatsTable(statsHtml);
    const players = roster.map(p => ({ ...p, stats: stats[p.id] || null }));
    const teamName = (unescapeQuotes(rosterHtml).match(/<title>([^<|]*)/i) || [])[1]?.replace(/Plantilla\s*/i, "").trim() || slug;
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" },
      body: JSON.stringify({ team: teamName, slug, fetchedAt: new Date().toISOString(), players }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
