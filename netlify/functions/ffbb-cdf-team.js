// Fonction Netlify — Recrutement : lit une fiche équipe sur le site officiel FFBB de la Coupe de
// France (coupedefrance.ffbb.com), qui expose aussi, pour chaque club, sa composition d'effectif
// (taille/poste/naissance/photo) et un tableau "Statistiques en <division>" par joueur — valable
// pour la NM1 mais aussi pour la Betclic Elite et l'Elite 2 (même gabarit de site que nm1.ffbb.com).
// Appel : /.netlify/functions/ffbb-cdf-team?slug=<id-slug>&division=<Betclic Elite|Elite 2|...>
// slug = l'identifiant d'équipe tel qu'il apparaît dans l'URL FFBB, ex. "1-ldlc-asvel".
// Aucune dépendance externe ; résultat mis en cache 30 minutes côté Netlify.

const ROOT = "https://coupedefrance.ffbb.com/masculin";
const UA = { "User-Agent": "HoopTrack/1.0 (recruitment sync)", "Accept": "text/html" };

function decodeEntities(s) {
  return String(s)
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'")
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCharCode(parseInt(n, 16)));
}
function cellText(html) {
  return decodeEntities(String(html).replace(/<[^>]*>/g, " ")).replace(/\s+/g, " ").trim();
}
function num(v) {
  const n = parseFloat(String(v).replace(",", "."));
  return isNaN(n) ? null : n;
}
function pair(v) {
  const [a, b] = String(v).split("-");
  return [num(a), num(b)];
}

// Effectif (bio) : même gabarit que ffbb-nm1-roster.js (classe "team__roster" / "team-entry__roster").
export function parseRoster(html) {
  const sec = html.split('class="team__roster"')[1];
  if (!sec) return [];
  const items = sec.split(/<li[^>]*team-entry__roster/).slice(1);
  const seen = new Set();
  const out = [];
  for (const it of items) {
    const hm0 = it.match(/href="[^"]*\/joueur\/((\d+)-[^"\/?#]*)"/);
    const href = hm0 ? hm0[2] : "";
    if (!href || seen.has(href)) continue;
    seen.add(href);
    const name = decodeEntities((it.match(/<h3[^>]*>([\s\S]*?)<\/h3>/) || [])[1] || "").replace(/\s+/g, " ").trim();
    const hm = it.match(/<p>\s*(\d)m(\d{2})\s*<\/p>/);
    const height = hm ? String(Number(hm[1]) * 100 + Number(hm[2])) : "";
    const position = (it.match(/Poste\s*:\s*([\d-]+)/i) || [])[1] || "";
    const birth = (it.match(/<p>\s*(\d{2}\/\d{2}\/\d{2,4})\s*<\/p>/) || [])[1] || "";
    const photoUrl = (it.match(/<img[^>]*src="([^"]+)"/) || [])[1] || "";
    if (name) out.push({ ffbbId: href, name, height, position, birth, photoUrl });
  }
  return out;
}

// Table "Statistiques en <division>" : colonnes Joueurs, MJ, Min, Pts, Reb, Pds, 2R-2T, 3R-3T, T%,
// LFR-LFT, LF%, RO, RD, IN, BP, CT, +/-, EVAL (recherchée par le titre exact de la section).
export function parseDivisionStats(html, divisionLabel) {
  const marker = "Statistiques en " + divisionLabel;
  const idx = html.indexOf(marker);
  if (idx === -1) return {};
  const rest = html.slice(idx);
  const tableMatch = rest.match(/<table[^>]*>([\s\S]*?)<\/table>/i);
  if (!tableMatch) return {};
  const bodyHtml = (tableMatch[1].match(/<tbody[^>]*>([\s\S]*?)<\/tbody>/i) || [null, tableMatch[1]])[1];
  const out = {};
  for (const tr of bodyHtml.matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/gi)) {
    const cells = [...tr[1].matchAll(/<td[^>]*>([\s\S]*?)<\/td>/gi)].map(m => cellText(m[1]));
    if (cells.length < 18) continue;
    const hrefMatch = tr[1].match(/href="[^"]*\/joueur\/((\d+)-[^"\/?#]*)"/);
    const id = hrefMatch ? hrefMatch[2] : null;
    if (!id) continue;
    const [r2, t2] = pair(cells[6]), [r3, t3] = pair(cells[7]), [lfr, lft] = pair(cells[9]);
    out[id] = {
      mj: num(cells[1]), min: num(cells[2]), pts: num(cells[3]), reb: num(cells[4]), ast: num(cells[5]),
      r2, t2, r3, t3, lfr, lft, ro: num(cells[11]), rd: num(cells[12]), stl: num(cells[13]),
      tov: num(cells[14]), blk: num(cells[15]), eff: num(cells[17]),
    };
  }
  return out;
}

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};
    const slug = (qs.slug || "").trim();
    const division = (qs.division || "Betclic Elite").trim();
    if (!slug) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?slug=" }) };
    const res = await fetch(`${ROOT}/equipe/${encodeURIComponent(slug)}`, { headers: UA });
    if (!res.ok) return { statusCode: 502, body: JSON.stringify({ error: "FFBB site answered " + res.status }) };
    const html = await res.text();
    const roster = parseRoster(html);
    const stats = parseDivisionStats(html, division);
    const players = roster.map(p => ({ ...p, stats: stats[p.ffbbId] || null }));
    const teamName = decodeEntities((html.match(/<h1[^>]*>([\s\S]*?)<\/h1>/i) || [])[1] || slug).replace(/\s+/g, " ").trim();
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" },
      body: JSON.stringify({ team: teamName, slug, division, fetchedAt: new Date().toISOString(), players }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
