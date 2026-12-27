// Fonction Netlify — Recrutement : lit une équipe de la Stoiximan GBL (Grèce) sur le site officiel
// esake.gr. Ce site n'a pas de robots.txt (404) et son "Όροι Χρήσης" (Terms of Use) n'interdit pas
// l'extraction automatisée — il autorise même explicitement la copie de parties du contenu pour
// usage personnel non commercial. HTML simple côté serveur, pas de rendu JavaScript nécessaire.
// Une seule page par équipe (mode=1 = effectif avec poste/taille/âge/pays, mode=2 = stats saison
// par joueur) donne tout : effectif + stats complètes (y compris contres, interceptions, pertes de
// balle, rebonds off/def — plus complet que beaucoup d'autres sources de ce projet).
// Appel : /.netlify/functions/gbl-team?id=<idteam hexadécimal>, ex. "00000001" (Panathinaikos).
// Aucune dépendance externe ; résultat mis en cache 30 minutes côté Netlify.

const ROOT = "https://www.esake.gr/el/action/EsaketeamView";
const UA = { "User-Agent": "HoopTrack/1.0 (recruitment sync)", "Accept": "text/html" };

function decodeEntities(s) {
  return String(s || "")
    .replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&nbsp;/g, " ");
}
function num(v) {
  const n = parseFloat(String(v).replace(",", ".").trim());
  return isNaN(n) ? null : n;
}
function parseDateToAge(d) {
  // Format grec attendu : "JJ-MM-AAAA"
  const m = String(d || "").match(/(\d{2})-(\d{2})-(\d{4})/);
  if (!m) return null;
  const birth = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  if (isNaN(birth.getTime())) return null;
  const diff = Date.now() - birth.getTime();
  return Math.floor(diff / (365.25 * 24 * 3600 * 1000));
}

// Page mode=1 : effectif — chaque joueur a un petit tableau "fiche" (ΟΜΑΔΑ/ΥΨΟΣ/ΘΕΣΗ/
// ΗΜ. ΓΕΝΝΗΣΗΣ/ΧΩΡΑ) ouvert par un onclick qui contient son idplayer. On lit les paires
// libellé/valeur de ce tableau plutôt que de viser des champs fixes, car l'ordre est stable
// mais plus robuste à lire ainsi.
export function parseRoster(html) {
  const out = [];
  const re = /onclick="window\.location\.href='\/el\/action\/EsakeplayerView\?idplayer=([0-9A-F]+)&mode=1';">\s*<table>([\s\S]*?)<\/table>/g;
  let m;
  while ((m = re.exec(html))) {
    const rows = [...m[2].matchAll(/<td>\s*([^<]*?)\s*<\/td>\s*<td>\s*([^<]*?)\s*<\/td>/g)];
    const info = {};
    for (const row of rows) info[decodeEntities(row[1]).trim()] = decodeEntities(row[2]).trim();
    const heightM = num((info["ΥΨΟΣ"] || "").replace(",", "."));
    out.push({
      id: m[1],
      height: heightM ? Math.round(heightM * 100) : null,
      position: info["ΘΕΣΗ"] || "",
      age: parseDateToAge(info["ΗΜ. ΓΕΝΝΗΣΗΣ"]),
      nationality: info["ΧΩΡΑ"] || "",
    });
  }
  return out;
}

// Page mode=2 : tableau de stats — lignes <tr> du <tbody>, 18 colonnes après le lien joueur :
// GP, P, PPG, 2PM-A, 3PM-A, FTM-A, REBS, D.REBS, O.REBS, AST, BLK, BLK-A, FOULS F, FOULS M, STL, TO, MPG, RANK
export function parseStatsTable(html) {
  const out = {};
  const bodyMatch = html.match(/<tbody[^>]*>([\s\S]*?)<\/tbody>/i);
  if (!bodyMatch) return out;
  for (const tr of bodyMatch[1].matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/gi)) {
    const idMatch = tr[1].match(/idplayer=([0-9A-F]+)/);
    if (!idMatch) continue;
    const nameMatch = tr[1].match(/<\/div>([^<]+)<\/a>/);
    const cells = [...tr[1].matchAll(/<td[^>]*>([\s\S]*?)<\/td>/gi)].map(c =>
      decodeEntities(c[1].replace(/<[^>]+>/g, "")).trim()
    );
    if (cells.length < 18) continue;
    const split2 = (cells[4] || "").split("-").map(s => num(s));
    const split3 = (cells[5] || "").split("-").map(s => num(s));
    const splitF = (cells[6] || "").split("-").map(s => num(s));
    out[idMatch[1]] = {
      name: nameMatch ? decodeEntities(nameMatch[1]).trim() : null,
      gp: num(cells[1]), pts: num(cells[2]),
      twoMade: split2[0], twoAtt: split2[1],
      threeMade: split3[0], threeAtt: split3[1],
      ftMade: splitF[0], ftAtt: splitF[1],
      reb: num(cells[7]), rebD: num(cells[8]), rebO: num(cells[9]),
      ast: num(cells[10]), blk: num(cells[11]), blkAgainst: num(cells[12]),
      foulsF: num(cells[13]), foulsM: num(cells[14]),
      stl: num(cells[15]), tov: num(cells[16]),
    };
  }
  return out;
}

async function fetchPage(idteam, mode) {
  const r = await fetch(`${ROOT}?idteam=${encodeURIComponent(idteam)}&mode=${mode}`, { headers: UA });
  if (!r.ok) throw new Error(`esake.gr (mode=${mode}) a répondu ${r.status}`);
  return r.text();
}

export const handler = async (event) => {
  try {
    const idteam = ((event.queryStringParameters || {}).id || "").trim();
    if (!idteam) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?id=" }) };
    const [rosterHtml, statsHtml] = await Promise.all([fetchPage(idteam, 1), fetchPage(idteam, 2)]);
    const roster = parseRoster(rosterHtml);
    const stats = parseStatsTable(statsHtml);
    const rosterById = {};
    for (const p of roster) rosterById[p.id] = p;
    // On part de la table de stats (elle contient aussi les joueurs à 0 minute) et on enrichit
    // avec le profil (poste/taille/âge/pays) trouvé dans l'effectif, quand il existe.
    const players = Object.keys(stats).map(id => {
      const s = stats[id];
      const bio = rosterById[id] || {};
      const eff =
        (s.pts || 0) + (s.reb || 0) + (s.ast || 0) + (s.stl || 0) + (s.blk || 0)
        - ((s.twoAtt || 0) - (s.twoMade || 0)) - ((s.threeAtt || 0) - (s.threeMade || 0))
        - ((s.ftAtt || 0) - (s.ftMade || 0)) - (s.tov || 0);
      return {
        id, name: s.name, position: bio.position || "", age: bio.age ?? null,
        height: bio.height ?? null, nationality: bio.nationality || "",
        stats: {
          gp: s.gp, pts: s.pts, reb: s.reb, ast: s.ast, stl: s.stl, tov: s.tov, blk: s.blk,
          twoMade: s.twoMade, twoAtt: s.twoAtt, threeMade: s.threeMade, threeAtt: s.threeAtt,
          ftMade: s.ftMade, ftAtt: s.ftAtt, eff: Math.round(eff * 10) / 10,
        },
      };
    });
    const teamNameMatch = rosterHtml.match(/<h1[^>]*>\s*([^<]+?)\s*<\/h1>/i);
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" },
      body: JSON.stringify({
        team: teamNameMatch ? decodeEntities(teamNameMatch[1]).trim() : idteam,
        idteam, fetchedAt: new Date().toISOString(), players,
      }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
