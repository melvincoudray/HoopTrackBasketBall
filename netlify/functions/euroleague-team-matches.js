// Fonction Netlify — Chantier "2e compétition (coupe d'Europe)" : équivalent EuroLeague de
// lnb-team-matches.js (modes livegames/live), pour qu'une équipe ayant l'EuroLeague comme
// 2e compétition profite du MÊME moteur d'analyse déjà construit pour la NM1/LNB
// (lsAnalyzeGame/lsAggregate côté app : fatigue, rotations, 5 majeurs, zones de tir), sans aucun
// changement à ce moteur.
//
// Source : l'ancienne API publique "live stats" d'EuroLeague (live.euroleague.net et
// api-live.euroleague.net), toujours en service, sans authentification, déjà utilisée par de
// nombreux sites de stats tiers. Confirmée en direct le 27/12/2026 :
//  - api-live.euroleague.net/v1/results?seasonCode=E2026  -> calendrier + scores de TOUTE la saison
//    (XML), avec <gamenumber> = "gamecode" des 2 endpoints suivants.
//  - live.euroleague.net/api/Boxscore?gamecode=<n>&seasoncode=E2026 -> feuille de match complète
//    (totaux équipe + chaque joueur, JSON).
//  - live.euroleague.net/api/PlayByPlay?gamecode=<n>&seasoncode=E2026 -> play-by-play minute par
//    minute (JSON), avec les remplacements (IN/OUT).
//  - live.euroleague.net/api/Points?gamecode=<n>&seasoncode=E2026 -> position des tirs (JSON),
//    MAIS dans un système de coordonnées différent de celui de la LNB/FFBB (pas 0-100%) : la
//    conversion exacte n'a pas été vérifiée, donc les tirs ("shots") sont volontairement laissés
//    vides ici plutôt que d'afficher une carte de tir fausse — à faire plus tard si Melvin en a
//    besoin (zones de tir EuroLeague).
// "E"+année = EuroLeague, "U"+année = EuroCup (ex. E2026 pour la saison 2026-27 en cours).
//
// mode=livegames&name=<nom du club> : matchs joués de ce club cette saison, même contrat de
// sortie que livestats.js?team= -> { games: [{ live:<gamecode>, home, away, dm:"JJ/MM" }] }.
// mode=live&live=<gamecode> : feuille de match + play-by-play, même contrat que livestats.js?live=
// -> { teams:{1,2}, ev, shots }.

const UA = { "User-Agent": "HoopTrack/1.0 (euroleague sync)" };
const norm = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");

function seasonCodeFor(comp, year) { return (comp === "eurocup" ? "U" : "E") + year; }

async function fetchResults(seasonCode) {
  const r = await fetch(`https://api-live.euroleague.net/v1/results?seasonCode=${encodeURIComponent(seasonCode)}`, { headers: UA });
  if (!r.ok) throw new Error("EuroLeague results a répondu " + r.status);
  const xml = await r.text();
  const games = [];
  const re = /<game>([\s\S]*?)<\/game>/g;
  let m;
  while ((m = re.exec(xml))) {
    const g = m[1];
    const get = tag => (g.match(new RegExp(`<${tag}>([^<]*)</${tag}>`)) || [])[1];
    const played = get("played") === "true";
    const gamenumber = get("gamenumber");
    const date = get("date"); // "Sep 29, 2026"
    let dm = null;
    const dd = date && new Date(date);
    if (dd && !isNaN(dd)) dm = String(dd.getDate()).padStart(2, "0") + "/" + String(dd.getMonth() + 1).padStart(2, "0");
    games.push({ gamenumber, played, dm, home: get("hometeam"), homecode: get("homecode"), homescore: Number(get("homescore")) || null, away: get("awayteam"), awaycode: get("awaycode"), awayscore: Number(get("awayscore")) || null });
  }
  return games;
}

async function fetchBoxscore(gamecode, seasonCode) {
  const r = await fetch(`https://live.euroleague.net/api/Boxscore?gamecode=${encodeURIComponent(gamecode)}&seasoncode=${encodeURIComponent(seasonCode)}`, { headers: UA });
  if (!r.ok) throw new Error("EuroLeague Boxscore a répondu " + r.status);
  return r.json();
}
async function fetchPbp(gamecode, seasonCode) {
  const r = await fetch(`https://live.euroleague.net/api/PlayByPlay?gamecode=${encodeURIComponent(gamecode)}&seasoncode=${encodeURIComponent(seasonCode)}`, { headers: UA });
  if (!r.ok) throw new Error("EuroLeague PlayByPlay a répondu " + r.status);
  return r.json();
}

// Transforme Boxscore+PlayByPlay dans le format EXACT attendu par lsAnalyzeGame/lsAggregate côté
// app (voir livestats.js pour le contrat de référence) : { teams:{1:{name,score,starters,names},
// 2:{...}}, ev:[[t,an,tno,shirt,type,sub,s1,s2,prev]], shots:[] }. CodeTeamA -> tno 1, CodeTeamB
// -> tno 2 (arbitraire ; lsTeamSide retrouve "notre" côté par le NOM, pas par ce numéro).
const PLAYTYPE_MAP = { "2FGM": "2pt", "2FGA": "2pt", "3FGM": "3pt", "3FGA": "3pt", FTM: "freethrow", FTA: "freethrow", O: "rebound", D: "rebound", TO: "turnover", AS: "assist", IN: "substitution", OUT: "substitution" };
function toLivestatsShape(box, pbp) {
  const codeA = String(pbp.CodeTeamA || "").trim(), codeB = String(pbp.CodeTeamB || "").trim();
  const teams = {};
  (box.Stats || []).forEach(teamBlock => {
    const code = (teamBlock.PlayersStats[0] || {}).Team;
    const tno = code === codeA ? 1 : code === codeB ? 2 : null;
    if (!tno) return;
    const starters = [], names = {};
    teamBlock.PlayersStats.forEach(p => { const d = String(p.Dorsal || "").trim(); if (!d) return; names[d] = p.Player; if (p.IsStarter) starters.push(d); });
    teams[tno] = { name: teamBlock.Team, starters, names };
  });
  // Score final : reconstruit en suivant POINTS_A/POINTS_B du play-by-play (cumulatif, voir plus
  // bas) plutôt que recalculé depuis ByQuarter — plus simple et à la fois source de vérité pour
  // les scores affichés DANS le play-by-play (s1/s2 de chaque événement).
  const quarters = ["FirstQuarter", "SecondQuarter", "ThirdQuarter", "ForthQuarter", "ExtraTime"];
  const allEvents = [];
  quarters.forEach((key, qi) => (pbp[key] || []).forEach(e => allEvents.push({ ...e, __period: qi + 1 })));

  let s1 = 0, s2 = 0;
  const lastMadeShotAn = {};
  const ev = [];
  allEvents.forEach((e, an) => {
    const code = String(e.CODETEAM || "").trim();
    const tno = code === codeA ? 1 : code === codeB ? 2 : 0;
    const mm = /^(\d+):(\d+)$/.exec(e.MARKERTIME || "");
    const rem = mm ? Number(mm[1]) * 60 + Number(mm[2]) : 0;
    const period = e.__period;
    const t = period <= 4 ? (period - 1) * 600 + (600 - rem) : 2400 + (period - 5) * 300 + (300 - rem);
    if (e.POINTS_A != null) s1 = e.POINTS_A;
    if (e.POINTS_B != null) s2 = e.POINTS_B;
    const type = PLAYTYPE_MAP[String(e.PLAYTYPE || "").trim()] || String(e.PLAYTYPE || "").toLowerCase();
    const sub = e.PLAYTYPE === "O" ? "offensive" : e.PLAYTYPE === "D" ? "defensive" : e.PLAYTYPE === "IN" ? "in" : e.PLAYTYPE === "OUT" ? "out" : "";
    let prev = 0;
    if (type === "2pt" || type === "3pt") {
      if (/FGM$/.test(String(e.PLAYTYPE || "").trim())) lastMadeShotAn[tno] = an;
    } else if (type === "assist") {
      prev = lastMadeShotAn[tno] ?? 0;
    }
    ev.push([t, an, tno, String(e.DORSAL || "").trim(), type, sub, s1, s2, prev]);
  });
  ev.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  if (teams[1]) teams[1].score = s1;
  if (teams[2]) teams[2].score = s2;
  // Positions de tir (shot chart) : volontairement vide pour l'instant, voir l'en-tête du fichier
  // (système de coordonnées EuroLeague pas encore converti vers le format 0-100% attendu).
  return { teams, ev, shots: [] };
}

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};
    const mode = (qs.mode || "livegames").trim();
    const comp = (qs.comp || "euroleague").trim();
    const year = (qs.year || "2026").trim();
    const seasonCode = seasonCodeFor(comp, year);

    if (mode === "live") {
      const gamecode = (qs.live || "").trim();
      if (!gamecode) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?live=<gamecode>" }) };
      const [box, pbp] = await Promise.all([fetchBoxscore(gamecode, seasonCode), fetchPbp(gamecode, seasonCode)]);
      const shaped = toLivestatsShape(box, pbp);
      return { statusCode: 200, headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=1800, s-maxage=3600" }, body: JSON.stringify(shaped) };
    }

    // mode=livegames (par défaut)
    const name = (qs.name || "").trim();
    if (!name) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?name=<club>" }) };
    const target = norm(name);
    const all = await fetchResults(seasonCode);
    const games = all.filter(g => g.played && (norm(g.home).includes(target) || target.includes(norm(g.home)) || norm(g.away).includes(target) || target.includes(norm(g.away))))
      .map(g => ({ live: g.gamenumber, home: g.home, away: g.away, dm: g.dm }));
    return { statusCode: 200, headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" }, body: JSON.stringify({ games }) };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
