// Fonction Netlify — Scouting (chantier "généralisation NM1" pour Betclic ÉLITE / Élite 2) :
// calcule les stats SAISON d'une équipe au même niveau de détail que la NM1 (mêmes colonnes que
// le fichier "Classic" lu par parseClassicScoutingFile côté app : PTS, 2R/2T, 3R/3T, LFR/LFT,
// RO/RD, PD (passes décisives), BP (ballons perdus), IN (interceptions), CT (contres), + points
// encaissés pour le DRTG), en additionnant les feuilles de match réelles de tous les matchs joués
// par l'équipe cette saison.
//
// Deux sources différentes, chacune confirmée par inspection directe du site lnb.fr :
// 1) api-prod.lnb.fr (API officielle LNB, jeton public via lnb.fr/api/token) : liste des clubs
//    (competition/getCompetitionTeams), effectif (teams/getRoster), et le lien numérique
//    team_external_id <-> team_id (UUID Sportradar) via teams/getOverview (section "standing").
// 2) embed-api.eui.connect.sportradar.com (widget "Match Center" intégré par lnb.fr — PAS une
//    API LNB, c'est Sportradar/EUI qui fournit à lnb.fr tout le détail match par match : feuille
//    de match classique, play-by-play avec positions de tir, remplacements). Endpoint PUBLIC,
//    aucun jeton requis : /v1/embed/12/fixture_detail?state=<fixe>&fixtureId=<GUID du match>.
//    Le paramètre "state" est un identifiant d'ONGLET du widget (fixe, indépendant du match —
//    vérifié sur 2 matchs différents) : "statistics" = feuille de match classique (celui utilisé
//    ici), "pbp" = play-by-play minute par minute + positions de tir (voir lnb-match-pbp.js).
//
// Pour retrouver la liste des matchs joués par une équipe (pas d'endpoint "calendrier équipe"
// trouvé qui fonctionne), on part du journal match par match de chaque joueur de l'effectif
// (person/getPersonSeasonAll -> general_game_log, qui donne le vrai match_id/fixtureId Sportradar)
// et on fait l'union : un match où au moins un joueur de l'effectif actuel a joué est retenu.
// Chaque match n'est récupéré qu'UNE fois (cache en mémoire le temps de la requête) même s'il
// apparaît dans le journal de plusieurs joueurs.

const UA = { "User-Agent": "HoopTrack/1.0 (scouting sync)" };
const STATISTICS_STATE = "eJwVjLsNAkEMBVs5OcaSzdqcTQEUQAf7lU66iN0IRO_gcOaN3gcm3DdoIzFlUlTODZkHYWnmWPekSta5k8NlgzPi8cLHM-gdNFdex1xHnaFGqNrcutwEs0qKN0ZPxZB8mGi5_meB7w-KAB85";
// Onglet "Play By Play" du même widget (voir en-tête du fichier) — minute par minute, avec les
// remplacements ("substitution", subType in/out) et les positions de tir (x/y). Utilisé ici
// seulement pour les changements (même logique que substitutionStats de ffbb-nm1-matches.js —
// voir computeLivestatStats côté app) ; les positions de tir sont pour lnb-match-pbp.js (feuilles
// de match détaillées, pas encore construit).
const PBP_STATE = "eJwVjMENwzAIAFexeBcJaqOYDNABsgE24ZWH1f5aZfeK3510uh98YC_gUZmMBIXNkTkIh3fFuVUR6iefpPAocGUcb3wdad-0NVZyJE_3ajINTVrNDePYXJE0epPxdO0N7j-LSBzd";

async function getToken() {
  const r = await fetch("https://lnb.fr/api/token", { headers: UA });
  if (!r.ok) throw new Error("lnb.fr/api/token a répondu " + r.status);
  const j = await r.json();
  if (!j.token) throw new Error("lnb.fr/api/token sans champ token");
  return j.token;
}
function authHeaders(token) { return { ...UA, Authorization: `Bearer ${token}`, "Content-Type": "application/json" }; }

async function fetchRoster(token, teamId) {
  const r = await fetch(`https://api-prod.lnb.fr/teams/getRoster?team_external_id=${encodeURIComponent(teamId)}`, { headers: authHeaders(token) });
  if (!r.ok) throw new Error("teams/getRoster a répondu " + r.status);
  return (await r.json()).data || [];
}

// Sportradar team_id (UUID) <-> LNB team_external_id (numérique), via la section "standing" de
// teams/getOverview — qui liste TOUTES les équipes de la compétition avec les deux identifiants.
async function fetchTeamIdMap(token, teamExternalId, competitionId) {
  const r = await fetch(`https://api-prod.lnb.fr/teams/getOverview?team_external_id=${teamExternalId}&competition_external_id=${competitionId}`, { headers: authHeaders(token) });
  if (!r.ok) throw new Error("teams/getOverview a répondu " + r.status);
  const data = (await r.json()).data || [];
  const standing = (data.find(s => s.type === "standing") || {}).data || [];
  const map = {};
  standing.forEach(t => { if (t.team_id && t.team_external_id) map[t.team_external_id] = t.team_id; });
  return map;
}

async function fetchPlayerGameLog(token, personId, competitionId, teamId, year) {
  const r = await fetch("https://api-prod.lnb.fr/person/getPersonSeasonAll", {
    method: "POST", headers: authHeaders(token),
    body: JSON.stringify({ person_external_id: personId, competition_external_id: Number(competitionId), team_external_id: Number(teamId), year: Number(year) }),
  });
  if (!r.ok) return [];
  const j = await r.json();
  return (j.data && j.data.general_game_log) || [];
}

async function fetchBoxscore(fixtureId) {
  const url = `https://embed-api.eui.connect.sportradar.com/v1/embed/12/fixture_detail?state=${STATISTICS_STATE}&fixtureId=${encodeURIComponent(fixtureId)}`;
  const r = await fetch(url, { headers: UA });
  if (!r.ok) throw new Error("Sportradar embed a répondu " + r.status + " pour " + fixtureId);
  return r.json();
}
async function fetchPbp(fixtureId) {
  const url = `https://embed-api.eui.connect.sportradar.com/v1/embed/12/fixture_detail?state=${PBP_STATE}&fixtureId=${encodeURIComponent(fixtureId)}`;
  const r = await fetch(url, { headers: UA });
  if (!r.ok) throw new Error("Sportradar embed (pbp) a répondu " + r.status + " pour " + fixtureId);
  return r.json();
}

// Changements de CE match pour NOTRE équipe (ourSportradarId) : un "changement" = tous les
// joueurs sortis au même moment (même période + même temps de jeu) ; sa taille = nombre de
// joueurs sortis simultanément. Mêmes définitions que substitutionStats de ffbb-nm1-matches.js —
// seule différence : "clock" (ISO "PT8M9S") sert de clé au lieu de "gt" (déjà un format stable
// et unique par arrêt de jeu).
function matchSubstitutions(pbp, ourSportradarId) {
  const periods = (pbp.data && pbp.data.periodData) || [];
  const groups = {};
  periods.forEach(p => {
    (p.events || []).forEach(e => {
      if (e.eventType !== "substitution" || e.eventSubType !== "out" || e.entityId !== ourSportradarId) return;
      const key = e.periodId + "|" + e.clock;
      const g = groups[key] || (groups[key] = { period: e.periodId, out: 0 });
      g.out++;
    });
  });
  const list = Object.values(groups).filter(g => g.out > 0);
  const byPeriod = {};
  list.forEach(g => { byPeriod[g.period] = (byPeriod[g.period] || 0) + 1; });
  const sizeDist = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 };
  list.forEach(g => { if (sizeDist[g.out] !== undefined) sizeDist[g.out]++; });
  return { total: list.length, byPeriod, sizeDist };
}

// Additionne les totaux d'une entrée "entity" (home ou away) de la feuille de match dans
// l'accumulateur `sum` — mêmes clés que CLASSIC_HEADER_ALIASES côté app (voir SuiviIndiv.jsx).
function addEntity(sum, entity) {
  if (!entity) return;
  sum.pts += entity.points || 0;
  sum.r2 += entity.pointsTwoMade || 0; sum.t2 += entity.pointsTwoAttempted || 0;
  sum.r3 += entity.pointsThreeMade || 0; sum.t3 += entity.pointsThreeAttempted || 0;
  sum.lfr += entity.freeThrowsMade || 0; sum.lft += entity.freeThrowsAttempted || 0;
  sum.ro += entity.reboundsOffensive || 0; sum.rd += entity.reboundsDefensive || 0;
  sum.pd += entity.assists || 0; sum.bp += entity.turnovers || 0;
  sum.in += entity.steals || 0; sum.ct += entity.blocks || 0;
}

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};
    const teamId = (qs.team_external_id || "").trim();
    const competitionId = (qs.competition_external_id || "").trim();
    const year = (qs.year || "2026").trim();
    if (!teamId || !competitionId) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?team_external_id= or ?competition_external_id=" }) };

    const token = await getToken();
    const [roster, teamIdMap] = await Promise.all([
      fetchRoster(token, teamId),
      fetchTeamIdMap(token, teamId, competitionId),
    ]);
    const ourSportradarId = teamIdMap[Number(teamId)];
    if (!ourSportradarId) throw new Error("Correspondance team_external_id -> team_id Sportradar introuvable.");

    // Union des match_id (fixtureId) joués par l'équipe cette saison, via le journal de chaque
    // joueur de l'effectif actuel.
    const matchIds = new Set();
    await Promise.all(roster.map(async (p) => {
      const person = p.person || {};
      if (!person.external_id) return;
      try {
        const log = await fetchPlayerGameLog(token, person.external_id, competitionId, teamId, year);
        log.forEach(g => { if (g.match_id) matchIds.add(g.match_id); });
      } catch { /* un joueur illisible n'empêche pas le reste */ }
    }));
    if (!matchIds.size) throw new Error("Aucun match trouvé pour cette équipe cette saison.");

    const sum = { pts: 0, r2: 0, t2: 0, r3: 0, t3: 0, lfr: 0, lft: 0, ro: 0, rd: 0, pd: 0, bp: 0, in: 0, ct: 0 };
    let ptse = 0; // points encaissés (pour DRTG)
    let mj = 0;
    // Changements (substitutions), accumulés match par match — même détail que computeLivestatStats
    // côté app pour la NM1 (total, par quart-temps, par taille de changement simultané).
    const subsSum = { total: 0, byPeriod: { 1: 0, 2: 0, 3: 0, 4: 0 }, sizeDist: { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 } };
    let mjSubs = 0;
    const errors = [];
    await Promise.all(Array.from(matchIds).map(async (fixtureId) => {
      try {
        const box = await fetchBoxscore(fixtureId);
        const base = box.data && box.data.statistics && box.data.statistics.data && box.data.statistics.data.base;
        if (!base || !base.home || !base.away) return;
        const competitors = (box.data.banner && box.data.banner.fixture && box.data.banner.fixture.competitors) || [];
        const homeId = (competitors.find(c => c.isHome) || {}).entityId;
        const ours = homeId === ourSportradarId ? base.home : (homeId && homeId !== ourSportradarId ? base.away : null);
        const theirs = ours === base.home ? base.away : base.home;
        if (!ours) return; // ni home ni away ne correspond (mapping d'ID incohérent pour ce match) : ignoré plutôt que fausser les totaux
        addEntity(sum, ours.entity);
        ptse += (theirs && theirs.entity && theirs.entity.points) || 0;
        mj += 1;
        try {
          const pbp = await fetchPbp(fixtureId);
          const subs = matchSubstitutions(pbp, ourSportradarId);
          subsSum.total += subs.total;
          [1, 2, 3, 4].forEach(p => { subsSum.byPeriod[p] += subs.byPeriod[p] || 0; });
          [1, 2, 3, 4, 5].forEach(s => { subsSum.sizeDist[s] += subs.sizeDist[s] || 0; });
          mjSubs += 1;
        } catch { /* play-by-play indisponible pour ce match : les changements de ce match sont juste ignorés */ }
      } catch (e) { errors.push(String(e.message || e)); }
    }));
    if (!mj) throw new Error("Aucune feuille de match exploitable pour cette équipe.");

    // Mêmes moyennes "par match" que le fichier NM1 "Classic" (déjà la convention utilisée
    // partout ailleurs dans l'app — pas des totaux saison bruts).
    const perGame = {};
    Object.entries(sum).forEach(([k, v]) => { perGame[k] = +(v / mj).toFixed(2); });
    perGame.ptse = +(ptse / mj).toFixed(2);
    // Mêmes clés que computeLivestatStats (subsTotal, subsQ1..4, subs1..5) pour que le merge dans
    // le pool de Scouting (fetchLnbScoutingTeams -> deriveClassicStats) n'ait besoin d'aucun code
    // supplémentaire côté app : ce sont déjà les clés lues partout ailleurs pour la NM1.
    if (mjSubs) {
      perGame.subsTotal = +(subsSum.total / mjSubs).toFixed(1);
      [1, 2, 3, 4].forEach(p => { perGame["subsQ" + p] = +(subsSum.byPeriod[p] / mjSubs).toFixed(1); });
      [1, 2, 3, 4, 5].forEach(s => { perGame["subs" + s] = +(subsSum.sizeDist[s] / mjSubs).toFixed(1); });
    }

    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=1800, s-maxage=3600" },
      body: JSON.stringify({ teamId, competitionId, year, gamesFound: matchIds.size, gamesUsed: mj, fetchedAt: new Date().toISOString(), stats: perGame, errors: errors.length ? errors.slice(0, 5) : undefined }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
