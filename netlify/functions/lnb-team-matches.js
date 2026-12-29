// Fonction Netlify — Stats / Box scores (chantier "généralisation NM1" pour Betclic ÉLITE et
// Élite 2) : équivalent de ffbb-nm1-matches.js mais pour une équipe LNB, pour nourrir le même
// système de box scores par match que la NM1 (onglet "Box score", voir syncFfbbBoxScores côté
// app — remplacé ici par syncLnbBoxScores, qui attend exactement le même contrat de sortie :
// { date, ours: { name, total, players:[{name, stats}] }, opp: { name, total } }).
//
// Deux sources, comme pour lnb-team-season-boxscore.js : l'API LNB (api-prod.lnb.fr, jeton
// public) pour retrouver les matchs joués par l'équipe (journal de chaque joueur de l'effectif —
// aucun endpoint "calendrier d'équipe" exploitable trouvé) et la correspondance team_external_id
// <-> team_id Sportradar, et le widget Match Center intégré par lnb.fr (en réalité fourni par
// Sportradar/EUI, endpoint public embed-api.eui.connect.sportradar.com) pour la feuille de match
// complète (équipe + chaque joueur), via l'onglet "Boxscore" du widget (state fixe "statistics",
// indépendant du match — vérifié).
//
// mode=list : liste des matchs joués par l'équipe cette saison (id = fixtureId Sportradar).
// mode=match&match=<fixtureId> : feuille de match complète pour CE match.
// mode=livegames&name=<nom du club> : équivalent de livestats.js?team= pour un club LNB retrouvé
// PAR SON NOM (pas son team_external_id — utilisé pour le Scouting d'un adversaire, où on ne
// connaît que son nom) dans Betclic ÉLITE (317) et Élite 2 (318) — PAS les catégories Espoirs,
// inutiles d'après l'utilisateur. -> { games: [{ live:<fixtureId>, home, away, dm:"JJ/MM" }] }
// mode=live&live=<fixtureId> : feuille de match + play-by-play + tirs, AU MÊME FORMAT EXACT que
// livestats.js?live= (voir ce fichier pour le contrat détaillé) -> { teams:{1,2}, ev, shots }.
// Objectif : réutiliser tel quel tout le moteur d'analyse existant (lsAnalyzeGame/lsAggregate,
// fatigue/rotations/lineups/zones de tir) déjà construit pour la NM1, sans aucun changement.

const UA = { "User-Agent": "HoopTrack/1.0 (box score sync)" };
const STATISTICS_STATE = "eJwVjLsNAkEMBVs5OcaSzdqcTQEUQAf7lU66iN0IRO_gcOaN3gcm3DdoIzFlUlTODZkHYWnmWPekSta5k8NlgzPi8cLHM-gdNFdex1xHnaFGqNrcutwEs0qKN0ZPxZB8mGi5_meB7w-KAB85";
// Onglet "Play By Play" du même widget (voir lnb-team-season-boxscore.js pour le détail de cette
// découverte) : minute par minute, remplacements (in/out) et positions de tir (x/y, 0-100%).
const PBP_STATE = "eJwVjMENwzAIAFexeBcJaqOYDNABsgE24ZWH1f5aZfeK3510uh98YC_gUZmMBIXNkTkIh3fFuVUR6iefpPAocGUcb3wdad-0NVZyJE_3ajINTVrNDePYXJE0epPxdO0N7j-LSBzd";
// Betclic ÉLITE et Élite 2 SEULEMENT (demandé par l'utilisateur) — pas les Espoirs.
const LNB_COMPETITION_IDS = [317, 318];
const norm = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");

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
async function fetchCompetitionTeams(token, competitionId) {
  const r = await fetch(`https://api-prod.lnb.fr/competition/getCompetitionTeams?competition_external_id=${encodeURIComponent(competitionId)}`, { headers: authHeaders(token) });
  if (!r.ok) return [];
  const j = await r.json();
  return (j.data || []).map(t => ({ name: t.team_name || t.team_nickname || String(t.external_id), externalId: t.external_id }));
}
// Retrouve un club par son NOM (pas son id) dans Betclic ÉLITE/Élite 2 — comparaison souple
// (normTag-like), comme partout ailleurs dans l'appli pour les noms de clubs.
async function findTeamByName(token, name) {
  const target = norm(name);
  if (!target) return null;
  for (const competitionId of LNB_COMPETITION_IDS) {
    const teams = await fetchCompetitionTeams(token, competitionId);
    const hit = teams.find(t => { const n = norm(t.name); return n === target || n.includes(target) || target.includes(n); });
    if (hit) return { ...hit, competitionId };
  }
  return null;
}

// "PTxMxS" (durée ISO 8601, temps RESTANT dans la période) -> secondes écoulées depuis le début
// du match, EXACTEMENT comme "secs"/le calcul de "t" dans livestats.js (périodes 1-4 = 600 s,
// prolongation(s) à partir de la période 5 = 300 s).
function clockRemainingSeconds(iso) {
  const m = /^PT(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?$/.exec(String(iso || ""));
  if (!m) return 0;
  return Number(m[1] || 0) * 60 + Number(m[2] || 0);
}
function elapsedSeconds(periodId, clockIso) {
  const rem = clockRemainingSeconds(clockIso);
  return periodId <= 4 ? (periodId - 1) * 600 + (600 - rem) : 2400 + (periodId - 5) * 300 + (300 - rem);
}

// Transforme la réponse Sportradar (statistics + pbp, pour UN match) dans le format EXACT attendu
// par lsAnalyzeGame/lsAggregate côté app (voir livestats.js pour le contrat de référence) :
// { teams:{1:{name,score,starters,names}, 2:{...}}, ev:[[t,an,tno,shirt,type,sub,s1,s2,prev]],
//   shots:[[tno,shirt,made,x,y]] }. home -> tno 1, away -> tno 2 (arbitraire mais cohérent ;
// lsTeamSide retrouve "notre" côté par le NOM, pas par ce numéro).
function toLivestatsShape(box, pbp) {
  const competitors = (box.data.banner && box.data.banner.fixture && box.data.banner.fixture.competitors) || [];
  const home = competitors.find(c => c.isHome), away = competitors.find(c => !c.isHome);
  if (!home || !away) throw new Error("Équipes introuvables pour ce match.");
  const entityToTno = { [home.entityId]: 1, [away.entityId]: 2 };
  const base = box.data.statistics.data.base;
  // base.home/base.away sont déjà alignés sur isHome, donc tno 1 = base.home, tno 2 = base.away.
  const teams = {};
  [[1, base.home, home], [2, base.away, away]].forEach(([tno, side, comp]) => {
    const rows = (side.persons && side.persons[0] && side.persons[0].rows) || [];
    const starters = [], names = {};
    rows.forEach(row => { names[row.bib] = row.personName; if (row.starter) starters.push(String(row.bib)); });
    teams[tno] = { name: comp.name, score: (side.entity && side.entity.points) || 0, starters, names };
  });

  const periods = (pbp.data && pbp.data.periodData) || [];
  const allEvents = [];
  periods.forEach(per => (per.events || []).forEach(e => allEvents.push(e)));
  // Déjà triées par période puis par ordre de jeu dans la réponse Sportradar (vérifié en direct) ;
  // un numéro d'action séquentiel (an) est juste assigné dans cet ordre.
  const lastMadeShotAn = {};
  const ev = [];
  const shots = [];
  allEvents.forEach((e, an) => {
    const tno = entityToTno[e.entityId] || 0;
    const t = elapsedSeconds(e.periodId || 1, e.clock);
    const typeMap = { freeThrow: "freethrow" };
    const type = typeMap[e.eventType] || e.eventType;
    const sub = e.eventSubType || "";
    const s1 = (e.scores && e.scores[home.entityId]) || 0;
    const s2 = (e.scores && e.scores[away.entityId]) || 0;
    let prev = 0;
    if (type === "2pt" || type === "3pt") {
      if (e.success) lastMadeShotAn[e.entityId] = an;
      if (e.x != null && e.y != null) shots.push([tno, String(e.bib || ""), e.success ? 1 : 0, e.x, e.y]);
    } else if (type === "assist") {
      prev = lastMadeShotAn[e.entityId] ?? 0;
    }
    ev.push([t, an, tno, String(e.bib || ""), type, sub, s1, s2, prev]);
  });
  ev.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  return { teams, ev, shots };
}

// "PT18M4S" (ISO 8601 durée) -> 18.07 (minutes, décimal) — même convention que les autres sources
// (FFBB/ACB/etc. donnent déjà un nombre de minutes décimal).
function minutesToNumber(iso) {
  if (!iso || typeof iso !== "string") return 0;
  const m = /^PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?$/.exec(iso);
  if (!m) return 0;
  const h = Number(m[1] || 0), mn = Number(m[2] || 0), s = Number(m[3] || 0);
  return +(h * 60 + mn + s / 60).toFixed(2);
}
// Mêmes clés que ffbbLabeledStats côté app (s.min, s.pts, s.r2, s.t2 [tenté], s.r3, s.t3,
// s.lfr, s.lft, s.ro, s.rd, s.rt, s.pd [passes décisives], s.in [interceptions], s.bp [ballons
// perdus], s.ct [contres], s.fte [fautes], s.pm [+/-], s.eva [évaluation]). "fpr" (fautes
// provoquées) n'a pas d'équivalent direct dans les données Sportradar : laissé de côté.
function mapStats(st) {
  if (!st) return null;
  return {
    min: minutesToNumber(st.minutes), pts: st.points || 0,
    r2: st.pointsTwoMade || 0, t2: st.pointsTwoAttempted || 0,
    r3: st.pointsThreeMade || 0, t3: st.pointsThreeAttempted || 0,
    lfr: st.freeThrowsMade || 0, lft: st.freeThrowsAttempted || 0,
    ro: st.reboundsOffensive || 0, rd: st.reboundsDefensive || 0, rt: st.rebounds || 0,
    pd: st.assists || 0, in: st.steals || 0, bp: st.turnovers || 0, ct: st.blocks || 0,
    fte: st.foulsTotal || 0, pm: st.plusMinus ?? null, eva: st.efficiency ?? null,
  };
}

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};
    const mode = (qs.mode || "list").trim();

    if (mode === "live") {
      const fixtureId = (qs.live || "").trim();
      if (!fixtureId) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?live=<fixtureId>" }) };
      const [box, pbp] = await Promise.all([fetchBoxscore(fixtureId), fetchPbp(fixtureId)]);
      const shaped = toLivestatsShape(box, pbp);
      return { statusCode: 200, headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=1800, s-maxage=3600" }, body: JSON.stringify(shaped) };
    }

    if (mode === "livegames") {
      const name = (qs.name || "").trim();
      const year = (qs.year || "2026").trim();
      if (!name) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?name=<club>" }) };
      const token0 = await getToken();
      const found = await findTeamByName(token0, name);
      if (!found) return { statusCode: 200, headers: { "Content-Type": "application/json" }, body: JSON.stringify({ games: [] }) };
      const roster = await fetchRoster(token0, found.externalId);
      const byId = new Map();
      await Promise.all(roster.map(async (p) => {
        const person = p.person || {};
        if (!person.external_id) return;
        try {
          const log = await fetchPlayerGameLog(token0, person.external_id, found.competitionId, found.externalId, year);
          log.forEach(g => {
            if (!g.match_id || byId.has(g.match_id)) return;
            const d = (g.match_time_utc || "").slice(0, 10);
            const dm = d ? d.slice(8, 10) + "/" + d.slice(5, 7) : null;
            const opp = (g.team && g.team.team_name) || "";
            const home = g.is_home_game ? found.name : opp, away = g.is_home_game ? opp : found.name;
            byId.set(g.match_id, { live: g.match_id, home, away, dm });
          });
        } catch { /* un joueur illisible n'empêche pas le reste */ }
      }));
      return { statusCode: 200, headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" }, body: JSON.stringify({ games: Array.from(byId.values()) }) };
    }

    const teamId = (qs.team_external_id || "").trim();
    const competitionId = (qs.competition_external_id || "").trim();
    const year = (qs.year || "2026").trim();
    if (!teamId || !competitionId) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?team_external_id= or ?competition_external_id=" }) };
    const token = await getToken();

    if (mode === "match") {
      const fixtureId = (qs.match || "").trim();
      if (!fixtureId) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?match=<fixtureId>" }) };
      const teamIdMap = await fetchTeamIdMap(token, teamId, competitionId);
      const ourSportradarId = teamIdMap[Number(teamId)];
      if (!ourSportradarId) throw new Error("Correspondance team_external_id -> team_id Sportradar introuvable.");
      const box = await fetchBoxscore(fixtureId);
      const base = box.data && box.data.statistics && box.data.statistics.data && box.data.statistics.data.base;
      const competitors = (box.data.banner && box.data.banner.fixture && box.data.banner.fixture.competitors) || [];
      if (!base || !base.home || !base.away) throw new Error("Feuille de match indisponible pour ce match.");
      const homeId = (competitors.find(c => c.isHome) || {}).entityId;
      const homeIsOurs = homeId === ourSportradarId;
      const oursSide = homeIsOurs ? base.home : base.away;
      const oppSide = homeIsOurs ? base.away : base.home;
      const oursName = (competitors.find(c => c.isHome === homeIsOurs) || {}).name || (homeIsOurs ? "Nous" : "Nous");
      const oppName = (competitors.find(c => c.isHome !== homeIsOurs) || {}).name || "Adversaire";
      const oursPersons = (oursSide.persons && oursSide.persons[0] && oursSide.persons[0].rows) || [];
      const date = (box.data.fixture && (box.data.fixture.startTimeUTC || box.data.fixture.startTimeLocal) || "").slice(0, 10);
      return {
        statusCode: 200,
        headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=1800, s-maxage=3600" },
        body: JSON.stringify({
          date,
          ours: { name: oursName, total: mapStats(oursSide.entity), players: oursPersons.map(row => ({ name: row.personName, stats: mapStats(row.statistics) })) },
          opp: { name: oppName, total: mapStats(oppSide.entity) },
        }),
      };
    }

    // mode=list (par défaut) : union des matchs joués par l'équipe cette saison, via le journal
    // de chaque joueur de l'effectif actuel (date + nom de l'adversaire déjà fournis par cette
    // source, inutile de rappeler le widget Match Center juste pour ça).
    const roster = await fetchRoster(token, teamId);
    const byId = new Map();
    await Promise.all(roster.map(async (p) => {
      const person = p.person || {};
      if (!person.external_id) return;
      try {
        const log = await fetchPlayerGameLog(token, person.external_id, competitionId, teamId, year);
        log.forEach(g => {
          if (!g.match_id || byId.has(g.match_id)) return;
          byId.set(g.match_id, { id: g.match_id, date: (g.match_time_utc || "").slice(0, 10), opponent: (g.team && g.team.team_name) || "" });
        });
      } catch { /* un joueur illisible n'empêche pas le reste */ }
    }));
    const matches = Array.from(byId.values()).sort((a, b) => (a.date || "").localeCompare(b.date || ""));
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" },
      body: JSON.stringify({ matches }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
