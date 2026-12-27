// Fonction Netlify — Recrutement : lit l'effectif + les stats saison d'une équipe sur l'API
// officielle de la LNB (api-prod.lnb.fr), pour Betclic ÉLITE, Élite 2, Espoirs ÉLITE et
// Espoirs ÉLITE 2 (voir aussi lnb-teams.js pour la liste des clubs d'une compétition, obtenue
// dynamiquement — pas de liste de clubs à maintenir à la main ici).
// Deux appels API par joueur : "teams/getRoster" (profil : taille, âge, poste, nationalité, photo)
// et "altrstats/getPersonSeasonAdvanced" (journal détaillé match par match de la saison — c'est la
// même donnée que l'onglet "Détaillées" de la page joueur sur lnb.fr : minutes, points, 2Pts/3Pts/LF
// réussis-tentés, rebonds off/déf, passes, CONTRES, INTERCEPTIONS, BALLONS PERDUS, fautes, +/-,
// évaluation — additionnée ici pour obtenir les totaux saison et le nombre de matchs joués).
// Authentification : jeton à usage public obtenu via lnb.fr/api/token (renouvelé à chaque appel,
// valable ~15 min, "client":"website", sans connexion utilisateur).
// Appel : /.netlify/functions/lnb-team?team_external_id=1870&competition_external_id=317&year=2026
// Aucune dépendance externe ; résultat mis en cache 30 minutes côté Netlify.

const UA = { "User-Agent": "HoopTrack/1.0 (recruitment sync)" };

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
  const j = await r.json();
  return j.data || [];
}

// Additionne le journal détaillé match par match ("altrstats/getPersonSeasonAdvanced") pour
// obtenir les totaux saison — cette API ne fournit pas directement les totaux, seulement le détail
// par match (uniquement les matchs réellement joués par le joueur, contrairement à d'autres
// endpoints de ce site qui listent aussi les matchs de l'équipe où il n'a pas joué).
async function fetchPlayerSeason(token, personId, competitionId, teamId, year) {
  const r = await fetch("https://api-prod.lnb.fr/altrstats/getPersonSeasonAdvanced", {
    method: "POST",
    headers: authHeaders(token),
    body: JSON.stringify({ person_external_id: personId, competition_external_id: Number(competitionId), team_external_id: Number(teamId), year: Number(year) }),
  });
  if (!r.ok) return null;
  const j = await r.json();
  const log = j.data || [];
  const mj = log.length;
  if (!mj) return null;
  const sum = (field) => log.reduce((a, g) => a + (Number(g[field]) || 0), 0);
  return {
    mj,
    pts: sum("pts"), r2: sum("two_r"), t2: sum("two_t"), r3: sum("three_r"), t3: sum("three_t"),
    lfr: sum("lr"), lft: sum("lt"), reb: sum("ro") + sum("rd"), ast: sum("pd"),
    stl: sum("in"), blk: sum("ct"), tov: sum("bp"), min: sum("min"), eval: sum("eval"),
  };
}

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};
    const teamId = (qs.team_external_id || "").trim();
    const competitionId = (qs.competition_external_id || "").trim();
    const year = (qs.year || "2026").trim();
    if (!teamId || !competitionId) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?team_external_id= or ?competition_external_id=" }) };
    const token = await getToken();
    const roster = await fetchRoster(token, teamId);
    const players = await Promise.all(roster.map(async (p) => {
      const person = p.person || {};
      const role = p.player_role || {};
      let season = null;
      try { season = await fetchPlayerSeason(token, person.external_id, competitionId, teamId, year); } catch { /* joueur illisible : ignoré */ }
      const mj = season ? season.mj : null;
      return {
        name: [person.first_name, person.family_name].filter(Boolean).join(" ").trim(),
        position: role.playing_position || null, shirtNumber: role.shirt_number || null,
        height: person.height || null, age: person.age || null, nationality: person.nationality || null,
        photoUrl: (person.photo && person.photo.md) || null,
        stats: mj ? {
          mj,
          pts: +(season.pts / mj).toFixed(1), reb: +(season.reb / mj).toFixed(1), ast: +(season.ast / mj).toFixed(1),
          stl: +(season.stl / mj).toFixed(1), blk: +(season.blk / mj).toFixed(1), tov: +(season.tov / mj).toFixed(1),
          min: +(season.min / mj).toFixed(1), eff: +(season.eval / mj).toFixed(1),
          r2: season.r2, t2: season.t2, r3: season.r3, t3: season.t3, lfr: season.lfr, lft: season.lft,
        } : null,
      };
    }));
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=1800" },
      body: JSON.stringify({ teamId, competitionId, year, fetchedAt: new Date().toISOString(), players }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
