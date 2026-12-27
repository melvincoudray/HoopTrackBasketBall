// Fonction Netlify — Recrutement : liste les clubs d'une compétition LNB (Betclic ÉLITE, Élite 2,
// Espoirs ÉLITE, Espoirs ÉLITE 2) via l'API officielle de la Ligue Nationale de Basket
// (api-prod.lnb.fr), le site officiel des 4 championnats. Lue en direct dans le navigateur (site
// Next.js dont les pages ne contiennent pas les données brutes : tout passe par cette API JSON).
// "Mentions Légales" du site (lnb.fr/fr/terms-conditions) : aucune clause sur le scraping, le
// crawling, les bots ou la réutilisation des statistiques.
// L'API exige un jeton (obtenu via lnb.fr/api/token, valable ~15 min, aucune authentification
// utilisateur requise derrière : jeton "client=website" public) renvoyé en "Authorization: Bearer".
// Compétitions : Betclic ÉLITE = 317, Élite 2 = 318, Espoirs ÉLITE = 319, Espoirs ÉLITE 2 = 320.
// Appel : /.netlify/functions/lnb-teams?competition_external_id=317
// Aucune dépendance externe ; résultat mis en cache 30 minutes côté Netlify.

const UA = { "User-Agent": "HoopTrack/1.0 (recruitment sync)" };

async function getToken() {
  const r = await fetch("https://lnb.fr/api/token", { headers: UA });
  if (!r.ok) throw new Error("lnb.fr/api/token a répondu " + r.status);
  const j = await r.json();
  if (!j.token) throw new Error("lnb.fr/api/token sans champ token");
  return j.token;
}

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};
    const competitionId = (qs.competition_external_id || "").trim();
    if (!competitionId) return { statusCode: 400, body: JSON.stringify({ error: "Missing ?competition_external_id=" }) };
    const token = await getToken();
    const r = await fetch(`https://api-prod.lnb.fr/competition/getCompetitionTeams?competition_external_id=${encodeURIComponent(competitionId)}`, {
      headers: { ...UA, Authorization: `Bearer ${token}` },
    });
    if (!r.ok) return { statusCode: 502, body: JSON.stringify({ error: "api-prod.lnb.fr a répondu " + r.status }) };
    const j = await r.json();
    const teams = (j.data || []).map(t => ({ name: t.team_name || t.team_nickname || String(t.external_id), externalId: t.external_id }));
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=1800, s-maxage=3600" },
      body: JSON.stringify({ competitionId, fetchedAt: new Date().toISOString(), teams }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
