// Fonction Netlify — Recrutement : stats joueurs EuroLeague / EuroCup, lues sur l'API publique
// officielle utilisée par le site euroleaguebasketball.com lui-même (même domaine, endpoint
// JSON interne à leur site, confirmé en direct dans le navigateur le 21/12/2026 :
// https://www.euroleaguebasketball.com/api/players/hub?seasonCode=E2025&sort=pir&direction=descending
// -> { rows: [{ key, rank, name, lgName, href, values: {...}, club, crestUrl }] }.
// "E"+année = EuroLeague, "U"+année = EuroCup (ex. E2025, U2025).
// Lecture seule, sans dépendance externe. Mis en cache côté Netlify (15 min) ; l'appli garde en
// plus son propre cache long (storeGet/storeSet côté client), comme pour le reste de la synchro
// FFBB : on ne veut pas solliciter ce site à chaque ouverture de l'onglet Recrutement.
// LIMITE CONNUE (constatée en test manuel) : l'endpoint ne renvoie, pour l'instant, que les ~25
// meilleurs joueurs (triés par PIR) par compétition/saison — pas l'intégralité de l'effectif de
// chaque club. Utile comme "vivier des meilleurs profils", pas comme base exhaustive.

const UA = { "User-Agent": "HoopTrack/1.0 (recruitment sync)", "Accept": "application/json" };

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};
    const season = String(qs.season || "2025").replace(/\D/g, "") || "2025";
    const comp = (qs.comp === "eurocup") ? "U" : "E"; // "euroleague" (défaut) ou "eurocup"
    const seasonCode = comp + season;
    const url = `https://www.euroleaguebasketball.com/api/players/hub?seasonCode=${encodeURIComponent(seasonCode)}&sort=pir&direction=descending`;
    const res = await fetch(url, { headers: UA });
    if (!res.ok) return { statusCode: 502, body: JSON.stringify({ error: "EuroLeague site answered " + res.status }) };
    const data = await res.json();
    const rows = Array.isArray(data.rows) ? data.rows : [];
    const players = rows.map(r => ({
      key: r.key, name: r.lgName || r.name, club: r.club, rank: r.rank, ...r.values,
    }));
    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=900, s-maxage=900" },
      body: JSON.stringify({ competition: comp === "U" ? "EuroCup" : "EuroLeague", seasonCode, fetchedAt: new Date().toISOString(), players }),
    };
  } catch (e) {
    return { statusCode: 502, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
