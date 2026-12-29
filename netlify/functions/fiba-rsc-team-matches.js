// Fonction Netlify — Chantier "2e compétition (coupe d'Europe)" : BCL (Basketball Champions
// League) et FIBA Europe Cup. Ces deux compétitions sont organisées par la FIBA et leurs sites
// (championsleague.basketball, fiba.basketball/events/fiba-europe-cup-XX-YY) sont deux instances
// du MÊME site Next.js : les données d'un match (équipes, score, play-by-play) sont embarquées
// dans le HTML de la page sous forme de payload React Server Components (RSC), lisible par
// n'importe quel visiteur — jamais via l'API interne protégée digital-api.fiba.basketball
// (gated, clé d'abonnement : volontairement jamais utilisée ici, cf. consigne sécurité).
//
// Limitation assumée (comme EuroLeague) : les coordonnées x/y des tirs dans ce payload ne
// correspondent pas clairement à la convention 0-100% utilisée par FFBB/LNB (plage observée
// jusqu'à x=273, y=206, hors de l'intervalle attendu) → on ne les utilise PAS plutôt que de
// risquer un shot-chart faux. Tout le reste (score, rotations, fatigue, séries de changements)
// fonctionne normalement via le moteur LiveStats existant.
//
// Compétitions supportées via ?comp= :
//   bcl -> https://www.championsleague.basketball  (listing: /en/games, match: /en/games/<slug>)
//   fec -> https://www.fiba.basketball              (listing: /en/events/fiba-europe-cup-26-27/games,
//                                                      match: /en/events/fiba-europe-cup-26-27/games/<slug>)
// NB: le slug de saison FIBA Europe Cup ("fiba-europe-cup-26-27") est codé en dur pour la
// saison 2026-27 ; il faudra le mettre à jour (ou le paramétrer) la saison prochaine.

const UA = { "User-Agent": "Mozilla/5.0 (HoopTrack/1.0 fiba-rsc sync)" };

const COMPETITIONS = {
  bcl: { base: "https://www.championsleague.basketball", gamesPath: "/en/games" },
  fec: { base: "https://www.fiba.basketball", gamesPath: "/en/events/fiba-europe-cup-26-27/games" },
};

function compConfig(comp) {
  const c = COMPETITIONS[String(comp || "bcl").toLowerCase()];
  if (!c) throw new Error("Compétition inconnue (comp doit être 'bcl' ou 'fec').");
  return c;
}

const norm = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");

async function fetchHtml(url) {
  const r = await fetch(url, { headers: UA });
  if (!r.ok) throw new Error("Page FIBA indisponible (" + r.status + ") : " + url);
  return r.text();
}

// --- Extraction du payload React Server Components (RSC) ---------------------------------
// self.__next_f.push([1,"<id>:<payload>\n<id>:<payload>\n..."]) ; on concatène tous les
// fragments dans l'ordre puis on découpe en enregistrements "id:payload" sur les retours à la
// ligne suivis d'un id hexadécimal. Chaque enregistrement est soit un module-ref (I[...]),
// soit un texte brut préfixé "Txxx,", soit du JSON exploitable — seul ce dernier nous intéresse.
function extractRscRecords(html) {
  const re = /self\.__next_f\.push\(\[1,(".*?")\]\)/gs;
  let m, full = "";
  while ((m = re.exec(html))) {
    try { full += JSON.parse(m[1]); } catch { /* fragment illisible : ignoré */ }
  }
  const records = {};
  const reId = /(^|\n)([0-9a-f]+):/g;
  const positions = [];
  let mm;
  while ((mm = reId.exec(full))) positions.push({ idx: mm.index + mm[1].length, id: mm[2], afterColon: mm.index + mm[0].length });
  for (let i = 0; i < positions.length; i++) {
    const start = positions[i].afterColon;
    const end = i + 1 < positions.length ? positions[i + 1].idx : full.length;
    records[positions[i].id] = full.slice(start, end);
  }
  return records;
}

function extractBalanced(s, startIdx) {
  const open = s[startIdx], close = open === "[" ? "]" : "}";
  let depth = 0, inStr = false, esc = false;
  for (let i = startIdx; i < s.length; i++) {
    const c = s[i];
    if (inStr) { if (esc) esc = false; else if (c === "\\") esc = true; else if (c === '"') inStr = false; continue; }
    if (c === '"') { inStr = true; continue; }
    if (c === open) depth++;
    else if (c === close) { depth--; if (depth === 0) return s.slice(startIdx, i + 1); }
  }
  return null;
}

// --- Liste des matchs (page /games) -------------------------------------------------------
async function fetchGamesIndex(comp) {
  const cfg = compConfig(comp);
  const html = await fetchHtml(cfg.base + cfg.gamesPath);
  const records = extractRscRecords(html);
  const id = Object.keys(records).find(k => records[k].includes('"gameId"') && records[k].includes("teamA"));
  if (!id) throw new Error("Liste des matchs introuvable dans la page FIBA.");
  const txt = records[id];
  const kidx = txt.indexOf('"games":[');
  if (kidx === -1) throw new Error("Tableau des matchs introuvable.");
  const arrStr = extractBalanced(txt, kidx + '"games":'.length);
  const games = JSON.parse(arrStr);
  return games.filter(g => g.teamA && g.teamB);
}

function slugFor(g) {
  return g.gameId + "-" + g.teamA.code + "-" + g.teamB.code;
}

// --- Détail d'un match (page /games/<slug>) -----------------------------------------------
async function fetchGameDetail(comp, slug) {
  const cfg = compConfig(comp);
  const html = await fetchHtml(cfg.base + cfg.gamesPath + "/" + slug);
  const records = extractRscRecords(html);
  const id = Object.keys(records).find(k => records[k].includes("gameDetails"));
  if (!id) throw new Error("Détails du match introuvables pour " + slug + ".");
  const obj = JSON.parse(records[id]);
  const props = obj[3];
  if (!props || !props.gameDetails) throw new Error("Payload de match incomplet pour " + slug + ".");
  return props;
}

const AC_TYPE_MAP = { P2: "2pt", P3: "3pt", FT: "freethrow", REB: "rebound", TREB: "rebound", TO: "turnover", ASS: "assist", SUBST: "substitution" };
const PERIOD_ORDER = ["Q1", "Q2", "Q3", "Q4", "OT1", "OT2", "OT3", "OT4"];
const PERIOD_LEN = { Q1: 600, Q2: 600, Q3: 600, Q4: 600 }; // OT = 300s par défaut

function periodStartSeconds(periodName, idx) {
  if (idx < 4) return idx * 600;
  return 2400 + (idx - 4) * 300;
}

function parseClock(timeStr) {
  const mm = /^(\d+):(\d+)$/.exec(String(timeStr || ""));
  if (!mm) return 0;
  return Number(mm[1]) * 60 + Number(mm[2]);
}

function toLivestatsShape(props) {
  const game = props.game;
  if (!game || !game.teamA || !game.teamB) throw new Error("Équipes introuvables pour ce match.");
  const orgToTno = { [game.teamA.organisationId]: 1, [game.teamB.organisationId]: 2 };

  // Map personId -> {shirt, name} via les rosters, et personId -> starter via gameDetails.c[].Children
  const nameOf = p => [p.firstName, p.lastName].filter(Boolean).join(" ").trim() || ("#" + p.uniformNumber);
  const rosterA = Array.isArray(props.playersTeamA) ? props.playersTeamA : [];
  const rosterB = Array.isArray(props.playersTeamB) ? props.playersTeamB : [];
  const personShirt = {}, personTno = {};
  rosterA.forEach(p => { personShirt[p.personId] = String(p.uniformNumber || ""); personTno[p.personId] = 1; });
  rosterB.forEach(p => { personShirt[p.personId] = String(p.uniformNumber || ""); personTno[p.personId] = 2; });

  const starterIds = new Set();
  const cList = (props.gameDetails && props.gameDetails.c) || [];
  cList.forEach(side => (side.Children || []).forEach(child => {
    if (child.Stats && child.Stats.Starter && child.Id && String(child.Id).startsWith("P_")) {
      starterIds.add(Number(String(child.Id).slice(2)));
    }
  }));

  const teams = {};
  [[1, game.teamA, rosterA], [2, game.teamB, rosterB]].forEach(([tno, teamInfo, roster]) => {
    const names = {}, starters = [];
    roster.forEach(p => {
      const shirt = String(p.uniformNumber || "");
      if (!shirt) return;
      names[shirt] = nameOf(p);
      if (starterIds.has(p.personId)) starters.push(shirt);
    });
    teams[tno] = { name: teamInfo.officialName || teamInfo.shortName, score: tno === 1 ? game.teamAScore : game.teamBScore, starters, names };
  });

  // Play-by-play : props.playByPlay.items = { Q1:{items:[...]}, Q2:{...}, ... }
  const itemsByPeriod = (props.playByPlay && props.playByPlay.items) || {};
  const allEvents = [];
  PERIOD_ORDER.forEach((pname, idx) => {
    const per = itemsByPeriod[pname];
    if (!per || !Array.isArray(per.items)) return;
    per.items.forEach(e => allEvents.push({ ...e, __periodIdx: idx }));
  });

  const lastMadeShotAn = {};
  const ev = [], shots = [];
  allEvents.forEach((e, an) => {
    const tno = orgToTno[e.oId] || 0;
    const rem = parseClock(e.Time);
    const t = periodStartSeconds(e.__periodIdx, e.__periodIdx) + ((PERIOD_LEN[PERIOD_ORDER[e.__periodIdx]] || 300) - rem);
    const type = AC_TYPE_MAP[e.ac] || String(e.ac || "").toLowerCase();
    const sub = e.ac === "SUBST" ? (e.in === "IN" ? "in" : "out") : "";
    const pId = e.pId === "$undefined" ? null : e.pId;
    const shirt = pId != null ? (personShirt[pId] || "") : "";
    const s1 = typeof e.SA === "number" ? e.SA : 0;
    const s2 = typeof e.SB === "number" ? e.SB : 0;
    let prev = 0;
    if (type === "2pt" || type === "3pt") {
      if (e.made) lastMadeShotAn[tno] = an;
      // shots x/y volontairement ignorés (échelle non vérifiée, cf. commentaire en tête de fichier)
    } else if (type === "assist") {
      prev = lastMadeShotAn[tno] ?? 0;
    }
    ev.push([t, an, tno, shirt, type, sub, s1, s2, prev]);
  });
  ev.sort((a, b) => a[0] - b[0] || a[1] - b[1]);

  return { teams, ev, shots };
}

export const handler = async (event) => {
  try {
    const qs = event.queryStringParameters || {};

    if (qs.live) {
      // qs.live est encodé "slug|comp" (produit par mode=livegames ci-dessous) pour que le
      // front n'ait pas besoin de retenir séparément quelle compétition interroger.
      const pipeIdx = qs.live.lastIndexOf("|");
      const slug = pipeIdx === -1 ? qs.live : qs.live.slice(0, pipeIdx);
      const comp = pipeIdx === -1 ? (qs.comp || "bcl") : qs.live.slice(pipeIdx + 1);
      const props = await fetchGameDetail(comp, slug);
      const shape = toLivestatsShape(props);
      return { statusCode: 200, body: JSON.stringify(shape) };
    }

    const comp = qs.comp || "bcl";
    // mode=livegames (par défaut) : liste des matchs d'une équipe (filtrage par nom)
    const name = qs.name || "";
    if (!name) return { statusCode: 400, body: JSON.stringify({ error: "Paramètre 'name' requis (ou 'live' pour un match précis)." }) };
    const nNorm = norm(name);
    const games = await fetchGamesIndex(comp);
    const matches = games.filter(g => norm(g.teamA.officialName).includes(nNorm) || norm(g.teamA.shortName).includes(nNorm)
      || norm(g.teamB.officialName).includes(nNorm) || norm(g.teamB.shortName).includes(nNorm));
    const out = matches.map(g => ({
      live: slugFor(g) + "|" + comp, // comp encodé dans l'id pour que lsFetchLive sache quelle compétition interroger
      home: g.teamA.officialName,
      away: g.teamB.officialName,
      dm: g.gameDateTime,
    }));
    return { statusCode: 200, body: JSON.stringify({ games: out }) };
  } catch (e) {
    return { statusCode: 500, body: JSON.stringify({ error: String((e && e.message) || e) }) };
  }
};
