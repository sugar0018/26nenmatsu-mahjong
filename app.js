(function () {
  "use strict";

  // Verified tournament dataset extracted verbatim from 年末麻雀_得点表.xlsx
  const RAW_DATA = {"teams":[{"id":1,"name":"チーム1","members":["msd","nrs","otk"]},{"id":2,"name":"チーム2","members":["szk","st","krd"]},{"id":3,"name":"チーム3","members":["chbc","fkt","ino"]},{"id":4,"name":"チーム4","members":["okd","ktgr","mk"]}],"rounds":[{"round":1,"tables":[{"table":1,"seats":{"東":"ktgr","南":"fkt","西":"krd","北":"nrs"},"results":[{"rank":1,"player":"fkt","raw":389,"uma":200,"total":589,"seat":"南"},{"rank":2,"player":"ktgr","raw":250,"uma":-200,"total":50,"seat":"東"},{"rank":3,"player":"krd","raw":239,"uma":-400,"total":-161,"seat":"西"},{"rank":4,"player":"nrs","raw":122,"uma":-600,"total":-478,"seat":"北"}]},{"table":2,"seats":{"東":"st","南":"okd","西":"msd","北":"ino"},"results":[{"rank":1,"player":"ino","raw":354,"uma":200,"total":554,"seat":"北"},{"rank":2,"player":"st","raw":314,"uma":-200,"total":114,"seat":"東"},{"rank":3,"player":"msd","raw":199,"uma":-400,"total":-201,"seat":"西"},{"rank":4,"player":"okd","raw":133,"uma":-600,"total":-467,"seat":"南"}]},{"table":3,"seats":{"東":"mk","南":"otk","西":"chbc","北":"szk"},"results":[{"rank":1,"player":"szk","raw":646,"uma":200,"total":846,"seat":"北"},{"rank":2,"player":"chbc","raw":329,"uma":-200,"total":129,"seat":"西"},{"rank":3,"player":"otk","raw":37,"uma":-400,"total":-363,"seat":"南"},{"rank":4,"player":"mk","raw":-12,"uma":-600,"total":-612,"seat":"東"}]}]},{"round":2,"tables":[{"table":1,"seats":{"東":"otk","南":"ino","西":"okd","北":"st"},"results":[{"rank":1,"player":"otk","raw":292,"uma":200,"total":492,"seat":"東"},{"rank":2,"player":"ino","raw":279,"uma":-200,"total":79,"seat":"南"},{"rank":3,"player":"okd","raw":222,"uma":-400,"total":-178,"seat":"西"},{"rank":4,"player":"st","raw":207,"uma":-600,"total":-393,"seat":"北"}]},{"table":2,"seats":{"東":"nrs","南":"fkt","西":"szk","北":"ktgr"},"results":[{"rank":1,"player":"nrs","raw":325,"uma":200,"total":525,"seat":"東"},{"rank":2,"player":"szk","raw":286,"uma":-200,"total":86,"seat":"西"},{"rank":3,"player":"fkt","raw":236,"uma":-400,"total":-164,"seat":"南"},{"rank":4,"player":"ktgr","raw":153,"uma":-600,"total":-447,"seat":"北"}]},{"table":3,"seats":{"東":"krd","南":"msd","西":"chbc","北":"mk"},"results":[{"rank":1,"player":"krd","raw":417,"uma":200,"total":617,"seat":"東"},{"rank":2,"player":"msd","raw":272,"uma":-200,"total":72,"seat":"南"},{"rank":3,"player":"mk","raw":197,"uma":-400,"total":-203,"seat":"北"},{"rank":4,"player":"chbc","raw":114,"uma":-600,"total":-486,"seat":"西"}]}]},{"round":3,"tables":[{"table":1,"seats":{"東":"szk","南":"chbc","西":"ktgr","北":"otk"},"results":[{"rank":1,"player":"szk","raw":459,"uma":200,"total":659,"seat":"東"},{"rank":2,"player":"otk","raw":303,"uma":-200,"total":103,"seat":"北"},{"rank":3,"player":"chbc","raw":251,"uma":-400,"total":-149,"seat":"南"},{"rank":4,"player":"ktgr","raw":-13,"uma":-600,"total":-613,"seat":"西"}]},{"table":2,"seats":{"東":"msd","南":"mk","西":"ino","北":"krd"},"results":[{"rank":1,"player":"msd","raw":590,"uma":200,"total":790,"seat":"東"},{"rank":2,"player":"mk","raw":282,"uma":-200,"total":82,"seat":"南"},{"rank":3,"player":"ino","raw":138,"uma":-400,"total":-262,"seat":"西"},{"rank":4,"player":"krd","raw":-10,"uma":-600,"total":-610,"seat":"北"}]},{"table":3,"seats":{"東":"fkt","南":"nrs","西":"st","北":"okd"},"results":[{"rank":1,"player":"st","raw":497,"uma":200,"total":697,"seat":"西"},{"rank":2,"player":"nrs","raw":372,"uma":-200,"total":172,"seat":"南"},{"rank":3,"player":"okd","raw":95,"uma":-400,"total":-305,"seat":"北"},{"rank":4,"player":"fkt","raw":36,"uma":-600,"total":-564,"seat":"東"}]}]},{"round":4,"tables":[{"table":1,"seats":{"東":"nrs","南":"krd","西":"chbc","北":"okd"},"results":[{"rank":1,"player":"nrs","raw":405,"uma":200,"total":605,"seat":"東"},{"rank":2,"player":"chbc","raw":272,"uma":-200,"total":72,"seat":"西"},{"rank":3,"player":"okd","raw":187,"uma":-400,"total":-213,"seat":"北"},{"rank":4,"player":"krd","raw":136,"uma":-600,"total":-464,"seat":"南"}]},{"table":2,"seats":{"東":"ktgr","南":"ino","西":"otk","北":"st"},"results":[{"rank":1,"player":"otk","raw":495,"uma":200,"total":695,"seat":"西"},{"rank":2,"player":"ktgr","raw":412,"uma":-200,"total":212,"seat":"東"},{"rank":3,"player":"st","raw":169,"uma":-400,"total":-231,"seat":"北"},{"rank":4,"player":"ino","raw":-76,"uma":-600,"total":-676,"seat":"南"}]},{"table":3,"seats":{"東":"msd","南":"fkt","西":"mk","北":"szk"},"results":[{"rank":1,"player":"msd","raw":557,"uma":200,"total":757,"seat":"東"},{"rank":2,"player":"szk","raw":403,"uma":-200,"total":203,"seat":"北"},{"rank":3,"player":"mk","raw":85,"uma":-400,"total":-315,"seat":"西"},{"rank":4,"player":"fkt","raw":-45,"uma":-600,"total":-645,"seat":"南"}]}]},{"round":5,"tables":[{"table":1,"seats":{"東":"mk","南":"st","西":"fkt","北":"otk"},"results":[{"rank":1,"player":"st","raw":403,"uma":200,"total":603,"seat":"南"},{"rank":2,"player":"fkt","raw":287,"uma":-200,"total":87,"seat":"西"},{"rank":3,"player":"otk","raw":161,"uma":-400,"total":-239,"seat":"北"},{"rank":4,"player":"mk","raw":149,"uma":-600,"total":-451,"seat":"東"}]},{"table":2,"seats":{"東":"chbc","南":"msd","西":"krd","北":"ktgr"},"results":[{"rank":1,"player":"ktgr","raw":577,"uma":200,"total":777,"seat":"北"},{"rank":2,"player":"krd","raw":228,"uma":-200,"total":28,"seat":"西"},{"rank":3,"player":"chbc","raw":137,"uma":-400,"total":-263,"seat":"東"},{"rank":4,"player":"msd","raw":58,"uma":-600,"total":-542,"seat":"南"}]},{"table":3,"seats":{"東":"szk","南":"nrs","西":"okd","北":"ino"},"results":[{"rank":1,"player":"ino","raw":308,"uma":200,"total":508,"seat":"北"},{"rank":2,"player":"szk","raw":282,"uma":-200,"total":82,"seat":"東"},{"rank":3,"player":"nrs","raw":217,"uma":-400,"total":-183,"seat":"南"},{"rank":4,"player":"okd","raw":193,"uma":-600,"total":-407,"seat":"西"}]}]},{"round":6,"tables":[{"table":1,"seats":{"東":"krd","南":"mk","西":"nrs","北":"chbc"},"results":[{"rank":1,"player":"nrs","raw":367,"uma":200,"total":567,"seat":"西"},{"rank":2,"player":"chbc","raw":353,"uma":-200,"total":153,"seat":"北"},{"rank":3,"player":"mk","raw":287,"uma":-400,"total":-113,"seat":"南"},{"rank":4,"player":"krd","raw":-7,"uma":-600,"total":-607,"seat":"東"}]},{"table":2,"seats":{"東":"okd","南":"szk","西":"otk","北":"fkt"},"results":[{"rank":1,"player":"fkt","raw":458,"uma":200,"total":658,"seat":"北"},{"rank":2,"player":"okd","raw":193,"uma":-200,"total":-7,"seat":"東"},{"rank":3,"player":"otk","raw":189,"uma":-400,"total":-211,"seat":"西"},{"rank":4,"player":"szk","raw":160,"uma":-600,"total":-440,"seat":"南"}]},{"table":3,"seats":{"東":"ktgr","南":"st","西":"ino","北":"msd"},"results":[{"rank":1,"player":"ktgr","raw":525,"uma":200,"total":725,"seat":"東"},{"rank":2,"player":"st","raw":188,"uma":-200,"total":-12,"seat":"南"},{"rank":3,"player":"ino","raw":144,"uma":-400,"total":-256,"seat":"西"},{"rank":4,"player":"msd","raw":143,"uma":-600,"total":-457,"seat":"北"}]}]},{"round":7,"tables":[{"table":1,"seats":{"東":"st","南":"mk","西":"fkt","北":"msd"},"results":[{"rank":1,"player":"st","raw":355,"uma":200,"total":555,"seat":"東"},{"rank":2,"player":"msd","raw":231,"uma":-200,"total":31,"seat":"北"},{"rank":3,"player":"mk","raw":225,"uma":-400,"total":-175,"seat":"南"},{"rank":4,"player":"fkt","raw":189,"uma":-600,"total":-411,"seat":"西"}]},{"table":2,"seats":{"東":"chbc","南":"nrs","西":"szk","北":"okd"},"results":[{"rank":1,"player":"szk","raw":453,"uma":200,"total":653,"seat":"西"},{"rank":2,"player":"chbc","raw":217,"uma":-200,"total":17,"seat":"東"},{"rank":3,"player":"nrs","raw":214,"uma":-400,"total":-186,"seat":"南"},{"rank":4,"player":"okd","raw":116,"uma":-600,"total":-484,"seat":"北"}]},{"table":3,"seats":{"東":"ino","南":"otk","西":"ktgr","北":"krd"},"results":[{"rank":1,"player":"ktgr","raw":322,"uma":200,"total":522,"seat":"西"},{"rank":2,"player":"krd","raw":294,"uma":-200,"total":94,"seat":"北"},{"rank":3,"player":"otk","raw":248,"uma":-400,"total":-152,"seat":"南"},{"rank":4,"player":"ino","raw":136,"uma":-600,"total":-464,"seat":"東"}]}]},{"round":8,"tables":[{"table":1,"seats":{"東":"ino","南":"ktgr","西":"msd","北":"szk"},"results":[{"rank":1,"player":"ktgr","raw":414,"uma":200,"total":614,"seat":"南"},{"rank":2,"player":"ino","raw":349,"uma":-200,"total":149,"seat":"東"},{"rank":3,"player":"szk","raw":244,"uma":-400,"total":-156,"seat":"北"},{"rank":4,"player":"msd","raw":-7,"uma":-600,"total":-607,"seat":"西"}]},{"table":2,"seats":{"東":"mk","南":"chbc","西":"st","北":"nrs"},"results":[{"rank":1,"player":"st","raw":289,"uma":200,"total":489,"seat":"西"},{"rank":2,"player":"nrs","raw":258,"uma":-200,"total":58,"seat":"北"},{"rank":3,"player":"chbc","raw":238,"uma":-400,"total":-162,"seat":"南"},{"rank":4,"player":"mk","raw":215,"uma":-600,"total":-385,"seat":"東"}]},{"table":3,"seats":{"東":"otk","南":"okd","西":"krd","北":"fkt"},"results":[{"rank":1,"player":"otk","raw":495,"uma":200,"total":695,"seat":"東"},{"rank":2,"player":"fkt","raw":259,"uma":-200,"total":59,"seat":"北"},{"rank":3,"player":"krd","raw":191,"uma":-400,"total":-209,"seat":"西"},{"rank":4,"player":"okd","raw":55,"uma":-600,"total":-545,"seat":"南"}]}]}]};

  const SEATS = ["東", "南", "西", "北"];
  const TEAM_COLORS = {
    1: "var(--chart-1)",
    2: "var(--chart-2)",
    3: "var(--chart-3)",
    4: "var(--chart-4)"
  };
  const PLAYER_PALETTE = [
    "var(--chart-1)", "var(--chart-2)", "var(--chart-3)",
    "var(--chart-4)", "var(--chart-5)", "var(--chart-6)"
  ];

  // Precompute rich analytics model
  function buildAnalytics(data) {
    const playerTeam = {};
    data.teams.forEach(t => {
      t.members.forEach(m => { playerTeam[m] = t; });
    });
    const allPlayerNames = data.teams.flatMap(t => t.members);

    const playersMap = {};
    allPlayerNames.forEach(name => {
      playersMap[name] = {
        name,
        teamId: playerTeam[name].id,
        teamName: playerTeam[name].name,
        games: [],
        total: 0,
        rawSum: 0,
        ranks: [0, 0, 0, 0],
        tobiCount: 0,
        maxRaw: -Infinity,
        minRaw: Infinity,
        maxTotal: -Infinity,
        minTotal: Infinity,
        maxRawGame: null,
        minRawGame: null,
        cumSeries: [0],
        roundTotals: [],
        bySeat: {
          "東": { count: 0, rankSum: 0, total: 0, rawSum: 0, tops: 0, lasts: 0 },
          "南": { count: 0, rankSum: 0, total: 0, rawSum: 0, tops: 0, lasts: 0 },
          "西": { count: 0, rankSum: 0, total: 0, rawSum: 0, tops: 0, lasts: 0 },
          "北": { count: 0, rankSum: 0, total: 0, rawSum: 0, tops: 0, lasts: 0 }
        }
      };
    });

    const teamsMap = {};
    data.teams.forEach(t => {
      teamsMap[t.id] = {
        id: t.id,
        name: t.name,
        members: t.members.slice(),
        total: 0,
        ranks: [0, 0, 0, 0],
        roundDeltas: [],
        cumSeries: [0],
        tobiCount: 0
      };
    });

    const seatSummary = {
      "東": { count: 0, rankSum: 0, totalSum: 0, rawSum: 0, ranks: [0,0,0,0] },
      "南": { count: 0, rankSum: 0, totalSum: 0, rawSum: 0, ranks: [0,0,0,0] },
      "西": { count: 0, rankSum: 0, totalSum: 0, rawSum: 0, ranks: [0,0,0,0] },
      "北": { count: 0, rankSum: 0, totalSum: 0, rawSum: 0, ranks: [0,0,0,0] }
    };

    // Head-to-head: h2h[A][B] = { meetings, wins, losses, diffSum, games: [] }
    const h2h = {};
    allPlayerNames.forEach(a => {
      h2h[a] = {};
      allPlayerNames.forEach(b => {
        h2h[a][b] = { meetings: 0, wins: 0, losses: 0, diffSum: 0, games: [] };
      });
    });

    const allGamesFlat = [];

    data.rounds.forEach(rd => {
      const roundTeamDelta = { 1: 0, 2: 0, 3: 0, 4: 0 };
      rd.tables.forEach(tb => {
        tb.results.forEach(res => {
          const p = playersMap[res.player];
          const opponents = tb.results.filter(x => x.player !== res.player).map(x => ({
            player: x.player, rank: x.rank, raw: x.raw, total: x.total, seat: x.seat
          }));
          const prevCum = p.cumSeries[p.cumSeries.length - 1];
          const newCum = prevCum + res.total;
          const gameRec = {
            round: rd.round,
            table: tb.table,
            rank: res.rank,
            raw: res.raw,
            uma: res.uma,
            total: res.total,
            seat: res.seat,
            cumAfter: newCum,
            opponents
          };
          p.games.push(gameRec);
          p.total += res.total;
          p.rawSum += res.raw;
          p.ranks[res.rank - 1] += 1;
          if (res.raw < 0) {
            p.tobiCount += 1;
            teamsMap[p.teamId].tobiCount += 1;
          }
          if (res.raw > p.maxRaw) { p.maxRaw = res.raw; p.maxRawGame = gameRec; }
          if (res.raw < p.minRaw) { p.minRaw = res.raw; p.minRawGame = gameRec; }
          if (res.total > p.maxTotal) { p.maxTotal = res.total; p.maxTotalGame = gameRec; }
          if (res.total < p.minTotal) { p.minTotal = res.total; p.minTotalGame = gameRec; }
          p.cumSeries.push(newCum);
          p.roundTotals.push(res.total);

          const ps = p.bySeat[res.seat];
          ps.count += 1;
          ps.rankSum += res.rank;
          ps.total += res.total;
          ps.rawSum += res.raw;
          if (res.rank === 1) ps.tops += 1;
          if (res.rank === 4) ps.lasts += 1;

          const ss = seatSummary[res.seat];
          ss.count += 1;
          ss.rankSum += res.rank;
          ss.totalSum += res.total;
          ss.rawSum += res.raw;
          ss.ranks[res.rank - 1] += 1;

          const tm = teamsMap[p.teamId];
          tm.total += res.total;
          tm.ranks[res.rank - 1] += 1;
          roundTeamDelta[p.teamId] += res.total;

          allGamesFlat.push({ ...gameRec, player: res.player, teamId: p.teamId, teamName: p.teamName });
        });

        // Pairwise head-to-head
        for (let i = 0; i < tb.results.length; i++) {
          for (let j = 0; j < tb.results.length; j++) {
            if (i === j) continue;
            const a = tb.results[i];
            const b = tb.results[j];
            const rec = h2h[a.player][b.player];
            rec.meetings += 1;
            if (a.rank < b.rank) rec.wins += 1;
            else rec.losses += 1;
            rec.diffSum += (a.total - b.total);
            rec.games.push({
              round: rd.round,
              table: tb.table,
              aRank: a.rank,
              aTotal: a.total,
              aRaw: a.raw,
              bRank: b.rank,
              bTotal: b.total,
              bRaw: b.raw
            });
          }
        }
      });

      data.teams.forEach(t => {
        const tm = teamsMap[t.id];
        const delta = roundTeamDelta[t.id];
        tm.roundDeltas.push(delta);
        tm.cumSeries.push(tm.cumSeries[tm.cumSeries.length - 1] + delta);
      });
    });

    // Compute derived player metrics & rankings
    const players = Object.values(playersMap).map(p => {
      const n = p.games.length;
      const avgRank = (p.ranks[0]*1 + p.ranks[1]*2 + p.ranks[2]*3 + p.ranks[3]*4) / n;
      const topRate = (p.ranks[0] / n) * 100;
      const rentaiRate = ((p.ranks[0] + p.ranks[1]) / n) * 100;
      const avoidLastRate = ((n - p.ranks[3]) / n) * 100;
      const avgTotal = p.total / n;
      const avgRaw = p.rawSum / n;
      // Max consecutive top / rentai
      let maxTopStreak = 0, curTop = 0, maxRentaiStreak = 0, curRentai = 0;
      p.games.forEach(g => {
        if (g.rank === 1) { curTop++; maxTopStreak = Math.max(maxTopStreak, curTop); } else curTop = 0;
        if (g.rank <= 2) { curRentai++; maxRentaiStreak = Math.max(maxRentaiStreak, curRentai); } else curRentai = 0;
      });
      const firstHalfTotal = p.games.filter(g => g.round <= 4).reduce((s, g) => s + g.total, 0);
      const secondHalfTotal = p.games.filter(g => g.round >= 5).reduce((s, g) => s + g.total, 0);
      const variance = p.games.reduce((s, g) => s + Math.pow(g.total - avgTotal, 2), 0) / n;
      const scoreStdDev = Math.sqrt(variance);
      const eastAvg = p.bySeat["東"].count ? p.bySeat["東"].total / p.bySeat["東"].count : 0;
      const southAvg = p.bySeat["南"].count ? p.bySeat["南"].total / p.bySeat["南"].count : 0;
      const westAvg = p.bySeat["西"].count ? p.bySeat["西"].total / p.bySeat["西"].count : 0;
      const northAvg = p.bySeat["北"].count ? p.bySeat["北"].total / p.bySeat["北"].count : 0;
      return {
        ...p,
        n,
        avgRank,
        topRate,
        rentaiRate,
        avoidLastRate,
        avgTotal,
        avgRaw,
        maxTopStreak,
        maxRentaiStreak,
        firstHalfTotal,
        secondHalfTotal,
        scoreStdDev,
        eastAvg,
        southAvg,
        westAvg,
        northAvg
      };
    }).sort((a, b) => b.total - a.total);

    players.forEach((p, idx) => { p.standing = idx + 1; });
    const playerByName = {};
    players.forEach(p => { playerByName[p.name] = p; });

    const teams = Object.values(teamsMap).map(t => {
      const n = t.ranks.reduce((a, b) => a + b, 0);
      const avgRank = (t.ranks[0]*1 + t.ranks[1]*2 + t.ranks[2]*3 + t.ranks[3]*4) / n;
      const topRate = (t.ranks[0] / n) * 100;
      const avoidLastRate = ((n - t.ranks[3]) / n) * 100;
      return { ...t, n, avgRank, topRate, avoidLastRate };
    }).sort((a, b) => b.total - a.total);
    teams.forEach((t, idx) => { t.standing = idx + 1; });
    const teamById = {};
    teams.forEach(t => { teamById[t.id] = t; });

    return { players, playerByName, teams, teamById, seatSummary, h2h, allGamesFlat, rounds: data.rounds };
  }

  const DATA = buildAnalytics(RAW_DATA);

  // Application State
  const state = {
    activeTab: "overview",
    unitMode: "excel", // 'excel' | 'pt'
    overviewChartMode: "cum", // 'cum' | 'delta'
    playersSortKey: "total",
    playersSortDir: "desc",
    playersTeamFilter: "all",
    playersSearch: "",
    selectedChartPlayers: DATA.players.slice(0, 4).map(p => p.name),
    rankingsCategory: "all", // 'all' | 'score' | 'rank' | 'record' | 'seat'
    rankingsFocusId: "total",
    rankingsCardShowAll: false,
    rankingsTeamFilter: "all",
    matrixPreset: "offenseDefense", // 'offenseDefense' | 'momentum' | 'volatility' | 'rankRaw' | 'custom'
    matrixCustomX: "total",
    matrixCustomY: "avgRaw",
    matrixTeamFilter: "all",
    matrixHighlightPlayer: null,
    matchesRoundFilter: "all",
    matchesPlayerFilter: "all",
    matchesTableFilter: "all",
    matchesTobiOnly: false,
    seatTableMetric: "count", // 'count' | 'avgRank' | 'total'
    h2hMetric: "record", // 'record' | 'diff' | 'meetings'
    h2hSelectedPair: null, // [playerA, playerB]
    modalPlayer: null
  };

  // Formatting Helpers
  function fmtScore(val, showSign = true) {
    const sign = val > 0 ? (showSign ? "+" : "") : (val < 0 ? "-" : "");
    const abs = Math.abs(val);
    if (state.unitMode === "pt") {
      return sign + (abs / 10).toFixed(1) + "pt";
    }
    return sign + Math.round(abs).toLocaleString("ja-JP");
  }

  function fmtScoreAvg(val, showSign = true) {
    const sign = val > 0 ? (showSign ? "+" : "") : (val < 0 ? "-" : "");
    const abs = Math.abs(val);
    if (state.unitMode === "pt") {
      return sign + (abs / 10).toFixed(1) + "pt";
    }
    return sign + abs.toFixed(1);
  }

  function fmtRaw(val) {
    if (state.unitMode === "pt") {
      return (Math.round(val) * 100).toLocaleString("ja-JP") + "点";
    }
    return Math.round(val).toString();
  }

  function fmtRawAvg(val) {
    if (state.unitMode === "pt") {
      return Math.round(val * 100).toLocaleString("ja-JP") + "点";
    }
    return val.toFixed(1);
  }

  function scoreClass(val) {
    if (val > 0) return "score-pos";
    if (val < 0) return "score-neg";
    return "score-zero";
  }

  function esc(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function teamBadge(teamId, teamName) {
    const color = TEAM_COLORS[teamId];
    return `<span class="inline-flex items-center gap-1.5 text-xs px-2 py-0.5 rounded-full border border-[var(--card-border)] bg-[var(--content)] whitespace-nowrap">
      <span class="w-2 h-2 rounded-full shrink-0" style="background-color:${color}"></span>
      <span>${esc(teamName)}</span>
    </span>`;
  }

  function rankBadge(rank) {
    const styles = {
      1: "background-color: color-mix(in srgb, var(--success) 16%, transparent); color: var(--success); border-color: color-mix(in srgb, var(--success) 35%, transparent);",
      2: "background-color: color-mix(in srgb, var(--chart-1) 14%, transparent); color: var(--chart-1); border-color: color-mix(in srgb, var(--chart-1) 30%, transparent);",
      3: "background-color: color-mix(in srgb, var(--warning) 16%, transparent); color: var(--warning); border-color: color-mix(in srgb, var(--warning) 35%, transparent);",
      4: "background-color: color-mix(in srgb, var(--error) 15%, transparent); color: var(--error); border-color: color-mix(in srgb, var(--error) 35%, transparent);"
    };
    const fallbackStyle = "background-color: var(--content); color: var(--muted-foreground); border-color: var(--card-border);";
    return `<span class="inline-flex items-center justify-center w-6 h-6 rounded-md text-xs font-bold border tabular-nums" style="${styles[rank] || fallbackStyle}">${rank}</span>`;
  }

  function seatBadge(seat) {
    return `<span class="inline-flex items-center justify-center w-6 h-6 rounded text-xs font-semibold border border-[var(--card-border)] bg-[var(--content)] text-[var(--foreground)]">${seat}</span>`;
  }

  function rankDistBar(ranks, total) {
    const colors = ["var(--success)", "var(--chart-1)", "var(--warning)", "var(--error)"];
    const segs = ranks.map((cnt, i) => {
      if (!cnt) return "";
      const pct = (cnt / total) * 100;
      return `<div style="width:${pct}%; background-color:${colors[i]};" title="${i+1}着: ${cnt}回 (${pct.toFixed(1)}%)"></div>`;
    }).join("");
    return `<div class="flex h-2 w-24 sm:w-28 rounded-full overflow-hidden bg-[var(--secondary)]">${segs}</div>`;
  }

  // Interactive SVG Line Chart Builder
  function renderLineChartSVG(config) {
    // config: { id, labels, series: [{ name, color, values, dashed }], height, zeroLine }
    const W = 760;
    const H = config.height || 260;
    const pad = { top: 20, right: 24, bottom: 32, left: 62 };
    const innerW = W - pad.left - pad.right;
    const innerH = H - pad.top - pad.bottom;

    const allVals = config.series.flatMap(s => s.values);
    allVals.push(0);
    let minV = Math.min(...allVals);
    let maxV = Math.max(...allVals);
    if (minV === maxV) { minV -= 100; maxV += 100; }
    const span = maxV - minV;
    minV = Math.floor((minV - span * 0.1) / 100) * 100;
    maxV = Math.ceil((maxV + span * 0.1) / 100) * 100;

    const xPos = i => pad.left + (i / Math.max(1, config.labels.length - 1)) * innerW;
    const yPos = v => pad.top + ((maxV - v) / (maxV - minV)) * innerH;

    // Grid lines (5 ticks)
    const ticks = 5;
    let gridHtml = "";
    for (let i = 0; i <= ticks; i++) {
      const v = minV + ((maxV - minV) * i) / ticks;
      const y = yPos(v);
      gridHtml += `<line x1="${pad.left}" y1="${y.toFixed(1)}" x2="${W - pad.right}" y2="${y.toFixed(1)}" stroke="var(--card-border)" stroke-width="1" stroke-dasharray="3 3" />`;
      gridHtml += `<text x="${pad.left - 8}" y="${(y + 4).toFixed(1)}" text-anchor="end" fill="var(--muted-foreground)" font-size="12" class="tabular-nums">${esc(fmtScore(Math.round(v), true))}</text>`;
    }

    // Zero line emphasized
    const y0 = yPos(0);
    if (y0 >= pad.top && y0 <= H - pad.bottom) {
      gridHtml += `<line x1="${pad.left}" y1="${y0.toFixed(1)}" x2="${W - pad.right}" y2="${y0.toFixed(1)}" stroke="var(--muted-foreground)" stroke-width="1.2" opacity="0.6" />`;
    }

    // X labels
    let xAxisHtml = "";
    config.labels.forEach((lb, i) => {
      const x = xPos(i);
      xAxisHtml += `<text x="${x.toFixed(1)}" y="${H - 8}" text-anchor="middle" fill="var(--muted-foreground)" font-size="12">${esc(lb)}</text>`;
    });

    // Series paths & dots
    let seriesHtml = "";
    config.series.forEach(s => {
      const pts = s.values.map((v, i) => `${xPos(i).toFixed(1)},${yPos(v).toFixed(1)}`).join(" ");
      seriesHtml += `<polyline fill="none" stroke="${s.color}" stroke-width="${s.width || 2.5}" stroke-linejoin="round" stroke-linecap="round" ${s.dashed ? 'stroke-dasharray="5 4"' : ""} points="${pts}" />`;
      s.values.forEach((v, i) => {
        seriesHtml += `<circle cx="${xPos(i).toFixed(1)}" cy="${yPos(v).toFixed(1)}" r="3.5" fill="${s.color}" stroke="var(--card)" stroke-width="1.5" />`;
      });
    });

    // Interactive hover columns
    let hoverHtml = "";
    const colW = innerW / Math.max(1, config.labels.length - 1);
    config.labels.forEach((lb, i) => {
      const cx = xPos(i);
      const rx = Math.max(pad.left, cx - colW / 2);
      const rw = Math.min(W - pad.right, cx + colW / 2) - rx;
      hoverHtml += `<rect x="${rx.toFixed(1)}" y="${pad.top}" width="${Math.max(10, rw).toFixed(1)}" height="${innerH}" fill="transparent" class="cursor-pointer chart-hover-zone" data-chart-id="${esc(config.id)}" data-idx="${i}" />`;
    });

    return `
      <div class="w-full overflow-x-auto">
        <svg viewBox="0 0 ${W} ${H}" class="w-full min-w-[560px] h-auto block" role="img" aria-label="${esc(config.ariaLabel || 'スコア推移グラフ')}">
          ${gridHtml}
          ${xAxisHtml}
          <line id="crosshair-${esc(config.id)}" x1="0" y1="${pad.top}" x2="0" y2="${H - pad.bottom}" stroke="var(--foreground)" stroke-width="1" stroke-dasharray="3 3" opacity="0" />
          ${seriesHtml}
          ${hoverHtml}
        </svg>
      </div>
    `;
  }

  // Store active chart tooltip metadata
  let activeChartConfigs = {};

  function bindChartTooltips() {
    const tooltip = document.getElementById("chart-tooltip");
    document.querySelectorAll(".chart-hover-zone").forEach(el => {
      el.addEventListener("mousemove", e => {
        const cid = el.dataset.chartId;
        const idx = Number(el.dataset.idx);
        const cfg = activeChartConfigs[cid];
        if (!cfg) return;

        const ch = document.getElementById("crosshair-" + cid);
        if (ch) {
          const x = Number(el.getAttribute("x")) + Number(el.getAttribute("width")) / 2;
          const W = 760, padL = 62, padR = 24;
          const exactX = padL + (idx / Math.max(1, cfg.labels.length - 1)) * (W - padL - padR);
          ch.setAttribute("x1", exactX.toFixed(1));
          ch.setAttribute("x2", exactX.toFixed(1));
          ch.setAttribute("opacity", "0.45");
        }

        const rows = cfg.series
          .map(s => ({ name: s.name, color: s.color, val: s.values[idx], delta: idx > 0 && s.deltas ? s.deltas[idx - 1] : null }))
          .sort((a, b) => b.val - a.val);

        tooltip.innerHTML = `
          <div class="font-semibold mb-1.5 pb-1 border-b border-[var(--card-border)]">${esc(cfg.labels[idx])}</div>
          <div class="space-y-1">
            ${rows.map(r => `
              <div class="flex items-center justify-between gap-4 tabular-nums">
                <span class="flex items-center gap-1.5">
                  <span class="w-2 h-2 rounded-full shrink-0" style="background-color:${r.color}"></span>
                  <span>${esc(r.name)}</span>
                </span>
                <span class="font-semibold ${scoreClass(r.val)}">${esc(fmtScore(r.val))}${r.delta !== null ? ` <span class="text-[var(--muted-foreground)] font-normal">(${esc(fmtScore(r.delta))})</span>` : ""}</span>
              </div>
            `).join("")}
          </div>
        `;
        tooltip.classList.remove("hidden");
        const tw = tooltip.offsetWidth;
        const th = tooltip.offsetHeight;
        let left = e.clientX + 14;
        let top = e.clientY - 12;
        if (left + tw > window.innerWidth - 12) left = e.clientX - tw - 14;
        if (top + th > window.innerHeight - 12) top = window.innerHeight - th - 12;
        if (top < 12) top = 12;
        tooltip.style.left = left + "px";
        tooltip.style.top = top + "px";
      });
      el.addEventListener("mouseleave", () => {
        tooltip.classList.add("hidden");
        const ch = document.getElementById("crosshair-" + el.dataset.chartId);
        if (ch) ch.setAttribute("opacity", "0");
      });
    });
  }

  // ==================== TAB 1: OVERVIEW ====================
  function renderOverview() {
    const champTeam = DATA.teams[0];
    const runnerUpTeam = DATA.teams[1];
    const mvp = DATA.players[0];
    const bestGame = DATA.allGamesFlat.reduce((best, g) => g.raw > best.raw ? g : best, DATA.allGamesFlat[0]);
    const worstGame = DATA.allGamesFlat.reduce((worst, g) => g.raw < worst.raw ? g : worst, DATA.allGamesFlat[0]);
    const zeroLastPlayers = DATA.players.filter(p => p.ranks[3] === 0);
    const maxTopsCount = Math.max(...DATA.players.map(p => p.ranks[0]));
    const topKings = DATA.players.filter(p => p.ranks[0] === maxTopsCount);
    const totalTobi = DATA.allGamesFlat.filter(g => g.raw < 0).length;

    const labels = state.overviewChartMode === "cum"
      ? ["開始", "1回戦", "2回戦", "3回戦", "4回戦", "5回戦", "6回戦", "7回戦", "8回戦"]
      : ["1回戦", "2回戦", "3回戦", "4回戦", "5回戦", "6回戦", "7回戦", "8回戦"];

    const teamChartCfg = {
      id: "overview-teams",
      ariaLabel: "チームスコア推移",
      labels,
      height: 270,
      series: DATA.teams.map(t => ({
        name: `${t.name} (${t.members.join("・")})`,
        color: TEAM_COLORS[t.id],
        values: state.overviewChartMode === "cum" ? t.cumSeries : t.roundDeltas,
        deltas: state.overviewChartMode === "cum" ? t.roundDeltas : null
      }))
    };
    activeChartConfigs["overview-teams"] = teamChartCfg;

    return `
      <!-- KPI Cards -->
      <section class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
        <div class="surface-card p-4 space-y-1.5">
          <div class="text-xs text-[var(--muted-foreground)] font-medium">優勝チーム</div>
          <div class="flex items-baseline justify-between gap-2">
            <div class="text-lg font-bold flex items-center gap-2">
              <span class="w-2.5 h-2.5 rounded-full" style="background-color:${TEAM_COLORS[champTeam.id]}"></span>
              ${esc(champTeam.name)}
            </div>
            <div class="text-lg font-bold tabular-nums ${scoreClass(champTeam.total)}">${esc(fmtScore(champTeam.total))}</div>
          </div>
          <div class="text-xs text-[var(--muted-foreground)]">
            ${champTeam.members.map(m => `<button type="button" class="player-link font-medium text-[var(--foreground)]" data-open-player="${esc(m)}">${esc(m)}</button>`).join("・")}（2位と${esc(fmtScore(champTeam.total - runnerUpTeam.total, false))}差）
          </div>
        </div>

        <div class="surface-card p-4 space-y-1.5">
          <div class="text-xs text-[var(--muted-foreground)] font-medium">個人総合1位 (MVP)</div>
          <div class="flex items-baseline justify-between gap-2">
            <button type="button" class="text-lg font-bold player-link" data-open-player="${esc(mvp.name)}">${esc(mvp.name)}</button>
            <div class="text-lg font-bold tabular-nums ${scoreClass(mvp.total)}">${esc(fmtScore(mvp.total))}</div>
          </div>
          <div class="text-xs text-[var(--muted-foreground)]">
            ${esc(mvp.teamName)}・平均着順 ${mvp.avgRank.toFixed(2)}（1着${mvp.ranks[0]}回 / 連対率${mvp.rentaiRate.toFixed(0)}%）
          </div>
        </div>

        <div class="surface-card p-4 space-y-1.5">
          <div class="text-xs text-[var(--muted-foreground)] font-medium">半荘最高素点</div>
          <div class="flex items-baseline justify-between gap-2">
            <button type="button" class="text-lg font-bold player-link" data-open-player="${esc(bestGame.player)}">${esc(bestGame.player)}</button>
            <div class="text-lg font-bold tabular-nums score-pos">${esc(fmtRaw(bestGame.raw))}</div>
          </div>
          <div class="text-xs text-[var(--muted-foreground)]">
            ${bestGame.round}回戦 ${bestGame.table}卓（${bestGame.seat}家）／合計 ${esc(fmtScore(bestGame.total))}
          </div>
        </div>

        <div class="surface-card p-4 space-y-1.5">
          <div class="text-xs text-[var(--muted-foreground)] font-medium">ラス回避王</div>
          <div class="flex items-baseline justify-between gap-2">
            <button type="button" class="text-lg font-bold player-link" data-open-player="${esc(zeroLastPlayers[0].name)}">${esc(zeroLastPlayers.map(p => p.name).join("・"))}</button>
            <div class="text-lg font-bold tabular-nums score-pos">100%</div>
          </div>
          <div class="text-xs text-[var(--muted-foreground)]">
            全8半荘で4着0回（平均着順 ${zeroLastPlayers[0].avgRank.toFixed(2)}）
          </div>
        </div>
      </section>

      <!-- Team Trajectory Chart -->
      <section class="surface-card p-4 sm:p-5 space-y-4">
        <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div>
            <h2 class="text-base font-bold">チームスコア推移（1回戦〜8回戦）</h2>
            <p class="text-xs text-[var(--muted-foreground)]">4回戦でチーム1が独走するも、7〜8回戦でチーム2が再逆転して優勝</p>
          </div>
          <div class="inline-flex rounded-lg border border-[var(--border)] bg-[var(--content)] p-0.5 text-xs self-start">
            <button type="button" data-overview-chart="cum" class="px-2.5 py-1 rounded-md font-medium ${state.overviewChartMode === 'cum' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">累計推移</button>
            <button type="button" data-overview-chart="delta" class="px-2.5 py-1 rounded-md font-medium ${state.overviewChartMode === 'delta' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">回戦別収支</button>
          </div>
        </div>

        <div class="flex flex-wrap items-center gap-x-4 gap-y-1.5 text-xs">
          ${DATA.teams.map(t => `
            <span class="inline-flex items-center gap-1.5">
              <span class="w-2.5 h-2.5 rounded-full" style="background-color:${TEAM_COLORS[t.id]}"></span>
              <span class="font-medium">${esc(t.name)}</span>
              <span class="tabular-nums ${scoreClass(t.total)}">${esc(fmtScore(t.total))}</span>
            </span>
          `).join("")}
        </div>

        ${renderLineChartSVG(teamChartCfg)}
      </section>

      <!-- Side by Side: Team Standings & Individual Top 6 -->
      <section class="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <!-- Team Standings -->
        <div class="surface-card p-4 sm:p-5 space-y-3">
          <div class="flex items-center justify-between">
            <h2 class="text-base font-bold">チーム総合順位</h2>
            <button type="button" data-jump-tab="teams" class="text-xs text-[var(--link)] hover:underline">チーム詳細 →</button>
          </div>
          <div class="space-y-2.5">
            ${DATA.teams.map(t => {
              const maxAbs = Math.max(...DATA.teams.map(x => Math.abs(x.total)));
              const barW = Math.round((Math.abs(t.total) / maxAbs) * 100);
              return `
                <div class="subtle-box p-3 space-y-2">
                  <div class="flex items-center justify-between gap-2">
                    <div class="flex items-center gap-2 min-w-0">
                      ${rankBadge(t.standing)}
                      <span class="w-2.5 h-2.5 rounded-full shrink-0" style="background-color:${TEAM_COLORS[t.id]}"></span>
                      <span class="font-bold">${esc(t.name)}</span>
                      <span class="text-xs text-[var(--muted-foreground)] truncate">${t.members.map(m => `<button type="button" class="player-link" data-open-player="${esc(m)}">${esc(m)}</button>`).join("・")}</span>
                    </div>
                    <span class="font-bold tabular-nums shrink-0 ${scoreClass(t.total)}">${esc(fmtScore(t.total))}</span>
                  </div>
                  <div class="flex items-center gap-2">
                    <div class="flex-1 h-1.5 rounded-full bg-[var(--secondary)] overflow-hidden">
                      <div class="h-full rounded-full" style="width:${barW}%; background-color:${t.total >= 0 ? 'var(--success)' : 'var(--error)'}"></div>
                    </div>
                    <span class="text-xs text-[var(--muted-foreground)] tabular-nums shrink-0">平均着順 ${t.avgRank.toFixed(2)}</span>
                  </div>
                </div>
              `;
            }).join("")}
          </div>
        </div>

        <!-- Individual Standings Summary -->
        <div class="surface-card p-4 sm:p-5 space-y-3">
          <div class="flex items-center justify-between">
            <h2 class="text-base font-bold">個人ランキング（全12名）</h2>
            <button type="button" data-jump-tab="players" class="text-xs text-[var(--link)] hover:underline">詳細データ →</button>
          </div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs border-collapse">
              <thead>
                <tr class="border-b border-[var(--border)] text-[var(--muted-foreground)] text-left">
                  <th class="py-1.5 pr-2 font-medium">位</th>
                  <th class="py-1.5 pr-2 font-medium">名前</th>
                  <th class="py-1.5 pr-2 font-medium">チーム</th>
                  <th class="py-1.5 pr-2 font-medium text-right">合計点</th>
                  <th class="py-1.5 pr-2 font-medium text-right">平均着順</th>
                  <th class="py-1.5 font-medium text-right">1-2-3-4</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-[var(--card-border)]">
                ${DATA.players.map(p => `
                  <tr class="hover:bg-[var(--content)] transition-colors">
                    <td class="py-1.5 pr-2 font-bold tabular-nums">${p.standing}</td>
                    <td class="py-1.5 pr-2 font-semibold">
                      <button type="button" class="player-link" data-open-player="${esc(p.name)}">${esc(p.name)}</button>
                    </td>
                    <td class="py-1.5 pr-2">
                      <span class="inline-flex items-center gap-1 text-[var(--muted-foreground)]">
                        <span class="w-2 h-2 rounded-full" style="background-color:${TEAM_COLORS[p.teamId]}"></span>${esc(p.teamName)}
                      </span>
                    </td>
                    <td class="py-1.5 pr-2 text-right font-bold tabular-nums ${scoreClass(p.total)}">${esc(fmtScore(p.total))}</td>
                    <td class="py-1.5 pr-2 text-right tabular-nums">${p.avgRank.toFixed(2)}</td>
                    <td class="py-1.5 text-right tabular-nums text-[var(--muted-foreground)]">${p.ranks.join("-")}</td>
                  </tr>
                `).join("")}
              </tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- Tournament Topics / Special Records -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <div class="flex flex-wrap items-center justify-between gap-2">
          <h2 class="text-base font-bold">大会トピックス・記録集</h2>
          <div class="flex flex-wrap items-center gap-3 text-xs">
            <button type="button" data-jump-tab="matrix" class="text-[var(--link)] hover:underline">立ち位置マトリクス →</button>
            <button type="button" data-jump-tab="rankings" class="text-[var(--link)] hover:underline">全20指標のランキング →</button>
          </div>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
          <div class="subtle-box p-3 space-y-1">
            <div class="text-[var(--muted-foreground)]">最多トップ（1着回数）</div>
            <div class="font-bold text-sm">
              ${topKings.map(p => `<button type="button" class="player-link" data-open-player="${esc(p.name)}">${esc(p.name)}</button>`).join("・")}
              <span class="score-pos ml-1">${maxTopsCount}回 (50.0%)</span>
            </div>
            <div class="text-[var(--muted-foreground)]">ktgrは5〜8回戦で驚異の4連勝</div>
          </div>
          <div class="subtle-box p-3 space-y-1">
            <div class="text-[var(--muted-foreground)]">三つ巴の個人首位争い</div>
            <div class="font-bold text-sm tabular-nums">1位〜3位差 ${esc(fmtScore(DATA.players[0].total - DATA.players[2].total, false))}</div>
            <div class="text-[var(--muted-foreground)]">szk・ktgr・stが僅差で競合</div>
          </div>
          <div class="subtle-box p-3 space-y-1">
            <div class="text-[var(--muted-foreground)]">飛び（箱下）発生数</div>
            <div class="font-bold text-sm tabular-nums score-neg">全${totalTobi}回発生</div>
            <div class="text-[var(--muted-foreground)]">最小素点: <button type="button" class="player-link font-medium text-[var(--foreground)]" data-open-player="${esc(worstGame.player)}">${esc(worstGame.player)}</button> ${esc(fmtRaw(worstGame.raw))}（${worstGame.round}回戦）</div>
          </div>
          <div class="subtle-box p-3 space-y-1">
            <div class="text-[var(--muted-foreground)]">座順バイアス（起家有利）</div>
            <div class="font-bold text-sm">東家トップ率 <span class="score-pos">41.7%</span></div>
            <div class="text-[var(--muted-foreground)]">東家平均着順 2.13 vs 南家 2.83</div>
          </div>
        </div>
      </section>
    `;
  }

  // ==================== TAB 2: PLAYERS ====================
  function renderPlayers() {
    let filtered = DATA.players.filter(p => {
      if (state.playersTeamFilter !== "all" && String(p.teamId) !== state.playersTeamFilter) return false;
      if (state.playersSearch && !p.name.toLowerCase().includes(state.playersSearch.trim().toLowerCase())) return false;
      return true;
    });

    const dir = state.playersSortDir === "asc" ? 1 : -1;
    filtered.sort((a, b) => {
      const k = state.playersSortKey;
      if (k === "name" || k === "teamName") return a[k].localeCompare(b[k], "ja") * dir;
      if (k === "r1") return (a.ranks[0] - b.ranks[0]) * dir;
      if (k === "r4") return (a.ranks[3] - b.ranks[3]) * dir;
      return ((a[k] ?? 0) - (b[k] ?? 0)) * dir;
    });

    const chartPlayers = state.selectedChartPlayers
      .map(n => DATA.playerByName[n])
      .filter(Boolean);

    const playerChartCfg = {
      id: "players-cum",
      ariaLabel: "個人累計スコア推移",
      labels: ["開始", "1回戦", "2回戦", "3回戦", "4回戦", "5回戦", "6回戦", "7回戦", "8回戦"],
      height: 260,
      series: chartPlayers.map((p, idx) => ({
        name: `${p.name} (${p.teamName})`,
        color: PLAYER_PALETTE[idx % PLAYER_PALETTE.length],
        values: p.cumSeries,
        deltas: p.roundTotals,
        dashed: idx >= 6
      }))
    };
    activeChartConfigs["players-cum"] = playerChartCfg;

    const sortArrow = key => {
      if (state.playersSortKey !== key) return `<span class="opacity-35 ml-0.5">↕</span>`;
      return `<span class="text-[var(--primary)] ml-0.5">${state.playersSortDir === "asc" ? "↑" : "↓"}</span>`;
    };

    return `
      <!-- Personal Score Progression Chart -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div>
            <h2 class="text-base font-bold">個人累計スコア推移比較</h2>
            <p class="text-xs text-[var(--muted-foreground)]">選手チップをクリックしてグラフの表示対象を自由に切り替えられます</p>
          </div>
          <div class="flex flex-wrap gap-1.5 text-xs">
            <button type="button" data-chart-preset="top4" class="px-2.5 py-1 rounded-md border border-[var(--border)] bg-[var(--content)] hover:bg-[var(--secondary)]">上位4名</button>
            <button type="button" data-chart-preset="bottom4" class="px-2.5 py-1 rounded-md border border-[var(--border)] bg-[var(--content)] hover:bg-[var(--secondary)]">下位4名</button>
            <button type="button" data-chart-preset="all" class="px-2.5 py-1 rounded-md border border-[var(--border)] bg-[var(--content)] hover:bg-[var(--secondary)]">全員</button>
          </div>
        </div>

        <div class="flex flex-wrap gap-1.5">
          ${DATA.players.map(p => {
            const idx = state.selectedChartPlayers.indexOf(p.name);
            const active = idx !== -1;
            const dotColor = active ? PLAYER_PALETTE[idx % PLAYER_PALETTE.length] : "var(--border)";
            return `
              <button type="button" data-toggle-chart-player="${esc(p.name)}"
                class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs border transition-colors ${active ? 'border-[var(--primary)] bg-[var(--secondary)] text-[var(--foreground)] font-semibold' : 'border-[var(--card-border)] bg-[var(--content)] text-[var(--muted-foreground)]'}">
                <span class="w-2 h-2 rounded-full" style="background-color:${dotColor}"></span>
                ${esc(p.name)}
              </button>
            `;
          }).join("")}
        </div>

        ${chartPlayers.length ? renderLineChartSVG(playerChartCfg) : `<div class="py-10 text-center text-xs text-[var(--muted-foreground)]">上の選手チップを1名以上選択してください</div>`}
      </section>

      <!-- Leaderboard Controls & Full Table -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div class="flex flex-wrap items-center gap-1.5 text-xs">
            ${["all", "1", "2", "3", "4"].map(tid => {
              const label = tid === "all" ? "全チーム" : `チーム${tid}`;
              const active = state.playersTeamFilter === tid;
              return `<button type="button" data-player-team-filter="${tid}" class="px-2.5 py-1 rounded-md border transition-colors ${active ? 'bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold' : 'bg-[var(--content)] text-[var(--muted-foreground)] border-[var(--card-border)] hover:text-[var(--foreground)]'}">${label}</button>`;
            }).join("")}
          </div>
          <input id="player-search-input" type="search" value="${esc(state.playersSearch)}" placeholder="選手名で絞り込み..."
            class="text-xs px-3 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)] placeholder:text-[var(--placeholder)] focus:outline-none focus:ring-2 focus:ring-[var(--primary)] w-full sm:w-48" />
        </div>

        <div class="overflow-x-auto">
          <table class="w-full text-xs border-collapse min-w-[820px]">
            <thead>
              <tr class="border-b border-[var(--border)] text-[var(--muted-foreground)] text-left">
                <th class="py-2 pr-2 font-medium th-sort" data-sort="standing">順位${sortArrow("standing")}</th>
                <th class="py-2 pr-3 font-medium th-sort" data-sort="name">選手名${sortArrow("name")}</th>
                <th class="py-2 pr-3 font-medium th-sort" data-sort="teamName">チーム${sortArrow("teamName")}</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="total">合計点${sortArrow("total")}</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="avgTotal">平均点${sortArrow("avgTotal")}</th>
                <th class="py-2 pr-3 font-medium">着順分布 (1-2-3-4)</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="avgRank">平均着順${sortArrow("avgRank")}</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="topRate">トップ率${sortArrow("topRate")}</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="rentaiRate">連対率${sortArrow("rentaiRate")}</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="avoidLastRate">ラス回避${sortArrow("avoidLastRate")}</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="avgRaw">平均素点${sortArrow("avgRaw")}</th>
                <th class="py-2 pr-3 font-medium text-right th-sort" data-sort="maxRaw">最高素点${sortArrow("maxRaw")}</th>
                <th class="py-2 font-medium text-right th-sort" data-sort="tobiCount">飛び${sortArrow("tobiCount")}</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-[var(--card-border)]">
              ${filtered.map(p => `
                <tr class="hover:bg-[var(--content)] transition-colors">
                  <td class="py-2.5 pr-2 font-bold tabular-nums">${rankBadge(p.standing <= 4 ? p.standing : p.standing)}</td>
                  <td class="py-2.5 pr-3 font-bold text-sm">
                    <button type="button" class="player-link" data-open-player="${esc(p.name)}">${esc(p.name)}</button>
                  </td>
                  <td class="py-2.5 pr-3">${teamBadge(p.teamId, p.teamName)}</td>
                  <td class="py-2.5 pr-3 text-right font-bold text-sm tabular-nums ${scoreClass(p.total)}">${esc(fmtScore(p.total))}</td>
                  <td class="py-2.5 pr-3 text-right tabular-nums ${scoreClass(p.avgTotal)}">${esc(fmtScoreAvg(p.avgTotal))}</td>
                  <td class="py-2.5 pr-3">
                    <div class="flex items-center gap-2">
                      ${rankDistBar(p.ranks, p.n)}
                      <span class="tabular-nums text-[var(--muted-foreground)]">${p.ranks.join("-")}</span>
                    </div>
                  </td>
                  <td class="py-2.5 pr-3 text-right font-semibold tabular-nums">${p.avgRank.toFixed(3)}</td>
                  <td class="py-2.5 pr-3 text-right tabular-nums">${p.topRate.toFixed(1)}%</td>
                  <td class="py-2.5 pr-3 text-right tabular-nums">${p.rentaiRate.toFixed(1)}%</td>
                  <td class="py-2.5 pr-3 text-right tabular-nums ${p.avoidLastRate === 100 ? 'score-pos font-bold' : ''}">${p.avoidLastRate.toFixed(1)}%</td>
                  <td class="py-2.5 pr-3 text-right tabular-nums">${esc(fmtRawAvg(p.avgRaw))}</td>
                  <td class="py-2.5 pr-3 text-right tabular-nums">${esc(fmtRaw(p.maxRaw))}</td>
                  <td class="py-2.5 text-right tabular-nums ${p.tobiCount > 0 ? 'score-neg font-semibold' : 'text-[var(--muted-foreground)]'}">${p.tobiCount}回</td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
        <div class="text-xs text-[var(--muted-foreground)]">
          ※ 着順分布バーの色: <span style="color:var(--success)">■</span>1着 / <span style="color:var(--chart-1)">■</span>2着 / <span style="color:var(--warning)">■</span>3着 / <span style="color:var(--error)">■</span>4着。行の選手名をクリックすると全8半荘の詳細と相性データを確認できます。
        </div>
      </section>
    `;
  }

  // ==================== TAB 2.5: METRIC RANKINGS ====================
  const RANKING_CATEGORIES = [
    { id: "all", label: "すべて" },
    { id: "score", label: "総合・得点" },
    { id: "rank", label: "着順・安定性" },
    { id: "record", label: "爆発力・記録" },
    { id: "seat", label: "座順別" }
  ];

  const RANKING_METRICS = [
    // 総合・得点
    {
      id: "total",
      category: "score",
      title: "総合合計点",
      desc: "全8半荘の最終累計スコア",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.total,
      format: v => fmtScore(v, true),
      formatDiff: d => fmtScore(d, true),
      sub: p => `平均着順 ${p.avgRank.toFixed(2)}`,
      valueClass: v => scoreClass(v)
    },
    {
      id: "avgTotal",
      category: "score",
      title: "1半荘 平均点",
      desc: "1半荘あたりの平均収支",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.avgTotal,
      format: v => fmtScoreAvg(v, true),
      formatDiff: d => fmtScoreAvg(d, true),
      sub: p => `合計 ${fmtScore(p.total)}`,
      valueClass: v => scoreClass(v)
    },
    {
      id: "avgRaw",
      category: "score",
      title: "平均素点",
      desc: "ウマ・オカ抜きの純粋な平均持ち点",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.avgRaw,
      format: v => fmtRawAvg(v),
      formatDiff: d => (d >= 0 ? "+" : "-") + fmtRawAvg(Math.abs(d)),
      sub: p => `最高 ${fmtRaw(p.maxRaw)}`,
      valueClass: v => v >= 250 ? "score-pos" : "score-neg"
    },
    {
      id: "firstHalfTotal",
      category: "score",
      title: "前半戦スコア (1〜4回戦)",
      desc: "折り返し時点の累計スコア",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.firstHalfTotal,
      format: v => fmtScore(v, true),
      formatDiff: d => fmtScore(d, true),
      sub: p => `後半 ${fmtScore(p.secondHalfTotal)}`,
      valueClass: v => scoreClass(v)
    },
    {
      id: "secondHalfTotal",
      category: "score",
      title: "後半戦スコア (5〜8回戦)",
      desc: "終盤4半荘の追い上げ・粘り強さ",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.secondHalfTotal,
      format: v => fmtScore(v, true),
      formatDiff: d => fmtScore(d, true),
      sub: p => `前半 ${fmtScore(p.firstHalfTotal)}`,
      valueClass: v => scoreClass(v)
    },
    // 着順・安定性
    {
      id: "avgRank",
      category: "rank",
      title: "平均着順",
      desc: "数値が低いほど高順位を維持",
      dir: "asc",
      barMode: "inverse",
      getValue: p => p.avgRank,
      format: v => v.toFixed(3),
      formatDiff: d => "+" + Math.abs(d).toFixed(3),
      sub: p => p.ranks.join("-"),
      valueClass: v => v <= 2.25 ? "score-pos" : v >= 2.75 ? "score-neg" : ""
    },
    {
      id: "topRate",
      category: "rank",
      title: "トップ率（1着回数）",
      desc: "全8半荘中1着を獲得した割合",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.topRate,
      format: v => v.toFixed(1) + "%",
      formatDiff: d => d.toFixed(1) + "pt",
      sub: p => `${p.ranks[0]}回 / 8戦`,
      valueClass: v => v >= 37.5 ? "score-pos" : ""
    },
    {
      id: "rentaiRate",
      category: "rank",
      title: "連対率（1・2着率）",
      desc: "2着以内に入った割合",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.rentaiRate,
      format: v => v.toFixed(1) + "%",
      formatDiff: d => d.toFixed(1) + "pt",
      sub: p => `${p.ranks[0] + p.ranks[1]}回 / 8戦`,
      valueClass: v => v >= 62.5 ? "score-pos" : ""
    },
    {
      id: "avoidLastRate",
      category: "rank",
      title: "ラス回避率（4着回避）",
      desc: "4着にならなかった割合",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.avoidLastRate,
      format: v => v.toFixed(1) + "%",
      formatDiff: d => d.toFixed(1) + "pt",
      sub: p => `4着 ${p.ranks[3]}回`,
      valueClass: v => v === 100 ? "score-pos" : v <= 62.5 ? "score-neg" : ""
    },
    {
      id: "scoreStdDev",
      category: "rank",
      title: "スコア安定度（ブレの小ささ）",
      desc: "半荘ごとの得点標準偏差が小さい順",
      dir: "asc",
      barMode: "inverse",
      getValue: p => p.scoreStdDev,
      format: v => "±" + fmtScoreAvg(v, false),
      formatDiff: d => "+" + fmtScoreAvg(Math.abs(d), false),
      sub: p => `最大差 ${fmtScore(p.maxTotal - p.minTotal, false)}`,
      valueClass: () => ""
    },
    // 爆発力・記録
    {
      id: "maxRaw",
      category: "record",
      title: "最高半荘 素点",
      desc: "1半荘での最大持ち点記録",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.maxRaw,
      format: v => fmtRaw(v),
      formatDiff: d => "-" + fmtRaw(Math.abs(d)),
      sub: p => p.maxRawGame ? `${p.maxRawGame.round}回戦${p.maxRawGame.table}卓(${p.maxRawGame.seat})` : "",
      valueClass: v => v >= 450 ? "score-pos" : ""
    },
    {
      id: "maxTotal",
      category: "record",
      title: "最高半荘 合計点",
      desc: "順位点込みの1半荘最大スコア",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.maxTotal,
      format: v => fmtScore(v, true),
      formatDiff: d => fmtScore(d, true),
      sub: p => p.maxTotalGame ? `${p.maxTotalGame.round}回戦${p.maxTotalGame.table}卓` : "",
      valueClass: v => scoreClass(v)
    },
    {
      id: "maxTopStreak",
      category: "record",
      title: "最大連続トップ",
      desc: "連続して1着を獲得した最長記録",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.maxTopStreak,
      format: v => `${v}連勝`,
      formatDiff: d => `${d}回`,
      sub: p => `1着計 ${p.ranks[0]}回`,
      valueClass: v => v >= 2 ? "score-pos" : ""
    },
    {
      id: "maxRentaiStreak",
      category: "record",
      title: "最大連続連対",
      desc: "連続して2着以内を維持した最長記録",
      dir: "desc",
      barMode: "positive",
      getValue: p => p.maxRentaiStreak,
      format: v => `${v}連続`,
      formatDiff: d => `${d}回`,
      sub: p => `連対計 ${p.ranks[0] + p.ranks[1]}回`,
      valueClass: v => v >= 4 ? "score-pos" : ""
    },
    {
      id: "tobiCount",
      category: "record",
      title: "飛び（箱下）回数",
      desc: "素点マイナス終了の回数（多い順・参考）",
      dir: "desc",
      barMode: "danger",
      getValue: p => p.tobiCount,
      format: v => `${v}回`,
      formatDiff: d => `${d}回`,
      sub: p => `最低素点 ${fmtRaw(p.minRaw)}`,
      valueClass: v => v > 0 ? "score-neg" : "text-[var(--muted-foreground)]"
    },
    {
      id: "minRaw",
      category: "record",
      title: "最低半荘 素点（参考）",
      desc: "最も素点が低かった半荘（低い順）",
      dir: "asc",
      barMode: "diverging",
      getValue: p => p.minRaw,
      format: v => fmtRaw(v),
      formatDiff: d => "+" + fmtRaw(Math.abs(d)),
      sub: p => p.minRawGame ? `${p.minRawGame.round}回戦${p.minRawGame.table}卓` : "",
      valueClass: v => v < 0 ? "score-neg" : ""
    },
    // 座順別
    {
      id: "eastAvg",
      category: "seat",
      title: "東家 平均点",
      desc: "東家スタート時の1半荘平均スコア",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.eastAvg,
      format: v => fmtScoreAvg(v, true),
      formatDiff: d => fmtScoreAvg(d, true),
      sub: p => `${p.bySeat["東"].count}戦 (着順 ${(p.bySeat["東"].rankSum / p.bySeat["東"].count).toFixed(2)})`,
      valueClass: v => scoreClass(v)
    },
    {
      id: "southAvg",
      category: "seat",
      title: "南家 平均点",
      desc: "南家スタート時の1半荘平均スコア",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.southAvg,
      format: v => fmtScoreAvg(v, true),
      formatDiff: d => fmtScoreAvg(d, true),
      sub: p => `${p.bySeat["南"].count}戦 (着順 ${(p.bySeat["南"].rankSum / p.bySeat["南"].count).toFixed(2)})`,
      valueClass: v => scoreClass(v)
    },
    {
      id: "westAvg",
      category: "seat",
      title: "西家 平均点",
      desc: "西家スタート時の1半荘平均スコア",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.westAvg,
      format: v => fmtScoreAvg(v, true),
      formatDiff: d => fmtScoreAvg(d, true),
      sub: p => `${p.bySeat["西"].count}戦 (着順 ${(p.bySeat["西"].rankSum / p.bySeat["西"].count).toFixed(2)})`,
      valueClass: v => scoreClass(v)
    },
    {
      id: "northAvg",
      category: "seat",
      title: "北家 平均点",
      desc: "北家スタート時の1半荘平均スコア",
      dir: "desc",
      barMode: "diverging",
      getValue: p => p.northAvg,
      format: v => fmtScoreAvg(v, true),
      formatDiff: d => fmtScoreAvg(d, true),
      sub: p => `${p.bySeat["北"].count}戦 (着順 ${(p.bySeat["北"].rankSum / p.bySeat["北"].count).toFixed(2)})`,
      valueClass: v => scoreClass(v)
    }
  ];

  function computeMetricRanking(metric, playerList) {
    const items = playerList.map(p => ({ player: p, value: metric.getValue(p) }));
    items.sort((a, b) => {
      const diff = metric.dir === "asc" ? (a.value - b.value) : (b.value - a.value);
      if (Math.abs(diff) > 1e-9) return diff;
      return a.player.standing - b.player.standing;
    });
    let lastRank = 1;
    items.forEach((it, idx) => {
      if (idx > 0 && Math.abs(it.value - items[idx - 1].value) > 1e-9) {
        lastRank = idx + 1;
      }
      it.rank = lastRank;
    });
    return items;
  }

  function renderMetricBar(metric, value, allValues) {
    if (metric.barMode === "diverging") {
      const maxAbs = Math.max(1, ...allValues.map(Math.abs));
      const pct = Math.min(100, Math.max(2, Math.round((Math.abs(value) / maxAbs) * 100)));
      return `
        <div class="grid grid-cols-2 gap-0.5 h-2 w-full items-center">
          <div class="flex justify-end bg-[var(--secondary)] rounded-l-full h-full overflow-hidden">
            ${value < 0 ? `<div class="h-full rounded-l-full" style="width:${pct}%; background-color:var(--error)"></div>` : ""}
          </div>
          <div class="flex justify-start bg-[var(--secondary)] rounded-r-full h-full overflow-hidden">
            ${value > 0 ? `<div class="h-full rounded-r-full" style="width:${pct}%; background-color:var(--success)"></div>` : ""}
          </div>
        </div>
      `;
    }
    if (metric.barMode === "inverse") {
      const minV = Math.min(...allValues);
      const maxV = Math.max(...allValues);
      const span = Math.max(1e-6, maxV - minV);
      const pct = Math.round((1 - (value - minV) / span) * 85 + 15);
      return `
        <div class="h-2 w-full rounded-full bg-[var(--secondary)] overflow-hidden">
          <div class="h-full rounded-full" style="width:${pct}%; background-color:var(--primary)"></div>
        </div>
      `;
    }
    const maxV = Math.max(1e-6, ...allValues);
    const pct = value <= 0 ? 0 : Math.min(100, Math.max(4, Math.round((value / maxV) * 100)));
    const color = metric.barMode === "danger" ? "var(--error)" : "var(--success)";
    return `
      <div class="h-2 w-full rounded-full bg-[var(--secondary)] overflow-hidden">
        <div class="h-full rounded-full" style="width:${pct}%; background-color:${color}"></div>
      </div>
    `;
  }

  function renderRankings() {
    const targetPlayers = state.rankingsTeamFilter === "all"
      ? DATA.players
      : DATA.players.filter(p => String(p.teamId) === state.rankingsTeamFilter);

    const visibleMetrics = state.rankingsCategory === "all"
      ? RANKING_METRICS
      : RANKING_METRICS.filter(m => m.category === state.rankingsCategory);

    const focusMetric = RANKING_METRICS.find(m => m.id === state.rankingsFocusId) || RANKING_METRICS[0];
    const focusRows = computeMetricRanking(focusMetric, targetPlayers);
    const focusVals = focusRows.map(r => r.value);
    const leaderVal = focusRows.length ? focusRows[0].value : 0;
    const leaderCount = focusRows.filter(r => r.rank === 1).length;

    return `
      <!-- Top Controls: Category, Team Filter, Card Limit -->
      <section class="surface-card p-3.5 sm:p-4 flex flex-col gap-3">
        <div class="flex flex-wrap items-center justify-between gap-2">
          <div class="flex flex-wrap items-center gap-1.5 text-xs">
            ${RANKING_CATEGORIES.map(cat => {
              const cnt = cat.id === "all" ? RANKING_METRICS.length : RANKING_METRICS.filter(m => m.category === cat.id).length;
              const active = state.rankingsCategory === cat.id;
              return `<button type="button" data-ranking-cat="${cat.id}" class="px-2.5 py-1.5 rounded-md border transition-colors ${active ? 'bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold' : 'bg-[var(--content)] text-[var(--muted-foreground)] border-[var(--card-border)] hover:text-[var(--foreground)]'}">${esc(cat.label)} (${cnt})</button>`;
            }).join("")}
          </div>

          <div class="flex flex-wrap items-center gap-2 text-xs">
            <select id="ranking-team-filter" aria-label="チーム絞り込み" class="px-2.5 py-1.5 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)]">
              <option value="all" ${state.rankingsTeamFilter === "all" ? "selected" : ""}>全チーム (12名)</option>
              ${[1,2,3,4].map(tid => `<option value="${tid}" ${state.rankingsTeamFilter === String(tid) ? "selected" : ""}>チーム${tid}のみ</option>`).join("")}
            </select>
            <div class="inline-flex rounded-md border border-[var(--border)] bg-[var(--content)] p-0.5">
              <button type="button" data-ranking-limit="top5" class="px-2 py-1 rounded font-medium ${!state.rankingsCardShowAll ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">各カードTOP5</button>
              <button type="button" data-ranking-limit="all" class="px-2 py-1 rounded font-medium ${state.rankingsCardShowAll ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">全員表示</button>
            </div>
          </div>
        </div>
      </section>

      <!-- Focused Full Ranking Panel -->
      <section id="ranking-focus-panel" class="surface-card p-4 sm:p-5 space-y-4">
        <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 pb-3 border-b border-[var(--card-border)]">
          <div class="space-y-0.5">
            <div class="flex flex-wrap items-center gap-2">
              <span class="text-xs px-2 py-0.5 rounded-full bg-[var(--secondary)] text-[var(--secondary-foreground)] font-medium">詳細フルランキング</span>
              <h2 class="text-base sm:text-lg font-bold">${esc(focusMetric.title)}</h2>
            </div>
            <p class="text-xs text-[var(--muted-foreground)]">${esc(focusMetric.desc)}（同率の場合は同順位表示）</p>
          </div>
          <label class="flex items-center gap-2 text-xs shrink-0">
            <span class="text-[var(--muted-foreground)]">指標を切替</span>
            <select id="ranking-focus-select" class="px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)] font-medium">
              ${RANKING_CATEGORIES.filter(c => c.id !== "all").map(cat => `
                <optgroup label="${esc(cat.label)}">
                  ${RANKING_METRICS.filter(m => m.category === cat.id).map(m =>
                    `<option value="${m.id}" ${m.id === focusMetric.id ? "selected" : ""}>${esc(m.title)}</option>`
                  ).join("")}
                </optgroup>
              `).join("")}
            </select>
          </label>
        </div>

        <div class="space-y-2">
          ${focusRows.map(row => {
            const p = row.player;
            const diff = row.value - leaderVal;
            const isLeader = row.rank === 1;
            return `
              <div class="grid grid-cols-12 items-center gap-2 sm:gap-3 px-2.5 py-2 rounded-lg ${isLeader ? 'bg-[var(--content)] border border-[var(--card-border)]' : 'hover:bg-[var(--content)]'} transition-colors text-xs">
                <div class="col-span-5 sm:col-span-3 flex items-center gap-2 min-w-0">
                  ${rankBadge(row.rank)}
                  <button type="button" class="font-bold text-sm player-link truncate" data-open-player="${esc(p.name)}">${esc(p.name)}</button>
                  <span class="w-2 h-2 rounded-full shrink-0" style="background-color:${TEAM_COLORS[p.teamId]}" title="${esc(p.teamName)}"></span>
                </div>
                <div class="hidden sm:block sm:col-span-4">
                  ${renderMetricBar(focusMetric, row.value, focusVals)}
                </div>
                <div class="col-span-4 sm:col-span-2 text-right font-bold text-sm tabular-nums ${focusMetric.valueClass(row.value)}">
                  ${esc(focusMetric.format(row.value))}
                </div>
                <div class="col-span-3 sm:col-span-3 text-right tabular-nums text-[var(--muted-foreground)] truncate">
                  <span class="hidden md:inline">${esc(focusMetric.sub(p))} ・ </span>
                  <span class="${isLeader ? 'font-semibold text-[var(--foreground)]' : ''}">${isLeader ? (leaderCount > 1 ? "同率1位" : "1位") : esc(focusMetric.formatDiff(diff))}</span>
                </div>
              </div>
            `;
          }).join("")}
        </div>
      </section>

      <!-- All Metric Ranking Cards Grid -->
      <section class="space-y-3">
        <div class="flex items-center justify-between gap-2">
          <h2 class="text-base font-bold">指標別ランキング一覧（${visibleMetrics.length}指標）</h2>
          <span class="text-xs text-[var(--muted-foreground)]">各カードの「詳細バー比較」で上のフルランキングに展開</span>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3.5">
          ${visibleMetrics.map(m => {
            const rows = computeMetricRanking(m, targetPlayers);
            const shown = state.rankingsCardShowAll ? rows : rows.slice(0, 5);
            const allVals = rows.map(r => r.value);
            const isFocused = m.id === focusMetric.id;
            return `
              <article class="surface-card p-4 flex flex-col gap-3 ${isFocused ? 'ring-2 ring-[var(--primary)]' : ''}">
                <div class="flex items-start justify-between gap-2 pb-2 border-b border-[var(--card-border)]">
                  <div class="min-w-0">
                    <h3 class="font-bold text-sm truncate">${esc(m.title)}</h3>
                    <p class="text-xs text-[var(--muted-foreground)] truncate">${esc(m.desc)}</p>
                  </div>
                  <button type="button" data-focus-metric="${m.id}"
                    class="shrink-0 text-xs px-2 py-1 rounded-md border transition-colors ${isFocused ? 'bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold' : 'border-[var(--border)] bg-[var(--content)] text-[var(--muted-foreground)] hover:text-[var(--foreground)]'}">
                    ${isFocused ? "表示中" : "詳細比較"}
                  </button>
                </div>

                <div class="space-y-2 flex-1">
                  ${shown.map(row => {
                    const p = row.player;
                    return `
                      <div class="space-y-1 text-xs">
                        <div class="flex items-center justify-between gap-2">
                          <div class="flex items-center gap-1.5 min-w-0">
                            ${rankBadge(row.rank)}
                            <button type="button" class="font-semibold player-link truncate" data-open-player="${esc(p.name)}">${esc(p.name)}</button>
                            <span class="w-1.5 h-1.5 rounded-full shrink-0" style="background-color:${TEAM_COLORS[p.teamId]}" title="${esc(p.teamName)}"></span>
                            <span class="text-[var(--muted-foreground)] truncate">${esc(m.sub(p))}</span>
                          </div>
                          <span class="font-bold tabular-nums shrink-0 ${m.valueClass(row.value)}">${esc(m.format(row.value))}</span>
                        </div>
                        ${renderMetricBar(m, row.value, allVals)}
                      </div>
                    `;
                  }).join("")}
                </div>
              </article>
            `;
          }).join("")}
        </div>
      </section>
    `;
  }

  // ==================== TAB 2.7: POSITIONING MATRIX ====================
  const MEAN_STD_DEV = DATA.players.reduce((s, p) => s + p.scoreStdDev, 0) / DATA.players.length;

  const MATRIX_AXES = {
    avoidLastRate: {
      id: "avoidLastRate",
      label: "ラス回避率（4着回避）",
      shortLabel: "ラス回避率",
      invert: false,
      ref: 75,
      refLabel: "75%",
      min: 40,
      max: 108,
      getValue: p => p.avoidLastRate,
      format: v => v.toFixed(1) + "%",
      tickFormat: v => Math.round(v) + "%"
    },
    topRate: {
      id: "topRate",
      label: "トップ率（1着率）",
      shortLabel: "トップ率",
      invert: false,
      ref: 25,
      refLabel: "25%",
      min: -6,
      max: 58,
      getValue: p => p.topRate,
      format: v => v.toFixed(1) + "%",
      tickFormat: v => Math.round(v) + "%"
    },
    rentaiRate: {
      id: "rentaiRate",
      label: "連対率（1・2着率）",
      shortLabel: "連対率",
      invert: false,
      ref: 50,
      refLabel: "50%",
      min: 0,
      max: 88,
      getValue: p => p.rentaiRate,
      format: v => v.toFixed(1) + "%",
      tickFormat: v => Math.round(v) + "%"
    },
    firstHalfTotal: {
      id: "firstHalfTotal",
      label: "前半戦スコア（1〜4回戦）",
      shortLabel: "前半戦",
      invert: false,
      ref: 0,
      refLabel: "0",
      getValue: p => p.firstHalfTotal,
      format: v => fmtScore(v, true),
      tickFormat: v => fmtScore(Math.round(v), true)
    },
    secondHalfTotal: {
      id: "secondHalfTotal",
      label: "後半戦スコア（5〜8回戦）",
      shortLabel: "後半戦",
      invert: false,
      ref: 0,
      refLabel: "0",
      getValue: p => p.secondHalfTotal,
      format: v => fmtScore(v, true),
      tickFormat: v => fmtScore(Math.round(v), true)
    },
    total: {
      id: "total",
      label: "総合合計点",
      shortLabel: "総合点",
      invert: false,
      ref: 0,
      refLabel: "0",
      getValue: p => p.total,
      format: v => fmtScore(v, true),
      tickFormat: v => fmtScore(Math.round(v), true)
    },
    scoreStdDev: {
      id: "scoreStdDev",
      label: "スコア標準偏差（荒波度）",
      shortLabel: "荒波度",
      invert: false,
      ref: MEAN_STD_DEV,
      refLabel: "平均",
      min: 100,
      max: 580,
      getValue: p => p.scoreStdDev,
      format: v => "±" + fmtScoreAvg(v, false),
      tickFormat: v => fmtScore(Math.round(v), false)
    },
    avgRank: {
      id: "avgRank",
      label: "平均着順（右／上ほど上位）",
      shortLabel: "平均着順",
      invert: true,
      ref: 2.5,
      refLabel: "2.50",
      min: 1.65,
      max: 3.60,
      getValue: p => p.avgRank,
      format: v => v.toFixed(3),
      tickFormat: v => v.toFixed(2)
    },
    avgRaw: {
      id: "avgRaw",
      label: "平均素点",
      shortLabel: "平均素点",
      invert: false,
      ref: 250,
      refLabel: "原点",
      min: 120,
      max: 400,
      getValue: p => p.avgRaw,
      format: v => fmtRawAvg(v),
      tickFormat: v => fmtRaw(Math.round(v))
    },
    maxRaw: {
      id: "maxRaw",
      label: "最高半荘 素点",
      shortLabel: "最高素点",
      invert: false,
      ref: 400,
      refLabel: "400",
      min: 180,
      max: 690,
      getValue: p => p.maxRaw,
      format: v => fmtRaw(v),
      tickFormat: v => fmtRaw(Math.round(v))
    }
  };

  const MATRIX_PRESETS = [
    {
      id: "offenseDefense",
      label: "攻守バランス",
      title: "攻守バランス（ラス回避率 × トップ率）",
      desc: "右に行くほどラス回避が高く守備力◎、上に行くほどトップ率が高く攻撃力◎。基準線: ラス回避75%超（4着1回以下）・トップ率25%超（1着3回以上）。",
      x: "avoidLastRate",
      y: "topRate",
      strictX: true,
      strictY: true,
      quads: {
        tl: { title: "攻撃特化・爆発型", desc: "トップ率高・ラスもやや多め", tone: "warning" },
        tr: { title: "王者・完全バランス型", desc: "トップ率・ラス回避ともに高水準", tone: "success" },
        bl: { title: "苦戦・立て直し待ち", desc: "トップ不足・ラス回避が課題", tone: "error" },
        br: { title: "守備重視・堅実型", desc: "ラス回避◎・決め手が出れば飛躍", tone: "info" }
      }
    },
    {
      id: "momentum",
      label: "前半 × 後半",
      title: "前半 × 後半 推移（1〜4回戦 × 5〜8回戦）",
      desc: "右に行くほど前半戦好調、上に行くほど後半戦好調。基準線はどちらも収支 0。",
      x: "firstHalfTotal",
      y: "secondHalfTotal",
      quads: {
        tl: { title: "後半大捲り・逆転型", desc: "前半ビハインドから後半で急浮上", tone: "success" },
        tr: { title: "通期安定・強者ゾーン", desc: "前半・後半ともプラス維持", tone: "success" },
        bl: { title: "通期苦戦ゾーン", desc: "前半・後半ともマイナス推移", tone: "error" },
        br: { title: "前半リード・後半失速型", desc: "貯金を作ったが終盤に苦戦", tone: "warning" }
      }
    },
    {
      id: "volatility",
      label: "総合点 × 荒波度",
      title: "総合合計点 × 荒波度（スコア標準偏差）",
      desc: "右に行くほど総合点が高く、上に行くほど半荘ごとの振れ幅（標準偏差）が大きい。基準線: 総合0／全体平均標準偏差。",
      x: "total",
      y: "scoreStdDev",
      quads: {
        tl: { title: "乱高下・波乱型", desc: "振れ幅が大きく大勝と大敗が混在", tone: "warning" },
        tr: { title: "ハイリターン爆発型", desc: "高ボラティリティをプラス側に昇華", tone: "success" },
        bl: { title: "低ボラ苦戦型", desc: "大きな爆発なくジリ貧傾向", tone: "error" },
        br: { title: "堅実プラス型", desc: "振れを抑えて安定的に加点", tone: "info" }
      }
    },
    {
      id: "rankRaw",
      label: "平均着順 × 平均素点",
      title: "平均着順 × 平均素点",
      desc: "右に行くほど平均着順が良く（軸反転）、上に行くほど素点が高い。基準線: 着順2.50／原点250（25,000点）。",
      x: "avgRank",
      y: "avgRaw",
      quads: {
        tl: { title: "一撃火力・素点型", desc: "着順の割に素点を稼ぐ傾向", tone: "warning" },
        tr: { title: "高火力エリート型", desc: "順位・素点ともトップクラス", tone: "success" },
        bl: { title: "苦戦・守勢ゾーン", desc: "順位・素点とも平均を下回る", tone: "error" },
        br: { title: "小場・立ち回り型", desc: "着順をまとめて粘り強く戦う", tone: "info" }
      }
    }
  ];

  function getPlayerArchetype(p) {
    if (p.total > 0 && p.firstHalfTotal < 0 && p.secondHalfTotal > 1000) {
      return { label: "後半大捲り・爆発型", tone: "success" };
    }
    if (p.avoidLastRate === 100) {
      return { label: "完全ラス回避・鉄壁型", tone: "success" };
    }
    if (p.total > 0 && p.topRate >= 37.5 && p.avoidLastRate >= 87.5) {
      return { label: "王者・完全バランス型", tone: "success" };
    }
    if (p.firstHalfTotal > 500 && p.secondHalfTotal < -500) {
      return { label: "前半先行・乱高下型", tone: "warning" };
    }
    if (p.ranks[0] === 0 && p.avoidLastRate >= 87.5) {
      return { label: "守備重視・堅実型", tone: "info" };
    }
    if (p.scoreStdDev >= 420) {
      return { label: "ハイボラ・波乱型", tone: "warning" };
    }
    if (p.ranks[0] === 0 && p.scoreStdDev < 250) {
      return { label: "低ボラ・苦戦型", tone: "error" };
    }
    if (p.total < -1000) {
      return { label: "苦戦・巻き返し待ち", tone: "error" };
    }
    return { label: "中堅・バランス型", tone: "muted" };
  }

  function toneBadgeStyle(tone) {
    if (tone === "success") return "background-color: color-mix(in srgb, var(--success) 15%, transparent); color: var(--success); border-color: color-mix(in srgb, var(--success) 35%, transparent);";
    if (tone === "warning") return "background-color: color-mix(in srgb, var(--warning) 16%, transparent); color: var(--warning); border-color: color-mix(in srgb, var(--warning) 35%, transparent);";
    if (tone === "error") return "background-color: color-mix(in srgb, var(--error) 14%, transparent); color: var(--error); border-color: color-mix(in srgb, var(--error) 35%, transparent);";
    if (tone === "info") return "background-color: color-mix(in srgb, var(--chart-2) 15%, transparent); color: var(--chart-2); border-color: color-mix(in srgb, var(--chart-2) 35%, transparent);";
    return "background-color: var(--content); color: var(--muted-foreground); border-color: var(--card-border);";
  }

  function renderToneBadge(label, tone) {
    return `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-xs font-medium border whitespace-nowrap" style="${toneBadgeStyle(tone)}">${esc(label)}</span>`;
  }

  function getActiveMatrixConfig() {
    if (state.matrixPreset === "custom") {
      const xAxis = MATRIX_AXES[state.matrixCustomX] || MATRIX_AXES.total;
      const yAxis = MATRIX_AXES[state.matrixCustomY] || MATRIX_AXES.avgRaw;
      return {
        id: "custom",
        title: `${xAxis.shortLabel} × ${yAxis.shortLabel}（カスタム軸）`,
        desc: `X軸: ${xAxis.label} ／ Y軸: ${yAxis.label}。基準線はそれぞれの目安値です。`,
        xAxis,
        yAxis,
        strictX: false,
        strictY: false,
        quads: {
          tl: { title: `${xAxis.shortLabel}低・${yAxis.shortLabel}高`, desc: `${yAxis.shortLabel}が基準以上のゾーン`, tone: "warning" },
          tr: { title: `${xAxis.shortLabel}高・${yAxis.shortLabel}高`, desc: "両指標とも基準以上の好調ゾーン", tone: "success" },
          bl: { title: `${xAxis.shortLabel}低・${yAxis.shortLabel}低`, desc: "両指標とも基準未満のゾーン", tone: "error" },
          br: { title: `${xAxis.shortLabel}高・${yAxis.shortLabel}低`, desc: `${xAxis.shortLabel}が基準以上のゾーン`, tone: "info" }
        }
      };
    }
    const preset = MATRIX_PRESETS.find(p => p.id === state.matrixPreset) || MATRIX_PRESETS[0];
    return {
      ...preset,
      xAxis: MATRIX_AXES[preset.x],
      yAxis: MATRIX_AXES[preset.y]
    };
  }

  let activeMatrixTooltipData = null;

  function renderMatrix() {
    const cfg = getActiveMatrixConfig();
    const { xAxis, yAxis } = cfg;

    // Axis domains (ensure reference line sits nicely inside plot)
    const xVals = DATA.players.map(p => xAxis.getValue(p));
    const yVals = DATA.players.map(p => yAxis.getValue(p));

    function calcDomain(vals, axis) {
      if (typeof axis.min === "number" && typeof axis.max === "number") {
        return { min: axis.min, max: axis.max };
      }
      let minV = Math.min(...vals, axis.ref);
      let maxV = Math.max(...vals, axis.ref);
      if (minV === maxV) { minV -= 10; maxV += 10; }
      const pad = (maxV - minV) * 0.14;
      return { min: minV - pad, max: maxV + pad };
    }

    const domX = calcDomain(xVals, xAxis);
    const domY = calcDomain(yVals, yAxis);

    const W = 760;
    const H = 460;
    const pad = { top: 38, right: 34, bottom: 52, left: 74 };
    const innerW = W - pad.left - pad.right;
    const innerH = H - pad.top - pad.bottom;

    const toX = v => {
      const ratio = (v - domX.min) / (domX.max - domX.min);
      return pad.left + (xAxis.invert ? (1 - ratio) : ratio) * innerW;
    };
    const toY = v => {
      const ratio = (v - domY.min) / (domY.max - domY.min);
      return pad.top + (yAxis.invert ? ratio : (1 - ratio)) * innerH;
    };

    const rx = Math.max(pad.left, Math.min(W - pad.right, toX(xAxis.ref)));
    const ry = Math.max(pad.top, Math.min(H - pad.bottom, toY(yAxis.ref)));

    // Classify each player into one of 4 quadrants
    const quadPlayers = { tl: [], tr: [], bl: [], br: [] };
    const playerQuadMap = {};

    const nodes = DATA.players.map(p => {
      const xv = xAxis.getValue(p);
      const yv = yAxis.getValue(p);
      const isRight = xAxis.invert
        ? (cfg.strictX ? xv < xAxis.ref : xv <= xAxis.ref)
        : (cfg.strictX ? xv > xAxis.ref : xv >= xAxis.ref);
      const isTop = yAxis.invert
        ? (cfg.strictY ? yv < yAxis.ref : yv <= yAxis.ref)
        : (cfg.strictY ? yv > yAxis.ref : yv >= yAxis.ref);
      const qKey = isTop ? (isRight ? "tr" : "tl") : (isRight ? "br" : "bl");
      quadPlayers[qKey].push(p);
      playerQuadMap[p.name] = qKey;
      return {
        player: p,
        xv,
        yv,
        qKey,
        baseX: toX(xv),
        baseY: toY(yv),
        cx: toX(xv),
        cy: toY(yv)
      };
    });

    // Jitter overlapping circles in screen space (threshold 8px)
    const used = new Array(nodes.length).fill(false);
    for (let i = 0; i < nodes.length; i++) {
      if (used[i]) continue;
      const cluster = [nodes[i]];
      used[i] = true;
      for (let j = i + 1; j < nodes.length; j++) {
        if (used[j]) continue;
        const dx = nodes[j].baseX - nodes[i].baseX;
        const dy = nodes[j].baseY - nodes[i].baseY;
        if (Math.hypot(dx, dy) < 8) {
          cluster.push(nodes[j]);
          used[j] = true;
        }
      }
      if (cluster.length > 1) {
        if (cluster.length === 2) {
          cluster[0].cx = cluster[0].baseX - 11;
          cluster[1].cx = cluster[1].baseX + 11;
        } else {
          const r = 13;
          cluster.forEach((n, idx) => {
            const ang = (idx / cluster.length) * Math.PI * 2 - Math.PI / 2;
            n.cx = n.baseX + Math.cos(ang) * r;
            n.cy = n.baseY + Math.sin(ang) * r;
          });
        }
      }
    }

    // Clamp circles inside plot bounds
    nodes.forEach(n => {
      n.cx = Math.max(pad.left + 12, Math.min(W - pad.right - 12, n.cx));
      n.cy = Math.max(pad.top + 12, Math.min(H - pad.bottom - 12, n.cy));
    });

    // Deterministic label placement with vertical collision avoidance (12 iterations)
    const labels = nodes.map(n => {
      const flipLeft = n.cx > W - pad.right - 74;
      const lx = flipLeft ? n.cx - 12 : n.cx + 12;
      const ly = n.cy + 4;
      const estW = Math.max(28, n.player.name.length * 8 + 6);
      return {
        node: n,
        lx,
        ly,
        anchor: flipLeft ? "end" : "start",
        x1: flipLeft ? lx - estW : lx,
        x2: flipLeft ? lx : lx + estW
      };
    });

    for (let iter = 0; iter < 12; iter++) {
      for (let i = 0; i < labels.length; i++) {
        for (let j = i + 1; j < labels.length; j++) {
          const a = labels[i];
          const b = labels[j];
          const horizOverlap = a.x1 < b.x2 + 4 && b.x1 < a.x2 + 4;
          const vertOverlap = Math.abs(a.ly - b.ly) < 15;
          if (horizOverlap && vertOverlap) {
            const push = (15 - Math.abs(a.ly - b.ly)) / 2 + 0.5;
            if (a.ly <= b.ly) {
              a.ly -= push;
              b.ly += push;
            } else {
              a.ly += push;
              b.ly -= push;
            }
          }
        }
      }
      labels.forEach(lb => {
        lb.ly = Math.max(pad.top + 16, Math.min(H - pad.bottom - 6, lb.ly));
      });
    }

    // Store tooltip data
    activeMatrixTooltipData = {
      xLabel: xAxis.shortLabel,
      yLabel: yAxis.shortLabel,
      items: {}
    };
    nodes.forEach(n => {
      const p = n.player;
      const qMeta = cfg.quads[n.qKey];
      activeMatrixTooltipData.items[p.name] = {
        name: p.name,
        teamId: p.teamId,
        teamName: p.teamName,
        standing: p.standing,
        total: p.total,
        xText: xAxis.format(n.xv),
        yText: yAxis.format(n.yv),
        quadTitle: qMeta.title,
        archetype: getPlayerArchetype(p).label
      };
    });

    // Build SVG grid & axis ticks
    let gridHtml = "";
    const tickCount = 5;
    for (let i = 0; i <= tickCount; i++) {
      const xv = domX.min + ((domX.max - domX.min) * i) / tickCount;
      const gx = toX(xv);
      gridHtml += `<line x1="${gx.toFixed(1)}" y1="${pad.top}" x2="${gx.toFixed(1)}" y2="${H - pad.bottom}" stroke="var(--card-border)" stroke-width="1" stroke-dasharray="2 3" opacity="0.7" />`;
      gridHtml += `<text x="${gx.toFixed(1)}" y="${H - pad.bottom + 18}" text-anchor="middle" fill="var(--muted-foreground)" font-size="12" class="tabular-nums">${esc(xAxis.tickFormat(xv))}</text>`;

      const yv = domY.min + ((domY.max - domY.min) * i) / tickCount;
      const gy = toY(yv);
      gridHtml += `<line x1="${pad.left}" y1="${gy.toFixed(1)}" x2="${W - pad.right}" y2="${gy.toFixed(1)}" stroke="var(--card-border)" stroke-width="1" stroke-dasharray="2 3" opacity="0.7" />`;
      gridHtml += `<text x="${pad.left - 8}" y="${(gy + 4).toFixed(1)}" text-anchor="end" fill="var(--muted-foreground)" font-size="12" class="tabular-nums">${esc(yAxis.tickFormat(yv))}</text>`;
    }

    // Subtle quadrant background fills
    const quadRects = `
      <rect x="${pad.left}" y="${pad.top}" width="${Math.max(0, rx - pad.left).toFixed(1)}" height="${Math.max(0, ry - pad.top).toFixed(1)}" fill="var(--warning)" opacity="0.06" />
      <rect x="${rx.toFixed(1)}" y="${pad.top}" width="${Math.max(0, W - pad.right - rx).toFixed(1)}" height="${Math.max(0, ry - pad.top).toFixed(1)}" fill="var(--success)" opacity="0.08" />
      <rect x="${pad.left}" y="${ry.toFixed(1)}" width="${Math.max(0, rx - pad.left).toFixed(1)}" height="${Math.max(0, H - pad.bottom - ry).toFixed(1)}" fill="var(--error)" opacity="0.06" />
      <rect x="${rx.toFixed(1)}" y="${ry.toFixed(1)}" width="${Math.max(0, W - pad.right - rx).toFixed(1)}" height="${Math.max(0, H - pad.bottom - ry).toFixed(1)}" fill="var(--chart-2)" opacity="0.05" />
    `;

    const refLines = `
      <line x1="${rx.toFixed(1)}" y1="${pad.top}" x2="${rx.toFixed(1)}" y2="${H - pad.bottom}" stroke="var(--muted-foreground)" stroke-width="1.5" stroke-dasharray="6 4" opacity="0.75" />
      <line x1="${pad.left}" y1="${ry.toFixed(1)}" x2="${W - pad.right}" y2="${ry.toFixed(1)}" stroke="var(--muted-foreground)" stroke-width="1.5" stroke-dasharray="6 4" opacity="0.75" />
      <text x="${(rx + 4).toFixed(1)}" y="${pad.top - 8}" fill="var(--muted-foreground)" font-size="12" text-anchor="${rx > W - pad.right - 90 ? 'end' : 'start'}">基準 ${esc(xAxis.refLabel)}</text>
      <text x="${W - pad.right - 4}" y="${(ry - 6).toFixed(1)}" fill="var(--muted-foreground)" font-size="12" text-anchor="end">基準 ${esc(yAxis.refLabel)}</text>
    `;

    const cornerLabels = `
      <text x="${pad.left + 8}" y="${pad.top + 18}" fill="var(--muted-foreground)" font-size="12" font-weight="600" opacity="0.88">${esc(cfg.quads.tl.title)}</text>
      <text x="${W - pad.right - 8}" y="${pad.top + 18}" fill="var(--success)" font-size="12" font-weight="600" text-anchor="end" opacity="0.92">${esc(cfg.quads.tr.title)}</text>
      <text x="${pad.left + 8}" y="${H - pad.bottom - 10}" fill="var(--error)" font-size="12" font-weight="600" opacity="0.85">${esc(cfg.quads.bl.title)}</text>
      <text x="${W - pad.right - 8}" y="${H - pad.bottom - 10}" fill="var(--muted-foreground)" font-size="12" font-weight="600" text-anchor="end" opacity="0.88">${esc(cfg.quads.br.title)}</text>
    `;

    const nodesSvg = labels.map(lb => {
      const n = lb.node;
      const p = n.player;
      const teamActive = state.matrixTeamFilter === "all" || String(p.teamId) === state.matrixTeamFilter;
      const isHighlighted = state.matrixHighlightPlayer === p.name;
      const dimmed = (!teamActive) || (state.matrixHighlightPlayer && !isHighlighted);
      const opacity = dimmed ? "0.22" : "1";
      const radius = isHighlighted ? 10 : 8;
      const leaderLine = Math.hypot(lb.lx - n.cx, lb.ly - 4 - n.cy) > 16
        ? `<line x1="${n.cx.toFixed(1)}" y1="${n.cy.toFixed(1)}" x2="${lb.lx.toFixed(1)}" y2="${(lb.ly - 4).toFixed(1)}" stroke="var(--muted-foreground)" stroke-width="0.9" opacity="0.5" />`
        : "";
      return `
        <g class="matrix-node cursor-pointer" data-matrix-player="${esc(p.name)}" data-open-player="${esc(p.name)}" opacity="${opacity}" style="transition: opacity 0.15s ease;">
          ${leaderLine}
          ${isHighlighted ? `<circle cx="${n.cx.toFixed(1)}" cy="${n.cy.toFixed(1)}" r="15" fill="none" stroke="var(--primary)" stroke-width="2.5" opacity="0.85" />` : ""}
          <circle cx="${n.cx.toFixed(1)}" cy="${n.cy.toFixed(1)}" r="${radius}" fill="${TEAM_COLORS[p.teamId]}" stroke="var(--card)" stroke-width="2" />
          <text x="${lb.lx.toFixed(1)}" y="${lb.ly.toFixed(1)}" text-anchor="${lb.anchor}" font-size="12" font-weight="${isHighlighted ? '700' : '600'}" fill="var(--foreground)">${esc(p.name)}</text>
        </g>
      `;
    }).join("");

    const axisOptionsHtml = selected => Object.values(MATRIX_AXES).map(ax =>
      `<option value="${ax.id}" ${ax.id === selected ? "selected" : ""}>${esc(ax.label)}</option>`
    ).join("");

    const quadOrder = [
      { key: "tl", pos: "左上" },
      { key: "tr", pos: "右上" },
      { key: "bl", pos: "左下" },
      { key: "br", pos: "右下" }
    ];

    return `
      <!-- Preset & Filter Control Bar -->
      <section class="surface-card p-3.5 sm:p-4 space-y-3">
        <div class="flex flex-wrap items-center justify-between gap-2.5 text-xs">
          <div class="flex flex-wrap items-center gap-1.5" role="group" aria-label="マトリクス軸プリセット">
            ${MATRIX_PRESETS.map(pr => {
              const active = state.matrixPreset === pr.id;
              return `<button type="button" data-matrix-preset="${pr.id}" class="px-2.5 py-1.5 rounded-md border transition-colors ${active ? 'bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold' : 'bg-[var(--content)] text-[var(--muted-foreground)] border-[var(--card-border)] hover:text-[var(--foreground)]'}">${esc(pr.label)}</button>`;
            }).join("")}
            <button type="button" data-matrix-preset="custom" class="px-2.5 py-1.5 rounded-md border transition-colors ${state.matrixPreset === 'custom' ? 'bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold' : 'bg-[var(--content)] text-[var(--muted-foreground)] border-[var(--card-border)] hover:text-[var(--foreground)]'}">カスタム軸</button>
          </div>

          <div class="flex flex-wrap items-center gap-1.5" role="group" aria-label="チーム強調表示">
            ${["all", "1", "2", "3", "4"].map(tid => {
              const label = tid === "all" ? "全チーム" : `チーム${tid}`;
              const active = state.matrixTeamFilter === tid;
              const dot = tid === "all" ? "" : `<span class="w-2 h-2 rounded-full shrink-0" style="background-color:${TEAM_COLORS[Number(tid)]}"></span>`;
              return `<button type="button" data-matrix-team="${tid}" class="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-md border transition-colors ${active ? 'border-[var(--primary)] bg-[var(--secondary)] text-[var(--foreground)] font-semibold' : 'border-[var(--card-border)] bg-[var(--content)] text-[var(--muted-foreground)] hover:text-[var(--foreground)]'}">${dot}${label}</button>`;
            }).join("")}
          </div>
        </div>

        ${state.matrixPreset === "custom" ? `
          <div class="flex flex-wrap items-center gap-2.5 pt-2.5 border-t border-[var(--card-border)] text-xs">
            <label class="flex items-center gap-1.5">
              <span class="text-[var(--muted-foreground)] font-medium">X軸（横）</span>
              <select id="matrix-custom-x" class="px-2.5 py-1.5 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)]">
                ${axisOptionsHtml(state.matrixCustomX)}
              </select>
            </label>
            <button type="button" id="matrix-swap-axes" class="px-2.5 py-1.5 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)] hover:bg-[var(--secondary)] transition-colors">⇄ 軸を入れ替え</button>
            <label class="flex items-center gap-1.5">
              <span class="text-[var(--muted-foreground)] font-medium">Y軸（縦）</span>
              <select id="matrix-custom-y" class="px-2.5 py-1.5 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)]">
                ${axisOptionsHtml(state.matrixCustomY)}
              </select>
            </label>
          </div>
        ` : ""}
      </section>

      <!-- 2D Quadrant Scatter Map -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <div class="flex flex-col sm:flex-row sm:items-start sm:justify-between gap-2">
          <div class="space-y-0.5">
            <h2 class="text-base font-bold">${esc(cfg.title)}</h2>
            <p class="text-xs text-[var(--muted-foreground)]">${esc(cfg.desc)}</p>
          </div>
          ${state.matrixHighlightPlayer ? `
            <button type="button" id="matrix-clear-highlight" class="text-xs px-2.5 py-1 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)] hover:bg-[var(--secondary)] self-start shrink-0">
              ${esc(state.matrixHighlightPlayer)} の強調を解除 ✕
            </button>
          ` : `
            <div class="text-xs text-[var(--muted-foreground)] shrink-0">点ホバーで数値・クリックで詳細</div>
          `}
        </div>

        <div class="w-full overflow-x-auto">
          <svg viewBox="0 0 ${W} ${H}" class="w-full min-w-[580px] h-auto block" role="img" aria-label="${esc(cfg.title)}">
            ${quadRects}
            <rect x="${pad.left}" y="${pad.top}" width="${innerW}" height="${innerH}" fill="none" stroke="var(--border)" stroke-width="1" />
            ${gridHtml}
            ${refLines}
            ${cornerLabels}
            ${nodesSvg}
            <text x="${(pad.left + innerW / 2).toFixed(1)}" y="${H - 10}" text-anchor="middle" fill="var(--foreground)" font-size="12" font-weight="600">${esc(xAxis.label)} →</text>
            <text transform="translate(18, ${(pad.top + innerH / 2).toFixed(1)}) rotate(-90)" text-anchor="middle" fill="var(--foreground)" font-size="12" font-weight="600">${esc(yAxis.label)} →</text>
          </svg>
        </div>

        <div class="flex flex-wrap items-center gap-x-4 gap-y-1.5 text-xs pt-2 border-t border-[var(--card-border)]">
          ${DATA.teams.map(t => `
            <span class="inline-flex items-center gap-1.5">
              <span class="w-2.5 h-2.5 rounded-full" style="background-color:${TEAM_COLORS[t.id]}"></span>
              <span class="font-medium">${esc(t.name)}</span>
              <span class="text-[var(--muted-foreground)]">(${esc(t.members.join("・"))})</span>
            </span>
          `).join("")}
        </div>
      </section>

      <!-- 2x2 Quadrant Breakdown Cards -->
      <section class="space-y-3">
        <div class="flex flex-wrap items-center justify-between gap-2">
          <h2 class="text-base font-bold">4象限ごとの該当選手</h2>
          <span class="text-xs text-[var(--muted-foreground)]">「◎」でマップ上の位置を強調・選手名クリックで個人詳細</span>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3.5">
          ${quadOrder.map(q => {
            const meta = cfg.quads[q.key];
            const plist = quadPlayers[q.key].slice().sort((a, b) => a.standing - b.standing);
            return `
              <div class="surface-card p-4 space-y-3">
                <div class="flex items-start justify-between gap-2 pb-2 border-b border-[var(--card-border)]">
                  <div class="space-y-0.5 min-w-0">
                    <div class="flex flex-wrap items-center gap-2">
                      ${renderToneBadge(q.pos, meta.tone)}
                      <h3 class="font-bold text-sm">${esc(meta.title)}</h3>
                    </div>
                    <p class="text-xs text-[var(--muted-foreground)]">${esc(meta.desc)}</p>
                  </div>
                  <span class="text-xs font-bold tabular-nums px-2 py-0.5 rounded-full bg-[var(--secondary)] text-[var(--secondary-foreground)] shrink-0">${plist.length}名</span>
                </div>

                ${plist.length ? `
                  <div class="flex flex-wrap gap-2">
                    ${plist.map(p => {
                      const isPin = state.matrixHighlightPlayer === p.name;
                      const teamMatch = state.matrixTeamFilter === "all" || String(p.teamId) === state.matrixTeamFilter;
                      return `
                        <div class="inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs ${isPin ? 'border-[var(--primary)] bg-[var(--secondary)]' : 'border-[var(--card-border)] bg-[var(--content)]'} ${teamMatch ? '' : 'opacity-45'}">
                          <span class="w-2 h-2 rounded-full shrink-0" style="background-color:${TEAM_COLORS[p.teamId]}"></span>
                          <button type="button" class="font-bold player-link" data-open-player="${esc(p.name)}">${esc(p.name)}</button>
                          <span class="tabular-nums text-[var(--muted-foreground)]">${esc(xAxis.format(xAxis.getValue(p)))} / ${esc(yAxis.format(yAxis.getValue(p)))}</span>
                          <button type="button" data-matrix-pin="${esc(p.name)}" title="マップ上で強調" aria-label="${esc(p.name)}をマップ上で強調"
                            class="px-1 rounded text-xs ${isPin ? 'text-[var(--primary)] font-bold' : 'text-[var(--muted-foreground)] hover:text-[var(--foreground)]'}">${isPin ? "●" : "◎"}</button>
                        </div>
                      `;
                    }).join("")}
                  </div>
                ` : `<div class="text-xs text-[var(--muted-foreground)] py-2">該当選手なし</div>`}
              </div>
            `;
          }).join("")}
        </div>
      </section>

      <!-- 12-Player Positioning Profile Summary Table -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <div class="space-y-0.5">
          <h2 class="text-base font-bold">全12名 立ち位置プロファイル一覧</h2>
          <p class="text-xs text-[var(--muted-foreground)]">総合成績・前半／後半推移・攻守指標・標準偏差から判定した大会内のプレースタイル分類</p>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs border-collapse min-w-[820px]">
            <thead>
              <tr class="border-b border-[var(--border)] text-[var(--muted-foreground)] text-left">
                <th class="py-2 pr-2 font-medium">位</th>
                <th class="py-2 pr-3 font-medium">選手名</th>
                <th class="py-2 pr-3 font-medium">チーム</th>
                <th class="py-2 pr-3 font-medium">総合タイプ診断</th>
                <th class="py-2 pr-3 font-medium">現在の象限</th>
                <th class="py-2 pr-3 font-medium text-right">前半 → 後半</th>
                <th class="py-2 pr-3 font-medium text-right">トップ / ラス回避</th>
                <th class="py-2 pr-3 font-medium text-right">荒波度</th>
                <th class="py-2 font-medium text-right">総合合計点</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-[var(--card-border)]">
              ${DATA.players.map(p => {
                const arch = getPlayerArchetype(p);
                const qKey = playerQuadMap[p.name];
                const qMeta = cfg.quads[qKey];
                const isPin = state.matrixHighlightPlayer === p.name;
                return `
                  <tr class="hover:bg-[var(--content)] transition-colors ${isPin ? 'bg-[var(--secondary)]' : ''}">
                    <td class="py-2 pr-2 font-bold tabular-nums">${rankBadge(p.standing)}</td>
                    <td class="py-2 pr-3 font-bold text-sm">
                      <button type="button" class="player-link" data-open-player="${esc(p.name)}">${esc(p.name)}</button>
                    </td>
                    <td class="py-2 pr-3">${teamBadge(p.teamId, p.teamName)}</td>
                    <td class="py-2 pr-3">${renderToneBadge(arch.label, arch.tone)}</td>
                    <td class="py-2 pr-3 text-[var(--muted-foreground)] whitespace-nowrap">${esc(qMeta.title)}</td>
                    <td class="py-2 pr-3 text-right tabular-nums whitespace-nowrap">
                      <span class="${scoreClass(p.firstHalfTotal)}">${esc(fmtScore(p.firstHalfTotal))}</span>
                      <span class="text-[var(--muted-foreground)] mx-1">→</span>
                      <span class="${scoreClass(p.secondHalfTotal)}">${esc(fmtScore(p.secondHalfTotal))}</span>
                    </td>
                    <td class="py-2 pr-3 text-right tabular-nums whitespace-nowrap">${p.topRate.toFixed(1)}% / <span class="${p.avoidLastRate === 100 ? 'score-pos font-bold' : ''}">${p.avoidLastRate.toFixed(1)}%</span></td>
                    <td class="py-2 pr-3 text-right tabular-nums">±${esc(fmtScoreAvg(p.scoreStdDev, false))}</td>
                    <td class="py-2 text-right font-bold tabular-nums ${scoreClass(p.total)}">${esc(fmtScore(p.total))}</td>
                  </tr>
                `;
              }).join("")}
            </tbody>
          </table>
        </div>
      </section>
    `;
  }

  function bindMatrixTooltips() {
    const tooltip = document.getElementById("chart-tooltip");
    if (!activeMatrixTooltipData || !tooltip) return;
    document.querySelectorAll(".matrix-node").forEach(el => {
      el.addEventListener("mousemove", e => {
        const name = el.dataset.matrixPlayer;
        const item = activeMatrixTooltipData && activeMatrixTooltipData.items[name];
        if (!item) return;
        tooltip.innerHTML = `
          <div class="flex items-center justify-between gap-3 mb-1.5 pb-1 border-b border-[var(--card-border)]">
            <span class="inline-flex items-center gap-1.5 font-bold">
              <span class="w-2 h-2 rounded-full shrink-0" style="background-color:${TEAM_COLORS[item.teamId]}"></span>
              ${esc(item.name)}
              <span class="text-[var(--muted-foreground)] font-normal">(${esc(item.teamName)}・${item.standing}位)</span>
            </span>
            <span class="font-bold tabular-nums ${scoreClass(item.total)}">${esc(fmtScore(item.total))}</span>
          </div>
          <div class="space-y-1 tabular-nums">
            <div class="flex items-center justify-between gap-4">
              <span class="text-[var(--muted-foreground)]">${esc(activeMatrixTooltipData.xLabel)}</span>
              <span class="font-semibold">${esc(item.xText)}</span>
            </div>
            <div class="flex items-center justify-between gap-4">
              <span class="text-[var(--muted-foreground)]">${esc(activeMatrixTooltipData.yLabel)}</span>
              <span class="font-semibold">${esc(item.yText)}</span>
            </div>
            <div class="pt-1 border-t border-[var(--card-border)] text-[var(--muted-foreground)]">
              象限: <span class="text-[var(--foreground)] font-medium">${esc(item.quadTitle)}</span><br />
              タイプ: <span class="text-[var(--foreground)] font-medium">${esc(item.archetype)}</span>
            </div>
          </div>
        `;
        tooltip.classList.remove("hidden");
        const tw = tooltip.offsetWidth;
        const th = tooltip.offsetHeight;
        let left = e.clientX + 14;
        let top = e.clientY - 12;
        if (left + tw > window.innerWidth - 12) left = e.clientX - tw - 14;
        if (top + th > window.innerHeight - 12) top = window.innerHeight - th - 12;
        if (top < 12) top = 12;
        tooltip.style.left = left + "px";
        tooltip.style.top = top + "px";
      });
      el.addEventListener("mouseleave", () => {
        tooltip.classList.add("hidden");
      });
    });
  }

  // ==================== TAB 3: TEAMS ====================
  function renderTeams() {
    const maxMemberAbs = Math.max(...DATA.players.map(p => Math.abs(p.total)));
    const maxRoundDelta = Math.max(...DATA.teams.flatMap(t => t.roundDeltas.map(Math.abs)));

    return `
      <!-- 4 Team Deep-Dive Cards -->
      <section class="grid grid-cols-1 lg:grid-cols-2 gap-4">
        ${DATA.teams.map(t => {
          const members = t.members.map(m => DATA.playerByName[m]).sort((a, b) => b.total - a.total);
          return `
            <div class="surface-card p-4 sm:p-5 space-y-4">
              <div class="flex items-start justify-between gap-3">
                <div class="flex items-center gap-2.5">
                  ${rankBadge(t.standing)}
                  <div>
                    <div class="flex items-center gap-2">
                      <span class="w-3 h-3 rounded-full" style="background-color:${TEAM_COLORS[t.id]}"></span>
                      <h2 class="text-lg font-bold">${esc(t.name)}</h2>
                    </div>
                    <div class="text-xs text-[var(--muted-foreground)]">
                      延べ24半荘・平均着順 ${t.avgRank.toFixed(2)}・着順 ${t.ranks.join("-")}
                    </div>
                  </div>
                </div>
                <div class="text-right">
                  <div class="text-xl font-bold tabular-nums ${scoreClass(t.total)}">${esc(fmtScore(t.total))}</div>
                  <div class="text-xs text-[var(--muted-foreground)]">トップ率 ${t.topRate.toFixed(1)}% / 飛び ${t.tobiCount}回</div>
                </div>
              </div>

              <!-- Member Contribution Bars -->
              <div class="space-y-2.5">
                <div class="text-xs font-semibold text-[var(--muted-foreground)]">メンバー別貢献度</div>
                ${members.map(m => {
                  const pct = Math.max(4, Math.round((Math.abs(m.total) / maxMemberAbs) * 100));
                  return `
                    <div class="space-y-1">
                      <div class="flex items-center justify-between text-xs">
                        <div class="flex items-center gap-2">
                          <button type="button" class="font-bold player-link" data-open-player="${esc(m.name)}">${esc(m.name)}</button>
                          <span class="text-[var(--muted-foreground)]">個人${m.standing}位・平均${m.avgRank.toFixed(2)} (${m.ranks.join("-")})</span>
                        </div>
                        <span class="font-bold tabular-nums ${scoreClass(m.total)}">${esc(fmtScore(m.total))}</span>
                      </div>
                      <div class="grid grid-cols-2 gap-0.5 h-2 items-center">
                        <div class="flex justify-end bg-[var(--secondary)] rounded-l-full h-full overflow-hidden">
                          ${m.total < 0 ? `<div class="h-full rounded-l-full" style="width:${pct}%; background-color:var(--error)"></div>` : ""}
                        </div>
                        <div class="flex justify-start bg-[var(--secondary)] rounded-r-full h-full overflow-hidden">
                          ${m.total > 0 ? `<div class="h-full rounded-r-full" style="width:${pct}%; background-color:var(--success)"></div>` : ""}
                        </div>
                      </div>
                    </div>
                  `;
                }).join("")}
              </div>

              <!-- Round-by-Round Delta Mini Bars -->
              <div class="pt-2 border-t border-[var(--card-border)] space-y-2">
                <div class="text-xs font-semibold text-[var(--muted-foreground)]">回戦別チーム収支 (1回戦〜8回戦)</div>
                <div class="grid grid-cols-8 gap-1.5 items-end text-center">
                  ${t.roundDeltas.map((d, idx) => {
                    const h = Math.max(6, Math.round((Math.abs(d) / maxRoundDelta) * 44));
                    return `
                      <div class="flex flex-col items-center gap-1" title="${idx+1}回戦: ${esc(fmtScore(d))}">
                        <span class="text-xs tabular-nums ${scoreClass(d)}">${d > 0 ? "+" : ""}${state.unitMode === "pt" ? (d/10).toFixed(0) : d}</span>
                        <div class="w-full h-12 flex items-end justify-center bg-[var(--content)] rounded px-1 py-1">
                          <div class="w-full rounded-sm" style="height:${h}px; background-color:${d >= 0 ? 'var(--success)' : 'var(--error)'}; opacity:0.85"></div>
                        </div>
                        <span class="text-xs text-[var(--muted-foreground)]">R${idx+1}</span>
                      </div>
                    `;
                  }).join("")}
                </div>
              </div>
            </div>
          `;
        }).join("")}
      </section>

      <!-- Round-by-Round Cumulative Standings Table -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <h2 class="text-base font-bold">回戦終了ごとのチーム累計スコア推移表</h2>
        <div class="overflow-x-auto">
          <table class="w-full text-xs border-collapse min-w-[680px]">
            <thead>
              <tr class="border-b border-[var(--border)] text-[var(--muted-foreground)] text-right">
                <th class="py-2 pr-3 text-left font-medium">チーム</th>
                ${[1,2,3,4,5,6,7,8].map(r => `<th class="py-2 px-2 font-medium">${r}回戦後</th>`).join("")}
              </tr>
            </thead>
            <tbody class="divide-y divide-[var(--card-border)]">
              ${DATA.teams.map(t => `
                <tr class="hover:bg-[var(--content)]">
                  <td class="py-2.5 pr-3 font-bold text-left whitespace-nowrap">${teamBadge(t.id, t.name)}</td>
                  ${[1,2,3,4,5,6,7,8].map(r => {
                    const val = t.cumSeries[r];
                    const delta = t.roundDeltas[r - 1];
                    const isLeader = DATA.teams.every(other => val >= other.cumSeries[r]);
                    return `
                      <td class="py-2.5 px-2 text-right tabular-nums ${isLeader ? 'bg-[var(--content)] font-bold' : ''}">
                        <div class="${scoreClass(val)}">${esc(fmtScore(val))}${isLeader ? ' ★' : ''}</div>
                        <div class="text-[var(--muted-foreground)]">${esc(fmtScore(delta))}</div>
                      </td>
                    `;
                  }).join("")}
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
        <div class="text-xs text-[var(--muted-foreground)]">※ 上段が累計スコア（★はその時点の首位）、下段がその回戦単体のチーム収支です。</div>
      </section>
    `;
  }

  // ==================== TAB 4: MATCHES ====================
  function renderMatches() {
    const roundsToRender = DATA.rounds.filter(rd =>
      state.matchesRoundFilter === "all" || String(rd.round) === state.matchesRoundFilter
    );

    let matchCount = 0;
    const blocks = roundsToRender.map(rd => {
      const tables = rd.tables.filter(tb => {
        if (state.matchesTableFilter !== "all" && String(tb.table) !== state.matchesTableFilter) return false;
        if (state.matchesPlayerFilter !== "all" && !tb.results.some(r => r.player === state.matchesPlayerFilter)) return false;
        if (state.matchesTobiOnly && !tb.results.some(r => r.raw < 0)) return false;
        return true;
      });
      if (!tables.length) return "";
      matchCount += tables.length;

      return `
        <div class="space-y-3">
          <div class="flex items-center gap-2">
            <h2 class="text-base font-bold">${rd.round}回戦</h2>
            <span class="text-xs text-[var(--muted-foreground)]">${tables.length}卓表示</span>
          </div>
          <div class="grid grid-cols-1 lg:grid-cols-3 gap-3">
            ${tables.map(tb => {
              const hasTobi = tb.results.some(r => r.raw < 0);
              return `
                <div class="surface-card overflow-hidden flex flex-col">
                  <div class="px-3.5 py-2.5 border-b border-[var(--card-border)] bg-[var(--content)] flex items-center justify-between gap-2">
                    <div class="font-bold text-sm">${rd.round}回戦 ${tb.table}卓</div>
                    <div class="flex items-center gap-1.5 text-xs">
                      ${hasTobi ? `<span class="px-2 py-0.5 rounded-full font-semibold" style="background-color:color-mix(in srgb, var(--error) 15%, transparent); color:var(--error);">飛び発生</span>` : ""}
                      <span class="text-[var(--muted-foreground)]">検算OK</span>
                    </div>
                  </div>

                  <!-- Seat Order Bar -->
                  <div class="px-3.5 py-2 border-b border-[var(--card-border)] text-xs text-[var(--muted-foreground)] flex flex-wrap gap-x-2.5 gap-y-1">
                    ${SEATS.map(s => `<span><strong class="text-[var(--foreground)]">${s}</strong>:${esc(tb.seats[s])}</span>`).join("")}
                  </div>

                  <!-- Results Table -->
                  <div class="p-3 overflow-x-auto">
                    <table class="w-full text-xs border-collapse">
                      <thead>
                        <tr class="text-[var(--muted-foreground)] border-b border-[var(--card-border)] text-left">
                          <th class="pb-1.5 pr-1 font-medium">位</th>
                          <th class="pb-1.5 pr-2 font-medium">選手</th>
                          <th class="pb-1.5 pr-1 font-medium text-center">家</th>
                          <th class="pb-1.5 pr-2 font-medium text-right">素点</th>
                          <th class="pb-1.5 font-medium text-right">合計点</th>
                        </tr>
                      </thead>
                      <tbody class="divide-y divide-[var(--card-border)]">
                        ${tb.results.map(r => {
                          const p = DATA.playerByName[r.player];
                          const isTarget = state.matchesPlayerFilter === r.player;
                          return `
                            <tr class="${isTarget ? 'bg-[var(--secondary)] font-semibold' : ''}">
                              <td class="py-1.5 pr-1">${rankBadge(r.rank)}</td>
                              <td class="py-1.5 pr-2">
                                <button type="button" class="player-link font-semibold" data-open-player="${esc(r.player)}">${esc(r.player)}</button>
                                <span class="inline-block w-1.5 h-1.5 rounded-full ml-1 align-middle" style="background-color:${TEAM_COLORS[p.teamId]}" title="${esc(p.teamName)}"></span>
                              </td>
                              <td class="py-1.5 pr-1 text-center text-[var(--muted-foreground)]">${r.seat}</td>
                              <td class="py-1.5 pr-2 text-right tabular-nums ${r.raw < 0 ? 'score-neg font-bold' : ''}">${esc(fmtRaw(r.raw))}</td>
                              <td class="py-1.5 text-right font-bold tabular-nums ${scoreClass(r.total)}">${esc(fmtScore(r.total))}</td>
                            </tr>
                          `;
                        }).join("")}
                      </tbody>
                    </table>
                  </div>
                </div>
              `;
            }).join("")}
          </div>
        </div>
      `;
    }).join("");

    return `
      <!-- Filter Bar -->
      <section class="surface-card p-3.5 sm:p-4 flex flex-wrap items-center gap-2.5 text-xs">
        <label class="flex items-center gap-1.5">
          <span class="text-[var(--muted-foreground)]">回戦</span>
          <select id="match-round-filter" class="px-2.5 py-1.5 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)]">
            <option value="all" ${state.matchesRoundFilter === "all" ? "selected" : ""}>全8回戦</option>
            ${[1,2,3,4,5,6,7,8].map(r => `<option value="${r}" ${state.matchesRoundFilter === String(r) ? "selected" : ""}>${r}回戦</option>`).join("")}
          </select>
        </label>

        <label class="flex items-center gap-1.5">
          <span class="text-[var(--muted-foreground)]">選手</span>
          <select id="match-player-filter" class="px-2.5 py-1.5 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)]">
            <option value="all" ${state.matchesPlayerFilter === "all" ? "selected" : ""}>全選手</option>
            ${DATA.players.map(p => `<option value="${esc(p.name)}" ${state.matchesPlayerFilter === p.name ? "selected" : ""}>${esc(p.name)} (${esc(p.teamName)})</option>`).join("")}
          </select>
        </label>

        <label class="flex items-center gap-1.5">
          <span class="text-[var(--muted-foreground)]">卓</span>
          <select id="match-table-filter" class="px-2.5 py-1.5 rounded-md border border-[var(--border)] bg-[var(--content)] text-[var(--foreground)]">
            <option value="all" ${state.matchesTableFilter === "all" ? "selected" : ""}>全卓</option>
            <option value="1" ${state.matchesTableFilter === "1" ? "selected" : ""}>1卓</option>
            <option value="2" ${state.matchesTableFilter === "2" ? "selected" : ""}>2卓</option>
            <option value="3" ${state.matchesTableFilter === "3" ? "selected" : ""}>3卓</option>
          </select>
        </label>

        <label class="inline-flex items-center gap-1.5 cursor-pointer select-none px-2 py-1 rounded-md border border-[var(--card-border)] bg-[var(--content)]">
          <input id="match-tobi-only" type="checkbox" ${state.matchesTobiOnly ? "checked" : ""} class="accent-[var(--primary)]" />
          <span>飛び発生卓のみ</span>
        </label>

        <div class="ml-auto text-[var(--muted-foreground)] tabular-nums">${matchCount} / 24半荘を表示</div>
      </section>

      ${matchCount ? blocks : `<div class="surface-card p-10 text-center text-sm text-[var(--muted-foreground)]">条件に一致する対局がありません</div>`}
    `;
  }

  // ==================== TAB 5: ANALYTICS (SEATS & H2H) ====================
  function renderAnalytics() {
    const playersSorted = DATA.players;

    // Selected pair detail panel
    let pairDetailHtml = "";
    if (state.h2hSelectedPair) {
      const [pa, pb] = state.h2hSelectedPair;
      const rec = DATA.h2h[pa]?.[pb];
      if (rec) {
        pairDetailHtml = `
          <div class="subtle-box p-3.5 space-y-2.5">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div class="font-bold text-sm">
                <button type="button" class="player-link" data-open-player="${esc(pa)}">${esc(pa)}</button>
                <span class="text-[var(--muted-foreground)] mx-1.5">vs</span>
                <button type="button" class="player-link" data-open-player="${esc(pb)}">${esc(pb)}</button>
                <span class="text-xs font-normal text-[var(--muted-foreground)] ml-2">
                  同卓 ${rec.meetings}回（${pa}から見て ${rec.wins}勝${rec.losses}敗・平均点差 ${rec.meetings ? esc(fmtScoreAvg(rec.diffSum / rec.meetings)) : "—"}）
                </span>
              </div>
              <button type="button" id="clear-h2h-pair" class="text-xs text-[var(--muted-foreground)] hover:text-[var(--foreground)]">選択解除 ✕</button>
            </div>
            ${rec.games.length ? `
              <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2 text-xs">
                ${rec.games.map(g => `
                  <div class="surface-card p-2.5 flex items-center justify-between gap-2">
                    <div>
                      <div class="font-semibold">${g.round}回戦 ${g.table}卓</div>
                      <div class="text-[var(--muted-foreground)]">${esc(pa)}: ${g.aRank}位 (${esc(fmtScore(g.aTotal))}) / ${esc(pb)}: ${g.bRank}位 (${esc(fmtScore(g.bTotal))})</div>
                    </div>
                    <span class="font-bold ${g.aRank < g.bRank ? 'score-pos' : 'score-neg'}">${g.aRank < g.bRank ? "先着" : "後着"}</span>
                  </div>
                `).join("")}
              </div>
            ` : `<div class="text-xs text-[var(--muted-foreground)]">この2名は全8回戦で同卓していません。</div>`}
          </div>
        `;
      }
    }

    return `
      <!-- Seat Wind Performance Summary -->
      <section class="surface-card p-4 sm:p-5 space-y-4">
        <div>
          <h2 class="text-base font-bold">座順別（起家・家別）パフォーマンス分析</h2>
          <p class="text-xs text-[var(--muted-foreground)]">全24半荘での開始席（東・南・西・北）ごとの平均着順・トップ率・平均スコア比較</p>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          ${SEATS.map(s => {
            const ss = DATA.seatSummary[s];
            const avgRank = ss.rankSum / ss.count;
            const avgTot = ss.totalSum / ss.count;
            const topRate = (ss.ranks[0] / ss.count) * 100;
            const lastRate = (ss.ranks[3] / ss.count) * 100;
            return `
              <div class="subtle-box p-3.5 space-y-2.5">
                <div class="flex items-center justify-between">
                  <div class="flex items-center gap-2">
                    ${seatBadge(s)}
                    <span class="font-bold">${s}家</span>
                  </div>
                  <span class="text-sm font-bold tabular-nums ${scoreClass(avgTot)}">${esc(fmtScoreAvg(avgTot))}</span>
                </div>
                <div class="grid grid-cols-2 gap-2 text-xs">
                  <div>
                    <div class="text-[var(--muted-foreground)]">平均着順</div>
                    <div class="font-bold text-sm tabular-nums">${avgRank.toFixed(3)}</div>
                  </div>
                  <div>
                    <div class="text-[var(--muted-foreground)]">トップ率 / ラス率</div>
                    <div class="font-bold text-sm tabular-nums"><span class="score-pos">${topRate.toFixed(1)}%</span> / <span class="score-neg">${lastRate.toFixed(1)}%</span></div>
                  </div>
                </div>
                <div class="space-y-1">
                  ${rankDistBar(ss.ranks, ss.count)}
                  <div class="text-xs text-[var(--muted-foreground)] tabular-nums">着順内訳: ${ss.ranks.join("-")} (計${ss.count}局)</div>
                </div>
              </div>
            `;
          }).join("")}
        </div>
      </section>

      <!-- Per-Player Seat Table (Enhances Excel R50-R62) -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div>
            <h2 class="text-base font-bold">個人別 座順バランス・家別成績</h2>
            <p class="text-xs text-[var(--muted-foreground)]">元表の座順回数表に加えて、家別の平均着順・合計点も確認できます</p>
          </div>
          <div class="inline-flex rounded-lg border border-[var(--border)] bg-[var(--content)] p-0.5 text-xs self-start">
            <button type="button" data-seat-metric="count" class="px-2.5 py-1 rounded-md font-medium ${state.seatTableMetric === 'count' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">回数 (元表)</button>
            <button type="button" data-seat-metric="avgRank" class="px-2.5 py-1 rounded-md font-medium ${state.seatTableMetric === 'avgRank' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">平均着順</button>
            <button type="button" data-seat-metric="total" class="px-2.5 py-1 rounded-md font-medium ${state.seatTableMetric === 'total' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">合計点</button>
          </div>
        </div>

        <div class="overflow-x-auto">
          <table class="w-full text-xs border-collapse min-w-[520px]">
            <thead>
              <tr class="border-b border-[var(--border)] text-[var(--muted-foreground)] text-right">
                <th class="py-2 pr-3 text-left font-medium">選手名</th>
                <th class="py-2 pr-3 text-left font-medium">チーム</th>
                ${SEATS.map(s => `<th class="py-2 px-3 font-medium">${s}家</th>`).join("")}
                <th class="py-2 pl-3 font-medium">総合</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-[var(--card-border)]">
              ${playersSorted.map(p => `
                <tr class="hover:bg-[var(--content)]">
                  <td class="py-2 pr-3 font-bold text-left">
                    <button type="button" class="player-link" data-open-player="${esc(p.name)}">${esc(p.name)}</button>
                  </td>
                  <td class="py-2 pr-3 text-left">${teamBadge(p.teamId, p.teamName)}</td>
                  ${SEATS.map(s => {
                    const ps = p.bySeat[s];
                    if (state.seatTableMetric === "count") {
                      const cls = ps.count === 3 ? "font-bold text-[var(--foreground)]" : ps.count === 1 ? "text-[var(--muted-foreground)]" : "";
                      return `<td class="py-2 px-3 text-right tabular-nums ${cls}">${ps.count}回</td>`;
                    }
                    if (state.seatTableMetric === "avgRank") {
                      const ar = ps.rankSum / ps.count;
                      const cls = ar <= 1.75 ? "score-pos font-bold" : ar >= 3.25 ? "score-neg font-bold" : "";
                      return `<td class="py-2 px-3 text-right tabular-nums ${cls}">${ar.toFixed(2)} <span class="text-[var(--muted-foreground)] font-normal">(${ps.count})</span></td>`;
                    }
                    return `<td class="py-2 px-3 text-right tabular-nums font-semibold ${scoreClass(ps.total)}">${esc(fmtScore(ps.total))}</td>`;
                  }).join("")}
                  <td class="py-2 pl-3 text-right tabular-nums font-bold ${scoreClass(p.total)}">${esc(fmtScore(p.total))}</td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
      </section>

      <!-- Head-to-Head 12x12 Matrix -->
      <section class="surface-card p-4 sm:p-5 space-y-3">
        <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div>
            <h2 class="text-base font-bold">同卓対戦マトリクス（行選手から見た列選手への成績）</h2>
            <p class="text-xs text-[var(--muted-foreground)]">セルをクリックすると2名が同卓した全対局の明細を下部に表示します</p>
          </div>
          <div class="inline-flex rounded-lg border border-[var(--border)] bg-[var(--content)] p-0.5 text-xs self-start">
            <button type="button" data-h2h-metric="record" class="px-2.5 py-1 rounded-md font-medium ${state.h2hMetric === 'record' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">先着-後着</button>
            <button type="button" data-h2h-metric="diff" class="px-2.5 py-1 rounded-md font-medium ${state.h2hMetric === 'diff' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">平均点差</button>
            <button type="button" data-h2h-metric="meetings" class="px-2.5 py-1 rounded-md font-medium ${state.h2hMetric === 'meetings' ? 'bg-[var(--primary)] text-[var(--primary-foreground)]' : 'text-[var(--muted-foreground)]'}">同卓数</button>
          </div>
        </div>

        <div class="overflow-x-auto">
          <table class="w-full text-xs border-collapse min-w-[740px]">
            <thead>
              <tr class="border-b border-[var(--border)] text-[var(--muted-foreground)]">
                <th class="py-2 pr-2 text-left font-medium sticky left-0 bg-[var(--card)]">行 ＼ 列</th>
                ${playersSorted.map(p => `<th class="py-2 px-1.5 text-center font-medium whitespace-nowrap">${esc(p.name)}</th>`).join("")}
              </tr>
            </thead>
            <tbody class="divide-y divide-[var(--card-border)]">
              ${playersSorted.map(pa => `
                <tr>
                  <td class="py-1.5 pr-2 font-bold whitespace-nowrap sticky left-0 bg-[var(--card)]">
                    <button type="button" class="player-link" data-open-player="${esc(pa.name)}">${esc(pa.name)}</button>
                  </td>
                  ${playersSorted.map(pb => {
                    if (pa.name === pb.name) {
                      return `<td class="py-1.5 px-1 text-center text-[var(--muted-foreground)] bg-[var(--content)]">—</td>`;
                    }
                    const rec = DATA.h2h[pa.name][pb.name];
                    const isSel = state.h2hSelectedPair && state.h2hSelectedPair[0] === pa.name && state.h2hSelectedPair[1] === pb.name;
                    if (!rec.meetings) {
                      return `<td class="py-1.5 px-1 text-center text-[var(--muted-foreground)] opacity-45 cursor-pointer hover:opacity-100" data-h2h-pair="${esc(pa.name)}|${esc(pb.name)}">0</td>`;
                    }
                    let text = "";
                    let bg = "";
                    if (state.h2hMetric === "record") {
                      text = `${rec.wins}-${rec.losses}`;
                      if (rec.wins > rec.losses) bg = "background-color: color-mix(in srgb, var(--success) 16%, transparent); color: var(--success); font-weight: 600;";
                      else if (rec.wins < rec.losses) bg = "background-color: color-mix(in srgb, var(--error) 14%, transparent); color: var(--error); font-weight: 600;";
                    } else if (state.h2hMetric === "diff") {
                      const avgDiff = rec.diffSum / rec.meetings;
                      text = state.unitMode === "pt" ? (avgDiff > 0 ? "+" : "") + (avgDiff / 10).toFixed(0) : (avgDiff > 0 ? "+" : "") + Math.round(avgDiff);
                      if (avgDiff > 50) bg = "background-color: color-mix(in srgb, var(--success) 16%, transparent); color: var(--success); font-weight: 600;";
                      else if (avgDiff < -50) bg = "background-color: color-mix(in srgb, var(--error) 14%, transparent); color: var(--error); font-weight: 600;";
                    } else {
                      text = `${rec.meetings}回`;
                      if (rec.meetings >= 4) bg = "background-color: color-mix(in srgb, var(--chart-1) 18%, transparent); font-weight: 600;";
                    }
                    return `<td class="py-1.5 px-1 text-center tabular-nums cursor-pointer transition-opacity hover:opacity-80 ${isSel ? 'ring-2 ring-inset ring-[var(--primary)]' : ''}" style="${bg}" data-h2h-pair="${esc(pa.name)}|${esc(pb.name)}" title="${esc(pa.name)} vs ${esc(pb.name)}: ${rec.wins}勝${rec.losses}敗 (同卓${rec.meetings}回)">${text}</td>`;
                  }).join("")}
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>

        ${pairDetailHtml}
      </section>

      <!-- Scoring Formula Spec -->
      <section class="surface-card p-4 sm:p-5 space-y-2.5 text-xs">
        <h2 class="text-sm font-bold">得点計算ルール（Excel元表の数式仕様）</h2>
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
          <div class="subtle-box p-2.5">
            <div class="text-[var(--muted-foreground)]">原点・返し</div>
            <div class="font-semibold">25,000点持ち / 30,000点返し</div>
          </div>
          <div class="subtle-box p-2.5">
            <div class="text-[var(--muted-foreground)]">ウマ・オカ</div>
            <div class="font-semibold">10-30（1位にオカ+200加算）</div>
          </div>
          <div class="subtle-box p-2.5">
            <div class="text-[var(--muted-foreground)]">順位点 − 3万点</div>
            <div class="font-semibold tabular-nums">1位:+200 / 2位:-200 / 3位:-400 / 4位:-600</div>
          </div>
          <div class="subtle-box p-2.5">
            <div class="text-[var(--muted-foreground)]">合計点計算式</div>
            <div class="font-semibold">素点(上3桁) + (順位点 − 300)</div>
          </div>
        </div>
      </section>
    `;
  }

  // ==================== PLAYER DETAIL MODAL ====================
  function openPlayerModal(name) {
    const p = DATA.playerByName[name];
    if (!p) return;
    state.modalPlayer = name;

    const modal = document.getElementById("player-modal");
    const titleEl = document.getElementById("modal-player-title");
    const teamEl = document.getElementById("modal-player-team");
    const rankEl = document.getElementById("modal-player-rank");
    const bodyEl = document.getElementById("modal-player-body");

    titleEl.textContent = p.name;
    teamEl.innerHTML = `<span class="inline-block w-2 h-2 rounded-full mr-1" style="background-color:${TEAM_COLORS[p.teamId]}"></span>${esc(p.teamName)}`;
    teamEl.className = "text-xs px-2 py-0.5 rounded-full border border-[var(--card-border)] bg-[var(--content)]";
    rankEl.textContent = `個人 ${p.standing}位 / 12名`;

    // Best & worst opponents (min 2 meetings)
    const oppList = Object.entries(DATA.h2h[p.name])
      .filter(([other, r]) => other !== p.name && r.meetings >= 2)
      .map(([other, r]) => ({ other, ...r, avgDiff: r.diffSum / r.meetings }));
    const bestOpp = oppList.slice().sort((a, b) => b.avgDiff - a.avgDiff)[0];
    const worstOpp = oppList.slice().sort((a, b) => a.avgDiff - b.avgDiff)[0];

    const sparkCfg = {
      id: "modal-spark",
      ariaLabel: `${p.name}の累計スコア推移`,
      labels: ["開始", "R1", "R2", "R3", "R4", "R5", "R6", "R7", "R8"],
      height: 185,
      series: [{
        name: p.name,
        color: TEAM_COLORS[p.teamId],
        values: p.cumSeries,
        deltas: p.roundTotals,
        width: 3
      }]
    };
    activeChartConfigs["modal-spark"] = sparkCfg;

    bodyEl.innerHTML = `
      <!-- Core Metrics Grid -->
      <div class="grid grid-cols-2 sm:grid-cols-4 gap-2.5 text-xs">
        <div class="subtle-box p-3">
          <div class="text-[var(--muted-foreground)]">総合合計点</div>
          <div class="text-lg font-bold tabular-nums ${scoreClass(p.total)}">${esc(fmtScore(p.total))}</div>
        </div>
        <div class="subtle-box p-3">
          <div class="text-[var(--muted-foreground)]">平均着順</div>
          <div class="text-lg font-bold tabular-nums">${p.avgRank.toFixed(3)}</div>
          <div class="text-[var(--muted-foreground)] tabular-nums">${p.ranks.join("-")}</div>
        </div>
        <div class="subtle-box p-3">
          <div class="text-[var(--muted-foreground)]">トップ / 連対 / ラス回避</div>
          <div class="text-sm font-bold tabular-nums mt-0.5">${p.topRate.toFixed(0)}% / ${p.rentaiRate.toFixed(0)}% / ${p.avoidLastRate.toFixed(0)}%</div>
          <div class="text-[var(--muted-foreground)]">最大連勝 ${p.maxTopStreak}・連対 ${p.maxRentaiStreak}</div>
        </div>
        <div class="subtle-box p-3">
          <div class="text-[var(--muted-foreground)]">最高 / 最低素点</div>
          <div class="text-sm font-bold tabular-nums mt-0.5">${esc(fmtRaw(p.maxRaw))} / <span class="${p.minRaw < 0 ? 'score-neg' : ''}">${esc(fmtRaw(p.minRaw))}</span></div>
          <div class="text-[var(--muted-foreground)]">平均素点 ${esc(fmtRawAvg(p.avgRaw))}</div>
        </div>
      </div>

      <!-- Score Trajectory -->
      <div class="space-y-2">
        <div class="text-xs font-bold text-[var(--muted-foreground)]">累計スコア推移</div>
        ${renderLineChartSVG(sparkCfg)}
      </div>

      <!-- Seat Breakdown & Opponents -->
      <div class="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
        <div class="subtle-box p-3 space-y-2">
          <div class="font-bold text-[var(--muted-foreground)]">座順別成績</div>
          <div class="grid grid-cols-4 gap-2 text-center">
            ${SEATS.map(s => {
              const ps = p.bySeat[s];
              return `
                <div class="surface-card p-2 space-y-0.5">
                  <div class="font-bold">${s}家 (${ps.count})</div>
                  <div class="tabular-nums text-[var(--muted-foreground)]">着 ${(ps.rankSum / ps.count).toFixed(2)}</div>
                  <div class="tabular-nums font-semibold ${scoreClass(ps.total)}">${esc(fmtScore(ps.total))}</div>
                </div>
              `;
            }).join("")}
          </div>
        </div>

        <div class="subtle-box p-3 space-y-2">
          <div class="font-bold text-[var(--muted-foreground)]">同卓相性（2回以上同卓）</div>
          <div class="space-y-1.5">
            ${bestOpp ? `
              <div class="flex items-center justify-between surface-card px-2.5 py-1.5">
                <span>好相性: <button type="button" class="player-link font-bold" data-open-player="${esc(bestOpp.other)}">${esc(bestOpp.other)}</button> (${bestOpp.wins}勝${bestOpp.losses}敗)</span>
                <span class="font-bold tabular-nums score-pos">${esc(fmtScoreAvg(bestOpp.avgDiff))}/戦</span>
              </div>
            ` : ""}
            ${worstOpp ? `
              <div class="flex items-center justify-between surface-card px-2.5 py-1.5">
                <span>苦戦相手: <button type="button" class="player-link font-bold" data-open-player="${esc(worstOpp.other)}">${esc(worstOpp.other)}</button> (${worstOpp.wins}勝${worstOpp.losses}敗)</span>
                <span class="font-bold tabular-nums score-neg">${esc(fmtScoreAvg(worstOpp.avgDiff))}/戦</span>
              </div>
            ` : ""}
          </div>
        </div>
      </div>

      <!-- Full 8-Round Match History -->
      <div class="space-y-2">
        <div class="text-xs font-bold text-[var(--muted-foreground)]">全8半荘 対局履歴</div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs border-collapse min-w-[540px]">
            <thead>
              <tr class="border-b border-[var(--border)] text-[var(--muted-foreground)] text-left">
                <th class="py-1.5 pr-2 font-medium">回戦・卓</th>
                <th class="py-1.5 pr-2 font-medium text-center">座順</th>
                <th class="py-1.5 pr-2 font-medium text-center">着順</th>
                <th class="py-1.5 pr-2 font-medium text-right">素点</th>
                <th class="py-1.5 pr-2 font-medium text-right">合計点</th>
                <th class="py-1.5 pr-2 font-medium text-right">累計</th>
                <th class="py-1.5 font-medium">同卓相手</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-[var(--card-border)]">
              ${p.games.map(g => `
                <tr class="hover:bg-[var(--content)]">
                  <td class="py-1.5 pr-2 font-semibold whitespace-nowrap">${g.round}回戦 ${g.table}卓</td>
                  <td class="py-1.5 pr-2 text-center">${g.seat}</td>
                  <td class="py-1.5 pr-2 text-center">${rankBadge(g.rank)}</td>
                  <td class="py-1.5 pr-2 text-right tabular-nums ${g.raw < 0 ? 'score-neg font-bold' : ''}">${esc(fmtRaw(g.raw))}</td>
                  <td class="py-1.5 pr-2 text-right font-bold tabular-nums ${scoreClass(g.total)}">${esc(fmtScore(g.total))}</td>
                  <td class="py-1.5 pr-2 text-right tabular-nums ${scoreClass(g.cumAfter)}">${esc(fmtScore(g.cumAfter))}</td>
                  <td class="py-1.5 text-[var(--muted-foreground)]">
                    ${g.opponents.map(o => `<button type="button" class="player-link" data-open-player="${esc(o.player)}">${esc(o.player)}</button>(${o.rank}位)`).join("・")}
                  </td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
      </div>
    `;

    modal.classList.remove("hidden");
    modal.classList.add("flex");
    bindChartTooltips();
    bindPlayerLinks(bodyEl);
  }

  function closePlayerModal() {
    const modal = document.getElementById("player-modal");
    modal.classList.add("hidden");
    modal.classList.remove("flex");
    state.modalPlayer = null;
  }

  function bindPlayerLinks(root) {
    root.querySelectorAll("[data-open-player]").forEach(el => {
      el.addEventListener("click", e => {
        e.stopPropagation();
        openPlayerModal(el.dataset.openPlayer);
      });
    });
  }

  // ==================== RENDER & EVENT WIRING ====================
  function syncHeaderControls() {
    const btnExcel = document.getElementById("unit-excel");
    const btnPt = document.getElementById("unit-pt");
    if (state.unitMode === "excel") {
      btnExcel.className = "px-2.5 py-1.5 rounded-md font-semibold bg-[var(--primary)] text-[var(--primary-foreground)]";
      btnPt.className = "px-2.5 py-1.5 rounded-md font-medium text-[var(--muted-foreground)] hover:text-[var(--foreground)]";
    } else {
      btnPt.className = "px-2.5 py-1.5 rounded-md font-semibold bg-[var(--primary)] text-[var(--primary-foreground)]";
      btnExcel.className = "px-2.5 py-1.5 rounded-md font-medium text-[var(--muted-foreground)] hover:text-[var(--foreground)]";
    }

    document.querySelectorAll("[data-tab]").forEach(btn => {
      btn.setAttribute("aria-selected", String(btn.dataset.tab === state.activeTab));
    });
  }

  function render() {
    activeChartConfigs = {};
    activeMatrixTooltipData = null;
    syncHeaderControls();
    const main = document.getElementById("main-content");

    if (state.activeTab === "overview") main.innerHTML = renderOverview();
    else if (state.activeTab === "players") main.innerHTML = renderPlayers();
    else if (state.activeTab === "rankings") main.innerHTML = renderRankings();
    else if (state.activeTab === "matrix") main.innerHTML = renderMatrix();
    else if (state.activeTab === "teams") main.innerHTML = renderTeams();
    else if (state.activeTab === "matches") main.innerHTML = renderMatches();
    else if (state.activeTab === "analytics") main.innerHTML = renderAnalytics();

    bindViewEvents(main);
    bindChartTooltips();
    bindMatrixTooltips();
    bindPlayerLinks(main);

    if (state.modalPlayer) {
      openPlayerModal(state.modalPlayer);
    }
  }

  function bindViewEvents(main) {
    main.querySelectorAll("[data-jump-tab]").forEach(el => {
      el.addEventListener("click", () => {
        state.activeTab = el.dataset.jumpTab;
        render();
      });
    });

    main.querySelectorAll("[data-overview-chart]").forEach(el => {
      el.addEventListener("click", () => {
        state.overviewChartMode = el.dataset.overviewChart;
        render();
      });
    });

    main.querySelectorAll("[data-toggle-chart-player]").forEach(el => {
      el.addEventListener("click", () => {
        const name = el.dataset.toggleChartPlayer;
        const idx = state.selectedChartPlayers.indexOf(name);
        if (idx >= 0) state.selectedChartPlayers.splice(idx, 1);
        else state.selectedChartPlayers.push(name);
        render();
      });
    });

    main.querySelectorAll("[data-chart-preset]").forEach(el => {
      el.addEventListener("click", () => {
        const p = el.dataset.chartPreset;
        if (p === "top4") state.selectedChartPlayers = DATA.players.slice(0, 4).map(x => x.name);
        else if (p === "bottom4") state.selectedChartPlayers = DATA.players.slice(-4).map(x => x.name);
        else if (p === "all") state.selectedChartPlayers = DATA.players.map(x => x.name);
        render();
      });
    });

    main.querySelectorAll("[data-player-team-filter]").forEach(el => {
      el.addEventListener("click", () => {
        state.playersTeamFilter = el.dataset.playerTeamFilter;
        render();
      });
    });

    const searchEl = main.querySelector("#player-search-input");
    if (searchEl) {
      searchEl.addEventListener("input", e => {
        const pos = e.target.selectionStart;
        state.playersSearch = e.target.value;
        render();
        const next = document.getElementById("player-search-input");
        if (next) { next.focus(); next.setSelectionRange(pos, pos); }
      });
    }

    main.querySelectorAll("[data-sort]").forEach(el => {
      el.addEventListener("click", () => {
        const k = el.dataset.sort;
        if (state.playersSortKey === k) {
          state.playersSortDir = state.playersSortDir === "desc" ? "asc" : "desc";
        } else {
          state.playersSortKey = k;
          state.playersSortDir = (k === "avgRank" || k === "standing" || k === "name" || k === "teamName") ? "asc" : "desc";
        }
        render();
      });
    });

    // Metric Rankings tab events
    main.querySelectorAll("[data-ranking-cat]").forEach(el => {
      el.addEventListener("click", () => {
        const cat = el.dataset.rankingCat;
        state.rankingsCategory = cat;
        if (cat !== "all") {
          const cur = RANKING_METRICS.find(m => m.id === state.rankingsFocusId);
          if (!cur || cur.category !== cat) {
            const first = RANKING_METRICS.find(m => m.category === cat);
            if (first) state.rankingsFocusId = first.id;
          }
        }
        render();
      });
    });

    const rtFilter = main.querySelector("#ranking-team-filter");
    if (rtFilter) rtFilter.addEventListener("change", e => { state.rankingsTeamFilter = e.target.value; render(); });

    main.querySelectorAll("[data-ranking-limit]").forEach(el => {
      el.addEventListener("click", () => {
        state.rankingsCardShowAll = el.dataset.rankingLimit === "all";
        render();
      });
    });

    const rFocusSel = main.querySelector("#ranking-focus-select");
    if (rFocusSel) rFocusSel.addEventListener("change", e => { state.rankingsFocusId = e.target.value; render(); });

    main.querySelectorAll("[data-focus-metric]").forEach(el => {
      el.addEventListener("click", () => {
        state.rankingsFocusId = el.dataset.focusMetric;
        render();
        const panel = document.getElementById("ranking-focus-panel");
        if (panel && typeof panel.scrollIntoView === "function") {
          panel.scrollIntoView({ behavior: "smooth", block: "start" });
        }
      });
    });

    // Positioning Matrix tab events
    main.querySelectorAll("[data-matrix-preset]").forEach(el => {
      el.addEventListener("click", () => {
        state.matrixPreset = el.dataset.matrixPreset;
        render();
      });
    });

    main.querySelectorAll("[data-matrix-team]").forEach(el => {
      el.addEventListener("click", () => {
        state.matrixTeamFilter = el.dataset.matrixTeam;
        render();
      });
    });

    const mxSel = main.querySelector("#matrix-custom-x");
    if (mxSel) mxSel.addEventListener("change", e => { state.matrixCustomX = e.target.value; render(); });
    const mySel = main.querySelector("#matrix-custom-y");
    if (mySel) mySel.addEventListener("change", e => { state.matrixCustomY = e.target.value; render(); });

    const mSwap = main.querySelector("#matrix-swap-axes");
    if (mSwap) {
      mSwap.addEventListener("click", () => {
        const tmp = state.matrixCustomX;
        state.matrixCustomX = state.matrixCustomY;
        state.matrixCustomY = tmp;
        render();
      });
    }

    main.querySelectorAll("[data-matrix-pin]").forEach(el => {
      el.addEventListener("click", e => {
        e.stopPropagation();
        const name = el.dataset.matrixPin;
        state.matrixHighlightPlayer = state.matrixHighlightPlayer === name ? null : name;
        render();
      });
    });

    const mClear = main.querySelector("#matrix-clear-highlight");
    if (mClear) {
      mClear.addEventListener("click", () => {
        state.matrixHighlightPlayer = null;
        render();
      });
    }

    const mr = main.querySelector("#match-round-filter");
    if (mr) mr.addEventListener("change", e => { state.matchesRoundFilter = e.target.value; render(); });
    const mp = main.querySelector("#match-player-filter");
    if (mp) mp.addEventListener("change", e => { state.matchesPlayerFilter = e.target.value; render(); });
    const mt = main.querySelector("#match-table-filter");
    if (mt) mt.addEventListener("change", e => { state.matchesTableFilter = e.target.value; render(); });
    const mtobi = main.querySelector("#match-tobi-only");
    if (mtobi) mtobi.addEventListener("change", e => { state.matchesTobiOnly = e.target.checked; render(); });

    main.querySelectorAll("[data-seat-metric]").forEach(el => {
      el.addEventListener("click", () => {
        state.seatTableMetric = el.dataset.seatMetric;
        render();
      });
    });

    main.querySelectorAll("[data-h2h-metric]").forEach(el => {
      el.addEventListener("click", () => {
        state.h2hMetric = el.dataset.h2hMetric;
        render();
      });
    });

    main.querySelectorAll("[data-h2h-pair]").forEach(el => {
      el.addEventListener("click", () => {
        const [a, b] = el.dataset.h2hPair.split("|");
        state.h2hSelectedPair = [a, b];
        render();
      });
    });

    const clearH2h = main.querySelector("#clear-h2h-pair");
    if (clearH2h) {
      clearH2h.addEventListener("click", () => {
        state.h2hSelectedPair = null;
        render();
      });
    }
  }

  // Initialize static listeners
  function init() {
    const quickSel = document.getElementById("quick-player-select");
    DATA.players.forEach(p => {
      const opt = document.createElement("option");
      opt.value = p.name;
      opt.textContent = `${p.standing}位: ${p.name} (${p.teamName})`;
      quickSel.appendChild(opt);
    });
    quickSel.addEventListener("change", e => {
      if (e.target.value) {
        openPlayerModal(e.target.value);
        e.target.value = "";
      }
    });

    document.getElementById("unit-excel").addEventListener("click", () => {
      state.unitMode = "excel";
      render();
    });
    document.getElementById("unit-pt").addEventListener("click", () => {
      state.unitMode = "pt";
      render();
    });

    document.querySelectorAll("[data-tab]").forEach(btn => {
      btn.addEventListener("click", () => {
        state.activeTab = btn.dataset.tab;
        render();
      });
    });

    document.getElementById("modal-close-btn").addEventListener("click", closePlayerModal);
    document.getElementById("player-modal").addEventListener("click", e => {
      if (e.target.id === "player-modal") closePlayerModal();
    });
    document.addEventListener("keydown", e => {
      if (e.key === "Escape" && state.modalPlayer) closePlayerModal();
    });

    const themeBtn = document.getElementById("theme-toggle");
    function isDarkMode() {
      const root = document.documentElement;
      if (root.classList.contains("dark")) return true;
      if (root.classList.contains("light")) return false;
      return Boolean(window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches);
    }
    function syncThemeButton() {
      if (themeBtn) themeBtn.textContent = isDarkMode() ? "ライト" : "ダーク";
    }
    if (themeBtn) {
      themeBtn.addEventListener("click", () => {
        const nextDark = !isDarkMode();
        const root = document.documentElement;
        root.classList.remove("dark", "light");
        root.classList.add(nextDark ? "dark" : "light");
        try { localStorage.setItem("theme", nextDark ? "dark" : "light"); } catch (e) {}
        syncThemeButton();
        if (typeof window.dispatchEvent === "function" && typeof Event === "function") {
          window.dispatchEvent(new Event("themechange"));
        } else {
          render();
        }
      });
    }
    syncThemeButton();

    window.addEventListener("themechange", () => render());
    render();
  }

  init();
})();
