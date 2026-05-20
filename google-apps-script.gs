/**
 * SacTrack — webhook Google Apps Script v3
 *
 * INSTALLATION (5 min) :
 *  1. Ouvre Google Sheets, crée une nouvelle feuille vide
 *  2. Menu Extensions > Apps Script
 *  3. Colle ce code (remplace tout ce qu'il y a déjà)
 *  4. Clique sur "Déployer" (en haut à droite) > "Nouveau déploiement"
 *  5. Roue crantée > "Application Web"
 *  6. Description : SacTrack v3
 *     Exécuter en tant que : Moi
 *     Qui a accès : Tout le monde
 *  7. Clique "Déployer", autorise l'accès Google
 *  8. Copie l'URL "Application Web" (...exec)
 *  9. Colle cette URL dans SacTrack > ⚙️ > URL du webhook
 * 10. Clique "Tester la connexion" dans l'app → tu dois voir ✓
 *
 * ONGLETS CRÉÉS AUTOMATIQUEMENT :
 *  - "Sacs"         : historique de chaque chargement/déchargement
 *  - "Stats"        : snapshots de statistiques envoyés depuis l'app
 *  - "Stats_Horaire": détail heure par heure pour chaque snapshot
 */

const SHEET_SACS    = 'Sacs';
const SHEET_STATS   = 'Stats';
const SHEET_HORAIRE = 'Stats_Horaire';

const DARK_BG    = '#1e293b';
const DARK_TEXT  = '#ffffff';
const STATS_BG   = '#0f172a';
const STATS_TEXT = '#38bdf8'; // bleu clair

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // Ping de test
    if (data.test) {
      return jsonResponse({ ok: true, message: 'test reçu', timestamp: data.timestamp });
    }

    const events = Array.isArray(data.events) ? data.events : [data];

    // Séparer événements sacs et snapshots stats
    const sacEvents   = events.filter(ev => ev.event !== 'stats_snapshot');
    const statEvents  = events.filter(ev => ev.event === 'stats_snapshot');

    let written = 0;

    // ── Onglet Sacs ──
    if (sacEvents.length > 0) {
      const sheet = getOrCreateSacsSheet();
      const rows = sacEvents.map(ev => [
        ev.eventTime  ? new Date(ev.eventTime)  : new Date(),
        ev.timestamp  ? new Date(ev.timestamp)  : '',
        ev.event      || '',
        ev.bagId      || '',
        ev.regionName || '',
        ev.regionColor|| '',
        ev.hasLabel   ? 'oui' : 'non',
        ev.device     || ''
      ]);
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      written += rows.length;
    }

    // ── Onglet Stats + Stats_Horaire ──
    if (statEvents.length > 0) {
      const statsSheet   = getOrCreateStatsSheet();
      const horaireSheet = getOrCreateHoraireSheet();

      for (const snap of statEvents) {
        const ts = snap.timestamp ? new Date(snap.timestamp) : new Date();

        // Résumé régions en texte compact : "Paris:12 Lyon:8 …"
        const regionsText = (snap.regionBreakdown || [])
          .map(r => r.name + ':' + r.count)
          .join(' | ');

        // Ligne principale Stats
        const statsRow = [
          ts,
          snap.device         || '',
          snap.totalBags      || 0,
          snap.loads24h       || 0,
          snap.unloads24h     || 0,
          snap.loads3d        || 0,
          snap.unloads3d      || 0,
          snap.peakHour       || '—',
          snap.peakLoads      || 0,
          regionsText
        ];
        statsSheet.getRange(statsSheet.getLastRow() + 1, 1, 1, statsRow.length).setValues([statsRow]);
        written++;

        // Détail horaire (24 lignes, une par heure)
        if (Array.isArray(snap.loadsPerHour) && snap.loadsPerHour.length === 24) {
          const now = snap.timestamp || Date.now();
          const horaireRows = snap.loadsPerHour.map((l, i) => {
            // i=0 → heure la plus ancienne (il y a 24h), i=23 → heure la plus récente
            const hStart = new Date(now - (23 - i + 1) * 3600 * 1000);
            const hLabel = hStart.getHours() + 'h';
            return [
              ts,
              snap.device || '',
              hLabel,
              l,
              (snap.unloadsPerHour || [])[i] || 0
            ];
          });
          horaireSheet.getRange(horaireSheet.getLastRow() + 1, 1, horaireRows.length, horaireRows[0].length).setValues(horaireRows);
          written += horaireRows.length;
        }
      }
    }

    return jsonResponse({ ok: true, written });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doGet() {
  return jsonResponse({ ok: true, service: 'SacTrack', version: 3, status: 'ready' });
}

// ── Feuille SACS ──
function getOrCreateSacsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SACS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SACS);
    const headers = ['Date événement','Date sac','Type','BagID','Région','Couleur région','Étiquette','Appareil'];
    sheet.appendRow(headers);
    styleHeader(sheet, headers.length, DARK_BG, DARK_TEXT);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  } else if (sheet.getLastRow() === 0) {
    const headers = ['Date événement','Date sac','Type','BagID','Région','Couleur région','Étiquette','Appareil'];
    sheet.appendRow(headers);
    styleHeader(sheet, headers.length, DARK_BG, DARK_TEXT);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ── Feuille STATS ──
function getOrCreateStatsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_STATS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_STATS);
    const headers = [
      'Snapshot (date/heure)',
      'Appareil',
      'Total en stock',
      'Chargés 24h',
      'Déchargés 24h',
      'Chargés 3 jours',
      'Déchargés 3 jours',
      'Heure de pointe',
      'Sacs heure de pointe',
      'Régions (stock)'
    ];
    sheet.appendRow(headers);
    styleHeader(sheet, headers.length, STATS_BG, STATS_TEXT);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  }
  return sheet;
}

// ── Feuille STATS_HORAIRE ──
function getOrCreateHoraireSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_HORAIRE);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_HORAIRE);
    const headers = ['Snapshot (date/heure)', 'Appareil', 'Heure', 'Chargements', 'Déchargements'];
    sheet.appendRow(headers);
    styleHeader(sheet, headers.length, STATS_BG, STATS_TEXT);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  }
  return sheet;
}

function styleHeader(sheet, numCols, bg, color) {
  sheet.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setBackground(bg)
    .setFontColor(color);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
