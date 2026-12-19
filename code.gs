// ============================================================
// EXCELIS PREPAS — BACKEND GOOGLE APPS SCRIPT
// Cours de soutien des congés de Noël (© 2026 TAngaConcept)
// ============================================================

const SHEET_NAME = 'Inscriptions';
const ADMIN_PASSWORD = 'Excelis2026'; // Change ce mot de passe avant de déployer !

// Table interne Établissement -> Zone (invisible pour les élèves)
const SCHOOL_ZONES = {
  "LYCEE DE NGOUSSO-NGOULMEKONG": "Zone A",
  "LYCÉE BILINGUE DE MIMBOMAN": "Zone A",
  "LYCÉE BILINGUE DE YAOUNDÉ": "Zone A",
  "LYCÉE DE NKOLMESSENG": "Zone A",
  "LYCEE TECHNIQUE SOA": "Zone A",
  "LYCEE DE SOA": "Zone A",
  "LYCEE DE MBANSAN": "Zone A",
  "INSTITUT POLYVALENT BILINGUE WAGUE": "Zone A",
  "COLLEGE BILINGUE SAINTE GRÂCE": "Zone A",
  "COLLEGE POLYVALENT SAINT AUGUSTIN CAMPUS A": "Zone A",
  "COLLEGE POLYVALENT SAINT AUGUSTIN CAMPUS B": "Zone A",
  "COLLEGE BILINGUE LILAS": "Zone A",
  "COLLEGE CATHOLIQUE DON BOSCO": "Zone A",
  "COLLEGE NOTRE DAME DES VICTOIRES": "Zone A",
  "COLLEGE NOTRE DAME DES LOURDES": "Zone A",
  "COLLEGE LEADERSHIP": "Zone A",
  "COLLEGE SAINTE GRACE": "Zone A",
  "COLLEGE BILINGUE MONTESQUIEU": "Zone A",
  "COLLEGE LA ROUSSE": "Zone A",
  "COLLEGE COLOMBE D'OR": "Zone A",
  "COLLEGE MONGO BETI": "Zone A",
  "CAMEROON SCHOOL OF EXCELLENCE": "Zone A",
  "COLLEGE PYTHAGORE": "Zone A",
  "COLLEGE BILINGUE TCHEUTCHOUA": "Zone A",
  "COLLEGE SUCCÈS": "Zone A",
  "COLLEGE GEORGES BRASSENS": "Zone A",
  "COLLEGE SOS HINTEL": "Zone A",
  "COLLEGE TOUSSAINT ANTOINE": "Zone A",
  "COLLEGE POLYVALENT L'ESPÉRANCE": "Zone A",
  "INSTITUT RAMCHEL": "Zone A",
  "COLLEGE MARIE BERNARD": "Zone A",
  "COLLEGE IMHOTEP": "Zone A",
  "COLLEGE CHANTERELLES": "Zone A",
  "DIVINE BILINGUAL COLLEGE": "Zone A",
  "COMPLEXE SCOLAIRE BILINGUE DIVINE ET BLONDIN": "Zone A",
  "COLLÈGE GOLDEN": "Zone A",
  "COLLÈGE DJA'ANKEU": "Zone A",
  "COLLEGE BILINGUE INTERNATIONAL « LE PRESTIGE »": "Zone A",
  "COLLÈGE SHAKESPEARE": "Zone A",
  "COLLÈGE JEAN XXIII": "Zone A",
  "COLLÈGE SEED EMMANUEL": "Zone A",
  "COLLÈGE LES KAMITES": "Zone A",
  "LYCÉE MODERNE DE NKOZOA": "Zone B",
  "LYCÉE DE NYOM": "Zone B",
  "LYCÉE DE NKOLODOM": "Zone B",
  "LYCÉE BILINGUE DE NKOZOA": "Zone B",
  "LYCÉE DE MBALLA 2": "Zone B",
  "LYCÉE BILINGUE D'EMANA": "Zone B",
  "COLLÈGE BENIGNA": "Zone B",
  "COLLÈGE JEAN TABI": "Zone B",
  "COLLÈGE LA FORGE": "Zone B",
  "COLLÈGE HENRI VIETER": "Zone B",
  "COLLÈGE ADVENTISTE DE NYOM": "Zone B",
  "COLLÈGE MBOUNGANG PASCAL": "Zone B",
  "COLLÈGE LES CITOYENS": "Zone B",
  "COLLÈGE DEO GRATIAS": "Zone B",
  "COLLÈGE UBUNTU": "Zone B",
  "COLLÈGE ENFANT D'AFRIQUE": "Zone B",
  "LYCÉE D'EZEZANG": "Zone B",
  "COLLÈGE TOUMWA": "Zone B",
  "COLLÈGE FAPO": "Zone B",
  "COLLÈGE ORNEL": "Zone B",
  "COLLÈGE HONOR": "Zone B",
  "COLLÈGE SANTA ALICIA PRESTIGE": "Zone B",
  "COLLÈGE ROYAL": "Zone B",
  "COLLÈGE ZUDOM": "Zone B",
  "COLLÈGE NAZARETH NKOZOA": "Zone B",
  "COLLÈGE LES MASTERS": "Zone B",
  "COLLÈGE CHANCELIER": "Zone B",
  "LYCÉE DE NKOL-ETON": "Zone C",
  "LYCÉE DE LA CITÉ VERTE": "Zone C",
  "LYCÉE DE TSINGA": "Zone C",
  "LYCÉE D'ELIG-ESSONO": "Zone C",
  "LYCÉE TECHNIQUE DE CHARLES ATANGANA": "Zone C",
  "COLLÈGE LA RETRAITE": "Zone C",
  "COLLÈGE ADVENTISTE DE YAOUNDÉ": "Zone C",
  "LYCÉE TECHNIQUE DE MADAGASCAR": "Zone C",
  "LYCÉE TECHNIQUE DE NLONGKAK": "Zone C",
  "INSTITUT BLAINA": "Zone C",
  "INSTITUT BILINGUE LE MICHELAN": "Zone C",
  "COLLÈGE SACRÉ-CŒUR DE MOKOLO": "Zone C",
  "COLLÈGE ROSA PARKS": "Zone C",
  "COMPLEXE SCOLAIRE LA GAIETÉ": "Zone C",
  "COLLÈGE SAINTE-FAMILLE": "Zone C",
  "INSTITUT BILINGUE MATAMFEN": "Zone C",
  "COLLÈGE BILINGUE CHARLES ET THÉRÈSE MBAKOP": "Zone C",
  "CENTRE ÉDUCATIF DE BASTOS": "Zone C",
  "COLLÈGE L'UNITÉ": "Zone C",
  "COMPLEXE SCOLAIRE L'ESPÉRANCE": "Zone C"
};

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['Date', 'Nom', 'Prenom', 'Sexe', 'Telephone', 'Etablissement', 'Zone', 'Serie', 'Pole']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
  }
  return sh;
}

// Reçoit une inscription depuis le formulaire élève
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const payload = JSON.parse(e.postData.contents || '{}');
    const nom = String(payload.nom || '').trim();
    const prenom = String(payload.prenom || '').trim();
    const sexe = String(payload.sexe || '').trim();
    const tel = String(payload.tel || '').trim();
    const etab = String(payload.etablissement || '').trim();
    const serie = String(payload.serie || '').trim();
    const pole = String(payload.pole || '').trim();

    if (!nom || !prenom || !sexe || !tel || !etab || !serie || !pole) {
      return jsonOut({ ok: false, error: 'Champs obligatoires manquants.' });
    }

    // Attribution automatique et sécurisée de la Zone côté serveur
    const zone = SCHOOL_ZONES[etab] || 'Non assignée';
    const now = Utilities.formatDate(new Date(), 'Africa/Douala', 'yyyy-MM-dd HH:mm:ss');

    const sh = getOrCreateSheet();
    sh.appendRow([now, nom, prenom, sexe, "'" + tel, etab, zone, serie, pole]);

    return jsonOut({ ok: true, date: now });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

// Permet à l'espace Admin de charger les inscriptions en temps réel
function doGet(e) {
  try {
    const key = (e && e.parameter && e.parameter.key) ? String(e.parameter.key) : '';
    if (key !== ADMIN_PASSWORD) {
      return jsonOut({ ok: false, error: 'Mot de passe admin invalide.' });
    }
    const sh = getOrCreateSheet();
    const values = sh.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonOut({ ok: true, records: [] });
    }
    const records = values.slice(1).map((r, idx) => ({
      id: 'gs_' + (idx + 2),
      date: String(r[0] || ''),
      nom: String(r[1] || ''),
      prenom: String(r[2] || ''),
      sexe: String(r[3] || ''),
      tel: String(r[4] || '').replace(/^'/, ''),
      schoolName: String(r[5] || ''),
      zone: String(r[6] || 'Non assignée'),
      serie: String(r[7] || ''),
      pole: String(r[8] || '')
    }));
    return jsonOut({ ok: true, records: records.reverse() });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
