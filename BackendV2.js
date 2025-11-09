// ==================================================================
// ElevesBackendV2.gs — Backend avec validation basée sur _STRUCTURE
// Version autonome qui lit les règles et gère les swaps
// ==================================================================

/**************************** CONFIGURATION LOCALE *********************************/
const ELEVES_MODULE_CONFIG = {
  TEST_SUFFIX: 'TEST',
  SNAPSHOT_SUFFIX: 'INT',
  STRUCTURE_SHEET: '_STRUCTURE'
};

/**************************** ALIAS DES COLONNES *********************************/
const ELEVES_ALIAS = {
  id      : ['ID_ELEVE','ID','UID','IDENTIFIANT','NUM ELÈVE'],
  nom     : ['NOM'],
  prenom  : ['PRENOM','PRÉNOM'],
  sexe    : ['SEXE','S'],
  lv2     : ['LV2','LANGUE2','L2'],
  opt     : ['OPT','OPTION'],
  disso   : ['DISSO','DISSOCIÉ','DISSOCIE'],
  asso    : ['ASSO','ASSOCIÉ','ASSOCIE'],
  com     : ['COM'],
  tra     : ['TRA'],
  part    : ['PART'],
  abs     : ['ABS'],
  source  : ['SOURCE','ORIGINE','CLASSE_ORIGINE'],
  dispo   : ['DISPO','PAI','PPRE','PAP','GEVASCO'],
  mobilite: ['MOBILITE','MOB']
};

/**************************** FONCTIONS UTILITAIRES *********************************/
const _eleves_s   = v => String(v || '').trim();
const _eleves_up  = v => _eleves_s(v).toUpperCase();
const _eleves_num = v => {
  const n = Number(v);
  return Number.isFinite(n) ? n : 0;
};

function _eleves_idx(head, aliases){
  for(let i=0;i<head.length;i++)
    if(aliases.some(a=>head[i].includes(a))) return i;
  return -1;
}

function _eleves_sanitizeForSerialization(obj) {
  return JSON.parse(JSON.stringify(obj));
}

/************************ getElevesData *********************************/
/**
 * Fonction principale pour récupérer les données des élèves
 * Renvoie [{classe:"5°1",eleves:[{id,nom,…},…]}, …]
 */
function getElevesData(){
  try {
    const testSuf = _eleves_up(ELEVES_MODULE_CONFIG.TEST_SUFFIX);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const result = [];

    ss.getSheets().forEach(sh => {
      const name = sh.getName();
      if(!_eleves_up(name).endsWith(testSuf)) return;

      const data = sh.getDataRange().getValues();
      if(data.length < 2) return;

      const head = data[0].map(c => _eleves_up(c));
      const col = {};
      Object.keys(ELEVES_ALIAS).forEach(k => col[k] = _eleves_idx(head, ELEVES_ALIAS[k].map(_eleves_up)));
      if(col.id === -1) return;

      const classe = _eleves_s(name.replace(new RegExp(testSuf + '$', 'i'), ''));
      const eleves = [];

      for(let r = 1; r < data.length; r++){
        const row = data[r];
        const idRaw = row[col.id];
        if(idRaw === undefined || idRaw === "" || idRaw === null) continue;

        // --- construction de l'élève ---
const eleve = {
  id      : _eleves_s(idRaw),
  nom     : col.nom  !== -1 ? _eleves_s(row[col.nom])  : '',
  prenom  : col.prenom !== -1 ? _eleves_s(row[col.prenom]) : '',
  sexe    : col.sexe !== -1 ? _eleves_up(row[col.sexe]) : '',
  lv2     : col.lv2  !== -1 ? _eleves_up(row[col.lv2])  : '',
  /* ⬇️  ON NE TOUCHE PLUS À L'OPTION — jamais vidée */
  opt     : col.opt  !== -1 ? _eleves_up(row[col.opt])  : '',
  /* le reste inchangé */
  disso   : col.disso !== -1 ? _eleves_up(row[col.disso]) : '',
  asso    : col.asso  !== -1 ? _eleves_up(row[col.asso])  : '',
  scores  : {
    C : col.com  !== -1 ? _eleves_num(row[col.com])  : 0,
    T : col.tra  !== -1 ? _eleves_num(row[col.tra])  : 0,
    P : col.part !== -1 ? _eleves_num(row[col.part]) : 0,
    A : col.abs  !== -1 ? _eleves_num(row[col.abs])  : 0
  },
  source   : col.source   !== -1 ? _eleves_s(row[col.source])   : '',
  dispo    : col.dispo    !== -1 ? _eleves_up(row[col.dispo])   : '',
  mobilite : col.mobilite !== -1 ? (_eleves_up(row[col.mobilite]) || 'LIBRE') : 'LIBRE'
};

        eleves.push(eleve);
      }

      if(eleves.length > 0) {
        result.push({
          classe: classe,
          eleves: eleves
        });
      }
    });

    return _eleves_sanitizeForSerialization(result);
    
  } catch (e) {
    console.error('Erreur dans getElevesData:', e);
    return [];
  }
}

/******************** getStructureRules (DEST-ONLY) ********************/
/**
 * Ne lit QUE la colonne « CLASSE_DEST ».
 * – Col. B  = CLASSE_DEST     (obligatoire)
 * – Col. C  = EFFECTIF        (facultative, défaut 28)
 * – Col. D  = OPTIONS         (facultative : "ITA=12, ESP=0")
 *
 * ➜ Renvoie un objet n'incluant **aucune** classe origine :
 * {
 *   "5°1": { capacity: 28, quotas:{ LLCA:8 } },
 *   "5°3": { capacity: 28, quotas:{ ITA:12 } },
 *   …
 * }
 */
function getStructureRules() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(ELEVES_MODULE_CONFIG.STRUCTURE_SHEET);
    if (!sh) {
      console.log('❌ Onglet _STRUCTURE absent'); 
      return {};
    }

    const raw = sh.getDataRange().getValues();
    if (raw.length < 2) return {};

    /* ---------- repérage des colonnes ---------- */
    const head = raw[0].map(h => String(h).toUpperCase().trim());
    const colDest    = head.findIndex(h => h.includes('DEST'));
    const colEff     = head.findIndex(h => h.includes('EFFECTIF'));
    const colOptions = head.findIndex(h => h.includes('OPTION'));

    if (colDest === -1) {
      console.log('❌ Pas de colonne CLASSE_DEST');
      return {};
    }

    /* ---------- constitution de l'objet rules ---------- */
    const rules = {};

    for (let r = 1; r < raw.length; r++) {
      const dest = ('' + raw[r][colDest]).trim();
      if (!dest) continue;                       // ligne vide ou commentée

      /* ---- capacité ---- */
      let capacity = 28;
      if (colEff !== -1 && raw[r][colEff] !== '' && raw[r][colEff] != null) {
        capacity = parseInt(raw[r][colEff], 10) || 28;
      }

      /* ---- quotas ---- */
      const quotas = {};
      if (colOptions !== -1 && raw[r][colOptions] !== '' && raw[r][colOptions] != null) {
        ('' + raw[r][colOptions])
          .replace(/^'/, '')      // retire éventuelle apostrophe force-texte
          .split(',')
          .map(s => s.trim())
          .filter(Boolean)
          .forEach(pair => {
            const [opt, val = '0'] = pair.split('=').map(x => x.trim().toUpperCase());
            if (opt) quotas[opt] = parseInt(val, 10) || 0;   // 0 = interdit
          });
      }

      rules[dest] = { capacity, quotas };
    }

    console.log('✅ rules (DEST-only) :', JSON.stringify(rules, null, 2));
    return _eleves_sanitizeForSerialization(rules);   // garde l'API existante

  } catch (err) {
    console.error('💥 Erreur getStructureRules :', err);
    return {};
  }
}

/******************** updateStructureRules ***********************/
/**
 * Met à jour les règles dans l'onglet _STRUCTURE
 * @param {Object} newRules - Objet avec les nouvelles règles
 * Format: {
 *   "4°1": { capacity: 28, quotas: { ESP: 12, ITA: 8, LATIN: 6 } },
 *   ...
 * }
 */
function updateStructureRules(newRules) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(ELEVES_MODULE_CONFIG.STRUCTURE_SHEET);
    
    if (!sh) {
      // Créer l'onglet s'il n'existe pas
      sh = ss.insertSheet(ELEVES_MODULE_CONFIG.STRUCTURE_SHEET);
      
      // Ajouter les en-têtes
      sh.getRange(1, 1, 1, 4).setValues([["", "CLASSE_DEST", "EFFECTIF", "OPTIONS"]]);
      sh.getRange(1, 1, 1, 4)
        .setBackground('#5b21b6')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    }
    
    const data = sh.getDataRange().getValues();
    const header = data[0].map(h => _eleves_up(h));
    
    // Identifier les colonnes
    let colClasse = -1;
    let colEffectif = -1;
    let colOptions = -1;
    
    for (let i = 0; i < header.length; i++) {
      if (header[i].includes('CLASSE') && header[i].includes('DEST')) colClasse = i;
      if (header[i].includes('EFFECTIF')) colEffectif = i;
      if (header[i].includes('OPTIONS')) colOptions = i;
    }
    
    if (colClasse === -1 || colEffectif === -1 || colOptions === -1) {
      return {success: false, error: "Colonnes requises non trouvées dans _STRUCTURE"};
    }
    
    // Mettre à jour les données existantes
    const classMap = {};
    for (let i = 1; i < data.length; i++) {
      const classe = _eleves_s(data[i][colClasse]);
      if (classe) classMap[classe] = i;
    }
    
    // Appliquer les nouvelles règles
    Object.keys(newRules).forEach(classe => {
      const rule = newRules[classe];
      const quotasStr = Object.entries(rule.quotas || {})
        .map(([k, v]) => `${k}=${v}`)
        .join(', ');
      
      if (classMap[classe]) {
        // Mettre à jour la ligne existante
        const row = classMap[classe];
        sh.getRange(row + 1, colEffectif + 1).setValue(rule.capacity);
        sh.getRange(row + 1, colOptions + 1).setValue(quotasStr);
      } else {
        // Ajouter une nouvelle ligne
        const newRow = sh.getLastRow() + 1;
        sh.getRange(newRow, colClasse + 1).setValue(classe);
        sh.getRange(newRow, colEffectif + 1).setValue(rule.capacity);
        sh.getRange(newRow, colOptions + 1).setValue(quotasStr);
      }
    });
    
    // Log de l'opération
    try {
      const timestamp = new Date();
      const user = Session.getActiveUser().getEmail();
      console.log(`Règles _STRUCTURE mises à jour par ${user} à ${timestamp}`);
    } catch (e) {
      // Ignorer si pas d'accès à Session
    }
    
    return {success: true, message: "Règles mises à jour avec succès"};
    
  } catch (e) {
    console.error('Erreur dans updateStructureRules:', e);
    return {success: false, error: e.toString()};
  }
}

/******************** getAvailableClasses ***********************/
/**
 * Retourne la liste des classes détectées automatiquement
 * Utile pour l'interface pour savoir quelles classes existent
 */
function getAvailableClasses() {
  try {
    const testSuf = _eleves_up(ELEVES_MODULE_CONFIG.TEST_SUFFIX);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const classes = [];
    
    ss.getSheets().forEach(sh => {
      const name = sh.getName();
      if(_eleves_up(name).endsWith(testSuf)) {
        const classe = _eleves_s(name.replace(new RegExp(testSuf + '$', 'i'), ''));
        if(classe) classes.push(classe);
      }
    });
    
    return _eleves_sanitizeForSerialization(classes.sort());
  } catch (e) {
    console.error('Erreur dans getAvailableClasses:', e);
    return [];
  }
}
/**********************************************************
 *  BLOC 1 – INDEX GÉNÉRAL des élèves (toutes feuilles)
 *  – accepte TOUTES les variantes d’en-tête : ID_ELEVE, UID…
 **********************************************************/
function buildStudentIndex_() {

  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const sheets  = ss.getSheets();

  // mêmes alias que dans ELEVES_ALIAS
  const ID_ALIASES = ['ID_ELEVE','ID','UID','IDENTIFIANT','NUM ELÈVE']
                     .map(s => s.toUpperCase());

  const index  = {};       //  rows[id] = [ …ligne complète… ]
  let   header = null;     //  1er header rencontré (réutilisé pour les snapshots)

  sheets.forEach(sh => {

    if (/INT$/i.test(sh.getName())) return;        // on ignore les *INT
    const data = sh.getDataRange().getValues();
    if (data.length < 2)       return;             // feuille vide

    const head = data[0].map(h => String(h).trim());
    // position de la colonne ID / ID_ELEVE / UID…
    const colId = head.findIndex(h =>
                    ID_ALIASES.includes(h.toUpperCase()));
    if (colId === -1)          return;             // pas de colonne ID, on passe

    if (!header) header = head;                    // on retient le 1er header

    // on indexe toutes les lignes
    for (let r = 1; r < data.length; r++) {
      const id = String(data[r][colId]).trim();
      if (id) index[id] = data[r];
    }
  });

  return { header, rows:index };
}


/**************************************************************************
 *  writeSnapshotSheet_ – version « mise en page 2 »
 *  – ré-affiche d’abord tout (colonnes & lignes) afin de repartir d’un état neutre
 *  – écrit l’en-tête + les données (largeur max recalculée)
 *  – masque les colonnes A-C, puis P → fin
 *  – élargit D (nom & prénom)
 *  – centre F G H I J K M N
 *  – masque toutes les lignes vides sous la dernière donnée
 **************************************************************************/
function writeSnapshotSheet_(sheetName, header, rowData) {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh   = ss.getSheetByName(sheetName);

  if (sh) {
    sh.activate();               // on se place dessus → rafraîchit l’UI
    sh.showSheet();              // au cas où elle était masquée
    sh.showColumns(1, sh.getMaxColumns());
    sh.showRows(1, sh.getMaxRows());
    sh.clear();                  // efface contenu + formats
  } else {
    sh = ss.insertSheet(sheetName);
  }

  /* ---------- 1. normaliser largeur des lignes ---------- */
  const maxCols = Math.max(header.length,
                           ...rowData.map(r => r.length));

  const hdr = header.concat(Array(maxCols - header.length).fill(''))
                    .slice(0, maxCols);

  rowData = rowData.map(r =>
            r.concat(Array(maxCols - r.length).fill(''))
             .slice(0, maxCols));

  /* ---------- 2. écriture des données ---------- */
  sh.getRange(1, 1, 1, maxCols).setValues([hdr]);
  if (rowData.length) {
    sh.getRange(2, 1, rowData.length, maxCols).setValues(rowData);
  }

  /* ---------- 3. mise en forme ---------- */

  // 3-a. cacher colonnes A-C
  sh.hideColumns(1, 3);

  // 3-b. cacher colonnes P (16) → fin
  const totCols = sh.getMaxColumns();
  if (totCols > 15) sh.hideColumns(16, totCols - 15);

  // 3-c. élargir la colonne D (≈ 220 px)
  sh.setColumnWidth(4, 220);

  // 3-d. centrer F G H I J K M N
  const centerCols = [6, 7, 8, 9, 10, 11, 13, 14];
  centerCols.forEach(col =>
    sh.getRange(1, col, rowData.length + 1, 1)
      .setHorizontalAlignment('center')
  );

  // 3-e. masquer les lignes vides après la dernière donnée
  const lastDataRow = rowData.length + 1;               // +1 pour l’en-tête
  const totRows     = sh.getMaxRows();
  if (totRows > lastDataRow) {
    sh.hideRows(lastDataRow + 1, totRows - lastDataRow);
  }

  sh.hideSheet();                                       // comme avant
  SpreadsheetApp.flush();                               // force l’UI
}


/**********************************************************
 *  SAUVEGARDE des classes en onglets <classe>INT
 *  – aligne toujours le nb de colonnes    (pad / tronque)
 **********************************************************/
function saveElevesSnapshot(classMap) {

  const SNAP_SUFFIX = 'INT';
  const { header, rows } = buildStudentIndex_();

  if (!header)
    return { success:false,
             message:'Aucune feuille avec une colonne ID / ID_ELEVE trouvée.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(classMap).forEach(classe => {

    /* ------------------- préparation des lignes ------------------- */
    const ids = classMap[classe] || [];
    let   rowData = ids.map(id => rows[id] || [id]);      // fallback = id seul

    // largeur cible = plus grand entre header et données
    const maxCols = Math.max(header.length,
                             ...rowData.map(r => r.length));

    // on complète / tronque TOUTES les lignes
    rowData = rowData.map(r =>
      (r.length < maxCols) ? r.concat(Array(maxCols - r.length).fill(''))
                           : r.slice(0, maxCols) );

    // header élargi si besoin
    const hdr = (header.length < maxCols)
                ? header.concat(Array(maxCols - header.length).fill(''))
                : header.slice(0, maxCols);

    /* ------------------- écriture de la feuille ------------------- */
    const sheetName = classe + SNAP_SUFFIX;
    let sh = ss.getSheetByName(sheetName);
    sh ? sh.clear() : sh = ss.insertSheet(sheetName);
    sh.hideSheet();

    sh.getRange(1, 1, 1, maxCols).setValues([hdr]);
    if (rowData.length)
      sh.getRange(2, 1, rowData.length, maxCols).setValues(rowData);
  });

  console.log(`✅ Snapshots OK – ${Object.keys(classMap).length} onglets mis à jour`);
  // NOUVEAU RETOUR DÉTAILLÉ
const classesCreees = Object.keys(classMap).map(classe => classe + SNAP_SUFFIX);
const totalEleves = Object.values(classMap).reduce((sum, ids) => sum + ids.length, 0);

console.log(`✅ Snapshots OK – ${classesCreees.length} onglets mis à jour`);

return { 
  success: true, 
  totalEleves: totalEleves,
  nombreClasses: classesCreees.length,
  nomsOnglets: classesCreees,
  message: `${totalEleves} élèves répartis en ${classesCreees.length} classes. Onglets créés : ${classesCreees.join(', ')}`
};
}

/**
 * Retourne l’objet élève complet (ligne + mapping) à partir de son ID,
 * en scannant toutes les feuilles SAUF celles qui se terminent par INT.
 */
function getEleveById_(id) {

  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const idStr  = String(id).trim();

  // Parcourt chaque feuille (sauf les snapshot INT)
  for (const sh of ss.getSheets()) {
    const name = sh.getName();
    if (/INT$/.test(name)) continue;      // on saute les snapshots

    const data = sh.getDataRange().getValues();
    if (data.length === 0) continue;

    const header = data[0].map(h => String(h).trim().toUpperCase());
    const colId  = header.indexOf('ID');              // nom exact de la colonne ID
    if (colId === -1) continue;                       // pas de colonne ID → on passe

    // Recherche de l'ID dans cette feuille
    for (let r = 1; r < data.length; r++) {
      if (String(data[r][colId]).trim() === idStr) {

        // helper pour retrouver l’indice d’un champ
        const col = (field) => header.indexOf(field);

        return {
          id       : idStr,
          nom      : data[r][col('NOM')],
          prenom   : data[r][col('PRENOM')],
          sexe     : data[r][col('SEXE')],
          lv2      : data[r][col('LV2')],
          opt      : data[r][col('OPT')],
          scores   : {
            C : data[r][col('COM')],
            T : data[r][col('TRA')],
            P : data[r][col('PART')],
            A : data[r][col('ABS')]
          },
          mobilite : data[r][col('DISPO')],
          asso     : data[r][col('ASSO')],
          disso    : data[r][col('DISSO')],
          source   : data[r][col('SOURCE')]
        };
      }
    }
  }
  // ID introuvable
  return null;
}

/************************ getElevesStats ****************************/
/**
 * Calcule les statistiques des élèves
 */
function getElevesStats(){
  try {
    const groups = getElevesData();
    if(!groups || groups.length === 0) {
      return {
        global: {COM: 0, TRA: 0, PART: 0},
        parClasse: []
      };
    }
    
    const g = {COM: 0, TRA: 0, PART: 0, count: 0};
    const list = [];
    
    groups.forEach(grp => {
      if (!grp.eleves || grp.eleves.length === 0) return;
      
      const s = {COM: 0, TRA: 0, PART: 0};
      grp.eleves.forEach(e => {
        if (e.scores) {
          s.COM += e.scores.C || 0;
          s.TRA += e.scores.T || 0;
          s.PART += e.scores.P || 0;
        }
      });
      
      const n = grp.eleves.length;
      list.push({
        classe: grp.classe,
        COM: Math.round(s.COM / n * 100) / 100,
        TRA: Math.round(s.TRA / n * 100) / 100,
        PART: Math.round(s.PART / n * 100) / 100
      });
      
      g.COM += s.COM;
      g.TRA += s.TRA;
      g.PART += s.PART;
      g.count += n;
    });
    
    const globalStats = g.count > 0 ? {
      COM: Math.round(g.COM / g.count * 100) / 100,
      TRA: Math.round(g.TRA / g.count * 100) / 100,
      PART: Math.round(g.PART / g.count * 100) / 100
    } : {COM: 0, TRA: 0, PART: 0};
    
    return _eleves_sanitizeForSerialization({
      global: globalStats,
      parClasse: list
    });
  } catch (e) {
    console.error('Erreur dans getElevesStats:', e);
    return {global: {COM: 0, TRA: 0, PART: 0}, parClasse: []};
  }
}

/*************************** doGet *******************************/
/**
 * Point d'entrée pour l'application web
 */
function doGet(e) {
  // Si on demande spécifiquement l'interface V2
  if (e && e.parameter && e.parameter.page === 'interfaceV2') {
    return HtmlService.createHtmlOutputFromFile('InterfaceV2')
           .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
           .setTitle('Répartition Classes - Interface Compacte avec Swaps')
           .setSandboxMode(HtmlService.SandboxMode.IFRAME);
  }
  
  // Sinon, retourner l'interface par défaut
  return HtmlService.createHtmlOutputFromFile('InterfaceV2')
         .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
         .setTitle('Répartition Classes - Interface Compacte avec Swaps');
}

/************************* Fonctions de test **************************/
/**
 * Teste la lecture des règles depuis _STRUCTURE
 */
function testGetStructureRules() {
  const rules = getStructureRules();
  console.log('Règles depuis _STRUCTURE:', JSON.stringify(rules, null, 2));
  return rules;
}

/**
 * Teste la fonction getElevesData
 */
function testGetElevesDataV2() {
  const result = getElevesData();
  console.log('Résultat getElevesData:', JSON.stringify(result, null, 2));
  
  // Afficher un résumé
  if (result.length > 0) {
    console.log('\nRésumé:');
    result.forEach(group => {
      console.log(`- ${group.classe}: ${group.eleves.length} élèves`);
    });
  }
  
  return result;
}

/**
 * Crée un onglet _STRUCTURE de démonstration
 */
function createDemoStructure() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = "_STRUCTURE";
  
  // Vérifier si l'onglet existe déjà
  let sheet = ss.getSheetByName(sheetName);
  if (sheet) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      'Attention',
      `L'onglet ${sheetName} existe déjà. Voulez-vous le remplacer?`,
      ui.ButtonSet.YES_NO
    );
    
    if (response !== ui.Button.YES) {
      console.log('Création annulée');
      return;
    }
    
    ss.deleteSheet(sheet);
  }
  
  // Créer le nouvel onglet
  sheet = ss.insertSheet(sheetName);
  
  // En-têtes
  const headers = ["", "CLASSE_DEST", "EFFECTIF", "OPTIONS"];
  
  // Détecter automatiquement les classes existantes
  const classes = getAvailableClasses();
  
  // Données de démonstration basées sur les classes détectées
  const data = [headers];
  
  if (classes.length > 0) {
    classes.forEach(classe => {
      // Générer des quotas par défaut selon le niveau
      let options = "";
      if (classe.startsWith("5°")) {
        options = "ESP=12, ITA=8, CHAV=6, EURO=4";
      } else if (classe.startsWith("4°")) {
        options = "ESP=12, ITA=8, LATIN=6, GRECO=4";
      } else if (classe.startsWith("3°")) {
        options = "ESP=14, ITA=10, LATIN=4";
      } else {
        options = "ESP=12, ITA=8";
      }
      
      data.push(["", classe, 28, options]);
    });
  } else {
    // Si aucune classe détectée, exemple générique
    data.push(["", "4°1", 28, "ESP=12, ITA=8, LATIN=6, EURO=4"]);
    data.push(["", "4°2", 28, "ESP=12, ITA=8, LATIN=6"]);
  }
  
  // Écrire les données
  sheet.getRange(1, 1, data.length, headers.length).setValues(data);
  
  // Formater
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#5b21b6')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  
  sheet.autoResizeColumns(1, headers.length);
  sheet.setFrozenRows(1);
  
  // Ajouter une note explicative
  sheet.getRange(1, 4).setNote(
    "Format: OPTION=QUOTA\n" +
    "Exemple: ESP=12, ITA=8\n" +
    "Si une option n'est pas listée, elle n'est pas autorisée dans cette classe."
  );
  
  console.log(`Onglet ${sheetName} créé avec succès pour les classes: ${classes.join(', ')}`);
  
  // Retourner les règles créées
  return testGetStructureRules();
}