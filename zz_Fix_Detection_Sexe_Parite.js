/**
 * ==================================================================
 *    FICHIER  : Fix_Detection_Sexe_Parite.gs
 *    VERSION  : 1.0
 *    OBJET    : Corriger la détection de la colonne SEXE
 * ==================================================================
 */

'use strict';

/**
 * Fonction de diagnostic pour vérifier les colonnes SEXE
 */
function diagnosticColonneSexe() {
  Logger.log("=== DIAGNOSTIC COLONNE SEXE ===");
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = getConfig();
  const testSuffix = config?.TEST_SUFFIX || "TEST";
  
  // Parcourir tous les onglets TEST
  const sheets = ss.getSheets().filter(s => s.getName().endsWith(testSuffix));
  
  sheets.forEach(sheet => {
    Logger.log(`\n--- Analyse de ${sheet.getName()} ---`);
    
    // Lire les en-têtes
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    Logger.log(`En-têtes: ${headers.join(' | ')}`);
    
    // Chercher la colonne SEXE ou ses variantes
    const sexeVariants = ['SEXE', 'Sexe', 'SEX', 'GENRE', 'Genre', 'H/F', 'G/F', 'M/F', 'F/M', 'F/G'];
    let sexeCol = -1;
    
    headers.forEach((header, idx) => {
      const h = String(header).trim();
      if (sexeVariants.some(v => h.toUpperCase().includes(v.toUpperCase()))) {
        sexeCol = idx + 1;
        Logger.log(`Colonne SEXE trouvée: position ${sexeCol} (${header})`);
      }
    });
    
    if (sexeCol > 0) {
      // Lire quelques valeurs
      const lastRow = sheet.getLastRow();
      const sampleSize = Math.min(10, lastRow - 1);
      if (sampleSize > 0) {
        const values = sheet.getRange(2, sexeCol, sampleSize, 1).getValues().flat();
        Logger.log(`Échantillon valeurs: ${values.join(', ')}`);
        
        // Compter les F et M
        const f = values.filter(v => String(v).trim().toUpperCase() === 'F').length;
        const m = values.filter(v => ['M', 'G', 'H'].includes(String(v).trim().toUpperCase())).length;
        Logger.log(`Dans l'échantillon: ${f} F, ${m} M/G/H`);
      }
    } else {
      Logger.log("⚠️ AUCUNE colonne SEXE détectée !");
    }
  });
  
  Logger.log("\n=== FIN DIAGNOSTIC ===");
}

/**
 * Injection forcée du champ SEXE dans le contexte de données
 */
function injecterSexeForcee(dataContext) {
  Logger.log("\n=== INJECTION FORCÉE DU SEXE ===");
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const SEXE_VARIANTS = ['SEXE', 'Sexe', 'SEX', 'GENRE', 'Genre', 'H/F', 'G/F', 'M/F', 'F/M', 'F/G'];
  let totalInjected = 0;
  let totalEleves = 0;

  Object.keys(dataContext.classesState).forEach(classeName => {
    Logger.log(`\nTraitement de ${classeName}...`);
    
    const sheet = ss.getSheetByName(classeName);
    if (!sheet) {
      Logger.log(`⚠️ Feuille ${classeName} non trouvée`);
      return;
    }

    // Lire toutes les données
    const allData = sheet.getDataRange().getValues();
    if (allData.length < 2) return;

    const headers = allData[0];
    
    // Chercher colonne SEXE
    let sexeIdx = -1;
    headers.forEach((h, idx) => {
      if (sexeIdx === -1 && h) {
        const headerStr = String(h).trim();
        if (SEXE_VARIANTS.some(v => headerStr.toUpperCase().includes(v.toUpperCase()))) {
          sexeIdx = idx;
          Logger.log(`Colonne SEXE trouvée: position ${idx + 1} (${h})`);
        }
      }
    });
    
    // Chercher colonne ID_ELEVE
    const idIdx = headers.findIndex(h => 
      h && String(h).trim().toUpperCase().includes('ID_ELEVE')
    );
    
    if (sexeIdx === -1) {
      Logger.log(`❌ Pas de colonne SEXE dans ${classeName}`);
      return;
    }
    
    if (idIdx === -1) {
      Logger.log(`❌ Pas de colonne ID_ELEVE dans ${classeName}`);
      return;
    }

    // Parcourir les élèves et injecter le sexe
    const students = dataContext.classesState[classeName];
    Logger.log(`${students.length} élèves à traiter`);

    for (let r = 1; r < allData.length; r++) {
      const row = allData[r];
      const id = row[idIdx];
      if (!id) continue;
      
      const sexeRaw = row[sexeIdx];
      const sexe = normaliserSexe(sexeRaw);
      
      // Trouver l'élève correspondant
      const student = students.find(e => e.ID_ELEVE === id);
      if (student) {
        totalEleves++;
        if (!student.SEXE || student.SEXE === '') {
          student.SEXE = sexe;
          if (sexe === 'F' || sexe === 'M') {
            totalInjected++;
            Logger.log(`✓ ${student.NOM || id}: SEXE = ${sexe}`);
          } else {
            Logger.log(`⚠️ ${student.NOM || id}: Sexe non reconnu: "${sexeRaw}"`);
          }
        }
      }
    }
    
    // Compter après injection
    const nbF = students.filter(e => e.SEXE === 'F').length;
    const nbM = students.filter(e => e.SEXE === 'M').length;
    const nbAutre = students.length - nbF - nbM;
    Logger.log(`Résultat ${classeName}: ${nbF}F, ${nbM}M, ${nbAutre} non définis`);
  });

  Logger.log(`\n=== BILAN INJECTION ===`);
  Logger.log(`Total élèves: ${totalEleves}`);
  Logger.log(`Sexe injecté: ${totalInjected}`);
  
  return totalInjected;
}

/**
 * Normaliser les valeurs de sexe
 */
function normaliserSexe(raw) {
  if (!raw) return '';
  
  const val = String(raw).trim().toUpperCase();
  
  // Féminin
  if (val === 'F' || val === 'FILLE' || val === 'FEMME' || val === 'FEM') {
    return 'F';
  }
  
  // Masculin
  if (val === 'M' || val === 'H' || val === 'G' || 
      val === 'GARCON' || val === 'GARÇON' || 
      val === 'HOMME' || val === 'MASC' || val === 'MASCULIN') {
    return 'M';
  }
  
  // Cas spéciaux
  if (val === '1') return 'M'; // Parfois 1=M, 2=F
  if (val === '2') return 'F';
  
  // Si ça commence par F ou M
  if (val.charAt(0) === 'F') return 'F';
  if (val.charAt(0) === 'M' || val.charAt(0) === 'G' || val.charAt(0) === 'H') return 'M';
  
  return '';
}

/**
 * Version corrigée de la fonction d'optimisation parité agressive
 */
function lancerOptimisationPariteAgressive_Corrigee() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    Logger.log("\n=== LANCEMENT PARITÉ AGRESSIVE AVEC CORRECTION SEXE ===");
    
    // 1. D'abord faire le diagnostic
    diagnosticColonneSexe();
    
    // 2. Préparer les données
    const config = getConfig();
    config.V2_POIDS_EQUILIBRE = {
      COM: 0.05,
      TRA: 0.05,
      PART: 0.05,
      PARITE: 0.85
    };
    
    const dataContext = V2_Ameliore_PreparerDonnees(config);
    
    // 3. Forcer l'injection du sexe
    const nbInjected = injecterSexeForcee(dataContext);
    Logger.log(`\n✅ ${nbInjected} valeurs SEXE injectées`);
    
    // 4. Vérifier l'état après injection
    Logger.log("\n=== VÉRIFICATION APRÈS INJECTION ===");
    Object.keys(dataContext.classesState).forEach(classe => {
      const eleves = dataContext.classesState[classe];
      const nbF = eleves.filter(e => e.SEXE === 'F').length;
      const nbM = eleves.filter(e => e.SEXE === 'M').length;
      Logger.log(`${classe}: ${nbF}F, ${nbM}M sur ${eleves.length} élèves`);
    });
    
    // 5. Maintenant lancer l'optimisation parité
    if (nbInjected > 0) {
      Logger.log("\n=== LANCEMENT OPTIMISATION PARITÉ ===");
      
      // Utiliser la version agressive existante
      const resultat = V2_Ameliore_OptimisationEngine_PariteAgressive();
      
      if (resultat.success) {
        ui.alert('Succès', 
          `Optimisation parité terminée !\n\n` +
          `${nbInjected} valeurs SEXE corrigées\n` +
          `Opérations effectuées: ${resultat.nbSwapsAppliques || 0}`,
          ui.ButtonSet.OK
        );
      }
      
      return resultat;
      
    } else {
      ui.alert('Problème détecté',
        'Aucune valeur SEXE n\'a pu être injectée.\n\n' +
        'Vérifiez que :\n' +
        '1. Une colonne SEXE existe dans chaque onglet\n' +
        '2. Les valeurs sont F, M, G ou H\n' +
        '3. Consultez les logs pour plus de détails',
        ui.ButtonSet.OK
      );
      
      return { success: false, error: "Pas de données SEXE" };
    }
    
  } catch (e) {
    Logger.log(`ERREUR: ${e.message}\n${e.stack}`);
    ui.alert('Erreur', e.message, ui.ButtonSet.OK);
    return { success: false, error: e.message };
  }
}

/**
 * Test complet
 */
function testCorrectionSexeParite() {
  Logger.log("=== TEST CORRECTION SEXE + PARITÉ ===");
  
  // 1. Diagnostic seul
  diagnosticColonneSexe();
  
  // 2. Test avec correction
  const resultat = lancerOptimisationPariteAgressive_Corrigee();
  
  if (resultat.success) {
    Logger.log("✅ Test réussi !");
  } else {
    Logger.log("❌ Test échoué: " + resultat.error);
  }
}