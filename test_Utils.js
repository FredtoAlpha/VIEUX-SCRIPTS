/**
 * Tests unitaires pour les fonctions utilitaires de Utils.js
 * À exécuter manuellement dans Apps Script ou via un runner GAS compatible
 */
function test_idx() {
  const header = ['NOM', 'PRENOM', 'CLASSE'];
  if (Utils.idx(header, 'PRENOM') !== 1) throw new Error('idx PRENOM échoue');
  if (Utils.idx(header, 'INEXISTANT') !== -1) throw new Error('idx inexistant échoue');
}

function test_logAction() {
  try {
    Utils.logAction('Test logAction');
  } catch (e) {
    throw new Error('logAction doit fonctionner sans erreur');
  }
}

function runAllUtilsTests() {
  test_idx();
  test_logAction();
  Logger.log('Tous les tests unitaires Utils PASSÉS');
}
