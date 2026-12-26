# Qualification Windows / Excel des correctifs de sécurité

Cette procédure complète les essais Linux. Elle n'a pas été exécutée sur Windows dans cette session. La syntaxe du générateur PowerShell a été vérifiée avec PowerShell 7.7.1 sous Linux ; cela ne prouve pas son fonctionnement COM.

## Environnement et limites

Utiliser un poste de test Windows x64 avec Excel de bureau installé, une copie de la branche `security/workbook-boundaries`, Node.js 22, Python 3.11 accessible par la commande `python`, et les dépendances du verrou npm. Ouvrir uniquement le dossier de test et des classeurs synthétiques. Fermer soi-même les classeurs et fenêtres Excel de travail avant les essais ; ne pas tuer des processus d'autres tâches. Les scripts utilisent leurs propres instances Excel, macros et événements désactivés, et ne doivent pas appeler de macro.

L'accès au projet VBA doit déjà être autorisé par la politique de ce poste de test pour qualifier la création de modules et UserForms. Les scripts ne modifient ni AccessVBOM, ni le registre, ni les politiques de macros/ActiveX. Un refus de politique est un résultat bloqué, pas une preuve que cette fonctionnalité fonctionne.

## Préparation et tests automatisés

Depuis PowerShell dans le checkout correspondant au correctif :

```powershell
$ErrorActionPreference = 'Stop'
node --version
python --version
if ($LASTEXITCODE -ne 0) { throw 'Python requis par les tests natifs synthétiques' }
npm.cmd ci
if ($LASTEXITCODE -ne 0) { throw 'Installation des dépendances échouée' }
$testRoot = Join-Path $env:TEMP ('excel-security-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testRoot | Out-Null
$env:EXCEL_VBA_SYNTHETIC_FIXTURE = Join-Path $testRoot 'SyntheticUserForm.xlsm'
$excelBefore = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
& powershell.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File .\test\create-security-synthetic-fixture.ps1 -OutputPath $env:EXCEL_VBA_SYNTHETIC_FIXTURE
if ($LASTEXITCODE -ne 0) { throw 'Génération synthétique bloquée ou échouée' }
Start-Sleep -Milliseconds 750
$excelUnexpected = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $excelBefore })
if ($excelUnexpected.Count) { throw 'Une instance Excel nouvelle reste présente après génération : vérifier avant de continuer, sans tuer les autres travaux' }
$fixtureHash = (Get-FileHash -LiteralPath $env:EXCEL_VBA_SYNTHETIC_FIXTURE -Algorithm SHA256).Hash
Start-Transcript -Path (Join-Path $testRoot 'qualification.log')
try {
    npm.cmd run validate
    if ($LASTEXITCODE -ne 0) { throw 'Validation générale échouée' }
    node .\test\run-security-windows-validation.mjs
    if ($LASTEXITCODE -ne 0) { throw 'Qualification native échouée ou incomplète' }
    npm.cmd run package -- --target win32-x64
    if ($LASTEXITCODE -ne 0) { throw 'Construction VSIX échouée' }
    $env:VSCODE_TEST_VERSION = '1.95.3'
    npm.cmd run test:extension-host
    if ($LASTEXITCODE -ne 0) { throw 'Test VS Code 1.95.3 échoué' }
    $env:VSCODE_TEST_VERSION = '1.143.1'
    npm.cmd run test:extension-host
    if ($LASTEXITCODE -ne 0) { throw 'Test VS Code 1.143.1 échoué' }
    if ((Get-FileHash -LiteralPath $env:EXCEL_VBA_SYNTHETIC_FIXTURE -Algorithm SHA256).Hash -ne $fixtureHash) {
        throw 'Le fixture source a été modifié'
    }
} finally {
    Stop-Transcript
}
```

Le générateur crée un classeur neuf avec une feuille `Data`, un module `mCode`, des modules inertes et un vrai UserForm `oUserForm` avec contrôles. Il refuse une destination existante et publie sa copie temporaire par déplacement sans remplacement. La variable `EXCEL_VBA_SYNTHETIC_FIXTURE` fait utiliser ce fichier aux tests writeback/designer/ADS/inventaire/préservation à la place du classeur historique `DemoExcelUserForm.xlsm`. Les tests de modification travaillent sur des copies temporaires. Le fixture `NativeEditingSynthetic.xlsm` déjà fourni sert aux opérations natives de grille ; le test bootstrap utilise le XLSX de régression généré du dépôt.

Le portail `run-security-windows-validation.mjs` échoue si un test est ignoré ou si la politique Office empêche l'insertion ActiveX. Il distingue ainsi qualification complète et simple refus sûr. Les tests existants vérifient modules/classes, création XLSM, source originale intacte, UserForms/contrôles, flux du designer, sauvegarde transactionnelle, refus des états périmés et absence de nouvelle instance Excel laissée ouverte. Le journal doit confirmer chaque scénario réellement exécuté. Ne pas interpréter un `skipped` de `npm run validate` comme une réussite native.

Le test VSIX utilise un profil VS Code et des classeurs synthétiques isolés. Il peut télécharger les versions VS Code indiquées si elles ne sont pas déjà en cache. Pour le test navigateur DOM supplémentaire, choisir l'exécutable `Code.exe` du cache de test et lancer :

```powershell
$env:EXCEL_VBA_SECURITY_BROWSER_EXECUTABLE = 'C:\chemin\vers\le-cache-de-test\Code.exe'
node .\test\ui-browser-security-regression.mjs
if ($LASTEXITCODE -ne 0) { throw 'Régression DOM échouée' }
```

## Vérifications manuelles de l'extension installée

Installer le VSIX Windows produit dans un profil VS Code de test. Copier deux fois le fixture synthétique sous `A.xlsm` et `B.xlsm`, puis utiliser uniquement ces copies.

1. Modifier un module dans A, demander la sauvegarde puis ouvrir B pendant la préparation. Le panneau ne doit jamais appliquer le texte de A à B. Un message périmé doit être rejeté. Pour une transaction native déjà lancée, attendre sa fin et vérifier le résultat sur A.
2. Depuis un autre éditeur actif, demander via l'outil IA une modification explicitement ciblée sur A. La confirmation doit citer A, le composant/opération et la destination. Refuser : les empreintes des classeurs doivent rester identiques. Accepter une modification inoffensive : seul A change, une sauvegarde est créée. Modifier A après préparation : l'autorisation doit être refusée et renouvelée.
3. Annuler pendant export/préparation ou attente de file : aucune écriture native ne doit commencer. Annuler après lancement natif : attendre la fin ; le résultat doit refléter l'enregistrement réel, sans annoncer une annulation fictive. Ces fenêtres temporelles sont couvertes de façon déterministe par les tests simulés ; noter celles effectivement observées dans Excel.
4. Modifier une cellule, sauvegarder puis utiliser Rétablir pendant la sérialisation. Une réponse ancienne ne doit pas réécrire le fichier après le rechargement. Essayer deux destinations Enregistrer sous : la seconde ne doit pas récupérer la promesse de la première.
5. Créer un XLSM à partir d'un XLSX synthétique, puis un module, une classe, un UserForm et ses contrôles. Sauvegarder, fermer et rouvrir dans Excel. Vérifier source/valeurs/formules/styles, noms et géométrie des contrôles. Ne pas exécuter les macros.
6. Utiliser une copie synthétique signée avec un certificat de test approuvé du poste. Relever son SHA-256 et la signature dans Excel, tenter les mutations concernées, puis relever à nouveau le hash. Une signature empêchant une réécriture doit provoquer un refus sans enlever ni invalider la signature. Tester distinctement une signature du paquet Office et une signature du projet VBA ; les blocs de signature synthétiques Linux ne prouvent pas leur validité native. Si aucun certificat de test n'est disponible, noter cette qualification comme non réalisée.

## Résultat à consigner

Conserver le commit testé, Windows/Excel/VS Code/Node exacts, hash du VSIX, journal, résultats des six contrôles, éventuels refus de politique et processus Excel avant/après. Une exécution partielle ne doit pas être renommée « validée ». Ne publier aucun paquet et ne fermer aucun constat Daybreak sur la seule base de cette procédure ou des tests Linux.
