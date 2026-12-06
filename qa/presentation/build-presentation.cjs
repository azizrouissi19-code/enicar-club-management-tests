// Présentation : Atelier test logiciel — plateforme de gestion des clubs de l'ENICarthage
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const React = require("react");
const { renderToStaticMarkup } = require("react-dom/server");
const fa = require("react-icons/fa");
const path = require("path");
const { applyTheme } = require("C:/Users/HP/.claude/skills/synced/052400f0-bcaf-487a-b0c9-3bed9d3bcb78_ef948bd0-7712-4ea1-ae5c-cc71ccc7368e/pptx/scripts/apply_theme.js");

const OUT = process.argv[2] || "presentation.pptx";
const IMG = (n) => path.join(__dirname, "img", n);

const THEME = {
  name: "ENICarthage Test",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "13233F", lt1: "FFFFFF", dk2: "0B1628", lt2: "EEF3F6",
    accent1: "0E7C86", accent2: "E39B2D", accent3: "2E9E5B", accent4: "C8443F", accent5: "5B6B85", accent6: "8FD3D9",
    hlink: "0E7C86", folHlink: "5B6B85",
  },
};
const HEX = THEME.colors;

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9"; // 10 x 5.625 in
  pres.title = "Atelier test logiciel — plateforme de gestion des clubs";
  pres.author = "Mohamed Aziz Rouissi, Mohamed Bouchahda, Mohamed Hosni Missaoui";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  // ---------- icônes ----------
  const cache = {};
  async function icon(name, hex = "FFFFFF") {
    const k = name + hex;
    if (!cache[k]) {
      const svg = renderToStaticMarkup(React.createElement(fa[name], { color: "#" + hex, size: 256 }));
      const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
      cache[k] = "image/png;base64," + buf.toString("base64");
    }
    return cache[k];
  }
  async function pastille(slide, x, y, d, name, fill = C.accent1, nom = "icone") {
    slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: nom + "-cercle" });
    const p = d * 0.25;
    slide.addImage({ data: await icon(name, "FFFFFF"), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, objectName: nom + "-icone", altText: name });
  }
  const T = (slide, text, opts) => slide.addText(text, { isTextBox: true, margin: 0, valign: "top", ...opts });

  // ---------- dispositions ----------
  pres.defineSlideMaster({
    title: "TITRE",
    background: { color: C.text1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.35, w: 8.8, h: 1.5, fontSize: 36, bold: true, color: C.background1, valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.0, w: 8.8, h: 0.9, fontSize: 16, color: C.accent6, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "CONTENU",
    background: { color: C.background1 },
    margin: [0.3, 0.5, 0.45, 0.5],
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9.0, h: 0.7, fontSize: 30, bold: true, color: C.text1, valign: "middle", margin: 0 }, text: "" } },
      { text: { text: "Plateforme de gestion des clubs · Atelier test logiciel · ENICarthage", options: { x: 0.5, y: 5.2, w: 7.5, h: 0.25, fontSize: 10, color: C.accent5, margin: 0 } } },
    ],
    slideNumber: { x: 9.0, y: 5.2, w: 0.5, h: 0.25, fontSize: 10, color: C.accent5, align: "right" },
  });
  pres.defineSlideMaster({
    title: "FIN",
    background: { color: C.text1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 8.8, h: 0.8, fontSize: 32, bold: true, color: C.background1, valign: "middle", margin: 0 }, text: "" } },
    ],
  });

  const contenu = (section, titre) => { const s = pres.addSlide({ masterName: "CONTENU", sectionTitle: section }); s.addText(titre, { placeholder: "title" }); return s; };

  // ============ 1. Titre ============
  pres.addSection({ title: "Introduction" });
  let s = pres.addSlide({ masterName: "TITRE", sectionTitle: "Introduction" });
  s.addText("Tester la plateforme de gestion des clubs de l'ENICarthage", { placeholder: "title" });
  s.addText("Atelier test logiciel · du besoin à l'exécution du plan de test", { placeholder: "body" });
  T(s, [
    { text: "Mohamed Aziz Rouissi (chef d'équipe) · Mohamed Bouchahda · Mohamed Hosni Missaoui", options: { breakLine: true } },
    { text: "Encadrant : M. Jaidi · Année universitaire 2026 – 2027" },
  ], { x: 0.6, y: 4.35, w: 8.8, h: 0.7, fontSize: 14, color: C.background1, objectName: "equipe" });
  await pastille(s, 0.6, 0.55, 0.6, "FaVial", C.accent1, "logo");
  s.addNotes("Aziz : présentation de l'équipe et du sujet. Nous avons testé une plateforme web de gestion des clubs de l'ENICarthage, du recueil des besoins jusqu'à l'exécution complète du plan de test.");

  // ============ 2. Objectifs ============
  s = contenu("Introduction", "Les 5 objectifs de l'atelier");
  const OBJ = [
    ["Choisir le projet", "Plateforme de gestion des clubs de l'ENICarthage"],
    ["Présenter les besoins", "20 exigences : 10 fonctionnelles, 10 non fonctionnelles"],
    ["Outil de gestion des tests", "GitHub : exigences, tests, anomalies et campagnes"],
    ["Élaborer le plan de test", "25 tests : 5 types × 5 tests, 3 niveaux, 2 équipes"],
    ["Exécuter le plan", "4 itérations, statique et dynamique, 3 anomalies corrigées"],
  ];
  for (let i = 0; i < OBJ.length; i++) {
    const y = 1.2 + i * 0.75;
    s.addShape(pres.shapes.OVAL, { x: 0.5, y, w: 0.55, h: 0.55, fill: { color: C.accent1 }, line: { type: "none" }, objectName: `obj${i + 1}-cercle` });
    T(s, String(i + 1), { x: 0.5, y, w: 0.55, h: 0.55, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", objectName: `obj${i + 1}-num` });
    T(s, OBJ[i][0], { x: 1.3, y, w: 3.0, h: 0.55, fontSize: 16, bold: true, color: C.text1, valign: "middle", objectName: `obj${i + 1}-titre` });
    T(s, OBJ[i][1], { x: 4.4, y, w: 5.1, h: 0.55, fontSize: 15, color: C.text1, valign: "middle", objectName: `obj${i + 1}-reponse` });
  }
  s.addNotes("Aziz : le prof nous a fixé 5 objectifs. Le rapport et cette présentation suivent cet ordre : projet, besoins, outil de gestion des tests, plan de test, puis exécution.");

  // ============ 3. Projet ============
  pres.addSection({ title: "Projet et besoins" });
  s = contenu("Projet et besoins", "Le projet testé : la plateforme des clubs");
  const PROFILS = [
    ["FaUserGraduate", "Membre", "Consulte clubs et événements, réserve une salle"],
    ["FaUserTie", "Président de club", "Crée les événements de son club"],
    ["FaUserShield", "Administration", "Gère clubs et salles, approuve les réservations"],
  ];
  for (let i = 0; i < 3; i++) {
    const y = 1.25 + i * 1.25;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y, w: 4.6, h: 1.05, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: "none" }, objectName: `profil${i}-carte` });
    await pastille(s, 0.7, y + 0.22, 0.6, PROFILS[i][0], C.accent1, `profil${i}`);
    T(s, PROFILS[i][1], { x: 1.5, y: y + 0.15, w: 3.45, h: 0.35, fontSize: 16, bold: true, color: C.text1, objectName: `profil${i}-nom` });
    T(s, PROFILS[i][2], { x: 1.5, y: y + 0.5, w: 3.45, h: 0.45, fontSize: 14, color: C.text1, objectName: `profil${i}-role` });
  }
  const COUCHES = [["FaReact", "Interface web", "React 19 · Vite"], ["FaServer", "API REST sécurisée", "Spring Boot 4 · Java 17 · jetons"], ["FaDatabase", "Base de données", "MySQL 8"]];
  for (let i = 0; i < 3; i++) {
    const y = 1.25 + i * 1.25;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.6, y, w: 3.9, h: 0.95, rectRadius: 0.08, fill: { color: C.text1 }, line: { type: "none" }, objectName: `couche${i}` });
    s.addImage({ data: await icon(COUCHES[i][0], HEX.accent6), x: 5.8, y: y + 0.22, w: 0.5, h: 0.5, objectName: `couche${i}-icone`, altText: COUCHES[i][1] });
    T(s, COUCHES[i][1], { x: 6.5, y: y + 0.12, w: 2.9, h: 0.35, fontSize: 15, bold: true, color: C.background1, objectName: `couche${i}-nom` });
    T(s, COUCHES[i][2], { x: 6.5, y: y + 0.48, w: 2.9, h: 0.35, fontSize: 14, color: C.accent6, objectName: `couche${i}-techno` });
    if (i < 2) s.addShape(pres.shapes.DOWN_ARROW, { x: 7.4, y: y + 0.97, w: 0.3, h: 0.26, fill: { color: C.accent1 }, line: { type: "none" }, objectName: `fleche${i}` });
  }
  s.addNotes("Missaoui : la plateforme sert aux étudiants, aux présidents de club et à l'administration. Architecture en trois couches : une interface React, une API REST Spring Boot protégée par jetons, et une base MySQL.");

  // ============ 4. Besoins ============
  s = contenu("Projet et besoins", "Les besoins : 20 exigences vérifiables");
  const STATS = [["10", "exigences fonctionnelles"], ["10", "exigences non fonctionnelles"], ["7", "exigences critiques"]];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.05;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.2, w: 2.85, h: 1.35, rectRadius: 0.08, fill: { color: i === 2 ? C.accent1 : C.background2 }, line: { type: "none" }, objectName: `stat${i}-carte` });
    T(s, STATS[i][0], { x: x + 0.25, y: 1.25, w: 2.4, h: 0.8, fontSize: 48, bold: true, color: i === 2 ? C.background1 : C.accent1, fontFace: THEME.headFontFace, objectName: `stat${i}-valeur` });
    T(s, STATS[i][1], { x: x + 0.25, y: 2.05, w: 2.45, h: 0.4, fontSize: 14, color: i === 2 ? C.background1 : C.text1, objectName: `stat${i}-libelle` });
  }
  const EXF = ["Connexion et inscription @enicar.tn", "Rôles et contrôle d'accès", "Événements dans la capacité de la salle", "Réservation sans double réservation"];
  const EXN = ["Mot de passe haché, jamais renvoyé", "95 % des réponses en moins de 500 ms", "Affichage sur smartphone", "Compatible Edge et Firefox"];
  for (const [col, titre, items, ic] of [[0, "Fonctionnelles (EF) : ce que fait le système", EXF, "FaClipboardCheck"], [1, "Non fonctionnelles (ENF) : comment il le fait", EXN, "FaTachometerAlt"]]) {
    const x = 0.5 + col * 4.6;
    await pastille(s, x, 2.85, 0.45, ic, C.accent1, `ex${col}`);
    T(s, titre, { x: x + 0.6, y: 2.85, w: 3.85, h: 0.45, fontSize: 15, bold: true, color: C.text1, valign: "middle", objectName: `ex${col}-titre` });
    T(s, items.map((t, k) => ({ text: t, options: { bullet: true, breakLine: k < items.length - 1 } })), { x: x + 0.05, y: 3.45, w: 4.35, h: 1.6, fontSize: 14, color: C.text1, paraSpaceAfter: 4, objectName: `ex${col}-liste` });
  }
  s.addNotes("Missaoui : les besoins sont écrits comme des exigences vérifiables, chacune avec un identifiant, une criticité et un critère de réussite. Exemples à citer : la capacité de la salle pour un événement, et le temps de réponse sous 500 ms.");

  // ============ 5. GitHub ============
  pres.addSection({ title: "Gestion et plan de test" });
  s = contenu("Gestion et plan de test", "GitHub, notre outil de gestion des tests");
  const GH = [
    ["FaTag", "Une issue", "= une exigence, un test ou une anomalie"],
    ["FaFlagCheckered", "Un jalon", "= une campagne de test (CR2 : 28 issues)"],
    ["FaCodeBranch", "Un commit « Fixes #n »", "= la correction, qui ferme l'anomalie"],
    ["FaColumns", "Un tableau Projects", "= le suivi : à faire → terminé"],
  ];
  for (let i = 0; i < 4; i++) {
    const y = 1.25 + i * 0.92;
    await pastille(s, 0.5, y, 0.55, GH[i][0], C.accent1, `gh${i}`);
    T(s, GH[i][1], { x: 1.2, y: y - 0.02, w: 3.4, h: 0.32, fontSize: 15, bold: true, color: C.text1, objectName: `gh${i}-titre` });
    T(s, GH[i][2], { x: 1.2, y: y + 0.3, w: 3.4, h: 0.5, fontSize: 14, color: C.text1, objectName: `gh${i}-texte` });
  }
  s.addImage({ path: IMG("jalon.png"), x: 4.85, y: 1.2, w: 4.65, h: 3.155, objectName: "capture-jalon", altText: "Jalon CR2 dans GitHub : 28 issues fermées" });
  T(s, "Le jalon « CR2 — Plan de test » : 100 % terminé", { x: 4.85, y: 4.45, w: 4.65, h: 0.3, fontSize: 11, italic: true, color: C.accent5, objectName: "legende-jalon" });
  s.addNotes("Aziz : GitHub gère à la fois les exigences et les tests. Chaque test est une issue reliée aux exigences qu'il vérifie ; chaque anomalie est reliée au test qui l'a trouvée, et le commit de correction la ferme automatiquement. C'est notre traçabilité.");

  // ============ 6. Plan : 5 types ============
  s = contenu("Gestion et plan de test", "Le plan de test : 5 types × 5 tests");
  const TYPES = [
    ["TF", "Fonctionnels", "Que fait le système ?", "FaCheckSquare", C.accent1],
    ["TNF", "Non fonctionnels", "Comment se comporte le système ?", "FaTachometerAlt", C.accent1],
    ["TST", "Structurels", "Comment est-il construit ?", "FaCode", C.text1],
    ["TC", "Liés aux changements", "La correction ne casse rien ?", "FaSyncAlt", C.accent1],
    ["TM", "Maintenance", "Reste-t-il correct après une évolution ?", "FaTools", C.accent1],
  ];
  for (let i = 0; i < 5; i++) {
    const x = 0.5 + i * 1.82, [pre, nom, q, ic, col] = TYPES[i];
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.2, w: 1.68, h: 3.0, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: "none" }, objectName: `type${i}-carte` });
    await pastille(s, x + 0.54, 1.38, 0.6, ic, col, `type${i}`);
    T(s, pre, { x: x + 0.1, y: 2.08, w: 1.48, h: 0.45, fontSize: 24, bold: true, color: col, align: "center", fontFace: THEME.headFontFace, objectName: `type${i}-code` });
    T(s, nom, { x: x + 0.1, y: 2.55, w: 1.48, h: 0.6, fontSize: 14, bold: true, color: C.text1, align: "center", objectName: `type${i}-nom` });
    T(s, q, { x: x + 0.1, y: 3.15, w: 1.48, h: 0.95, fontSize: 12, italic: true, color: C.accent5, align: "center", objectName: `type${i}-question` });
  }
  T(s, [{ text: "Niveaux : ", options: { bold: true } }, { text: "intégration (API) · système (navigateur) · acceptation (scénario à deux profils)" }], { x: 0.5, y: 4.45, w: 9.0, h: 0.4, fontSize: 14, color: C.text1, objectName: "niveaux" });
  s.addNotes("Aziz : le plan suit les 5 types de test du chapitre 2 du cours, avec 5 tests pour chacun. Chaque test a un résultat attendu, une technique (partitions, valeurs limites, table de décision, transitions d'états, couverture), un niveau et un responsable.");

  // ============ 7. Boîte noire / boîte blanche ============
  s = contenu("Gestion et plan de test", "Équipe boîte noire et équipe boîte blanche");
  const EQ = [
    { titre: "Équipe boîte noire", ic: "FaEyeSlash", fond: C.text1, texte: C.background1, sous: C.accent6, membres: "Mohamed Hosni Missaoui · Mohamed Bouchahda", lignes: ["Teste de l'extérieur, comme un utilisateur", "Part des exigences, sans lire le code", "TF, TNF, TC et TM : 20 tests"] },
    { titre: "Équipe boîte blanche", ic: "FaCode", fond: C.background2, texte: C.text1, sous: C.accent1, membres: "Mohamed Aziz Rouissi", lignes: ["Teste de l'intérieur, en lisant le code", "Couvre chaque décision et chaque chemin", "TST : 5 tests et la mesure de couverture"] },
  ];
  for (let i = 0; i < 2; i++) {
    const x = 0.5 + i * 4.6, e = EQ[i];
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.2, w: 4.4, h: 2.75, rectRadius: 0.1, fill: { color: e.fond }, line: { type: "none" }, objectName: `equipe${i}-carte` });
    await pastille(s, x + 0.3, 1.4, 0.6, e.ic, C.accent1, `equipe${i}`);
    T(s, e.titre, { x: x + 1.05, y: 1.4, w: 3.2, h: 0.35, fontSize: 18, bold: true, color: e.texte, objectName: `equipe${i}-titre` });
    T(s, e.membres, { x: x + 1.05, y: 1.75, w: 3.2, h: 0.3, fontSize: 12, color: e.sous, objectName: `equipe${i}-membres` });
    T(s, e.lignes.map((t, k) => ({ text: t, options: { bullet: true, breakLine: k < 2 } })), { x: x + 0.3, y: 2.3, w: 3.9, h: 1.5, fontSize: 14, color: e.texte, paraSpaceAfter: 5, objectName: `equipe${i}-texte` });
  }
  T(s, [{ text: "Même fonction, deux regards : ", options: { bold: true } }, { text: "la réservation testée par TF-04 (écrans et statuts) et par TST-01 (chaque « if » du contrôleur)" }], { x: 0.5, y: 4.2, w: 9.0, h: 0.6, fontSize: 14, color: C.text1, objectName: "exemple-commun" });
  s.addNotes("Aziz : le prof a demandé une équipe blanche et une équipe noire. La boîte noire vérifie que le logiciel fait ce qui est demandé ; la boîte blanche vérifie que tout le code écrit est testé. Résultat concret : c'est la boîte blanche qui a trouvé l'anomalie critique ANO-21, invisible depuis l'interface.");

  // ============ 8. Playwright ============
  s = contenu("Gestion et plan de test", "Un seul outil de test : Playwright");
  const PW = [["FaChrome", "Navigateur", "Rejoue les parcours dans Edge et Firefox"], ["FaPlug", "Module request", "Interroge directement l'API REST"], ["FaMobileAlt", "Émulation", "Simule un smartphone de 360 × 800"]];
  for (let i = 0; i < 3; i++) {
    const y = 1.25 + i * 0.95;
    await pastille(s, 0.5, y, 0.55, PW[i][0], C.accent1, `pw${i}`);
    T(s, PW[i][1], { x: 1.2, y: y - 0.02, w: 3.3, h: 0.32, fontSize: 15, bold: true, color: C.text1, objectName: `pw${i}-titre` });
    T(s, PW[i][2], { x: 1.2, y: y + 0.3, w: 3.3, h: 0.5, fontSize: 14, color: C.text1, objectName: `pw${i}-texte` });
  }
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 4.15, w: 4.0, h: 0.6, rectRadius: 0.08, fill: { color: C.text1 }, line: { type: "none" }, objectName: "commande-fond" });
  T(s, "npx playwright test --ui", { x: 0.7, y: 4.15, w: 3.7, h: 0.6, fontSize: 16, color: C.accent6, fontFace: "Courier New", valign: "middle", objectName: "commande" });
  s.addImage({ path: IMG("rapport.png"), x: 5.3, y: 1.15, w: 3.75, h: 3.606, objectName: "capture-rapport", altText: "Rapport HTML de Playwright : 24 tests réussis" });
  T(s, "Rapport HTML de Playwright : 24 réussis, 0 en échec", { x: 5.3, y: 4.8, w: 3.75, h: 0.3, fontSize: 11, italic: true, color: C.accent5, objectName: "legende-uimode" });
  s.addNotes("Bouchahda : Playwright est installé sur notre poste. Un seul outil couvre les 5 types : il pilote un vrai navigateur, appelle l'API, émule un smartphone et rejoue les tests sur Edge et Firefox. Démonstration possible avec npx playwright test --ui.");

  // ============ 9. Exécution : 4 itérations ============
  pres.addSection({ title: "Exécution et résultats" });
  s = contenu("Exécution et résultats", "L'exécution en 4 itérations");
  const IT = [
    ["v1.0.2", "Itération 1", "Fonctionnels, non fonctionnels, structurels", "2 anomalies"],
    ["v1.1.0", "Itération 2", "Confirmation et régression", "Corrections confirmées"],
    ["v1.2.0", "Itération 3", "Maintenance dans 5 environnements", "1 anomalie"],
    ["v1.2.1", "Itération 4", "Confirmation et régression finale", "0 échec"],
  ];
  s.addShape(pres.shapes.LINE, { x: 1.15, y: 1.75, w: 6.9, h: 0, line: { color: C.accent6, width: 3 }, objectName: "frise" });
  for (let i = 0; i < 4; i++) {
    const x = 0.5 + i * 2.3, cx = x + 0.65;
    s.addShape(pres.shapes.OVAL, { x: cx - 0.35, y: 1.4, w: 0.7, h: 0.7, fill: { color: i === 3 ? C.accent3 : C.accent1 }, line: { color: C.background1, width: 3 }, objectName: `it${i}-cercle` });
    T(s, String(i + 1), { x: cx - 0.35, y: 1.4, w: 0.7, h: 0.7, fontSize: 20, bold: true, color: C.background1, align: "center", valign: "middle", objectName: `it${i}-num` });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.35, w: 2.1, h: 2.35, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: "none" }, objectName: `it${i}-carte` });
    T(s, IT[i][0], { x: x + 0.15, y: 2.5, w: 1.8, h: 0.4, fontSize: 20, bold: true, color: C.accent1, fontFace: THEME.headFontFace, objectName: `it${i}-version` });
    T(s, IT[i][2], { x: x + 0.15, y: 2.95, w: 1.8, h: 0.95, fontSize: 14, color: C.text1, objectName: `it${i}-portee` });
    T(s, IT[i][3], { x: x + 0.15, y: 4.0, w: 1.8, h: 0.5, fontSize: 14, bold: true, color: i === 0 || i === 2 ? C.accent4 : C.accent3, objectName: `it${i}-bilan` });
  }
  s.addNotes("Aziz : chaque itération porte sur une version précise. Itération 1 : la version de départ, 2 anomalies. Itération 2 : on confirme les corrections et on vérifie qu'il n'y a pas de régression. Itération 3 : tests de maintenance, 1 anomalie. Itération 4 : confirmation et régression finale, aucun échec.");

  // ============ 10. Statique / dynamique ============
  s = contenu("Exécution et résultats", "Statique et dynamique, manuel et automatisé");
  const Q = [
    ["FaSearch", "Statique (sans exécuter)", "Revue de code, ESLint, PMD, CPD et npm audit : 0 erreur, 0 doublon, 0 faille en production"],
    ["FaPlay", "Dynamique (en exécutant)", "25 tests Playwright sur le vrai backend et la vraie base MySQL"],
    ["FaRobot", "Automatisé", "25 scripts relancés à chaque itération en une seule commande"],
    ["FaHandPaper", "Manuel", "Redémarrage du serveur (TNF-05), préparation des environnements de maintenance, revues"],
  ];
  for (let i = 0; i < 4; i++) {
    const x = 0.5 + (i % 2) * 4.6, y = 1.2 + Math.floor(i / 2) * 1.85;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 4.4, h: 1.65, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: "none" }, objectName: `q${i}-carte` });
    await pastille(s, x + 0.25, y + 0.25, 0.55, Q[i][0], i < 2 ? C.accent1 : C.text1, `q${i}`);
    T(s, Q[i][1], { x: x + 1.0, y: y + 0.25, w: 3.25, h: 0.4, fontSize: 16, bold: true, color: C.text1, objectName: `q${i}-titre` });
    T(s, Q[i][2], { x: x + 1.0, y: y + 0.7, w: 3.25, h: 0.85, fontSize: 14, color: C.text1, objectName: `q${i}-texte` });
  }
  s.addNotes("Bouchahda : l'objectif 5 demandait des techniques statiques et dynamiques, des tests manuels et automatisés. La revue de code a d'ailleurs orienté un test : la condition manquante vue dans le code est devenue le cas qui a révélé ANO-21.");

  // ============ Preuves d'exécution ============
  const legende = (sl, texte, x, y, w, nom) => T(sl, texte, { x, y, w, h: 0.25, fontSize: 11, italic: true, color: C.accent5, objectName: nom });
  // A — la commande et le rapport
  s = contenu("Exécution et résultats", "Preuve 1 · La commande et le rapport");
  s.addImage({ path: IMG("terminal.png"), x: 0.5, y: 1.15, w: 5.1, h: 2.86, objectName: "preuve-terminal", altText: "Terminal : 10 tests fonctionnels réussis dans Edge et Firefox" });
  legende(s, "Terminal du poste : TF-01 à TF-05 dans Edge et Firefox → 10 réussis", 0.5, 4.08, 5.1, "legende-terminal");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 4.45, w: 5.1, h: 0.55, rectRadius: 0.06, fill: { color: C.text1 }, line: { type: "none" }, objectName: "preuve-commande-fond" });
  T(s, "npx playwright test -c playwright.plan.config.js", { x: 0.65, y: 4.45, w: 4.85, h: 0.55, fontSize: 13, color: C.accent6, fontFace: "Courier New", valign: "middle", objectName: "preuve-commande" });
  s.addImage({ path: IMG("rapport.png"), x: 5.9, y: 1.15, w: 3.6, h: 3.46, objectName: "preuve-rapport", altText: "Rapport HTML de Playwright : 24 réussis, 0 en échec" });
  legende(s, "Rapport HTML final (v1.2.1) : 24 réussis, 0 en échec", 5.9, 4.7, 3.6, "legende-rapport");
  s.addNotes("Bouchahda : voici la preuve que le plan a été exécuté. À gauche, la commande lancée dans le terminal de notre poste et son résultat : les 5 tests fonctionnels passent dans Edge et dans Firefox. À droite, le rapport HTML généré par Playwright pour l'exécution finale : 24 tests réussis, aucun échec. On peut le relancer en direct si le professeur le souhaite.");

  // B — les écrans capturés pendant les tests
  s = contenu("Exécution et résultats", "Preuve 2 · Les écrans pendant les tests");
  const ECRANS = [
    ["tf03.png", "TF-03 (Firefox) : 41 participants refusés"],
    ["tf04.png", "TF-04 (Edge) : réservation approuvée"],
    ["tnf04ff.png", "TNF-04 (Firefox) : identique à Edge"],
    ["tm04.png", "TM-04 (Edge) : réservation annulée"],
  ];
  for (let i = 0; i < 4; i++) {
    const x = 0.5 + (i % 2) * 2.9, y = 1.15 + Math.floor(i / 2) * 1.97;
    s.addImage({ path: IMG(ECRANS[i][0]), x, y, w: 2.7, h: 1.69, objectName: `preuve-ecran${i}`, altText: ECRANS[i][1] });
    legende(s, ECRANS[i][1], x, y + 1.72, 2.7, `legende-ecran${i}`);
  }
  s.addImage({ path: IMG("mobile.png"), x: 6.4, y: 1.15, w: 1.575, h: 3.5, objectName: "preuve-mobile", altText: "TNF-03 : affichage sur smartphone" });
  T(s, "TNF-03 : affichage sur smartphone (360 × 800)", { x: 8.15, y: 1.15, w: 1.35, h: 1.0, fontSize: 12, bold: true, color: C.text1, objectName: "preuve-mobile-titre" });
  T(s, "Chaque capture est prise automatiquement par Playwright pendant l'exécution du test.", { x: 8.15, y: 2.25, w: 1.35, h: 1.6, fontSize: 11, color: C.accent5, objectName: "preuve-mobile-texte" });
  s.addNotes("Missaoui : ces écrans ont été capturés automatiquement par Playwright pendant l'exécution, dans les deux navigateurs. On voit par exemple le refus d'un événement de 41 participants pour une salle de 40 places, la réservation approuvée par l'administration, et l'affichage sur smartphone. Toutes les captures sont dans le dépôt, dossier qa/results/plan/captures.");

  // C — les résultats enregistrés dans GitHub
  s = contenu("Exécution et résultats", "Preuve 3 · Les résultats dans GitHub");
  s.addImage({ path: IMG("issue-c.png"), x: 0.5, y: 1.3, w: 5.0, h: 1.68, objectName: "preuve-issue", altText: "Résultat d'exécution enregistré dans l'issue du test TST-02" });
  legende(s, "Le résultat de TST-02 enregistré dans sa fiche (issue #85)", 0.5, 3.1, 5.0, "legende-issue");
  s.addImage({ path: IMG("ano.png"), x: 5.8, y: 1.15, w: 3.7, h: 2.38, objectName: "preuve-anomalie", altText: "Anomalie ANO-21 dans GitHub, fermée par sa correction" });
  legende(s, "L'anomalie ANO-21 (issue #100), fermée par sa correction", 5.8, 3.58, 3.7, "legende-anomalie");
  const PREUVES = [["28", "issues fermées dans le jalon CR2"], ["25", "tests avec verdict et résultat"], ["3", "anomalies fermées par « Fixes #n »"]];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.07;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 4.0, w: 2.87, h: 0.95, rectRadius: 0.08, fill: { color: i === 0 ? C.accent1 : C.background2 }, line: { type: "none" }, objectName: `preuve-stat${i}-carte` });
    T(s, PREUVES[i][0], { x: x + 0.2, y: 4.0, w: 0.9, h: 0.95, fontSize: 30, bold: true, color: i === 0 ? C.background1 : C.accent1, fontFace: THEME.headFontFace, valign: "middle", objectName: `preuve-stat${i}-valeur` });
    T(s, PREUVES[i][1], { x: x + 1.1, y: 4.0, w: 1.65, h: 0.95, fontSize: 13, color: i === 0 ? C.background1 : C.text1, valign: "middle", objectName: `preuve-stat${i}-libelle` });
  }
  s.addNotes("Aziz : chaque exécution laisse une trace dans l'outil de gestion des tests. Chaque fiche de test reçoit un commentaire de résultat et un libellé de verdict, puis elle est fermée. Chaque anomalie est liée au test qui l'a trouvée et fermée par le commit de correction. Le jalon CR2 est à 100 %.");

  // ============ 11. Résultats ============
  s = contenu("Exécution et résultats", "Résultats : 24 tests exécutés, 0 échec final");
  const KPI = [["24 / 25", "tests exécutés (TC-01 sans objet)"], ["21", "réussis du premier coup"], ["3", "réussis après correction"]];
  for (let i = 0; i < 3; i++) {
    const y = 1.2 + i * 1.22;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y, w: 3.2, h: 1.07, rectRadius: 0.08, fill: { color: i === 0 ? C.accent1 : C.background2 }, line: { type: "none" }, objectName: `kpi${i}-carte` });
    T(s, KPI[i][0], { x: 0.7, y: y + 0.06, w: 2.9, h: 0.6, fontSize: 32, bold: true, color: i === 0 ? C.background1 : C.accent1, fontFace: THEME.headFontFace, objectName: `kpi${i}-valeur` });
    T(s, KPI[i][1], { x: 0.7, y: y + 0.65, w: 2.9, h: 0.35, fontSize: 13, color: i === 0 ? C.background1 : C.text1, objectName: `kpi${i}-libelle` });
  }
  s.addChart(pres.charts.BAR, [
    { name: "Réussi", labels: ["TF", "TNF", "TST", "TC", "TM"], values: [5, 4, 4, 4, 4] },
    { name: "Réussi après correction", labels: ["TF", "TNF", "TST", "TC", "TM"], values: [0, 1, 1, 0, 1] },
    { name: "Sans objet", labels: ["TF", "TNF", "TST", "TC", "TM"], values: [0, 0, 0, 1, 0] },
  ], {
    x: 4.0, y: 1.15, w: 5.5, h: 3.75, barDir: "col", barGrouping: "stacked", objectName: "graphique-resultats",
    chartColors: [HEX.accent3, HEX.accent2, "B8C2D1"], showLegend: true, legendPos: "b", legendFontSize: 11, legendFontFace: "+mn-lt", legendColor: HEX.dk1,
    showTitle: true, title: "Verdict par type de test", titleFontSize: 13, titleColor: HEX.dk1, titleFontFace: "+mn-lt",
    showValue: true, dataLabelPosition: "ctr", dataLabelColor: "FFFFFF", dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0;;;",
    catAxisLabelColor: HEX.dk1, catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", valAxisLabelColor: HEX.accent5, valAxisLabelFontSize: 10, valAxisLabelFontFace: "+mn-lt",
    valAxisMaxVal: 5, valAxisMajorUnit: 1, valGridLine: { color: "E3E8EE", size: 0.75 }, catGridLine: { style: "none" },
  });
  s.addNotes("Missaoui : sur 25 tests, 24 ont été exécutés ; TC-01 était sans objet car aucun test fonctionnel n'avait échoué. 21 ont réussi du premier coup, 3 ont réussi après la correction de l'anomalie qu'ils avaient trouvée. À la fin, aucun échec.");

  // ============ 12. Anomalies ============
  s = contenu("Exécution et résultats", "3 anomalies trouvées et corrigées");
  const ANO = [
    ["ANO-20", "Majeure", C.accent2, "TNF-01 · performance", "95 % des réponses en 626 ms (objectif 500 ms) : 14 requêtes SQL pour 13 clubs", "Chargement par lots : 2 requêtes, 354,5 ms"],
    ["ANO-21", "Critique", C.accent4, "TST-02 · boîte blanche", "Un président pouvait créer les événements d'un autre club (invisible dans l'interface)", "Contrôle du club dans l'API : refus 403"],
    ["ANO-22", "Majeure", C.accent2, "TM-05 · maintenance", "Adresse de l'API écrite en dur : impossible de changer le port du serveur", "Adresse lue dans VITE_API_URL"],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.07, [id, grav, col, par, pb, fix] = ANO[i];
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.2, w: 2.87, h: 3.65, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: "none" }, objectName: `ano${i}-carte` });
    await pastille(s, x + 0.2, 1.38, 0.5, "FaBug", col, `ano${i}`);
    T(s, id, { x: x + 0.82, y: 1.36, w: 1.95, h: 0.32, fontSize: 18, bold: true, color: C.text1, objectName: `ano${i}-id` });
    T(s, [{ text: grav, options: { breakLine: true } }, { text: par }], { x: 0.82 + x, y: 1.68, w: 1.95, h: 0.45, fontSize: 11, color: col, bold: true, objectName: `ano${i}-source` });
    T(s, pb, { x: x + 0.2, y: 2.25, w: 2.5, h: 1.4, fontSize: 14, color: C.text1, objectName: `ano${i}-probleme` });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.15, y: 3.7, w: 2.57, h: 0.98, rectRadius: 0.06, fill: { color: C.background1 }, line: { type: "none" }, objectName: `ano${i}-correction-fond` });
    s.addImage({ data: await icon("FaCheckCircle", HEX.accent3), x: x + 0.27, y: 3.82, w: 0.3, h: 0.3, objectName: `ano${i}-ok`, altText: "corrigée" });
    T(s, fix, { x: x + 0.65, y: 3.78, w: 1.98, h: 0.85, fontSize: 13, color: C.text1, objectName: `ano${i}-correction` });
  }
  s.addNotes("Chacun présente l'anomalie de son équipe. Bouchahda : ANO-20, trouvée par le test de performance, et ANO-22, trouvée par le test de maintenance. Aziz : ANO-21, la plus grave, trouvée par l'équipe boîte blanche en lisant le code puis confirmée par TST-02. Chaque anomalie : issue GitHub, correction « Fixes #n », test de confirmation, régression.");

  // ============ 13. Mesures ============
  s = contenu("Exécution et résultats", "Les mesures avant et après correction");
  s.addChart(pres.charts.BAR, [{ name: "95e centile (ms)", labels: ["Avant (v1.0.2)", "Après (v1.1.0)"], values: [6264, 3545] }], { // valeurs × 10 pour afficher la virgule décimale française
    x: 0.5, y: 1.15, w: 5.1, h: 3.75, barDir: "col", objectName: "graphique-performance",
    chartColors: [HEX.accent4, HEX.accent3], showLegend: false,
    showTitle: true, title: "Temps de réponse, 50 requêtes simultanées (objectif < 500 ms)", titleFontSize: 13, titleColor: HEX.dk1, titleFontFace: "+mn-lt",
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: HEX.dk1, dataLabelFontSize: 13, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: '0","0" ms"',
    catAxisLabelColor: HEX.dk1, catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", valAxisLabelColor: HEX.accent5, valAxisLabelFontSize: 10, valAxisLabelFontFace: "+mn-lt",
    valAxisMinVal: 0, valAxisMaxVal: 7000, valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
  });
  const MES = [["81,5 %", "du code du frontend exécuté par les tests (objectif 70 %)"], ["14 → 2", "requêtes SQL pour afficher les clubs"]];
  for (let i = 0; i < 2; i++) {
    const y = 1.2 + i * 1.85;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.9, y, w: 3.6, h: 1.65, rectRadius: 0.08, fill: { color: i === 0 ? C.text1 : C.background2 }, line: { type: "none" }, objectName: `mesure${i}-carte` });
    T(s, MES[i][0], { x: 6.15, y: y + 0.18, w: 3.2, h: 0.75, fontSize: 36, bold: true, color: i === 0 ? C.accent6 : C.accent1, fontFace: THEME.headFontFace, objectName: `mesure${i}-valeur` });
    T(s, MES[i][1], { x: 6.15, y: y + 0.95, w: 3.2, h: 0.6, fontSize: 14, color: i === 0 ? C.background1 : C.text1, objectName: `mesure${i}-libelle` });
  }
  s.addNotes("Bouchahda : la correction de ANO-20 a fait passer le temps de réponse de 626 à 354,5 ms, sous l'objectif de 500 ms. Aziz : le test TST-05 mesure que nos scénarios exécutent 81,5 % du code de l'interface, au-dessus de l'objectif de 70 %.");

  // ============ 14. Critères de sortie ============
  s = contenu("Exécution et résultats", "Les critères de sortie sont atteints");
  const CR = [
    ["Tous les tests exécutés", "24 exécutés, TC-01 sans objet"],
    ["Aucune anomalie critique ou majeure ouverte", "3 anomalies, toutes corrigées et confirmées"],
    ["Exigences critiques couvertes à 100 %", "7 sur 7, chacune vérifiée par un test réussi"],
    ["Couverture du code d'au moins 70 %", "81,5 %"],
    ["95 % des réponses en moins de 500 ms", "354,5 ms"],
  ];
  for (let i = 0; i < 5; i++) {
    const y = 1.2 + i * 0.74;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y, w: 9.0, h: 0.62, rectRadius: 0.06, fill: { color: i % 2 ? C.background1 : C.background2 }, line: { type: "none" }, objectName: `critere${i}-fond` });
    s.addImage({ data: await icon("FaCheckCircle", HEX.accent3), x: 0.7, y: y + 0.13, w: 0.36, h: 0.36, objectName: `critere${i}-ok`, altText: "atteint" });
    T(s, CR[i][0], { x: 1.25, y, w: 4.6, h: 0.62, fontSize: 15, bold: true, color: C.text1, valign: "middle", objectName: `critere${i}-critere` });
    T(s, CR[i][1], { x: 5.9, y, w: 3.45, h: 0.62, fontSize: 14, color: C.text1, valign: "middle", objectName: `critere${i}-resultat` });
  }
  s.addNotes("Missaoui : les critères de sortie avaient été fixés dans le plan avant l'exécution. Ils sont tous atteints sur la version finale v1.2.1 : on peut arrêter la campagne.");

  // ============ 15. Conclusion ============
  pres.addSection({ title: "Conclusion" });
  s = pres.addSlide({ masterName: "FIN", sectionTitle: "Conclusion" });
  s.addText("Ce que nous retenons", { placeholder: "title" });
  const RET = [
    ["FaLayerGroup", "Chaque type de test trouve ce que les autres ne voient pas", "Aucun test fonctionnel n'a échoué : les 3 anomalies viennent des tests de performance, de structure et de maintenance."],
    ["FaProjectDiagram", "La traçabilité dans GitHub", "Exigence → test → anomalie → correction → confirmation, sans rien perdre."],
    ["FaRedo", "Automatiser permet de rejouer", "25 tests relancés en une commande à chaque version, sur deux navigateurs."],
  ];
  for (let i = 0; i < 3; i++) {
    const y = 1.35 + i * 1.08;
    await pastille(s, 0.6, y, 0.6, RET[i][0], C.accent1, `retenu${i}`);
    T(s, RET[i][1], { x: 1.45, y: y - 0.03, w: 8.0, h: 0.35, fontSize: 16, bold: true, color: C.background1, objectName: `retenu${i}-titre` });
    T(s, RET[i][2], { x: 1.45, y: y + 0.33, w: 8.0, h: 0.6, fontSize: 14, color: C.accent6, objectName: `retenu${i}-texte` });
  }
  T(s, [
    { text: "Merci — vos questions ?", options: { bold: true, fontSize: 20, color: C.background1, breakLine: true } },
    { text: "github.com/azizrouissi19-code/enicar-club-management-tests", options: { fontSize: 12, color: C.accent6, hyperlink: { url: "https://github.com/azizrouissi19-code/enicar-club-management-tests" } } },
  ], { x: 0.6, y: 4.6, w: 8.8, h: 0.8, objectName: "merci" });
  s.addNotes("Aziz : conclusion. Limites à citer si on nous les demande : pas de tests unitaires dans ce plan, une mesure de charge depuis un seul poste, et les exigences mineures (équipements, profil, notifications) non couvertes. Ensuite, place aux questions.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("écrit :", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
