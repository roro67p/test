// ═══════════════════════════════════════════════════════════════
// APP RÉSERVATION PRO — Google Apps Script
// Prise de RDV mobile + Confirmations email + Tableau de bord
// ═══════════════════════════════════════════════════════════════

// ── CONFIGURATION — À MODIFIER POUR CHAQUE CLIENT ──
var CONFIG = {
  NOM_ETABLISSEMENT: "Mon Salon Pro",
  ADRESSE: "12 rue de la Paix, Lyon",
  TELEPHONE: "04 72 00 00 00",
  EMAIL_PRO: "", // Email du professionnel (laisser vide si pas configuré)
  COULEUR: "#6366F1", // Couleur principale (violet par défaut)
  LOGO_EMOJI: "💈", // Emoji logo
  DUREE_RDV: 30, // Durée d'un RDV en minutes
  HEURE_DEBUT: "09:00",
  HEURE_FIN: "19:00",
  JOURS_FERMES: [0], // 0=Dimanche, 6=Samedi
  SERVICES: [
    { nom: "Coupe homme", duree: 30, prix: 20 },
    { nom: "Coupe femme", duree: 45, prix: 35 },
    { nom: "Barbe", duree: 20, prix: 15 },
    { nom: "Coupe + Barbe", duree: 50, prix: 30 },
    { nom: "Coloration", duree: 90, prix: 65 },
    { nom: "Brushing", duree: 30, prix: 25 },
  ]
};

// ── POINT D'ENTRÉE ──
function doGet(e) {
  var page = e.parameter.page || "accueil";
  if (page === "reserver") return showReservation(e);
  if (page === "confirmer") return handleConfirm(e);
  if (page === "admin") return showAdmin(e);
  if (page === "creneaux") return getCreneaux(e);
  return showAccueil(e);
}

// ── INITIALISER LE CLASSEUR ──
function initSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ["RDV", "Clients", "Services", "Config"];
  sheets.forEach(function(name) {
    if (!ss.getSheetByName(name)) {
      var ws = ss.insertSheet(name);
      if (name === "RDV") {
        ws.getRange(1,1,1,10).setValues([["ID","Date","Heure","Client","Téléphone","Email","Service","Prix €","Durée","Statut"]]);
      } else if (name === "Clients") {
        ws.getRange(1,1,1,6).setValues([["ID","Nom","Téléphone","Email","Nb RDV","CA Total €"]]);
      }
    }
  });
}

// ── AJOUTER UN RDV ──
function ajouterRDV(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName("RDV");
  if (!ws) { initSheets(); ws = ss.getSheetByName("RDV"); }

  var lastRow = ws.getLastRow();
  var id = "RDV-" + (lastRow).toString().padStart(4, "0");
  var now = new Date();

  ws.appendRow([
    id,
    data.date,
    data.heure,
    data.nom,
    data.telephone,
    data.email || "",
    data.service,
    data.prix || "",
    data.duree || "",
    "✅ Confirmé"
  ]);

  // Email confirmation
  if (data.email && data.email.includes("@")) {
    envoyerEmailConfirmation(data, id);
  }

  // Email au pro
  if (CONFIG.EMAIL_PRO && CONFIG.EMAIL_PRO.includes("@")) {
    envoyerEmailPro(data, id);
  }

  // Mise à jour fiche client
  majClient(data);

  return { success: true, id: id };
}

// ── EMAIL CONFIRMATION CLIENT ──
function envoyerEmailConfirmation(data, id) {
  try {
    var sujet = "✅ RDV confirmé — " + CONFIG.NOM_ETABLISSEMENT;
    var corps = "Bonjour " + data.nom + ",\n\n" +
      "Votre rendez-vous est confirmé !\n\n" +
      "━━━━━━━━━━━━━━━━━━━━\n" +
      "📅 Date : " + data.date + "\n" +
      "⏰ Heure : " + data.heure + "\n" +
      "✂️ Service : " + data.service + "\n" +
      "💰 Prix : " + (data.prix ? data.prix + " €" : "Sur place") + "\n" +
      "📍 " + CONFIG.ADRESSE + "\n" +
      "📞 " + CONFIG.TELEPHONE + "\n" +
      "━━━━━━━━━━━━━━━━━━━━\n\n" +
      "Référence : " + id + "\n\n" +
      "À bientôt !\n" + CONFIG.NOM_ETABLISSEMENT;
    MailApp.sendEmail(data.email, sujet, corps);
  } catch(e) {}
}

// ── EMAIL AU PRO ──
function envoyerEmailPro(data, id) {
  try {
    var sujet = "🔔 Nouveau RDV — " + data.nom + " le " + data.date;
    var corps = "Nouveau rendez-vous !\n\n" +
      "Client : " + data.nom + "\n" +
      "Téléphone : " + data.telephone + "\n" +
      "Date : " + data.date + "\n" +
      "Heure : " + data.heure + "\n" +
      "Service : " + data.service + "\n" +
      "Réf : " + id;
    MailApp.sendEmail(CONFIG.EMAIL_PRO, sujet, corps);
  } catch(e) {}
}

// ── MAJ FICHE CLIENT ──
function majClient(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ws = ss.getSheetByName("Clients");
    if (!ws) return;
    var vals = ws.getDataRange().getValues();
    var found = false;
    for (var i = 1; i < vals.length; i++) {
      if (vals[i][2] === data.telephone) {
        ws.getRange(i+1, 5).setValue((vals[i][4]||0) + 1);
        ws.getRange(i+1, 6).setValue((vals[i][5]||0) + (parseFloat(data.prix)||0));
        found = true; break;
      }
    }
    if (!found) {
      var id = "CLI-" + (vals.length).toString().padStart(4, "0");
      ws.appendRow([id, data.nom, data.telephone, data.email||"", 1, parseFloat(data.prix)||0]);
    }
  } catch(e) {}
}

// ── CRÉNEAUX DISPONIBLES ──
function getCreneaux(e) {
  var date = e.parameter.date;
  var duree = parseInt(e.parameter.duree) || CONFIG.DUREE_RDV;

  // Récupérer RDV existants
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName("RDV");
  var rdvPris = [];
  if (ws && ws.getLastRow() > 1) {
    var vals = ws.getRange(2, 1, ws.getLastRow()-1, 10).getValues();
    vals.forEach(function(row) {
      if (row[1] === date && row[9] !== "❌ Annulé") {
        rdvPris.push({ heure: row[2], duree: parseInt(row[8])||30 });
      }
    });
  }

  // Générer créneaux
  var creneaux = [];
  var debut = timeToMinutes(CONFIG.HEURE_DEBUT);
  var fin = timeToMinutes(CONFIG.HEURE_FIN);

  for (var t = debut; t + duree <= fin; t += CONFIG.DUREE_RDV) {
    var heure = minutesToTime(t);
    var dispo = true;
    rdvPris.forEach(function(rdv) {
      var rdvStart = timeToMinutes(rdv.heure);
      var rdvEnd = rdvStart + rdv.duree;
      if (t < rdvEnd && t + duree > rdvStart) dispo = false;
    });
    if (dispo) creneaux.push(heure);
  }

  return ContentService.createTextOutput(JSON.stringify({ creneaux: creneaux }))
    .setMimeType(ContentService.MimeType.JSON);
}

function timeToMinutes(t) {
  var p = t.split(":"); return parseInt(p[0])*60 + parseInt(p[1]);
}
function minutesToTime(m) {
  var h = Math.floor(m/60); var mn = m%60;
  return (h<10?"0":"")+h+":"+(mn<10?"0":"")+mn;
}

// ── CONFIRMATION RDV ──
function handleConfirm(e) {
  var data = {
    nom: e.parameter.nom,
    telephone: e.parameter.telephone,
    email: e.parameter.email || "",
    date: e.parameter.date,
    heure: e.parameter.heure,
    service: e.parameter.service,
    prix: e.parameter.prix,
    duree: e.parameter.duree
  };
  var result = ajouterRDV(data);
  return HtmlService.createHtmlOutput(getConfirmHTML(data, result))
    .setTitle("RDV confirmé")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ════════════════════════════════════════
// ── PAGE ACCUEIL ──
// ════════════════════════════════════════
function showAccueil(e) {
  var url = ScriptApp.getService().getUrl();
  var idx = 0;
  var services = CONFIG.SERVICES.map(function(s) {
    var i = idx++;
    return '<button type="button" class="service-card" id="svc'+i+'" onclick="pickService('+i+',\''+s.nom+'\','+s.duree+','+s.prix+')">' +
      '<div class="service-nom">'+s.nom+'</div>' +
      '<div class="service-info"><span class="service-prix">'+s.prix+' €</span>' +
      '<span class="service-duree">'+s.duree+' min</span></div>' +
      '</button>';
  }).join("");

  var html = '<!DOCTYPE html><html><head>' +
    '<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1">' +
    '<meta charset="UTF-8"><title>'+CONFIG.NOM_ETABLISSEMENT+'</title>' +
    '<style>' +
    '*{box-sizing:border-box;margin:0;padding:0}' +
    'body{font-family:-apple-system,BlinkMacSystemFont,sans-serif;background:#0F0F1A;color:#fff;min-height:100vh}' +

    // Header
    '.header{background:linear-gradient(135deg,'+CONFIG.COULEUR+',#0F0F1A);padding:32px 20px 24px;text-align:center}' +
    '.logo{font-size:52px;margin-bottom:8px}' +
    '.titre{font-size:22px;font-weight:800;color:#fff;letter-spacing:-0.5px}' +
    '.sous-titre{font-size:13px;color:rgba(255,255,255,0.7);margin-top:4px}' +
    '.adresse{font-size:12px;color:rgba(255,255,255,0.5);margin-top:8px}' +

    // Steps
    '.steps{display:flex;justify-content:center;gap:8px;padding:16px 20px;background:#161622}' +
    '.step{display:flex;align-items:center;gap:6px;font-size:12px;color:#888}' +
    '.step.active{color:'+CONFIG.COULEUR+'}' +
    '.step.done{color:#10B981}' +
    '.step-num{width:22px;height:22px;border-radius:50%;background:#21213A;display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:bold}' +
    '.step.active .step-num{background:'+CONFIG.COULEUR+';color:#fff}' +
    '.step.done .step-num{background:#10B981;color:#fff}' +
    '.step-sep{flex:1;height:1px;background:#21213A;max-width:20px}' +

    // Content
    '.content{padding:20px}' +
    '.section-title{font-size:11px;font-weight:700;color:'+CONFIG.COULEUR+';text-transform:uppercase;letter-spacing:1.5px;margin-bottom:12px}' +

    // Services
    '.services-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:24px}' +
    '.service-card{background:#161622;border:1.5px solid #21213A;border-radius:12px;padding:14px 12px;cursor:pointer;transition:all 0.2s;width:100%;text-align:left;-webkit-appearance:none;appearance:none}' +
    '.service-card:active{transform:scale(0.97)}' +
    '.service-card.selected{border-color:'+CONFIG.COULEUR+';background:'+CONFIG.COULEUR+'22}' +
    '.service-nom{font-size:13px;font-weight:600;color:#fff;margin-bottom:8px}' +
    '.service-info{display:flex;justify-content:space-between;align-items:center}' +
    '.service-prix{font-size:15px;font-weight:800;color:'+CONFIG.COULEUR+'}' +
    '.service-duree{font-size:11px;color:#888;background:#21213A;padding:2px 6px;border-radius:4px}' +

    // Date picker
    '.date-section{margin-bottom:20px}' +
    '.field{margin-bottom:14px}' +
    '.field label{display:block;font-size:11px;font-weight:700;color:#888;text-transform:uppercase;letter-spacing:0.5px;margin-bottom:6px}' +
    '.field input,.field select{width:100%;padding:14px 14px;background:#161622;border:1.5px solid #21213A;border-radius:10px;color:#fff;font-size:15px;-webkit-appearance:none}' +
    '.field input:focus,.field select:focus{outline:none;border-color:'+CONFIG.COULEUR+'}' +

    // Créneaux
    '.creneaux{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:20px}' +
    '.creneau{background:#161622;border:1.5px solid #21213A;border-radius:8px;padding:10px 4px;text-align:center;font-size:13px;font-weight:600;cursor:pointer}' +
    '.creneau:active{transform:scale(0.95)}' +
    '.creneau.selected{background:'+CONFIG.COULEUR+';border-color:'+CONFIG.COULEUR+';color:#fff}' +
    '.creneau.complet{opacity:0.3;cursor:not-allowed}' +
    '.no-creneaux{text-align:center;color:#888;font-size:13px;padding:20px;background:#161622;border-radius:10px}' +

    // Form
    '.form-section{display:none}' +
    '.form-section.visible{display:block}' +

    // Récap
    '.recap{background:#161622;border:1.5px solid '+CONFIG.COULEUR+'44;border-radius:12px;padding:16px;margin-bottom:20px}' +
    '.recap-row{display:flex;justify-content:space-between;padding:6px 0;font-size:14px;border-bottom:1px solid #21213A}' +
    '.recap-row:last-child{border-bottom:none;font-weight:700;color:'+CONFIG.COULEUR+';font-size:16px}' +
    '.recap-label{color:#888}' +

    // Bouton
    '.btn{width:100%;padding:16px;border:none;border-radius:12px;font-size:16px;font-weight:700;cursor:pointer;letter-spacing:0.3px}' +
    '.btn-primary{background:'+CONFIG.COULEUR+';color:#fff}' +
    '.btn-primary:active{opacity:0.9}' +
    '.btn-secondary{background:#21213A;color:#888;margin-top:10px}' +
    '.btn:disabled{opacity:0.4}' +

    '.loading{text-align:center;padding:20px;color:'+CONFIG.COULEUR+';font-size:13px}' +
    '.safe{height:40px}' +

    // Nav admin
    '.admin-link{text-align:center;padding:12px;color:#444;font-size:12px}' +
    '.admin-link a{color:#444;text-decoration:none}' +

    '</style></head><body>' +

    '<div class="header">' +
    '<div class="logo">'+CONFIG.LOGO_EMOJI+'</div>' +
    '<div class="titre">'+CONFIG.NOM_ETABLISSEMENT+'</div>' +
    '<div class="sous-titre">Réservez en ligne, c\'est simple et rapide</div>' +
    '<div class="adresse">📍 '+CONFIG.ADRESSE+' &nbsp;|&nbsp; 📞 '+CONFIG.TELEPHONE+'</div>' +
    '</div>' +

    '<div class="steps" id="steps">' +
    '<div class="step active" id="s1"><div class="step-num">1</div><span>Service</span></div>' +
    '<div class="step-sep"></div>' +
    '<div class="step" id="s2"><div class="step-num">2</div><span>Créneau</span></div>' +
    '<div class="step-sep"></div>' +
    '<div class="step" id="s3"><div class="step-num">3</div><span>Infos</span></div>' +
    '<div class="step-sep"></div>' +
    '<div class="step" id="s4"><div class="step-num">4</div><span>Confirmer</span></div>' +
    '</div>' +

    '<div class="content">' +

    // ÉTAPE 1 : SERVICE
    '<div id="etape1">' +
    '<div class="section-title">Choisissez votre service</div>' +
    '<div class="services-grid" id="servicesGrid">'+services+'</div>' +
    '<button class="btn btn-primary" id="btn1" onclick="goEtape2()" disabled>Continuer →</button>' +
    '</div>' +

    // ÉTAPE 2 : DATE + CRÉNEAUX
    '<div id="etape2" style="display:none">' +
    '<div class="section-title">Choisissez une date</div>' +
    '<div class="field"><label>Date du rendez-vous</label>' +
    '<input type="date" id="dateInput" onchange="loadCreneaux()" min="'+getTomorrow()+'" max="'+getMaxDate()+'"></div>' +
    '<div class="section-title" style="margin-top:16px">Créneaux disponibles</div>' +
    '<div id="creneauxZone"><div class="no-creneaux">Sélectionnez une date ci-dessus</div></div>' +
    '<button class="btn btn-secondary" onclick="goEtape1()">← Retour</button>' +
    '</div>' +

    // ÉTAPE 3 : INFOS CLIENT
    '<div id="etape3" style="display:none">' +
    '<div class="section-title">Vos coordonnées</div>' +
    '<div class="field"><label>Nom complet *</label><input type="text" id="nom" placeholder="ex: Jean Martin" required></div>' +
    '<div class="field"><label>Téléphone *</label><input type="tel" id="telephone" placeholder="06 00 00 00 00" required></div>' +
    '<div class="field"><label>Email (pour confirmation)</label><input type="email" id="email" placeholder="jean@email.fr"></div>' +
    '<button class="btn btn-primary" onclick="goEtape4()">Continuer →</button>' +
    '<button class="btn btn-secondary" onclick="goEtape2()">← Retour</button>' +
    '</div>' +

    // ÉTAPE 4 : RÉCAP + CONFIRMER
    '<div id="etape4" style="display:none">' +
    '<div class="section-title">Récapitulatif</div>' +
    '<div class="recap" id="recap"></div>' +
    '<button class="btn btn-primary" id="btnConfirm" onclick="confirmerRDV()">✅ Confirmer mon RDV</button>' +
    '<button class="btn btn-secondary" onclick="goEtape3()">← Modifier</button>' +
    '</div>' +

    '<div class="safe"></div>' +
    '</div>' +

    '<div class="admin-link"><a href="'+url+'?page=admin">⚙️ Accès pro</a></div>' +

    '<script>' +
    'var SCRIPT_URL = "'+url+'";' +
    'var selectedService = null;' +
    'var selectedDate = null;' +
    'var selectedHeure = null;' +

    'function pickService(i, nom, duree, prix) {' +
    '  selectedService = {nom:nom, duree:duree, prix:prix};' +
    '  for(var k=0;k<10;k++){var el=document.getElementById("svc"+k);if(el)el.classList.remove("selected");}' +
    '  document.getElementById("svc"+i).classList.add("selected");' +
    '  document.getElementById("btn1").removeAttribute("disabled");' +
    '  document.getElementById("btn1").style.opacity="1";' +
    '}' +

    'function goEtape1(){show("etape1");setStep(1);}' +
    'function goEtape2(){if(!selectedService)return;show("etape2");setStep(2);}' +
    'function goEtape3(){show("etape3");setStep(3);}' +

    'function goEtape4(){' +
    '  var nom=document.getElementById("nom").value.trim();' +
    '  var tel=document.getElementById("telephone").value.trim();' +
    '  if(!nom||!tel){alert("Nom et téléphone obligatoires");return;}' +
    '  if(!selectedHeure){alert("Choisissez un créneau");goEtape2();return;}' +
    '  var recap=document.getElementById("recap");' +
    '  recap.innerHTML=' +
    '    "<div class=\\"recap-row\\"><span class=\\"recap-label\\">Service</span><span>"+selectedService.nom+"</span></div>" +' +
    '    "<div class=\\"recap-row\\"><span class=\\"recap-label\\">Date</span><span>"+formatDate(selectedDate)+"</span></div>" +' +
    '    "<div class=\\"recap-row\\"><span class=\\"recap-label\\">Heure</span><span>"+selectedHeure+"</span></div>" +' +
    '    "<div class=\\"recap-row\\"><span class=\\"recap-label\\">Durée</span><span>"+selectedService.duree+" min</span></div>" +' +
    '    "<div class=\\"recap-row\\"><span class=\\"recap-label\\">Client</span><span>"+nom+"</span></div>" +' +
    '    "<div class=\\"recap-row\\"><span class=\\"recap-label\\">Total</span><span>"+selectedService.prix+" €</span></div>";' +
    '  show("etape4"); setStep(4);' +
    '}' +

    'function confirmerRDV(){' +
    '  var btn = document.getElementById("btnConfirm");' +
    '  btn.disabled = true; btn.textContent = "⏳ Confirmation...";' +
    '  var nom=document.getElementById("nom").value.trim();' +
    '  var tel=document.getElementById("telephone").value.trim();' +
    '  var email=document.getElementById("email").value.trim();' +
    '  var params = "page=confirmer&nom="+encodeURIComponent(nom)+"&telephone="+encodeURIComponent(tel)+"&email="+encodeURIComponent(email)+"&date="+selectedDate+"&heure="+selectedHeure+"&service="+encodeURIComponent(selectedService.nom)+"&prix="+selectedService.prix+"&duree="+selectedService.duree;' +
    '  window.location.href = SCRIPT_URL + "?" + params;' +
    '}' +

    'function loadCreneaux(){' +
    '  selectedDate = document.getElementById("dateInput").value;' +
    '  if(!selectedDate) return;' +
    '  selectedHeure = null;' +
    '  var zone = document.getElementById("creneauxZone");' +
    '  zone.innerHTML = "<div class=\\"loading\\">⏳ Chargement des créneaux...</div>";' +
    '  fetch(SCRIPT_URL+"?page=creneaux&date="+selectedDate+"&duree="+(selectedService?selectedService.duree:30))' +
    '  .then(function(r){return r.json();})' +
    '  .then(function(d){' +
    '    if(!d.creneaux||d.creneaux.length===0){zone.innerHTML="<div class=\\"no-creneaux\\">😔 Aucun créneau disponible ce jour<br><small>Essayez une autre date</small></div>";return;}' +
    '    zone.innerHTML="<div class=\\"creneaux\\">"+d.creneaux.map(function(h){return "<div class=\\"creneau\\" onclick=\\"selectHeure(this,\'"+h+"\')\\ ">"+h+"</div>";}).join("")+"</div>";' +
    '    zone.innerHTML += "<button class=\\"btn btn-primary\\" id=\\"btn2\\" onclick=\\"goEtape3()\\" disabled style=\\"margin-top:16px\\">Continuer →</button>";' +
    '  }).catch(function(){zone.innerHTML="<div class=\\"no-creneaux\\">❌ Erreur — Réessayez</div>";});' +
    '}' +

    'function selectHeure(el, heure){' +
    '  selectedHeure = heure;' +
    '  document.querySelectorAll(".creneau").forEach(function(c){c.classList.remove("selected")});' +
    '  el.classList.add("selected");' +
    '  var btn2 = document.getElementById("btn2");' +
    '  if(btn2) btn2.disabled = false;' +
    '}' +

    'function show(id){' +
    '  ["etape1","etape2","etape3","etape4"].forEach(function(e){document.getElementById(e).style.display="none"});' +
    '  document.getElementById(id).style.display="block";' +
    '}' +

    'function setStep(n){' +
    '  for(var i=1;i<=4;i++){' +
    '    var s=document.getElementById("s"+i);' +
    '    s.className="step"+(i===n?" active":i<n?" done":"");' +
    '  }' +
    '}' +

    'function formatDate(d){' +
    '  var p=d.split("-");' +
    '  var jours=["Dimanche","Lundi","Mardi","Mercredi","Jeudi","Vendredi","Samedi"];' +
    '  var mois=["Jan","Fév","Mar","Avr","Mai","Jun","Jul","Aoû","Sep","Oct","Nov","Déc"];' +
    '  var dt=new Date(d);' +
    '  return jours[dt.getDay()]+" "+p[2]+" "+mois[parseInt(p[1])-1]+" "+p[0];' +
    '}' +
    '</script></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle(CONFIG.NOM_ETABLISSEMENT)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getTomorrow() {
  var d = new Date(); d.setDate(d.getDate()+1);
  return d.toISOString().split("T")[0];
}
function getMaxDate() {
  var d = new Date(); d.setDate(d.getDate()+60);
  return d.toISOString().split("T")[0];
}

// ════════════════════════════════════════
// ── PAGE CONFIRMATION ──
// ════════════════════════════════════════
function getConfirmHTML(data, result) {
  var url = ScriptApp.getService().getUrl();
  return '<!DOCTYPE html><html><head>' +
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<meta charset="UTF-8"><title>RDV Confirmé</title>' +
    '<style>' +
    '*{box-sizing:border-box;margin:0;padding:0}' +
    'body{font-family:-apple-system,sans-serif;background:#0F0F1A;color:#fff;min-height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:24px;text-align:center}' +
    '.check{font-size:72px;margin-bottom:16px;animation:pop 0.5s ease}' +
    '@keyframes pop{0%{transform:scale(0)}100%{transform:scale(1)}}' +
    '.titre{font-size:24px;font-weight:800;color:#10B981;margin-bottom:6px}' +
    '.sous{font-size:14px;color:#888;margin-bottom:24px}' +
    '.card{background:#161622;border:1.5px solid #10B98133;border-radius:16px;padding:20px;width:100%;max-width:360px;margin-bottom:24px;text-align:left}' +
    '.row{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px solid #21213A;font-size:14px}' +
    '.row:last-child{border-bottom:none;font-weight:700;color:'+CONFIG.COULEUR+';font-size:16px}' +
    '.label{color:#888}' +
    '.ref{font-size:11px;color:#444;margin-bottom:20px}' +
    '.btn{display:block;width:100%;max-width:360px;padding:16px;border:none;border-radius:12px;font-size:15px;font-weight:700;cursor:pointer;text-decoration:none;margin-bottom:10px}' +
    '.btn-primary{background:'+CONFIG.COULEUR+';color:#fff}' +
    '.btn-secondary{background:#21213A;color:#888}' +
    '</style></head><body>' +
    '<div class="check">✅</div>' +
    '<div class="titre">RDV Confirmé !</div>' +
    '<div class="sous">'+(data.email ? 'Un email de confirmation a été envoyé' : 'Votre réservation est enregistrée')+'</div>' +
    '<div class="card">' +
    '<div class="row"><span class="label">Service</span><span>'+data.service+'</span></div>' +
    '<div class="row"><span class="label">Date</span><span>'+data.date+'</span></div>' +
    '<div class="row"><span class="label">Heure</span><span>'+data.heure+'</span></div>' +
    '<div class="row"><span class="label">Client</span><span>'+data.nom+'</span></div>' +
    '<div class="row"><span class="label">À payer</span><span>'+data.prix+' €</span></div>' +
    '</div>' +
    '<div class="ref">Réf : '+(result.id||"—")+'</div>' +
    '<a href="'+url+'" class="btn btn-primary">➕ Nouveau RDV</a>' +
    '<a href="tel:'+CONFIG.TELEPHONE+'" class="btn btn-secondary">📞 Appeler</a>' +
    '</body></html>';
}

// ════════════════════════════════════════
// ── PAGE ADMIN ──
// ════════════════════════════════════════
function showAdmin(e) {
  var url = ScriptApp.getService().getUrl();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName("RDV");
  var rdvs = [];
  if (ws && ws.getLastRow() > 1) {
    var vals = ws.getRange(2,1,ws.getLastRow()-1,10).getValues();
    // Trier par date décroissante
    vals.sort(function(a,b){ return b[1]>a[1]?1:-1; });
    rdvs = vals.slice(0, 50); // 50 derniers
  }

  var rdvHTML = rdvs.length === 0 ? '<div class="empty">Aucun RDV pour le moment</div>' :
    rdvs.map(function(r) {
      var statut = r[9];
      var color = statut==="✅ Confirmé" ? "#10B981" : statut==="❌ Annulé" ? "#EF4444" : "#F59E0B";
      return '<div class="rdv-card">' +
        '<div class="rdv-head">' +
        '<span class="rdv-date">'+r[1]+' à '+r[2]+'</span>' +
        '<span class="rdv-statut" style="color:'+color+'">'+statut+'</span>' +
        '</div>' +
        '<div class="rdv-body">' +
        '<div class="rdv-client">👤 '+r[3]+' · 📞 '+r[4]+'</div>' +
        '<div class="rdv-service">✂️ '+r[6]+' · 💰 '+r[7]+' €</div>' +
        '</div>' +
        '</div>';
    }).join("");

  // Stats rapides
  var total = rdvs.length;
  var ca = rdvs.reduce(function(s,r){ return s+(parseFloat(r[7])||0); }, 0);
  var enCours = rdvs.filter(function(r){ return r[9]==="✅ Confirmé"; }).length;

  var html = '<!DOCTYPE html><html><head>' +
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<meta charset="UTF-8"><title>Admin — '+CONFIG.NOM_ETABLISSEMENT+'</title>' +
    '<style>' +
    '*{box-sizing:border-box;margin:0;padding:0}' +
    'body{font-family:-apple-system,sans-serif;background:#0F0F1A;color:#fff}' +
    '.header{background:'+CONFIG.COULEUR+';padding:20px 16px;display:flex;align-items:center;justify-content:space-between}' +
    '.header h1{font-size:16px;font-weight:700}' +
    '.header a{color:rgba(255,255,255,0.8);font-size:13px;text-decoration:none}' +
    '.stats{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px;padding:16px}' +
    '.stat{background:#161622;border-radius:12px;padding:14px;text-align:center}' +
    '.stat-val{font-size:20px;font-weight:800;color:'+CONFIG.COULEUR+'}' +
    '.stat-lbl{font-size:10px;color:#888;margin-top:3px}' +
    '.section{padding:0 16px;margin-bottom:12px}' +
    '.section-title{font-size:11px;font-weight:700;color:'+CONFIG.COULEUR+';text-transform:uppercase;letter-spacing:1px;margin-bottom:10px}' +
    '.rdv-card{background:#161622;border-radius:10px;padding:12px;margin-bottom:8px;border-left:3px solid '+CONFIG.COULEUR+'}' +
    '.rdv-head{display:flex;justify-content:space-between;margin-bottom:6px}' +
    '.rdv-date{font-size:13px;font-weight:600}' +
    '.rdv-statut{font-size:12px;font-weight:600}' +
    '.rdv-client{font-size:12px;color:#aaa;margin-bottom:3px}' +
    '.rdv-service{font-size:12px;color:#888}' +
    '.empty{text-align:center;color:#888;padding:32px;font-size:14px}' +
    '.btn{display:block;width:calc(100%-32px);margin:0 16px 16px;padding:14px;background:'+CONFIG.COULEUR+';color:#fff;border:none;border-radius:10px;font-size:15px;font-weight:700;text-decoration:none;text-align:center}' +
    '.safe{height:32px}' +
    '</style></head><body>' +
    '<div class="header"><h1>⚙️ '+CONFIG.NOM_ETABLISSEMENT+'</h1><a href="'+url+'">← Retour</a></div>' +
    '<div class="stats">' +
    '<div class="stat"><div class="stat-val">'+total+'</div><div class="stat-lbl">Total RDV</div></div>' +
    '<div class="stat"><div class="stat-val">'+enCours+'</div><div class="stat-lbl">Confirmés</div></div>' +
    '<div class="stat"><div class="stat-val">'+ca.toFixed(0)+' €</div><div class="stat-lbl">CA total</div></div>' +
    '</div>' +
    '<div class="section">' +
    '<div class="section-title">📅 Derniers rendez-vous</div>' +
    rdvHTML +
    '</div>' +
    '<a href="'+url+'" class="btn">➕ Nouvelle réservation</a>' +
    '<div class="safe"></div>' +
    '</body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle("Admin — "+CONFIG.NOM_ETABLISSEMENT)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
