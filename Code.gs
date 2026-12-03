const REVIEW_SHEET_NAME = "Avis";
const TOKEN_SHEET_NAME = "Codes avis";
const REVIEW_PAGE_URL = "https://restorpc85.fr/avis.html";

// MENU RESTORPC85
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("RESTORPC85")
    .addItem("Générer un lien d'avis", "generateReviewLink")
    .addToUi();

  getTokenSheet_();
}

// FEUILLE DES TOKENS
function getTokenSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TOKEN_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(TOKEN_SHEET_NAME);
    sheet.appendRow([
      "Numéro de facture",
      "Token",
      "Statut",
      "Date de création",
      "Date d'utilisation"
    ]);
  }

  return sheet;
}

// GENERATION DU LIEN
function generateReviewLink() {
  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    "Générer un lien d'avis",
    "Saisis le numéro de facture :",
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const invoice = response.getResponseText().trim();

  if (!invoice) {
    ui.alert("Le numéro de facture est obligatoire.");
    return;
  }

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(15000);

    const sheet = getTokenSheet_();
    const lastRow = sheet.getLastRow();

    // Recherche d'un lien déjà créé pour cette facture
    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();

      for (const row of rows) {
        if (String(row[0]).trim() === invoice) {
          const link = REVIEW_PAGE_URL +
            "?token=" + encodeURIComponent(row[1]);

          ui.alert(
            "Lien déjà existant",
            "Statut : " + row[2] + "\n\n" + link,
            ui.ButtonSet.OK
          );

          return;
        }
      }
    }

    // Création d'un token unique
    const token = Utilities.getUuid();

    sheet.appendRow([
      invoice,
      token,
      "DISPONIBLE",
      new Date(),
      ""
    ]);

    const link = REVIEW_PAGE_URL +
      "?token=" + encodeURIComponent(token);

    ui.alert(
      "Lien d'avis créé !",
      "Facture : " + invoice + "\n\n" + link,
      ui.ButtonSet.OK
    );

  } catch (error) {
    ui.alert("Erreur : " + error.message);

  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// RECHERCHE D'UN TOKEN
function findTokenRow_(sheet, token) {
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return 0;

  const tokens = sheet.getRange(2, 2, lastRow - 1, 1).getValues();

  for (let i = 0; i < tokens.length; i++) {
    if (String(tokens[i][0]).trim() === token) {
      return i + 2;
    }
  }

  return 0;
}

// ENREGISTREMENT D'UN AVIS
function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(15000);

    const data = e.parameter || {};

    // Protection anti-robots
    if (data.website) {
      return ContentService.createTextOutput("OK");
    }

    const firstname = String(data.firstname || "").trim().slice(0, 30);
    const rating = Number(data.rating);
    const comment = String(data.comment || "").slice(0, 2000);
    const token = String(data.token || "").trim();

    if (!firstname) {
      return ContentService.createTextOutput("Erreur prénom");
    }

    if (!Number.isInteger(rating) || rating < 1 || rating > 5) {
      return ContentService.createTextOutput("Erreur note");
    }

    const tokenSheet = getTokenSheet_();
    const tokenRow = findTokenRow_(tokenSheet, token);

    if (!tokenRow) {
      return ContentService.createTextOutput("Token invalide");
    }

    const status = tokenSheet.getRange(tokenRow, 3).getValue();

    if (status !== "DISPONIBLE") {
      return ContentService.createTextOutput("Avis déjà envoyé");
    }

    const reviewSheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheets()[0];

    // Enregistrement : A Date, B Prénom, C Note,
    // D Commentaire, E ancienne colonne, F Code facture
    reviewSheet.appendRow([
      new Date(),
      firstname,
      rating,
      comment,
      "",
      token
    ]);

    // Le token devient inutilisable
    tokenSheet.getRange(tokenRow, 3).setValue("UTILISE");
    tokenSheet.getRange(tokenRow, 5).setValue(new Date());

    return ContentService.createTextOutput("OK");

  } catch (error) {
    console.error(error);
    return ContentService.createTextOutput("Erreur serveur");

  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// VERIFICATION DU TOKEN ET AFFICHAGE DES AVIS
function doGet(e) {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheets()[0];

  const params = e && e.parameter ? e.parameter : {};
  const callback = params.callback || "";

  // Vérification du token
  if (params.action === "checkToken") {
    const token = String(params.token || "").trim();
    const tokenSheet = getTokenSheet_();
    const tokenRow = findTokenRow_(tokenSheet, token);

    let allowed = false;

    if (tokenRow) {
      allowed =
        tokenSheet.getRange(tokenRow, 3).getValue() === "DISPONIBLE";
    }

    const result = JSON.stringify({ allowed: allowed });

    if (/^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(callback)) {
      return ContentService
        .createTextOutput(callback + "(" + result + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    return ContentService
      .createTextOutput(result)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Récupération des cinq derniers avis
  const values = sheet.getDataRange().getValues();

  const firstRow = values[0] || [];
  const firstCell = String(firstRow[0] || "").toLowerCase();

  const hasHeader = firstCell.includes("date") ||
                    firstCell.includes("horodatage");

  const rows = values
    .slice(hasHeader ? 1 : 0)
    .filter(row => {
      const rating = Number(row[2]);
      return Number.isInteger(rating) && rating >= 1 && rating <= 5;
    })
    .slice(-5)
    .reverse();

  const reviews = rows.map(row => ({
    firstname: String(row[1] || "Anonyme"),
    rating: Number(row[2]),
    comment: String(row[3] || "")
  }));

  const result = JSON.stringify({ reviews });

  if (/^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(callback)) {
    return ContentService
      .createTextOutput(callback + "(" + result + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(result)
    .setMimeType(ContentService.MimeType.JSON);
}
