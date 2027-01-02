


// Preview images: 15 MB maximum per image.
const MAX_IMAGE_SIZE = 15 * 1024 * 1024;
// Base64 transfer through google.script.run adds about 33% overhead.
// Keep Telegram auto-upload below 30 MB to avoid request-size failures.
const MAX_ORIGINAL_FILE_SIZE = 30 * 1024 * 1024;
// Larger originals can be uploaded directly in Google Drive, then registered by file ID.
const MAX_DRIVE_ORIGINAL_FILE_SIZE = 100 * 1024 * 1024;

const HEADERS = [
  "ID", "Category", "Section", "Name", "Price",
  "Description", "Image1", "Image2", "Image3",
  "Image4", "Image5", "Image6", "Image7",
  "DownloadURL", "CreatedAt",
  "OriginalFileName", "OriginalFileType",
  "OriginalFileDriveId", "TelegramFileId",
  "TelegramMessageId", "OriginalFileSHA256"
];

const UPLOAD_REGISTRY_HEADERS = [
  "SHA256", "FileName", "DriveFileId", "TelegramFileId",
  "TelegramMessageId", "Status", "CreatedAt"
];

const DEFAULT_CATEGORIES = ["Beads", "Chain", "Multi"];
const DEFAULT_SUBCATEGORIES = ["Nack", "Choli", "Top", "Daman"];

const ORDER_HEADERS = [
  "OrderID", "DesignID", "DesignName", "Amount",
  "PaymentStatus", "CreatedAt", "CustomerEmail", "PaymentConfirmedAt"
];

// --------------------------------------------------
// BASIC HELPERS
// --------------------------------------------------

function getSpreadsheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Google Sheet connect nahi hai.");
  return ss;
}

function getSheet_(name) {
  const sheet = getSpreadsheet_().getSheetByName(name);
  if (!sheet) throw new Error(name + " naam ki sheet nahi mili.");
  return sheet;
}

function normalizeName_(value) {
  return String(value || "").trim().replace(/\s+/g, " ");
}

function getHeaderMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return {};

  const headers = sheet.getRange(1, 1, 1, lastCol)
    .getDisplayValues()[0];

  const map = {};
  headers.forEach((header, index) => {
    const name = String(header || "").trim();
    if (name) map[name] = index + 1;
  });

  return map;
}

// Purane data ko delete kiye bina naye columns add karta hai.
function ensureHeaders_(sheet, requiredHeaders) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, requiredHeaders.length)
      .setValues([requiredHeaders]);
    return;
  }

  const existing = getHeaderMap_(sheet);
  const missing = requiredHeaders.filter(name => !existing[name]);

  if (missing.length) {
    const startCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, startCol, 1, missing.length)
      .setValues([missing]);
  }
}

// --------------------------------------------------
// STORE SETUP
// --------------------------------------------------

function setupStore() {
  const ss = getSpreadsheet_();

  let designs = ss.getSheetByName("Designs");
  if (!designs) designs = ss.insertSheet("Designs");
  ensureHeaders_(designs, HEADERS);

  let settings = ss.getSheetByName("Settings");
  if (!settings) {
    settings = ss.insertSheet("Settings");
    settings.appendRow(["Setting", "Value"]);
  }

  let categories = ss.getSheetByName("Categories");
  const newCategorySheet = !categories;

  if (!categories) {
    categories = ss.insertSheet("Categories");
    categories.appendRow(["Category"]);
  }

  if (newCategorySheet || categories.getLastRow() < 2) {
    DEFAULT_CATEGORIES.forEach(name => categories.appendRow([name]));
  }

  let subcategories = ss.getSheetByName("Subcategories");
  const newSubcategorySheet = !subcategories;

  if (!subcategories) {
    subcategories = ss.insertSheet("Subcategories");
    subcategories.appendRow(["Category", "Subcategory"]);
  }

  if (newSubcategorySheet) {
    const categoryNames = getCategoryNamesFromSheet_();
    categoryNames.forEach(category => {
      DEFAULT_SUBCATEGORIES.forEach(subcategory => {
        subcategories.appendRow([category, subcategory]);
      });
    });
  }

  let orders = ss.getSheetByName("Orders");
  if (!orders) orders = ss.insertSheet("Orders");
  ensureHeaders_(orders, ORDER_HEADERS);

  ensureUploadRegistry_();

  return "Setup completed";
}

function ensureStore_() {
  setupStore();
}

// --------------------------------------------------
// ADMIN PIN
// --------------------------------------------------

function verifyPin_(pin) {
  const expected = PropertiesService
    .getScriptProperties()
    .getProperty("DG_ADMIN_PIN");

  if (!expected) {
    throw new Error("Admin PIN Script Properties mein set nahi hai.");
  }

  if (String(pin || "") !== expected) {
    throw new Error("Invalid Admin PIN.");
  }

  return true;
}

function checkAdminPin(pin) {
  return verifyPin_(pin);
}

// --------------------------------------------------
// CATEGORY MANAGEMENT
// --------------------------------------------------

function getCategoryNamesFromSheet_() {
  const sheet = getSpreadsheet_().getSheetByName("Categories");
  if (!sheet || sheet.getLastRow() < 2) return [];

  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
    .getDisplayValues()
    .flat()
    .map(normalizeName_)
    .filter(Boolean);
}

function getAdminCategories(pin) {
  verifyPin_(pin);
  ensureStore_();
  return getCategoryNamesFromSheet_();
}

function getCategories() {
  ensureStore_();

  // Public menu mein sirf wahi categories dikhayein jisme kam-se-kam ek design upload hai.
  const values = getCategoryNamesFromSheet_();
  const designs = getDesigns();
  const activeDesignCategories = new Set(designs
    .map(item => normalizeName_(item.Category).toLowerCase())
    .filter(Boolean));
  const result = [];
  const seen = new Set();

  values.forEach(value => {
    const key = value.toLowerCase();
    if (value && activeDesignCategories.has(key) && !seen.has(key)) {
      seen.add(key);
      result.push(value);
    }
  });

  return result;
}

function findCategoryRow_(name) {
  const sheet = getSheet_("Categories");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  const values = sheet.getRange(2, 1, lastRow - 1, 1)
    .getDisplayValues()
    .flat();

  const index = values.findIndex(value =>
    normalizeName_(value).toLowerCase() ===
    normalizeName_(name).toLowerCase()
  );

  return index < 0 ? -1 : index + 2;
}

function addCategory(pin, categoryName) {
  verifyPin_(pin);
  ensureStore_();

  const name = normalizeName_(categoryName);

  if (!name) throw new Error("Category ka naam likhiye.");
  if (name.length > 40) {
    throw new Error("Category ka naam 40 characters se chhota rakhein.");
  }

  if (findCategoryRow_(name) !== -1) {
    throw new Error("Ye category pehle se maujood hai.");
  }

  getSheet_("Categories").appendRow([name]);

  DEFAULT_SUBCATEGORIES.forEach(subcategory => {
    getSheet_("Subcategories").appendRow([name, subcategory]);
  });

  return name + " category successfully add ho gayi.";
}

function deleteCategory(pin, categoryName) {
  verifyPin_(pin);
  ensureStore_();

  const name = normalizeName_(categoryName);
  if (!name) throw new Error("Category select kijiye.");

  const designs = getSheet_("Designs");
  const headers = getHeaderMap_(designs);

  if (designs.getLastRow() >= 2 && headers.Category) {
    const values = designs.getRange(
      2, headers.Category, designs.getLastRow() - 1, 1
    ).getDisplayValues().flat();

    if (values.some(value =>
      normalizeName_(value).toLowerCase() === name.toLowerCase()
    )) {
      throw new Error(
        "Is category mein purane designs hain. Pehle un designs ko move ya delete kijiye."
      );
    }
  }

  const row = findCategoryRow_(name);
  if (row === -1) throw new Error("Category nahi mili.");

  getSheet_("Categories").deleteRow(row);

  const subSheet = getSheet_("Subcategories");

  if (subSheet.getLastRow() >= 2) {
    const rows = subSheet.getRange(
      2, 1, subSheet.getLastRow() - 1, 2
    ).getDisplayValues();

    for (let i = rows.length - 1; i >= 0; i--) {
      if (normalizeName_(rows[i][0]).toLowerCase() === name.toLowerCase()) {
        subSheet.deleteRow(i + 2);
      }
    }
  }

  return name + " category delete ho gayi.";
}

// --------------------------------------------------
// SUBCATEGORY MANAGEMENT
// --------------------------------------------------

function findSubcategoryRow_(category, subcategory) {
  const sheet = getSheet_("Subcategories");
  if (sheet.getLastRow() < 2) return -1;

  const rows = sheet.getRange(
    2, 1, sheet.getLastRow() - 1, 2
  ).getDisplayValues();

  const index = rows.findIndex(row =>
    normalizeName_(row[0]).toLowerCase() ===
      normalizeName_(category).toLowerCase() &&
    normalizeName_(row[1]).toLowerCase() ===
      normalizeName_(subcategory).toLowerCase()
  );

  return index < 0 ? -1 : index + 2;
}

function getSubcategories(categoryName) {
  ensureStore_();

  const category = normalizeName_(categoryName);
  if (!category) return [];

  const sheet = getSheet_("Subcategories");
  if (sheet.getLastRow() < 2) return [];

  const rows = sheet.getRange(
    2, 1, sheet.getLastRow() - 1, 2
  ).getDisplayValues();
  const designs = getDesigns();
  const activeSections = new Set(designs
    .filter(item => normalizeName_(item.Category).toLowerCase() === category.toLowerCase())
    .map(item => normalizeName_(item.Section).toLowerCase())
    .filter(Boolean));

  const result = [];
  const seen = new Set();

  rows.forEach(row => {
    if (normalizeName_(row[0]).toLowerCase() === category.toLowerCase()) {
      const name = normalizeName_(row[1]);
      const key = name.toLowerCase();

      if (name && activeSections.has(key) && !seen.has(key)) {
        seen.add(key);
        result.push(name);
      }
    }
  });

  return result;
}

function addSubcategory(pin, categoryName, subcategoryName) {
  verifyPin_(pin);
  ensureStore_();

  const category = normalizeName_(categoryName);
  const subcategory = normalizeName_(subcategoryName);

  if (!category || findCategoryRow_(category) === -1) {
    throw new Error("Pehle valid Main Category select kijiye.");
  }

  if (!subcategory) throw new Error("Subcategory ka naam likhiye.");

  if (subcategory.length > 40) {
    throw new Error("Subcategory ka naam 40 characters se chhota rakhein.");
  }

  if (findSubcategoryRow_(category, subcategory) !== -1) {
    throw new Error("Ye subcategory is category mein pehle se hai.");
  }

  getSheet_("Subcategories").appendRow([category, subcategory]);

  return subcategory + " successfully add ho gayi.";
}

function deleteSubcategory(pin, categoryName, subcategoryName) {
  verifyPin_(pin);
  ensureStore_();

  const category = normalizeName_(categoryName);
  const subcategory = normalizeName_(subcategoryName);

  if (!category || !subcategory) {
    throw new Error("Category aur Subcategory select kijiye.");
  }

  const designs = getSheet_("Designs");
  const headers = getHeaderMap_(designs);

  if (designs.getLastRow() >= 2 && headers.Category && headers.Section) {
    const rows = designs.getRange(
      2, 1, designs.getLastRow() - 1, designs.getLastColumn()
    ).getDisplayValues();

    const used = rows.some(row =>
      normalizeName_(row[headers.Category - 1]).toLowerCase() ===
        category.toLowerCase() &&
      normalizeName_(row[headers.Section - 1]).toLowerCase() ===
        subcategory.toLowerCase()
    );

    if (used) {
      throw new Error(
        "Is subcategory mein purane designs hain. Pehle un designs ka placement badaliye ya unhe delete kijiye."
      );
    }
  }

  const row = findSubcategoryRow_(category, subcategory);
  if (row === -1) throw new Error("Subcategory nahi mili.");

  getSheet_("Subcategories").deleteRow(row);

  return subcategory + " successfully delete ho gayi.";
}

// --------------------------------------------------
// PUBLIC DESIGN DATA
// --------------------------------------------------

function getDesigns() {
  ensureStore_();

  const sheet = getSheet_("Designs");
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow < 2 || lastCol < 1) return [];

  const data = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = data.shift().map(h => String(h).trim());

  const privateFields = [
    "DownloadURL",
    "OriginalFileName",
    "OriginalFileType",
    "OriginalFileDriveId",
    "TelegramFileId",
    "TelegramMessageId"
  ];

  return data
    .filter(row => row.some(cell => String(cell).trim() !== ""))
    .map(row => {
      const item = {};

      headers.forEach((header, index) => {
        if (header && privateFields.indexOf(header) === -1) {
          item[header] = row[index] || "";
        }
      });

      return item;
    });
}

function getPublicSettings() {
  ensureStore_();

  const settings = {};
  const sheet = getSpreadsheet_().getSheetByName("Settings");

  if (!sheet || sheet.getLastRow() < 2) return settings;

  const rows = sheet.getDataRange().getDisplayValues();

  rows.slice(1).forEach(row => {
    const key = String(row[0] || "").trim();
    const value = String(row[1] || "").trim();

    if (key) settings[key] = value;
  });

  return settings;
}

// --------------------------------------------------
// ORIGINAL FILE DUPLICATE PROTECTION (SHA-256)
// --------------------------------------------------
function ensureUploadRegistry_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName("UploadRegistry");
  if (!sheet) sheet = ss.insertSheet("UploadRegistry");
  ensureHeaders_(sheet, UPLOAD_REGISTRY_HEADERS);
  return sheet;
}

function sha256Hex_(bytes) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  return digest.map(function(b) {
    const value = (b + 256) % 256;
    return (value < 16 ? "0" : "") + value.toString(16);
  }).join("");
}

function findOriginalDuplicate_(hash) {
  const registry = ensureUploadRegistry_();
  const rMap = getHeaderMap_(registry);
  if (registry.getLastRow() > 1) {
    const rows = registry.getRange(2, 1, registry.getLastRow() - 1, registry.getLastColumn()).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][rMap.SHA256 - 1] || "") === hash) {
        return {
          fileName: String(rows[i][rMap.FileName - 1] || ""),
          driveFileId: String(rows[i][rMap.DriveFileId - 1] || ""),
          telegramFileId: String(rows[i][rMap.TelegramFileId - 1] || ""),
          telegramMessageId: String(rows[i][rMap.TelegramMessageId - 1] || ""),
          status: String(rows[i][rMap.Status - 1] || "REGISTERED")
        };
      }
    }
  }

  // Backward compatibility: pehle se saved designs ke Drive originals ko bhi check karein.
  const designs = getSpreadsheet_().getSheetByName("Designs");
  if (designs && designs.getLastRow() > 1) {
    ensureHeaders_(designs, HEADERS);
    const dMap = getHeaderMap_(designs);
    const rows = designs.getRange(2, 1, designs.getLastRow() - 1, designs.getLastColumn()).getValues();
    for (let i = 0; i < rows.length; i++) {
      let oldHash = String(rows[i][dMap.OriginalFileSHA256 - 1] || "");
      const driveId = String(rows[i][dMap.OriginalFileDriveId - 1] || "");
      if (!oldHash && driveId) {
        try {
          oldHash = sha256Hex_(DriveApp.getFileById(driveId).getBlob().getBytes());
          designs.getRange(i + 2, dMap.OriginalFileSHA256).setValue(oldHash);
        } catch (e) {
          // Missing/inaccessible legacy file ko skip karein.
        }
      }
      if (oldHash && oldHash === hash) {
        const name = String(rows[i][dMap.OriginalFileName - 1] || "Already uploaded file");
        const telegramId = String(rows[i][dMap.TelegramFileId - 1] || "");
        const messageId = String(rows[i][dMap.TelegramMessageId - 1] || "");
        const regRow = new Array(registry.getLastColumn()).fill("");
        regRow[rMap.SHA256 - 1] = hash;
        regRow[rMap.FileName - 1] = name;
        regRow[rMap.DriveFileId - 1] = driveId;
        regRow[rMap.TelegramFileId - 1] = telegramId;
        regRow[rMap.TelegramMessageId - 1] = messageId;
        regRow[rMap.Status - 1] = "EXISTING_DESIGN";
        regRow[rMap.CreatedAt - 1] = new Date();
        registry.appendRow(regRow);
        return {fileName:name, driveFileId:driveId, telegramFileId:telegramId, telegramMessageId:messageId, status:"EXISTING_DESIGN"};
      }
    }
  }
  return null;
}

function addUploadRegistryRecord_(hash, fileName, driveId, telegramFileId, telegramMessageId, status) {
  const sheet = ensureUploadRegistry_();
  const map = getHeaderMap_(sheet);
  const row = new Array(sheet.getLastColumn()).fill("");
  row[map.SHA256 - 1] = hash;
  row[map.FileName - 1] = fileName;
  row[map.DriveFileId - 1] = driveId;
  row[map.TelegramFileId - 1] = telegramFileId || "";
  row[map.TelegramMessageId - 1] = telegramMessageId || "";
  row[map.Status - 1] = status;
  row[map.CreatedAt - 1] = new Date();
  sheet.appendRow(row);
}

function updateUploadRegistryStatus_(hash, telegramFileId, telegramMessageId, status) {
  const sheet = ensureUploadRegistry_();
  const map = getHeaderMap_(sheet);
  if (sheet.getLastRow() < 2) return;
  const values = sheet.getRange(2, map.SHA256, sheet.getLastRow() - 1, 1).getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    if (values[i][0] === hash) {
      if (telegramFileId) sheet.getRange(i + 2, map.TelegramFileId).setValue(telegramFileId);
      if (telegramMessageId) sheet.getRange(i + 2, map.TelegramMessageId).setValue(telegramMessageId);
      sheet.getRange(i + 2, map.Status).setValue(status);
      return;
    }
  }
}

// --------------------------------------------------
// PREVIEW IMAGE UPLOAD
// --------------------------------------------------

function uploadImage(pin, dataUrl, filename) {
  verifyPin_(pin);

  if (!dataUrl || typeof dataUrl !== "string") {
    throw new Error("Image select kijiye.");
  }

  const match = dataUrl.match(
    /^data:(image\/(?:jpeg|png|webp|gif));base64,(.+)$/i
  );

  if (!match) {
    throw new Error("Sirf JPG, PNG, WEBP ya GIF image upload karein.");
  }

  const bytes = Utilities.base64Decode(match[2]);

  if (bytes.length > MAX_IMAGE_SIZE) {
    throw new Error("Har preview image 15 MB ya usse chhoti honi chahiye.");
  }

  const blob = Utilities.newBlob(
    bytes,
    match[1],
    filename || "Design-Preview"
  );

  const file = DriveApp.createFile(blob);

  file.setSharing(
    DriveApp.Access.ANYONE_WITH_LINK,
    DriveApp.Permission.VIEW
  );

  return "https://drive.google.com/uc?export=view&id=" + file.getId();
}

// --------------------------------------------------
// ORIGINAL DST / DHE / DHP FILE UPLOAD
// Original file private Drive mein rahegi.
// --------------------------------------------------

function uploadOriginalFile(pin, dataUrl, filename) {
  verifyPin_(pin);

  if (!dataUrl || typeof dataUrl !== "string") throw new Error("Original embroidery file select kijiye.");
  filename = String(filename || "Embroidery-Design").trim();
  const extensionMatch = filename.match(/\.([a-z0-9]+)$/i);
  if (!extensionMatch) throw new Error("File extension missing hai.");
  const extension = extensionMatch[1].toLowerCase();
  if (["dst", "dhe", "dhp"].indexOf(extension) === -1) throw new Error("Sirf DST, DHE ya DHP file upload karein.");

  const match = dataUrl.match(/^data:([^;]+);base64,(.+)$/i);
  if (!match) throw new Error("Original file ka data sahi nahi hai.");
  const bytes = Utilities.base64Decode(match[2]);
  if (!bytes.length) throw new Error("Selected file khali hai.");
  if (bytes.length > MAX_ORIGINAL_FILE_SIZE) throw new Error("Automatic Telegram upload ke liye file 30 MB ya usse chhoti honi chahiye. 30 MB se badi aur 100 MB tak ki file ko Google Drive mein manually upload karke uska File ID register karein.");

  const hash = sha256Hex_(bytes);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let driveFile;
  let blob;
  try {
    const duplicate = findOriginalDuplicate_(hash);
    if (duplicate) {
      throw new Error("DUPLICATE_FILE: Ye file pehle se upload/registered hai. Naam: " + (duplicate.fileName || filename) + ". Status: " + duplicate.status + ". Dobara upload nahi ki gayi.");
    }
    blob = Utilities.newBlob(bytes, "application/octet-stream", filename);
    driveFile = DriveApp.createFile(blob);
    // Upload ke turant baad registry mein entry: retry ya interrupted save par duplicate nahi banega.
    addUploadRegistryRecord_(hash, filename, driveFile.getId(), "", "", "DRIVE_SAVED_TELEGRAM_PENDING");
  } finally {
    lock.releaseLock();
  }

  const properties = PropertiesService.getScriptProperties();
  const botToken = properties.getProperty("BOT_TOKEN");
  const chatId = properties.getProperty("TELEGRAM_CHAT_ID");
  if (!botToken || !chatId) {
    updateUploadRegistryStatus_(hash, "", "", "DRIVE_SAVED_TELEGRAM_FAILED");
    throw new Error("Telegram settings missing hain. File Google Drive mein save hai, lekin Telegram upload pending hai. Duplicate protection ke karan ise dobara upload nahi kiya jayega.");
  }

  try {
    const telegramResponse = UrlFetchApp.fetch("https://api.telegram.org/bot" + botToken + "/sendDocument", {
      method: "post",
      payload: {chat_id: chatId, document: blob, caption: "Desigen Gallery | " + filename},
      muteHttpExceptions: true
    });
    const telegramResult = JSON.parse(telegramResponse.getContentText());
    if (!telegramResult.ok || !telegramResult.result || !telegramResult.result.document) {
      throw new Error(telegramResult.description || "Unknown Telegram error");
    }
    const telegramFileId = telegramResult.result.document.file_id || "";
    const telegramMessageId = String(telegramResult.result.message_id || "");
    updateUploadRegistryStatus_(hash, telegramFileId, telegramMessageId, "UPLOADED");
    return {
      fileId: driveFile.getId(), fileName: driveFile.getName(), fileType: extension.toUpperCase(),
      telegramFileId: telegramFileId, telegramMessageId: telegramMessageId, sha256: hash,
      message: "Original file Google Drive aur Telegram private channel dono par upload ho gayi."
    };
  } catch (error) {
    updateUploadRegistryStatus_(hash, "", "", "DRIVE_SAVED_TELEGRAM_FAILED");
    throw new Error("Telegram upload complete nahi hua. File Google Drive mein save hai; duplicate protection ke karan ise dobara upload nahi kiya jayega. Details: " + error.message);
  }
}

// --------------------------------------------------
// REGISTER A LARGE ORIGINAL FILE ALREADY UPLOADED TO DRIVE
// Use this for originals larger than 30 MB and up to 100 MB.
// Upload the file manually to the private admin Google Drive first.
// --------------------------------------------------

function registerDriveOriginalFile(pin, driveFileId, filename) {
  verifyPin_(pin);
  driveFileId = String(driveFileId || "").trim();
  if (!driveFileId) throw new Error("Google Drive File ID paste kijiye.");
  const file = DriveApp.getFileById(driveFileId);
  const actualName = String(filename || file.getName()).trim();
  const extensionMatch = actualName.match(/\.([a-z0-9]+)$/i);
  if (!extensionMatch || ["dst", "dhe", "dhp"].indexOf(extensionMatch[1].toLowerCase()) === -1) throw new Error("Drive file sirf DST, DHE ya DHP format mein honi chahiye.");
  const size = file.getSize();
  if (!size || size > MAX_DRIVE_ORIGINAL_FILE_SIZE) throw new Error("Google Drive original file 100 MB se badi hai ya khali hai.");

  const hash = sha256Hex_(file.getBlob().getBytes());
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const duplicate = findOriginalDuplicate_(hash);
    if (duplicate) {
      throw new Error("DUPLICATE_FILE: Ye file pehle se upload/registered hai. Naam: " + (duplicate.fileName || actualName) + ". Dobara register nahi ki gayi.");
    }
    addUploadRegistryRecord_(hash, file.getName(), file.getId(), "", "", "MANUAL_DRIVE_REGISTERED");
  } finally {
    lock.releaseLock();
  }
  return {
    fileId: file.getId(), fileName: file.getName(), fileType: extensionMatch[1].toUpperCase(),
    telegramFileId: "", telegramMessageId: "", sizeBytes: size, sha256: hash,
    message: "Google Drive original file successfully register ho gayi. Yeh Telegram par nahi bheji gayi hai."
  };
}

// --------------------------------------------------
// SAVE DESIGN
// --------------------------------------------------

function saveDesign(pin, design) {
  verifyPin_(pin);

  if (!design) throw new Error("Design ki details nahi mili.");

  ensureStore_();

  const category = normalizeName_(design.Category);
  const section = normalizeName_(design.Section);

  if (!category || findCategoryRow_(category) === -1) {
    throw new Error("Valid Main Category select kijiye.");
  }

  if (!section || findSubcategoryRow_(category, section) === -1) {
    throw new Error("Is Main Category ki valid Subcategory select kijiye.");
  }

  const sheet = getSheet_("Designs");
  const headers = getHeaderMap_(sheet);

  const id = "DG-" + new Date().getTime();

  const values = {
    ID: id,
    Category: category,
    Section: section,
    Name: design.Name || "",
    Price: design.Price || "",
    Description: design.Description || "",
    DownloadURL: design.DownloadURL || "",
    CreatedAt: new Date(),
    OriginalFileName: design.OriginalFileName || "",
    OriginalFileType: design.OriginalFileType || "",
    OriginalFileDriveId: design.OriginalFileDriveId || "",
    TelegramFileId: design.TelegramFileId || "",
    TelegramMessageId: design.TelegramMessageId || "",
    OriginalFileSHA256: design.OriginalFileSHA256 || ""
  };

  for (let i = 1; i <= 7; i++) {
    values["Image" + i] = design["Image" + i] || "";
  }

  const row = new Array(sheet.getLastColumn()).fill("");

  Object.keys(values).forEach(key => {
    if (headers[key]) {
      row[headers[key] - 1] = values[key];
    }
  });

  sheet.appendRow(row);

  return {
    success: true,
    id: id,
    message: "Design successfully save ho gaya."
  };
}



// --------------------------------------------------
// COMPLETE SET UPLOAD (one catalogue item + one ZIP download)
// --------------------------------------------------
function saveCompleteSet(pin, payload) {
  verifyPin_(pin);
  ensureStore_();
  if (!payload) throw new Error('Set details nahi mile.');
  const name = normalizeName_(payload.name);
  const category = normalizeName_(payload.category);
  const placement = normalizeName_(payload.placement);
  const price = String(payload.price == null ? '' : payload.price).trim();
  const originals = Array.isArray(payload.originals) ? payload.originals : [];
  const images = Array.isArray(payload.images) ? payload.images : [];
  if (!name || !category || !price) throw new Error('Set Name, Category aur Price zaroori hain.');
  if (findCategoryRow_(category) === -1) throw new Error('Category valid nahi hai.');
  if (!originals.length) throw new Error('Kam se kam ek original DST/DHE/DHP file zaroor select karein.');
  if (placement && findSubcategoryRow_(category, placement) === -1) getSheet_('Subcategories').appendRow([category, placement]);

  const blobs = [];
  originals.forEach(function(item) {
    const id = String(item.driveId || '').trim();
    if (!id) throw new Error('Original file ka Drive ID missing hai.');
    const file = DriveApp.getFileById(id);
    const ext = String(file.getName()).split('.').pop().toLowerCase();
    if (['dst','dhe','dhp'].indexOf(ext) === -1) throw new Error('ZIP mein sirf DST, DHE, DHP original files ho sakti hain: ' + file.getName());
    blobs.push(file.getBlob().setName(file.getName()));
  });
  const safeName = name.replace(/[\\/:*?"<>|]/g, '_').substring(0, 90);
  const zipBlob = Utilities.zip(blobs, safeName + '-Complete-Set.zip');
  const zipFile = DriveApp.createFile(zipBlob);

  const design = {
    Category: category,
    Section: placement,
    Name: name,
    Price: price,
    Description: 'Complete Set' + (placement ? '\nPlacement: ' + placement : '') + (payload.description ? '\n' + String(payload.description) : ''),
    OriginalFileDriveId: zipFile.getId(),
    OriginalFileName: zipFile.getName(),
    OriginalFileType: 'ZIP',
    OriginalFileSHA256: '',
    TelegramFileId: '',
    TelegramMessageId: ''
  };
  for (let i = 1; i <= 7; i++) design['Image' + i] = images[i-1] || '';
  const result = saveDesign(pin, design);
  return {success:true, id:result.id, zipName:zipFile.getName(), originalCount:originals.length, imageCount:images.length, message:'Complete Set save ho gaya. ' + originals.length + ' original files ek ZIP mein hain.'};
}

// --------------------------------------------------
// CSV IMPORT
// --------------------------------------------------

function importCSV(pin, csvText) {
  verifyPin_(pin);

  if (!csvText) throw new Error("CSV file khali hai.");

  ensureStore_();

  const rows = Utilities.parseCsv(csvText);
  if (rows.length < 2) throw new Error("CSV mein data nahi hai.");

  const sheet = getSheet_("Designs");
  const headers = getHeaderMap_(sheet);
  const csvHeaders = rows[0].map(h => String(h).trim());

  const importedRows = rows.slice(1)
    .filter(row => row.some(cell => String(cell).trim() !== ""))
    .map(row => {
      const get = name => {
        const index = csvHeaders.indexOf(name);
        return index >= 0 ? row[index] || "" : "";
      };

      const category = normalizeName_(get("Category"));
      const section = normalizeName_(get("Section"));

      if (category && findCategoryRow_(category) === -1) {
        getSheet_("Categories").appendRow([category]);

        DEFAULT_SUBCATEGORIES.forEach(value => {
          getSheet_("Subcategories").appendRow([category, value]);
        });
      }

      if (category && section &&
          findSubcategoryRow_(category, section) === -1) {
        getSheet_("Subcategories").appendRow([category, section]);
      }

      const values = {
        ID: "DG-" + new Date().getTime() + "-" +
          Math.random().toString(36).slice(2, 6),
        Category: category,
        Section: section,
        Name: get("Name"),
        Price: get("Price"),
        Description: get("Description"),
        CreatedAt: new Date()
      };

      for (let i = 1; i <= 7; i++) {
        values["Image" + i] = get("Image" + i);
      }

      const output = new Array(sheet.getLastColumn()).fill("");

      Object.keys(values).forEach(key => {
        if (headers[key]) output[headers[key] - 1] = values[key];
      });

      return output;
    });

  if (importedRows.length === 0) {
    throw new Error("CSV mein import karne ke liye data nahi hai.");
  }

  sheet.getRange(
    sheet.getLastRow() + 1,
    1,
    importedRows.length,
    sheet.getLastColumn()
  ).setValues(importedRows);

  return importedRows.length + " designs imported successfully.";
}

// --------------------------------------------------
// HOME TRENDING - VERIFIED PURCHASE COUNTS
// --------------------------------------------------

function getTrendingDesigns() {
  ensureStore_();

  const orderSheet = getSheet_("Orders");
  if (orderSheet.getLastRow() < 2) return [];

  const orderData = orderSheet.getDataRange().getDisplayValues();
  const orderHeaders = orderData.shift().map(h => String(h).trim());
  const idIndex = orderHeaders.indexOf("DesignID");
  const statusIndex = orderHeaders.indexOf("PaymentStatus");

  if (idIndex < 0 || statusIndex < 0) return [];

  const counts = {};
  orderData.forEach(row => {
    const designId = String(row[idIndex] || "").trim();
    const status = String(row[statusIndex] || "").trim().toUpperCase();
    // Sirf server/admin se verified successful payments count honge.
    if (designId && status === "PAID") {
      counts[designId] = (counts[designId] || 0) + 1;
    }
  });

  if (!Object.keys(counts).length) return [];

  const designs = getDesigns();
  return designs
    .filter(item => counts[String(item.ID || "").trim()] > 0)
    .map(item => Object.assign({}, item, {
      PurchaseCount: counts[String(item.ID || "").trim()]
    }))
    .sort((a, b) => {
      const difference = Number(b.PurchaseCount || 0) - Number(a.PurchaseCount || 0);
      if (difference !== 0) return difference;
      return String(a.Name || "").localeCompare(String(b.Name || ""));
    })
    .slice(0, 5);
}

// --------------------------------------------------
// ORDER SYSTEM - PAYMENT ABHI CONNECT NAHI HAI
// --------------------------------------------------

function createPendingOrder(designId) {
  ensureStore_();

  designId = String(designId || "").trim();

  if (!designId) throw new Error("Design ID nahi mila.");

  const designs = getSheet_("Designs");
  const headers = getHeaderMap_(designs);

  if (designs.getLastRow() < 2) {
    throw new Error("Design available nahi hai.");
  }

  const rows = designs.getRange(
    2, 1, designs.getLastRow() - 1, designs.getLastColumn()
  ).getDisplayValues();

  const idColumn = headers.ID - 1;
  const nameColumn = headers.Name - 1;
  const priceColumn = headers.Price - 1;

  const design = rows.find(row =>
    String(row[idColumn]).trim() === designId
  );

  if (!design) throw new Error("Design nahi mila.");

  const orderId = "DG-ORDER-" + new Date().getTime();

  const orderSheet = getSheet_("Orders");

  orderSheet.appendRow([
    orderId,
    designId,
    design[nameColumn] || "",
    design[priceColumn] || "",
    "PENDING",
    new Date(),
    ""
  ]);

  return {
    success: false,
    orderId: orderId,
    designId: designId,
    amount: design[priceColumn] || "",
    paymentStatus: "PENDING",
    message:
      "Payment gateway abhi connect nahi hai. Account setup hone ke baad payment options activate honge."
  };
}

function getOrderStatus(orderId) {
  ensureStore_();

  orderId = String(orderId || "").trim();

  if (!orderId) throw new Error("Order ID nahi mila.");

  const sheet = getSheet_("Orders");

  if (sheet.getLastRow() < 2) {
    return {
      paymentStatus: "NOT_FOUND",
      downloadUnlocked: false
    };
  }

  const rows = sheet.getDataRange().getDisplayValues();
  const headers = rows.shift();

  const orderIndex = headers.indexOf("OrderID");
  const statusIndex = headers.indexOf("PaymentStatus");

  const order = rows.find(row =>
    String(row[orderIndex]).trim() === orderId
  );

  if (!order) {
    return {
      paymentStatus: "NOT_FOUND",
      downloadUnlocked: false
    };
  }

  // Jab tak payment gateway ka server-side verification nahi hota,
  // order PENDING hi rahega.
  return {
    orderId: orderId,
    paymentStatus: order[statusIndex] || "PENDING",
    downloadUnlocked: false,
    message: "Payment verification abhi activate nahi hui hai."
  };
}


// --------------------------------------------------
// ADMIN ORDER MANAGEMENT - MANUAL PAYMENT CONFIRMATION
// --------------------------------------------------

function getAdminOrders(pin) {
  verifyPin_(pin);
  ensureStore_();
  const sheet = getSheet_("Orders");
  if (sheet.getLastRow() < 2) return [];
  ensureHeaders_(sheet, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
  const values = sheet.getDataRange().getDisplayValues();
  const headers = values.shift().map(h => String(h).trim());
  const col = name => headers.indexOf(name);
  const at = {order:col("OrderID"), design:col("DesignID"), name:col("DesignName"), amount:col("Amount"), status:col("PaymentStatus"), created:col("CreatedAt"), email:col("CustomerEmail"), group:col("CartGroupID")};
  const grouped = {};
  values.forEach(row => {
    if (!row[at.order]) return;
    const key = at.group >= 0 && row[at.group] ? row[at.group] : row[at.order];
    if (!grouped[key]) grouped[key] = {orderId:key, groupId:key, designs:[], amount:0, paymentStatus:String(row[at.status] || "PENDING").toUpperCase(), createdAt:row[at.created] || "", customerEmail:row[at.email] || ""};
    const g = grouped[key];
    const amount = Number(String(row[at.amount] || "0").replace(/,/g,"")) || 0;
    g.designs.push({designId:row[at.design] || "", designName:row[at.name] || row[at.design] || "Design", amount:amount});
    g.amount += amount;
    if (g.paymentStatus !== String(row[at.status] || "PENDING").toUpperCase()) g.paymentStatus = "MIXED";
  });
  return Object.keys(grouped).map(key => {
    const g = grouped[key];
    g.count = g.designs.length;
    g.amount = g.amount.toFixed(2);
    g.designName = g.count === 1 ? g.designs[0].designName : g.count + " designs in cart";
    g.designId = g.designs.map(d => d.designId).join(", ");
    return g;
  }).reverse().slice(0,200);
}

function setCartGroupStatus_(pin, groupId, newStatus) {
  verifyPin_(pin); ensureStore_();
  groupId = String(groupId || "").trim();
  if (!groupId) throw new Error("Cart Order ID nahi mila.");
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sheet = getSheet_("Orders");
    ensureHeaders_(sheet, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
    const map = getHeaderMap_(sheet);
    if (sheet.getLastRow() < 2) throw new Error("Koi order available nahi hai.");
    const rows = sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getDisplayValues();
    const matches = [];
    rows.forEach((r,i) => {
      const id = String(r[map.OrderID-1] || "").trim();
      const group = map.CartGroupID && r[map.CartGroupID-1] ? String(r[map.CartGroupID-1]).trim() : id;
      if (group === groupId) matches.push({row:i+2,status:String(r[map.PaymentStatus-1] || "PENDING").toUpperCase()});
    });
    if (!matches.length) throw new Error("Cart order nahi mila.");
    const statuses = matches.map(x=>x.status);
    if (statuses.every(x=>x===newStatus)) return {success:true,already:true,message:"Poora cart pehle se "+newStatus+" hai."};
    if (statuses.some(x=>x!=="PENDING")) throw new Error("Group mein sabhi designs PENDING nahi hain. Koi status badla nahi gaya.");
    matches.forEach(x=>{
      sheet.getRange(x.row,map.PaymentStatus).setValue(newStatus);
      if (newStatus === "PAID" && map.PaymentConfirmedAt) sheet.getRange(x.row,map.PaymentConfirmedAt).setValue(new Date());
    });
    return {success:true,message:newStatus === "PAID" ? "Cart ke sabhi "+matches.length+" designs ek saath PAID mark ho gaye." : "Cart ke sabhi "+matches.length+" designs CANCELLED ho gaye."};
  } finally { lock.releaseLock(); }
}
function confirmCartGroupPayment(pin, groupId) { return setCartGroupStatus_(pin, groupId, "PAID"); }
function cancelAdminCartGroup(pin, groupId) { return setCartGroupStatus_(pin, groupId, "CANCELLED"); }

function confirmOrderPayment(pin, orderId) {
  verifyPin_(pin);
  ensureStore_();

  orderId = String(orderId || "").trim();
  if (!orderId) throw new Error("Order ID nahi mila.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_("Orders");
    const headerMap = getHeaderMap_(sheet);
    if (!headerMap.OrderID || !headerMap.PaymentStatus) {
      throw new Error("Orders sheet ke columns incomplete hain.");
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error("Koi order available nahi hai.");

    const ids = sheet.getRange(2, headerMap.OrderID, lastRow - 1, 1)
      .getDisplayValues().flat();
    const found = ids.findIndex(value => String(value).trim() === orderId);
    if (found < 0) throw new Error("Order nahi mila.");

    const rowNumber = found + 2;
    const statusCell = sheet.getRange(rowNumber, headerMap.PaymentStatus);
    const currentStatus = String(statusCell.getDisplayValue() || "PENDING").trim().toUpperCase();

    if (currentStatus === "PAID") {
      return { success: true, alreadyPaid: true, message: "Yeh order pehle se PAID hai." };
    }
    if (currentStatus !== "PENDING") {
      throw new Error("Sirf PENDING order ko PAID mark kar sakte hain. Current status: " + currentStatus);
    }

    statusCell.setValue("PAID");
    if (headerMap.PaymentConfirmedAt) {
      sheet.getRange(rowNumber, headerMap.PaymentConfirmedAt).setValue(new Date());
    }

    return { success: true, alreadyPaid: false, message: "Payment PAID mark ho gaya. Trending count update ho jayega." };
  } finally {
    lock.releaseLock();
  }
}

// --------------------------------------------------
// DOWNLOAD SECURITY PLACEHOLDER
// --------------------------------------------------

function getPurchasedFile() {
  // Is function se abhi koi original file deliver nahi hogi.
  // Payment gateway webhook aur secure order verification
  // connect hone ke baad hi download system activate hoga.

  return {
    success: false,
    downloadUnlocked: false,
    message: "Payment verification setup hone ke baad download activate hoga."
  };
}

// --------------------------------------------------
// WEBSITE PAGE ROUTING
// --------------------------------------------------

function doGet(e) {
  ensureStore_();

  const page = e && e.parameter ? e.parameter.page : "";

  if (page === "admin") {
    return HtmlService
      .createHtmlOutputFromFile("admin")
      .setTitle("Desigen Gallery Admin");
  }

  return HtmlService
    .createHtmlOutputFromFile("index")
    .setTitle("Desigen Gallery")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}



// ==================================================
// DESIGEN GALLERY - CUSTOMER EMAIL OTP + ACCOUNT
// Additive implementation. Existing designs and orders are preserved.
// ==================================================

const DG_CUSTOMER_HEADERS = ["Email", "DeviceID", "CreatedAt", "LastLoginAt", "FullName", "Mobile"]
const DG_ORDER_EXTRA_HEADERS = ["DeviceID", "DownloadedAt", "DownloadCount", "CartGroupID", "RazorpayOrderId", "RazorpayPaymentId", "RazorpaySignature"]
const DG_OTP_TTL_SECONDS = 600;
const DG_SESSION_TTL_SECONDS = 21600;

function dgGetCustomersSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName("Customers");
  if (!sheet) sheet = ss.insertSheet("Customers");
  ensureHeaders_(sheet, DG_CUSTOMER_HEADERS);
  return sheet;
}

function dgNormalizeEmail_(email) {
  const value = String(email || "").trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value) || value.length > 254) {
    throw new Error("Sahi Gmail address likhiye.");
  }
  return value;
}

function dgHash_(value) {
  return Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value),
    Utilities.Charset.UTF_8
  ).map(function (b) {
    const n = (b + 256) % 256;
    return (n < 16 ? "0" : "") + n.toString(16);
  }).join("");
}


function dgGetSessionsSheet_(){const ss=getSpreadsheet_();let sh=ss.getSheetByName("CustomerSessions");if(!sh)sh=ss.insertSheet("CustomerSessions");ensureHeaders_(sh,["TokenHash","Email","DeviceID","CreatedAt","LastSeenAt","ExpiresAt","Revoked"]);return sh;}
function dgCreatePersistentSession_(token,email,deviceId){const sh=dgGetSessionsSheet_(),m=getHeaderMap_(sh),now=new Date(),r=new Array(sh.getLastColumn()).fill("");r[m.TokenHash-1]=dgHash_(token);r[m.Email-1]=email;r[m.DeviceID-1]=deviceId;r[m.CreatedAt-1]=now;r[m.LastSeenAt-1]=now;r[m.ExpiresAt-1]=new Date(now.getTime()+365*86400000);r[m.Revoked-1]="FALSE";sh.appendRow(r);}
function dgGetRazorpayCredentials_(){const p=PropertiesService.getScriptProperties(),keyId=String(p.getProperty("RAZORPAY_KEY_ID")||"").trim(),keySecret=String(p.getProperty("RAZORPAY_KEY_SECRET")||"").trim();if(!keyId||!keySecret)throw Error("Razorpay keys missing: Script Properties mein RAZORPAY_KEY_ID aur RAZORPAY_KEY_SECRET set karein.");return{keyId:keyId,keySecret:keySecret};}
function dgRazorpayRequest_(method,path,payload){const k=dgGetRazorpayCredentials_(),o={method:String(method||"get").toLowerCase(),muteHttpExceptions:true,headers:{Authorization:"Basic "+Utilities.base64Encode(k.keyId+":"+k.keySecret)}};if(payload){o.contentType="application/json";o.payload=JSON.stringify(payload);}const r=UrlFetchApp.fetch("https://api.razorpay.com/v1/"+path,o),s=r.getResponseCode();let d={};try{d=JSON.parse(r.getContentText()||"{}");}catch(e){}if(s<200||s>=300)throw Error(d.error&&d.error.description?d.error.description:"Razorpay API error HTTP "+s);return d;}
function dgAmountToPaise_(v){const n=Number(String(v==null?"":v).replace(/,/g,"").replace(/[^0-9.\\-]/g,""));if(!Number.isFinite(n)||n<0)throw Error("Order amount valid nahi hai.");return Math.round(n*100);}

function sendCustomerOtp(email, deviceId) {
  email = dgNormalizeEmail_(email);
  deviceId = String(deviceId || "").trim();
  if (deviceId.length < 16 || deviceId.length > 200) {
    throw new Error("Browser device ID nahi mila. Page refresh karke phir try karein.");
  }

  const cache = CacheService.getScriptCache();
  const emailKey = dgHash_(email).slice(0, 32);
  const cooldownKey = "DG_OTP_COOLDOWN_" + emailKey;
  if (cache.get(cooldownKey)) {
    throw new Error("OTP abhi bheja gaya hai. Kripya 60 seconds baad dobara try karein.");
  }

  if (MailApp.getRemainingDailyQuota() < 1) {
    throw new Error("Aaj ki email sending limit poori ho gayi hai. Kal dobara try karein.");
  }

  const otp = String(Math.floor(100000 + Math.random() * 900000));
  const otpKey = "DG_OTP_" + emailKey;
  cache.put(otpKey, dgHash_(email + "|" + otp), DG_OTP_TTL_SECONDS);
  cache.put(cooldownKey, "1", 60);
  cache.remove("DG_OTP_TRIES_" + emailKey);

  try {
    MailApp.sendEmail({
      to: email,
      subject: "Your Desigen Gallery login code",
      body: "Your Desigen Gallery verification code is: " + otp +
        "\n\nThis code expires in 10 minutes. Do not share this code with anyone." +
        "\n\nIf you did not request this code, you can ignore this email."
    });
  } catch (error) {
    cache.remove(otpKey);
    cache.remove(cooldownKey);
    throw new Error("OTP email send nahi hua: " + error.message);
  }

  return { success: true, message: "OTP aapke Gmail par bhej diya gaya hai. Inbox aur Spam folder check karein." };
}

function verifyCustomerOtp(email, otp, deviceId) {
  email = dgNormalizeEmail_(email);
  otp = String(otp || "").trim();
  deviceId = String(deviceId || "").trim();
  if (!/^\d{6}$/.test(otp)) throw new Error("6 digit OTP sahi se enter karein.");
  if (deviceId.length < 16 || deviceId.length > 200) throw new Error("Device ID missing hai. Page refresh karke try karein.");

  const cache = CacheService.getScriptCache();
  const emailKey = dgHash_(email).slice(0, 32);
  const otpKey = "DG_OTP_" + emailKey;
  const triesKey = "DG_OTP_TRIES_" + emailKey;
  const savedHash = cache.get(otpKey);
  if (!savedHash) throw new Error("OTP expire ho gaya hai. Naya OTP mangwayein.");

  const tries = Number(cache.get(triesKey) || 0);
  if (tries >= 5) {
    cache.remove(otpKey);
    throw new Error("Bahut galat attempts hue. Naya OTP mangwayein.");
  }
  if (savedHash !== dgHash_(email + "|" + otp)) {
    cache.put(triesKey, String(tries + 1), DG_OTP_TTL_SECONDS);
    throw new Error("OTP galat hai. Dobara check karein.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = dgGetCustomersSheet_();
    const map = getHeaderMap_(sheet);
    const lastRow = sheet.getLastRow();
    let rowNumber = 0;
    if (lastRow >= 2) {
      const emails = sheet.getRange(2, map.Email, lastRow - 1, 1).getDisplayValues().flat();
      const index = emails.findIndex(function (v) { return String(v).trim().toLowerCase() === email; });
      if (index >= 0) rowNumber = index + 2;
    }

    if (!rowNumber) {
      rowNumber = sheet.getLastRow() + 1;
      sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).clearContent();
      sheet.getRange(rowNumber, map.Email).setValue(email);
      sheet.getRange(rowNumber, map.DeviceID).setValue(deviceId);
      sheet.getRange(rowNumber, map.CreatedAt).setValue(new Date());
    } else {
      const savedDevice = String(sheet.getRange(rowNumber, map.DeviceID).getDisplayValue() || "").trim();
      if (savedDevice && savedDevice !== deviceId) {
        throw new Error("Yeh Gmail account doosre device par registered hai. Device change ke liye Desigen Gallery admin se contact karein.");
      }
      if (!savedDevice) sheet.getRange(rowNumber, map.DeviceID).setValue(deviceId);
    }
    sheet.getRange(rowNumber, map.LastLoginAt).setValue(new Date());
  } finally {
    lock.releaseLock();
  }

  cache.remove(otpKey);
  cache.remove(triesKey);
  const token = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
  dgCreatePersistentSession_(token, email, deviceId);
  return { success: true, token: token, email: email, message: "Login successful." };
}

function dgRequireCustomer_(token, deviceId) {
  token = String(token || "").trim();
  deviceId = String(deviceId || "").trim();
  if (!token || !deviceId) throw new Error("Login required. Pehle Gmail se login karein.");
  const sessions=dgGetSessionsSheet_(),sm=getHeaderMap_(sessions);if(sessions.getLastRow()<2)throw Error("Login session expire ho gaya. Dobara login karein.");const hash=dgHash_(token),sr=sessions.getRange(2,1,sessions.getLastRow()-1,sessions.getLastColumn()).getValues(),si=sr.findIndex(r=>String(r[sm.TokenHash-1])===hash);if(si<0)throw Error("Login session expire ho gaya. Dobara login karein.");const srow=sr[si],email=String(srow[sm.Email-1]||"").trim().toLowerCase(),expiry=srow[sm.ExpiresAt-1] instanceof Date?srow[sm.ExpiresAt-1]:new Date(srow[sm.ExpiresAt-1]);if(String(srow[sm.Revoked-1]).toUpperCase()==="TRUE"||!expiry||expiry.getTime()<Date.now())throw Error("Login session expire ho gaya. Dobara login karein.");if(String(srow[sm.DeviceID-1]||"").trim()!==deviceId)throw Error("Yeh login registered device se match nahi karta.");const sheet=dgGetCustomersSheet_(),map=getHeaderMap_(sheet),last=sheet.getLastRow();if(last<2)throw Error("Customer account nahi mila. Dobara login karein.");const rows=sheet.getRange(2,1,last-1,sheet.getLastColumn()).getDisplayValues(),row=rows.find(r=>String(r[map.Email-1]).trim().toLowerCase()===email);if(!row||String(row[map.DeviceID-1]).trim()!==deviceId)throw Error("Registered device change ho gaya hai. Dobara login ya admin se device reset karwayein.");const now=new Date(),rn=si+2;sessions.getRange(rn,sm.LastSeenAt).setValue(now);sessions.getRange(rn,sm.ExpiresAt).setValue(new Date(now.getTime()+365*86400000));return{email:email,deviceId:deviceId};
}

function getCustomerProfile(token, deviceId) {
  const customer = dgRequireCustomer_(token, deviceId);
  const sh=dgGetCustomersSheet_(),m=getHeaderMap_(sh),v=sh.getRange(2,m.Email,Math.max(0,sh.getLastRow()-1),1).getDisplayValues().flat(),i=v.findIndex(x=>String(x).trim().toLowerCase()===customer.email),r=i>=0?i+2:0;return{success:true,email:customer.email,fullName:r?String(sh.getRange(r,m.FullName).getDisplayValue()||""):"",mobile:r?String(sh.getRange(r,m.Mobile).getDisplayValue()||""):""};
}


function saveCustomerDetails(fullName,mobile,token,deviceId){const customer=dgRequireCustomer_(token,deviceId);fullName=String(fullName||"").trim().replace(/\s+/g," ");mobile=String(mobile||"").replace(/\D/g,"");if(fullName.length<2||fullName.length>80)throw Error("Apna poora naam likhiye.");if(!/^[6-9]\d{9}$/.test(mobile))throw Error("India ka 10 digit mobile number likhiye.");const sh=dgGetCustomersSheet_(),m=getHeaderMap_(sh),v=sh.getRange(2,m.Email,Math.max(0,sh.getLastRow()-1),1).getDisplayValues().flat(),i=v.findIndex(x=>String(x).trim().toLowerCase()===customer.email);if(i<0)throw Error("Customer record nahi mila.");sh.getRange(i+2,m.FullName).setValue(fullName);sh.getRange(i+2,m.Mobile).setValue(mobile);return{success:true,fullName:fullName,mobile:mobile};}

function logoutCustomer(token) {
  token = String(token || "").trim();
  if(token){const sh=dgGetSessionsSheet_(),m=getHeaderMap_(sh);if(sh.getLastRow()>=2){const v=sh.getRange(2,m.TokenHash,sh.getLastRow()-1,1).getDisplayValues().flat(),i=v.findIndex(x=>String(x)===dgHash_(token));if(i>=0)sh.getRange(i+2,m.Revoked).setValue("TRUE");}}return{success:true};
}

// Admin-only: Apps Script editor se manually run kar sakte hain, email argument dekar.
function resetCustomerDevice(pin, email) {
  verifyPin_(pin);
  email = dgNormalizeEmail_(email);
  const sheet = dgGetCustomersSheet_();
  const map = getHeaderMap_(sheet);
  if (sheet.getLastRow() < 2) throw new Error("Customer account nahi mila.");
  const emails = sheet.getRange(2, map.Email, sheet.getLastRow() - 1, 1).getDisplayValues().flat();
  const index = emails.findIndex(function (v) { return String(v).trim().toLowerCase() === email; });
  if (index < 0) throw new Error("Customer account nahi mila.");
  sheet.getRange(index + 2, map.DeviceID).clearContent();
  return "Device reset ho gaya. Customer ab OTP verify karke naye device par login kar sakta hai.";
}

function createCustomerCartPendingOrders(designIds, token, deviceId) {
  const customer = dgRequireCustomer_(token, deviceId);
  ensureStore_();
  if (!Array.isArray(designIds) || !designIds.length) throw new Error("Cart khaali hai.");
  const ids = Array.from(new Set(designIds.map(function (id) { return String(id || "").trim(); }).filter(Boolean)));
  if (!ids.length) throw new Error("Cart mein valid designs nahi hain.");

  const designs = getSheet_("Designs");
  const dh = getHeaderMap_(designs);
  if (designs.getLastRow() < 2) throw new Error("Design available nahi hai.");
  const designRows = designs.getRange(2, 1, designs.getLastRow() - 1, designs.getLastColumn()).getDisplayValues();
  const selected = ids.map(function (id) {
    const row = designRows.find(function (r) { return String(r[dh.ID - 1]).trim() === id; });
    if (!row) throw new Error("Design nahi mila: " + id);
    const rawPrice = String(dh.Price ? row[dh.Price - 1] : "").replace(/,/g, "");
    const price = Number(rawPrice.replace(/[^0-9.\-]/g, ""));
    if (!Number.isFinite(price) || price < 0) throw new Error("Design ki price sahi nahi hai: " + id);
    return { id: id, row: row, price: price };
  });
  const total = selected.reduce(function (sum, item) { return sum + item.price; }, 0);
  if (total < 100) throw new Error("Minimum cart total ₹100 hai. Aapke cart ka total ₹" + total.toFixed(2) + " hai.");

  const orders = getSheet_("Orders");
  ensureHeaders_(orders, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
  const oh = getHeaderMap_(orders);
  const orderIds = [];
  const cartGroupId = "DG-CART-" + new Date().getTime() + "-" + Math.floor(Math.random() * 1000000);
  selected.forEach(function (item, index) {
    const newRow = new Array(orders.getLastColumn()).fill("");
    const orderId = "DG-ORDER-" + new Date().getTime() + "-" + Math.floor(Math.random() * 100000) + "-" + index;
    newRow[oh.OrderID - 1] = orderId;
    newRow[oh.DesignID - 1] = item.id;
    newRow[oh.DesignName - 1] = dh.Name ? item.row[dh.Name - 1] : "";
    newRow[oh.Amount - 1] = item.price;
    newRow[oh.PaymentStatus - 1] = "PENDING";
    newRow[oh.CreatedAt - 1] = new Date();
    newRow[oh.CustomerEmail - 1] = customer.email;
    newRow[oh.DeviceID - 1] = deviceId;
    newRow[oh.DownloadCount - 1] = 0;
    if (oh.CartGroupID) newRow[oh.CartGroupID - 1] = cartGroupId;
    orders.appendRow(newRow);
    orderIds.push(orderId);
  });
  return { success: true, orderIds: orderIds, groupId: cartGroupId, total: total, count: selected.length, paymentStatus: "PENDING" };
}

function createCustomerPendingOrder(designId, token, deviceId) {
  const customer = dgRequireCustomer_(token, deviceId);
  ensureStore_();
  designId = String(designId || "").trim();
  if (!designId) throw new Error("Design ID nahi mila.");

  const designs = getSheet_("Designs");
  const dh = getHeaderMap_(designs);
  if (designs.getLastRow() < 2) throw new Error("Design available nahi hai.");
  const designRows = designs.getRange(2, 1, designs.getLastRow() - 1, designs.getLastColumn()).getDisplayValues();
  const design = designRows.find(function (r) { return String(r[dh.ID - 1]).trim() === designId; });
  if (!design) throw new Error("Design nahi mila.");

  const orders = getSheet_("Orders");
  ensureHeaders_(orders, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
  const oh = getHeaderMap_(orders);
  const newRow = new Array(orders.getLastColumn()).fill("");
  newRow[oh.OrderID - 1] = "DG-ORDER-" + new Date().getTime() + "-" + Math.floor(Math.random() * 1000);
  newRow[oh.DesignID - 1] = designId;
  newRow[oh.DesignName - 1] = dh.Name ? design[dh.Name - 1] : "";
  newRow[oh.Amount - 1] = dh.Price ? design[dh.Price - 1] : "";
  newRow[oh.PaymentStatus - 1] = "PENDING";
  newRow[oh.CreatedAt - 1] = new Date();
  newRow[oh.CustomerEmail - 1] = customer.email;
  newRow[oh.DeviceID - 1] = deviceId;
  newRow[oh.DownloadCount - 1] = 0;
  orders.appendRow(newRow);

  return {
    success: true,
    orderId: newRow[oh.OrderID - 1],
    designId: designId,
    amount: newRow[oh.Amount - 1],
    paymentStatus: "PENDING",
    message: "Order create ho gaya. Payment admin verify karega."
  };
}

function getCustomerPurchases(token, deviceId) {
  const customer = dgRequireCustomer_(token, deviceId);
  const sheet = getSheet_("Orders");
  ensureHeaders_(sheet, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
  const map = getHeaderMap_(sheet);
  if (sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues();
  return rows.filter(function (r) {
    return String(r[map.CustomerEmail - 1]).trim().toLowerCase() === customer.email &&
      String(r[map.PaymentStatus - 1] || "PENDING").toUpperCase() !== "CANCELLED";
  }).map(function (r) {
      const status = String(r[map.PaymentStatus - 1] || "PENDING").toUpperCase();
      const downloaded = !!String(r[map.DownloadedAt - 1] || "").trim();
      return {
        orderId: r[map.OrderID - 1] || "",
        designId: r[map.DesignID - 1] || "",
        designName: r[map.DesignName - 1] || "",
        amount: r[map.Amount - 1] || "",
        paymentStatus: status,
        createdAt: r[map.CreatedAt - 1] || "",
        downloaded: downloaded,
        downloadAvailable: status === "PAID" && !downloaded
      };
    }).reverse();
}

function requestCustomerDownload(orderId, token, deviceId) {
  const customer = dgRequireCustomer_(token, deviceId);
  orderId = String(orderId || "").trim();
  if (!orderId) throw new Error("Order ID nahi mila.");

  const orders = getSheet_("Orders");
  ensureHeaders_(orders, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
  const oh = getHeaderMap_(orders);
  if (orders.getLastRow() < 2) throw new Error("Order nahi mila.");
  const orderRows = orders.getRange(2, 1, orders.getLastRow() - 1, orders.getLastColumn()).getDisplayValues();
  const foundIndex = orderRows.findIndex(function (r) {
    return String(r[oh.OrderID - 1]).trim() === orderId && String(r[oh.CustomerEmail - 1]).trim().toLowerCase() === customer.email;
  });
  if (foundIndex < 0) throw new Error("Yeh order aapke account mein nahi mila.");
  const rowNumber = foundIndex + 2;
  const row = orderRows[foundIndex];
  if (String(row[oh.PaymentStatus - 1]).toUpperCase() !== "PAID") throw new Error("Admin payment confirm karne ke baad hi download milega.");
  if (String(row[oh.DownloadedAt - 1] || "").trim()) throw new Error("Is design ka one-time download pehle hi use ho chuka hai.");

  const designs = getSheet_("Designs");
  const dh = getHeaderMap_(designs);
  if (!dh.OriginalFileDriveId || designs.getLastRow() < 2) throw new Error("Is design ki original file registered nahi hai.");
  const designRows = designs.getRange(2, 1, designs.getLastRow() - 1, designs.getLastColumn()).getDisplayValues();
  const design = designRows.find(function (r) { return String(r[dh.ID - 1]).trim() === String(row[oh.DesignID - 1]).trim(); });
  if (!design) throw new Error("Original design record nahi mila.");
  const driveId = String(design[dh.OriginalFileDriveId - 1] || "").trim();
  if (!driveId) throw new Error("Is design ki original file upload nahi hai.");

  const file = DriveApp.getFileById(driveId);
  // File public nahi hoti: sirf verified buyer ke Gmail ko Viewer access milta hai.
  file.addViewer(customer.email);

  // Account se dobara request block karne ke liye pehli successful request record karein.
  orders.getRange(rowNumber, oh.DownloadedAt).setValue(new Date());
  orders.getRange(rowNumber, oh.DownloadCount).setValue(1);

  return {
    success: true,
    fileName: file.getName(),
    downloadUrl: "https://drive.google.com/uc?export=download&id=" + driveId,
    message: "Download request use ho gayi. File aapke registered Gmail account ko share ki gayi hai."
  };
}


// Admin-only helper: purane test order ko verified customer Gmail se link karein.
// Sirf tab use karein jab aapko yaqeen ho ki order isi customer ka hai.
function assignExistingOrderToCustomer(pin, orderId, email) {
  verifyPin_(pin);
  email = dgNormalizeEmail_(email);
  orderId = String(orderId || "").trim();
  if (!orderId) throw new Error("Order ID nahi mila.");
  const sheet = getSheet_("Orders");
  ensureHeaders_(sheet, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
  const map = getHeaderMap_(sheet);
  if (sheet.getLastRow() < 2) throw new Error("Order nahi mila.");
  const ids = sheet.getRange(2, map.OrderID, sheet.getLastRow() - 1, 1).getDisplayValues().flat();
  const index = ids.findIndex(function (v) { return String(v).trim() === orderId; });
  if (index < 0) throw new Error("Order nahi mila.");
  const row = index + 2;
  const current = String(sheet.getRange(row, map.CustomerEmail).getDisplayValue() || "").trim().toLowerCase();
  if (current && current !== email) throw new Error("Is order par pehle se doosra customer email linked hai.");
  sheet.getRange(row, map.CustomerEmail).setValue(email);
  return "Order customer Gmail se link ho gaya. Ab customer My Purchases mein dekh sakta hai.";
}

// Run this once from the Apps Script editor to approve Gmail email-sending permission.
function authorizeCustomerEmailService() {
  return "Email service ready. Remaining recipient quota today: " + MailApp.getRemainingDailyQuota();
}

/** Customer can cancel only their own PENDING order. PAID orders cannot be cancelled here. */
function cancelCustomerPendingOrder(orderId, token, deviceId) {
  const customer = dgRequireCustomer_(token, deviceId);
  orderId = String(orderId || "").trim();
  if (!orderId) throw new Error("Order ID nahi mila.");

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet_("Orders");
    ensureHeaders_(sheet, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
    const map = getHeaderMap_(sheet);
    if (sheet.getLastRow() < 2) throw new Error("Order nahi mila.");
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues();
    const index = rows.findIndex(function (r) {
      return String(r[map.OrderID - 1]).trim() === orderId &&
        String(r[map.CustomerEmail - 1]).trim().toLowerCase() === customer.email;
    });
    if (index < 0) throw new Error("Yeh order aapke account mein nahi mila.");
    const selectedRow = rows[index];
    const selectedOrderId = String(selectedRow[map.OrderID - 1]).trim();
    const groupId = map.CartGroupID && selectedRow[map.CartGroupID - 1] ? String(selectedRow[map.CartGroupID - 1]).trim() : selectedOrderId;
    const groupRows = [];
    rows.forEach(function(r,i){
      const rid = String(r[map.OrderID - 1] || "").trim();
      const rg = map.CartGroupID && r[map.CartGroupID - 1] ? String(r[map.CartGroupID - 1]).trim() : rid;
      if (rg === groupId && String(r[map.CustomerEmail - 1] || "").trim().toLowerCase() === customer.email) {
        const st = String(r[map.PaymentStatus - 1] || "PENDING").toUpperCase();
        if (st !== "PENDING") throw new Error("Is cart ke sabhi designs PENDING nahi hain. PAID ya cancelled cart ko yahan cancel nahi kar sakte.");
        groupRows.push(i + 2);
      }
    });
    groupRows.forEach(function(rowNumber){sheet.getRange(rowNumber, map.PaymentStatus).setValue("CANCELLED");});
    return { success: true, message: "Cart ke sabhi " + groupRows.length + " designs cancel ho gaye." };
  } finally {
    lock.releaseLock();
  }
}

/** Customer can bulk-cancel selected pending orders. A selected cart group is cancelled as a whole. */
function cancelCustomerPendingOrders(orderIds, token, deviceId) {
  const customer = dgRequireCustomer_(token, deviceId);
  if (!Array.isArray(orderIds) || !orderIds.length) throw new Error("Koi order select nahi kiya.");
  const ids = Array.from(new Set(orderIds.map(v => String(v || "").trim()).filter(Boolean)));
  if (!ids.length || ids.length > 100) throw new Error("Selected orders ki sankhya valid nahi hai.");

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet_("Orders");
    ensureHeaders_(sheet, ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));
    const map = getHeaderMap_(sheet);
    if (sheet.getLastRow() < 2) throw new Error("Order nahi mila.");
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues();
    const selectedGroups = {};
    ids.forEach(function(orderId) {
      const index = rows.findIndex(function(r) {
        return String(r[map.OrderID - 1]).trim() === orderId &&
          String(r[map.CustomerEmail - 1]).trim().toLowerCase() === customer.email;
      });
      if (index < 0) throw new Error("Aapka order nahi mila: " + orderId);
      const r = rows[index];
      if (String(r[map.PaymentStatus - 1] || "").toUpperCase() !== "PENDING") {
        throw new Error("Sirf PENDING orders cancel ho sakte hain. Order: " + orderId);
      }
      const groupId = map.CartGroupID && r[map.CartGroupID - 1]
        ? String(r[map.CartGroupID - 1]).trim()
        : orderId;
      selectedGroups[groupId] = true;
    });

    const rowsToCancel = [];
    rows.forEach(function(r, i) {
      const orderId = String(r[map.OrderID - 1] || "").trim();
      const groupId = map.CartGroupID && r[map.CartGroupID - 1]
        ? String(r[map.CartGroupID - 1]).trim()
        : orderId;
      if (selectedGroups[groupId] &&
          String(r[map.CustomerEmail - 1] || "").trim().toLowerCase() === customer.email) {
        const status = String(r[map.PaymentStatus - 1] || "").toUpperCase();
        if (status !== "PENDING") {
          throw new Error("Selected cart ke sabhi designs PENDING nahi hain. Kisi bhi paid/cancelled order ko change nahi kiya.");
        }
        rowsToCancel.push(i + 2);
      }
    });
    rowsToCancel.forEach(function(rowNumber) {
      sheet.getRange(rowNumber, map.PaymentStatus).setValue("CANCELLED");
    });
    return {
      success: true,
      cancelledCount: rowsToCancel.length,
      message: rowsToCancel.length + " pending order/design(s) cancel ho gaye."
    };
  } finally {
    lock.releaseLock();
  }
}

// --------------------------------------------------
// ADMIN: LIST AND DELETE SAVED DESIGNS
// --------------------------------------------------
function getAdminDesignFiles(pin) {
  verifyPin_(pin);
  ensureStore_();
  const sheet = getSheet_("Designs");
  if (sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getDisplayValues();
  const headers = values.shift().map(h => String(h).trim());
  const idx = name => headers.indexOf(name);
  return values.map(row => ({
    id: idx("ID") >= 0 ? row[idx("ID")] : "",
    category: idx("Category") >= 0 ? row[idx("Category")] : "",
    section: idx("Section") >= 0 ? row[idx("Section")] : "",
    name: idx("Name") >= 0 ? row[idx("Name")] : "",
    price: idx("Price") >= 0 ? row[idx("Price")] : "",
    createdAt: idx("CreatedAt") >= 0 ? row[idx("CreatedAt")] : "",
    originalFileName: idx("OriginalFileName") >= 0 ? row[idx("OriginalFileName")] : "",
    originalFileDriveId: idx("OriginalFileDriveId") >= 0 ? row[idx("OriginalFileDriveId")] : ""
  })).filter(item => item.id);
}

function deleteAdminDesign(pin, designId) {
  verifyPin_(pin);
  designId = String(designId || "").trim();
  if (!designId) throw new Error("Design ID nahi mila.");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_("Designs");
    if (sheet.getLastRow() < 2) throw new Error("Designs sheet mein koi design nahi hai.");
    const map = getHeaderMap_(sheet);
    if (!map.ID) throw new Error("Design ID column nahi mila.");
    const ids = sheet.getRange(2, map.ID, sheet.getLastRow() - 1, 1).getDisplayValues().flat();
    const index = ids.findIndex(value => String(value).trim() === designId);
    if (index < 0) throw new Error("Design nahi mila.");
    const rowNumber = index + 2;
    const row = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
    const driveId = map.OriginalFileDriveId ? String(row[map.OriginalFileDriveId - 1] || "").trim() : "";
    let driveMessage = "";
    if (driveId) {
      try { DriveApp.getFileById(driveId).setTrashed(true); driveMessage += " Original Drive file Trash mein bhej di."; }
      catch (e) { driveMessage += " Original Drive file ko Trash mein nahi bhej paye."; }
    }
    // Preview images are also removed from Drive unless another design uses the same image URL.
    const imageIds = [];
    for (let i = 1; i <= 7; i++) {
      const col = map["Image" + i];
      if (!col) continue;
      const url = String(row[col - 1] || "");
      const match = url.match(/[?&]id=([a-zA-Z0-9_-]+)/) || url.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/);
      if (match && match[1]) imageIds.push(match[1]);
    }
    const allRows = sheet.getLastRow() > 2 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues() : [];
    const otherRows = allRows.filter((r, i) => i !== index);
    let previewDeleted = 0;
    imageIds.forEach(fileId => {
      const stillUsed = otherRows.some(r => {
        for (let i = 1; i <= 7; i++) {
          const col = map["Image" + i];
          if (!col) continue;
          const url = String(r[col - 1] || "");
          if (url.indexOf(fileId) !== -1) return true;
        }
        return false;
      });
      if (!stillUsed) {
        try { DriveApp.getFileById(fileId).setTrashed(true); previewDeleted++; } catch (e) {}
      }
    });
    if (previewDeleted) driveMessage += " " + previewDeleted + " preview image(s) bhi Drive Trash mein bheji.";
    sheet.deleteRow(rowNumber);
    return { success: true, message: "Design website aur Designs sheet se delete ho gaya." + driveMessage + " Telegram private channel ki copy automatically delete nahi hoti." };
  } finally {
    lock.releaseLock();
  }
}


/** Admin can cancel a PENDING customer order from Payment Management. */
function cancelAdminPendingOrder(pin, orderId) {
  verifyPin_(pin);
  ensureStore_();
  orderId = String(orderId || "").trim();
  if (!orderId) throw new Error("Order ID nahi mila.");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_("Orders");
    const map = getHeaderMap_(sheet);
    if (!map.OrderID || !map.PaymentStatus) throw new Error("Orders sheet ke columns incomplete hain.");
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error("Koi order available nahi hai.");
    const ids = sheet.getRange(2, map.OrderID, lastRow - 1, 1).getDisplayValues().flat();
    const found = ids.findIndex(function(value) { return String(value).trim() === orderId; });
    if (found < 0) throw new Error("Order nahi mila.");
    const rowNumber = found + 2;
    const statusCell = sheet.getRange(rowNumber, map.PaymentStatus);
    const currentStatus = String(statusCell.getDisplayValue() || "PENDING").trim().toUpperCase();
    if (currentStatus === "CANCELLED") return { success: true, alreadyCancelled: true, message: "Yeh order pehle se CANCELLED hai." };
    if (currentStatus !== "PENDING") throw new Error("Sirf PENDING order cancel ho sakta hai. Current status: " + currentStatus);
    statusCell.setValue("CANCELLED");
    return { success: true, message: "Order CANCELLED kar diya gaya hai." };
  } finally {
    lock.releaseLock();
  }
}

/* ==============================================
   DESIGEN GALLERY - CLOUDFLARE API
   Existing functions ko preserve karta hai.
============================================== */

// Sirf approved functions API se call ho sakenge.

function createCustomerRazorpayOrder(orderIds,token,deviceId){const customer=dgRequireCustomer_(token,deviceId);if(!Array.isArray(orderIds)||!orderIds.length)throw Error("Order IDs nahi mile.");const ids=Array.from(new Set(orderIds.map(v=>String(v||"").trim()).filter(Boolean))),sh=getSheet_("Orders");ensureHeaders_(sh,ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));const m=getHeaderMap_(sh),rows=sh.getRange(2,1,Math.max(0,sh.getLastRow()-1),sh.getLastColumn()).getDisplayValues(),selected=ids.map(id=>{const i=rows.findIndex(r=>String(r[m.OrderID-1]).trim()===id&&String(r[m.CustomerEmail-1]).trim().toLowerCase()===customer.email);if(i<0)throw Error("Aapka order nahi mila: "+id);const r=rows[i];if(String(r[m.PaymentStatus-1]).toUpperCase()!=="PENDING")throw Error("Order payment ke liye available nahi hai.");if(String(r[m.RazorpayOrderId-1]||"").trim())throw Error("Is order ki payment request pehle ban chuki hai. My Account mein status check karein.");return{i:i,row:r};}),paise=selected.reduce((s,x)=>s+dgAmountToPaise_(x.row[m.Amount-1]),0);if(paise<10000)throw Error("Minimum cart total ₹100 hai.");const rz=dgRazorpayRequest_("post","orders",{amount:paise,currency:"INR",receipt:("dg"+Date.now()).slice(0,40),notes:{customer_email:customer.email,desigen_gallery_order_ids:ids.join(",").slice(0,250)}});selected.forEach(x=>sh.getRange(x.i+2,m.RazorpayOrderId).setValue(rz.id));const cs=dgGetCustomersSheet_(),cm=getHeaderMap_(cs),emails=cs.getRange(2,cm.Email,Math.max(0,cs.getLastRow()-1),1).getDisplayValues().flat(),ci=emails.findIndex(x=>String(x).trim().toLowerCase()===customer.email),cr=ci>=0?ci+2:0,k=dgGetRazorpayCredentials_();return{success:true,keyId:k.keyId,razorpayOrderId:rz.id,amount:rz.amount,currency:rz.currency||"INR",customerEmail:customer.email,customerName:cr?String(cs.getRange(cr,cm.FullName).getDisplayValue()||""):"",customerMobile:cr?String(cs.getRange(cr,cm.Mobile).getDisplayValue()||""):""};}
function verifyCustomerRazorpayPayment(razorpayOrderId,razorpayPaymentId,razorpaySignature,token,deviceId){const customer=dgRequireCustomer_(token,deviceId),k=dgGetRazorpayCredentials_();razorpayOrderId=String(razorpayOrderId||"").trim();razorpayPaymentId=String(razorpayPaymentId||"").trim();razorpaySignature=String(razorpaySignature||"").trim();if(!razorpayOrderId||!razorpayPaymentId||!razorpaySignature)throw Error("Razorpay verification details missing hain.");const expected=Utilities.computeHmacSha256Signature(razorpayOrderId+"|"+razorpayPaymentId,k.keySecret).map(b=>{const n=(b+256)%256;return(n<16?"0":"")+n.toString(16);}).join("");if(expected.toLowerCase()!==razorpaySignature.toLowerCase())throw Error("Payment signature verify nahi hui. Download unlock nahi kiya gaya.");const sh=getSheet_("Orders");ensureHeaders_(sh,ORDER_HEADERS.concat(DG_ORDER_EXTRA_HEADERS));const m=getHeaderMap_(sh),rows=sh.getRange(2,1,Math.max(0,sh.getLastRow()-1),sh.getLastColumn()).getDisplayValues(),matches=[];rows.forEach((r,i)=>{if(String(r[m.RazorpayOrderId-1]||"").trim()===razorpayOrderId&&String(r[m.CustomerEmail-1]||"").trim().toLowerCase()===customer.email)matches.push({r:r,n:i+2});});if(!matches.length)throw Error("Razorpay order aapke account se match nahi karta.");if(matches.some(x=>String(x.r[m.PaymentStatus-1]).toUpperCase()==="CANCELLED"))throw Error("Order cancel ho chuka hai.");const amount=matches.reduce((s,x)=>s+dgAmountToPaise_(x.r[m.Amount-1]),0),payment=dgRazorpayRequest_("get","payments/"+encodeURIComponent(razorpayPaymentId));if(String(payment.order_id||"")!==razorpayOrderId||Number(payment.amount)!==amount||String(payment.currency||"").toUpperCase()!=="INR")throw Error("Payment order, amount ya currency match nahi karta.");let finalPayment=payment;if(String(payment.status||"").toLowerCase()==="authorized")finalPayment=dgRazorpayRequest_("post","payments/"+encodeURIComponent(razorpayPaymentId)+"/capture",{amount:amount,currency:"INR"});if(String(finalPayment.status||"").toLowerCase()!=="captured")throw Error("Payment captured nahi hui. Order PAID nahi kiya gaya.");const now=new Date();matches.forEach(x=>{sh.getRange(x.n,m.PaymentStatus).setValue("PAID");sh.getRange(x.n,m.PaymentConfirmedAt).setValue(now);sh.getRange(x.n,m.RazorpayPaymentId).setValue(razorpayPaymentId);sh.getRange(x.n,m.RazorpaySignature).setValue(razorpaySignature);});return{success:true,paymentStatus:"PAID",orderCount:matches.length,paymentId:razorpayPaymentId,message:"Payment verify ho gayi. Downloads My Purchases mein available hain."};}

var DG_API_ACTIONS_ = {

  // PUBLIC WEBSITE
  getDesigns: getDesigns,
  getCategories: getCategories,
  getSubcategories: getSubcategories,
  getTrendingDesigns: getTrendingDesigns,
  getPublicSettings: getPublicSettings,

  // CUSTOMER LOGIN
  sendCustomerOtp: sendCustomerOtp,
  verifyCustomerOtp: verifyCustomerOtp,
  getCustomerProfile: getCustomerProfile,
  saveCustomerDetails: saveCustomerDetails,
  createCustomerRazorpayOrder: createCustomerRazorpayOrder,
  verifyCustomerRazorpayPayment: verifyCustomerRazorpayPayment,
  logoutCustomer: logoutCustomer,

  // CUSTOMER ORDERS
  getCustomerPurchases: getCustomerPurchases,
  createCustomerCartPendingOrders: createCustomerCartPendingOrders,
  createCustomerPendingOrder: createCustomerPendingOrder,
  cancelCustomerPendingOrder: cancelCustomerPendingOrder,
  cancelCustomerPendingOrders: cancelCustomerPendingOrders,
  requestCustomerDownload: requestCustomerDownload,

  // ADMIN LOGIN
  checkAdminPin: checkAdminPin,

  // ADMIN CATEGORY MANAGEMENT
  getAdminCategories: getAdminCategories,
  addCategory: addCategory,
  deleteCategory: deleteCategory,
  addSubcategory: addSubcategory,
  deleteSubcategory: deleteSubcategory,

  // ADMIN DESIGN MANAGEMENT
  uploadImage: uploadImage,
  uploadOriginalFile: uploadOriginalFile,
  registerDriveOriginalFile: registerDriveOriginalFile,
  saveDesign: saveDesign,
  saveCompleteSet: saveCompleteSet,
  importCSV: importCSV,

  // ADMIN PAYMENT MANAGEMENT
  getAdminOrders: getAdminOrders,
  confirmCartGroupPayment: confirmCartGroupPayment,
  cancelAdminCartGroup: cancelAdminCartGroup,
  confirmOrderPayment: confirmOrderPayment,
  cancelAdminPendingOrder: cancelAdminPendingOrder,

  // ADMIN FILE MANAGEMENT
  getAdminDesignFiles: getAdminDesignFiles,
  deleteAdminDesign: deleteAdminDesign,

  // LEGACY FUNCTIONS
  createPendingOrder: createPendingOrder,
  getOrderStatus: getOrderStatus,
  getPurchasedFile: getPurchasedFile
};


/* ==============================================
   JSON API RESPONSE
============================================== */

function dgApiResponse_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}


/* ==============================================
   API POST HANDLER
============================================== */

function doPost(e) {

  try {

    ensureStore_();

    if (
      !e ||
      !e.postData ||
      !e.postData.contents
    ) {
      throw new Error("API request empty hai.");
    }

    const payload = JSON.parse(
      e.postData.contents
    );

    const action = String(
      payload.action || ""
    ).trim();

    const args = Array.isArray(payload.args)
      ? payload.args
      : [];

    if (!action) {
      throw new Error("API action missing hai.");
    }

    if (args.length > 30) {
      throw new Error("Too many arguments.");
    }

    const handler = DG_API_ACTIONS_[action];

    if (typeof handler !== "function") {
      throw new Error(
        "API function allowed nahi hai: " + action
      );
    }

    const result = handler.apply(null, args);

    return dgApiResponse_({
      ok: true,
      data: result === undefined ? null : result
    });

  } catch (error) {

    return dgApiResponse_({
      ok: false,
      error: error && error.message
        ? error.message
        : String(error)
    });

  }

}
