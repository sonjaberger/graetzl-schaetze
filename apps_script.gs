// ===== CONFIGURATION =====
const SHEET_PLACES      = "Places";
const SHEET_SUGGESTIONS = "Suggestions";
const SHEET_FEEDBACK    = "Feedback";

// ===== WEB API =====

function doGet(e) {
  var format = (e && e.parameter && e.parameter.format) || "json";
  if (format === "kml") return serveKML();

  const ss = SpreadsheetApp.getActive();

  // Places
  const pSheet  = ss.getSheetByName(SHEET_PLACES);
  const pData   = pSheet.getDataRange().getValues();
  const pHeaders = pData.shift();
  const places = pData.filter(r => r[0] !== "").map(row => {
    let obj = {};
    pHeaders.forEach((h, i) => obj[h] = row[i]);
    obj.lat = parseFloat(obj.lat);
    obj.lng = parseFloat(obj.lng);
    return obj;
  });

  // Categories
  const cSheet  = ss.getSheetByName("Categories");
  const cData   = cSheet.getDataRange().getValues();
  const cHeaders = cData.shift();
  const categories = cData.filter(r => r[0] !== "").map(row => {
    let obj = {};
    cHeaders.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });

  return ContentService
    .createTextOutput(JSON.stringify({ places, categories }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    var data = JSON.parse(e.postData.contents);
    var ss   = SpreadsheetApp.getActiveSpreadsheet();

    // ── Suggestion ──
    if (data.action === "suggest") {
      var sheet = ss.getSheetByName(SHEET_SUGGESTIONS);
      if (!sheet) {
        sheet = ss.insertSheet(SHEET_SUGGESTIONS);
        sheet.appendRow([
          "id","name","lat","lng","category",
          "address","comment_en","comment_de","suggested_by"
        ]);
      }
      var lastRow = sheet.getLastRow();
      var id = lastRow > 1 ? sheet.getRange(lastRow, 1).getValue() + 1 : 1;
      sheet.appendRow([
        id,
        data.name          || "",
        data.lat           || "",
        data.lng           || "",
        data.category      || "",
        data.address       || "",
        "",
        data.comment       || "",
        data.submitted_by  || ""
      ]);
    }

    // ── Feedback ──
  if (data.action === "feedback") {
    var fbSheet = ss.getSheetByName(SHEET_FEEDBACK);
    if (!fbSheet) {
      fbSheet = ss.insertSheet(SHEET_FEEDBACK);
      fbSheet.appendRow([
        "id","name","lat","lng","category","address",
        "gmaps_url","comment_en","comment_de","suggested_by",
        "feedback_comment","feedback_date"
      ]);
    }
    var p = data.place || {};
    fbSheet.appendRow([
      p.id || "",
      p.name || "",
      p.lat || "",
      p.lng || "",
      p.category || "",
      p.address || "",
      p.gmaps_url || "",
      p.comment_en || "",
      p.comment_de || "",
      p.suggested_by || "",
      data.comment || "",
      new Date().toISOString()
    ]);
  }

  } catch (err) {
    Logger.log("doPost error: " + err);
  }

  lock.releaseLock();
  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok" }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== MENU =====

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Map Tools")
    .addItem("Export KML DE", "exportKML_DE")
    .addSeparator()
    .addItem("Export KML EN", "exportKML_EN")
    .addSeparator()
    .addItem("Auto-number IDs in Places", "autoNumberIDs")
    .addToUi();
}

function autoNumberIDs() {
  const ss    = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEET_PLACES);
  const data  = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol   = headers.indexOf("id");
  const nameCol = headers.indexOf("name");
  if (idCol < 0) {
    SpreadsheetApp.getUi().alert("Spalte 'id' nicht gefunden.");
    return;
  }
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    if (data[i][nameCol] !== "") {
      count++;
      sheet.getRange(i + 1, idCol + 1).setValue(count);
    }
  }
  SpreadsheetApp.getUi().alert("IDs vergeben: 1 bis " + count);
}

// ===== COORDINATE EXTRACTION =====

function extractCoordsFromURL(url) {
  var match;

  match = url.match(/\/maps\/search\/(-?\d+\.\d+),\s*(-?\d+\.\d+)/);
  if (match) return coordResult(match[1], match[2], "url_search");

  match = url.match(/@(-?\d+\.\d+),(-?\d+\.\d+)/);
  if (match) return coordResult(match[1], match[2], "url_at");

  match = url.match(/[?&]q=(-?\d+\.\d+),(-?\d+\.\d+)/);
  if (match) return coordResult(match[1], match[2], "url_q");

  match = url.match(/\/place\/(-?\d+\.\d+),(-?\d+\.\d+)/);
  if (match) return coordResult(match[1], match[2], "url_place");

  match = url.match(/!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)/);
  if (match) return coordResult(match[1], match[2], "url_data");

  if (url.includes("goo.gl") || url.includes("maps.app")) {
    try {
      var resp = UrlFetchApp.fetch(url, { followRedirects: false, muteHttpExceptions: true });
      var loc  = resp.getHeaders()["Location"] || "";
      if (loc) return extractCoordsFromURL(loc);
    } catch (e) {}
  }

  match = url.match(/\/place\/([^/?]+)/);
  if (match) {
    try {
      var placeName = decodeURIComponent(match[1].replace(/\+/g, " "));
      Utilities.sleep(1100);
      var geoUrl =
        "https://nominatim.openstreetmap.org/search?" +
        "q=" + encodeURIComponent(placeName + ", Wien, Oesterreich") +
        "&format=json&limit=1&accept-language=de";
      var geoResp = UrlFetchApp.fetch(geoUrl, {
        muteHttpExceptions: true,
        headers: { "User-Agent": "MapPlacesSheetConverter/1.0" }
      });
      var results = JSON.parse(geoResp.getContentText());
      if (results.length > 0) {
        return {
          lat: parseFloat(results[0].lat),
          lng: parseFloat(results[0].lon),
          method: "geocoded: " + placeName
        };
      }
    } catch (e) {}
  }

  return { lat: "", lng: "", method: "failed" };
}

function coordResult(lat, lng, method) {
  return { lat: parseFloat(lat), lng: parseFloat(lng), method: method };
}

// ===== KML EXPORT =====

function exportKML_DE() { exportKML("de"); }
function exportKML_EN() { exportKML("en"); }

function exportKML(lang) {
  lang = lang || "de";
  const ss = SpreadsheetApp.getActive();

  const pSheet   = ss.getSheetByName(SHEET_PLACES);
  const pData    = pSheet.getDataRange().getValues();
  const pHeaders = pData.shift();
  const col = function(name) { return pHeaders.indexOf(name); };

  const cSheet   = ss.getSheetByName("Categories");
  const cData    = cSheet.getDataRange().getValues();
  const cHeaders = cData.shift();

  var catOrder = [];
  var catMap   = {};
  cData.forEach(function(row) {
    var key = String(row[cHeaders.indexOf("key")] || "").trim();
    if (!key) return;
    catOrder.push(key);
    catMap[key] = {
      name_de: row[cHeaders.indexOf("name_de")] || key,
      name_en: row[cHeaders.indexOf("name_en")] || key,
      color:   row[cHeaders.indexOf("color")]   || "#888888"
    };
  });

  var grouped = {};
  pData.forEach(function(row) {
    if (!row[col("name")]) return;
    var cat = String(row[col("category")] || "other").trim();
    if (!grouped[cat]) grouped[cat] = [];
    grouped[cat].push(row);
  });

  var mapTitle = lang === "de" ? "Wiener Spaziergaenge" : "Vienna Walks";
  var kml = '<?xml version="1.0" encoding="UTF-8"?>\n';
  kml += '<kml xmlns="http://www.opengis.net/kml/2.2">\n<Document>\n';
  kml += '<name>' + esc(mapTitle) + '</name>\n';

  catOrder.forEach(function(cat) {
    if (!grouped[cat] || grouped[cat].length === 0) return;
    var catInfo    = catMap[cat];
    var folderName = lang === "de" ? catInfo.name_de : catInfo.name_en;
    var iconUrl    = hexToClosestPaddle(catInfo.color);
    var kmlColor   = hexToKmlColor(catInfo.color);

    kml += '<Folder>\n  <name>' + esc(folderName) + '</name>\n';
    grouped[cat].forEach(function(row) {
      var name = row[col("name")];
      var lat  = row[col("lat")];
      var lng  = row[col("lng")];
      if (!lat || !lng) return;

      var addr    = row[col("address")] || "";
      var comment = lang === "de"
        ? (row[col("comment_de")] || "")
        : (row[col("comment_en")] || "");
      var parts = [];
      if (addr)    parts.push(esc(addr));
      if (comment) parts.push(esc(comment));

      kml += '  <Placemark>\n';
      kml += '    <name>' + esc(name) + '</name>\n';
      if (parts.length) {
        kml += '    <description><![CDATA[' + parts.join('<br/>') + ']]></description>\n';
      }
      kml += '    <Style><IconStyle>';
      kml += '<color>' + kmlColor + '</color><scale>1.2</scale>';
      kml += '<Icon><href>' + iconUrl + '</href></Icon>';
      kml += '</IconStyle></Style>\n';
      kml += '    <Point><coordinates>' + lng + ',' + lat + ',0</coordinates></Point>\n';
      kml += '  </Placemark>\n';
    });
    kml += '</Folder>\n';
  });

  for (var cat in grouped) {
    if (catOrder.indexOf(cat) >= 0) continue;
    if (grouped[cat].length === 0) continue;
    kml += '<Folder>\n  <name>' + esc(cat) + '</name>\n';
    grouped[cat].forEach(function(row) {
      var name = row[col("name")];
      var lat  = row[col("lat")];
      var lng  = row[col("lng")];
      if (!lat || !lng) return;
      var addr    = row[col("address")] || "";
      var comment = lang === "de"
        ? (row[col("comment_de")] || "")
        : (row[col("comment_en")] || "");
      var parts = [];
      if (addr)    parts.push(esc(addr));
      if (comment) parts.push(esc(comment));
      kml += '  <Placemark>\n';
      kml += '    <name>' + esc(name) + '</name>\n';
      if (parts.length) {
        kml += '    <description><![CDATA[' + parts.join('<br/>') + ']]></description>\n';
      }
      kml += '    <Style><IconStyle>';
      kml += '<color>ff888888</color><scale>1.2</scale>';
      kml += '<Icon><href>http://maps.google.com/mapfiles/kml/paddle/wht-blank.png</href></Icon>';
      kml += '</IconStyle></Style>\n';
      kml += '    <Point><coordinates>' + lng + ',' + lat + ',0</coordinates></Point>\n';
      kml += '  </Placemark>\n';
    });
    kml += '</Folder>\n';
  }

  kml += '</Document>\n</kml>';

  var fileName = lang === "de" ? "places_export_de.kml" : "places_export_en.kml";
  var existing = DriveApp.getFilesByName(fileName);
  if (existing.hasNext()) {
    existing.next().setContent(kml);
  } else {
    DriveApp.createFile(fileName, kml, "application/vnd.google-earth.kml+xml");
  }

  var ui    = SpreadsheetApp.getUi();
  var count = Object.values(grouped).reduce(function(s, a) { return s + a.length; }, 0);
  ui.alert(
    'KML exportiert! (' + lang.toUpperCase() + ')\n\n' +
    count + ' Orte in ' + Object.keys(grouped).length + ' Kategorien\n' +
    'Datei: "' + fileName + '" im Google Drive\n\n' +
    'In Google My Maps: alte Ebenen loeschen > "Importieren" > diese Datei waehlen.'
  );
}

// ===== LIVE KML ENDPOINT =====

function serveKML() {
  const ss = SpreadsheetApp.getActive();

  const pSheet   = ss.getSheetByName(SHEET_PLACES);
  const pData    = pSheet.getDataRange().getValues();
  const pHeaders = pData.shift();
  const col = function(name) { return pHeaders.indexOf(name); };

  const cSheet   = ss.getSheetByName("Categories");
  const cData    = cSheet.getDataRange().getValues();
  const cHeaders = cData.shift();
  var catMap = {};
  cData.forEach(function(row) {
    var key = String(row[cHeaders.indexOf("key")] || "").trim();
    if (!key) return;
    catMap[key] = {
      name_de: row[cHeaders.indexOf("name_de")] || key,
      name_en: row[cHeaders.indexOf("name_en")] || key,
      color:   row[cHeaders.indexOf("color")]   || "#888888"
    };
  });

  var kml = '<?xml version="1.0" encoding="UTF-8"?>\n';
  kml += '<kml xmlns="http://www.opengis.net/kml/2.2">\n<Document>\n';
  kml += '<name>Wiener Spaziergaenge / Vienna Walks</name>\n';

  for (var key in catMap) {
    var kmlC = hexToKmlColor(catMap[key].color);
    kml += '<Style id="style_' + key + '">';
    kml += '<IconStyle><color>' + kmlC + '</color><scale>1.2</scale>';
    kml += '<Icon><href>http://maps.google.com/mapfiles/kml/paddle/wht-blank.png</href></Icon>';
    kml += '</IconStyle></Style>\n';
  }

  pData.forEach(function(row) {
    var name = row[col("name")];
    var lat  = row[col("lat")];
    var lng  = row[col("lng")];
    if (!name || !lat || !lng) return;
    var latStr = String(lat).replace(",", ".");
    var lngStr = String(lng).replace(",", ".");
    if (isNaN(parseFloat(latStr)) || isNaN(parseFloat(lngStr))) return;

    var cat      = String(row[col("category")] || "").trim();
    var addr     = row[col("address")]    || "";
    var cmtDe    = row[col("comment_de")] || "";
    var cmtEn    = row[col("comment_en")] || "";
    var gmapsUrl = col("gmaps_url") >= 0 ? (row[col("gmaps_url")] || "") : "";

    var catInfo  = catMap[cat];
    var catLabel = catInfo
      ? catInfo.name_de + (catInfo.name_en !== catInfo.name_de ? " / " + catInfo.name_en : "")
      : cat;

    var descParts = [];
    if (catLabel)  descParts.push("<b>Kategorie / Category:</b> " + esc(catLabel));
    if (addr)      descParts.push("<b>Adresse / Address:</b> " + esc(addr));
    if (cmtDe)     descParts.push("<b>DE</b> " + esc(cmtDe));
    if (cmtEn)     descParts.push("<b>EN</b> " + esc(cmtEn));
    if (gmapsUrl)  descParts.push('<a href="' + esc(gmapsUrl) + '">Google Maps</a>');

    kml += '<Placemark>\n';
    kml += '  <name>' + esc(name) + '</name>\n';
    kml += '  <description><![CDATA[' + descParts.join('<br/>') + ']]></description>\n';
    if (catMap[cat]) kml += '  <styleUrl>#style_' + cat + '</styleUrl>\n';
    kml += '  <Point><coordinates>' + lngStr + ',' + latStr + ',0</coordinates></Point>\n';
    kml += '</Placemark>\n';
  });

  kml += '</Document>\n</kml>';
  return ContentService
    .createTextOutput(kml)
    .setMimeType(ContentService.MimeType.XML);
}

// ===== HELPERS =====

function hexToClosestPaddle(hex) {
  hex = (hex || "888888").replace("#", "");
  if (hex.length === 3) hex = hex[0]+hex[0]+hex[1]+hex[1]+hex[2]+hex[2];
  var r = parseInt(hex.substring(0, 2), 16);
  var g = parseInt(hex.substring(2, 4), 16);
  var b = parseInt(hex.substring(4, 6), 16);
  var paddles = {
    "red":[255,0,0],"blu":[0,0,255],"grn":[0,200,0],
    "ylw":[255,255,0],"pink":[255,105,180],"purple":[128,0,128],
    "orange":[255,165,0],"ltblu":[135,206,235],"wht":[255,255,255]
  };
  var closest = "red", minDist = Infinity;
  for (var n in paddles) {
    var p = paddles[n];
    var d = Math.pow(r-p[0],2)+Math.pow(g-p[1],2)+Math.pow(b-p[2],2);
    if (d < minDist) { minDist = d; closest = n; }
  }
  return "http://maps.google.com/mapfiles/kml/paddle/" + closest + "-blank.png";
}

function hexToKmlColor(hex) {
  hex = (hex || "#888888").replace("#", "");
  if (hex.length === 3) hex = hex[0]+hex[0]+hex[1]+hex[1]+hex[2]+hex[2];
  var r = hex.substring(0, 2);
  var g = hex.substring(2, 4);
  var b = hex.substring(4, 6);
  return "ff" + b + g + r;
}

function esc(str) {
  if (!str) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}