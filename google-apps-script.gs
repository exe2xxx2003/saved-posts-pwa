// 【版本識別碼】18欄完整架構（城市／區域／具體地址／個人筆記）＋ 四層防擋擷取 ＋ 五模型備援 ＋ 卡片刪除同步版
var SCRIPT_VERSION = "v2026.11.27-18col-delete-ready";

// 欄位對照（1-based 欄號 / 0-based 索引）：
// A(1/0):時間 | B(2/1):乾淨網址 | C(3/2):來源網站 | D(4/3):文章作者 | E(5/4):重點整理 | F(6/5):貼文主旨
// G(7/6):主題標籤 | H(8/7):城市 | I(9/8):區域 | J(10/9):Google Maps 連結 | K(11/10):具體地址
// L(12/11):狀態 | M(13/12):使用模型 | N(14/13):首圖縮圖 | O(15/14):所有圖片連結 | P(16/15):關鍵字標籤
// Q(17/16):地點JSON | R(18/17):個人筆記

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("⚡ 貼文資料庫")
    .addItem("▶️ 立即分析 1 筆待處理/待重試/卡住貼文", "processPendingRows")
    .addItem("🔄 將所有「失敗/錯誤/卡住」列重設為待處理", "retryFailedRows")
    .addToUi();
}

function retryFailedRows() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  var statusRange = sheet.getRange(2, 12, lastRow - 1, 1); // L 欄(12)：狀態
  var values = statusRange.getValues();
  var count = 0;
  for (var i = 0; i < values.length; i++) {
    var st = String(values[i][0]);
    if (st.indexOf("失敗") !== -1 || st.indexOf("錯誤") !== -1 || st.indexOf("待重試") !== -1 || st.indexOf("處理中") !== -1) {
      values[i][0] = "待處理";
      count++;
    }
  }
  statusRange.setValues(values);
  SpreadsheetApp.getUi().alert("已將 " + count + " 筆資料重設為「待處理」，背景排程將自動重新分析！");
}

// =========================================================================
// 【前端 App 讀取介面：doGet】支援 PostVault PWA (?format=postvault) 與舊版陣列格式
// =========================================================================
function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var lastRow = sheet.getLastRow();
  var lastCol = Math.max(sheet.getLastColumn(), 18);

  if (lastRow <= 1) {
    if (e && e.parameter && e.parameter.format === "postvault") {
      return createJsonResponse({ ok: true, posts: [] });
    }
    return createJsonResponse([]);
  }

  if (e && e.parameter && e.parameter.format === "postvault") {
    var displayVals = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    var formulas = sheet.getRange(1, 14, lastRow, 1).getFormulas(); // N 欄(14)：首圖縮圖公式
    var posts = [];

    for (var rIdx = 1; rIdx < displayVals.length; rIdx++) {
      var r = displayVals[rIdx];
      var st = String(r[11] || "");
      // 保留失效、無法讀取與失敗列，交由前端「⚠️ 待驗證／失效」專區集中列出供驗證與刪除
      if (st.indexOf("待處理") !== -1 || st.indexOf("處理中") !== -1) continue;
      if (!r[5] && !r[4] && !r[1]) continue;

      var fStr = (formulas[rIdx] && formulas[rIdx][0]) || "";
      var idMatch = fStr.match(/[?&]id=([A-Za-z0-9_-]+)/);
      var driveId = idMatch ? idMatch[1] : "";
      var imgMatch = fStr.match(/=IMAGE\("([^"]+)"/i);

      var images = [];
      if (driveId) {
        images.push("https://drive.google.com/thumbnail?id=" + driveId + "&sz=w800");
      } else if (imgMatch && imgMatch[1]) {
        images.push(imgMatch[1]);
      }
      if (r[14]) {
        String(r[14]).split(/[\r\n]+/).forEach(function(u) {
          var cleanU = u.trim();
          if (!cleanU) return;
          var dm = cleanU.match(/[?&]id=([A-Za-z0-9_-]+)/);
          if (dm && !driveId) driveId = dm[1];
          var norm = dm ? ("https://drive.google.com/thumbnail?id=" + dm[1] + "&sz=w800") : cleanU;
          // 若已有永久 Google Drive 縮圖，略過會過期的 IG/FB CDN 長網址以大幅縮減傳輸體積
          if (driveId && (norm.indexOf("cdninstagram.com") !== -1 || norm.indexOf("fbcdn.net") !== -1)) return;
          if (norm.indexOf("http") === 0 && images.indexOf(norm) === -1) images.push(norm);
        });
      }

      var summary = String(r[4] || "").trim();
      var coMatch = summary.match(/💡\s*核心結論\s*[\r\n:：]*([\s\S]+)$/);
      var conclusion = coMatch ? coMatch[1].trim() : "";

      var places = [];
      if (r[16]) {
        try { places = JSON.parse(r[16]); } catch (err) { places = []; }
      }
      var keywords = r[15] ? String(r[15]).split(/[,，、]/).map(function(s) { return s.trim(); }).filter(Boolean) : [];

      posts.push({
        id: rIdx,
        rowNumber: rIdx + 1,
        time: String(r[0] || "").replace(/ \d+:\d+:\d+$/, ""),
        url: r[1] || "",
        source: r[2] || detectSourcePlatform(r[1] || ""),
        author: r[3] || "",
        summary: summary,
        title: r[5] || ("貼文 #" + rIdx),
        conclusion: conclusion,
        category: r[6] || "未分類",
        city: r[7] || "",
        district: r[8] || "",
        address: r[10] || "",
        status: st,
        driveId: driveId,
        coverUrl: images[0] || "",
        images: images,
        keywords: keywords,
        places: Array.isArray(places) ? places : [],
        note: r[17] || ""
      });
    }
    return createJsonResponse({ ok: true, version: SCRIPT_VERSION, posts: posts });
  }

  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    var status = String(data[i][11] || "");
    if (status.indexOf("完成") === -1) continue;
    var obj = { "rowId": i + 1 };
    for (var j = 0; j < headers.length; j++) {
      var headerName = String(headers[j]).trim();
      if (headerName) obj[headerName] = data[i][j];
    }
    var allImgs = String(data[i][14] || "").split("\n").filter(Boolean);
    obj["首圖純網址"] = allImgs.length > 0 ? allImgs[0].trim() : "";
    rows.push(obj);
  }
  return createJsonResponse(rows);
}

// =========================================================================
// 【第一階段：doPost】支援 HTTP Shortcuts 新增、PostVault 編輯標籤/區域/筆記、以及卡片刪除！
// =========================================================================
function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var timestamp = new Date();

  try {
    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    if (!rawBody) {
      return createJsonResponse({ "status": "error", "version": SCRIPT_VERSION, "message": "Empty postData" });
    }

    var parsedJson = null;
    try { parsedJson = JSON.parse(rawBody); } catch (jsonErr) { parsedJson = null; }

    // 【功能 A：從卡片刪除貼文（優先比對乾淨網址，確保刪多筆時列號位移也不會誤刪！）】
    if (parsedJson && parsedJson.action === "delete") {
      var targetRow = findMatchingRow(sheet, parsedJson.url, parsedJson.rowNumber, parsedJson.title);
      if (!targetRow) {
        return createJsonResponse({ ok: false, error: "找不到對應的貼文資料列" });
      }
      sheet.deleteRow(targetRow);
      return createJsonResponse({ ok: true, status: "deleted", deletedRow: targetRow });
    }

    // 【功能 B：從卡片修改標籤、城市、區域、關鍵字與個人筆記】
    if (parsedJson && parsedJson.action === "update") {
      var uRow = findMatchingRow(sheet, parsedJson.url, parsedJson.rowNumber || (Number(parsedJson.id) + 1), null);
      if (!uRow) {
        return createJsonResponse({ ok: false, error: "找不到對應的貼文資料列" });
      }
      if (typeof parsedJson.title === "string") sheet.getRange(uRow, 6).setValue(parsedJson.title);
      if (typeof parsedJson.category === "string") sheet.getRange(uRow, 7).setValue(parsedJson.category);
      if (typeof parsedJson.city === "string") sheet.getRange(uRow, 8).setValue(parsedJson.city);
      if (typeof parsedJson.district === "string") sheet.getRange(uRow, 9).setValue(parsedJson.district);
      if (typeof parsedJson.address === "string") sheet.getRange(uRow, 11).setValue(parsedJson.address);
      if (Array.isArray(parsedJson.keywords)) sheet.getRange(uRow, 16).setValue(parsedJson.keywords.join(", "));
      if (typeof parsedJson.note === "string") sheet.getRange(uRow, 18).setValue(parsedJson.note);
      return createJsonResponse({ ok: true, status: "updated", rowNumber: uRow });
    }

    // 【功能 C：貼上新網址排隊分析（相容手機 HTTP Shortcuts 與 PWA 新增）】
    var targetText = (parsedJson && parsedJson.url) ? parsedJson.url : rawBody;
    var urlMatch = String(targetText).match(/(https?:\/\/[^\s"'\\]+)/);
    var fullUrl = urlMatch ? urlMatch[1].trim() : "";

    if (!fullUrl) {
      sheet.appendRow([
        timestamp, rawBody.substring(0, 100), "未知", "", "無法識別有效網址",
        "", "", "", "", "", "", "失敗", "", "", "", "", "[]", ""
      ]);
      return createJsonResponse({ "status": "error", "version": SCRIPT_VERSION, "message": "No valid URL" });
    }

    var resolvedUrl = resolveSocialRedirectUrl(fullUrl);
    var cleanUrl = cleanSocialUrl(resolvedUrl);
    var sourcePlatform = detectSourcePlatform(cleanUrl);

    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var existingUrls = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
      for (var i = 0; i < existingUrls.length; i++) {
        var existStr = String(existingUrls[i][0]).trim();
        if (existStr === cleanUrl || existStr === cleanSocialUrl(fullUrl)) {
          return createJsonResponse({
            "status": "duplicate",
            "version": SCRIPT_VERSION,
            "message": "此貼文已在資料庫中",
            "url": cleanUrl
          });
        }
      }
    }

    sheet.appendRow([
      timestamp,
      cleanUrl,
      sourcePlatform,
      extractHandleFromUrl(cleanUrl),
      "排隊分析中...",
      "",
      (parsedJson && parsedJson.category) || "",
      (parsedJson && parsedJson.city) || "",
      (parsedJson && parsedJson.district) || "",
      "",
      "",
      "待處理",
      "",
      "",
      "",
      "",
      "[]",
      (parsedJson && parsedJson.note) || ""
    ]);

    return createJsonResponse({
      "status": "queued",
      "ok": true,
      "version": SCRIPT_VERSION,
      "url": cleanUrl,
      "source": sourcePlatform
    });

  } catch (err) {
    sheet.appendRow([timestamp, "系統例外錯誤", "錯誤", "", err.toString(), "", "", "", "", "", "", "錯誤", "", "", "", "", "[]", ""]);
    return createJsonResponse({ "status": "error", "version": SCRIPT_VERSION, "message": err.toString() });
  }
}

function findMatchingRow(sheet, targetUrl, fallbackRowNum, expectedTitle) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  if (targetUrl) {
    var cleanTarget = cleanSocialUrl(String(targetUrl));
    var urls = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (var i = 0; i < urls.length; i++) {
      if (cleanSocialUrl(String(urls[i][0])) === cleanTarget) {
        return i + 2;
      }
    }
  }
  var rNum = Number(fallbackRowNum || 0);
  if (rNum >= 2 && rNum <= lastRow) {
    if (!expectedTitle) return rNum;
    var rowTitle = String(sheet.getRange(rNum, 6).getValue() || "").trim();
    if (rowTitle === String(expectedTitle).trim()) return rNum;
  }
  return 0;
}

function resolveSocialRedirectUrl(rawUrl) {
  var current = rawUrl.trim();
  if (current.indexOf("/share/") === -1 && current.indexOf("threads.net/t/") === -1) {
    return current;
  }
  for (var hop = 0; hop < 5; hop++) {
    try {
      var resp = UrlFetchApp.fetch(current, {
        "method": "get",
        "followRedirects": false,
        "muteHttpExceptions": true,
        "headers": {
          "User-Agent": "Mozilla/5.0 (iPhone; CPU iPhone OS 17_5 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.5 Mobile/15E148 Safari/604.1",
          "Accept": "text/html,application/xhtml+xml"
        }
      });
      var code = resp.getResponseCode();
      var headers = resp.getHeaders();
      var loc = headers["Location"] || headers["location"] || "";
      if (code >= 300 && code < 400 && loc) {
        if (loc.indexOf("http") !== 0) {
          var originMatch = current.match(/^(https?:\/\/[^\/]+)/);
          loc = (originMatch ? originMatch[1] : "https://www.threads.com") + loc;
        }
        if (loc.indexOf("/login") !== -1) {
          var nextMatch = loc.match(/[?&]next=([^&]+)/);
          if (nextMatch) return decodeURIComponent(nextMatch[1]);
          break;
        }
        current = loc;
        if (current.indexOf("/post/") !== -1) return current;
      } else {
        break;
      }
    } catch (e) {
      break;
    }
  }
  return current;
}

function detectSourcePlatform(url) {
  var lowerUrl = url.toLowerCase();
  if (lowerUrl.indexOf("instagram.com") !== -1) return "Instagram";
  if (lowerUrl.indexOf("threads.net") !== -1 || lowerUrl.indexOf("threads.com") !== -1) return "Threads";
  if (lowerUrl.indexOf("youtube.com") !== -1 || lowerUrl.indexOf("youtu.be") !== -1) return "YouTube";
  if (lowerUrl.indexOf("facebook.com") !== -1 || lowerUrl.indexOf("fb.watch") !== -1 || lowerUrl.indexOf("fb.com") !== -1) return "Facebook";
  return "其他";
}

function extractHandleFromUrl(url) {
  var handleMatch = url.match(/(?:threads\.net|threads\.com|instagram\.com|youtube\.com)\/(@[A-Za-z0-9_.-]+)/i);
  return handleMatch ? handleMatch[1] : "";
}

function cleanSocialUrl(url) {
  if (!url) return "";
  if (url.indexOf("youtube.com/watch") !== -1) {
    var vMatch = url.match(/[?&]v=([^&]+)/);
    return vMatch ? "https://www.youtube.com/watch?v=" + vMatch[1] : url.split("&")[0];
  }
  return url.split("?")[0].replace(/\/+$/, "").trim();
}

function isYouTubeUrl(url) { return url.indexOf("youtube.com/") !== -1 || url.indexOf("youtu.be/") !== -1; }
function isInstagramUrl(url) { return url.indexOf("instagram.com/") !== -1; }
function isThreadsUrl(url) { return url.indexOf("threads.com/") !== -1 || url.indexOf("threads.net/") !== -1; }

// =========================================================================
// 【第二階段：背景排程】支援 18 欄結構（自動填入城市、區域、具體地址）
// =========================================================================
function processPendingRows() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    var range = sheet.getRange(2, 1, lastRow - 1, 12); // A..L (L 欄為狀態)
    var values = range.getValues();
    var nowSec = Math.floor(new Date().getTime() / 1000);

    for (var i = values.length - 1; i >= 0; i--) {
      var rowNum = i + 2;
      var rawStoredUrl = String(values[i][1] || "").trim();
      var cleanStatus = String(values[i][11] || "").trim(); // L 欄(idx 11)：狀態

      var isPending = (cleanStatus === "待處理");
      var isRetry = (cleanStatus.indexOf("待重試") !== -1);
      var isStuck = (cleanStatus.indexOf("處理中") !== -1);

      var retryNumMatch = cleanStatus.match(/\((\d+)\/\d+\)/);
      var currentRetryCount = (isRetry && retryNumMatch) ? parseInt(retryNumMatch[1], 10) : 0;
      var nextTsMatch = cleanStatus.match(/@(\d+)/);
      if (isRetry && nextTsMatch) {
        if (nowSec < parseInt(nextTsMatch[1], 10)) continue;
      }

      if ((isPending || isRetry || isStuck) && rawStoredUrl) {
        var resolved = resolveSocialRedirectUrl(rawStoredUrl);
        var cleanUrl = cleanSocialUrl(resolved);
        if (cleanUrl !== rawStoredUrl) {
          sheet.getRange(rowNum, 2).setValue(cleanUrl);
        }

        var sourcePlatform = detectSourcePlatform(cleanUrl);
        sheet.getRange(rowNum, 3).setValue(sourcePlatform);
        sheet.getRange(rowNum, 12).setValue("處理中...");
        SpreadsheetApp.flush();

        try {
          var aiResult;
          var imageFormula = "";
          var allUrlsList = [];
          var statusNote = "";

          if (isYouTubeUrl(cleanUrl)) {
            aiResult = analyzeYouTubeWithGemini(cleanUrl);
            if (aiResult.isTemporaryError) {
              handleTemporaryRetry(sheet, rowNum, currentRetryCount, aiResult.details);
              break;
            }
            var ytThumbUrl = getYouTubeThumbnailUrl(cleanUrl);
            if (ytThumbUrl) {
              var ytMedia = processImages([ytThumbUrl]);
              if (ytMedia.permanentFirstImgUrl) {
                imageFormula = '=IMAGE("' + ytMedia.permanentFirstImgUrl + '", 1)';
                allUrlsList.push(ytMedia.permanentFirstImgUrl);
              }
              allUrlsList.push(ytThumbUrl);
            }
            statusNote = "完成（YouTube 影音全解析）";
          } else {
            var pageContent = "";
            if (isInstagramUrl(cleanUrl)) {
              pageContent = fetchInstagramContent(cleanUrl);
            } else if (isThreadsUrl(cleanUrl)) {
              pageContent = fetchThreadsContent(cleanUrl);
            } else {
              pageContent = fetchStandardJinaContent(cleanUrl, false) || fetchStandardJinaContent(cleanUrl, true);
            }

            if (!pageContent || pageContent.length < 50) {
              if (currentRetryCount < 2) {
                handleTemporaryRetry(sheet, rowNum, currentRetryCount, "網頁內容暫時為空，排入自動重抓");
                break;
              }
              sheet.getRange(rowNum, 4, 1, 14).setValues([[
                extractHandleFromUrl(cleanUrl) || "未知",
                "無法讀取內容（已嘗試展開網址、Jina、Embed 與爬蟲預覽標頭，確認為私密帳號或已刪除貼文）",
                "無法讀取", "未分類",
                "", "", "", "", "失敗", "無", "", "", "", "[]"
              ]]);
              break;
            }

            var imageUrls = extractPostImages(pageContent);
            var mediaResult = processImages(imageUrls);
            var videoPart = extractAndDownloadShortVideo(pageContent);
            var combinedMediaParts = mediaResult.geminiParts.slice();
            if (videoPart) combinedMediaParts.push(videoPart);

            aiResult = summarizeStructuredWithGemini(pageContent, combinedMediaParts, !!videoPart);
            if (aiResult.isTemporaryError) {
              handleTemporaryRetry(sheet, rowNum, currentRetryCount, aiResult.details);
              break;
            }

            if (mediaResult.permanentFirstImgUrl) {
              imageFormula = '=IMAGE("' + mediaResult.permanentFirstImgUrl + '", 1)';
              allUrlsList.push(mediaResult.permanentFirstImgUrl);
            }
            allUrlsList = allUrlsList.concat(imageUrls);
            statusNote = videoPart
              ? "完成（含短影音＋" + imageUrls.length + "張圖）"
              : "完成（含 " + imageUrls.length + " 張圖）";
          }

          if (aiResult.usedModel === "無（皆失敗）") {
            sheet.getRange(rowNum, 4, 1, 14).setValues([[
              "失敗", aiResult.details, "AI 分析失敗", "失敗",
              "", "", "", "", "失敗", "無", "", "", "", "[]"
            ]]);
            break;
          }

          var urlHandle = extractHandleFromUrl(cleanUrl);
          var finalAuthorHandle = urlHandle ? urlHandle : formatAccountHandle(aiResult.author);
          var mapInfo = buildGoogleMapsData(aiResult.locations);
          var tagsText = (aiResult.tags || []).join(", ");

          // 寫入 D(4) 到 Q(17) 共 14 欄（保留 R 欄個人筆記不被覆蓋！）
          sheet.getRange(rowNum, 4, 1, 14).setValues([[
            finalAuthorHandle,            // D(4): 文章作者
            aiResult.details,             // E(5): 重點整理
            aiResult.subject,             // F(6): 貼文主旨
            aiResult.category,            // G(7): 主題標籤
            aiResult.city,                // H(8): 城市
            aiResult.district || "",      // I(9): 區域
            "",                           // J(10): Google Maps 連結（下方 RichText 寫入）
            mapInfo.addressCellContent,   // K(11): 具體地址
            statusNote,                   // L(12): 狀態
            aiResult.usedModel,           // M(13): 使用模型
            imageFormula,                 // N(14): 首圖縮圖
            allUrlsList.join("\n"),       // O(15): 所有圖片連結
            tagsText,                     // P(16): 關鍵字標籤
            mapInfo.locationsJson         // Q(17): 地點JSON
          ]]);

          if (mapInfo.richTextValue) {
            sheet.getRange(rowNum, 10).setRichTextValue(mapInfo.richTextValue);
          }

          sheet.getRange(rowNum, 4, 1, 8).setWrap(true).setVerticalAlignment("top");
          sheet.getRange(rowNum, 7, 1, 3).setHorizontalAlignment("center");
          sheet.getRange(rowNum, 13).setHorizontalAlignment("center").setVerticalAlignment("top");

          if (imageFormula !== "") {
            sheet.setRowHeight(rowNum, 150);
          }

        } catch (err) {
          sheet.getRange(rowNum, 4, 1, 14).setValues([[
            "錯誤", "背景處理錯誤: " + err.toString(), "系統錯誤", "錯誤",
            "", "", "", "", "錯誤", "無", "", "", "", "[]"
          ]]);
        }

        break;
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function handleTemporaryRetry(sheet, rowNum, currentRetryCount, errorDetail) {
  var nextRetry = currentRetryCount + 1;
  var maxRetries = 8;
  var cooldownMinutesList = [2, 5, 10, 20, 30, 45, 60, 60];
  if (nextRetry <= maxRetries) {
    var waitMin = cooldownMinutesList[Math.min(nextRetry - 1, cooldownMinutesList.length - 1)];
    var nextRunSec = Math.floor(new Date().getTime() / 1000) + (waitMin * 60);
    sheet.getRange(rowNum, 5).setValue(
      "⏳ 遇尖峰負載或網路波動，將於 " + waitMin + " 分鐘後自動重試 (" + nextRetry + "/" + maxRetries + ")...\n" + errorDetail
    );
    sheet.getRange(rowNum, 12).setValue("待重試(" + nextRetry + "/" + maxRetries + ")@" + nextRunSec);
  } else {
    sheet.getRange(rowNum, 4, 1, 14).setValues([[
      "失敗", "跨時段連續重試 " + maxRetries + " 輪仍失敗：\n" + errorDetail, "AI 分析失敗", "失敗",
      "", "", "", "", "失敗", "無", "", "", "", "[]"
    ]]);
  }
}

function formatAccountHandle(rawAuthor) {
  if (!rawAuthor || rawAuthor === "未知") return "未知";
  var cleaned = String(rawAuthor).replace(/\s*-\s*wait[\s\S]*$/i, "").replace(/```[\s\S]*$/g, "").trim();
  var atMatch = cleaned.match(/@[A-Za-z0-9_.-]+/);
  if (atMatch) return atMatch[0];
  return cleaned.substring(0, 40);
}

function fetchThreadsContent(threadsUrl) {
  var canonical = cleanSocialUrl(resolveSocialRedirectUrl(threadsUrl));
  var mainMd = trimThreadsRelatedNoise(fetchStandardJinaContent(canonical, false));
  var embedMd = fetchStandardJinaContent(canonical + "/embed", false);

  if (isValidSocialMarkdown(mainMd)) {
    if (isValidSocialMarkdown(embedMd)) {
      return mainMd + "\n\n【嵌入頁與引用貼文補充】：\n" + embedMd;
    }
    return mainMd;
  }
  if (isValidSocialMarkdown(embedMd)) return embedMd;

  var browserMd = trimThreadsRelatedNoise(fetchStandardJinaContent(canonical, true));
  if (isValidSocialMarkdown(browserMd)) return browserMd;

  return fetchOpenGraphBotFallback(canonical);
}

function trimThreadsRelatedNoise(md) {
  if (!md) return "";
  var relIdx = md.indexOf("\nRelated threads\n");
  if (relIdx === -1) relIdx = md.indexOf("\nMore threads\n");
  if (relIdx !== -1) return md.substring(0, relIdx);
  return md;
}

function isValidSocialMarkdown(text) {
  if (!text || text.length < 80) return false;
  var stripped = text
    .replace(/Log in or sign up for Threads[\s\S]*$/i, "")
    .replace(/Title:.*\n/g, "")
    .replace(/URL Source:.*\n/g, "")
    .replace(/Markdown Content:/g, "")
    .trim();
  if (stripped.length < 40) return false;
  if (stripped.indexOf("accounts/login") !== -1 && stripped.length < 180) return false;
  return true;
}

function fetchOpenGraphBotFallback(targetUrl) {
  var botAgents = [
    "TelegramBot (like TwitterBot)",
    "facebookexternalhit/1.1 (+http://www.facebook.com/externalhit_uatext.php)"
  ];
  for (var i = 0; i < botAgents.length; i++) {
    try {
      var resp = UrlFetchApp.fetch(targetUrl, {
        "method": "get",
        "muteHttpExceptions": true,
        "headers": { "User-Agent": botAgents[i], "Accept-Language": "zh-TW,zh;q=0.9,en;q=0.8" }
      });
      if (resp.getResponseCode() === 200) {
        var html = resp.getContentText();
        var title = extractMetaContent(html, "og:title");
        var desc = extractMetaContent(html, "og:description");
        var img = extractMetaContent(html, "og:image");
        if (desc && desc.length > 15 && desc.indexOf("Log in") === -1) {
          var combined = "Title: " + title + "\nURL Source: " + targetUrl + "\n\n" + desc;
          if (img) combined += "\n\n![Cover](" + img + ")";
          return combined;
        }
      }
    } catch (e) {}
  }
  return "";
}

function extractMetaContent(html, propName) {
  var re1 = new RegExp('<meta[^>]+property=["\']' + propName + '["\'][^>]+content=["\']([^"\']+)["\']', 'i');
  var m1 = html.match(re1);
  if (m1) return decodeHtmlEntities(m1[1]);
  var re2 = new RegExp('<meta[^>]+content=["\']([^"\']+)["\'][^>]+property=["\']' + propName + '["\']', 'i');
  var m2 = html.match(re2);
  if (m2) return decodeHtmlEntities(m2[1]);
  return "";
}

function decodeHtmlEntities(str) {
  return String(str || "")
    .replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/&#x27;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">")
    .replace(/&#x([0-9A-Fa-f]+);/g, function(_, hex) { return String.fromCodePoint(parseInt(hex, 16)); })
    .replace(/&#(\d+);/g, function(_, dec) { return String.fromCodePoint(parseInt(dec, 10)); });
}

function fetchInstagramContent(igUrl) {
  var codeMatch = igUrl.match(/instagram\.com\/(?:p|reel|tv)\/([A-Za-z0-9_-]+)/);
  if (!codeMatch) return fetchStandardJinaContent(igUrl, false);
  var shortcode = codeMatch[1];
  var candidateUrls = [
    "https://www.instagram.com/p/" + shortcode + "/embed/captioned/",
    "https://www.instagram.com/p/" + shortcode + "/embed/",
    igUrl
  ];
  for (var i = 0; i < candidateUrls.length; i++) {
    var content = fetchStandardJinaContent(candidateUrls[i], false);
    if (content && content.length > 80 &&
        content.indexOf("accounts/login") === -1 &&
        content.indexOf("Log in to Instagram") === -1 &&
        content.indexOf("登入 Instagram") === -1) {
      return content;
    }
  }
  return fetchOpenGraphBotFallback(igUrl);
}

function fetchStandardJinaContent(targetUrl, useBrowserEngine) {
  var jinaUrl = "https://r.jina.ai/" + targetUrl;
  var headers = {
    "X-Return-Format": "markdown",
    "X-With-Images-Summary": "true",
    "X-Timeout": useBrowserEngine ? "25" : "20"
  };
  if (useBrowserEngine) headers["X-Engine"] = "browser";
  try {
    var jinaResponse = UrlFetchApp.fetch(jinaUrl, { "method": "get", "headers": headers, "muteHttpExceptions": true });
    return jinaResponse.getResponseCode() === 200 ? jinaResponse.getContentText() : "";
  } catch (e) {
    return "";
  }
}

function buildGoogleMapsData(locations) {
  if (!locations || locations.length === 0) {
    return { "richTextValue": null, "addressCellContent": "", "locationsJson": "[]" };
  }
  var addressLines = [];
  var validItems = [];

  for (var i = 0; i < locations.length; i++) {
    var loc = locations[i];
    var name = (loc.name || "").trim();
    var addr = (loc.address || "").trim();
    if (name.indexOf("http") !== -1 || addr.indexOf("http") !== -1) continue;
    if (name === "Instagram" || name === "Threads" || name === "YouTube") continue;

    var searchQuery = (name + " " + addr).trim();
    if (!searchQuery) continue;
    var mapsUrl = "https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(searchQuery);

    if (name && addr && addr !== name) {
      addressLines.push("📍 " + name + "：" + addr);
    } else {
      addressLines.push("📍 " + searchQuery);
    }

    validItems.push({
      "name": name || addr,
      "address": addr || name,
      "label": "🗺️ " + (name || addr),
      "mapsUrl": mapsUrl
    });
  }

  if (validItems.length === 0) {
    return { "richTextValue": null, "addressCellContent": "", "locationsJson": "[]" };
  }

  var fullText = "";
  var linkRanges = [];
  var cleanJsonArray = [];
  for (var j = 0; j < validItems.length; j++) {
    if (j > 0) fullText += "\n";
    var startIndex = fullText.length;
    fullText += validItems[j].label;
    var endIndex = fullText.length;
    linkRanges.push({ "start": startIndex, "end": endIndex, "url": validItems[j].mapsUrl });
    cleanJsonArray.push({ "name": validItems[j].name, "address": validItems[j].address, "mapsUrl": validItems[j].mapsUrl });
  }

  var richTextBuilder = SpreadsheetApp.newRichTextValue().setText(fullText);
  for (var k = 0; k < linkRanges.length; k++) {
    richTextBuilder.setLinkUrl(linkRanges[k].start, linkRanges[k].end, linkRanges[k].url);
  }

  return {
    "richTextValue": richTextBuilder.build(),
    "addressCellContent": addressLines.join("\n"),
    "locationsJson": JSON.stringify(cleanJsonArray)
  };
}

function analyzeYouTubeWithGemini(youtubeUrl) {
  var prompt =
    "【任務說明】\n" +
    "請完整觀看並聆聽這部 YouTube 影片的「語音旁白、對話、畫面文字（字幕/簡報/圖表）與操作示範」。\n\n" +
    "【欄位輸出要求】請用繁體中文輸出嚴格的 JSON 格式（不要包含 Markdown 粗體星號 **）：\n" +
    "- author（作者帳號）：僅提供頻道 Handle（如 @channel_id），無法辨識填「未知」。\n" +
    "- category（主題標籤）：從「美食」、「旅遊景點」、「食譜」、「3C科技」、「App工具」、「購物好物」、「健身運動」、「登山戶外」、「遊戲電玩」、「生活知識」、「其他」挑一。\n" +
    "- subject（貼文主旨）：16 個中文字以內。\n" +
    "- city（城市名稱）：如台北、新北、東京、京都、沖繩；無關填 \"\"。\n" +
    "- district（區域名稱）：行政區或知名商圈（如：板橋區、松山區、表參道、河原町、那霸市）；無關或無法判斷填 \"\"。\n" +
    "- tags（關鍵字標籤）：3 到 5 個精簡關鍵字陣列。\n" +
    "- locations（地點清單）：實體店家或景點名稱與具體街道地址；無關填 []。\n" +
    "- details（重點整理）：依「📋 影片完整重點整理」與「💡 核心結論」結構完整條列。";

  return callGeminiWithJsonSchema([
    { "text": prompt },
    { "fileData": { "fileUri": youtubeUrl } }
  ]);
}

function getYouTubeThumbnailUrl(url) {
  var videoId = "";
  if (url.indexOf("v=") !== -1) videoId = url.split("v=")[1].split("&")[0];
  else if (url.indexOf("youtu.be/") !== -1) videoId = url.split("youtu.be/")[1].split("?")[0];
  else if (url.indexOf("/shorts/") !== -1) videoId = url.split("/shorts/")[1].split("?")[0];
  return videoId ? "https://img.youtube.com/vi/" + videoId + "/hqdefault.jpg" : "";
}

function extractAndDownloadShortVideo(markdown) {
  var mp4Match = markdown.match(/(https?:\/\/[^\s"'\)\\]+\.mp4[^\s"'\)\\]*)/i);
  if (!mp4Match) return null;
  try {
    var vidResp = UrlFetchApp.fetch(mp4Match[1], { "muteHttpExceptions": true });
    if (vidResp.getResponseCode() === 200) {
      var bytes = vidResp.getBlob().getBytes();
      if (bytes.length > 0 && bytes.length < 15728640) {
        return { "inlineData": { "mimeType": "video/mp4", "data": Utilities.base64Encode(bytes) } };
      }
    }
  } catch (e) {}
  return null;
}

function summarizeStructuredWithGemini(markdownText, mediaParts, hasVideo) {
  var videoInstruction = hasVideo
    ? "【特別注意：已附帶實體短影音檔】請務必完整觀看並聆聽附帶的影片畫面、字幕與語音內容！\n"
    : "";

  var prompt =
    "【任務說明】\n" +
    "你是專業的資訊整理助手。請閱讀以下從社群媒體貼文擷取的文字與多媒體附件。\n" +
    videoInstruction + "\n" +
    "【欄位輸出要求】請用繁體中文輸出嚴格的 JSON 格式（不要包含 Markdown 粗體星號 **）：\n" +
    "- author（作者帳號）：僅提供原作者帳號 ID（如 @username），不要加解釋；無法辨識填「未知」。\n" +
    "- category（主題標籤）：從「美食」、「旅遊景點」、「食譜」、「3C科技」、「App工具」、「購物好物」、「健身運動」、「登山戶外」、「遊戲電玩」、「生活知識」、「其他」挑一。\n" +
    "- subject（貼文主旨）：嚴格限制在 16 個中文字以內。\n" +
    "- city（城市名稱）：如台北、新北、台南、東京、京都、沖繩；若與地點無關填 \"\"。\n" +
    "- district（區域名稱）：行政區、鄉鎮或知名商圈（如：板橋區、北投區、池袋、表參道、河原町、那霸市）；若無法判斷或無關填 \"\"。\n" +
    "- tags（關鍵字標籤）：提取 3 到 5 個搜尋關鍵字陣列（不含 # 號）。\n" +
    "- locations（地點清單）：明確提到的實體餐廳、店家或景點，包含 name 與具體街道 address；無關填 []。\n" +
    "- details（重點整理）：依「📋 完整重點整理」條列主文、圖片與前 5 則重點留言，最後附上「💡 核心結論」。\n\n" +
    "---\n【原始擷取資料如下】：\n" + markdownText.substring(0, 15000);

  return callGeminiWithJsonSchema([{ "text": prompt }].concat(mediaParts));
}

function callGeminiWithJsonSchema(parts) {
  var apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  var models = [
    "gemini-4-hydrogen",
    "gemini-3.8-flash",
    "gemini-3.5-flash",
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite"
  ];

  var payload = {
    "contents": [{ "parts": parts }],
    "generationConfig": {
      "responseMimeType": "application/json",
      "responseSchema": {
        "type": "OBJECT",
        "properties": {
          "author": { "type": "STRING" },
          "category": { "type": "STRING" },
          "subject": { "type": "STRING" },
          "city": { "type": "STRING" },
          "district": { "type": "STRING" },
          "tags": { "type": "ARRAY", "items": { "type": "STRING" } },
          "locations": {
            "type": "ARRAY",
            "items": {
              "type": "OBJECT",
              "properties": {
                "name": { "type": "STRING" },
                "address": { "type": "STRING" }
              },
              "required": ["name", "address"]
            }
          },
          "details": { "type": "STRING" }
        },
        "required": ["author", "category", "subject", "city", "district", "tags", "locations", "details"]
      }
    }
  };

  var options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  var lastError = "";
  var isTemporaryError = false;
  var backoffDelays = [2500];

  for (var m = 0; m < models.length; m++) {
    var currentModel = models[m];
    var endpoint = "https://generativelanguage.googleapis.com/v1beta/models/" + currentModel + ":generateContent?key=" + apiKey;

    for (var attempt = 0; attempt <= backoffDelays.length; attempt++) {
      try {
        var response = UrlFetchApp.fetch(endpoint, options);
        var statusCode = response.getResponseCode();
        var responseText = response.getContentText();

        if (statusCode === 200) {
          var json = JSON.parse(responseText);
          if (json.candidates && json.candidates[0] && json.candidates[0].content) {
            var parsed = JSON.parse(json.candidates[0].content.parts[0].text.trim());
            var rawSubject = (parsed.subject || "").replace(/\*\*/g, "").trim();
            return {
              "author": formatAccountHandle(parsed.author || "未知"),
              "category": (parsed.category || "其他").replace(/[\[\]\*\*]/g, "").trim(),
              "subject": rawSubject.length > 16 ? rawSubject.substring(0, 16) : rawSubject,
              "city": (parsed.city || "").trim(),
              "district": (parsed.district || "").trim(),
              "tags": parsed.tags || [],
              "locations": parsed.locations || [],
              "details": (parsed.details || "").replace(/\*\*/g, "").trim(),
              "usedModel": currentModel,
              "isTemporaryError": false
            };
          }
        }

        lastError = "[" + currentModel + "] HTTP " + statusCode + " " + responseText.substring(0, 120);
        if (statusCode === 503 || statusCode === 429 || statusCode === 500 || statusCode === 502 || statusCode === 504) {
          isTemporaryError = true;
          if (attempt < backoffDelays.length) {
            Utilities.sleep(backoffDelays[attempt]);
            continue;
          }
        } else {
          break;
        }
      } catch (fetchErr) {
        lastError = "[" + currentModel + "] Exception: " + fetchErr.toString();
        isTemporaryError = true;
        break;
      }
    }
  }

  return {
    "author": "失敗", "category": "失敗", "subject": "AI 分析失敗", "city": "", "district": "",
    "tags": [], "locations": [], "details": "AI 摘要生成失敗：" + lastError,
    "usedModel": "無（皆失敗）", "isTemporaryError": isTemporaryError
  };
}

function extractPostImages(markdown) {
  var regex = /!\[([^\]]*)\]\((https?:\/\/[^\s\)]+)\)/g;
  var match;
  var urls = [];
  while ((match = regex.exec(markdown)) !== null) {
    var altText = (match[1] || "").toLowerCase();
    var imgUrl = match[2];
    var lowerUrl = imgUrl.toLowerCase();
    if (altText.indexOf("profile picture") === -1 &&
        lowerUrl.indexOf("s150x150") === -1 &&
        lowerUrl.indexOf("s42x42") === -1 &&
        lowerUrl.indexOf("t1.6435-9") === -1 &&
        lowerUrl.indexOf("static.cdninstagram.com") === -1 &&
        lowerUrl.indexOf("www.threads.net") === -1 &&
        lowerUrl.indexOf("www.threads.com") === -1 &&
        lowerUrl.indexOf("www.instagram.com/p/") === -1 &&
        lowerUrl.indexOf("www.instagram.com/reel/") === -1 &&
        lowerUrl.indexOf("www.youtube.com") === -1 &&
        urls.indexOf(imgUrl) === -1) {
      urls.push(imgUrl);
    }
  }
  return urls.slice(0, 4);
}

function processImages(imageUrls) {
  var geminiParts = [];
  var permanentFirstImgUrl = "";
  var folder = getOrCreateImageFolder("Threads_IG_Images");

  for (var i = 0; i < imageUrls.length; i++) {
    try {
      var imgResp = UrlFetchApp.fetch(imageUrls[i], { "muteHttpExceptions": true });
      if (imgResp.getResponseCode() === 200) {
        var blob = imgResp.getBlob();
        var mimeType = blob.getContentType();
        if (mimeType && mimeType.indexOf("image/") === 0) {
          geminiParts.push({
            "inlineData": { "mimeType": mimeType, "data": Utilities.base64Encode(blob.getBytes()) }
          });
          if (i === 0) {
            var ext = mimeType.split("/")[1] || "jpg";
            blob.setName("post_" + new Date().getTime() + "." + ext);
            var file = folder.createFile(blob);
            file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
            permanentFirstImgUrl = "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w800";
          }
        }
      }
    } catch (e) {}
  }
  return { "geminiParts": geminiParts, "permanentFirstImgUrl": permanentFirstImgUrl };
}

function getOrCreateImageFolder(folderName) {
  var folders = DriveApp.getFoldersByName(folderName);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
}

function createJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
