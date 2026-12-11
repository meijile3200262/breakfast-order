// 美吉樂早餐｜中央雲端後端（Google Apps Script）
// 使用方式：
// 1. 將本檔完整貼入同一個 Apps Script 專案。
// 2. 將 ADMIN_KEY 改成至少 24 位、難以猜測的管理員密碼。
// 3. 執行 setup() 一次並完成授權。
// 4. 部署為網頁應用程式：執行身分「我」、存取權「所有人」。
// 5. 將部署網址填入前端 index.html 的 API_URL。
// 6. 若已有舊訂單，先備份試算表，再執行 fixOldPhoneNumbers() 一次。

const SHEET_NAME = "Orders";
const ARCHIVE_NAME = "CompletedOrders";
const PRODUCT_SHEET = "Products";

// 正式上線前務必更換成自己的長密碼（建議至少 24 個英數字元）。
const ADMIN_KEY = "I_dont_know";

const DEFAULT_PRODUCTS = [
  {id:1,name:"火腿蛋吐司",category:"經典早餐系列",price:55,emoji:"🥪",desc:"經典火腿搭配煎蛋"},
  {id:2,name:"鮪魚蛋吐司",category:"經典早餐系列",price:65,emoji:"🥪",desc:"香濃鮪魚與滑嫩雞蛋"},
  {id:3,name:"卡啦雞腿堡",category:"滿分堡系列",price:85,emoji:"🍔",desc:"酥脆雞腿排與生菜"},
  {id:4,name:"起司牛肉堡",category:"滿分堡系列",price:90,emoji:"🍔",desc:"牛肉排搭配濃郁起司"},
  {id:5,name:"原味蛋餅",category:"餅皮系列",price:35,emoji:"🥞",desc:"現煎酥香蛋餅"},
  {id:6,name:"玉米蛋餅",category:"餅皮系列",price:45,emoji:"🌽",desc:"玉米與雞蛋的好滋味"},
  {id:7,name:"豆漿",category:"飲料",price:25,emoji:"🥛",desc:"冰／溫"},
  {id:8,name:"紅茶",category:"飲料",price:20,emoji:"🧋",desc:"古早味紅茶"}
];

function setup() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty("SHEET_ID");
  let ss;

  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create("美吉樂早餐_中央雲端資料庫");
    id = ss.getId();
    props.setProperty("SHEET_ID", id);
  }

  let orders = ss.getSheetByName(SHEET_NAME);
  if (!orders) {
    orders = ss.getSheets()[0];
    orders.setName(SHEET_NAME);
    orders.appendRow(["訂單編號","建立時間","姓名","電話","取餐方式","取餐時間","備註","品項(JSON)","總額","狀態","桌號"]);
  }

  let archive = ss.getSheetByName(ARCHIVE_NAME);
  if (!archive) {
    archive = ss.insertSheet(ARCHIVE_NAME);
    archive.appendRow(["訂單編號","建立時間","姓名","電話","取餐方式","取餐時間","備註","品項(JSON)","總額","狀態","完成時間","桌號"]);
  }

  // 舊資料表相容：在既有欄位後補上桌號欄，不移動舊欄位。
  if (!orders.getRange(1, 11).getValue()) orders.getRange(1, 11).setValue("桌號");
  if (!archive.getRange(1, 12).getValue()) archive.getRange(1, 12).setValue("桌號");
  // 列印機串接：訂單表第 12 欄記錄「已列印時間」，避免重複列印。
  if (!orders.getRange(1, 12).getValue()) orders.getRange(1, 12).setValue("已列印時間");

  // 電話與取餐時間都以文字保存，避免試算表自動改格式。
  orders.getRange("D:D").setNumberFormat("@");
  archive.getRange("D:D").setNumberFormat("@");
  orders.getRange("F:F").setNumberFormat("@");
  archive.getRange("F:F").setNumberFormat("@");

  let products = ss.getSheetByName(PRODUCT_SHEET);
  if (!products) {
    products = ss.insertSheet(PRODUCT_SHEET);
    products.appendRow(["商品資料(JSON)"]);
    products.appendRow([JSON.stringify(DEFAULT_PRODUCTS)]);
  }

  Logger.log("商品圖片資料夾：" + imageFolder_().getUrl());
  Logger.log("中央資料庫：" + ss.getUrl());
}

// 商品圖片存放在雲端硬碟的「美吉樂_商品圖片」資料夾（第一次使用自動建立）。
function imageFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("IMAGE_FOLDER_ID");
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  const folder = DriveApp.createFolder("美吉樂_商品圖片");
  props.setProperty("IMAGE_FOLDER_ID", folder.getId());
  return folder;
}

function db_() {
  const id = PropertiesService.getScriptProperties().getProperty("SHEET_ID");
  if (!id) throw new Error("後端尚未初始化，請先在 Apps Script 執行 setup()");
  return SpreadsheetApp.openById(id);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function requireAdmin_(key) {
  if (!ADMIN_KEY || ADMIN_KEY === "請改成你自己的至少24位長密碼") {
    throw new Error("管理員尚未設定安全密碼，請先修改程式中的 ADMIN_KEY");
  }
  if (String(key || "") !== ADMIN_KEY) {
    throw new Error("管理員密碼錯誤");
  }
}

// 將台灣手機號碼統一為 09xxxxxxxx 共 10 碼。
// 接受：0912345678、0912-345-678、+886912345678、886912345678、912345678。
function normalizePhone_(value) {
  if (value === null || value === undefined || String(value).trim() === "") {
    throw new Error("請輸入手機號碼");
  }

  let phone = String(value).trim().replace(/\D/g, "");

  if (phone.startsWith("00886")) {
    phone = phone.slice(5);
  } else if (phone.startsWith("886")) {
    phone = phone.slice(3);
  }

  if (/^9\d{8}$/.test(phone)) {
    phone = "0" + phone;
  }

  if (!/^09\d{8}$/.test(phone)) {
    throw new Error("手機號碼格式錯誤，請輸入台灣 10 碼手機號碼（09xxxxxxxx）");
  }

  return phone;
}

// 舊訂單可能含格式不一致或非手機號碼；讀取時不讓單筆錯誤中斷整批查詢。
function safeNormalizePhone_(value) {
  try {
    return normalizePhone_(value);
  } catch (err) {
    return String(value || "").trim();
  }
}

// 商品資料可能分散在第 2 列的多個儲存格（A2、B2、C2…），
// 因為 Google 試算表單一儲存格上限為 50,000 字元。這裡把整列讀出來合併。
function readProducts_() {
  const sh = db_().getSheetByName(PRODUCT_SHEET);
  if (!sh || sh.getLastRow() < 2) return DEFAULT_PRODUCTS;
  const cols = Math.max(sh.getLastColumn(), 1);
  const cells = sh.getRange(2, 1, 1, cols).getValues()[0];
  const seen = new Set();
  const all = [];
  cells.forEach(raw => {
    if (!raw) return;
    const arr = JSON.parse(String(raw));
    if (!Array.isArray(arr)) return;
    arr.forEach(p => {
      if (p && !seen.has(p.id)) { seen.add(p.id); all.push(p); }
    });
  });
  return all.length ? all : DEFAULT_PRODUCTS;
}

function writeProducts_(items) {
  if (!Array.isArray(items)) throw new Error("商品資料格式錯誤");

  const clean = items.map(p => ({
    id: Number(p.id),
    name: String(p.name || "").slice(0, 80),
    category: String(p.category || "其他").slice(0, 30),
    price: Number(p.price),
    emoji: String(p.emoji || "🍽️").slice(0, 8),
    desc: String(p.desc || "").slice(0, 160),
    image: String(p.image || "").trim().slice(0, 500),
    en: String(p.en || "").slice(0, 120),
    note: String(p.note || "").slice(0, 300),
    tags: Array.isArray(p.tags) ? p.tags.map(t => String(t).slice(0, 30)).slice(0, 10) : [],
    // 今日售完：存「哪一天售完」，過了那天自動恢復販售
    soldOutDate: /^\d{4}-\d{2}-\d{2}$/.test(String(p.soldOutDate || "")) ? String(p.soldOutDate) : "",
    options: Array.isArray(p.options) ? p.options.map(g => ({
      name: String(g.name || "").slice(0, 60),
      required: g.required !== false,
      choices: Array.isArray(g.choices) ? g.choices.map(c => ({
        name: String(c.name || "").slice(0, 60),
        price: Number(c.price || 0)
      })).filter(c => c.name && Number.isFinite(c.price)) : []
    })).filter(g => g.name && g.choices.length) : []
  }));

  if (clean.some(p =>
    !Number.isInteger(p.id) || p.id <= 0 ||
    !p.name || !Number.isFinite(p.price) || p.price <= 0
  )) {
    throw new Error("商品 ID、名稱或價格不正確");
  }

  const ids = clean.map(p => p.id);
  if (new Set(ids).size !== ids.length) {
    throw new Error("商品 ID 不可重複");
  }

  // 每個儲存格各存一段完整的 JSON 陣列，單格控制在 40,000 字元內
  const sh = db_().getSheetByName(PRODUCT_SHEET);
  const LIMIT = 40000;
  const chunks = [];
  let cur = [], len = 2;
  clean.forEach(p => {
    const size = JSON.stringify(p).length + 1;
    if (cur.length && len + size > LIMIT) { chunks.push(cur); cur = []; len = 2; }
    cur.push(p); len += size;
  });
  if (cur.length || !chunks.length) chunks.push(cur);

  const lastCol = Math.max(sh.getLastColumn(), chunks.length, 1);
  sh.getRange(2, 1, 1, lastCol).clearContent();
  sh.getRange(2, 1, 1, chunks.length).setValues([chunks.map(c => JSON.stringify(c))]);
  return clean;
}

function normalizePickupTime_(value) {
  if (value === null || value === undefined || value === "") return "";

  if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "HH:mm");
  }

  if (typeof value === "number" && isFinite(value)) {
    const minutes = Math.round((((value % 1) + 1) % 1) * 24 * 60);
    return String(Math.floor(minutes / 60)).padStart(2, "0") + ":" +
      String(minutes % 60).padStart(2, "0");
  }

  const text = String(value).trim();
  const match = text.match(/(?:^|T|\s)(\d{1,2}):(\d{2})(?::\d{2})?/);
  if (match) return match[1].padStart(2, "0") + ":" + match[2];

  const oldDateMatch = text.match(/1899[^0-9]*(\d{1,2}):(\d{2})/);
  if (oldDateMatch) return oldDateMatch[1].padStart(2, "0") + ":" + oldDateMatch[2];

  return text;
}

function rowToOrder_(r, isArchive) {
  return {
    id: String(r[0]),
    createdAt: new Date(r[1]).toISOString(),
    name: String(r[2]),
    phone: safeNormalizePhone_(r[3]),
    pickup: String(r[4]),
    pickupTime: normalizePickupTime_(r[5]),
    tableNumber: String(isArchive ? (r[11] || "") : (r[10] || "")),
    note: String(r[6] || ""),
    items: JSON.parse(r[7] || "[]"),
    total: Number(r[8]),
    status: String(r[9]),
    printedAt: isArchive ? "" : String(r[11] || "")
  };
}

function rowsToOrders_(sh, isArchive) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn())
    .getValues()
    .filter(r => r[0])
    .map(r => rowToOrder_(r, isArchive));
}

// 一次性修復舊訂單電話：可辨識的台灣手機轉成 09xxxxxxxx。
// 無法辨識的資料保留原值，並寫入執行紀錄，不會擅自猜測。
function fixOldPhoneNumbers() {
  const ss = db_();
  const sheets = [SHEET_NAME, ARCHIVE_NAME];
  let fixed = 0;
  let invalid = 0;

  sheets.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;

    const range = sh.getRange(2, 4, sh.getLastRow() - 1, 1);
    const values = range.getValues();

    values.forEach((row, index) => {
      const original = row[0];
      if (original === "" || original === null) return;

      try {
        const normalized = normalizePhone_(original);
        if (String(original) !== normalized) {
          row[0] = normalized;
          fixed++;
        }
      } catch (err) {
        invalid++;
        Logger.log(name + " 第 " + (index + 2) + " 列電話格式不正確：" + original);
      }
    });

    range.setNumberFormat("@");
    range.setValues(values);
  });

  Logger.log("電話修復完成；已修復：" + fixed + "；無法辨識：" + invalid);
}

// 一次性修復舊訂單取餐時間，轉成純文字 HH:mm。
function fixOldPickupTimes() {
  const ss = db_();
  [SHEET_NAME, ARCHIVE_NAME].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;

    const range = sh.getRange(2, 6, sh.getLastRow() - 1, 1);
    const values = range.getValues().map(row => [normalizePickupTime_(row[0])]);
    range.setNumberFormat("@");
    range.setValues(values);
  });

  Logger.log("舊訂單取餐時間已轉成 HH:mm 純文字");
}

// ---------------- 今日售完／金額重算 ----------------
function todayTW_() {
  return Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd");
}

function isMultiGroup_(g) {
  return g.multi === true || g.name === "加料";
}

// 不相信顧客手機送來的價錢：依照目前的商品資料重新計算每一項和總額。
function priceItems_(items) {
  const byId = {};
  readProducts_().forEach(p => { byId[String(p.id)] = p; });
  const today = todayTW_();

  return items.map(it => {
    const p = byId[String(it.id)];
    if (!p) throw new Error("有餐點已下架，請重新整理菜單後再點");
    if (p.soldOutDate === today) throw new Error("「" + p.name + "」今日已售完，請從購物車移除後再送出");

    const qty = Number(it.qty);
    if (!Number.isInteger(qty) || qty < 1 || qty > 99) throw new Error("「" + p.name + "」數量不正確");

    const picked = Array.isArray(it.options) ? it.options : [];
    const groups = Array.isArray(p.options) ? p.options : [];
    const chosen = [];
    groups.forEach(g => {
      const mine = picked.filter(x => String(x.group) === String(g.name));
      if (g.required !== false && !mine.length) throw new Error("價格已更新：「" + p.name + "」需要選擇「" + g.name + "」");
      if (!isMultiGroup_(g) && mine.length > 1) throw new Error("價格已更新：「" + p.name + "」的「" + g.name + "」只能選一個");
      mine.forEach(x => {
        const c = (g.choices || []).find(c => String(c.name) === String(x.choice));
        if (!c) throw new Error("價格已更新：「" + p.name + "」的選項「" + x.choice + "」已調整");
        chosen.push({group: g.name, choice: c.name, price: Number(c.price || 0)});
      });
    });
    if (picked.some(x => !groups.some(g => String(g.name) === String(x.group)))) {
      throw new Error("價格已更新：「" + p.name + "」的選項已調整");
    }

    const unit = Number(p.price) + chosen.reduce((s, x) => s + x.price, 0);
    const optionText = Array.from(new Set(chosen.map(x => x.group)))
      .map(g => g + "：" + chosen.filter(x => x.group === g).map(x => x.choice).join("+")).join("、");
    return {
      id: p.id, name: p.name, price: unit, basePrice: Number(p.price), qty: qty,
      options: chosen, optionText: optionText,
      itemNote: String(it.itemNote || "").slice(0, 200)
    };
  });
}

function doGet(e) {
  try {
    const action = String((e && e.parameter && e.parameter.action) || "").toLowerCase();
    const ss = db_();

    if (action === "products") {
      return json_({ok: true, products: readProducts_()});
    }

    if (action === "myorders") {
      const phone = normalizePhone_(e.parameter.phone);
      const all = rowsToOrders_(ss.getSheetByName(SHEET_NAME))
        .concat(rowsToOrders_(ss.getSheetByName(ARCHIVE_NAME), true));

      return json_({
        ok: true,
        orders: all.filter(o => safeNormalizePhone_(o.phone) === phone)
          .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
      });
    }

    if (action === "orders") {
      requireAdmin_(e.parameter.adminKey);
      const all = rowsToOrders_(ss.getSheetByName(SHEET_NAME));
      return json_({
        ok: true,
        orders: all.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
      });
    }

    return json_({ok: true, message: "美吉樂早餐中央雲端 API 正常"});
  } catch (err) {
    return json_({ok: false, error: String(err.message || err)});
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = String(data.action || "");
    const ss = db_();

    if (action === "login") {
      requireAdmin_(data.adminKey);
      return json_({ok: true});
    }

    if (action === "newOrder") {
      // 不限制下單時間；只驗證顧客選擇的取餐時間。
      const o = data.order;

      if (!o || !o.id || !o.name || !o.phone ||
          !Array.isArray(o.items) || !o.items.length) {
        throw new Error("訂單資料不完整");
      }

      const pickup = String(o.pickup || "");
      // 內用不需要取餐時間；只有自取才檢查 06:30～12:30。
      const pickupTime = pickup === "內用" ? "" : String(o.pickupTime || "");
      if (pickup !== "內用" &&
          (!/^\d{2}:\d{2}$/.test(pickupTime) || pickupTime < "06:30" || pickupTime > "12:30")) {
        throw new Error("取餐時間僅限每日 06:30 至 12:30");
      }

      // 後端再次正規化，確保資料庫只存 10 碼手機。
      const phone = normalizePhone_(o.phone);

      // 依目前商品資料重算金額；和顧客畫面上的金額不同時，請顧客重新確認。
      const items = priceItems_(o.items);
      const total = items.reduce((s, x) => s + x.price * x.qty, 0);
      if (Number(o.total) !== total) {
        throw new Error("價格已更新：目前金額是 NT$" + total + "，請確認後再送出");
      }
      const tableNumber = pickup === "內用" ? String(o.tableNumber || "").trim().slice(0, 20) : "";
      if (pickup === "內用" && !tableNumber) throw new Error("內用訂單必須填寫桌號");

      // 同一支手機 30 秒內只允許成功送出一筆訂單。
      // 檢查與寫入都在 ScriptLock 內，避免多個請求同時通過。
      lock.waitLock(15000);
      const props = PropertiesService.getScriptProperties();
      const cooldownKey = "LAST_ORDER_" + phone;
      const nowMs = Date.now();
      const lastOrderMs = Number(props.getProperty(cooldownKey) || 0);
      const cooldownMs = 30 * 1000;
      const remainingMs = cooldownMs - (nowMs - lastOrderMs);
      if (remainingMs > 0) {
        const remainingSeconds = Math.ceil(remainingMs / 1000);
        throw new Error("同一支手機短時間內不能重複下單，請約 " + remainingSeconds + " 秒後再試");
      }

      const orderSheet = ss.getSheetByName(SHEET_NAME);
      if (!orderSheet) throw new Error("找不到訂單工作表，請先執行 setup()");

      orderSheet.appendRow([
        String(o.id),
        o.createdAt || new Date().toISOString(),
        String(o.name).slice(0, 80),
        phone,
        pickup,
        pickupTime,
        String(o.note || "").slice(0, 500),
        JSON.stringify(items),
        total,
        "新訂單",
        tableNumber
      ]);

      const lastRow = orderSheet.getLastRow();
      orderSheet.getRange(lastRow, 4).setNumberFormat("@");
      orderSheet.getRange(lastRow, 6).setNumberFormat("@");
      // 訂單成功寫入後才啟動冷卻時間；失敗的請求不會占用 30 秒。
      props.setProperty(cooldownKey, String(nowMs));

      return json_({ok: true, id: o.id, phone: phone, total: total});
    }

    requireAdmin_(data.adminKey);

    if (action === "orders") {
      const all = rowsToOrders_(ss.getSheetByName(SHEET_NAME));
      return json_({
        ok: true,
        orders: all.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
      });
    }

    // 列印程式印完後回報，之後不會再重複列印這筆訂單。
    if (action === "markPrinted") {
      lock.waitLock(15000);
      const sh = ss.getSheetByName(SHEET_NAME);
      if (!sh) throw new Error("找不到訂單工作表");
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = 1; i < ids.length; i++) {
        if (String(ids[i][0]) === String(data.id)) {
          sh.getRange(i + 1, 12).setValue(new Date().toISOString());
          return json_({ok: true});
        }
      }
      return json_({ok: true, missing: true}); // 訂單已被移走（完成/取消），視為成功
    }

    // 後台上傳商品照片：存到雲端硬碟、設成知道連結的人可檢視，回傳圖片網址。
    if (action === "uploadImage") {
      const b64 = String(data.data || "");
      if (!b64) throw new Error("沒有收到圖片");
      if (b64.length > 8000000) throw new Error("圖片太大，請換一張小一點的");
      const name = String(data.name || "product").replace(/[\\\/:*?"<>|]/g, "_").slice(0, 60) + ".jpg";
      const file = imageFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), "image/jpeg", name));
      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (e) {
        throw new Error("圖片已上傳，但無法設成公開檢視（帳號可能限制對外分享）");
      }
      return json_({ok: true, id: file.getId(), url: "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w800"});
    }

    if (action === "saveProducts") {
      const saved = writeProducts_(data.products);
      return json_({ok: true, products: saved});
    }

    if (action === "updateStatus") {
      lock.waitLock(15000);
      const sh = ss.getSheetByName(SHEET_NAME);
      if (!sh) throw new Error("找不到訂單工作表");

      const values = sh.getDataRange().getValues();

      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(data.id)) {
          const status = String(data.status || "");
          const allowed = ["新訂單", "製作中", "可取餐", "已完成", "已取消"];

          if (!allowed.includes(status)) throw new Error("不支援的訂單狀態");

          if (status === "已完成" || status === "已取消") {
            const archive = ss.getSheetByName(ARCHIVE_NAME);
            if (!archive) throw new Error("找不到歷史訂單工作表");

            const row = values[i].slice(0, 10);
            row[9] = status;
            row.push(new Date(), String(values[i][10] || ""));
            archive.appendRow(row);
            archive.getRange(archive.getLastRow(), 4).setNumberFormat("@");
            archive.getRange(archive.getLastRow(), 6).setNumberFormat("@");
            sh.deleteRow(i + 1);

            return json_({ok: true, archived: true, status: status});
          }

          sh.getRange(i + 1, 10).setValue(status);
          return json_({ok: true, archived: false});
        }
      }

      throw new Error("找不到訂單");
    }

    throw new Error("未知操作");
  } catch (err) {
    return json_({ok: false, error: String(err.message || err)});
  } finally {
    try {
      if (lock.hasLock()) lock.releaseLock();
    } catch (_) {}
  }
}
