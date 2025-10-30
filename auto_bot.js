/**
 * AUTO BOT (Google Sheet Trigger + Login + Captcha + Log + URL Check)
 * -------------------------------------------------------------------
 * Khi ô A2 = "RUN":
 *1️⃣ Xóa toàn bộ cột E (log cũ)
 * 2️⃣ Ghi ngày giờ vào B2, xóa C2 & D2
 * 3️⃣ Mở trình duyệt, nhập username & password
 * 4️⃣ Chụp captcha, upload qua Apps Script → dán vào Google Sheet
 * 5️⃣ Chờ nhập captcha tại D2 → điền & login
 * 6️⃣ Kiểm tra URL: nếu đúng "mypage" → DONE, nếu sai → ERROR
 * 💤 Ngoài khung giờ hoặc T7/CN → bot set A2 = "PENDING" và tự “ngủ” tới giờ làm việc tiếp theo
 */
// prettier-ignore

import { google } from "googleapis";
import puppeteer from "puppeteer";
import fs from "fs";
import { promises as fsPromises } from "fs";
import path from "path";
import { fileURLToPath } from "url";
import fetch from "node-fetch";

// ======= LOAD CONFIG =======
const CONFIG = JSON.parse(fs.readFileSync("./config.json", "utf8"));
const APPS_SCRIPT_URL = CONFIG.appsScriptUrl;
const SHEET_ID = CONFIG.sheetId;
const SHEET_NAME = CONFIG.sheetName;
const EXPECTED_URL = CONFIG.expectedUrl;
const { startHour, startMinute, endHour, endMinute } = CONFIG.activeTime;

// ======= CONSTANTS =======
const KEY_FILE = "./service-account-key.json";
const TRIGGER_CELL = "A2";
const TIME_CELL = "B2";
const IMAGE_CELL = "C2";
const CAPTCHA_CELL = "D2";
const LOG_START_ROW = 2;

const STATUS_RUN = "RUN";
const STATUS_DONE = "DONE";
const STATUS_ERROR = "ERROR";

const __filename = fileURLToPath(
    import.meta.url);
const __dirname = path.dirname(__filename);

let cachedAuth;
let logRow = LOG_START_ROW;

// =============== GOOGLE SHEET AUTH ===============
async function getAuthClient() {
    if (cachedAuth) return cachedAuth;
    cachedAuth = new google.auth.GoogleAuth({
        keyFile: KEY_FILE,
        scopes: ["https://www.googleapis.com/auth/spreadsheets"],
    });
    return cachedAuth;
}

async function getSheetsClient() {
    const auth = await getAuthClient();
    return google.sheets({ version: "v4", auth });
}

// =============== SHEET HANDLER ===============
async function readCell(range) {
    const sheets = await getSheetsClient();
    const res = await sheets.spreadsheets.values.get({
        spreadsheetId: SHEET_ID,
        range: `${SHEET_NAME}!${range}`,
    });
    //prettier-ignore
    return res.data.values ?.[0] ?.[0] ?? "";
}

async function writeCell(range, value, inputOption = "RAW") {
    const sheets = await getSheetsClient();
    await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID,
        range: `${SHEET_NAME}!${range}`,
        valueInputOption: inputOption,
        requestBody: {
            values: [
                [value]
            ]
        },
    });
}

// 🧹 Xóa toàn bộ cột E (log cũ)
async function clearLogs() {
    const sheets = await getSheetsClient();
    await sheets.spreadsheets.values.clear({
        spreadsheetId: SHEET_ID,
        range: `${SHEET_NAME}!E:E`,
    });
    logRow = LOG_START_ROW;
    console.log("🧹 Cleared old logs in column E");
}

// =============== LOG WRITER ===============
async function writeLog(message) {
    try {
        const sheets = await getSheetsClient();
        const range = `E${logRow}`;
        const timestamp = new Date().toLocaleTimeString("vi-VN");
        const fullMsg = `[${timestamp}] ${message}`;
        await sheets.spreadsheets.values.update({
            spreadsheetId: SHEET_ID,
            range: `${SHEET_NAME}!${range}`,
            valueInputOption: "RAW",
            requestBody: {
                values: [
                    [fullMsg]
                ]
            },
        });
        logRow++;
        console.log(fullMsg);
    } catch (err) {
        console.error("⚠️ Ghi log thất bại:", err.message);
    }
}

// =============== MAIN BOT FLOW ===============
async function autoRun() {
    let isProcessing = false;
    let hasLoggedReady = false;
    let hasSetPending = false;

    await clearLogs();
    await writeLog("🤖 Bot khởi động, đang theo dõi Google Sheet...");

    while (true) {
        try {
            const now = new Date();
            const day = now.getDay(); // 0=CN, 6=T7
            const hours = now.getHours();
            const minutes = now.getMinutes();

            const totalMinutes = hours * 60 + minutes;
            const start = startHour * 60 + startMinute;
            const end = endHour * 60 + endMinute;
            const isWithinTime = totalMinutes >= start && totalMinutes <= end;
            const isWeekend = (day === 0 || day === 6);

            // 👉 Nếu ngoài khung giờ hoặc cuối tuần
            if (isWeekend || !isWithinTime) {
                hasLoggedReady = false;

                if (!hasSetPending) {
                    await writeCell(TRIGGER_CELL, "PENDING");
                    await writeLog("⏰ Ngoài khung giờ hoặc là T7/CN — bot sẽ ngủ chờ tới giờ làm việc tiếp theo...");
                    hasSetPending = true;
                }

                // === Tính thời gian cần "ngủ"
                const nextWake = new Date(now);

                if (isWeekend || totalMinutes > end) {
                    // 👉 Sau giờ làm hoặc T7/CN → ngủ đến ngày làm việc kế tiếp
                    do {
                        nextWake.setDate(nextWake.getDate() + 1);
                    } while ([0, 6].includes(nextWake.getDay()));
                    nextWake.setHours(startHour, startMinute, 0, 0);
                } else if (totalMinutes < start) {
                    // 👉 Trước giờ làm (ví dụ 6h sáng) → chờ đến 7:00 hôm nay
                    nextWake.setHours(startHour, startMinute, 0, 0);
                }

                const sleepMs = nextWake.getTime() - now.getTime();
                const hoursSleep = (sleepMs / (1000 * 60 * 60)).toFixed(1);

                await writeLog(`😴 Bot sẽ tạm dừng ${hoursSleep} giờ, khởi động lại vào ${nextWake.toLocaleString("vi-VN")}`);
                await delay(sleepMs);
                hasSetPending = false;
                continue;
            }

            // === Trong khung giờ hợp lệ ===
            hasSetPending = false;
            if (!hasLoggedReady) {
                await writeLog("🤖 Bot sẵn sàng LOGIN...");
                await writeCell(TRIGGER_CELL, "DONE");
                hasLoggedReady = true;
            }

            const triggerValue = await readCell(TRIGGER_CELL);
            if (!isProcessing && triggerValue.trim().toUpperCase() === STATUS_RUN) {
                await writeLog("🤖 START LOGIN...");
                isProcessing = true;
                await clearLogs();
                const nowStr = new Date().toLocaleString("vi-VN");
                await writeCell(TIME_CELL, nowStr);
                await writeCell(IMAGE_CELL, "");
                await writeCell(CAPTCHA_CELL, "");

                let browser;
                try {
                    const {
                        username,
                        password,
                        targetUrl,
                        targetSelector,
                        usernameSelector,
                        passwordSelector,
                        captchaInputSelector,
                        loginButtonSelector,
                    } = CONFIG;

                    // === Mở trình duyệt ===
                    browser = await puppeteer.launch({
                        headless: false,
                        defaultViewport: null,
                        args: ["--window-size=1280,720"],
                    });

                    const page = await browser.newPage();
                    await page.goto(targetUrl, { waitUntil: "networkidle0" });

                    // === Nhập thông tin đăng nhập ===
                    await page.type(usernameSelector, username, { delay: 100 });
                    await page.type(passwordSelector, password, { delay: 100 });
                    await writeLog("✅ Nhập username & password xong");

                    // === Chụp captcha ===
                    const captcha = await page.waitForSelector(targetSelector, { timeout: 15000 });
                    const timestamp = new Date().toISOString().replace(/[:.]/g, "-");
                    const filename = `captcha_${timestamp}.png`;
                    const filepath = path.join(__dirname, filename);

                    const base64 = await captcha.screenshot({ encoding: "base64" });
                    await fsPromises.writeFile(filepath, Buffer.from(base64, "base64"));

                    // === Upload ảnh captcha ===
                    try {
                        const res = await fetch(APPS_SCRIPT_URL, {
                            method: "POST",
                            headers: { "Content-Type": "application/json" },
                            body: JSON.stringify({ base64, sheetName: SHEET_NAME, cell: "C2" }),
                        });
                        const result = await res.json();
                        if (result.status !== "success") {
                            await writeLog(`⚠️ Lỗi Apps Script: ${result.message}`);
                        }
                    } catch (err) {
                        await writeLog(`❌ Gửi ảnh captcha thất bại: ${err.message}`);
                    }

                    await fsPromises.unlink(filepath).catch(() => {});

                    // === Chờ nhập captcha ===
                    await writeLog("⌛ Đang chờ nhập mã captcha tại ô D2...");
                    let captchaValue = "";
                    while (true) {
                        captchaValue = await readCell(CAPTCHA_CELL);
                        if (captchaValue && captchaValue.trim().length > 0) break;
                        await delay(3000);
                    }

                    await writeLog(`✅ Nhận captcha từ D2: ${captchaValue}`);
                    await page.type(captchaInputSelector, captchaValue, { delay: 100 });
                    await page.click(loginButtonSelector);
                    await writeLog("🔐 Nhấn nút login, chờ phản hồi...");

                    await page.waitForNavigation({ waitUntil: "networkidle0", timeout: 3000 }).catch(() => {});
                    const currentURL = page.url();

                    if (currentURL.startsWith(EXPECTED_URL)) {
                        // === Chụp vùng content_welcome ===
                        try {
                            const welcomeDiv = await page.$(".content_welcome");
                            if (welcomeDiv) {
                                const base64 = await welcomeDiv.screenshot({ encoding: "base64" });
                                const res = await fetch(APPS_SCRIPT_URL, {
                                    method: "POST",
                                    headers: { "Content-Type": "application/json" },
                                    body: JSON.stringify({ base64, sheetName: SHEET_NAME, cell: "C2" }),
                                });
                                const result = await res.json();
                                if (result.status === "success")
                                    await writeLog("✅ Login thành công !!!");
                                else
                                    await writeLog(`⚠️ Lỗi Apps Script khi upload ảnh 'content_welcome': ${result.message}`);
                            } else {
                                await writeLog("⚠️ Không tìm thấy phần tử '.content_welcome' trên trang.");
                            }
                        } catch (err) {
                            await writeLog(`❌ Lỗi khi chụp 'content_welcome': ${err.message}`);
                        }
                        await writeCell(TRIGGER_CELL, STATUS_DONE);
                    } else {
                        const currentURL = page.url();
                        // ✅ Kiểm tra nếu URL thuộc trang câu hỏi (Question Page)
                        if (currentURL.startsWith("https://lucall.luvina.net/ots/")) {
                            await writeLog("📝 Page Question/Answer đang hiển thị  !!!");
                            await writeCell(TRIGGER_CELL, STATUS_DONE);
                        }
                        // ❌ Nếu URL khác hoàn toàn => login thất bại
                        else {
                            await writeLog(`❌ URL không đúng (${currentURL}), login thất bại!`);
                            await writeCell(TRIGGER_CELL, STATUS_ERROR);
                        }
                    }
                } catch (err) {
                    await writeLog(`❌ Lỗi: ${err.message}`);
                    await writeCell(IMAGE_CELL, `ERROR: ${err.message}`);
                    await writeCell(TRIGGER_CELL, STATUS_ERROR);
                } finally {
                    if (browser) await browser.close().catch(() => {});
                    isProcessing = false;
                }
            }
        } catch (err) {
            await writeLog(`⚠️ Lỗi không mong muốn: ${err.message}`);
        }

        await delay(6000);
    }
}

function delay(ms) {
    return new Promise((r) => setTimeout(r, ms));
}

// =============== TỰ PHỤC HỒI ===============
async function startBot() {
    while (true) {
        try {
            await writeLog(`🚀 Bot bắt đầu lại lúc ${new Date().toLocaleString("vi-VN")}`);
            await autoRun();
        } catch (err) {
            console.error("💀 Fatal error:", err);
            try {
                await writeLog(`💀 Fatal error: ${err.message}`);
            } catch {}
            console.log("🔁 Restarting bot sau 60 giây...");
            await delay(60000);
        }
    }
}

startBot();