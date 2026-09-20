require("dotenv").config();

const express = require("express");
const multer = require("multer");
const path = require("path");
const fs = require("fs");
const crypto = require("crypto");
const XLSX = require("xlsx");

const { TelegramClient } = require("telegram");
const { StringSession } = require("telegram/sessions");
const { CustomFile } = require("telegram/client/uploads");

const app = express();

const PORT = Number(process.env.PORT || 3000);
const API_ID = Number(process.env.API_ID);
const API_HASH = process.env.API_HASH;
const SESSION = process.env.SESSION;
const ADMIN_TOKEN = process.env.ADMIN_TOKEN;

if (!API_ID || !API_HASH || !SESSION || !ADMIN_TOKEN) {
    console.error("مقادیر API_ID / API_HASH / SESSION / ADMIN_TOKEN را در فایل .env تنظیم کن.");
    process.exit(1);
}

// حداقل تأخیر مجاز بین ارسال‌ها (به میلی‌ثانیه) — برای کاهش ریسک محدود شدن حساب.
const MIN_DELAY_MS = 3000;

/* -------------------------------------------------------------------------- */
/* Upload folders                                                              */
/* -------------------------------------------------------------------------- */

const uploadDir = path.join(__dirname, "uploads");
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir, { recursive: true });

/* -------------------------------------------------------------------------- */
/* Multer                                                                      */
/* -------------------------------------------------------------------------- */

const storage = multer.diskStorage({
    destination: (req, file, cb) => cb(null, uploadDir),
    filename: (req, file, cb) => {
        const ext = path.extname(file.originalname) || "";
        cb(null, `${Date.now()}-${crypto.randomBytes(6).toString("hex")}${ext}`);
    },
});

const upload = multer({
    storage,
    limits: { fileSize: 10 * 1024 * 1024 },
    fileFilter: (req, file, cb) => {
        const allowed = ["image/jpeg", "image/png", "image/webp", "image/gif"];
        if (!allowed.includes(file.mimetype)) {
            return cb(new Error("فقط فایل‌های تصویری (jpg, png, webp, gif) مجاز هستند."));
        }
        cb(null, true);
    },
});

const excelUpload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 20 * 1024 * 1024 },
    fileFilter: (req, file, cb) => {
        const ext = path.extname(file.originalname).toLowerCase();
        if (ext !== ".xlsx" && ext !== ".xls" && ext !== ".csv") {
            return cb(new Error("فقط فایل Excel با فرمت XLSX، XLS یا CSV مجاز است."));
        }
        cb(null, true);
    },
});

/* -------------------------------------------------------------------------- */
/* Telegram client                                                            */
/* -------------------------------------------------------------------------- */

const stringSession = new StringSession(SESSION);
const client = new TelegramClient(stringSession, API_ID, API_HASH, {
    connectionRetries: 5,
});

/* -------------------------------------------------------------------------- */
/* Express setup                                                              */
/* -------------------------------------------------------------------------- */

app.use(express.json({ limit: "5mb" }));
app.use(express.static(path.join(__dirname, "public")));

/* -------------------------------------------------------------------------- */
/* Auth                                                                        */
/* -------------------------------------------------------------------------- */

function authMiddleware(req, res, next) {
    const auth = req.headers.authorization || "";
    if (!auth.startsWith("Bearer ")) {
        return res.status(401).json({ success: false, error: "دسترسی غیرمجاز." });
    }
    const token = auth.substring(7);
    if (token !== ADMIN_TOKEN) {
        return res.status(403).json({ success: false, error: "رمز پنل اشتباه است." });
    }
    next();
}

/* -------------------------------------------------------------------------- */
/* Phone normalization                                                        */
/* -------------------------------------------------------------------------- */

function normalizePhone(value) {
    if (value === undefined || value === null) return "";

    let phone = String(value).trim();
    phone = phone.replace(/\s|-|\(|\)/g, "");

    // اعداد فارسی به انگلیسی
    phone = phone.replace(/[۰-۹]/g, (d) => String("۰۱۲۳۴۵۶۷۸۹".indexOf(d)));
    // اعداد عربی به انگلیسی
    phone = phone.replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)));

    if (phone.startsWith("00")) phone = "+" + phone.substring(2);
    if (!phone.startsWith("+")) {
        // اگر با کد کشور شروع نشده، فرض می‌کنیم نامعتبر است مگر با + شروع شود.
        return "";
    }

    if (!/^\+[1-9]\d{7,14}$/.test(phone)) return "";

    return phone;
}

/* -------------------------------------------------------------------------- */
/* Telegram text/caption limits                                              */
/* -------------------------------------------------------------------------- */

const TEXT_LIMIT = 4096;   // حداکثر طول یک پیام متنی معمولی
const CAPTION_LIMIT = 1024; // حداکثر طول کپشن روی عکس

/**
 * ارسال ایمن متن + عکس با رعایت محدودیت کاراکتر تلگرام.
 *
 * توجه: محدودیت ۱۰۲۴ کاراکتری کپشنِ روی عکس توسط خودِ سرورهای تلگرام اعمال می‌شود
 * و از طریق کد قابل حذف نیست. برای اینکه این محدودیت هیچ‌وقت باعث از دست رفتن یا
 * بریده‌شدن متن نشود، منطق زیر را داریم:
 *   - اگر متن کوتاه‌تر یا مساوی ۱۰۲۴ کاراکتر باشد: عکس با همان متن به‌عنوان کپشن ارسال می‌شود.
 *   - اگر متن طولانی‌تر از ۱۰۲۴ کاراکتر باشد: عکس بدون کپشن ارسال می‌شود و بلافاصله
 *     بعد از آن، کل متن (کامل و بدون هیچ بریدگی در ۱۰۲۴) به‌صورت یک یا چند پیام متنی
 *     جداگانه (هرکدام حداکثر ۴۰۹۶ کاراکتر) پشت سر عکس فرستاده می‌شود.
 */
async function sendSmart(entity, text, filePath) {
    const cleanText = text || "";

    if (!filePath) {
        // فقط متن — در صورت طولانی بودن، تکه‌تکه ارسال می‌شود.
        const chunks = splitText(cleanText, TEXT_LIMIT);
        for (const chunk of chunks) {
            await client.sendMessage(entity, { message: chunk });
        }
        return;
    }

    // عکس وجود دارد
    const buffer = fs.readFileSync(filePath);
    const customFile = new CustomFile(
        path.basename(filePath),
        buffer.length,
        filePath,
        buffer
    );

    if (cleanText.length <= CAPTION_LIMIT) {
        await client.sendFile(entity, {
            file: customFile,
            caption: cleanText,
            forceDocument: false,
        });
        return;
    }

    // متن طولانی‌تر از ظرفیت کپشن است: عکس بدون کپشن، و کل متن کامل به‌صورت پیام(های) جداگانه.
    await client.sendFile(entity, {
        file: customFile,
        forceDocument: false,
    });

    const textChunks = splitText(cleanText, TEXT_LIMIT);
    for (const chunk of textChunks) {
        await client.sendMessage(entity, { message: chunk });
    }
}


function splitText(text, limit) {
    if (!text) return [];
    const chunks = [];
    let remaining = text;
    while (remaining.length > 0) {
        if (remaining.length <= limit) {
            chunks.push(remaining);
            break;
        }
        // سعی می‌کنیم از نزدیک‌ترین خط‌جدید قبل از حد مجاز جدا کنیم تا وسط جمله قطع نشود.
        let cut = remaining.lastIndexOf("\n", limit);
        if (cut < limit * 0.5) cut = limit; // اگر خط‌جدید مناسبی نبود، دقیقاً سر حد برش بزن.
        chunks.push(remaining.slice(0, cut));
        remaining = remaining.slice(cut).trimStart();
    }
    return chunks;
}

/* -------------------------------------------------------------------------- */
/* Excel import                                                                */
/* -------------------------------------------------------------------------- */

app.post("/api/import-excel", authMiddleware, excelUpload.single("excel"), (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ success: false, error: "فایل Excel انتخاب نشده است." });
        }

        const workbook = XLSX.read(req.file.buffer, { type: "buffer" });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: "" });

        const numbers = [];
        const seen = new Set();

        for (const row of rows) {
            if (!row || row.length === 0) continue;
            const raw = row[0];
            const phone = normalizePhone(raw);
            if (!phone) continue;
            if (seen.has(phone)) continue;
            seen.add(phone);
            numbers.push(phone);
        }

        return res.json({ success: true, count: numbers.length, numbers });
    } catch (error) {
        console.error(error);
        return res.status(500).json({ success: false, error: error.message });
    }
});

/* -------------------------------------------------------------------------- */
/* Send one message (manual single send)                                     */
/* -------------------------------------------------------------------------- */

app.post("/api/send", authMiddleware, upload.single("photo"), async (req, res) => {
    let uploadedFile = null;

    try {
        const phone = normalizePhone(req.body.phone);
        const text = String(req.body.text || "");
        uploadedFile = req.file ? req.file.path : null;

        if (!phone) {
            return res.status(400).json({ success: false, status: "failed", error: "شماره تلفن معتبر نیست." });
        }

        if (!text && !uploadedFile) {
            return res.status(400).json({ success: false, status: "failed", phone, error: "متن یا عکس باید وجود داشته باشد." });
        }

        let entity;
        try {
            entity = await client.getInputEntity(phone);
        } catch (error) {
            return res.status(404).json({
                success: false,
                status: "not_found",
                phone,
                error: "این شماره برای حساب تلگرام قابل شناسایی نیست (احتمالاً تلگرام ندارد یا حریم خصوصی اجازه نمی‌دهد).",
            });
        }

        await sendSmart(entity, text, uploadedFile);

        return res.json({ success: true, status: "sent", phone, message: "ارسال با موفقیت انجام شد." });
    } catch (error) {
        console.error("SEND ERROR:", error);
        return res.status(500).json({
            success: false,
            status: "failed",
            phone: normalizePhone(req.body.phone),
            error: error.message || "خطای ناشناخته",
        });
    } finally {
        if (uploadedFile) {
            try { fs.unlinkSync(uploadedFile); } catch (_) {}
        }
    }
});

/* -------------------------------------------------------------------------- */
/* Batch sending job (count + delay, stoppable)                              */
/* -------------------------------------------------------------------------- */

const jobs = new Map(); // jobId -> job state

app.post("/api/batch/start", authMiddleware, upload.single("photo"), async (req, res) => {
    try {
        let numbers = [];
        try {
            numbers = JSON.parse(req.body.numbers || "[]");
        } catch (_) {
            numbers = [];
        }

        const text = String(req.body.text || "");
        const count = Math.max(1, Math.min(Number(req.body.count) || numbers.length, numbers.length));
        const delayMs = Math.max(MIN_DELAY_MS, Number(req.body.delayMs) || MIN_DELAY_MS);
        const photoPath = req.file ? req.file.path : null;

        if (!numbers.length) {
            return res.status(400).json({ success: false, error: "هیچ شماره‌ای برای ارسال وجود ندارد." });
        }

        if (!text && !photoPath) {
            return res.status(400).json({ success: false, error: "متن یا عکس باید وجود داشته باشد." });
        }

        const targetNumbers = numbers.slice(0, count).map(normalizePhone).filter(Boolean);

        const jobId = crypto.randomBytes(8).toString("hex");

        const job = {
            id: jobId,
            total: targetNumbers.length,
            processed: 0,
            results: [],
            status: "running", // running | stopped | done
            photoPath,
        };

        jobs.set(jobId, job);

        // اجرای پس‌زمینه ارسال
        runBatchJob(job, targetNumbers, text, delayMs).catch((err) => {
            console.error("Batch job error:", err);
            job.status = "done";
        });

        return res.json({ success: true, jobId, total: job.total });
    } catch (error) {
        console.error(error);
        return res.status(500).json({ success: false, error: error.message });
    }
});

async function runBatchJob(job, numbers, text, delayMs) {
    for (const phone of numbers) {
        if (job.status === "stopped") break;

        let result;
        try {
            let entity;
            try {
                entity = await client.getInputEntity(phone);
            } catch (e) {
                result = {
                    phone,
                    status: "not_found",
                    error: "شماره قابل شناسایی نیست یا تلگرام ندارد.",
                    time: new Date().toISOString(),
                };
                job.results.push(result);
                job.processed++;
                await sleep(delayMs);
                continue;
            }

            await sendSmart(entity, text, job.photoPath);

            result = { phone, status: "sent", error: "", time: new Date().toISOString() };
        } catch (error) {
            result = {
                phone,
                status: "failed",
                error: error.message || "خطای ناشناخته",
                time: new Date().toISOString(),
            };
        }

        job.results.push(result);
        job.processed++;

        await sleep(delayMs);
    }

    if (job.status !== "stopped") job.status = "done";

    if (job.photoPath) {
        try { fs.unlinkSync(job.photoPath); } catch (_) {}
    }
}

function sleep(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
}

app.get("/api/batch/status/:jobId", authMiddleware, (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job) return res.status(404).json({ success: false, error: "این عملیات یافت نشد." });

    return res.json({
        success: true,
        status: job.status,
        total: job.total,
        processed: job.processed,
        results: job.results,
    });
});

app.post("/api/batch/stop/:jobId", authMiddleware, (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job) return res.status(404).json({ success: false, error: "این عملیات یافت نشد." });

    job.status = "stopped";
    return res.json({ success: true });
});

/* -------------------------------------------------------------------------- */
/* Excel report                                                               */
/* -------------------------------------------------------------------------- */

app.post("/api/report", authMiddleware, (req, res) => {
    try {
        const results = Array.isArray(req.body.results) ? req.body.results : [];

        const reportRows = results.map((item, index) => {
            let statusText = "نامشخص";
            if (item.status === "sent") statusText = "ارسال شد";
            else if (item.status === "not_found") statusText = "شماره تلگرام ندارد / قابل شناسایی نیست";
            else if (item.status === "failed") statusText = "ارسال ناموفق";

            return {
                "ردیف": index + 1,
                "شماره": item.phone || "",
                "وضعیت": statusText,
                "توضیحات": item.error || "",
                "زمان": item.time ? new Date(item.time).toLocaleString("fa-IR") : "",
            };
        });

        const workbook = XLSX.utils.book_new();
        const worksheet = XLSX.utils.json_to_sheet(reportRows);
        worksheet["!cols"] = [{ wch: 8 }, { wch: 22 }, { wch: 34 }, { wch: 50 }, { wch: 22 }];
        XLSX.utils.book_append_sheet(workbook, worksheet, "گزارش ارسال");

        const buffer = XLSX.write(workbook, { type: "buffer", bookType: "xlsx" });

        res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        res.setHeader("Content-Disposition", 'attachment; filename="telegram-report.xlsx"');
        return res.send(buffer);
    } catch (error) {
        console.error(error);
        return res.status(500).json({ success: false, error: error.message });
    }
});

/* -------------------------------------------------------------------------- */
/* Error handler                                                              */
/* -------------------------------------------------------------------------- */

app.use((err, req, res, next) => {
    console.error(err);
    return res.status(400).json({ success: false, error: err.message || "خطای درخواست" });
});

/* -------------------------------------------------------------------------- */
/* Start                                                                       */
/* -------------------------------------------------------------------------- */

async function start() {
    console.log("Connecting to Telegram...");
    await client.connect();
    const me = await client.getMe();
    console.log(`Logged in as: ${me.firstName || ""} ${me.lastName || ""}`);

    app.listen(PORT, "0.0.0.0", () => {
        console.log(`Server running at http://0.0.0.0:${PORT}`);
    });
}

start().catch((error) => {
    console.error("Failed to start:", error);
    process.exit(1);
});
