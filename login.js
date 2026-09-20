require("dotenv").config();

const { TelegramClient } = require("telegram");
const { StringSession } = require("telegram/sessions");
const input = require("input");

const apiId = Number(process.env.API_ID);
const apiHash = process.env.API_HASH;

if (!apiId || !apiHash) {
    console.error("لطفاً ابتدا API_ID و API_HASH را داخل فایل .env قرار بده.");
    process.exit(1);
}

const stringSession = new StringSession("");

async function main() {
    console.log("Connecting to Telegram...");

    const client = new TelegramClient(stringSession, apiId, apiHash, {
        connectionRetries: 5,
    });

    await client.start({
        phoneNumber: async () => await input.text("شماره تلگرام (با کد کشور، مثل +989121234567): "),
        password: async () => await input.text("رمز دو مرحله‌ای (اگر فعال است، وگرنه Enter بزن): "),
        phoneCode: async () => await input.text("کد ارسال‌شده توسط تلگرام: "),
        onError: (err) => console.log("Login error:", err),
    });

    console.log("\nLogin successful!\n");

    const session = client.session.save();

    console.log("SESSION STRING:");
    console.log(session);

    console.log("\nاین مقدار را داخل فایل .env مقابل SESSION= قرار بده.");
    console.log("⚠️ این مقدار را هرگز با کسی به اشتراک نگذار (حتی داخل چت با هوش مصنوعی)؛");
    console.log("   هر کسی این رشته را داشته باشد می‌تواند به‌جای تو وارد اکانت تلگرامت شود.");

    await client.disconnect();
    process.exit(0);
}

main().catch(console.error);
