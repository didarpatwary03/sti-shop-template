# Google Sheets শেয়ার্ড ব্যাকএন্ড সেটআপ (বাংলা) — শুধু একাধিক ফোনে একই ডেটা চাইলে

> এটা **ঐচ্ছিক**। শুধু `index.html` খুললেই দোকান চলবে। এই সেটআপ শুধু তখনই দরকার, যখন এক ফোনে বদলানো দাম/প্রোডাক্ট/অর্ডার অন্য ফোনেও দেখাতে চান।

## ফাইলগুলো (সব `shop-template` ফোল্ডারের ভেতরে, আলাদা ফোল্ডার নেই)

| ফাইল | কাজ |
|---|---|
| `google-sheets-Code.gs` | Apps Script কোড — Products / Orders / Customers / Payments / Settings ট্যাব বানায়, ওয়েব-অ্যাপ এন্ডপয়েন্ট দেয় |
| `google-sheets-admin.html` | Sheet-এর সাইডবার অ্যাডমিন প্যানেল |
| `google-sheets-appsscript.json` | Apps Script ম্যানিফেস্ট (Asia/Dhaka, Web app: anyone anonymous, execute as deployer) |

## ধাপে ধাপে

1. **কম্পিউটার/ল্যাপটপে** (অথবা ফোনে Chrome desktop mode-এ) Google Sheet খুলুন।
   > মোবাইল Sheets অ্যাপে Apps Script সেটআপ হয় না — সেটআপের জন্য কম্পিউটার লাগবে। সেটআপ হয়ে গেলে ফোন থেকেই সব চালানো যাবে।
2. Sheet-এ যান: **Extensions → Apps Script**।
3. `google-sheets-Code.gs` ফাইলের পুরো কোড কপি করে Apps Script এডিটরে বসান।
4. Apps Script-এ **+ → HTML** চাপুন, ফাইলের নাম দিন `admin` — ভেতরে `google-sheets-admin.html`-এর কোড বসান।
5. **Project Settings → appsscript.json** দেখান (Show "appsscript.json" manifest file in editor) — ভেতরে `google-sheets-appsscript.json`-এর কোড বসান।
6. Sheet-এ ফিরে নতুন মেনু থেকে **Setup Sheets** চালান — ৫টা ট্যাব তৈরি হবে: Products, Orders, Customers, Payments, Settings।
7. **Settings** ট্যাবে নিজের দোকানের নাম, ঠিকানা, মালিকের নাম, ফোন বসান।
8. নমুনা প্রোডাক্টগুলো নিজের পণ্য দিয়ে বদলে নিন।
9. **Deploy → New deployment → Web app** — Execute as: Me, Who has access: Anyone — Deploy চাপুন, ওয়েব-অ্যাপ URL কপি করুন।

## এরপর কী হবে

- ওয়েব-অ্যাপ URL-টাই দোকানের শেয়ার্ড ব্যাকএন্ড — সব ফোন সেই একই Sheet থেকে ডেটা পড়বে/লিখবে।
- অ্যাডমিন দাম বদলালে সব ফোনে নতুন দাম, অর্ডার আসলে সব ফোনে অর্ডার দেখা যাবে।
- Sheet-এ সরাসরি প্রোডাক্ট/দাম বদলানোও যাবে।
