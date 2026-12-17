// তরুণ ব্লাড ডোনেশন, সিলেট — API সংযোগের ঠিকানা
// ------------------------------------------------------------
// Google Apps Script ওয়েব অ্যাপ deploy করার পর পাওয়া /exec দিয়ে
// শেষ হওয়া URL-টি নিচের খালি জায়গায় বসান। উদাহরণ:
// const ROKTOSETU_API_URL = "https://script.google.com/macros/s/AKfycbz19xv54tciMkjPNAhr5Fr8fb9lyM1shQ86Wnhaic7YOfknJuoQ4C8qozF9LHLgoYG8Og/exec"; /* parent: নতুন Apps Script Web App URL এখানে বসাবেন */
//
// URL খালি ("") থাকলে ওয়েবসাইটটি "শীঘ্রই চালু হচ্ছে" (demo) অবস্থায়
// চলবে — তথ্যমূলক সব অংশ কাজ করবে, কিন্তু দাতা/আবেদনের তালিকা ও
// ফর্ম জমা দেওয়া চালু থাকবে না। কোনো ভুয়া তথ্য দেখানো হবে না।
// ------------------------------------------------------------
const ROKTOSETU_API_URL = "https://script.google.com/macros/s/AKfycbz19xv54tciMkjPNAhr5Fr8fb9lyM1shQ86Wnhaic7YOfknJuoQ4C8qozF9LHLgoYG8Og/exec"; /* parent: নতুন Apps Script Web App URL এখানে বসাবেন */

// ------------------------------------------------------------
// OneSignal push নোটিফিকেশন (ঐচ্ছিক)
// OneSignal dashboard থেকে App ID এনে নিচে বসান (parent বসাবেন)।
// খালি ("") থাকলে Admin panel-এর Push setup থেকে বসানো App ID
// backend (pushConfig) থেকে আসবে; সেটাও না থাকলে push SDK load
// হবে না — শুধু in-app/browser notification চলবে।
// ------------------------------------------------------------
const ROKTOSETU_ONESIGNAL_APP_ID = "";
