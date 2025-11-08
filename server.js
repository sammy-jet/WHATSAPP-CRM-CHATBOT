/**
 * Full merged WhatsApp chatbot
 * - Combines previous features + smarter context, slot-filling, cart, synonyms, phone/email extraction,
 *   safer send (no typing_on), token-expiry detection, cron follow-ups, and Nodemailer (Office365).
 **/

const express = require("express");
const bodyParser = require("body-parser");
const axios = require("axios");
const mongoose = require("mongoose");
const cron = require("node-cron");
const nodemailer = require("nodemailer");
require("dotenv").config();

const app = express();
app.use(bodyParser.json());

// ----------------------
// Environment
// ----------------------
const VERIFY_TOKEN = process.env.VERIFY_TOKEN;
let ACCESS_TOKEN = process.env.ACCESS_TOKEN;
const PHONE_NUMBER_ID = process.env.PHONE_NUMBER_ID;
const MONGO_URI = process.env.MONGO_URI;
const EMAIL_USER = process.env.EMAIL_USER;
const EMAIL_PASS = process.env.EMAIL_PASS;
const HUMAN_AGENT_EMAIL = process.env.HUMAN_AGENT_EMAIL || EMAIL_USER;
const FOLLOWUP_DELAY_MINUTES = Number(process.env.FOLLOWUP_DELAY_MINUTES || 1);

// runtime token flag
let ACCESS_TOKEN_VALID = true;

// ----------------------
// Mongo / Models
// ----------------------
mongoose
  .connect(MONGO_URI, {
    useNewUrlParser: true,
    useUnifiedTopology: true,
    connectTimeoutMS: 10000,
    serverSelectionTimeoutMS: 10000,
  })
  .then(() => console.log("✅ Connected to MongoDB"))
  .catch((err) => {
    console.error("❌ MongoDB connection error:", err.message || err);
  });

const userSchema = new mongoose.Schema({
  phone: { type: String, unique: true },
  email: { type: String },
  phoneAlt: { type: String }, // alternative contact provided by user
  awaitingEmail: { type: Boolean, default: false },
  context: { type: mongoose.Schema.Types.Mixed, default: {} }, // intent, slots, lastOrderId, lastQuestion
  cart: { type: Array, default: [] }, // {item, quantity}
  lastMessage: { type: Date, default: Date.now },
  createdAt: { type: Date, default: Date.now },
  updatedAt: { type: Date, default: Date.now },
});

const orderSchema = new mongoose.Schema({
  user: { type: mongoose.Schema.Types.ObjectId, ref: "User" },
  details: String,
  status: { type: String, default: "pending" }, // pending, awaiting_verification, followed-up, completed, cancelled
  createdAt: { type: Date, default: Date.now },
  updatedAt: { type: Date, default: Date.now },
});

const inventorySchema = new mongoose.Schema({
  item: { type: String, required: true, unique: true },
  quantity: { type: Number, required: true, default: 0 },
  price: { type: Number, required: true, default: 0 },
}, { timestamps: true });

const User = mongoose.model("User", userSchema);
const Order = mongoose.model("Order", orderSchema);
const Inventory = mongoose.model("Inventory", inventorySchema);

// ----------------------
// Nodemailer: dynamic transporter (SendGrid preferred) + sendEmail wrapper
// ----------------------
let transporter = null;

async function createTransporter() {
  const SENDGRID_API_KEY = process.env.SENDGRID_API_KEY;
  try {
    if (SENDGRID_API_KEY) {
      transporter = nodemailer.createTransport({
        host: "smtp.sendgrid.net",
        port: 587,
        secure: false,
        auth: { user: "apikey", pass: SENDGRID_API_KEY },
        tls: { rejectUnauthorized: false },
        pool: true,
      });
      console.log("ℹ️ Using SendGrid SMTP transporter");
    } else if (EMAIL_USER && EMAIL_PASS) {
      transporter = nodemailer.createTransport({
        host: "smtp.office365.com",
        port: 587,
        secure: false,
        auth: { user: EMAIL_USER, pass: EMAIL_PASS },
        tls: { ciphers: "SSLv3", rejectUnauthorized: false },
        pool: true,
      });
      console.log("ℹ️ Using Office365 SMTP transporter");
    } else {
      console.warn("⚠️ No SMTP credentials present (SENDGRID_API_KEY or EMAIL_USER/EMAIL_PASS)");
      transporter = null;
      return;
    }

    // verify transporter
    await transporter.verify();
    console.log("✅ Email transporter verified");
  } catch (err) {
    console.error("❌ Email transporter verification failed:", err && err.message ? err.message : err);
  }
}

async function sendEmail({ from = EMAIL_USER, to, subject = "(no subject)", text = "", html }) {
  if (!to) throw new Error("No recipient (to) provided for sendEmail");
  if (!transporter) {
    console.warn("⚠️ transporter not initialized, attempting to create");
    await createTransporter();
    if (!transporter) throw new Error("No email transporter available");
  }
  const mailOptions = { from, to, subject, text, html };
  const maxAttempts = 3;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      const info = await transporter.sendMail(mailOptions);
      console.log(`📧 Email sent to ${to} (attempt ${attempt}): ${info.response || JSON.stringify(info)}`);
      return info;
    } catch (err) {
      console.error(`❌ Email send attempt ${attempt} failed:`, err && (err.response?.body || err.message) ? (err.response?.body || err.message) : err);
      // Do not retry on auth errors
      if (err && (err.code === "EAUTH" || err.response?.status === 535 || err.response?.status === 534)) throw err;
      if (attempt < maxAttempts) await new Promise((r) => setTimeout(r, 1000 * attempt));
    }
  }
  throw new Error("Failed to send email after retries");
}

// Initialize transporter at startup (fire-and-forget)
createTransporter().catch((e) => console.error("createTransporter error:", e && e.message ? e.message : e));

// ----------------------
// Utility: NLP helpers
// ----------------------
const synonyms = {
  yam: ["yam", "yams", "tuber", "tubers"],
  rice: ["rice", "bag", "bags", "sack", "sacks"],
  tv: ["tv", "television", "telly"],
  phone: ["phone", "phones", "mobile", "cellphone"],
  laptop: ["laptop", "pc", "computer"],
  pepper: ["pepper", "peppercorn", "spice"],
};

const pricesFallback = {
  yam: 1200,
  rice: 35000,
  phone: 80000,
  tv: 150000,
  laptop: 250000,
  pepper: 500,
};

function normalizeText(s = "") {
  return s.trim().toLowerCase();
}

function extractEmail(text) {
  const m = text.match(/[\w.+-]+@[\w-]+\.[\w.-]+/i);
  return m ? m[0] : null;
}

function extractPhone(text) {
  // Look for +234 or 0 or plain sequences of 7-15 digits
  const m = text.match(/(\+?\d{7,15})/);
  return m ? m[1] : null;
}

function extractOrderId(text) {
  const m = text.match(/(?:#|order\s*id[:\s]?)([A-Za-z0-9-]{4,})/i);
  return m ? m[1] : null;
}

function detectItem(text) {
  const t = normalizeText(text);
  for (const [canon, variants] of Object.entries(synonyms)) {
    for (const v of variants) {
      if (t.includes(v)) return canon;
    }
  }
  // last fallback: pick direct known tokens
  const m = t.match(/\b(yam|rice|tv|phone|laptop|pepper)\b/i);
  return m ? m[1].toLowerCase().replace(/s$/, "") : null;
}

function extractQuantityAndItem(text) {
  const t = normalizeText(text);

  // gather all numbers, pick the largest (handles "10 2 bars" => 10)
  const nums = (t.match(/\d+/g) || []).map((n) => parseInt(n, 10));
  let quantity = nums.length ? Math.max(...nums) : null;

  // try "5 tubers of yam" or "3kg rice" or "2 bars of yam"
  const explicit = t.match(/(\d+)\s*(kg|kgs|tubers|tuber|bags|bag|pieces|pcs|bars|bar)?\s*(?:of\s+)?([a-zA-Z0-9\s]+)/i);
  if (explicit) {
    quantity = parseInt(explicit[1], 10);
    const after = explicit[3] || "";
    const item = detectItem(after);
    if (item) return { quantity, item };
  }

  // Word-based numbers: "five tubers of yam"
  const wordNum = t.match(/\b(one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|twenty|thirty|forty|fifty)\b/i);
  if (wordNum && !quantity) {
    const map = {
      one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10,
      eleven: 11, twelve: 12, twenty: 20, thirty: 30, forty: 40, fifty: 50,
    };
    quantity = map[wordNum[1].toLowerCase()] || quantity;
  }

  // detect item if not found yet
  const item = detectItem(t);

  return { quantity, item: item || null };
}

// quick yes/no detection
function isAffirmative(text) {
  return /^\s*(yes|y|yeah|yep|sure|of course|absolutely|ok|fine|please|proceed)\b/i.test(text);
}
function isNegative(text) {
  return /^\s*(no|nah|nope|not)\b/i.test(text);
}

// Add: Hugging Face intent classifier (label intents)
async function analyzeIntent(text) {
  const HF_API_KEY = process.env.HF_API_KEY || process.env.HUGGINGFACE_API_KEY;
  // Make model configurable via env; use a faster default suitable for zero-shot classification
  const MODEL = process.env.HF_MODEL || "typeform/distilbert-base-uncased-mnli";
  const API_URL = `https://api-inference.huggingface.co/models/${MODEL}`;

  const candidate_labels = [
    "order",
    "complaint",
    "greeting",
    "price inquiry",
    "product availability",
    "refund request",
    "payment confirmation",
    "delivery question",
    "other"
  ];

  if (!HF_API_KEY) {
    console.warn("⚠️ HF API key not set, skipping intent analysis");
    return "other";
  } 
  try {
    const response = await axios.post(
      API_URL,
      { inputs: text, parameters: { candidate_labels } },
      { headers: { Authorization: `Bearer ${HF_API_KEY}`, "Content-Type": "application/json" }, timeout: 20000 }
    );

    const { labels, scores } = response.data || {};
    const topLabel = labels?.[0] || "other";
    const confidence = scores?.[0] || 0;
    console.log(`🧠 NLP intent detected: ${topLabel} (${(confidence * 100).toFixed(1)}%)`);
    return topLabel;
  } catch (err) {
    console.error("❌ NLP analysis failed:", err.response?.data || err.message);
    return "other";
  }
}

// ----------------------
// Messaging helpers (no typing_on)
// ----------------------
async function sendMessageRaw(to, body) {
  if (!ACCESS_TOKEN_VALID) {
    console.warn("⚠️ ACCESS_TOKEN_VALID=false: skipping send");
    return { ok: false, reason: "token_invalid" };
  }

  const url = `https://graph.facebook.com/v23.0/${PHONE_NUMBER_ID}/messages`;
  try {
    const resp = await axios.post(
      url,
      { messaging_product: "whatsapp", to, text: { body } },
      { headers: { Authorization: `Bearer ${ACCESS_TOKEN}`, "Content-Type": "application/json" }, timeout: 15000 }
    );
    return { ok: true, data: resp.data };
  } catch (err) {
    const status = err?.response?.status;
    const data = err?.response?.data;
    console.error("❌ sendMessageRaw error:", status, data?.error?.message || err.message);
    if (status === 401) {
      ACCESS_TOKEN_VALID = false;
      try {
        await sendEmail({
          to: HUMAN_AGENT_EMAIL,
          subject: "WhatsApp bot: ACCESS_TOKEN expired/invalid",
          text: `Bot failed to send message due to invalid/expired access token.\nError: ${data?.error?.message || "unknown"}`,
        });
        console.log("📧 Admin notified about access token expiry");
      } catch (mailErr) {
        console.error("❌ Failed to email admin about token issue:", mailErr && mailErr.message ? mailErr.message : mailErr);
      }
    }
    return { ok: false, status, data };
  }
}

async function sendMessageWithDelay(to, body, delayMs = 900) {
  // jitter to feel more natural
  const jitter = Math.floor(Math.random() * 700);
  const total = Math.max(500, delayMs + jitter);
  await new Promise((r) => setTimeout(r, total));
  return await sendMessageRaw(to, body);
}

// ----------------------
// Order / conversation helpers
// ----------------------
async function saveUserSafe(user) {
  user.updatedAt = new Date();
  try {
    return await user.save();
  } catch (err) {
    console.error("❌ saveUserSafe error:", err.message);
    // fallback: partial update
    try {
      await User.updateOne(
        { _id: user._id },
        { $set: { email: user.email, phoneAlt: user.phoneAlt, context: user.context, cart: user.cart, awaitingEmail: user.awaitingEmail, lastMessage: user.lastMessage, updatedAt: new Date() } }
      );
    } catch (e) {
      console.error("❌ fallback update failed:", e.message);
    }
  }
}

async function startOrderFlow(user, extracted = {}) {
  user.context = user.context || {};
  user.context.intent = "place_order";
  user.context.slots = user.context.slots || {};

  if (extracted.quantity) user.context.slots.quantity = extracted.quantity;
  if (extracted.item) user.context.slots.item = extracted.item;

  // If user already has cart items, we keep flow to add more
  const missing = [];
  if (!user.context.slots.quantity) missing.push("quantity");
  if (!user.context.slots.item) missing.push("item");

  if (missing.length === 0) {
    // all slots present -> add to cart (not immediately finalize unless checkout)
    const qty = user.context.slots.quantity;
    const item = user.context.slots.item;
    user.cart = user.cart || [];
    user.cart.push({ item, quantity: qty });
    user.context.lastAdded = { item, quantity: qty };
    user.context.slots = {};
    user.context.intent = "awaiting_more_or_checkout";
    await saveUserSafe(user);

    await sendMessageWithDelay(user.phone, `🛒 Added ${qty} ${item}${qty > 1 ? "s" : ""} to your cart. Would you like to add another item or 'checkout'?`);
    return;
  } else {
    // ask for missing info
    await saveUserSafe(user);
    if (missing.length === 1) {
      const slot = missing[0];
      if (slot === "quantity") {
        await sendMessageWithDelay(user.phone, "How many would you like?");
      } else {
        await sendMessageWithDelay(user.phone, "Which item would you like? (e.g., yam, rice, phone)");
      }
    } else {
      await sendMessageWithDelay(user.phone, "Please tell me what and how many you'd like (e.g., '2 bags of rice')");
    }
    return;
  }
}

// finalize checkout (cart -> order)
async function checkoutCart(user) {
  const cart = user.cart || [];
  if (!cart.length) {
    await sendMessageWithDelay(user.phone, "🛒 Your cart is empty. Tell me what you'd like to buy (e.g., '3 tubers of yam').");
    return;
  }

  // Build order summary with prices
  let summaryLines = [];
  let total = 0;
  for (const c of cart) {
    const stock = await Inventory.findOne({ item: c.item });
    const pricePerItem = stock?.price || pricesFallback[c.item] || 0;
    const lineTotal = pricePerItem * c.quantity;
    total += lineTotal;
    summaryLines.push(`${c.quantity} × ${c.item} @ ₦${pricePerItem} each = ₦${lineTotal}`);
  }
  const summaryText = summaryLines.join("\n");

  // Send price breakdown and total
  await sendMessageWithDelay(
    user.phone,
    `🧾 Order summary:\n${summaryText}\n\nTotal: ₦${total}\n\nPlease make payment to:\nAccount Number: 1234567890\nAccount Name: ENO STORES\nBank: GTBank\n\nAfter payment reply 'PAID' and upload proof so we can confirm.`
  );

  // Create order in DB
  const order = await Order.create({ user: user._id, details: summaryText, status: "pending" });
  user.context = user.context || {};
  user.context.lastOrderId = order._id.toString();
  user.cart = [];
  user.context.intent = "awaiting_payment";
  await saveUserSafe(user);

  // Send email confirmation (best-effort)
  try {
    await sendEmail({
      to: user.email || HUMAN_AGENT_EMAIL,
      subject: "New Order Received",
      text: `We received your order:\n${summaryText}\nTotal: ₦${total}\nPlease make payment to the provided account.`,
    });
    console.log("📧 Order confirmation email sent");
  } catch (e) {
    console.error("❌ Email send error:", e && e.message ? e.message : e);
  }
}

// ----------------------
// Message handling / routing
// ----------------------
async function handleMessage(from, text) {
  const normalized = normalizeText(text || "");
  let user = await User.findOne({ phone: from });
  if (!user) {
    try {
      user = await User.create({ phone: from });
    } catch (e) {
      user = await User.findOne({ phone: from });
      if (!user) throw e;
    }
  }

  user.lastMessage = new Date();
  user.context = user.context || {};
  user.cart = user.cart || [];

   try {
    const intentLabel = await analyzeIntent(text || normalized);
    user.context.nlpLabel = intentLabel;
  } catch (e) {
    console.warn("NLP labeling failed:", e && e.message ? e.message : e);
    user.context.nlpLabel = "other";
  }


  // 1. Short greetings
  if (/^(hi|hello|hey|greetings|sup|yo|hola|howdy)\b/i.test(normalized)) {
    await sendMessageWithDelay(from, "👋 Hello! How can I help you today?");
    return;
  }

  // 2. Email submission
  const email = extractEmail(text);
  if (email) {
    user.email = email;
    if (user.awaitingEmail) {
      user.awaitingEmail = false;
      await saveUserSafe(user);
      await sendMessageWithDelay(from, `✅ Thank you for submitting your email (${email}). We'll update you on your order.`);
      return;
    } else {
      await saveUserSafe(user);
      await sendMessageWithDelay(from, `✅ Thanks! We've saved your email: ${email}`);
      return;
    }
  }

  // 3. Phone number submission (for sales manager)
  const phoneNum = extractPhone(text);
  if (phoneNum && user.context && user.context.expectingPhoneFor === "sales_manager") {
    user.phoneAlt = phoneNum;
    user.context.expectingPhoneFor = null;
    await saveUserSafe(user);
    await sendMessageWithDelay(from, `📞 Got it — we've saved ${phoneNum} as your contact number. We'll request a callback.`);
    return;
  }

  // 4. Greetings with order intent
  if (/good (morning|afternoon|evening)/i.test(text)) {
    const time = RegExp.$1;
    if (/\b(order|buy|purchase|want)\b/i.test(text)) {
      await sendMessageWithDelay(from, `🌞 Good ${time}! What would you like to order?`);
      return;
    } else {
      await sendMessageWithDelay(from, `🌞 Good ${time}! How can we help you today?`);
      return;
    }
  }

 // 5a. Order intent without item/quantity (all possible phrasings)
if (
  /\b(i want to order|i want to place an order|i'd like to order|i'd like to place an order|i wish to order|i wish to place an order|can i order|can i place an order|order please|place an order|i want something|i want to buy something|i want to buy|i'd like to buy|i'd like something|i want to make an order|i'd like to make an order|i want to make a purchase|i'd like to make a purchase)\b/i.test(normalized)
) {
  user.context = user.context || {};
  user.context.intent = "place_order";
  user.context.slots = user.context.slots || {};
  await saveUserSafe(user);
  await sendMessageWithDelay(from, "Great! What would you like to order?");
  return;
}

// 5b. Multi-turn order flow (context)
if (user.context && (user.context.intent === "place_order" || user.context.intent === "awaiting_more_or_checkout")) {
  const extracted = extractQuantityAndItem(text);

  // If only item is present (e.g., "I want yams")
  if (extracted.item && !extracted.quantity) {
    user.context.slots = user.context.slots || {};
    user.context.slots.item = extracted.item;
    await saveUserSafe(user);
    await sendMessageWithDelay(from, `How many ${extracted.item}s would you like?`);
    return;
  }

  // If only quantity is present
  if (extracted.quantity && !extracted.item) {
    user.context.slots = user.context.slots || {};
    user.context.slots.quantity = extracted.quantity;
    await saveUserSafe(user);
    await sendMessageWithDelay(from, "Which item would you like?");
    return;
  }

  // If both are present
  if (extracted.quantity && extracted.item) {
    await startOrderFlow(user, extracted);
    return;
  }

  // If user says checkout/pay/payment
  if (/checkout|pay|payment/i.test(normalized)) {
    await checkoutCart(user);
    return;
  }

  // If user says something negative
  if (isNegative(text)) {
    await saveUserSafe(user);
    await sendMessageWithDelay(from, "Okay — when you're ready you can say 'checkout' to complete your order.");
    return;
  }
}

  // 6. Explicit order intent (quantity + item)
  if (/\b(order|i want|i'd like|i want to buy|i want to order|buy|purchase)\b/i.test(text) && /\d+/.test(text)) {
    const extracted = extractQuantityAndItem(text);
    if (extracted && extracted.item && extracted.quantity) {
      user.cart.push({ item: extracted.item, quantity: extracted.quantity });
      await saveUserSafe(user);

      // Get price per item from inventory or fallback
      const stock = await Inventory.findOne({ item: extracted.item });
      const pricePerItem = stock?.price || pricesFallback[extracted.item] || 0;
      const totalPrice = pricePerItem * extracted.quantity;

      // 1. Show price per item
      await sendMessageWithDelay(from, `🛒 ${extracted.item.charAt(0).toUpperCase() + extracted.item.slice(1)} price: ₦${pricePerItem} each.`);

      // 2. Show total price
      await sendMessageWithDelay(from, `Total for ${extracted.quantity} ${extracted.item}${extracted.quantity > 1 ? "s" : ""}: ₦${totalPrice}`);

      // 3. Show order received/payment instructions
      await sendMessageWithDelay(
        from,
        `✅ Order received.\n\n💳 Please make payment to:\nAccount Number: 1234567890\nAccount Name: ENO STORES\nBank: GTBank\n\nAfter payment reply 'PAID' and upload proof so we can confirm.`
      );

      // 4. Send email confirmation (best-effort)
      try {
        await sendEmail({
          to: user.email || HUMAN_AGENT_EMAIL,
          subject: "New Order Received",
          text: `We received your order: ${extracted.quantity} ${extracted.item}(s) for ₦${totalPrice}. Please make payment to the provided account.`,
        });
        console.log("📧 Order confirmation email sent");
      } catch (e) {
        console.error("❌ Email send error:", e && e.message ? e.message : e);
      }
      return;
    } else {
      await sendMessageWithDelay(from, "Got it. Could you tell me the quantity and item (e.g., '5 tubers of yam')?");
      return;
    }
  }

  // 7. Inventory check / "Do you have"
  if (/\b(do you have|in stock|available|can i get)\b/i.test(text)) {
    if (/\b(discount|promo|offer)\b/i.test(text)) {
      await sendMessageWithDelay(from, "🎉 Yes — we often run promos. What product are you interested in for a bulk discount?");
      return;
    }
    const explicit = text.match(/(\d+)\s+([a-zA-Z]+)/i);
    const itemOnly = detectItem(text);
    if (explicit) {
      const quantity = parseInt(explicit[1], 10);
      const item = detectItem(explicit[2]) || explicit[2].toLowerCase();
      const stock = await Inventory.findOne({ item });
      if (stock && stock.quantity >= quantity) {
        await sendMessageWithDelay(from, `✅ Yes, we have ${quantity} ${item}(s) in stock. Would you like to place an order?`);
      } else if (stock) {
        await sendMessageWithDelay(from, `⚠️ We only have ${stock.quantity} ${item}(s) left in stock.`);
      } else {
        await sendMessageWithDelay(from, `❌ Sorry, we don’t currently stock ${item}.`);
      }
      return;
    } else if (itemOnly) {
      const stock = await Inventory.findOne({ item: itemOnly });
      const price = stock?.price || pricesFallback[itemOnly] || "N/A";
      if (stock) {
        await sendMessageWithDelay(from, `👍 Yes, we have ${itemOnly} in stock. Price: ₦${price}. Would you like to place an order?`);
      } else {
        await sendMessageWithDelay(from, `👍 Yes, we have ${itemOnly} in stock.`);
      }
      return;
    } else {
      await sendMessageWithDelay(from, "🤔 Could you specify the item you’re asking about? (e.g. 'Do you have 5 tubers of yam?')");
      return;
    }
  }

  // 8. Payment confirmation
  if (/^\s*(paid|i paid|payment made|i have paid)\b/i.test(text)) {
    const lastOrder = await Order.findOne({ user: user._id }).sort({ createdAt: -1 });
    if (lastOrder) {
      lastOrder.status = "awaiting_verification";
      lastOrder.updatedAt = new Date();
      await lastOrder.save();
    }
    user.awaitingEmail = true;
    user.context = {};
    await saveUserSafe(user);
    await sendMessageWithDelay(from, "✅ Thanks, we've noted your payment and we'll confirm shortly. To keep you updated, please share your email address.\n\n Please submit transaction receipt if you haven't already.");
    return;
  
  }

  // 9. Track / status
  if (/\b(track|where is my order|status|tracking)\b/i.test(text)) {
    await sendMessageWithDelay(from, "📦 Please share your order ID and I'll check the status for you.");
    return;
  }

  // 10. Refunds / returns / cancel
  if (/\b(refund|return|cancel)\b/i.test(text)) {
    await sendMessageWithDelay(from, "💵 For refunds or returns, please provide your order ID so we can start the process.");
    return;
  }

  // 11. Cancel order (explicit)
  if (/cancel/i.test(text)) {
    await sendMessageWithDelay(from, "❌ Please provide your order ID and we’ll process cancellation if possible.");
    return;
  }

  // 12. Modify order
  if (/change|modify|edit order/i.test(text)) {
    await sendMessageWithDelay(from, "✏️ Please provide your order ID and the changes you’d like to make.");
    return;
  }

  // 13. Complaints
  if (/complain|complaint|problem/i.test(text)) {
    await sendMessageWithDelay(from, "⚠️ Sorry about that. Please describe your issue and we’ll resolve it quickly.");
    return;
  }

  // 14. Delivery time
  if (/when.*(arrive|deliver|coming)/i.test(text)) {
    await sendMessageWithDelay(from, "🚚 Most deliveries take 2–3 working days depending on your location.");
    return;
  }

  // 15. Discounts / promos
  if (/discount|promo|offer/i.test(text)) {
    await sendMessageWithDelay(from, "🎉 We currently have discounts on bulk yam and rice orders. Would you like more details?");
    return;
  }

  // 16. Opening hours
  if (/hours|open|closing/i.test(text)) {
    await sendMessageWithDelay(from, "🕒 We’re open Monday–Saturday, 9am to 6pm.");
    return;
  }

  // 17. Store location
  if (/where|location|address/i.test(text)) {
    await sendMessageWithDelay(from, "📍 Our store is located at 123 Market Street, Enugu.");
    return;
  }

  // 18. Payment methods
  if (/payment|how can i pay|pay/i.test(text)) {
    await sendMessageWithDelay(from, "💳 We accept bank transfer, POS, and mobile money payments.");
    return;
  }

  // 19. Bulk / wholesale
  if (/bulk|wholesale/i.test(text)) {
    await sendMessageWithDelay(from, "📦 For bulk orders, please specify quantities and we’ll prepare a special quotation.");
    return;
  }

  // 20. Sales manager / support
  if (/\b(sales manager|manager|speak to sales|sales rep|supervisor)\b/i.test(text)) {
    user.context = user.context || {};
    user.context.expectingPhoneFor = "sales_manager";
    await saveUserSafe(user);
    await sendMessageWithDelay(from, "📞 Our sales manager can help. Please share your best contact number and we'll request a callback.");
    return;
  }

  if (/\b(support|help|human|agent)\b/i.test(text)) {
    await sendMessageWithDelay(from, "👨‍💻 Our support team is ready. Please describe your issue or share your order ID.");
    return;
  }

  // 21. Cart and checkout
  if (/\b(cart|my cart|show cart|show my order)\b/i.test(text)) {
    if (!user.cart || user.cart.length === 0) {
      await sendMessageWithDelay(from, "🛒 Your cart is empty. Tell me what you want to buy (e.g., '3 tubers of yam').");
    } else {
      const summary = user.cart.map((c) => `${c.quantity} × ${c.item}`).join(", ");
      await sendMessageWithDelay(from, `🛍️ Your cart: ${summary}. Reply 'checkout' to complete your order.`);
    }
    return;
  }

  if (/\b(checkout|complete order|pay now|proceed to payment)\b/i.test(text)) {
    await checkoutCart(user);
    return;
  }

  // 22. Warranty info
  if (/warranty|guarantee/i.test(text)) {
    await sendMessageWithDelay(from, "🛡️ All products come with a 30-day warranty. For warranty claims, reply with your order ID.");
    return;
  }

  // 23. Greetings / small talk
  if (/\b(how are you|how do you do|what's up|how far)\b/i.test(text)) {
    await sendMessageWithDelay(from, "😊 I'm fine — ready to help! What would you like to do?");
    return;
  }

  // 24. Politeness
  if (/^(ok|okay|thanks|thank you|cool|alright|fine|noted|got it|thankyou|thx|sure)$/i.test(text)) {
    await sendMessageWithDelay(from, "😊 You're welcome! Let us know if you need anything else.");
    return;
  }

  // 25. Price inquiry
  if (/\b(how much|price|cost)\b/i.test(text)) {
    const item = detectItem(text);
    if (item) {
      const stock = await Inventory.findOne({ item });
      const price = stock?.price || pricesFallback[item] || "N/A";
      await sendMessageWithDelay(from, `💰 The price for ${item} is ₦${price}.`);
      return;
    }
  }

  // 26. Generic fallback
  await sendMessageWithDelay(from, "❓ Sorry, I didn’t fully understand. Could you please rephrase or provide more details?");
  return;
}

// ----------------------
// Webhook endpoints
// ----------------------
app.get("/webhook", (req, res) => {
  const mode = req.query["hub.mode"];
  const token = req.query["hub.verify_token"];
  const challenge = req.query["hub.challenge"];
  if (mode && token === VERIFY_TOKEN) {
    console.log("✅ Webhook verified!");
    return res.status(200).send(challenge);
  }
  return res.sendStatus(403);
});

app.post("/webhook", async (req, res) => {
  try {
    const data = req.body;
    if (!data.object) return res.sendStatus(400);

    const entry = data.entry?.[0];
    const changes = entry?.changes?.[0]?.value;
    const message = changes?.messages?.[0];

    if (message && message.type === "text") {
      const from = message.from;
      const text = message.text?.body || "";
      await handleMessage(from, text);
    } else {
      // handle statuses or non-text events
      const status = changes?.statuses?.[0];
      if (status) {
        console.log("📊 Status update:", status.status, "for", status.id);
      }
    }

    res.sendStatus(200);
  } catch (err) {
    console.error("❌ /webhook error:", err.message);
    res.sendStatus(500);
  }
});

// ----------------------
// Test routes & admin
// ----------------------
app.get("/send-test", async (req, res) => {
  const to = req.query.to;
  const msg = req.query.msg || "Test message from bot";
  if (!to) return res.status(400).send("Provide ?to=phonenumber");
  const r = await sendMessageWithDelay(to, msg, 800);
  res.json(r);
});

app.get("/token-status", (req, res) => {
  res.json({ ACCESS_TOKEN_VALID, ACCESS_TOKEN_PRESENT: !!ACCESS_TOKEN });
});

// ----------------------
// Cron follow-ups (safe)
// ----------------------
cron.schedule("* * * * *", async () => {
  try {
    console.log("⏰ Running scheduled follow-up check...");
    if (!ACCESS_TOKEN_VALID) {
      console.warn("⚠️ Skipping scheduled follow-ups: invalid access token");
      return;
    }

    const cutoff = new Date(Date.now() - FOLLOWUP_DELAY_MINUTES * 60 * 1000);
    const orders = await Order.find({ createdAt: { $lte: cutoff }, status: "pending" }).populate("user");
    for (const order of orders) {
      if (order.user && order.user.phone) {
        await sendMessageWithDelay(
          order.user.phone,
          `Hi 👋, just checking in on your last order. Did it meet your expectations, or would you like us to help with a change?`
        );
        order.status = "followed-up";
        await order.save();
        console.log(`📩 Follow-up sent to ${order.user.phone}`);
      }
    }
  } catch (err) {
    console.error("❌ Cron error:", err.message);
  }
});

// ----------------------
// Start server
// ----------------------
const PORT = process.env.PORT || 8080;
app.listen(PORT, () => console.log(`🚀 Server running on port ${PORT}`));

/*
.env example:

PORT=8080
VERIFY_TOKEN=your_verify_token
ACCESS_TOKEN=your_whatsapp_cloud_access_token
PHONE_NUMBER_ID=your_phone_number_id
MONGO_URI=mongodb://username:password@host:port/dbname
EMAIL_USER=you@outlook.com
EMAIL_PASS=your_outlook_app_password_or_password
HUMAN_AGENT_EMAIL=admin@example.com
FOLLOWUP_DELAY_MINUTES=1

Notes:
- If you use Outlook/Office365 and have MFA enabled, create an app password and use it for EMAIL_PASS.
- If you see 401 Unauthorized from Meta Graph API, update ACCESS_TOKEN and restart the service.
- If SMTP times out (ETIMEDOUT) your network may block outgoing SMTP (587); try another network or a hosted server.
*/

//BY GOLDEN JET
//WHATSAPP:+2347012919399

