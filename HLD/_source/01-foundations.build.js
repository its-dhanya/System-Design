const PptxGenJS = require("pptxgenjs");
const { applyTheme } = require(process.env.SKILL + "/scripts/apply_theme.js");
const OUT = process.argv[2];

const THEME = { name: "Notebook", headFontFace: "Georgia", bodyFontFace: "Arial",
  colors: { dk1: "1F2328", lt1: "FFFFFF", dk2: "14324A", lt2: "F4F5F7",
    accent1: "1F5F8B", accent2: "2E7D5B", accent3: "B5562B", accent4: "6B4E9B", accent5: "A8781A", accent6: "6B7280",
    hlink: "1F5F8B", folHlink: "6B4E9B" } };
const pres = new PptxGenJS();
pres.layout = "LAYOUT_WIDE";
pres.title = "System Design - HLD Foundations (Lecture 1)";
pres.theme = { headFontFace: "Georgia", bodyFontFace: "Arial" };
const C = pres.SchemeColor;
const INK = C.text1, NAVY = C.text2, WHITE = C.background1, SOFT = C.background2;
const BLUE = C.accent1, GREEN = C.accent2, RUST = C.accent3, PURPLE = C.accent4, GOLD = C.accent5, GREY = C.accent6;

pres.defineSlideMaster({ title: "CONTENT", background: { color: "FFFFFF" },
  slideNumber: { x: 12.2, y: 7.0, w: 0.7, h: 0.3, fontSize: 11, color: "6B7280", align: "right" },
  objects: [
    { placeholder: { options: { name: "kicker", type: "body", x: 0.6, y: 0.32, w: 9, h: 0.3, fontSize: 12, color: C.accent1, margin: 0, align: "left" }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.62, w: 12.1, h: 0.7, fontSize: 30, color: C.text2, margin: 0, align: "left", valign: "middle" }, text: "" } },
  ] });
pres.defineSlideMaster({ title: "COVER", background: { color: "14324A" },
  objects: [{ placeholder: { options: { name: "title", type: "title", x: 0.9, y: 1.8, w: 6.2, h: 1.9, fontSize: 48, color: C.background1, margin: 0, align: "left", valign: "bottom" }, text: "" } }] });

let section = "";
const EXPLAIN = {
 "System = components + a common goal": [
  "Understanding a system",
  [
   [
    "In plain words",
    "A system is several parts that each do one job and depend on each other to reach a shared result. Remove the database from a banking app and the other parts still run, but the goal is no longer met."
   ],
   [
    "Design is choosing",
    "Which parts you need, what each one is responsible for, and how they talk to each other. Different requirements lead to different answers, so there is no single correct design."
   ],
   [
    "Say it in an interview",
    "“Before picking components, I want to understand the goal, the users and the expected load.”"
   ]
  ]
 ],
 "Problem 3: the queue is still long": [
  "Vertical vs horizontal scaling",
  [
   [
    "Vertical (scale up)",
    "Move to a bigger machine. Nothing in your code has to change, which makes it the easiest first step. But the biggest machine has a limit, price climbs steeply near the top, and if that one machine fails everything stops."
   ],
   [
    "Horizontal (scale out)",
    "Add more machines that do the same job. You can keep adding, and one failure does not take the service down. The price is complexity: you need a load balancer and shared data."
   ],
   [
    "Stateless servers",
    "Horizontal scaling works best when a server remembers nothing about a user between requests. Sessions go in a shared store or database, so any server can handle any request. (Added beyond the lecture.)"
   ]
  ]
 ],
 "Problem 4: the counters disagree": [
  "Why shared data matters",
  [
   [
    "What goes wrong",
    "Two copies that are updated separately drift apart. In a bank that means the same money can be withdrawn twice."
   ],
   [
    "The fix",
    "Every server reads and writes the same database, so there is one source of truth. The database also has to handle two withdrawals arriving at the same moment, using transactions. (Added beyond the lecture.)"
   ],
   [
    "The next problem",
    "One shared database can itself become a bottleneck and a single point of failure. That is why replication and partitioning come later in the course."
   ]
  ]
 ],
 "Why not let users query the database?": [
  "The three layers",
  [
   [
    "Client",
    "What the user touches: a mobile app, website or ATM. It collects input, sends a request and shows the reply in a friendly way."
   ],
   [
    "Application server",
    "Checks who you are and what you may do, applies the business rules, then reads or writes data. Clients only see the endpoints, so tables can change without breaking them."
   ],
   [
    "Database",
    "Stores data permanently. Only the application talks to it, which keeps it safe."
   ],
   [
    "One request",
    "Tap “My orders” → GET /orders → server checks your login → queries the database → returns JSON → the app draws the list."
   ]
  ]
 ],
 "Component 4: cache for data you read often": [
  "Caching, a little deeper",
  [
   [
    "Why it is fast",
    "A cache usually keeps data in memory, which is far quicker to read than running a query on disk. Redis and Memcached are common choices."
   ],
   [
    "What to cache",
    "Data that is read often and changes rarely: popular posts, product pages, profile details. Data that must always be exact, such as an account balance, needs much more care."
   ],
   [
    "The catch",
    "The cached copy can become stale after the database changes. You either give entries an expiry time or update the cache when you write. Eviction strategies come later."
   ]
  ]
 ],
 "Component 5: load balancer": [
  "What the load balancer really does",
  [
   [
    "Health checks",
    "It calls each server every few seconds. A server that stops answering gets no new traffic until it recovers."
   ],
   [
    "Choosing a server",
    "Common rules are round robin (take turns) and least connections (pick the least busy). More algorithms come later in the course."
   ],
   [
    "Watch out",
    "If there is only one load balancer, it becomes the single point of failure. Real systems run a standby or use a managed one. (Added beyond the lecture.)"
   ]
  ]
 ],
 "Synchronous or asynchronous?": [
  "Choosing between sync and async",
  [
   [
    "Ask one question",
    "Does the user need the result before they can continue? If yes, make it synchronous. If no, make it asynchronous."
   ],
   [
    "Placing an order",
    "Synchronous: check stock and take payment, because the user must know whether the order went through. Asynchronous: confirmation email, SMS, informing delivery."
   ],
   [
    "Trade-off",
    "Sync is simple and you know the outcome at once, but a slow service slows everyone behind it. Async is fast and tolerant of failures, but you must track what succeeded."
   ]
  ]
 ],
 "Component 6: message queue (broker)": [
  "Why put a queue in between",
  [
   [
    "Without it",
    "The order service calls SMS, email and delivery directly. If email is down or slow, ordering is slow or fails too."
   ],
   [
    "With it",
    "The producer writes a message and returns. Consumers read at their own speed. In a sale-day spike the queue grows for a while instead of crashing the services behind it."
   ],
   [
    "Retries",
    "A failed message is tried again. One that keeps failing is moved aside to a dead-letter queue to be inspected. Kafka and RabbitMQ are common tools."
   ]
  ]
 ],
 "Component 7: monitoring and logs": [
  "Logs, metrics and traces",
  [
   [
    "Logs",
    "A written record of events and errors: what happened, when, and the stack trace."
   ],
   [
    "Metrics",
    "Numbers over time: requests per second, latency, error rate, CPU. Alerts fire when they cross a limit."
   ],
   [
    "Traces",
    "One request followed across services, showing where the time went. (Added beyond the lecture.)"
   ]
  ]
 ],
 "Data-intensive or compute-intensive?": [
  "Finding where the time goes",
  [
   [
    "Latency",
    "The time between sending a request and getting the response. Both kinds of system can have high latency, but the cure is different."
   ],
   [
    "Example",
    "A page takes 3 seconds. If 2.8 seconds are database queries, add indexes or a cache; a faster CPU changes little. If 2.8 seconds are image processing, a cache for the database will not help."
   ],
   [
    "Habit",
    "Measure first, then spend. Every component you add costs money and has to be maintained."
   ]
  ]
 ],
 "Non-functional: how well it does it": [
  "Reading the qualities",
  [
   [
    "Latency percentiles",
    "P95 = 200 ms means 95 out of 100 requests finish within 200 ms. Averages hide the slow ones, so percentiles are used."
   ],
   [
    "Availability vs reliability",
    "Available means it answers. Reliable means it answers correctly and keeps your data. A service can be up and still return wrong results."
   ],
   [
    "They pull apart",
    "More security or stronger consistency can add latency; more availability adds cost. State which matters most for this product."
   ]
  ]
 ],
 "How a domain is resolved": [
  "The lookup, step by step",
  [
   [
    "Resolver",
    "Does the legwork for you. Your machine asks it one question, and it asks the others until it has the answer."
   ],
   [
    "Root and TLD",
    "Neither knows the final address. Each only points to who to ask next: root points to the .com servers, and .com points to the domain's name server."
   ],
   [
    "Authoritative server",
    "Holds the real records for the zone, for example an A record (name to IPv4 address). (Record types added beyond the lecture.)"
   ],
   [
    "Then",
    "The browser connects to that IP and requests the page. DNS itself never serves the page."
   ]
  ]
 ],
 "API: a doorway into your application": [
  "An API is a contract",
  [
   [
    "Meaning",
    "It states what you can ask for, what to send and what you get back. The caller does not need to know the language or database behind it."
   ],
   [
    "Two uses",
    "Letting other companies build on your data (maps inside a food delivery app), and connecting your own front end to your back end."
   ],
   [
    "Public or private",
    "You decide who may call it: only your own apps, partners, or anyone. Keys and login tokens enforce this."
   ]
  ]
 ],
 "REST vs GraphQL": [
  "When to use which",
  [
   [
    "REST",
    "Each thing is a resource with its own URL, and HTTP methods say what to do: GET reads, POST creates. Easy to cache and widely understood."
   ],
   [
    "GraphQL",
    "A screen that needs a user, their posts and followers can get all three in one request, with only the fields it shows. The server side is more work, and caching is harder."
   ],
   [
    "Default",
    "Start with REST. Reach for GraphQL when many different screens need different shapes of the same data."
   ]
  ]
 ],
 "HTTP request vs WebSocket": [
  "Why WebSockets exist",
  [
   [
    "The problem",
    "In normal HTTP the server can only reply. For a chat, the app would have to ask again and again, mostly hearing “nothing new”."
   ],
   [
    "The solution",
    "The connection starts as an HTTP request, is upgraded, and then stays open. Messages flow both ways with very little overhead."
   ],
   [
    "The cost",
    "Every connected user holds a connection open on a server, so scaling millions of them needs planning. (Added beyond the lecture.)"
   ]
  ]
 ]
};
let pending = null;
function flush() {
  if (!pending) return;
  const [title, rows] = pending; pending = null;
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(section.toUpperCase() + "  ·  EXPLAINED", { placeholder: "kicker", charSpacing: 2 });
  s.addText(title, { placeholder: "title" });
  const step = rows.length > 3 ? 1.22 : 1.55;
  rows.forEach(([h, b], i) => {
    const y = 1.8 + i * step;
    if (i) s.addShape(pres.shapes.LINE, { x: 0.6, y: y - 0.16, w: 12.13, h: 0, line: { color: "D5D9DF", width: 0.75 } });
    text(s, h, 0.6, y, 2.9, 0.4, { fontSize: 17, bold: true, color: NAVY });
    text(s, b, 3.8, y, 8.9, step - 0.3, { fontSize: 17, lineSpacingMultiple: 1.1 });
  });
}

function sec(t) { flush(); section = t; pres.addSection({ title: t }); }
function slide(title, notes) {
  flush(); pending = EXPLAIN[title] || null;
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(section.toUpperCase(), { placeholder: "kicker", charSpacing: 2 });
  s.addText(title, { placeholder: "title" });
  if (notes) s.addNotes(notes);
  return s;
}
// ---------- helpers ----------
function text(s, t, x, y, w, h, o = {}) {
  s.addText(t, Object.assign({ x, y, w, h, fontSize: 15, color: INK, margin: 0, valign: "top", align: "left", isTextBox: true }, o));
}
// a diagram node: coloured outline, white fill
function node(s, label, x, y, w, h, color, o = {}) {
  const runs = o.sub
    ? [{ text: label, options: { bold: true, fontSize: o.size || 15, color: o.solid ? WHITE : INK, breakLine: true } },
       { text: o.sub, options: { fontSize: 12, color: o.solid ? WHITE : GREY } }]
    : label;
  const shape = o.shape || pres.shapes.ROUNDED_RECTANGLE;
  const opt = { shape, x, y, w, h, fill: { color: o.solid ? color : "FFFFFF" }, line: { color, width: 1.75, dashType: o.dash ? "dash" : "solid" },
    align: "center", valign: "middle", fontSize: o.size || 15, bold: !o.sub, color: o.solid ? WHITE : INK, margin: 4 };
  if (shape === pres.shapes.ROUNDED_RECTANGLE) opt.rectRadius = 0.08;
  s.addText(runs, opt);
}
const db = (s, label, x, y, w, h, o = {}) => node(s, label, x, y, w, h, o.color || GREEN, Object.assign({ shape: pres.shapes.CAN, size: 13 }, o));
function arrow(s, x1, y1, x2, y2, o = {}) {
  const line = { color: o.color || GREY, width: o.width || 1.75, dashType: o.dash ? "dash" : "solid" };
  line.endArrowType = o.none ? "none" : "triangle";
  if (o.both) line.beginArrowType = "triangle";
  s.addShape(pres.shapes.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1),
    flipH: x2 < x1, flipV: y2 < y1, line });
}
const label = (s, t, x, y, w, o = {}) => text(s, t, x, y, w, o.h || 0.28, Object.assign({ fontSize: 12, color: GREY, align: "center" }, o));
function person(s, x, y, color = GREY) {
  s.addShape(pres.shapes.OVAL, { x: x + 0.11, y, w: 0.22, h: 0.22, fill: { color }, line: { color, width: 0 } });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: y + 0.26, w: 0.44, h: 0.34, rectRadius: 0.15, fill: { color }, line: { color, width: 0 } });
}
function panel(s, x, y, w, h) { s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: SOFT }, line: { color: SOFT, width: 0 } }); }
// heading + body blocks stacked vertically
function points(s, items, x, y, w, gap = 1.1) {
  items.forEach(([head, body], i) => {
    text(s, head, x, y + i * gap, w, 0.3, { fontSize: 16, bold: true, color: NAVY });
    text(s, body, x, y + i * gap + 0.34, w, gap - 0.42, { fontSize: 14 });
  });
}
function takeaway(s, t) {
  s.addText(t, { shape: pres.shapes.RECTANGLE, x: 0.6, y: 6.25, w: 12.13, h: 0.6, fill: { color: SOFT }, line: { color: SOFT, width: 0 },
    fontSize: 15, color: NAVY, align: "left", valign: "middle", margin: 12 });
}
function table(s, rows, x, y, colW, o = {}) {
  const data = rows.map((r, i) => r.map((c, j) => ({ text: c, options: {
    bold: i === 0 || j === 0, color: i === 0 ? WHITE : INK, fill: { color: i === 0 ? NAVY : (i % 2 ? "FFFFFF" : SOFT) } } })));
  s.addTable(data, Object.assign({ x, y, w: colW.reduce((a, b) => a + b, 0), colW, fontSize: 14, valign: "middle",
    border: { type: "solid", pt: 0.75, color: "D5D9DF" }, rowH: 0.48, margin: 0.09 }, o));
}

// ================= COVER =================
sec("Start");
{
  const s = pres.addSlide({ masterName: "COVER", sectionTitle: section });
  s.addText("System Design\nfrom the ground up", { placeholder: "title" });
  text(s, "HLD Foundations  ·  Lecture 1", 0.9, 4.0, 6, 0.4, { fontSize: 20, color: WHITE });
  text(s, "Systems, components, requirements, DNS and APIs", 0.9, 4.5, 6, 0.4, { fontSize: 15, color: "C5D3E0" });
  text(s, "Study notes from the Telusko system design one-shot (first 1 h 20 min)", 0.9, 6.7, 9, 0.3, { fontSize: 12, color: "C5D3E0" });
  s.addShape(pres.shapes.RECTANGLE, { x: 7.7, y: 1.2, w: 4.9, h: 5.0, fill: { color: "FFFFFF" }, line: { color: "FFFFFF", width: 0 } });
  node(s, "Client", 9.25, 1.55, 1.8, 0.6, BLUE);
  node(s, "Load balancer", 9.05, 2.65, 2.2, 0.6, PURPLE);
  node(s, "Server 1", 8.2, 3.85, 1.7, 0.6, NAVY); node(s, "Server 2", 10.4, 3.85, 1.7, 0.6, NAVY);
  node(s, "Cache", 8.2, 5.15, 1.7, 0.6, RUST); db(s, "Database", 10.55, 5.0, 1.4, 0.9);
  arrow(s, 10.15, 2.15, 10.15, 2.65); arrow(s, 9.7, 3.25, 9.05, 3.85); arrow(s, 10.6, 3.25, 11.25, 3.85);
  arrow(s, 9.05, 4.45, 9.05, 5.15); arrow(s, 11.25, 4.45, 11.25, 5.0); arrow(s, 9.5, 4.45, 10.8, 5.05); arrow(s, 10.8, 4.45, 9.5, 5.15);
}

// ================= ROADMAP =================
{
  const s = slide("The whole course on one page", "Lecture 1 covers Foundations and the first half of Communication (DNS and API types). REST is covered in depth in the next part.");
  const cols = [["1  Foundations", ["What is system design", "Core components", "Data vs compute intensive", "Functional and non-functional"], BLUE, "This deck"],
    ["2  Communication", ["DNS", "APIs and API types", "REST in depth"], PURPLE, "DNS + API types here"],
    ["3  Data", ["SQL databases", "NoSQL databases", "Caching"], GREEN, "Next"],
    ["4  Scale", ["Load balancers", "Replication", "Partitioning", "CAP theorem"], RUST, "Later"],
    ["5  Reliability", ["Message queues", "Fault tolerance", "Monitoring", "Design example"], GOLD, "Later"]];
  cols.forEach(([h, items, col, tag], i) => {
    const x = 0.6 + i * 2.47;
    node(s, h, x, 1.85, 2.2, 0.7, col, { solid: true, size: 14 });
    items.forEach((t, j) => node(s, t, x, 2.8 + j * 0.68, 2.2, 0.56, col, { size: 12 }));
    label(s, tag, x, 5.65, 2.2);
    if (i < 4) arrow(s, x + 2.2, 2.2, x + 2.47, 2.2);
  });
}

// ================= BASICS =================
sec("The basics");
{
  const s = slide("Code that works is not yet a system that works", "Interviews may not be labelled 'system design', but they test whether you can reason about a problem at scale.");
  text(s, "“Anyone can write code that works. System design is what makes it work for a million people at once.”", 0.6, 1.65, 12, 0.7, { fontSize: 18, italic: true, color: BLUE });
  panel(s, 0.6, 2.55, 5.7, 3.45); panel(s, 7.03, 2.55, 5.7, 3.45);
  text(s, "10 users", 0.9, 2.75, 3, 0.4, { fontSize: 20, bold: true, color: NAVY });
  [0, 1, 2].forEach(i => { person(s, 1.1, 3.4 + i * 0.75); arrow(s, 1.65, 3.7 + i * 0.75, 3.7, 4.4); });
  node(s, "1 app", 3.7, 4.05, 1.8, 0.75, GREEN);
  label(s, "Any working code is fine", 0.9, 5.6, 5.1);
  text(s, "10 million users at once", 7.33, 2.75, 5, 0.4, { fontSize: 20, bold: true, color: NAVY });
  for (let r = 0; r < 3; r++) for (let c = 0; c < 4; c++) person(s, 7.4 + c * 0.55, 3.35 + r * 0.72, BLUE);
  arrow(s, 9.65, 4.4, 10.5, 4.4, { width: 5, color: RUST });
  node(s, "1 app", 10.5, 4.05, 1.8, 0.75, RUST, { dash: true });
  label(s, "Will it still respond?", 7.33, 5.6, 5.1);
  takeaway(s, "WhatsApp, YouTube, Instagram and Amazon stay up with millions of concurrent users. System design is how.");
}
{
  const s = slide("System = components + a common goal", "Natural systems (digestive, respiratory) are pre-built: we only discover their parts. Software systems are built by engineers, so we choose and change the parts based on requirements, load and traffic.");
  const parts = ["Component A", "Component B", "Component C"];
  parts.forEach((p, i) => { node(s, p, 0.8, 1.9 + i * 1.3, 2.3, 0.85, BLUE); arrow(s, 3.1, 2.32 + i * 1.3, 4.6, 3.62); });
  node(s, "One common goal", 4.6, 3.1, 2.5, 1.05, RUST, { solid: true });
  table(s, [["", "Natural system", "Software system"], ["Example", "Digestive system", "A banking app"], ["Who built it", "Nobody, we discover it", "Engineers"], ["Can we change it?", "Barely", "Yes, to fit load and needs"]], 7.6, 2.2, [1.7, 1.6, 1.85], { rowH: 0.7 });
  takeaway(s, "Design means choosing the right components and how they connect, for the requirements you actually have.");
}

// ================= BANK =================
sec("Story: Alien Bank");
{
  const s = slide("A bank with one counter and one cashier", "The whole lecture's vocabulary comes out of this story. Follow the five problems in order.");
  [0, 1, 2, 3].forEach(i => person(s, 0.8 + i * 0.75, 2.75));
  label(s, "Customers in a queue", 0.8, 3.45, 2.7);
  arrow(s, 3.8, 3.05, 5.0, 3.05);
  node(s, "Cash counter", 5.0, 2.45, 2.6, 1.2, NAVY, { sub: "1 cashier" });
  text(s, "Only one operation", 8.6, 2.45, 4, 0.3, { fontSize: 16, bold: true, color: NAVY });
  text(s, "Withdraw or deposit cash and hand over a receipt.", 8.6, 2.85, 4, 0.8);
  text(s, "Customer flow", 0.6, 4.25, 4, 0.3, { fontSize: 16, bold: true, color: NAVY });
  ["1  Come to counter", "2  Withdraw or deposit", "3  Take receipt", "4  Done"].forEach((t, i) => {
    node(s, t, 0.6 + i * 3.17, 4.75, 2.6, 0.8, BLUE, { size: 14 });
    if (i < 3) arrow(s, 3.2 + i * 3.17, 5.15, 3.77 + i * 3.17, 5.15);
  });
}
function bars(s, rows) {
  text(s, "Time per customer", 7.5, 1.75, 4, 0.3, { fontSize: 16, bold: true, color: NAVY });
  rows.forEach(([name, mins, col], i) => {
    const y = 2.35 + i * 0.95;
    text(s, name, 7.5, y, 4, 0.25, { fontSize: 13, color: GREY });
    s.addShape(pres.shapes.RECTANGLE, { x: 7.5, y: y + 0.32, w: mins * 0.4, h: 0.38, fill: { color: col }, line: { color: col, width: 0 } });
    text(s, `${mins} min`, 7.62 + mins * 0.4, y + 0.36, 1.0, 0.3, { fontSize: 14, bold: true });
  });
}
{
  const s = slide("Problem 1: service is slow", "10 minutes per customer = 6 customers an hour. The cashier spends time understanding the request, counting cash by hand and typing the receipt. Training adds no resources; it makes the same worker faster.");
  points(s, [["What hurts", "10 minutes per customer, so only 6 customers an hour. Rush hour breaks it."],
    ["Where time goes", "Understanding the request, counting cash by hand, typing the receipt."],
    ["Fix", "Train the cashier to count and type faster. No new resources."]], 0.6, 1.8, 5.9, 1.25);
  bars(s, [["Before", 10, GREY], ["After training", 5, GREEN]]);
  takeaway(s, "In software: optimise the code first (better algorithms, data structures, LLD).");
}
{
  const s = slide("Problem 2: more customers arrive", "The cashier is at peak performance, so upgrade what surrounds them. Vertical scaling has a ceiling: a single machine can only be made so big.");
  points(s, [["What hurts", "The cashier cannot get any faster."],
    ["Fix", "Upgrade the same counter: bigger desk, cash-counting machine, forms filled in advance."],
    ["Limit", "One counter can only be upgraded so far."]], 0.6, 1.8, 5.9, 1.25);
  bars(s, [["Start", 10, GREY], ["After training", 5, GREY], ["After upgrades", 3, GREEN]]);
  takeaway(s, "In software: vertical scaling. Give the same server more CPU, RAM or disk.");
}
{
  const s = slide("Problem 3: the queue is still long", "With one counter at 3 minutes each, the 10th customer waits 9 x 3 = 27 minutes. With two counters and an even split, they are 5th in their line: 4 x 3 = 12 minutes.");
  text(s, "Before: one counter", 0.6, 1.8, 5, 0.3, { fontSize: 16, bold: true, color: NAVY });
  for (let i = 0; i < 9; i++) person(s, 0.7 + i * 0.5, 2.45, i === 8 ? RUST : GREY);
  node(s, "Counter 1", 6.0, 2.35, 2.0, 0.8, NAVY); arrow(s, 5.25, 2.75, 6.0, 2.75);
  text(s, "10th customer waits 27 min", 8.6, 2.55, 4, 0.4, { fontSize: 18, bold: true, color: RUST });
  text(s, "After: two counters", 0.6, 3.7, 5, 0.3, { fontSize: 16, bold: true, color: NAVY });
  [4.3, 5.3].forEach((y, r) => { for (let i = 0; i < 5; i++) person(s, 2.7 + i * 0.5, y, r === 1 && i === 4 ? RUST : GREY);
    node(s, `Counter ${r + 1}`, 6.0, y - 0.1, 2.0, 0.8, NAVY); arrow(s, 5.25, y + 0.3, 6.0, y + 0.3); });
  text(s, "Same customer now waits about 12 min", 8.6, 4.6, 4.1, 0.8, { fontSize: 18, bold: true, color: GREEN });
  takeaway(s, "In software: horizontal scaling. Add more servers instead of growing one.");
}
{
  const s = slide("Problem 4: the counters disagree", "If each counter keeps its own register, counter 2 does not know the customer, or lets them withdraw money already withdrawn at counter 1. The fix is one shared, central database.");
  panel(s, 0.6, 1.7, 5.7, 4.35); panel(s, 7.03, 1.7, 5.7, 4.35);
  text(s, "Separate registers", 0.9, 1.9, 5, 0.35, { fontSize: 18, bold: true, color: RUST });
  node(s, "Counter 1", 1.0, 2.5, 2.0, 0.75, NAVY); node(s, "Counter 2", 3.9, 2.5, 2.0, 0.75, NAVY);
  arrow(s, 2.0, 3.25, 2.0, 3.85); arrow(s, 4.9, 3.25, 4.9, 3.85);
  db(s, "Balance\n₹0", 1.3, 3.85, 1.4, 1.1, { color: RUST }); db(s, "Balance\n₹1000", 4.2, 3.85, 1.4, 1.1, { color: RUST });
  label(s, "Withdraw ₹1000 at 1, then again at 2", 0.9, 5.35, 5.1, { fontSize: 14, color: INK });
  text(s, "One central database", 7.33, 1.9, 5, 0.35, { fontSize: 18, bold: true, color: GREEN });
  node(s, "Counter 1", 7.45, 2.5, 2.0, 0.75, NAVY); node(s, "Counter 2", 10.35, 2.5, 2.0, 0.75, NAVY);
  arrow(s, 8.45, 3.25, 9.4, 3.85, { both: true }); arrow(s, 11.35, 3.25, 10.4, 3.85, { both: true });
  db(s, "Balance\n₹0", 9.2, 3.85, 1.4, 1.1);
  label(s, "Both counters see the same truth", 7.33, 5.35, 5.1, { fontSize: 14, color: INK });
  takeaway(s, "In software: servers must not keep their own private copy of shared data. Put it in a common database.");
}
{
  const s = slide("Problem 5: one counter is idle", "Counter 1 is near the door, so everyone goes there. A middleman looks at each counter's load, sends the next person to the less busy one, and stops sending anyone to a counter that has broken down.");
  [0, 1, 2].forEach(i => person(s, 0.8, 2.2 + i * 0.95));
  label(s, "Customers", 0.5, 5.05, 1.1);
  arrow(s, 1.55, 3.45, 2.8, 3.45);
  node(s, "Middleman", 2.8, 2.85, 2.2, 1.2, PURPLE, { sub: "checks load + health" });
  node(s, "Counter 1", 6.3, 1.85, 2.0, 0.9, NAVY, { sub: "10 waiting" });
  node(s, "Counter 2", 6.3, 4.15, 2.0, 0.9, GREEN, { sub: "5 waiting" });
  arrow(s, 5.0, 3.2, 6.3, 2.3, { dash: true }); arrow(s, 5.0, 3.7, 6.3, 4.6, { color: GREEN, width: 3.5 });
  label(s, "next customer", 4.9, 4.45, 1.4, { color: GREEN });
  points(s, [["Balances load", "New arrivals go to the shorter queue until both are even."], ["Checks health", "If counter 1 breaks, everyone goes to counter 2 until it is fixed."]], 9.1, 2.0, 3.6, 1.6);
  takeaway(s, "In software: a load balancer. It distributes requests and routes around unhealthy servers.");
}
{
  const s = slide("The bank was a system design all along");
  table(s, [["In the bank", "In a system", "Idea"],
    ["Customers", "Requests", "The queue of them is traffic"],
    ["Cash counter", "Server", "Machine that serves requests"],
    ["Cashier", "Application code", "The logic doing the work"],
    ["Training the cashier", "Code optimisation", "DSA and LLD"],
    ["Better desk and machine", "Vertical scaling", "Bigger server, has a limit"],
    ["Second counter", "Horizontal scaling", "More servers"],
    ["Shared register", "Centralised database", "One source of truth"],
    ["Middleman", "Load balancer", "Spread load, skip dead servers"]], 0.9, 1.7, [3.4, 3.4, 4.7], { rowH: 0.52 });
}

// ================= COMPONENTS =================
sec("Core components");
{
  const s = slide("Data sits at the centre of every system", "Feeds, chats, videos and dashboards are all data. The system's job is to store it and make it available the way users expect. SQL and NoSQL are covered later in the course.");
  node(s, "DATA", 2.9, 3.2, 1.9, 1.0, GREEN, { solid: true, size: 20 });
  [["Text", 0.8, 1.9], ["Images", 5.0, 1.9], ["Audio", 0.8, 4.8], ["Video", 5.0, 4.8]].forEach(([t, x, y]) => node(s, t, x, y, 1.9, 0.75, BLUE));
  arrow(s, 2.7, 2.65, 3.1, 3.2); arrow(s, 5.0, 2.65, 4.6, 3.2); arrow(s, 2.7, 4.8, 3.1, 4.2); arrow(s, 5.0, 4.8, 4.6, 4.2);
  db(s, "Database", 8.0, 1.9, 1.8, 1.5, { size: 15 });
  points(s, [["Component 1", "The database: stores data and returns it on request."]], 10.1, 2.1, 2.6, 1.6);
  node(s, "SQL", 8.0, 4.2, 2.2, 0.8, GREEN, { sub: "tables and rows" }); node(s, "NoSQL", 10.5, 4.2, 2.2, 0.8, GREEN, { sub: "documents, nodes…" });
  arrow(s, 8.6, 3.4, 8.9, 4.2); arrow(s, 9.3, 3.4, 11.4, 4.2);
}
{
  const s = slide("Why not let users query the database?", "Users would need to know query languages and table structure. The application layer hides that and exposes endpoints (APIs) for insert, read, update and delete. The client app hides even the endpoints and JSON from normal users.");
  node(s, "Client app", 0.8, 2.6, 2.6, 1.3, BLUE, { sub: "mobile, web, ATM" });
  node(s, "Application server", 5.3, 2.6, 2.7, 1.3, NAVY, { sub: "business logic + APIs" });
  db(s, "Database", 10.3, 2.45, 2.0, 1.6, { size: 15 });
  arrow(s, 3.4, 3.25, 5.3, 3.25, { both: true }); arrow(s, 8.0, 3.25, 10.3, 3.25, { both: true });
  label(s, "HTTP request / JSON", 3.4, 2.9, 1.9); label(s, "queries over TCP", 8.0, 2.9, 2.3);
  node(s, "Another company's server", 5.3, 4.8, 2.7, 0.8, GREY, { size: 13, dash: true });
  arrow(s, 6.65, 4.8, 6.65, 3.9); label(s, "can call the same APIs", 6.8, 4.2, 2.2, { align: "left" });
  text(s, "Component 2: application code (APIs)", 0.8, 1.75, 6, 0.3, { fontSize: 16, bold: true, color: NAVY });
  text(s, "Component 3: client application", 0.8, 2.12, 5, 0.3, { fontSize: 16, bold: true, color: NAVY });
  takeaway(s, "Endpoint example:  GET https://…/students  returns all students, without exposing any tables.");
}
{
  const s = slide("Component 4: cache for data you read often", "A query joining many tables is slow. Keep frequently used results in a cache. What to put in and when to remove it (eviction strategies) is covered later.");
  node(s, "Application server", 0.8, 3.0, 2.8, 1.0, NAVY);
  node(s, "Cache", 6.0, 1.8, 2.6, 1.0, RUST, { sub: "small, very fast" });
  db(s, "Database", 6.3, 4.3, 2.0, 1.6, { size: 15 });
  arrow(s, 3.6, 3.2, 6.0, 2.3); arrow(s, 3.6, 3.8, 6.3, 5.0, { dash: true });
  label(s, "1. look here first", 3.2, 2.35, 2.2); label(s, "2. only on a miss", 3.4, 4.7, 2.0);
  points(s, [["Cache hit", "Found in cache. Return at once."], ["Cache miss", "Not found. Read the database, then keep a copy in the cache."], ["Why it helps", "Database calls are heavy. Fewer of them means faster responses."]], 9.3, 1.9, 3.4, 1.35);
}
{
  const s = slide("Component 5: load balancer", "With more than one server, the client should not have to choose. The load balancer checks health and divides requests.");
  node(s, "Mobile", 0.8, 2.0, 1.9, 0.8, BLUE); node(s, "Web", 0.8, 4.3, 1.9, 0.8, BLUE);
  node(s, "Load balancer", 4.4, 3.0, 2.4, 1.1, PURPLE);
  arrow(s, 2.7, 2.4, 4.4, 3.4); arrow(s, 2.7, 4.7, 4.4, 3.7);
  node(s, "Server 1", 9.0, 1.8, 2.2, 0.85, GREEN, { sub: "healthy" });
  node(s, "Server 2", 9.0, 3.15, 2.2, 0.85, GREEN, { sub: "healthy" });
  node(s, "Server 3", 9.0, 4.5, 2.2, 0.85, RUST, { sub: "down", dash: true });
  arrow(s, 6.8, 3.3, 9.0, 2.25); arrow(s, 6.8, 3.55, 9.0, 3.55); arrow(s, 6.8, 3.85, 9.0, 4.9, { dash: true, color: RUST });
  text(s, "✕", 7.85, 4.2, 0.4, 0.4, { fontSize: 22, bold: true, color: RUST, align: "center" });
  takeaway(s, "Two jobs: check which servers are healthy, and share requests fairly among them.");
}
{
  const s = slide("Synchronous or asynchronous?", "Synchronous: the caller waits for a confirmation before moving on. Asynchronous: the caller hands over the request and carries on.");
  [[0.6, "Synchronous: wait for the reply", RUST], [7.03, "Asynchronous: hand over and move on", GREEN]].forEach(([x, h, col], k) => {
    panel(s, x, 1.7, 5.7, 4.35); text(s, h, x + 0.3, 1.9, 5.2, 0.35, { fontSize: 18, bold: true, color: col });
    node(s, "Order service", x + 0.4, 2.45, 1.9, 0.6, NAVY, { size: 13 }); node(s, "SMS service", x + 3.4, 2.45, 1.9, 0.6, NAVY, { size: 13 });
    arrow(s, x + 1.35, 3.05, x + 1.35, 5.7, { none: true, dash: true }); arrow(s, x + 4.35, 3.05, x + 4.35, 5.7, { none: true, dash: true });
    arrow(s, x + 1.35, 3.5, x + 4.35, 3.5, { color: col }); label(s, "send confirmation SMS", x + 1.35, 3.18, 3.0);
    if (k === 0) {
      s.addShape(pres.shapes.RECTANGLE, { x: x + 1.27, y: 3.5, w: 0.16, h: 1.35, fill: { color: col }, line: { color: col, width: 0 } });
      label(s, "blocked, waiting", x + 1.55, 4.05, 1.8, { align: "left", color: col });
      arrow(s, x + 4.35, 4.85, x + 1.35, 4.85, { dash: true, color: col }); label(s, "“sent”", x + 1.35, 4.52, 3.0);
      label(s, "next order starts only now", x + 1.55, 5.2, 2.4, { align: "left", color: INK });
    } else {
      arrow(s, x + 1.35, 3.9, x + 1.35, 4.7, { color: col, width: 4 });
      label(s, "next order starts at once", x + 1.55, 4.15, 2.6, { align: "left", color: INK });
    }
  });
  takeaway(s, "Placing an order triggers inventory, delivery and notifications. Not all of them need to keep the user waiting.");
}
{
  const s = slide("Component 6: message queue (broker)", "The order service drops messages into the queue and stops worrying. The queue stores them, delivers them one by one, retries failures and can report status back, for example in a daily batch.");
  node(s, "Order service", 0.6, 3.0, 2.3, 1.0, NAVY, { sub: "producer" });
  arrow(s, 2.9, 3.5, 3.9, 3.5);
  s.addShape(pres.shapes.RECTANGLE, { x: 3.9, y: 2.95, w: 4.0, h: 1.1, fill: { color: "FFFFFF" }, line: { color: GOLD, width: 2 } });
  [0, 1, 2, 3, 4].forEach(i => node(s, `msg ${5 - i}`, 4.02 + i * 0.77, 3.15, 0.68, 0.7, GOLD, { size: 11, shape: pres.shapes.RECTANGLE }));
  label(s, "Message queue: stores requests in order", 3.9, 4.2, 4.0);
  [["SMS service", 1.9], ["Email service", 3.1], ["Delivery service", 4.3]].forEach(([t, y]) => { node(s, t, 10.2, y, 2.4, 0.8, GREEN, { sub: "consumer" }); arrow(s, 7.9, 3.5, 10.2, y + 0.4); });
  arrow(s, 5.9, 2.95, 5.9, 2.35, { none: true, dash: true }); arrow(s, 5.9, 2.35, 1.75, 2.35, { none: true, dash: true }); arrow(s, 1.75, 2.35, 1.75, 3.0, { dash: true });
  label(s, "status of each request (later, or in a batch)", 1.9, 2.0, 4.0);
  takeaway(s, "The queue holds requests, retries failures and keeps track of status, so services stay independent.");
}
{
  const s = slide("Component 7: monitoring and logs", "With many parts, you need to see which one is failing: is the load balancer healthy, is the app throwing errors, did a new feature break an old one. Stack traces help reproduce errors locally.");
  ["Load balancer", "Servers", "Databases", "Queue"].forEach((t, i) => { node(s, t, 0.8, 1.75 + i * 1.08, 2.4, 0.75, [PURPLE, NAVY, GREEN, GOLD][i]); arrow(s, 3.2, 2.12 + i * 1.08, 5.0, 3.75, { dash: true }); });
  node(s, "Monitoring + logs", 5.0, 3.15, 2.6, 1.2, RUST, { sub: "metrics, errors, traces" });
  arrow(s, 7.6, 3.75, 8.5, 3.75);
  points(s, [["Is it up?", "Health of each component."], ["What broke?", "Errors with the full stack trace, so you can reproduce and fix."], ["Did a release hurt?", "Check that a new feature did not break existing ones."]], 8.7, 1.9, 4.0, 1.3);
}
{
  const s = slide("All the pieces together", "This is the reference picture. In an interview, draw it only after you have clarified the requirements.");
  node(s, "Client", 0.5, 3.2, 1.5, 0.9, BLUE, { sub: "web / app" });
  node(s, "Load balancer", 2.8, 3.2, 1.9, 0.9, PURPLE);
  node(s, "Server 1", 5.7, 2.1, 1.9, 0.8, NAVY); node(s, "Server 2", 5.7, 4.4, 1.9, 0.8, NAVY);
  node(s, "Cache", 9.0, 1.65, 1.8, 0.75, RUST);
  db(s, "Primary DB", 9.2, 2.85, 1.4, 1.1); db(s, "Replica DB", 11.3, 2.85, 1.4, 1.1);
  node(s, "Message queue", 9.0, 4.45, 1.8, 0.75, GOLD); node(s, "Third-party services", 11.3, 4.4, 1.5, 0.85, GREEN, { size: 13 });
  arrow(s, 2.0, 3.65, 2.8, 3.65); arrow(s, 4.7, 3.45, 5.7, 2.5); arrow(s, 4.7, 3.85, 5.7, 4.8);
  [2.5, 4.8].forEach(y => { arrow(s, 7.6, y, 9.0, 2.05); arrow(s, 7.6, y, 9.2, 3.4); arrow(s, 7.6, y, 9.0, 4.82); });
  arrow(s, 10.6, 3.4, 11.3, 3.4, { both: true }); arrow(s, 10.8, 4.82, 11.3, 4.82);
  node(s, "Monitoring and logs watch every component", 2.8, 5.55, 9.9, 0.5, GREY, { dash: true, size: 13 });
}

// ================= TYPES =================
sec("What kind of problem is it?");
{
  const s = slide("Data-intensive or compute-intensive?", "Ask this before choosing any tool. Two apps with the same users and network can both be slow for completely different reasons.");
  table(s, [["", "Data-intensive", "Compute-intensive"],
    ["Time is lost in", "Moving, reading and writing data", "Calculating"],
    ["Bound by", "Database, network, server I/O", "CPU or GPU"],
    ["Examples", "Instagram feed, WhatsApp, bank transactions, analytics, log processing", "Image processing, video rendering, ML training, simulation, cryptography"],
    ["Main worries", "Read speed, safe storage, concurrent users, failures", "Compute speed, parallelism, cost, GPU or CPU"],
    ["Tools", "Caching, replication, sharding, consistency", "Better algorithms, parallel processing, GPUs"]], 0.6, 1.7, [2.5, 4.8, 4.83], { rowH: 0.72 });
  takeaway(s, "Spending on the wrong component costs money and fixes nothing.");
}
{
  const s = slide("Data-intensive example: Instagram feed", "No heavy maths: fetch posts, sort by time or relevance, show media, record likes, comments and shares. Scale with more databases and aggressive caching. Media is served from a CDN; the database stores only the file's location.");
  node(s, "Phone", 0.6, 3.1, 1.6, 1.0, BLUE);
  node(s, "Feed service", 3.7, 3.1, 2.3, 1.0, NAVY, { sub: "fetch and sort posts" });
  node(s, "Cache", 7.7, 1.9, 2.0, 0.85, RUST, { sub: "hot posts" });
  db(s, "Databases", 7.9, 3.25, 1.6, 1.2);
  node(s, "CDN", 3.7, 4.95, 2.3, 0.85, GREEN, { sub: "images and video" });
  arrow(s, 2.2, 3.6, 3.7, 3.6, { both: true }); arrow(s, 6.0, 3.3, 7.7, 2.35, { both: true }); arrow(s, 6.0, 3.8, 7.9, 3.8, { both: true });
  arrow(s, 3.7, 5.35, 1.4, 4.1, { color: GREEN });
  label(s, "media files", 1.7, 5.0, 1.4, { color: GREEN });
  points(s, [["The challenge", "Millions of users reading and writing millions of posts at once."], ["The fix", "Multiple databases, heavy caching, CDN for media."], ["Note", "The database keeps the file's URL, not the file. CPU and GPU are barely touched."]], 10.2, 1.8, 2.55, 1.4);
}
{
  const s = slide("Compute-intensive example: flight simulator", "Training pilots on real aircraft is too expensive, so they practise on simulators that must behave like the real plane. Data is small; calculation is the hard part.");
  node(s, "Pilot's controls", 0.8, 2.4, 2.4, 1.0, BLUE, { sub: "small input" });
  node(s, "Physics engine", 4.6, 2.1, 3.0, 1.6, RUST, { sub: "heavy calculation, in parallel, on CPU / GPU" });
  node(s, "Cockpit view", 9.1, 2.4, 2.8, 1.0, NAVY, { sub: "updated instantly" });
  arrow(s, 3.2, 2.9, 4.6, 2.9); arrow(s, 7.6, 2.9, 9.1, 2.9, { width: 3 });
  ["Can we run it in parallel?", "Would a GPU beat a CPU?", "Can we cut compute cost?", "Do we have better algorithms?"].forEach((t, i) => node(s, t, 0.8 + i * 2.95, 4.6, 2.65, 0.9, RUST, { size: 13 }));
  text(s, "Questions to ask", 0.8, 4.15, 4, 0.3, { fontSize: 16, bold: true, color: NAVY });
}
{
  const s = slide("One product can be both", "Classify feature by feature, not app by app.");
  node(s, "YouTube", 5.2, 1.8, 2.9, 0.85, NAVY, { solid: true, size: 18 });
  arrow(s, 5.9, 2.65, 3.6, 3.5); arrow(s, 7.4, 2.65, 9.7, 3.5);
  node(s, "Serving videos", 2.0, 3.5, 3.2, 1.1, GREEN, { sub: "data-intensive: moving huge files" });
  node(s, "Recommendations", 8.1, 3.5, 3.2, 1.1, RUST, { sub: "compute-intensive: ranking what to watch next" });
  takeaway(s, "Quick test: time lost moving data → data-intensive. Time lost calculating → compute-intensive.");
}

// ================= REQUIREMENTS =================
sec("Requirements");
{
  const s = slide("Functional: what the system does", "Functional requirements list every feature and action a user can take.");
  text(s, "Amazon-style shopping, as a user journey", 0.6, 1.7, 8, 0.35, { fontSize: 16, bold: true, color: NAVY });
  const steps = ["Register", "Log in", "Browse products", "Search", "Filter", "Add to cart", "Apply coupon", "Place order", "Pay", "Track order"];
  steps.forEach((t, i) => {
    const row = Math.floor(i / 5), col = row ? 4 - (i % 5) : i, x = 0.6 + col * 2.52, y = 2.4 + row * 1.7;
    node(s, `${i + 1}  ${t}`, x, y, 2.05, 0.9, BLUE, { size: 14 });
    if (i < 4) arrow(s, x + 2.05, y + 0.45, x + 2.52, y + 0.45);
    if (i === 4) arrow(s, x + 1.02, y + 0.9, x + 1.02, y + 1.7);
    if (i > 4 && i < 9) arrow(s, x, y + 0.45, x - 0.47, y + 0.45);
  });
  takeaway(s, "Start every design interview by listing these and confirming them with the interviewer.");
}
{
  const s = slide("Non-functional: how well it does it", "The numbers are the lecture's Amazon example. Always attach a number: not 'fast', but 'under 200 ms'.");
  table(s, [["Quality", "What it means", "Amazon example"],
    ["Scalability", "Handles growth, vertically or horizontally", "1M daily active users; 10x on sale days"],
    ["Performance", "Latency, tracked as P90 / P95 / P99", "Response under 200 ms"],
    ["Availability", "Share of time the system is up", "99.9% uptime"],
    ["Reliability", "Behaves correctly and loses no data", "No lost orders"],
    ["Fault tolerance", "Keeps working when parts fail", "Detect and recover quickly"],
    ["Security", "Authentication, authorisation, encryption", "Data encrypted"],
    ["Maintainability", "Clean, modular code that is easy to change", "Separate modules and APIs"],
    ["Observability", "Logs and monitoring to see behaviour and bugs", "Track errors and usage"]], 0.6, 1.7, [2.5, 5.2, 4.43], { rowH: 0.52 });
}
{
  const s = slide("Availability, SLOs and SLAs", "Added beyond the lecture: the downtime table and the SLI / SLO / SLA distinction. Cloud SLAs normally compensate with service credits, not lawsuits.\n\nP95 = 200 ms means 95% of requests finish within 200 ms.");
  text(s, "Added for interview prep", 9.5, 0.32, 3.2, 0.3, { fontSize: 12, color: RUST, align: "right" });
  table(s, [["Availability", "Downtime per year", "Per month (30 days)"], ["99% (two nines)", "3.65 days", "7.2 hours"], ["99.9% (three nines)", "8.8 hours", "43 minutes"], ["99.99% (four nines)", "53 minutes", "4.3 minutes"], ["99.999% (five nines)", "5.3 minutes", "26 seconds"]], 0.6, 1.8, [2.6, 2.3, 2.3], { rowH: 0.65 });
  node(s, "SLI", 8.9, 1.8, 3.3, 0.9, BLUE, { sub: "what you measure" });
  node(s, "SLO", 8.9, 3.2, 3.3, 0.9, PURPLE, { sub: "your internal target" });
  node(s, "SLA", 8.9, 4.6, 3.3, 0.9, RUST, { sub: "contract, with a penalty if missed" });
  arrow(s, 10.55, 2.7, 10.55, 3.2); arrow(s, 10.55, 4.1, 10.55, 4.6);
  takeaway(s, "Each extra nine costs much more. Ask what the product really needs.");
}

// ================= DNS =================
sec("DNS");
{
  const s = slide("Names for people, IP addresses for machines", "DNS = Domain Name System. It translates a domain such as telusko.com into the IP address machines use.");
  node(s, "You type", 0.8, 2.0, 2.8, 1.0, BLUE, { sub: "telusko.com" }); node(s, "DNS", 5.2, 2.0, 2.6, 1.0, PURPLE, { sub: "the lookup" }); node(s, "Browser gets", 9.4, 2.0, 2.8, 1.0, GREEN, { sub: "an IP, e.g. 93.184.x.x" });
  arrow(s, 3.6, 2.5, 5.2, 2.5); arrow(s, 7.8, 2.5, 9.4, 2.5);
  text(s, "Why not keep the whole list in the browser, or on one server?", 0.6, 3.6, 12, 0.35, { fontSize: 18, bold: true, color: NAVY });
  [["Too big", "350 million+ domains would bloat and slow the browser."], ["Always changing", "IPs change. Every browser would need updates."], ["Single point of failure", "If one server held it all and died, the web would stop working."]].forEach(([h, b], i) => {
    const x = 0.6 + i * 4.11; panel(s, x, 4.15, 3.9, 1.7);
    text(s, h, x + 0.25, 4.35, 3.4, 0.35, { fontSize: 16, bold: true, color: RUST }); text(s, b, x + 0.25, 4.8, 3.4, 0.9);
  });
  takeaway(s, "So DNS is a distributed, hierarchical system: no single machine knows everything.");
}
{
  const s = slide("Domains, subdomains and zones", "The lecture: a zone in the authoritative name server holds the records for a domain and its subdomains.");
  node(s, "Root  ( . )", 5.4, 1.65, 2.5, 0.65, GREY);
  [[".com", 2.3], [".org", 5.4], [".in", 8.5]].forEach(([t, x]) => { node(s, t, x, 2.85, 2.5, 0.65, PURPLE); arrow(s, 6.65, 2.3, x + 1.25, 2.85); });
  node(s, "telusko.com", 2.3, 4.05, 2.5, 0.65, BLUE); arrow(s, 3.55, 3.5, 3.55, 4.05);
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 3.9, w: 5.9, h: 2.15, fill: { color: "FFFFFF", transparency: 100 }, line: { color: RUST, width: 1.5, dashType: "dash" } });
  node(s, "docs.telusko.com", 0.8, 5.15, 2.6, 0.65, BLUE, { size: 13 }); node(s, "courses.telusko.com", 3.7, 5.15, 2.6, 0.65, BLUE, { size: 13 });
  arrow(s, 3.1, 4.7, 2.1, 5.15); arrow(s, 4.0, 4.7, 5.0, 5.15);
  label(s, "one zone", 5.1, 3.97, 1.3, { color: RUST });
  points(s, [["Top-level domain (TLD)", ".com, .net, .org, .in, .edu, .gov"], ["Domain", "telusko.com, the umbrella name."], ["Subdomain", "docs. or courses. created under it as needed."]], 8.3, 4.05, 4.4, 0.75);
}
{
  const s = slide("How a domain is resolved", "Root: 13 logical root server addresses, named A to M, run by 12 organisations on many physical machines around the world. (The lecture says '13 companies'.) The resolver usually belongs to your ISP; public ones include 8.8.8.8 and 1.1.1.1.");
  node(s, "Your browser", 0.6, 3.2, 2.2, 1.1, BLUE);
  node(s, "DNS resolver", 4.2, 3.2, 2.4, 1.1, PURPLE, { sub: "usually your ISP" });
  node(s, "Root server", 9.7, 1.6, 3.0, 0.95, GREY, { sub: "knows where .com is" });
  node(s, "TLD server (.com)", 9.7, 3.3, 3.0, 0.95, GREY, { sub: "knows the name server" });
  node(s, "Authoritative name server", 9.7, 5.0, 3.0, 0.95, GREEN, { sub: "knows the actual IP" });
  arrow(s, 2.8, 3.5, 4.2, 3.5); arrow(s, 4.2, 4.05, 2.8, 4.05, { color: GREEN });
  label(s, "1. telusko.com?", 2.75, 3.12, 1.5); label(s, "8. here is the IP", 2.75, 4.15, 1.5);
  // query and reply pairs
  arrow(s, 6.0, 3.2, 9.7, 1.85); arrow(s, 9.7, 2.3, 6.6, 3.4, { color: GREEN });
  arrow(s, 6.6, 3.6, 9.7, 3.6); arrow(s, 9.7, 3.95, 6.6, 3.95, { color: GREEN });
  arrow(s, 6.6, 4.15, 9.7, 5.25); arrow(s, 9.7, 5.7, 6.0, 4.3, { color: GREEN });
  label(s, "2. who handles .com?", 6.3, 2.15, 2.2); label(s, "3. ask this TLD", 7.95, 2.85, 1.7, { color: GREEN });
  label(s, "4. where is telusko.com?", 7.0, 3.3, 2.5); label(s, "5. ask this server", 7.0, 4.0, 2.5, { color: GREEN });
  label(s, "6. IP of telusko.com?", 7.95, 4.5, 2.0); label(s, "7. the IP address", 6.0, 5.1, 1.8, { color: GREEN });
  takeaway(s, "Root → TLD → authoritative (often managed at GoDaddy, Hostinger, etc.). Then the browser calls that IP.");
}
{
  const s = slide("Caching makes DNS fast", "The full lookup happens only the first time. Each cached answer expires after its TTL (time to live), so IP changes eventually spread. TTL is added beyond the lecture.");
  [["Browser cache", BLUE], ["OS cache", BLUE], ["Resolver cache", PURPLE], ["Full DNS lookup", RUST]].forEach(([t, c], i) => {
    const x = 0.6 + i * 3.2; node(s, t, x, 2.6, 2.5, 1.0, c);
    if (i < 3) { arrow(s, x + 2.5, 3.1, x + 3.2, 3.1); label(s, "miss", x + 2.5, 2.75, 0.7); }
    if (i < 3) arrow(s, x + 1.25, 3.6, x + 1.25, 4.4, { color: GREEN });
  });
  node(s, "Hit at any level: the IP is returned immediately", 0.6, 4.4, 8.9, 0.7, GREEN, { size: 15 });
  takeaway(s, "Checked in order, nearest first. Cached entries expire after their TTL, so changed IPs get picked up.");
}

// ================= APIs =================
sec("APIs");
{
  const s = slide("API: a doorway into your application", "API = Application Programming Interface. Example: a movie app with ratings and reviews (like IMDb) lets others reuse that data. Food delivery and cab apps use Google Maps APIs instead of building maps.");
  node(s, "Your web / mobile front end", 0.6, 2.0, 3.1, 0.95, BLUE, { size: 14 });
  node(s, "Another company's app", 0.6, 4.4, 3.1, 0.95, BLUE, { size: 14 });
  node(s, "API", 5.0, 1.9, 0.9, 3.55, PURPLE, { solid: true, size: 18 });
  node(s, "Movie app backend", 6.8, 3.0, 2.4, 1.3, NAVY, { sub: "rules and checks" });
  db(s, "Ratings and reviews", 10.1, 2.8, 2.2, 1.7);
  arrow(s, 3.7, 2.45, 5.0, 2.45, { both: true }); arrow(s, 3.7, 4.9, 5.0, 4.9, { both: true });
  arrow(s, 5.9, 3.65, 6.8, 3.65, { both: true }); arrow(s, 9.2, 3.65, 10.1, 3.65, { both: true });
  takeaway(s, "Never hand out direct database access: callers could break or delete data, and would have to learn your tables.");
}
{
  const s = slide("Five API styles you should know");
  table(s, [["Style", "Data format", "How it works", "Typical use"],
    ["REST", "Usually JSON", "Resources at URLs, standard HTTP methods", "Most web and mobile apps"],
    ["SOAP", "XML", "Strict, verbose messaging protocol", "Legacy and enterprise systems"],
    ["GraphQL", "JSON", "One endpoint; client asks for exactly what it needs", "Varied clients and screens"],
    ["gRPC", "Protocol Buffers (binary)", "Call a remote function; small and fast", "Between microservices"],
    ["WebSocket", "Text or binary", "Open two-way channel; server can push", "Chat, notifications, live quizzes"]], 0.6, 1.75, [1.9, 2.5, 4.6, 3.13], { rowH: 0.68 });
  takeaway(s, "gRPC = gRPC Remote Procedure Calls (made at Google). Old XML systems can be bridged by converting XML to JSON.");
}
{
  const s = slide("REST vs GraphQL", "REST = Representational State Transfer. GraphQL has its own query language, a little like SQL in spirit. The REST details (methods, status codes) come in the next part of the course.");
  [[0.6, "REST: one URL per resource", BLUE], [7.03, "GraphQL: one URL, you write the query", PURPLE]].forEach(([x, h, c]) => { panel(s, x, 1.7, 5.7, 4.35); text(s, h, x + 0.3, 1.9, 5.2, 0.35, { fontSize: 18, bold: true, color: c }); node(s, "Client", x + 0.3, 3.45, 1.3, 0.8, NAVY); });
  ["GET /users/1", "GET /users/1/posts", "GET /users/1/followers"].forEach((t, i) => { const y = 2.6 + i * 1.1; node(s, t, 3.2, y, 2.8, 0.7, BLUE, { size: 13 }); arrow(s, 2.2, 3.85, 3.2, y + 0.35); });
  node(s, "POST /graphql", 10.0, 3.45, 2.4, 0.8, PURPLE, { size: 14 });
  arrow(s, 8.63, 3.85, 10.0, 3.85, { both: true });
  text(s, "{ user(id: 1) {\n    name\n    posts { title }\n} }", 8.5, 4.55, 3.5, 1.2, { fontFace: "Courier New", fontSize: 14 });
  takeaway(s, "REST: simple and well understood. GraphQL: fewer round trips and no unused fields.");
}
{
  const s = slide("gRPC: fast talk between microservices", "Protocol Buffers are a compact binary format, much smaller than JSON or XML. Services talk to each other with gRPC, while the outside world usually gets REST or GraphQL. The gateway box is added for clarity.");
  node(s, "Front end", 0.6, 3.1, 2.0, 1.0, BLUE);
  node(s, "API gateway", 3.9, 3.1, 2.2, 1.0, PURPLE);
  arrow(s, 2.6, 3.6, 3.9, 3.6, { both: true }); label(s, "REST / JSON", 2.6, 3.25, 1.3);
  s.addShape(pres.shapes.RECTANGLE, { x: 7.0, y: 1.7, w: 5.7, h: 4.3, fill: { color: "FFFFFF", transparency: 100 }, line: { color: GREY, width: 1.25, dashType: "dash" } });
  label(s, "inside your system", 10.4, 1.8, 2.1);
  node(s, "Orders", 7.7, 2.2, 1.9, 0.8, NAVY); node(s, "Payments", 10.3, 3.1, 1.9, 0.8, NAVY); node(s, "Inventory", 7.7, 4.6, 1.9, 0.8, NAVY);
  arrow(s, 6.1, 3.4, 7.7, 2.6, { both: true }); arrow(s, 6.1, 3.8, 7.7, 5.0, { both: true });
  arrow(s, 9.6, 2.6, 10.3, 3.3, { both: true, color: GREEN }); arrow(s, 9.6, 5.0, 10.3, 3.7, { both: true, color: GREEN }); arrow(s, 8.65, 3.0, 8.65, 4.6, { both: true, color: GREEN });
  label(s, "gRPC", 9.1, 3.65, 1.0, { color: GREEN, fontSize: 16, bold: true });
  takeaway(s, "Internal calls add up, so small payloads and low latency matter most there.");
}
{
  const s = slide("HTTP request vs WebSocket", "With plain HTTP the client must keep asking (polling). A WebSocket opens one channel, after which either side can send at any time. Used for chat, notifications and live quiz scoring.");
  [[0.6, "Polling over HTTP", RUST], [7.03, "WebSocket", GREEN]].forEach(([x, h, col], k) => {
    panel(s, x, 1.7, 5.7, 4.35); text(s, h, x + 0.3, 1.9, 5, 0.35, { fontSize: 18, bold: true, color: col });
    node(s, "Client", x + 0.5, 2.4, 1.6, 0.55, BLUE, { size: 13 }); node(s, "Server", x + 3.6, 2.4, 1.6, 0.55, NAVY, { size: 13 });
    const L = x + 1.3, R = x + 4.4;
    arrow(s, L, 2.95, L, 5.9, { none: true, dash: true }); arrow(s, R, 2.95, R, 5.9, { none: true, dash: true });
    const msgs = k === 0 ? [["new messages?", 1], ["no", 0], ["new messages?", 1], ["no", 0], ["new messages?", 1], ["yes, one", 0]]
      : [["open connection", 1], ["accepted", 0], ["hello", 1], ["new message!", 0], ["notification!", 0], ["reply", 1]];
    msgs.forEach(([t, right], i) => { const y = 3.35 + i * 0.47; arrow(s, right ? L : R, y, right ? R : L, y, { color: col }); label(s, t, L, y - 0.27, 3.1); });
  });
  takeaway(s, "Use WebSockets when the server needs to speak first.");
}

// ================= REVISE =================
sec("Revision");
{
  const s = slide("The lecture in one table");
  table(s, [["Topic", "Remember this"],
    ["System", "Components working towards a common goal"],
    ["Scaling", "Vertical = bigger machine (limited); horizontal = more machines"],
    ["Components", "Client, app/API, database, cache, load balancer, queue, monitoring"],
    ["Problem type", "Data-intensive (moving data) or compute-intensive (calculating)"],
    ["Requirements", "Functional = what it does; non-functional = how well"],
    ["DNS", "Resolver → root → TLD → authoritative, cached along the way"],
    ["APIs", "REST, SOAP, GraphQL, gRPC, WebSocket"]], 0.6, 1.75, [2.6, 9.53], { rowH: 0.57, fontSize: 15 });
}
{
  const s = slide("Check yourself before the interview", "Cover the right column and answer aloud. These questions are added for practice.");
  text(s, "Added for interview prep", 9.5, 0.32, 3.2, 0.3, { fontSize: 12, color: RUST, align: "right" });
  table(s, [["Question", "Short answer"],
    ["Vertical or horizontal scaling: which first?", "Vertical is simpler; go horizontal for its limit or for redundancy"],
    ["What new problem do many servers create?", "Shared state and traffic distribution"],
    ["When would you add a cache?", "Read-heavy, repeated, slow-to-fetch data"],
    ["When would you add a queue?", "Work the user need not wait for, or traffic spikes"],
    ["Where do you store videos?", "Object storage + CDN; only the URL in the database"],
    ["Why is DNS distributed?", "Scale, frequent changes, no single point of failure"],
    ["Chat app: which API style?", "WebSocket for live messages, REST for the rest"]], 0.6, 1.75, [5.0, 7.13], { rowH: 0.57 });
}
{
  const s = slide("A first answer framework for design questions", "Added for interview prep. It follows the lecture's advice: understand the application before drawing boxes.");
  text(s, "Added for interview prep", 9.5, 0.32, 3.2, 0.3, { fontSize: 12, color: RUST, align: "right" });
  [["1  Features", "What must it do?"], ["2  Qualities", "Users, latency, uptime, in numbers"], ["3  Problem type", "Data or compute heavy?"], ["4  APIs and data", "Endpoints and what you store"], ["5  Diagram", "Client → LB → servers → DB"], ["6  Bottlenecks", "Add cache, queue, replicas, CDN"]].forEach(([h, b], i) => {
    const x = 0.6 + (i % 3) * 4.2, y = i < 3 ? 1.9 : 4.1;
    node(s, h, x, y, 3.5, 1.3, i < 3 ? BLUE : NAVY, { sub: b, size: 17 });
    if (i % 3 < 2) arrow(s, x + 3.5, y + 0.65, x + 4.2, y + 0.65);
  });
  arrow(s, 10.75, 3.2, 10.75, 3.65, { none: true }); arrow(s, 10.75, 3.65, 2.35, 3.65, { none: true }); arrow(s, 2.35, 3.65, 2.35, 4.1);
  takeaway(s, "Say your trade-offs out loud. Only add a component when a requirement calls for it.");
}

flush();
pres.writeFile({ fileName: OUT }).then(() => applyTheme(OUT, THEME)).then(() => console.log("ok"));
