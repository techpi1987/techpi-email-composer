"use strict";
// Builds emails from templates in the browser. No AI service and no server.

const TYPES = {
  request: { label: "Ask for something", topic: "What do you need?", eg: "the March sales report", when: "Reply needed by",
    subject: t => `Request: ${t}`, open: t => `I'm writing to ask for ${t}.`, date: d => `Please could you reply by ${d}?`, close: "Thank you for your help." },
  meeting: { label: "Arrange a meeting", topic: "What is the meeting about?", eg: "the project plan", when: "Suggested time",
    subject: t => `Meeting request: ${t}`, open: t => `I'd like to arrange a meeting about ${t}.`, date: d => `Would ${d} suit you?`, noDate: "Please let me know a time that suits you.", close: "" },
  reschedule: { label: "Move a meeting", topic: "Which meeting?", eg: "Friday's budget review", when: "New time",
    subject: t => `Rescheduling ${t}`, open: t => `I need to move ${t}.`, date: d => `Would ${d} work for you instead?`, noDate: "Please let me know a time that suits you.", close: "I'm sorry for any inconvenience." },
  followup: { label: "Follow up", topic: "What are you following up on?", eg: "my email about the contract", when: "Reply needed by",
    subject: t => `Follow-up: ${t}`, open: t => `I'm following up on ${t}.`, date: d => `Please could you reply by ${d}?`, noDate: "Please could you let me know where this stands?", close: "Thank you." },
  reminder: { label: "Send a reminder", topic: "What is it about?", eg: "the expense claims", when: "Due date",
    subject: t => `Reminder: ${t}`, open: t => `This is a reminder about ${t}.`, date: d => `The due date is ${d}.`, close: "If you've already done this, please ignore this message." },
  update: { label: "Give an update", topic: "What is the update about?", eg: "the website project", when: "Next update",
    subject: t => `Update: ${t}`, open: t => `Here's an update on ${t}.`, date: d => `You can expect the next update on ${d}.`, close: "Please let me know if you have any questions." },
  thanks: { label: "Say thank you", topic: "Thank you for...", eg: "your help with the launch", when: "",
    subject: t => `Thank you for ${t}`, open: t => `Thank you for ${t}.`, close: "I really appreciate it." },
  apology: { label: "Apologise", topic: "Sorry for...", eg: "the late delivery", when: "Will be fixed by",
    subject: t => `Apology for ${t}`, open: t => `I'm sorry for ${t}.`, date: d => `This will be put right by ${d}.`, close: "Thank you for your patience." },
  decline: { label: "Say no politely", topic: "What are you declining?", eg: "the invitation to speak", when: "",
    subject: t => `Regarding ${t}`, open: t => `Thank you for ${t}. Unfortunately, I can't accept this time.`, close: "I hope you understand." },
  leave: { label: "Request leave", topic: "Leave dates", eg: "5 to 9 January", when: "Reply needed by",
    subject: t => `Leave request: ${t}`, open: t => `I'd like to request leave for ${t}.`, date: d => `Please could you confirm by ${d}?`, noDate: "Please let me know if this is approved.", close: "Thank you." },
};
const FULL = { "I'm": "I am", "I'd": "I would", "Here's": "Here is", "can't": "cannot", "you've": "you have" };
const SHORTHAND = { pls: "please", plz: "please", u: "you", ur: "your", thx: "thanks", tmrw: "tomorrow", b4: "before", msg: "message", i: "I" };

function tidy(line) {
  let s = line.replace(/^[\s•*-]+/, "").replace(/\s+/g, " ").trim();
  if (!s) return "";
  s = s.replace(/(?<![\w@.\/'’-])[A-Za-z0-9]+(?![\w@\/'’-]|\.\w)/g, w =>
    Object.hasOwn(SHORTHAND, w) ? SHORTHAND[w] : w);
  s = s[0].toUpperCase() + s.slice(1);
  return /[.!?:]$/.test(s) ? s : s + ".";
}

function compose({ type, to, from, topic, details, when, tone }) {
  const t = TYPES[type];
  const subjectTopic = topic.trim().replace(/[.!?]+$/, "");
  let own = [t.open(subjectTopic)];
  let ask = when && t.date ? t.date(when.trim()) : t.noDate || "";
  let close = t.close;
  const formal = s => tone === "formal" ? s.replace(/\b(I'm|I'd|Here's|can't|you've)/g, m => FULL[m]) : s;
  const lines = details.split("\n").map(tidy).filter(Boolean);
  const name = to.trim();
  const hello = { friendly: `Hi${name ? " " + name : ""},`, professional: `Hello${name ? " " + name : ""},`, formal: name ? `Dear ${name},` : "Dear Sir or Madam," }[tone];
  const bye = { friendly: "Thanks,", professional: "Kind regards,", formal: "Yours sincerely," }[tone];
  // Change only the template's own words, never what the person typed.
  if (tone === "formal") {
    const mark = "\u0000";
    own = [formal(t.open(mark)).replace(mark, () => subjectTopic)];
    if (when && t.date) ask = formal(t.date(mark)).replace(mark, () => when.trim());
    close = formal(close);
  }
  const body = [hello, own.join(" "), lines.length > 1 ? lines.map(l => "- " + l).join("\n") : lines[0], [ask, close].filter(Boolean).join(" "), `${bye}\n${from.trim() || "[Your name]"}`];
  const subject = t.subject(subjectTopic);
  return { subject: subject[0].toUpperCase() + subject.slice(1), body: body.filter(Boolean).join("\n\n") };
}

const $ = id => document.getElementById(id);
const say = text => { $("status").textContent = text; };

function showType() {
  const t = TYPES[$("type").value];
  $("topicLabel").textContent = t.topic;
  $("topic").placeholder = "Example: " + t.eg;
  $("whenBox").hidden = !t.when;
  $("whenLabel").textContent = t.when ? t.when + " (optional)" : "";
}

function updateLink() {
  const link = $("openOutlook");
  if (link) link.href = "https://outlook.office.com/mail/deeplink/compose?subject=" +
    encodeURIComponent($("subject").value) + "&body=" + encodeURIComponent($("body").value);
}

function write(event) {
  event.preventDefault();
  const type = $("type").value;
  const email = compose({ type, to: $("to").value, from: $("from").value, topic: $("topic").value,
    details: $("details").value, when: TYPES[type].when ? $("when").value : "", tone: $("tone").value });
  $("subject").value = email.subject;
  $("body").value = email.body;
  $("result").hidden = false;
  updateLink();
  say("");
  try { localStorage.setItem("myName", $("from").value); } catch { /* storage may be blocked */ }
  $("result").scrollIntoView({ behavior: "smooth" });
}

async function copy() {
  const text = `Subject: ${$("subject").value}\n\n${$("body").value}`;
  try {
    await navigator.clipboard.writeText(text);
    say("Copied.");
  } catch { // Teams and Outlook can block the newer clipboard method
    const box = document.createElement("textarea");
    box.value = text;
    document.body.append(box);
    box.select();
    const ok = document.execCommand("copy");
    box.remove();
    say(ok ? "Copied." : "Copying is blocked here. Select the text and press Ctrl+C.");
  }
}

function start() {
  for (const [key, t] of Object.entries(TYPES)) $("type").add(new Option(t.label, key));
  try { $("from").value = localStorage.getItem("myName") || ""; } catch { /* ignore */ }
  showType();
  $("type").addEventListener("change", showType);
  $("form").addEventListener("submit", write);
  $("copy").addEventListener("click", copy);
  $("subject").addEventListener("input", updateLink);
  $("body").addEventListener("input", updateLink);
  setTheme(matchMedia("(prefers-color-scheme: dark)").matches);
}
function setTheme(dark) { document.documentElement.dataset.theme = dark ? "dark" : "light"; }
start();
