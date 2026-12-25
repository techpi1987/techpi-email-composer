"use strict";
// Puts the finished text into the email that is open in Outlook.
const call = (target, method, ...args) => new Promise((resolve, reject) =>
  target[method](...args, r => r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error)));
const escapeHtml = s => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

Office.onReady(async info => {
  if (info.host !== Office.HostType.Outlook) { say("Open this page from an email in Outlook."); return; }
  $("insert").disabled = false;
  const mailbox = Office.context.mailbox;
  if (!$("from").value) $("from").value = mailbox.userProfile.displayName || "";
  try {
    const people = await call(mailbox.item.to, "getAsync");
    const name = people.length === 1 ? people[0].displayName : "";
    if (name && !name.includes("@") && !name.includes(",") && !$("to").value) $("to").value = name.split(" ")[0];
  } catch { /* the name can be typed instead */ }
});

$("insert").addEventListener("click", async () => {
  const item = Office.context.mailbox.item;
  const text = $("body").value;
  try {
    const type = await call(item.body, "getTypeAsync");
    const html = type === Office.CoercionType.Html;
    await call(item.body, "setSelectedDataAsync", html ? escapeHtml(text).replace(/\n/g, "<br>") + "<br>" : text + "\n", { coercionType: type });
    // Keep the subject of a reply or one that was already typed.
    const current = await call(item.subject, "getAsync");
    if (!current.trim()) await call(item.subject, "setAsync", $("subject").value);
    say("Added to your email. Check it before you send.");
  } catch (error) {
    say("Outlook could not add the text. Use Copy instead. " + (error.message || ""));
  }
});
