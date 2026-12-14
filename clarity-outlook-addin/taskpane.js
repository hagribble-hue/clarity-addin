// Demo rules only. A real version would replace propose() with a call to the AI service.
const SAMPLE = [
  ["Hey Sam,", "Hi Sam,", "Greeting", 'Company emails open with "Hi"'],
  ["Just wanted to chuck over the quote we talked about.", "Thank you for your time last week. Here is the quote we discussed.", "Opening", "Say why you are writing"],
  ["It's $4,800 all up and we can kick off 18 January if you give us the nod by Friday 18 December.", "Price: $4,800\nStart date: 18 January\nApproval needed by: Friday 18 December", "Layout", "Key facts go on their own lines"],
  ["Cheers,\nJess", "Kind regards,\nJess Taylor\nHarbour & Co", "Sign-off", "Full name and company"]
];
const squash = (s) => s.replace(/\s+/g, " ").trim();

// Returns pieces of the draft; a piece with a title is a change the writer can undo.
function propose(text, fullName) {
  if (squash(text) === squash(SAMPLE.map((s) => s[0]).join(" "))) {
    return { sep: "\n\n", pieces: SAMPLE.map(([from, to, title, why]) => ({ from, to, title, why, on: true })) };
  }
  const pieces = text.replace(/\r\n?/g, "\n").split("\n").map((line) => ({ from: line }));
  const change = (p, to, title, why) => Object.assign(p, { to, title, why, on: true });
  const first = pieces.find((p) => p.from.trim());
  if (first) {
    const m = first.from.trim().match(/^(?:([Hh]ey|[Hh]iya|[Hh]ello|[Yy]o|[Hh]i)[ ,]+([A-Z][\w'-]*)\s*[,!.]*|([A-Z][\w'-]*)\s*[,!])$/);
    const name = m && (m[2] || m[3]);
    if (name && !/^(Thanks|Cheers|Regards)$/.test(name) && first.from !== "Hi " + name + ",") {
      change(first, "Hi " + name + ",", "Greeting", 'Company emails open with "Hi"');
    }
  }
  const i = pieces.findIndex((p) => /^\s*(cheers|thanks|thx|ta|regards|best)\s*[,!.]*\s*$/i.test(p.from));
  if (i >= 0) {
    change(pieces[i], "Kind regards,", "Sign-off", 'Company emails close with "Kind regards"');
    const next = pieces.slice(i + 1).find((p) => p.from.trim());
    const given = (fullName || "").split(" ")[0];
    if (next && given && next.from.trim() === given && fullName !== given) change(next, fullName, "Your name", "Sign with your full name");
  }
  return { sep: "\n", pieces };
}
const build = (r) => r.pieces.map((p) => (p.on ? p.to : p.from)).join(r.sep);

const $ = (id) => document.getElementById(id);
let result = null, original = "";

Office.onReady(() => {
  const body = Office.context.mailbox.item.body;
  const fail = (r) => {
    if (r.status === Office.AsyncResultStatus.Succeeded) return false;
    $("status").textContent = "Outlook could not do that: " + r.error.message + " Try again.";
    return true;
  };
  const read = (done) => body.getAsync(Office.CoercionType.Text, (r) => { if (!fail(r)) done(r.value); });
  const write = (text, done) => body.setAsync(text, { coercionType: Office.CoercionType.Text }, (r) => { if (!fail(r)) done(); });
  const reset = () => { result = null; $("list").replaceChildren(); ["preview", "warn", "use"].forEach((id) => ($(id).hidden = true)); };

  function render() {
    const changes = result.pieces.filter((p) => p.title);
    $("list").replaceChildren(...changes.map((p) => {
      const card = document.createElement("div"), text = document.createElement("div"), title = document.createElement("strong"), why = document.createElement("div"), b = document.createElement("button");
      card.className = "change"; title.textContent = p.title; why.textContent = p.why;
      b.type = "button"; b.textContent = p.on ? "Undo" : "Redo";
      b.onclick = () => { p.on = !p.on; render(); };
      text.append(title, why); card.append(text, b);
      return card;
    }));
    $("status").textContent = changes.filter((p) => p.on).length + " of " + changes.length + " changes selected";
    $("preview").textContent = build(result);
    ["preview", "warn", "use"].forEach((id) => ($(id).hidden = false));
  }

  $("sample").onclick = () => read((text) => {
    if (text.trim()) { $("status").textContent = "Your email already has text. Clear it or start a new email first."; return; }
    write(SAMPLE.map((s) => s[0]).join("\n\n"), () => { reset(); $("status").textContent = "Sample added. Now match the style."; });
  });
  $("match").onclick = () => read((text) => {
    reset(); original = text;
    result = propose(text, Office.context.mailbox.userProfile.displayName);
    if (result.pieces.some((p) => p.title)) render();
    else { result = null; $("status").textContent = "The demo rules found nothing to change in this draft."; }
  });
  $("use").onclick = () => read((now) => {
    if (now !== original) { reset(); $("status").textContent = "Your email changed since it was checked. Match the style again."; return; }
    write(build(result), () => { reset(); $("restore").hidden = false; $("status").textContent = "Your email has been updated."; });
  });
  $("restore").onclick = () => write(original, () => { $("restore").hidden = true; $("status").textContent = "Your original words are back."; });
});
