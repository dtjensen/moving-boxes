"use strict";
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["Files.ReadWrite.All"];
const app = document.getElementById("app");
const statusEl = document.getElementById("status");
let cfg, pca;

const say = (t) => { statusEl.textContent = t || ""; };
const pad = (n) => String(n).padStart(3, "0");
function el(tag, props = {}, ...kids) {
  const node = Object.assign(document.createElement(tag), props);
  node.append(...kids);
  return node;
}

async function token() {
  const account = pca.getAllAccounts()[0];
  if (account) {
    try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken; }
    catch (e) { if (!(e instanceof msal.InteractionRequiredAuthError)) throw e; }
  }
  await pca.acquireTokenRedirect({ scopes: SCOPES });
  return new Promise(() => {}); // page is leaving
}

async function graph(path, options = {}) {
  const headers = { Authorization: "Bearer " + (await token()), ...options.headers };
  return fetch(path.startsWith("http") ? path : GRAPH + path, { ...options, headers });
}
const at = (rel) => `/drives/${cfg.driveId}/items/${cfg.folderId}:/${rel}`;
function check(res) {
  if (!res.ok) throw new Error(`OneDrive said ${res.status}. ${res.status === 403 || res.status === 404
    ? "Is the MovingBoxes folder shared with this account?" : ""}`);
  return res;
}

async function children(rel, query = "") {
  let url = at(rel + ":/children") + query, items = [];
  while (url) {
    const res = await graph(url);
    if (res.status === 404) break;
    const data = await check(res).json();
    items = items.concat(data.value);
    url = data["@odata.nextLink"];
  }
  return items;
}

// Metadata first, then the pre-signed download URL (Graph /content redirects fail in browsers).
async function readBox(n) {
  const res = await graph(at(`boxes/${pad(n)}/box.json`));
  if (res.status === 404) return null;
  const meta = await check(res).json();
  const data = await (await fetch(meta["@microsoft.graph.downloadUrl"], { cache: "no-store" })).json();
  return { data, etag: meta.eTag };
}

async function writeBox(data, etag) {
  const headers = { "Content-Type": "application/json" };
  if (etag) headers["If-Match"] = etag;
  const res = await graph(at(`boxes/${pad(data.box)}/box.json:/content`),
    { method: "PUT", headers, body: JSON.stringify(data, null, 2) });
  if (res.status === 412) throw new Error("Someone else changed this box. Copy your text, then reload.");
  return (await check(res).json()).eTag;
}

async function shrink(file) {
  const img = new Image();
  img.src = URL.createObjectURL(file);
  await img.decode();
  const scale = Math.min(1, 1600 / Math.max(img.width, img.height));
  const canvas = el("canvas", { width: img.width * scale, height: img.height * scale });
  canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
  URL.revokeObjectURL(img.src);
  return new Promise((done) => canvas.toBlob(done, "image/jpeg", 0.82));
}

function picker(labelText, attrs, onFiles) {
  const input = el("input", { type: "file", accept: "image/*", ...attrs });
  input.onchange = () => { const files = [...input.files]; input.value = ""; onFiles(files); };
  return el("label", { className: "btn" }, labelText, input);
}

async function showBox(n) {
  say("Loading box…");
  const found = await readBox(n);
  app.replaceChildren();
  if (!found) {
    const make = el("button", { className: "primary", textContent: `Create box ${pad(n)}` });
    make.onclick = () => run(async () => {
      await writeBox({ box: n, room: "", destination: "", contents: "", copies: cfg.defaultCopies });
      await showBox(n);
    });
    app.append(el("h1", { textContent: `Box ${pad(n)}` }), el("p", { textContent: "Not set up yet." }), make, home());
    return say("");
  }
  const { data } = found;
  let etag = found.etag, dirty = false;

  const choice = (list, value) => {
    const s = el("select");
    for (const v of ["", ...new Set([...list, value].filter(Boolean))]) s.append(el("option", { value: v, textContent: v || "Choose…" }));
    s.value = value;
    return s;
  };
  const room = choice(cfg.rooms, data.room), dest = choice(cfg.destinations, data.destination);
  const contents = el("textarea", { rows: 6, value: data.contents, placeholder: "One item per line. Use the mic on the keyboard to dictate." });
  room.oninput = dest.oninput = contents.oninput = () => { dirty = true; say("Not saved yet"); };

  const save = el("button", { className: "primary", textContent: "Save" });
  save.onclick = () => run(async () => {
    say("Saving…");
    Object.assign(data, { room: room.value, destination: dest.value, contents: contents.value });
    etag = await writeBox(data, etag);
    dirty = false;
    say("Saved ✓");
  });

  const grid = el("div", { className: "photos" });
  const showPhotos = async () => {
    const items = await children(`boxes/${pad(n)}/photos`, "?$expand=thumbnails");
    grid.replaceChildren(...items.map((p) => el("a", { href: p.webUrl, target: "_blank" },
      el("img", { src: p.thumbnails?.[0]?.medium?.url || p["@microsoft.graph.downloadUrl"], alt: p.name }))));
  };
  const upload = (files) => run(async () => {
    let done = 0;
    for (const file of files) {
      say(`Uploading photo ${done + 1} of ${files.length}…`);
      const name = `${new Date().toISOString().replace(/[:.]/g, "-")}-${done}.jpg`;
      check(await graph(at(`boxes/${pad(n)}/photos/${name}:/content`),
        { method: "PUT", headers: { "Content-Type": "image/jpeg" }, body: await shrink(file) }));
      done++;
    }
    await showPhotos();
    say(`${done} photo(s) uploaded ✓${dirty ? " — text not saved yet" : ""}`);
  });

  app.append(
    el("h1", { textContent: `Box ${pad(n)}` }),
    el("label", { textContent: "Room in the permanent house" }), room,
    el("label", { textContent: "Where it goes now" }), dest,
    el("label", { textContent: "Contents" }), contents, save,
    el("label", { textContent: "Photos" }),
    picker("📷 Take photo", { capture: "environment" }, upload),
    picker("Choose from library", { multiple: true }, upload),
    grid, home());
  window.onbeforeunload = () => (dirty ? true : null);
  say("");
  await showPhotos();
}

const home = () => el("a", { className: "btn", href: "./", textContent: "All boxes / search" });

async function showList() {
  say("Loading boxes…");
  const folders = (await children("boxes")).filter((f) => /^\d+$/.test(f.name));
  const boxes = [];
  for (let i = 0; i < folders.length; i += 6) {
    const batch = await Promise.all(folders.slice(i, i + 6).map((f) => readBox(Number(f.name))));
    boxes.push(...batch.filter(Boolean).map((b) => b.data));
  }
  boxes.sort((a, b) => a.box - b.box);
  const search = el("input", { type: "search", placeholder: "Search contents, room, storage…" });
  const list = el("div");
  const render = () => {
    const words = search.value.toLowerCase().split(/\s+/).filter(Boolean);
    list.replaceChildren(...boxes.filter((b) => {
      const text = `${pad(b.box)} ${b.room} ${b.destination} ${b.contents}`.toLowerCase();
      return words.every((w) => text.includes(w));
    }).map((b) => el("a", { className: "row", href: `?b=${pad(b.box)}` },
      el("strong", { textContent: `${pad(b.box)} · ${b.room || "no room"} · ${b.destination || "—"}` }),
      el("div", { textContent: b.contents.slice(0, 90) }))));
  };
  search.oninput = render;
  app.replaceChildren(el("h1", { textContent: `${boxes.length} boxes` }), search, list);
  render();
  say("");
}

async function run(task) {
  try { await task(); } catch (e) { console.error(e); say(e.message); }
}

run(async () => {
  cfg = await (await fetch("config.json", { cache: "no-store" })).json();
  if (!cfg.clientId || !cfg.folderId) return say("Setup is not finished. Run box.py setup, then box.py deploy.");
  pca = new msal.PublicClientApplication({
    auth: { clientId: cfg.clientId, authority: "https://login.microsoftonline.com/consumers",
            redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage" },
  });
  await pca.initialize();
  await pca.handleRedirectPromise();
  await token();
  const n = parseInt(new URLSearchParams(location.search).get("b"), 10);
  await (n > 0 ? showBox(n) : showList());
});
