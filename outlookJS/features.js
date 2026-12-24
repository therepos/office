// ----------------- helpers -----------------
const status = (msg) =>
  (document.getElementById("status").textContent = msg);

// Office calls back with a result; a failed one must stop the feature. An empty body taken for the
// message would be written back over it
const call = (ask) =>
  new Promise((resolve, reject) => {
    ask((res) =>
      res.status === Office.AsyncResultStatus.Succeeded
        ? resolve(res.value)
        : reject(new Error(res.error?.message || "Outlook refused the request"))
    );
  });

const getHtml = () =>
  call((done) =>
    Office.context.mailbox.item.body.getAsync(Office.CoercionType.Html, done)
  );

const setHtml = (h) =>
  call((done) =>
    Office.context.mailbox.item.body.setAsync(
      h,
      { coercionType: Office.CoercionType.Html },
      done
    )
  );

const getSelectedHtml = async () => {
  const value = await call((done) =>
    Office.context.mailbox.item.getSelectedDataAsync(
      Office.CoercionType.Html,
      done
    )
  );
  return value?.data || "";
};

// Runs a feature and shows why it stopped, if it did
const run = (feature) => async () => {
  try {
    await feature();
  } catch (e) {
    status(`Failed: ${e.message}`);
    console.error(e);
  }
};

const wrapDiv = (html) => {
  const d = document.createElement("div");
  d.innerHTML = html;
  return d;
};

// ----------------- features -----------------
async function formatTables() {
  status("Formatting tables…");
  const html = await getHtml(),
    div = wrapDiv(html);
  const border = "1pt solid #d9d9d9",
    pad = "0.1in";
  div.querySelectorAll("table").forEach((t) => {
    t.style.borderCollapse = "collapse";
    t.style.border = border;
    t.querySelectorAll("th,td").forEach((c) => {
      c.style.border = border;
      c.style.padding = pad;
    });
  });
  await setHtml(div.innerHTML);
  status("Tables formatted ✓");
}

// The image's own size; where the pane cannot load it (an attached image, "cid:"), the size it has now
async function imageSize(img) {
  const probe = new Image();
  const loaded = await new Promise((resolve) => {
    probe.onload = () => resolve(true);
    probe.onerror = () => resolve(false);
    setTimeout(() => resolve(false), 5000);
    probe.src = img.getAttribute("src");
  });
  if (loaded && probe.naturalWidth)
    return { width: probe.naturalWidth, height: probe.naturalHeight };
  const px = (name) =>
    parseFloat(img.style[name].endsWith("px") ? img.style[name] : img.getAttribute(name));
  const width = px("width"),
    height = px("height");
  return width > 0 && height > 0 ? { width, height } : null;
}

// Compose only
async function resizeImages60() {
  status("Resizing selected image…");

  // Step 1: Get selected HTML
  const selectedHtml = await getSelectedHtml();

  if (!selectedHtml.trim()) {
    status("Select an image first.");
    return;
  }

  const selectedDiv = wrapDiv(selectedHtml);
  const selectedImg = selectedDiv.querySelector("img");

  if (!selectedImg) {
    status("Selected content is not an image.");
    return;
  }

  const selectedSrc = selectedImg.getAttribute("src");
  if (!selectedSrc) {
    status("Could not identify selected image.");
    return;
  }

  // Step 2: Get full body HTML
  const fullHtml = await getHtml();
  const fullDiv = wrapDiv(fullHtml);

  // Step 3: Find matching image in full body
  const matchingImg = Array.from(fullDiv.querySelectorAll("img")).find(
    (img) => img.getAttribute("src") === selectedSrc
  );

  if (!matchingImg) {
    status("Could not find selected image in body.");
    return;
  }

  // Step 4: 60% of the image's own size, as a real width and height: mail apps ignore CSS transforms
  const size = await imageSize(matchingImg);
  if (!size) {
    status("Could not read the size of the image.");
    return;
  }
  const w = Math.round(size.width * 0.6),
    h = Math.round(size.height * 0.6);
  matchingImg.style.transform = "";
  matchingImg.style.transformOrigin = "";
  matchingImg.setAttribute("width", w);
  matchingImg.setAttribute("height", h);
  matchingImg.style.width = w + "px";
  matchingImg.style.height = h + "px";

  // Step 5: Write back full HTML
  await setHtml(fullDiv.innerHTML);
  status("Selected image resized ✓");
}

async function setWholeBodyFont(family, sizePt) {
  status(`Setting ${family}${sizePt ? " " + sizePt : ""}…`);
  const html = await getHtml(),
    div = wrapDiv(html);
  // Text that is in no element of its own gets one
  Array.from(div.childNodes).forEach((n) => {
    if (n.nodeType !== Node.TEXT_NODE || !n.textContent.trim()) return;
    const span = document.createElement("span");
    n.replaceWith(span);
    span.append(n);
  });
  div
    .querySelectorAll(
      "p,div,span,font,a,td,th,li,blockquote,pre,h1,h2,h3,h4,h5,h6"
    )
    .forEach((el) => {
      el.style.fontFamily = family;
      if (sizePt) el.style.fontSize = sizePt + "pt";
    });
  await setHtml(div.innerHTML);
  status("Font applied ✓");
}

const setArial11 = () =>
  setWholeBodyFont("Arial, Helvetica, sans-serif", 11);
const setTimes = () =>
  setWholeBodyFont('"Times New Roman", Times, serif');

async function setSelectionBlue() {
  status("Coloring selection blue…");

  const html = await getSelectedHtml();
  if (!html.trim()) {
    status("Select some text first.");
    return;
  }

  // Parts with a colour of their own would keep it
  const div = wrapDiv(html);
  div.querySelectorAll("*").forEach((el) => {
    if (el.style.color) el.style.color = "";
    if (el.tagName === "FONT") el.removeAttribute("color");
  });
  const span = document.createElement("span");
  span.style.color = "#0078d4";
  span.innerHTML = div.innerHTML;

  await call((done) =>
    Office.context.mailbox.item.setSelectedDataAsync(
      span.outerHTML,
      { coercionType: Office.CoercionType.Html },
      done
    )
  );
  status("Selection colored ✓");
}

// ----------------- UI -----------------
Office.onReady(() => {
  const $ = (id) => document.getElementById(id);

  $("btnFormat").onclick = run(formatTables);
  $("btnImg60").onclick = run(resizeImages60);
  $("btnArial11").onclick = run(setArial11);
  $("btnTimes").onclick = run(setTimes);
  $("btnSelBlue").onclick = run(setSelectionBlue);

});
