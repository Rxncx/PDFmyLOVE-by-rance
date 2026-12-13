// Page 2: show the first page of the PDF, then convert it.
const convertBtn = document.getElementById("convertBtn");
const convertText = document.getElementById("convertText");
const errorBox = document.getElementById("error");
const viewBtn = document.getElementById("viewBtn");
const removeBtn = document.getElementById("removeBtn");
let current = null;

async function showPreview() {
  current = await Store.get("pdf");
  if (!current) { location.replace("index.html"); return; }

  document.getElementById("fileName").textContent = current.name;
  convertBtn.disabled = viewBtn.disabled = true;
  errorBox.textContent = "";
  const canvas = document.getElementById("thumb");
  canvas.width = canvas.height = 0;

  try {
    // .slice(0) gives pdf.js its own copy of the file
    const pdf = await pdfjsLib.getDocument({ data: current.data.slice(0) }).promise;
    const page = await pdf.getPage(1);
    const base = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: 2 * Math.min(141 / base.width, 199 / base.height) });
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
    convertBtn.disabled = viewBtn.disabled = false;
    await pdf.destroy();
  } catch (e) {
    errorBox.textContent = e.name === "PasswordException"
      ? "This PDF is password protected. Please choose another file."
      : "This PDF could not be read. Please choose another file.";
  }
}

convertBtn.addEventListener("click", async () => {
  convertBtn.disabled = true;
  errorBox.textContent = "";
  convertText.textContent = "Converting...";
  removeBtn.disabled = true; // no removing in the middle of converting
  try {
    const result = await convertPdfToDocx(current.data.slice(0), (n, total) => {
      convertText.textContent = `Converting ${n}/${total}...`;
    });
    await Store.set("docx", {
      name: current.name.replace(/\.pdf$/i, "") + ".docx",
      blob: result.blob,
      scanned: !result.hasText
    });
    location.href = "download.html?auto=1";
  } catch (e) {
    console.error(e);
    errorBox.textContent = "Conversion failed. Please try another PDF.";
    convertText.textContent = "Convert to WORD";
    convertBtn.disabled = false;
    removeBtn.disabled = false;
  }
});

// "X" button: forget the uploaded file and go back to page 1
removeBtn.addEventListener("click", async () => {
  await Store.remove("pdf");
  await Store.remove("docx");
  location.replace("index.html");
});

// coming back with the browser's Back button
window.addEventListener("pageshow", e => { if (e.persisted) location.reload(); });

setupPicker(showPreview);
showPreview();
