// Keeps the chosen PDF and the converted Word file while you move between pages.
const Store = (() => {
  function open() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open("pdfmylove", 1);
      req.onupgradeneeded = () => req.result.createObjectStore("files");
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  async function run(mode, action) {
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction("files", mode);
      const req = action(tx.objectStore("files"));
      tx.oncomplete = () => { db.close(); resolve(req.result); };
      tx.onerror = () => { db.close(); reject(tx.error); };
    });
  }
  return {
    set: (key, value) => run("readwrite", s => s.put(value, key)),
    get: key => run("readonly", s => s.get(key)),
    remove: key => run("readwrite", s => s.delete(key))
  };
})();

// Saves a newly picked PDF. Shared by page 1 and the "+" button on page 2.
async function savePdf(file) {
  const isPdf = file && (file.type === "application/pdf" || /\.pdf$/i.test(file.name));
  if (!isPdf) throw new Error("Please choose a PDF file.");
  await Store.set("pdf", { name: file.name, data: await file.arrayBuffer() });
  await Store.remove("docx");
}

// File input + drag and drop.
function setupPicker(onDone) {
  const input = document.getElementById("fileInput");
  const zone = document.getElementById("dropzone");
  const error = document.getElementById("error");

  async function use(file) {
    if (!file) return;
    error.textContent = "";
    try {
      await savePdf(file);
      onDone();
    } catch (e) {
      error.textContent = e.message || "Could not open that file.";
    }
  }
  input.addEventListener("change", () => { use(input.files[0]); input.value = ""; });
  zone.addEventListener("dragover", e => { e.preventDefault(); zone.classList.add("dragging"); });
  zone.addEventListener("dragleave", e => { if (!zone.contains(e.relatedTarget)) zone.classList.remove("dragging"); });
  zone.addEventListener("drop", e => {
    e.preventDefault();
    zone.classList.remove("dragging");
    use(e.dataTransfer.files[0]);
  });
}
