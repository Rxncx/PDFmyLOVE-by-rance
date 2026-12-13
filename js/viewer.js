// Page 2: the "view" button opens a popup with every page of the PDF.
(() => {
  const viewer = document.getElementById("viewer");
  const pages = document.getElementById("viewerPages");
  const count = document.getElementById("viewerCount");
  let pdf = null;
  let session = 0; // changes on every open/close so old drawing stops

  async function open() {
    const mine = ++session;
    document.getElementById("viewerName").textContent = current.name;
    count.textContent = "Loading...";
    pages.textContent = "";
    viewer.showModal();
    pages.scrollTop = 0;

    try {
      const doc = await pdfjsLib.getDocument({ data: current.data.slice(0) }).promise;
      if (mine !== session) { doc.destroy(); return; }
      pdf = doc;
      count.textContent = doc.numPages + (doc.numPages === 1 ? " page" : " pages");

      // draw the pages one by one, top to bottom
      for (let n = 1; n <= doc.numPages && mine === session; n++) {
        const page = await doc.getPage(n);
        const base = page.getViewport({ scale: 1 });
        const sharp = Math.min(window.devicePixelRatio || 1, 2);
        const viewport = page.getViewport({ scale: (760 / base.width) * sharp });
        const canvas = document.createElement("canvas");
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        canvas.setAttribute("aria-label", "Page " + n);
        if (mine !== session) break;
        pages.appendChild(canvas);
        await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
        page.cleanup();
      }
    } catch (e) {
      if (mine === session) count.textContent = "Could not show this file";
    }
  }

  function cleanUp() {
    session++;
    if (pdf) pdf.destroy();
    pdf = null;
    pages.textContent = "";
  }

  document.getElementById("viewBtn").addEventListener("click", open);
  document.getElementById("closeViewer").addEventListener("click", () => viewer.close());
  // clicking the dark area outside the popup also closes it
  viewer.addEventListener("click", e => { if (e.target === viewer) viewer.close(); });
  viewer.addEventListener("close", cleanUp); // also runs when Esc is pressed
})();
