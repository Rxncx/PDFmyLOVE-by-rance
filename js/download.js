// Page 3: download the Word file (starts by itself after converting).
(async () => {
  const file = await Store.get("docx");
  if (!file) { location.replace("index.html"); return; }

  const button = document.getElementById("downloadBtn");
  button.href = URL.createObjectURL(file.blob);
  button.download = file.name;

  if (file.scanned) {
    document.getElementById("heading").textContent =
      "This PDF is a scanned image, so the Word file has pictures of the pages only";
  }

  // auto download once; refreshing the page will not download again
  if (new URLSearchParams(location.search).has("auto")) {
    history.replaceState(null, "", location.pathname);
    button.click();
  }

  document.getElementById("deleteBtn").addEventListener("click", async () => {
    await Store.remove("pdf");
    await Store.remove("docx");
    location.href = "index.html";
  });
})();
