// Page 1: choose a PDF, then go to the preview page.
setupPicker(() => { location.href = "preview.html"; });

// lets keyboard users open the file explorer too
document.getElementById("selectBtn").addEventListener("keydown", e => {
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    document.getElementById("fileInput").click();
  }
});
