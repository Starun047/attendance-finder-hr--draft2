// Entry point for the modular Attendance Finder app.
window.addEventListener("DOMContentLoaded", async () => {
  if (!window.XLSX) {
    const status = document.getElementById("status");
    if (status) {
      status.textContent = "Excel library failed to load. Check your internet connection and reload.";
      status.className = "status warning";
    }
    return;
  }
  try {
    await import("./attendance-core.js");
  } catch (error) {
    console.error("Attendance app startup failed:", error);
    const status = document.getElementById("status");
    if (status) {
      status.textContent = "App startup failed. Open browser console for details.";
      status.className = "status warning";
    }
  }
});
