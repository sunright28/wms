// WMS 線上版版本單一來源：改版時只改這裡，並同步 GitHub 標籤與 CHANGELOG.md
window.WMS_VERSION = "v0.9.1-test";
document.addEventListener("DOMContentLoaded", () => {
    document.querySelectorAll("[data-wms-version]").forEach((el) => {
        el.textContent = window.WMS_VERSION;
    });
});
