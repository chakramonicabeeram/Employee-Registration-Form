// Read the saved theme from the browser cookie
function getSavedTheme() {
    const match = document.cookie.match(/(?:^|; )theme=([^;]*)/);
    return match ? decodeURIComponent(match[1]) : "light";
}

// Apply the saved theme
function applyTheme() {
    const theme = getSavedTheme();
    document.body.classList.remove("light", "dark");
    document.body.classList.add(theme);
}

// Save and apply a new theme
function changeTheme(theme) {
    if (theme !== "light" && theme !== "dark") {
        return;
    }

    document.cookie = "theme=" + theme + "; max-age=31536000; path=/; SameSite=Lax";
    applyTheme();
}

// Apply the saved theme when the page loads
document.addEventListener("DOMContentLoaded", applyTheme);