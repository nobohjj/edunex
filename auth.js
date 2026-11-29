const tabs = document.querySelectorAll(".tab-button");
const forms = document.querySelectorAll(".auth-form");
const switchLink = document.querySelector(".switch-link");
const apiBase = "https://edunex-api.drilskib.workers.dev";

function activateTab(name) {
  tabs.forEach((tab) => {
    tab.classList.toggle("active", tab.dataset.tab === name);
  });

  forms.forEach((form) => {
    form.classList.toggle("active", form.id === `${name}-form`);
  });
}

tabs.forEach((button) => {
  button.addEventListener("click", () => activateTab(button.dataset.tab));
});

switchLink.addEventListener("click", (event) => {
  event.preventDefault();
  activateTab("register");
});

document
  .querySelector("#register-form")
  .addEventListener("submit", async (event) => {
    event.preventDefault();
    const form = new FormData(event.currentTarget);
    const body = {
      name: form.get("register-name"),
      role: form.get("register-role"),
      microsoftEmail: form.get("register-microsoft-email"),
      email: form.get("register-microsoft-email"),
      password: form.get("register-password"),
      passwordConfirmation: form.get("register-password-confirm"),
    };
    await submitAuth(`${apiBase}/api/auth/register`, body);
  });

async function submitAuth(endpoint, body) {
  try {
    const response = await fetch(endpoint, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(body),
    });

    if (!response.headers.get("content-type")?.includes("application/json")) {
      throw new Error("Удостоверяването изисква стартиран EduNex сървър.");
    }

    const result = await response.json();

    if (!response.ok) {
      throw new Error(result.error || "Грешка при удостоверяването.");
    }

    const user =
      result.user ||
      (endpoint.endsWith("/api/auth/register")
        ? {
          name: body.name,
          role: body.role,
          email: body.email || body.microsoftEmail,
          microsoftEmail: body.microsoftEmail,
        }
        : null);
    if (user) {
      localStorage.setItem("edunexUser", JSON.stringify(user));
    }

    window.location.assign("dashboard.html");
  } catch (error) {
    alert(error.message);
  }
}

const hash = window.location.hash.replace("#", "");
if (hash === "register") {
  activateTab("register");
}

const authSearchParams = new URLSearchParams(window.location.search);

if (authSearchParams.get("microsoftConnected") === "1") {
  localStorage.removeItem("edunexUser");
  sessionStorage.setItem("microsoftJustConnected", "1");
}

document
  .querySelector("#login-form")
  .addEventListener("submit", async (event) => {
    event.preventDefault();

    try {
      const microsoftEmail =
        document.getElementById("login-microsoft-email").value.trim();
      await submitAuth(`${apiBase}/api/auth/login`, {
        microsoftEmail,
        email: microsoftEmail,
        password: document.getElementById("login-password").value,
      });
    } catch (error) {
      alert(error.message);
    }
  });

if (
  localStorage.getItem("edunexUser") &&
  sessionStorage.getItem("microsoftJustConnected") !== "1"
) {
  window.location.replace("dashboard.html");
}

if (sessionStorage.getItem("microsoftJustConnected") === "1") {
  sessionStorage.removeItem("microsoftJustConnected");
}