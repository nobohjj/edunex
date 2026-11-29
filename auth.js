/*
  ФАЙЛ: auth.js
  КАКВО Е ТОЗИ ФАЙЛ?
  Това е JavaScript - "езикът за действия" в сайтовете. Той оживява страницата
  auth.html: превключва между Вход и Регистрация, изпраща данните към сървъра
  и пренасочва потребителя към таблото (dashboard.html) след успех.

  МИНИ-РЕЧНИК, за да се чете по-лесно:
  - const    = създава "кутийка" (променлива) с име, чиято стойност не се сменя.
  - function = именувана група от команди, която може да се извика по-късно.
  - document = цялата отворена страница; през него JS "пипа" елементите ѝ.
  - => (стрелка) = кратък запис на функция: (вход) => { какво да прави }
  - API = адрес на сървър, към който изпращаме и от който получаваме данни.
  - localStorage = малка "бележка" в браузъра, която остава и след затваряне.
  - sessionStorage = подобна бележка, но изчезва при затваряне на раздела.
*/

// Намира ВСИЧКИ бутони с клас "tab-button" (бутоните "Вход" и "Регистрация") и ги пази в променливата tabs
const tabs = document.querySelectorAll(".tab-button");
// Намира всички форми с клас "auth-form" (формата за вход и формата за регистрация)
const forms = document.querySelectorAll(".auth-form");
// Намира ПЪРВИЯ елемент с клас "switch-link" - връзката "Създайте нов" най-долу
const switchLink = document.querySelector(".switch-link");
// Адресът на сървъра (API), с който говори сайтът. Всички заявки тръгват от този адрес
const apiBase = "https://edunex-api.drilskib.workers.dev";

// Функция, която показва избрания раздел ("login" или "register"). Получава името на раздела в name
function activateTab(name) {
  // Минава през всеки бутон-раздел един по един (forEach = "за всеки")
  tabs.forEach((tab) => {
    // Ако data-tab на бутона съвпада с избраното име, му слага клас "active" (оцветява го като избран); иначе го маха
    tab.classList.toggle("active", tab.dataset.tab === name);
  });

  // Минава през всяка форма
  forms.forEach((form) => {
    // Показва формата само ако id-то ѝ е "login-form" или "register-form" според избраното; другата се скрива
    form.classList.toggle("active", form.id === `${name}-form`);
  });
}

// За всеки бутон-раздел...
tabs.forEach((button) => {
  // ...при клик (click) извиква activateTab с името на раздела, записано в data-tab на бутона
  button.addEventListener("click", () => activateTab(button.dataset.tab));
});

// Когато потребителят кликне върху "Създайте нов"...
switchLink.addEventListener("click", (event) => {
  // ...спира обичайното поведение на връзката (иначе страницата щеше да "скочи" най-горе)
  event.preventDefault();
  // ...и показва раздела за регистрация
  activateTab("register");
});

// Намира формата за регистрация и слага "слушател" за изпращането ѝ (submit)
document
  .querySelector("#register-form")
  // "async" значи, че функцията може да "изчаква" отговор от сървъра, без да замръзва страницата
  .addEventListener("submit", async (event) => {
    // Спира стандартното презареждане на страницата при изпращане на форма
    event.preventDefault();
    // Събира всичко, което е написано в полетата на формата (event.currentTarget е самата форма)
    const form = new FormData(event.currentTarget);
    // Подготвя "пакет" с данни за изпращане към сървъра
    const body = {
      // Името, написано в полето "Име"
      name: form.get("register-name"),
      // Ролята (например учител или HR)
      role: form.get("register-role"),
      // Microsoft имейлът
      microsoftEmail: form.get("register-microsoft-email"),
      // Същият имейл се праща и като обикновен "email" (сървърът очаква и двете имена)
      email: form.get("register-microsoft-email"),
      // Паролата
      password: form.get("register-password"),
      // Повторената парола - сървърът проверява дали двете съвпадат
      passwordConfirmation: form.get("register-password-confirm"),
    };
    // Изпраща пакета към адреса за регистрация и "изчаква" (await) отговора
    await submitAuth(`${apiBase}/api/auth/register`, body);
  });

// Обща функция за изпращане на данни за вход или регистрация. endpoint = към кой адрес, body = какви данни
async function submitAuth(endpoint, body) {
  // "try" = опитай да изпълниш този блок; ако стане грешка, прехвърли се към "catch" най-долу
  try {
    // fetch изпраща заявка през интернет към сървъра и изчаква отговора
    const response = await fetch(endpoint, {
      // POST = "изпращам данни" (за разлика от GET = "само искам данни")
      method: "POST",
      // Заглавки (допълнителна информация за заявката)
      headers: {
        // Казва на сървъра, че данните са във формат JSON (стандартен текстов формат за данни)
        "Content-Type": "application/json",
      },
      // Превръща пакета в JSON текст, за да може да пътува по интернет
      body: JSON.stringify(body),
    });

    // Проверява дали отговорът е JSON. Ако не е (например сървърът не работи), хвърля собствена грешка
    if (!response.headers.get("content-type")?.includes("application/json")) {
      // "throw new Error" прекъсва работата и праща съобщение за грешка към catch
      throw new Error("Удостоверяването изисква стартиран EduNex сървър.");
    }

    // Чете отговора на сървъра и го превръща от текст в използваем обект
    const result = await response.json();

    // response.ok е true при успех. Ако НЕ е успех (!)...
    if (!response.ok) {
      // ...хвърля грешка със съобщението от сървъра или с общо съобщение, ако няма такова
      throw new Error(result.error || "Грешка при удостоверяването.");
    }

    // Определя данните за потребителя: най-добре от сървъра (result.user)
    const user =
      result.user ||
      // Ако сървърът не е върнал потребител И адресът е за регистрация...
      (endpoint.endsWith("/api/auth/register")
        // ...създава потребителя от въведените данни
        ? {
          name: body.name,
          role: body.role,
          email: body.email || body.microsoftEmail,
          microsoftEmail: body.microsoftEmail,
        }
        // ...иначе (при вход) няма данни
        : null);
    // Ако има данни за потребител...
    if (user) {
      // ...ги записва в браузъра под име "edunexUser", за да "помни" кой е влязъл
      localStorage.setItem("edunexUser", JSON.stringify(user));
    }

    // Пренасочва браузъра към таблото (dashboard.html)
    window.location.assign("dashboard.html");
    // Ако нещо в "try" е объркало работата...
  } catch (error) {
    // ...показва изскачащо съобщение с текста на грешката
    alert(error.message);
  }
}

// Чете частта след знака # в адреса (например auth.html#register) и маха самия знак #
const hash = window.location.hash.replace("#", "");
// Ако адресът завършва на #register...
if (hash === "register") {
  // ...веднага отваря раздела за регистрация
  activateTab("register");
}

// Чете параметрите след ? в адреса (например ?microsoftConnected=1)
const authSearchParams = new URLSearchParams(window.location.search);

// Ако адресът съдържа microsoftConnected=1 (потребителят току-що е свързал Microsoft акаунт)...
if (authSearchParams.get("microsoftConnected") === "1") {
  // ...изтрива старите данни за потребителя (ще се влезе наново)
  localStorage.removeItem("edunexUser");
  // ...и оставя временна бележка, че Microsoft току-що е свързан (важи само за този раздел на браузъра)
  sessionStorage.setItem("microsoftJustConnected", "1");
}

// Намира формата за вход и слага слушател за изпращането ѝ
document
  .querySelector("#login-form")
  .addEventListener("submit", async (event) => {
    // Спира презареждането на страницата
    event.preventDefault();

    try {
      // Взима имейла от полето и маха излишните интервали в началото и края (trim)
      const microsoftEmail =
        document.getElementById("login-microsoft-email").value.trim();
      // Изпраща данните за вход към сървъра
      await submitAuth(`${apiBase}/api/auth/login`, {
        // Имейлът се праща с две имена, както и при регистрацията
        microsoftEmail,
        email: microsoftEmail,
        // Паролата, както е написана в полето
        password: document.getElementById("login-password").value,
      });
    } catch (error) {
      // При грешка показва съобщение
      alert(error.message);
    }
  });

// Ако в браузъра вече има записан потребител (вече е влизал) И НЕ току-що е свързан Microsoft...
if (
  localStorage.getItem("edunexUser") &&
  sessionStorage.getItem("microsoftJustConnected") !== "1"
) {
  // ...го праща направо към таблото, без да иска пак вход (replace не оставя тази страница в историята "назад")
  window.location.replace("dashboard.html");
}

// Ако има бележка за току-що свързан Microsoft...
if (sessionStorage.getItem("microsoftJustConnected") === "1") {
  // ...я изтрива, защото вече е свършила работата си
  sessionStorage.removeItem("microsoftJustConnected");
}