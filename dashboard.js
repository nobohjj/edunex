/*
  ФАЙЛ: dashboard.js
  КАКВО Е ТОЗИ ФАЙЛ?
  Това е "мозъкът" на таблото (dashboard.html). HTML-ът само РИСУВА бутоните и
  полетата, а този файл казва какво да се случи, когато потребителят ги натисне:
  - показва/скрива секциите (Начало, Документи, Задачи...);
  - говори със сървъра (worker.js) през интернет, за да вземе или запише данни
    от Microsoft (Excel, To Do, Outlook, Teams, OneDrive);
  - пълни списъците и таблиците със получените данни;
  - показва съобщения за грешка или за изчакване.

  МИНИ-РЕЧНИК (за хора без опит):
  - const        = "кутийка" с име, чието съдържание не се сменя след създаването.
  - let          = "кутийка", чието съдържание МОЖЕ да се сменя.
  - function     = именувана група от команди, която се стартира, като я "извикат".
  - async/await  = "изчакай отговор от интернет, без да замръзва страницата".
  - fetch(...)   = "изпрати заявка към сървъра и вземи отговор".
  - if / else    = "ако ... тогава ... иначе ...".
  - ?.           = "ако съществува" - безопасно четене (не дава грешка, ако нещо липсва).
  - ||           = "или" (ако лявото няма стойност, вземи дясното).
  - &&           = "и" (изпълни дясното само ако лявото е вярно).
  - !            = "не" (обръща вярно в невярно).
  - ===          = "точно равно на".
  - `текст ${х}` = текст, в който ${х} се заменя със стойността на х.
  - => (стрелка) = кратък запис на функция.
  - API / endpoint = адрес на сървъра, който върши конкретна работа.
  - DOM / елемент = "парче" от страницата (бутон, поле, списък).
  - localStorage / sessionStorage = малки "бележки" в браузъра.
  - Promise = "обещание" за резултат, който ще пристигне по-късно.
*/

// Адресът на нашия сървър (API). Всички заявки започват от него
const apiBase = "https://edunex-api.drilskib.workers.dev";
// Взима записания в браузъра потребител (от auth.js при вход). Ако няма такъв, стойността е null ("нищо")
const storedUser = JSON.parse(localStorage.getItem("edunexUser") || "null");
// Бутонът "Свържи или обнови Microsoft акаунт" от Настройки
const connectMicrosoftBtn = document.getElementById("connect-microsoft-btn");
// Кутията, която съдържа текста и бутона за свързване на Microsoft
const microsoftConnectControls = document.getElementById(
  "microsoft-connect-controls",
);
// Кутията с формите за създаване на задачи (скрита, докато Microsoft не е свързан)
const microsoftTodoControls = document.getElementById(
  "microsoft-todo-controls",
);
// Падащият списък, в който се избира в кой To Do списък да отиде новата задача
const microsoftTaskListSelect = document.getElementById(
  "microsoft-task-list",
);
// Формата за създаване на нов To Do списък
const createMicrosoftListForm = document.getElementById(
  "create-microsoft-list-form",
);
// Формата за създаване на нова задача
const createMicrosoftTaskForm = document.getElementById(
  "create-microsoft-task-form",
);
// Редът със състоянието на Excel (съобщения за напредък/грешки)
const excel365Status = document.getElementById("excel365-status");
// Списъкът, в който се показват файловете от Excel панела
const excelFilesList = document.getElementById("excel-files-list");
// Падащият списък с работни книги
const excelWorkbookSelect = document.getElementById("excel-workbook-select");
// Падащият списък с работни листове
const excelWorksheetSelect = document.getElementById("excel-worksheet-select");
// Мястото, където се рисува таблицата с прочетени данни от Excel
const excelDataOutput = document.getElementById("excel-data-output");
// Списъкът с резултати от търсене в Excel
const excelSearchResults = document.getElementById("excel-search-results");
// Помни за коя работна книга вече са заредени листовете (за да не се зареждат излишно). Първоначално - празно
let excelWorksheetsLoadedForWorkbook = "";
// Редът със състоянието на пощата (Outlook)
const outlookMailStatus = document.getElementById("outlook-mail-status");
// Списъкът с имейли
const outlookMessagesList = document.getElementById("outlook-messages-list");
// Кутията с подробностите на избран имейл
const outlookMessageDetail = document.getElementById("outlook-message-detail");
// Редът със състоянието на календара
const outlookCalendarStatus = document.getElementById("outlook-calendar-status");
// Падащият списък с календари
const outlookCalendarSelect = document.getElementById("outlook-calendar-select");
// Списъкът със събития
const outlookEventsList = document.getElementById("outlook-events-list");
// Кутията с подробности за избрано събитие
const outlookEventDetail = document.getElementById("outlook-event-detail");
// Списъкът с календарни групи
const outlookCalendarGroups = document.getElementById("outlook-calendar-groups");
// Помни кое е избраното чернова-съобщение (празно = няма избрана)
let selectedOutlookDraftId = "";
// Помни кое е избраното календарно събитие
let selectedCalendarEventId = "";
// Помни в коя папка на OneDrive се намираме в момента ("root" = основната папка)
let onedriveCurrentFolderId = "root";
// Списък с вече посетените папки, за да работи бутонът "Нагоре"
let onedriveFolderHistory = [];
// Помни избрания файл/папка в OneDrive (null = нищо не е избрано)
let selectedOnedriveItem = null;
// "Речник" (Map), в който елементите на OneDrive се пазят по техния номер (id), за бърз достъп
const onedriveItemsById = new Map();
// Помни към кой календар принадлежи избраното събитие
let selectedCalendarEventCalendarId = "";
// Редът със състоянието на Teams
const teamsStatus = document.getElementById("teams-status");
// Падащ списък с екипи
const teamsTeamSelect = document.getElementById("teams-team-select");
// Падащ списък с канали
const teamsChannelSelect = document.getElementById("teams-channel-select");
// Падащ списък с чатове
const teamsChatSelect = document.getElementById("teams-chat-select");
// Списък с каналите
const teamsChannelsList = document.getElementById("teams-channels-list");
// Списък с чатовете
const teamsChatsList = document.getElementById("teams-chats-list");
// Списък със съобщенията в канала
const teamsChannelMessagesList = document.getElementById("teams-channel-messages-list");
// Списък със съобщенията в чата
const teamsChatMessagesList = document.getElementById("teams-chat-messages-list");
// Създава НОВ параграф (<p>) чрез код - там ще се пише дали Microsoft е свързан
const microsoftConnectStatus = document.createElement("p");
// Дава на този параграф име (id), за да може да се стилизира/намира
microsoftConnectStatus.id = "microsoft-connect-status";
// Ако кутията за свързване съществува...
if (microsoftConnectControls) {
  // ...слага параграфа най-отгоре в нея (prepend = "добави в началото")
  microsoftConnectControls.prepend(microsoftConnectStatus);
}

// Редът, който показва обратно броене при ограничение от Microsoft
const microsoftThrottleCountdown = document.getElementById(
  "microsoft-throttle-countdown",
);
// Името, под което в браузъра се пази "до кога трябва да изчакаме" (Microsoft ограничава твърде честите заявки)
const microsoftRetryUntilKey = "edunexMicrosoftTodoRetryUntil";
// Списък с бутоните "Създай списък" и "Добави задача". filter(Boolean) премахва липсващите (ако някой бутон го няма на страницата)
const microsoftTodoSubmitButtons = [
  createMicrosoftListForm?.querySelector('button[type="submit"]'),
  createMicrosoftTaskForm?.querySelector('button[type="submit"]'),
].filter(Boolean);
// "Набор" (Set) с отметките на задачите - пази всяка отметка само веднъж
const microsoftTodoTaskCheckboxes = new Set();
// Набор с бутоните за изчистване на завършени задачи
const microsoftTodoClearButtons = new Set();
// Набор с бутоните, за които в момента тече изчистване
const microsoftTodoPendingClears = new Set();
// Набор с отметките, чиято промяна в момента се записва в Microsoft
const microsoftTodoPendingTaskUpdates = new Set();
// На колко време се опреснява списъкът със задачи: 30 000 милисекунди = 30 секунди (_ е само за по-лесно четене)
const taskRefreshInterval = 30_000;
// Флаг (знаме): true, ако в момента се зареждат задачи
let taskLoadInProgress = false;
// Флаг: true, ако е поискано ново зареждане, докато старото още тече
let taskReloadPending = false;
// Помни кой To Do списък е предпочитан/избран
let preferredMicrosoftListId = "";
// Помни кога (в милисекунди) изтича изчакването
let microsoftRetryUntil = 0;
// Помни "будилника" (таймера), който тиктака всяка секунда при изчакване
let microsoftRetryTimer = null;
// Обещание (Promise), което веднага е изпълнено с текущия потребител - така по-долу може да се използва .then / await
const currentUserPromise = Promise.resolve(storedUser);

// Функция: обновява надписа с обратното броене и включва/изключва бутоните според това дали сме ограничени
function updateMicrosoftThrottleCountdown() {
  // Колко секунди остават: (време за край - сега) / 1000, закръглено нагоре (Math.ceil)
  const remainingSeconds = Math.ceil(
    (microsoftRetryUntil - Date.now()) / 1000,
  );

  // Ако секундите са свършили (0 или по-малко) - ограничението е изтекло
  if (remainingSeconds <= 0) {
    // Нулира времето за край
    microsoftRetryUntil = 0;
    // Изтрива записаната бележка за изчакване
    sessionStorage.removeItem(microsoftRetryUntilKey);
    // Ако "будилникът" още тиктака...
    if (microsoftRetryTimer !== null) {
      // ...го спира
      window.clearInterval(microsoftRetryTimer);
      // ...и го изчиства
      microsoftRetryTimer = null;
    }
    // Ако надписът съществува...
    if (microsoftThrottleCountdown) {
      // ...го скрива
      microsoftThrottleCountdown.hidden = true;
      // ...и изтрива текста му
      microsoftThrottleCountdown.textContent = "";
    }
    // Включва отново бутоните за изпращане
    microsoftTodoSubmitButtons.forEach((button) => {
      button.disabled = false;
    });
    // Включва отметките - освен тези, които в момента се записват
    microsoftTodoTaskCheckboxes.forEach((checkbox) => {
      checkbox.disabled = microsoftTodoPendingTaskUpdates.has(checkbox);
    });
    // Включва бутоните за изчистване - освен тези, които в момента работят
    microsoftTodoClearButtons.forEach((button) => {
      button.disabled = microsoftTodoPendingClears.has(button);
    });
    // Опреснява списъка със задачи
    refreshTasks();
    // Излиза от функцията (return = "край")
    return;
  }

  // Ако има още оставащо време и надписът съществува...
  if (microsoftThrottleCountdown) {
    // ...пише съобщението с оставащите секунди
    microsoftThrottleCountdown.textContent =
      `Microsoft 365 е временно ограничен. Опитай отново след ${remainingSeconds} сек.`;
    // ...и го показва
    microsoftThrottleCountdown.hidden = false;
  }
  // Докато трае ограничението, изключва бутоните за изпращане
  microsoftTodoSubmitButtons.forEach((button) => {
    button.disabled = true;
  });
  // ...изключва отметките
  microsoftTodoTaskCheckboxes.forEach((checkbox) => {
    checkbox.disabled = true;
  });
  // ...и изключва бутоните за изчистване
  microsoftTodoClearButtons.forEach((button) => {
    button.disabled = true;
  });
}

// Функция: започва ново обратно броене за зададен брой секунди
function startMicrosoftThrottleCountdown(seconds) {
  // Поне 1 секунда, закръглена нагоре
  const duration = Math.max(1, Math.ceil(seconds));
  // Времето за край = сега + продължителността (в милисекунди)
  microsoftRetryUntil = Date.now() + duration * 1000;
  // Записва го в браузъра, за да не се загуби при презареждане на страницата
  sessionStorage.setItem(microsoftRetryUntilKey, String(microsoftRetryUntil));
  // Веднага обновява надписа
  updateMicrosoftThrottleCountdown();

  // Ако вече тиктака стар "будилник"...
  if (microsoftRetryTimer !== null) {
    // ...го спира, за да не има два
    window.clearInterval(microsoftRetryTimer);
  }
  // Пуска нов "будилник", който на всяка 1000 мс (1 сек) пуска обновяването
  microsoftRetryTimer = window.setInterval(
    updateMicrosoftThrottleCountdown,
    1000,
  );
}

// Функция: ако страницата е презаредена по време на изчакване, връща обратното броене
function restoreMicrosoftThrottleCountdown() {
  // Чете записаното време за край от браузъра и го прави число
  const savedRetryUntil = Number(
    sessionStorage.getItem(microsoftRetryUntilKey),
  );
  // Ако е валидно число и е в бъдещето...
  if (Number.isFinite(savedRetryUntil) && savedRetryUntil > Date.now()) {
    // ...го възстановява
    microsoftRetryUntil = savedRetryUntil;
    // ...показва надписа веднага
    updateMicrosoftThrottleCountdown();
    // ...и пуска будилника отново
    microsoftRetryTimer = window.setInterval(
      updateMicrosoftThrottleCountdown,
      1000,
    );
  } else {
    // Иначе изтрива старата ненужна бележка
    sessionStorage.removeItem(microsoftRetryUntilKey);
  }
}

// Функция: проверява дали отговорът на сървъра означава "ограничен си" и ако да - пуска броенето. Връща true/false
function startCountdownFromThrottleResponse(response, result, errorMessage) {
  // Ограничение има, ако: кодът на отговора е 429 ("твърде много заявки")...
  const isThrottled =
    response.status === 429 ||
    // ...или грешката съдържа текста на Microsoft за ограничение...
    errorMessage.includes("The app or user has been throttled.") ||
    // ...или сървърът е казал след колко секунди да опитаме пак
    (typeof result.retryAfterSeconds === "number" &&
      Number.isFinite(result.retryAfterSeconds));

  // Ако НЕ е ограничение - връща false (нищо не се прави)
  if (!isThrottled) return false;

  // Колко секунди да чакаме според сървъра
  const retryAfterSeconds = Number(result.retryAfterSeconds);
  // Стартира броенето: ако числото е валидно и положително - него, иначе 30 секунди
  startMicrosoftThrottleCountdown(
    Number.isFinite(retryAfterSeconds) && retryAfterSeconds > 0
      ? retryAfterSeconds
      : 30,
  );
  // Ако надписът съществува...
  if (microsoftThrottleCountdown) {
    // ...пише съобщението (поне 1 секунда)
    microsoftThrottleCountdown.textContent =
      `Microsoft 365 е временно ограничен. Опитай отново след ${Math.max(
        1,
        Math.ceil(retryAfterSeconds || 30),
      )} сек.`;
  }
  // Връща true - "да, ограничени сме"
  return true;
}

// Още при зареждане на страницата проверява дали има незавършено изчакване
restoreMicrosoftThrottleCountdown();

// Когато данните за потребителя са готови...
currentUserPromise.then((user) => {
  // Ако няма потребител (не е влязъл)...
  if (!user) {
    // ...го праща към страницата за регистрация и спира
    window.location.replace("auth.html#register");
    return;
  }

  // Пише името в горния десен ъгъл (или празно, ако няма)
  document.getElementById("profile-name").textContent = user.name || "";
  // Пише ролята
  document.getElementById("profile-role").textContent = user.role || "";
  // Ако има име...
  if (user.name) {
    // ...слага първата му буква (главна) в кръглия аватар
    document.querySelector(".profile-avatar").textContent =
      user.name.trim().charAt(0).toUpperCase();
  }
});

// Функция: пита сървъра дали Microsoft акаунтът е свързан и показва резултата
async function refreshMicrosoftConnectionStatus() {
  // Изчаква данните за потребителя
  const currentUser = await currentUserPromise;
  // Ако няма потребителски номер (id) - няма какво да проверяваме
  if (!currentUser?.id) return;

  try {
    // Подготвя параметър "userId" за адреса
    const params = new URLSearchParams({ userId: currentUser.id });
    // Праща заявка към сървъра за състоянието на връзката
    const response = await fetch(`${apiBase}/api/microsoft/status?${params.toString()}`);
    // Превръща отговора в използваем обект
    const result = await response.json();
    // Ако отговорът не е успешен - хвърля грешка със съобщение
    if (!response.ok) throw new Error(result.error || "Неуспешна проверка на Microsoft връзката.");

    // Пише в параграфа дали е свързан и с кой имейл
    microsoftConnectStatus.textContent = result.connected
      ? `Microsoft акаунт свързан: ${result.microsoftEmail || "Свързан"}`
      : "Microsoft акаунт не е свързан.";
  } catch (error) {
    // При грешка показва текста на грешката
    microsoftConnectStatus.textContent = error.message;
  }

  // Показва кутията за свързване
  if (microsoftConnectControls) microsoftConnectControls.hidden = false;
}

// Стартира проверката веднага
refreshMicrosoftConnectionStatus();

// Когато потребителят е известен...
currentUserPromise.then((user) => {
  if (user) {
    // ...зарежда задачите
    refreshTasks();
    // ...и на всеки 30 секунди ги опреснява
    window.setInterval(() => {
      // ...но само ако разделът на браузъра е видим (не се хабят заявки на заден план)
      if (!document.hidden) {
        refreshTasks();
      }
    }, taskRefreshInterval);
  }
});

// Номер на последната заявка за метриките - пази от "стари" отговори, които пристигат късно
let homeMetricsRequestId = 0;

// Функция: зарежда четирите числа на началната секция (документи, задачи, събития, съобщения)
async function refreshHomeMetrics() {
  // Увеличава номера с 1 и го запомня за тази заявка
  const requestId = ++homeMetricsRequestId;
  // Помощна функция: слага число в елемент по id
  const setCount = (id, count) => {
    // Ако междувременно е тръгнала по-нова заявка, този (стар) резултат се игнорира
    if (requestId !== homeMetricsRequestId) return;
    // Намира елемента
    const element = document.getElementById(id);
    // Ако го има, пише в него числото като текст
    if (element) element.textContent = String(count);
  };

  // Изчаква данните на потребителя
  const currentUser = await currentUserPromise;
  // Ако няма потребител...
  if (!currentUser?.id) {
    // ...слага "—" на всичките четири числа
    ["home-documents-count", "home-tasks-count", "home-events-count", "home-messages-count"]
      .forEach((id) => setCount(id, "—"));
    return;
  }

  // Прави id-то безопасно за слагане в адрес (encodeURIComponent)
  const userId = encodeURIComponent(currentUser.id);

  // Promise.allSettled пуска няколко заявки ЕДНОВРЕМЕННО и изчаква всички да приключат (успешно или не)
  Promise.allSettled([
    // 1) Файловете от Excel
    fetch(`${apiBase}/api/microsoft/excel/files?userId=${userId}`).then((response) => response.json()),
    // 2) To Do списъците със задачи
    fetch(`${apiBase}/api/microsoft/todo/lists?userId=${userId}`).then((response) => response.json()),
    // 3) Събитията в календара за следващите 30 дни (30*24*60*60*1000 = 30 дни в милисекунди)
    fetch(`${apiBase}/api/microsoft/calendar/events?${new URLSearchParams({
      userId: currentUser.id,
      startDateTime: new Date().toISOString(),
      endDateTime: new Date(Date.now() + 30 * 24 * 60 * 60 * 1000).toISOString(),
    })}`).then((response) => response.json()),
    // 4) Имейлите
    fetch(`${apiBase}/api/microsoft/outlook/messages?userId=${userId}`).then((response) => response.json()),
  ]).then(async ([documentsResult, listsResult, eventsResult, messagesResult]) => {
    // Ако заявката за документи е успешна - показва броя на файловете
    if (documentsResult.status === "fulfilled") {
      setCount("home-documents-count", (documentsResult.value.files || []).length);
    } else {
      // Иначе "—"
      setCount("home-documents-count", "—");
    }

    // Ако списъците със задачи са пристигнали
    if (listsResult.status === "fulfilled" && Array.isArray(listsResult.value.lists)) {
      // За всеки списък праща нова заявка за задачите му
      const taskResults = await Promise.allSettled(
        listsResult.value.lists.map((list) =>
          fetch(`${apiBase}/api/microsoft/todo/tasks?userId=${userId}&listId=${encodeURIComponent(list.id)}`)
            .then((response) => response.json())
        ),
      );
      // Събира задачите, които НЕ са завършени (reduce = "събери всичко в едно число")
      const incompleteTasks = taskResults.reduce((total, result) =>
        result.status === "fulfilled"
          ? total + (result.value.tasks || []).filter((task) => task.status !== "completed").length
          : total,
        0);
      // Показва броя на незавършените задачи
      setCount("home-tasks-count", incompleteTasks);
    } else {
      setCount("home-tasks-count", "—");
    }

    // Показва броя на събитията (или "—" при неуспех)
    setCount(
      "home-events-count",
      eventsResult.status === "fulfilled" ? (eventsResult.value.events || []).length : "—",
    );

    // Показва броя на НЕпрочетените имейли (isRead === false)
    setCount(
      "home-messages-count",
      messagesResult.status === "fulfilled"
        ? (messagesResult.value.messages || []).filter((message) => message.isRead === false).length
        : "—",
    );
  });
}

// Зарежда числата веднага при отваряне на страницата
refreshHomeMetrics();

// Функция: опреснява задачите и показва грешка в списъка, ако има такава
function refreshTasks() {
  // loadTasks() зарежда задачите; ако се провали, се изпълнява .catch
  loadTasks().catch((error) => {
    // "Тихите" грешки не се показват
    if (error.silent) return;

    // Намира списъка със задачи
    const taskList = document.getElementById("my-tasks");
    // Ако го няма - край
    if (!taskList) return;

    // Създава нов ред от списъка (<li>)
    const message = document.createElement("li");
    // Пише в него текста на грешката
    message.textContent = error.message;
    // Заменя цялото съдържание на списъка само с този ред
    taskList.replaceChildren(message);
  });
}

// "Речник" на всички секции на таблото - име -> елемент на страницата
const sections = {
  home: document.getElementById("home-section"),
  ai: document.getElementById("ai-section"),
  documents: document.getElementById("documents-section"),
  tasks: document.getElementById("tasks-section"),
  calendar: document.getElementById("calendar-section"),
  communication: document.getElementById("communication-section"),
  files: document.getElementById("files-section"),
  settings: document.getElementById("settings-section")
};

// За всеки бутон от менюто...
document.querySelectorAll(".dashboard-nav-item").forEach((button) => {

  // ...при клик...
  button.addEventListener("click", () => {

    // Чете от data-section на бутона коя секция да отвори
    const sectionName = button.dataset.section;

    // Ако бутонът няма секция (например "Работно пространство") - не отваря панел
    if (!sectionName) {
      return;
    }

    // Маха отличителния клас "active" от ВСИЧКИ бутони
    document
      .querySelectorAll(".dashboard-nav-item")
      .forEach((item) => item.classList.remove("active"));

    // Слага "active" само на натиснатия бутон
    button.classList.add("active");

    // Скрива ВСИЧКИ секции...
    Object.values(sections).forEach((section) => {
      if (section) {
        section.hidden = true;
      }
    });

    // ...намира избраната секция...
    const selectedSection = sections[sectionName];

    // ...и я показва
    if (selectedSection) {
      selectedSection.hidden = false;
    }

    if (sectionName === "ai") {
      loadBggptConversations(!bggptConversationsLoaded).catch(showBggptConversationListError);
      loadBggptAgentTraining().catch((error) =>
        setBggptTrainingStatus(
          error instanceof Error ? error.message : "Неуспешно зареждане на настройките.",
          true,
        ),
      );
    }

    // При "Начало" - обновява числата (.catch(() => {}) = "ако има грешка, мълчи")
    if (sectionName === "home") {
      refreshHomeMetrics().catch(() => { });
    }
    // При "Документи" - автоматично "натиска" бутона за списък с работни книги
    if (sectionName === "documents") {
      document.getElementById("excel-list-workbooks")?.click();
    }
    // При "Комуникация" - зарежда имейлите и Teams
    if (sectionName === "communication") {
      loadOutlookMessages().catch(() => { });
      loadMicrosoftTeams().catch(() => { });
    }
    // При "Календар" - зарежда календарните данни
    if (sectionName === "calendar") {
      loadOutlookCalendarData().catch(() => { });
    }
    // При "Файлове" - зарежда основната папка на OneDrive
    if (sectionName === "files") {
      loadOnedriveFolder("root", "OneDrive").catch(() => { });
    }

  });

});

// Бутонът "Работно пространство" (разгъва подменюто)
const workspaceToggle =
  document.getElementById("workspace-toggle");

// Самото подменю
const workspaceSubmenu =
  document.getElementById("workspace-submenu");

// Стрелката до бутона
const workspaceArrow =
  document.getElementById("workspace-arrow");

// При клик върху бутона (?. = само ако го има)...
workspaceToggle?.addEventListener("click", () => {

  // ...превключва видимостта на подменюто (скрито <-> видимо)
  workspaceSubmenu.hidden =
    !workspaceSubmenu.hidden;

  // ...и сменя стрелката: ▶ когато е скрито, ▼ когато е отворено
  workspaceArrow.textContent =
    workspaceSubmenu.hidden ? "▶" : "▼";

});

// AI АСИСТЕНТ - изпраща съобщенията към BgGPT през сървърния маршрут
const bggptForm = document.getElementById("bggpt-form");
const bggptInput = document.getElementById("bggpt-input");
const bggptMessages = document.getElementById("bggpt-messages");
const bggptConversationList = document.getElementById("bggpt-chat-list");
const bggptNewChatButton = document.getElementById("bggpt-new-chat");
let activeBggptConversationId = null;
let bggptConversations = [];
let bggptConversationsLoaded = false;
let bggptRequestInProgress = false;
let bggptTrainingLoaded = false;
let bggptTemplates = [];
const bggptRoleForm = document.getElementById("bggpt-role-form");
const bggptRoleDescription = document.getElementById("bggpt-role-description");
const bggptTemplateForm = document.getElementById("bggpt-template-form");
const bggptTemplateList = document.getElementById("bggpt-template-list");
const bggptTrainingStatus = document.getElementById("bggpt-training-status");

function setBggptTrainingStatus(message, isError = false) {
  if (!bggptTrainingStatus) return;
  bggptTrainingStatus.textContent = message;
  bggptTrainingStatus.classList.toggle("error", isError);
}

function renderBggptTemplates() {
  if (!bggptTemplateList) return;
  bggptTemplateList.replaceChildren();
  if (bggptTemplates.length === 0) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "bggpt-chat-list-empty";
    emptyMessage.textContent = "Нямаш добавени шаблони.";
    bggptTemplateList.append(emptyMessage);
    return;
  }

  bggptTemplates.forEach((template) => {
    const item = document.createElement("article");
    item.className = "bggpt-template-item";

    const heading = document.createElement("h4");
    heading.textContent = template.name;
    item.append(heading);

    const preview = document.createElement("p");
    preview.textContent = template.content;
    item.append(preview);

    const deleteButton = document.createElement("button");
    deleteButton.type = "button";
    deleteButton.className = "bggpt-template-delete";
    deleteButton.textContent = "Изтрий шаблона";
    deleteButton.addEventListener("click", async () => {
      deleteButton.disabled = true;
      setBggptTrainingStatus("Изтриване на шаблона...");
      try {
        const currentUser = await currentUserPromise;
        if (!currentUser?.id) throw new Error("Трябва да влезеш в профила си.");
        const response = await fetch(
          `${apiBase}/api/bggpt/agent-templates/${encodeURIComponent(template.id)}?userId=${encodeURIComponent(currentUser.id)}`,
          { method: "DELETE" },
        );
        const result = await response.json();
        if (!response.ok) {
          throw new Error(result.error || "Неуспешно изтриване на шаблона.");
        }
        bggptTemplates = bggptTemplates.filter((saved) => saved.id !== template.id);
        renderBggptTemplates();
        setBggptTrainingStatus("Шаблонът е изтрит.");
      } catch (error) {
        deleteButton.disabled = false;
        setBggptTrainingStatus(
          error instanceof Error ? error.message : "Неуспешно изтриване на шаблона.",
          true,
        );
      }
    });
    item.append(deleteButton);
    bggptTemplateList.append(item);
  });
}

async function loadBggptAgentTraining(force = false) {
  if (!force && bggptTrainingLoaded) return;
  const currentUser = await currentUserPromise;
  if (!currentUser?.id) {
    throw new Error("Трябва да влезеш в профила си, за да заредиш настройките на асистента.");
  }
  const response = await fetch(
    `${apiBase}/api/bggpt/agent-settings?userId=${encodeURIComponent(currentUser.id)}`,
  );
  const result = await response.json();
  if (!response.ok) {
    throw new Error(result.error || "Неуспешно зареждане на настройките на асистента.");
  }
  if (bggptRoleDescription) {
    bggptRoleDescription.value = result.profile?.role_description || "";
  }
  bggptTemplates = Array.isArray(result.templates) ? result.templates : [];
  renderBggptTemplates();
  bggptTrainingLoaded = true;
  setBggptTrainingStatus("");
}

bggptRoleForm?.addEventListener("submit", async (event) => {
  event.preventDefault();
  const submitButton = bggptRoleForm.querySelector('button[type="submit"]');
  if (submitButton) submitButton.disabled = true;
  setBggptTrainingStatus("Запазване на ролята...");
  try {
    const currentUser = await currentUserPromise;
    if (!currentUser?.id) throw new Error("Трябва да влезеш в профила си.");
    const response = await fetch(`${apiBase}/api/bggpt/agent-settings`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        userId: String(currentUser.id),
        roleDescription: bggptRoleDescription?.value || "",
      }),
    });
    const result = await response.json();
    if (!response.ok) {
      throw new Error(result.error || "Неуспешно запазване на ролята.");
    }
    bggptTrainingLoaded = false;
    setBggptTrainingStatus("Ролята е запазена и ще се използва в следващите отговори.");
  } catch (error) {
    setBggptTrainingStatus(
      error instanceof Error ? error.message : "Неуспешно запазване на ролята.",
      true,
    );
  } finally {
    if (submitButton) submitButton.disabled = false;
  }
});

bggptTemplateForm?.addEventListener("submit", async (event) => {
  event.preventDefault();
  const submitButton = bggptTemplateForm.querySelector('button[type="submit"]');
  if (submitButton) submitButton.disabled = true;
  setBggptTrainingStatus("Четене на файла...");
  try {
    const currentUser = await currentUserPromise;
    if (!currentUser?.id) throw new Error("Трябва да влезеш в профила си.");
    const file = document.getElementById("bggpt-template-file")?.files?.[0];
    if (!file) throw new Error("Избери файл с примерен документ.");
    const extension = file.name.split(".").pop()?.toLowerCase();
    if (!["docx", "xlsx", "txt", "md", "csv"].includes(extension)) {
      throw new Error("Качи Word (.docx), Excel (.xlsx) или текстов файл (.txt, .md, .csv).");
    }
    if (file.size > 2 * 1024 * 1024) {
      throw new Error("Файлът може да е най-много 2 MB.");
    }
    const bytes = await file.arrayBuffer();
    const content =
      extension === "docx"
        ? await extractBggptDocxText(bytes)
        : extension === "xlsx"
          ? await extractBggptXlsxText(bytes)
          : new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    if (!content.trim()) throw new Error("Файлът не съдържа текстов шаблон.");
    if (content.length > 5000) {
      throw new Error("Извлеченият текст е над лимита от 5000 знака.");
    }

    setBggptTrainingStatus("Качване на шаблона...");
    const response = await fetch(`${apiBase}/api/bggpt/agent-templates`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ userId: String(currentUser.id), name: file.name, content }),
    });
    const result = await response.json();
    if (!response.ok) {
      throw new Error(result.error || "Неуспешно добавяне на шаблона.");
    }
    bggptTemplates = [result.template, ...bggptTemplates];
    renderBggptTemplates();
    bggptTemplateForm.reset();
    setBggptTrainingStatus(
      extension === "docx"
        ? "Шаблонът е добавен с подравняването и удебеляването от Word. За стар шаблон първо изтрий предишната версия."
        : "Шаблонът е добавен и ще бъде достъпен при следващите заявки.",
    );
  } catch (error) {
    setBggptTrainingStatus(
      error instanceof Error ? error.message : "Неуспешно добавяне на шаблона.",
      true,
    );
  } finally {
    if (submitButton) submitButton.disabled = false;
  }
});

async function extractBggptDocxText(buffer) {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const minEndOffset = Math.max(0, bytes.length - 65_557);
  let endRecordOffset = -1;
  for (let offset = bytes.length - 22; offset >= minEndOffset; offset -= 1) {
    if (view.getUint32(offset, true) === 0x06054b50) {
      endRecordOffset = offset;
      break;
    }
  }
  if (endRecordOffset < 0) throw new Error("Файлът не е валиден Word .docx документ.");

  const entryCount = view.getUint16(endRecordOffset + 10, true);
  let entryOffset = view.getUint32(endRecordOffset + 16, true);
  const decoder = new TextDecoder("utf-8", { fatal: true });
  let documentXml = null;

  for (let index = 0; index < entryCount; index += 1) {
    if (entryOffset + 46 > bytes.length || view.getUint32(entryOffset, true) !== 0x02014b50) {
      throw new Error("Файлът не съдържа валиден Word документ.");
    }
    const compression = view.getUint16(entryOffset + 10, true);
    const compressedSize = view.getUint32(entryOffset + 20, true);
    const uncompressedSize = view.getUint32(entryOffset + 24, true);
    const fileNameLength = view.getUint16(entryOffset + 28, true);
    const extraLength = view.getUint16(entryOffset + 30, true);
    const commentLength = view.getUint16(entryOffset + 32, true);
    const localHeaderOffset = view.getUint32(entryOffset + 42, true);
    const fileNameStart = entryOffset + 46;
    const fileName = decoder.decode(bytes.subarray(fileNameStart, fileNameStart + fileNameLength));

    if (fileName === "word/document.xml") {
      if (uncompressedSize > 1024 * 1024) {
        throw new Error("Основният текст на Word документа е твърде голям.");
      }
      if (
        localHeaderOffset + 30 > bytes.length ||
        view.getUint32(localHeaderOffset, true) !== 0x04034b50
      ) {
        throw new Error("Word документът е повреден.");
      }
      const localNameLength = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLength = view.getUint16(localHeaderOffset + 28, true);
      const dataOffset = localHeaderOffset + 30 + localNameLength + localExtraLength;
      if (dataOffset + compressedSize > bytes.length) {
        throw new Error("Word документът е непълен или повреден.");
      }
      const compressedData = bytes.slice(dataOffset, dataOffset + compressedSize);
      if (compression === 0) {
        documentXml = decoder.decode(compressedData);
      } else if (compression === 8 && typeof DecompressionStream === "function") {
        const stream = new Blob([compressedData])
          .stream()
          .pipeThrough(new DecompressionStream("deflate-raw"));
        const xmlBytes = new Uint8Array(await new Response(stream).arrayBuffer());
        if (xmlBytes.length > 1024 * 1024 || xmlBytes.length !== uncompressedSize) {
          throw new Error("Разархивираният Word документ е невалиден.");
        }
        documentXml = decoder.decode(xmlBytes);
      } else {
        throw new Error("Този тип компресия в Word документа не се поддържа.");
      }
      break;
    }

    entryOffset += 46 + fileNameLength + extraLength + commentLength;
  }

  if (!documentXml) throw new Error("В Word документа не беше намерен основният текст.");
  const xml = new DOMParser().parseFromString(documentXml, "application/xml");
  if (xml.querySelector("parsererror")) throw new Error("Текстът в Word документа е невалиден.");
  const wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  return Array.from(xml.getElementsByTagNameNS(wordNamespace, "p"))
    .map((paragraph) => {
      const alignment = paragraph
        .getElementsByTagNameNS(wordNamespace, "jc")[0]
        ?.getAttributeNS(wordNamespace, "val");
      const runs = Array.from(paragraph.getElementsByTagNameNS(wordNamespace, "r"));
      const text = runs.length
        ? runs
          .map((run) => {
            const runText = Array.from(
              run.getElementsByTagNameNS(wordNamespace, "t"),
            )
              .map((node) => node.textContent || "")
              .join("");
            const isBold = run.getElementsByTagNameNS(wordNamespace, "b").length > 0;
            return isBold && runText
              ? `**${runText}**`
              : runText;
          })
          .join("")
        : paragraph.textContent || "";
      const normalizedAlignment = ["left", "center", "right", "both"].includes(alignment)
        ? `[align=${alignment}]`
        : "";
      return `${normalizedAlignment}${text}`;
    })
    .filter(Boolean)
    .join("\n");
}

async function extractBggptXlsxText(buffer) {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const minEndOffset = Math.max(0, bytes.length - 65_557);
  let endRecordOffset = -1;
  for (let offset = bytes.length - 22; offset >= minEndOffset; offset -= 1) {
    if (view.getUint32(offset, true) === 0x06054b50) {
      endRecordOffset = offset;
      break;
    }
  }
  if (endRecordOffset < 0) throw new Error("Файлът не е валидна Excel .xlsx таблица.");

  const entryCount = view.getUint16(endRecordOffset + 10, true);
  let entryOffset = view.getUint32(endRecordOffset + 16, true);
  const decoder = new TextDecoder("utf-8", { fatal: true });
  const xmlFiles = new Map();
  let totalUncompressedSize = 0;

  for (let index = 0; index < entryCount; index += 1) {
    if (entryOffset + 46 > bytes.length || view.getUint32(entryOffset, true) !== 0x02014b50) {
      throw new Error("Файлът не съдържа валидна Excel таблица.");
    }
    const compression = view.getUint16(entryOffset + 10, true);
    const compressedSize = view.getUint32(entryOffset + 20, true);
    const uncompressedSize = view.getUint32(entryOffset + 24, true);
    const fileNameLength = view.getUint16(entryOffset + 28, true);
    const extraLength = view.getUint16(entryOffset + 30, true);
    const commentLength = view.getUint16(entryOffset + 32, true);
    const localHeaderOffset = view.getUint32(entryOffset + 42, true);
    const fileNameStart = entryOffset + 46;
    const fileName = decoder.decode(bytes.subarray(fileNameStart, fileNameStart + fileNameLength));
    const isRelevantXml =
      fileName === "xl/sharedStrings.xml" ||
      fileName === "xl/workbook.xml" ||
      fileName === "xl/_rels/workbook.xml.rels" ||
      /^xl\/worksheets\/sheet\d+\.xml$/.test(fileName);

    if (isRelevantXml) {
      if (
        uncompressedSize > 2 * 1024 * 1024 ||
        totalUncompressedSize + uncompressedSize > 4 * 1024 * 1024
      ) {
        throw new Error("Съдържанието на Excel файла е твърде голямо за обработка.");
      }
      if (
        localHeaderOffset + 30 > bytes.length ||
        view.getUint32(localHeaderOffset, true) !== 0x04034b50
      ) {
        throw new Error("Excel файлът е повреден.");
      }
      const localNameLength = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLength = view.getUint16(localHeaderOffset + 28, true);
      const dataOffset = localHeaderOffset + 30 + localNameLength + localExtraLength;
      if (dataOffset + compressedSize > bytes.length) {
        throw new Error("Excel файлът е непълен или повреден.");
      }

      const compressedData = bytes.slice(dataOffset, dataOffset + compressedSize);
      let xmlBytes;
      if (compression === 0) {
        xmlBytes = compressedData;
      } else if (compression === 8 && typeof DecompressionStream === "function") {
        const stream = new Blob([compressedData])
          .stream()
          .pipeThrough(new DecompressionStream("deflate-raw"));
        const reader = stream.getReader();
        const chunks = [];
        let decompressedSize = 0;
        while (true) {
          const { value, done } = await reader.read();
          if (done) break;
          decompressedSize += value.byteLength;
          if (decompressedSize > 2 * 1024 * 1024) {
            await reader.cancel();
            throw new Error("XML файлът в Excel таблицата е твърде голям.");
          }
          chunks.push(value);
        }
        xmlBytes = new Uint8Array(decompressedSize);
        let chunkOffset = 0;
        for (const chunk of chunks) {
          xmlBytes.set(chunk, chunkOffset);
          chunkOffset += chunk.byteLength;
        }
      } else {
        throw new Error("Този тип компресия в Excel файла не се поддържа.");
      }

      if (xmlBytes.length !== uncompressedSize) {
        throw new Error("Excel файлът е непълен или повреден.");
      }
      totalUncompressedSize += xmlBytes.length;
      xmlFiles.set(fileName, decoder.decode(xmlBytes));
    }

    entryOffset += 46 + fileNameLength + extraLength + commentLength;
  }

  const worksheetPaths = Array.from(xmlFiles.keys())
    .filter((path) => /^xl\/worksheets\/sheet\d+\.xml$/.test(path))
    .sort((left, right) => {
      const leftNumber = Number(left.match(/sheet(\d+)\.xml$/)?.[1]);
      const rightNumber = Number(right.match(/sheet(\d+)\.xml$/)?.[1]);
      return leftNumber - rightNumber;
    });
  if (!worksheetPaths.length) throw new Error("В Excel файла не бяха намерени работни листове.");

  const spreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const parseXml = (xmlText) => {
    const xml = new DOMParser().parseFromString(xmlText, "application/xml");
    if (xml.querySelector("parsererror")) throw new Error("Excel файлът съдържа невалидни данни.");
    return xml;
  };
  const sharedStringsXml = xmlFiles.get("xl/sharedStrings.xml");
  const sharedStrings = sharedStringsXml
    ? Array.from(
      parseXml(sharedStringsXml).getElementsByTagNameNS(spreadsheetNamespace, "si"),
    ).map((item) => item.textContent || "")
    : [];

  const worksheetNames = new Map();
  const workbookXml = xmlFiles.get("xl/workbook.xml");
  const relationshipsXml = xmlFiles.get("xl/_rels/workbook.xml.rels");
  if (workbookXml && relationshipsXml) {
    const workbook = parseXml(workbookXml);
    const relationships = parseXml(relationshipsXml);
    const packageRelationshipsNamespace =
      "http://schemas.openxmlformats.org/package/2006/relationships";
    const officeRelationshipsNamespace =
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const relationshipTargets = new Map(
      Array.from(
        relationships.getElementsByTagNameNS(packageRelationshipsNamespace, "Relationship"),
      ).map((relationship) => [
        relationship.getAttribute("Id"),
        relationship.getAttribute("Target"),
      ]),
    );
    const normalizePath = (path) => {
      const parts = [];
      for (const part of path.split("/")) {
        if (part === "..") parts.pop();
        else if (part && part !== ".") parts.push(part);
      }
      return parts.join("/");
    };

    Array.from(workbook.getElementsByTagNameNS(spreadsheetNamespace, "sheet")).forEach(
      (sheet) => {
        const relationshipId = sheet.getAttributeNS(officeRelationshipsNamespace, "id");
        const target = relationshipTargets.get(relationshipId);
        if (!target) return;
        const path = normalizePath(target.startsWith("/") ? target.slice(1) : `xl/${target}`);
        worksheetNames.set(path, sheet.getAttribute("name") || `Лист ${worksheetNames.size + 1}`);
      },
    );
  }

  const worksheetTexts = [];
  for (const [index, path] of worksheetPaths.entries()) {
    const worksheet = parseXml(xmlFiles.get(path));
    const rows = Array.from(worksheet.getElementsByTagNameNS(spreadsheetNamespace, "row"));
    const rowTexts = rows
      .map((row) => {
        const values = [];
        let fallbackColumn = 0;
        for (const cell of Array.from(row.getElementsByTagNameNS(spreadsheetNamespace, "c"))) {
          const columnLetters = cell.getAttribute("r")?.match(/^[A-Z]+/i)?.[0];
          const columnIndex = columnLetters
            ? Array.from(columnLetters.toUpperCase()).reduce(
              (value, letter) => value * 26 + letter.charCodeAt(0) - 64,
              0,
            ) - 1
            : fallbackColumn;
          fallbackColumn = columnIndex + 1;

          const type = cell.getAttribute("t");
          const rawValue =
            cell.getElementsByTagNameNS(spreadsheetNamespace, "v")[0]?.textContent || "";
          let value = rawValue;
          if (type === "s") value = sharedStrings[Number(rawValue)] ?? rawValue;
          else if (type === "inlineStr") {
            value = cell.getElementsByTagNameNS(spreadsheetNamespace, "is")[0]?.textContent || "";
          } else if (type === "b") value = rawValue === "1" ? "TRUE" : "FALSE";

          values[columnIndex] = value;
        }
        while (values.length && !values.at(-1)) values.pop();
        return values.join(" | ");
      })
      .filter(Boolean);
    if (rowTexts.length) {
      const sheetName = worksheetNames.get(path) || `Лист ${index + 1}`;
      worksheetTexts.push(`${sheetName}\n${rowTexts.join("\n")}`);
    }
  }

  if (!worksheetTexts.length) throw new Error("Excel таблицата не съдържа текстови данни.");
  return worksheetTexts.join("\n\n");
}

function showBggptConversationListError(error) {
  if (!bggptConversationList) return;
  bggptConversationsLoaded = false;
  const message = document.createElement("p");
  message.className = "bggpt-chat-list-empty";
  message.textContent =
    error instanceof Error ? error.message : "Неуспешно зареждане на разговорите.";
  bggptConversationList.replaceChildren(message);
}

function renderBggptConversations() {
  if (!bggptConversationList) return;
  bggptConversationList.replaceChildren();

  if (bggptConversations.length === 0) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "bggpt-chat-list-empty";
    emptyMessage.textContent = "Все още няма запазени разговори.";
    bggptConversationList.append(emptyMessage);
    return;
  }

  bggptConversations.forEach((conversation) => {
    const row = document.createElement("div");
    row.className = "bggpt-chat-item-row";

    const button = document.createElement("button");
    button.className = "bggpt-chat-item";
    button.type = "button";
    button.textContent = conversation.title || "Нов разговор";
    button.title = button.textContent;
    button.classList.toggle("active", conversation.id === activeBggptConversationId);
    button.disabled = bggptRequestInProgress;
    button.addEventListener("click", () => {
      openBggptConversation(conversation.id).catch(showBggptConversationListError);
    });
    row.append(button);

    const deleteButton = document.createElement("button");
    deleteButton.className = "bggpt-chat-delete";
    deleteButton.type = "button";
    deleteButton.textContent = "×";
    deleteButton.title = "Изтрий разговор";
    deleteButton.setAttribute(
      "aria-label",
      `Изтрий разговор: ${conversation.title || "Нов разговор"}`,
    );
    deleteButton.disabled = bggptRequestInProgress;
    deleteButton.addEventListener("click", async () => {
      if (
        !window.confirm(
          `Да изтрия ли разговора „${conversation.title || "Нов разговор"}“? Това действие е необратимо.`,
        )
      ) {
        return;
      }

      deleteButton.disabled = true;
      try {
        const currentUser = await currentUserPromise;
        if (!currentUser?.id) {
          throw new Error("Трябва да влезете в профила си, за да изтриете разговор.");
        }

        const response = await fetch(
          `${apiBase}/api/bggpt/chats/${encodeURIComponent(conversation.id)}?userId=${encodeURIComponent(currentUser.id)}`,
          { method: "DELETE" },
        );
        const result = await response.json();
        if (!response.ok) {
          throw new Error(result.error || "Неуспешно изтриване на разговора.");
        }

        bggptConversations = bggptConversations.filter(
          (item) => item.id !== conversation.id,
        );
        if (activeBggptConversationId === conversation.id) {
          activeBggptConversationId = null;
          bggptMessages.replaceChildren();
          addBggptMessage(
            "assistant",
            "Как мога да Ви помогна? Мога да създавам документи като .docx, .pdf или .txt файл.",
          );
        }
        renderBggptConversations();
      } catch (error) {
        showBggptConversationListError(error);
      }
    });
    row.append(deleteButton);
    bggptConversationList.append(row);
  });
}

function appendBggptInlineMarkdown(parent, text) {
  const markdownToken =
    /(\[[^\]\n]+\]\(https:\/\/[^)\s]+\)|\*\*[^*\n]+\*\*|__[^_\n]+__|`[^`\n]+`|\*[^*\n]+\*|_[^_\n]+_)/g;
  let lastIndex = 0;

  for (const match of text.matchAll(markdownToken)) {
    if (match.index > lastIndex) {
      parent.append(document.createTextNode(text.slice(lastIndex, match.index)));
    }

    const token = match[0];
    let element;
    let value;
    const link = token.match(/^\[([^\]\n]+)\]\((https:\/\/[^)\s]+)\)$/);
    if (link) {
      let href = "";
      let isDownloadLink = false;
      try {
        const parsedUrl = new URL(link[2]);
        isDownloadLink =
          parsedUrl.origin === new URL(apiBase).origin &&
          /^\/api\/bggpt\/documents\/[^/]+\/download$/.test(parsedUrl.pathname);
        const hostname = parsedUrl.hostname.toLowerCase();
        const isOneDriveLink =
          hostname === "onedrive.live.com" ||
          hostname === "1drv.ms" ||
          hostname.endsWith(".sharepoint.com") ||
          hostname.endsWith(".sharepoint-df.com");
        if (isDownloadLink || (parsedUrl.protocol === "https:" && isOneDriveLink)) {
          href = parsedUrl.href;
        }
      } catch {
        href = "";
      }
      if (href) {
        element = document.createElement("a");
        element.href = href;
        element.rel = "noopener noreferrer";
        if (isDownloadLink) {
          element.download = "";
        } else {
          element.target = "_blank";
        }
      } else {
        element = document.createTextNode(link[1]);
      }
      value = link[1];
    } else if (token.startsWith("**") || token.startsWith("__")) {
      element = document.createElement("strong");
      value = token.slice(2, -2);
    } else if (token.startsWith("`")) {
      element = document.createElement("code");
      value = token.slice(1, -1);
    } else {
      element = document.createElement("em");
      value = token.slice(1, -1);
    }
    if (element.nodeType === Node.ELEMENT_NODE) element.textContent = value;
    parent.append(element);
    lastIndex = match.index + token.length;
  }

  if (lastIndex < text.length) {
    parent.append(document.createTextNode(text.slice(lastIndex)));
  }
}

function renderBggptMarkdown(container, markdown) {
  const fragment = document.createDocumentFragment();
  const lines = markdown.replace(/\r\n?/g, "\n").split("\n");
  let paragraphLines = [];
  let currentList = null;
  let codeLines = null;

  const flushParagraph = () => {
    if (paragraphLines.length === 0) return;
    const paragraph = document.createElement("p");
    paragraphLines.forEach((line, index) => {
      if (index > 0) paragraph.append(document.createElement("br"));
      appendBggptInlineMarkdown(paragraph, line.trim());
    });
    fragment.append(paragraph);
    paragraphLines = [];
  };

  const flushList = () => {
    currentList = null;
  };

  for (const line of lines) {
    if (codeLines) {
      if (/^\s*```/.test(line)) {
        const pre = document.createElement("pre");
        const code = document.createElement("code");
        code.textContent = codeLines.join("\n");
        pre.append(code);
        fragment.append(pre);
        codeLines = null;
      } else {
        codeLines.push(line);
      }
      continue;
    }

    if (/^\s*```/.test(line)) {
      flushParagraph();
      flushList();
      codeLines = [];
      continue;
    }

    if (!line.trim()) {
      flushParagraph();
      flushList();
      continue;
    }

    const heading = line.match(/^\s{0,3}(#{1,6})\s+(.+)$/);
    if (heading) {
      flushParagraph();
      flushList();
      const element = document.createElement(
        `h${Math.min(heading[1].length + 1, 6)}`,
      );
      appendBggptInlineMarkdown(element, heading[2].trim());
      fragment.append(element);
      continue;
    }

    const unorderedItem = line.match(/^\s*[-*+]\s+(.+)$/);
    const orderedItem = line.match(/^\s*\d+[.)]\s+(.+)$/);
    if (unorderedItem || orderedItem) {
      flushParagraph();
      const listType = unorderedItem ? "ul" : "ol";
      if (currentList?.tagName.toLowerCase() !== listType) {
        flushList();
        currentList = document.createElement(listType);
        fragment.append(currentList);
      }
      const item = document.createElement("li");
      appendBggptInlineMarkdown(
        item,
        (unorderedItem || orderedItem)[1].trim(),
      );
      currentList.append(item);
      continue;
    }

    flushList();
    paragraphLines.push(line.trimEnd());
  }

  flushParagraph();
  flushList();

  if (codeLines) {
    const pre = document.createElement("pre");
    const code = document.createElement("code");
    code.textContent = codeLines.join("\n");
    pre.append(code);
    fragment.append(pre);
  }

  container.append(fragment);
}

function addBggptMessage(role, content) {
  const message = document.createElement("div");
  if (role === "user") {
    message.className = "agent-message user-message";
    message.textContent = content;
  } else {
    message.className = "agent-message assistant-message markdown-message";
    renderBggptMarkdown(message, content);
  }
  bggptMessages.append(message);
}

function addBggptDownloadAttachment(downloadUrl, fileName) {
  if (!downloadUrl) return;

  const attachment = document.createElement("div");
  attachment.className = "bggpt-download-attachment";

  const name = document.createElement("strong");
  name.textContent = fileName || "Генериран документ";

  const download = document.createElement("a");
  download.href = downloadUrl;
  download.download = "";
  download.textContent = "Изтегли";

  attachment.append(name, download);
  bggptMessages.append(attachment);
}

function addBggptPendingAction(action) {
  if (!action?.id || !bggptMessages) return;
  const alreadyRendered = Array.from(
    bggptMessages.querySelectorAll("[data-bggpt-action-id]"),
  ).some((card) => card.dataset.bggptActionId === action.id);
  if (alreadyRendered) return;

  const card = document.createElement("div");
  card.className = "bggpt-action-card";
  card.dataset.bggptActionId = action.id;

  const title = document.createElement("strong");
  title.textContent = "Потвърждение за Microsoft 365";
  card.append(title);

  let actionArgs = null;
  try {
    actionArgs = JSON.parse(action.arguments_json || action.argumentsJson || "{}");
  } catch {
    actionArgs = null;
  }

  const summary = document.createElement("p");
  summary.textContent = action.summary || "Microsoft Graph промяна";

  const isXlsxAction =
    (typeof actionArgs?.content === "string" || typeof action.summary === "string") &&
    (
      action.tool_name === "create_document" ||
      action.tool_name === "create_text_document" ||
      action.tool_name === "write_excel_range" ||
      actionArgs.format === "xlsx" ||
      /\.xlsx$/i.test(actionArgs.name || "")
    );

  if (isXlsxAction) {
    summary.hidden = true;

    const heading = document.createElement("strong");
    heading.textContent = action.tool_name === "write_excel_range"
      ? `Excel таблица: ${actionArgs.address || "избрана зона"}`
      : `Нов XLSX файл: ${actionArgs.name || "Таблица.xlsx"}`;
    card.append(heading);

    const parseXlsxPreviewRows = (content) => {
      if (typeof content !== "string") return [];

      try {
        const parsedJson = JSON.parse(content);
        if (Array.isArray(parsedJson) && parsedJson.every((row) => Array.isArray(row))) {
          return parsedJson.map((row) => row.map((value) => String(value ?? "").trim()));
        }
      } catch {
        // Продължава с текстовия Excel формат по-долу.
      }

      const jsonArrayMatch = content.match(/\[(?:\s*\[[\s\S]*?\]\s*)(?:,\s*\[[\s\S]*?\]\s*)*\]/);
      if (jsonArrayMatch) {
        try {
          const parsedJson = JSON.parse(jsonArrayMatch[0]);
          if (Array.isArray(parsedJson) && parsedJson.every((row) => Array.isArray(row))) {
            return parsedJson.map((row) => row.map((value) => String(value ?? "").trim()));
          }
        } catch {
          // Продължава с текстовия Excel формат по-долу.
        }
      }

      const normalizedSummaryContent = content
        .replace(/^.*Съдържание:\s*/s, "")
        .replace(/^.*Нови стойности:\s*/s, "")

      const lines = normalizedSummaryContent
        .replace(/\r\n?/g, "\n")
        .replace(/\n{2,}/g, "\n")
        .trim()
        .split("\n")
        .filter((line) => line.trim());

      const parsedLines = lines.map((line) => {
        if (line.includes("|")) {
          return line.split("|").map((cell) => cell.trim()).filter((cell) => cell !== "");
        }
        if (line.includes("\t")) return line.split("\t").map((cell) => cell.trim()).filter((cell) => cell !== "");
        if (line.includes(";")) return line.split(";").map((cell) => cell.trim()).filter((cell) => cell !== "");
        return [line.trim()].filter(Boolean);
      }).filter((row) => row.length > 0);

      if (parsedLines.length === 0) return [];

      if (parsedLines.length === 1) {
        const tokens = parsedLines[0];
        const numericStart = tokens.findIndex((value, index) =>
          index > 0 && /^\d+(?:[.,]\d+)?$/.test(String(value).trim())
        );
        if (numericStart > 0 && tokens.length - numericStart >= numericStart) {
          const headerCount = numericStart;
          const rows = [tokens.slice(0, headerCount)];
          for (let offset = headerCount; offset < tokens.length; offset += headerCount) {
            const chunk = tokens.slice(offset, offset + headerCount);
            if (chunk.length === headerCount) rows.push(chunk);
          }
          return rows;
        }
      }

      const headerCount = parsedLines[0].length;
      const rows = [parsedLines[0]];
      for (let index = 1; index < parsedLines.length; index += 1) {
        const row = parsedLines[index];
        if (row.length === headerCount) {
          rows.push(row);
        } else if (row.length > headerCount) {
          for (let offset = 0; offset < row.length; offset += headerCount) {
            const chunk = row.slice(offset, offset + headerCount);
            if (chunk.length === headerCount) rows.push(chunk);
          }
        }
      }

      return rows;
    };
    const rows = parseXlsxPreviewRows(
      typeof actionArgs?.content === "string"
        ? actionArgs.content
        : action.summary
    );

    if (rows.length === 1 && rows[0].length > 1) {
      const numericStart = rows[0].findIndex((value, index) =>
        index > 0 && /^\d+(?:[.,]\d+)?$/.test(String(value).trim())
      );
      if (numericStart > 0 && rows[0].length - numericStart >= numericStart) {
        const headerCount = numericStart;
        const tokens = rows[0];
        const splitRows = [tokens.slice(0, headerCount)];
        for (let offset = headerCount; offset < tokens.length; offset += headerCount) {
          const chunk = tokens.slice(offset, offset + headerCount);
          if (chunk.length === headerCount) splitRows.push(chunk);
        }
        rows.splice(0, rows.length, ...splitRows);
      }
    }

    if (rows.length > 0) {
      const tableWrap = document.createElement("div");
      tableWrap.className = "bggpt-action-table-wrap";
      const table = document.createElement("table");
      table.className = "bggpt-action-table";

      rows.forEach((row, rowIndex) => {
        const tableRow = document.createElement("tr");
        row.forEach((value) => {
          const cell = document.createElement(rowIndex === 0 ? "th" : "td");
          cell.textContent = value;
          tableRow.append(cell);
        });
        table.append(tableRow);
      });

      tableWrap.append(table);
      card.append(tableWrap);
    } else {
      card.append(summary);
    }
  } else {
    card.append(summary);
  }

  if (action.expires_at) {
    const expires = document.createElement("small");
    expires.textContent = `Изтича: ${new Date(action.expires_at).toLocaleString("bg-BG")}`;
    card.append(expires);
  }

  const controls = document.createElement("div");
  controls.className = "bggpt-action-controls";

  const confirmButton = document.createElement("button");
  confirmButton.type = "button";
  confirmButton.className = "bggpt-action-confirm";
  confirmButton.textContent = "Потвърди и изпълни";

  const rejectButton = document.createElement("button");
  rejectButton.type = "button";
  rejectButton.className = "bggpt-action-reject";
  rejectButton.textContent = "Откажи";

  const status = document.createElement("p");
  status.className = "bggpt-action-status";
  status.setAttribute("role", "status");

  const decide = async (decision) => {
    confirmButton.disabled = true;
    rejectButton.disabled = true;
    status.textContent = decision === "confirm" ? "Изпълнява се..." : "Отказва се...";
    try {
      const currentUser = await currentUserPromise;
      if (!currentUser?.id) {
        throw new Error("Трябва да влезете в профила си.");
      }

      const response = await fetch(
        `${apiBase}/api/bggpt/actions/${encodeURIComponent(action.id)}/${decision}`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ userId: String(currentUser.id) })
        }
      );
      const result = await response.json();
      if (!response.ok) {
        if (response.status === 400 || response.status === 409 || response.status === 410 || response.status >= 500) {
          card.remove();
          if (activeBggptConversationId === action.conversation_id) {
            const errorMessage = document.createElement("div");
            errorMessage.className = "agent-message error-message";
            errorMessage.textContent = result.error || "Действието не беше изпълнено.";
            bggptMessages.append(errorMessage);
            bggptMessages.scrollTop = bggptMessages.scrollHeight;
          }
          return;
        }
        throw new Error(result.error || "Неуспешна обработка на действието.");
      }

      card.remove();
      if (
        typeof result.answer === "string" &&
        activeBggptConversationId === action.conversation_id
      ) {
        addBggptMessage("assistant", result.answer);
        if (decision === "confirm" && typeof result.downloadUrl === "string") {
          addBggptDownloadAttachment(result.downloadUrl, result.downloadName);
        }
      }
      if (decision === "confirm" || decision === "reject") {
        loadBggptConversations().catch(showBggptConversationListError);
      }
      bggptMessages.scrollTop = bggptMessages.scrollHeight;
    } catch (error) {
      status.textContent =
        error instanceof Error ? error.message : "Неуспешна обработка на действието.";
      confirmButton.disabled = false;
      rejectButton.disabled = false;
    }
  };

  confirmButton.addEventListener("click", () => decide("confirm"));
  rejectButton.addEventListener("click", () => decide("reject"));
  controls.append(confirmButton, rejectButton);
  card.append(controls, status);
  bggptMessages.append(card);
}

async function loadBggptPendingActions(conversationId) {
  const currentUser = await currentUserPromise;
  if (!currentUser?.id) {
    throw new Error("Трябва да влезете в профила си, за да видите чакащите действия.");
  }

  const response = await fetch(
    `${apiBase}/api/bggpt/actions?conversationId=${encodeURIComponent(conversationId)}&userId=${encodeURIComponent(currentUser.id)}`
  );
  const result = await response.json();
  if (!response.ok) {
    throw new Error(result.error || "Неуспешно зареждане на чакащите действия.");
  }
  if (activeBggptConversationId !== conversationId) return;
  const actions = Array.isArray(result.actions) ? result.actions : [];
  actions.forEach(addBggptPendingAction);
  return actions;
}

function resetBggptConversation() {
  activeBggptConversationId = null;
  bggptMessages.replaceChildren();
  addBggptMessage(
    "assistant",
    "Как мога да Ви помогна? Мога да създавам документи като .docx, .pdf или .txt файл.",
  );
  renderBggptConversations();
  bggptInput.focus();
}

async function loadBggptConversations(openLatest = false) {
  const currentUser = await currentUserPromise;
  if (!currentUser?.id) {
    throw new Error("Трябва да влезете в профила си, за да видите запазените разговори.");
  }

  const response = await fetch(
    `${apiBase}/api/bggpt/chats?userId=${encodeURIComponent(currentUser.id)}`,
  );
  const result = await response.json();
  if (!response.ok) {
    throw new Error(result.error || "Неуспешно зареждане на разговорите.");
  }

  bggptConversations = Array.isArray(result.conversations) ? result.conversations : [];
  bggptConversationsLoaded = true;
  renderBggptConversations();

  if (openLatest) {
    if (bggptConversations.length > 0) {
      await openBggptConversation(bggptConversations[0].id);
    } else {
      resetBggptConversation();
    }
  }
}

async function openBggptConversation(conversationId) {
  const currentUser = await currentUserPromise;
  if (!currentUser?.id) {
    throw new Error("Трябва да влезете в профила си, за да отворите разговор.");
  }

  const response = await fetch(
    `${apiBase}/api/bggpt/chats/${encodeURIComponent(conversationId)}?userId=${encodeURIComponent(currentUser.id)}`,
  );
  const result = await response.json();
  if (!response.ok) {
    throw new Error(result.error || "Неуспешно зареждане на разговора.");
  }

  activeBggptConversationId = result.conversation.id;
  bggptMessages.replaceChildren();
  (Array.isArray(result.messages) ? result.messages : []).forEach((message) => {
    addBggptMessage(message.role, message.content);
  });
  await loadBggptPendingActions(result.conversation.id);
  renderBggptConversations();
  bggptMessages.scrollTop = bggptMessages.scrollHeight;
}

bggptNewChatButton?.addEventListener("click", resetBggptConversation);

if (bggptForm && bggptInput && bggptMessages) {
  bggptForm.addEventListener("submit", async (event) => {
    event.preventDefault();

    const message = bggptInput.value.trim();
    if (!message || bggptRequestInProgress) return;

    const currentUser = await currentUserPromise;
    if (!currentUser?.id) {
      const errorMessage = document.createElement("div");
      errorMessage.className = "agent-message error-message";
      errorMessage.textContent = "Трябва да влезете в профила си, за да използвате AI асистента.";
      bggptMessages.append(errorMessage);
      bggptMessages.scrollTop = bggptMessages.scrollHeight;
      return;
    }

    bggptRequestInProgress = true;
    const submitButton = bggptForm.querySelector('button[type="submit"]');
    const conversationId = activeBggptConversationId;
    const userMessage = document.createElement("div");
    userMessage.className = "agent-message user-message";
    userMessage.textContent = message;
    bggptMessages.append(userMessage);

    bggptInput.value = "";
    bggptInput.disabled = true;
    if (bggptNewChatButton) {
      bggptNewChatButton.disabled = true;
    }
    renderBggptConversations();
    if (submitButton) {
      submitButton.disabled = true;
      submitButton.textContent = "Изпращане...";
    }

    const loadingMessage = document.createElement("div");
    loadingMessage.className = "agent-message assistant-message";
    loadingMessage.textContent = "BgGPT мисли...";
    bggptMessages.append(loadingMessage);
    bggptMessages.scrollTop = bggptMessages.scrollHeight;

    try {
      const response = await fetch(`${apiBase}/api/bggpt/chat`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          message,
          userId: String(currentUser.id),
          ...(conversationId ? { conversationId } : {})
        })
      });

      const result = await response.json();
      loadingMessage.remove();

      if (!response.ok) {
        throw new Error(result.error || "Възникна грешка при заявката към BgGPT.");
      }

      if (typeof result.answer !== "string") {
        throw new Error("BgGPT върна невалиден отговор.");
      }

      if (typeof result.conversationId === "string") {
        activeBggptConversationId = result.conversationId;
      }
      addBggptMessage("assistant", result.answer);
      const pendingActions = Array.isArray(result.pendingActions)
        ? result.pendingActions
        : [];
      pendingActions.forEach(addBggptPendingAction);

      if (
        pendingActions.length === 0 &&
        result.answer.startsWith("Подготвих промяна в Microsoft 365.") &&
        typeof result.conversationId === "string"
      ) {
        try {
          const recoveredActions = await loadBggptPendingActions(
            result.conversationId,
          );
          if (recoveredActions.length === 0) {
            throw new Error("Не бяха намерени чакащи действия.");
          }
        } catch (error) {
          const warningMessage = document.createElement("div");
          warningMessage.className = "agent-message error-message";
          warningMessage.textContent = `Действието е подготвено, но прегледът за потвърждение не се зареди: ${error instanceof Error ? error.message : "неизвестна грешка"
            }`;
          bggptMessages.append(warningMessage);
        }
      }

      if (typeof result.titleWarning === "string") {
        const warningMessage = document.createElement("div");
        warningMessage.className = "agent-message error-message";
        warningMessage.textContent = result.titleWarning;
        bggptMessages.append(warningMessage);
      }

      try {
        await loadBggptConversations();
      } catch (error) {
        showBggptConversationListError(error);
      }
    } catch (error) {
      loadingMessage.remove();
      const errorMessage = document.createElement("div");
      errorMessage.className = "agent-message error-message";
      errorMessage.textContent =
        error instanceof Error
          ? error.message
          : "Възникна грешка при заявката към BgGPT.";
      bggptMessages.append(errorMessage);
    } finally {
      bggptInput.disabled = false;
      if (bggptNewChatButton) {
        bggptNewChatButton.disabled = false;
      }
      bggptRequestInProgress = false;
      if (submitButton) {
        submitButton.disabled = false;
        submitButton.textContent = "Изпрати";
      }
      renderBggptConversations();
      bggptMessages.scrollTop = bggptMessages.scrollHeight;
      bggptInput.focus();
    }
  });
}

// Намира всички елементи с атрибут data-create-task (бутони "Създай задача", ако има такива) и за всеки...
document
  .querySelectorAll("[data-create-task]")
  .forEach((createTaskBtn) => {
    // ...при клик (async = ще чака отговор от сървъра)
    createTaskBtn.addEventListener("click", async () => {
      // Взима текущия потребител
      const currentUser = await currentUserPromise;
      // Ако няма - спира
      if (!currentUser) return;

      // prompt показва малко прозорче, в което потребителят пише име на задачата
      const title = prompt(
        "Въведете име на задачата:"
      );

      // Ако не е написано нищо (или е натиснато "Отказ") - спира
      if (!title) {
        return;
      }

      try {

        // Взима потребителя отново (за по-сигурно)
        const currentUser = await currentUserPromise;
        // Праща заявка за създаване на задача към сървъра
        const response = await fetch(`${apiBase}/api/tasks?userId=${encodeURIComponent(currentUser.id)}`, {
          // POST = "изпращам данни"
          method: "POST",
          // Казва, че данните са във формат JSON
          headers: {
            "Content-Type": "application/json"
          },
          // Изпраща заглавието на задачата и потребителя
          body: JSON.stringify({
            title,
            userId: currentUser.id
          })
        });
        // Чете отговора на сървъра
        const result =
          await response.json();

        // Ако не е успех - хвърля грешка
        if (!response.ok) {
          throw new Error(result.error || "Грешка при създаване на задачата.");
        }

        // Презарежда списъка със задачи
        await loadTasks();
        // Съобщава на потребителя, че е успешно
        alert("Задачата е създадена.");
      } catch (error) {
        // При грешка показва съобщение
        alert(error.message);
      }
    });
  });

// Функция: зарежда To Do списъците и техните задачи от Microsoft и ги рисува на страницата
async function loadTasks() {
  // Намира мястото за списъка със задачи
  const taskList =
    document.getElementById("my-tasks");

  // Ако го няма на страницата - няма какво да се прави
  if (!taskList) return;
  // Ако още сме в период на ограничение от Microsoft - не зарежда сега
  if (Date.now() < microsoftRetryUntil) return;
  // Ако вече тече зареждане...
  if (taskLoadInProgress) {
    // ...само отбелязва, че трябва да се зареди пак след края му, и излиза
    taskReloadPending = true;
    return;
  }

  // Взима потребителя
  const currentUser =
    await currentUserPromise;

  // Без потребител - край
  if (!currentUser) return;

  // Вдига "знамето", че зареждането е започнало
  taskLoadInProgress = true;
  // try...finally гарантира, че накрая знамето ще се свали, каквото и да стане
  try {
    // Безопасно за адрес id на потребителя
    const userId = encodeURIComponent(currentUser.id);
    // Заявка за списъците със задачи
    const listsResponse = await fetch(
      `${apiBase}/api/microsoft/todo/lists?userId=${userId}`,
    );
    // Чете отговора
    const listsResult = await listsResponse.json();

    // Ако заявката е неуспешна...
    if (!listsResponse.ok) {
      // ...взима текста на грешката (ако е текст), иначе - обща грешка
      const errorMessage =
        typeof listsResult.error === "string"
          ? listsResult.error
          : "Неуспешно зареждане на To Do списъците.";
      // Ако грешката е заради ограничение на Microsoft - пуска обратно броене
      if (
        startCountdownFromThrottleResponse(
          listsResponse,
          listsResult,
          errorMessage,
        )
      ) {
        // Създава "тиха" грешка - прекъсва работата, но не се показва на потребителя
        const error = new Error(errorMessage);
        error.silent = true;
        throw error;
      }

      // Ако е код 404 и казва, че няма свързан Microsoft акаунт...
      if (
        listsResponse.status === 404 &&
        listsResult.error === "Няма свързан Microsoft акаунт."
      ) {
        // ...показва кутията за свързване
        if (microsoftConnectControls) microsoftConnectControls.hidden = false;
        // ...скрива формите за задачи (безсмислени са без акаунт)
        if (microsoftTodoControls) microsoftTodoControls.hidden = true;
        // ...пише съобщението в списъка
        const message = document.createElement("li");
        message.textContent = listsResult.error;
        taskList.replaceChildren(message);
        return;
      }

      // Всяка друга грешка се хвърля нагоре
      throw new Error(
        listsResult.error || "Неуспешно зареждане на To Do списъците.",
      );
    }

    // Успех: показва кутията за свързване...
    if (microsoftConnectControls) microsoftConnectControls.hidden = false;
    // ...и формите за създаване на задачи
    if (microsoftTodoControls) microsoftTodoControls.hidden = false;

    // Взима списъците (ако не са масив - празен списък)
    const lists = Array.isArray(listsResult.lists) ? listsResult.lists : [];
    // Обновява падащия списък за избор на списък при нова задача
    updateMicrosoftTaskListSelect(lists);
    // За всеки списък зарежда задачите му (всички заявки тръгват едновременно)
    const listsWithTasks = await Promise.all(
      lists.map(async (list) => {
        // Заявка за задачите на конкретния списък
        const tasksResponse = await fetch(
          `${apiBase}/api/microsoft/todo/tasks?userId=${userId}&listId=${encodeURIComponent(list.id)}`,
        );
        const tasksResult = await tasksResponse.json();

        // Ако е неуспешно...
        if (!tasksResponse.ok) {
          const errorMessage =
            typeof tasksResult.error === "string"
              ? tasksResult.error
              : "Неуспешно зареждане на Microsoft To Do задачите.";
          // Ако е ограничение - тиха грешка и броене
          if (
            startCountdownFromThrottleResponse(
              tasksResponse,
              tasksResult,
              errorMessage,
            )
          ) {
            const error = new Error(errorMessage);
            error.silent = true;
            throw error;
          }

          // Иначе - обикновена грешка
          throw new Error(
            errorMessage,
          );
        }

        // Връща двойка: списъкът + неговите задачи
        return {
          list,
          tasks: Array.isArray(tasksResult.tasks) ? tasksResult.tasks : [],
        };
      }),
    );

    // Създава "временна чанта" (DocumentFragment), в която събира всичко, преди да го покаже наведнъж (по-бързо)
    const content = document.createDocumentFragment();
    // Ако няма нито един списък...
    if (listsWithTasks.length === 0) {
      // ...прави ред с поясняващ текст
      const empty = document.createElement("li");
      empty.textContent = "Няма списъци в Microsoft To Do.";
      content.appendChild(empty);
    }

    // Изчиства старите набори с отметки и бутони (ще се напълнят наново)
    microsoftTodoTaskCheckboxes.clear();
    microsoftTodoClearButtons.clear();
    // За всеки списък със задачите му...
    listsWithTasks.forEach(({ list, tasks }) => {
      // Ред за целия списък
      const listItem = document.createElement("li");
      // Само изпълнените задачи, които имат id
      const completedTasks = tasks.filter(
        (task) => task.status === "completed" && task.id,
      );
      // Заглавна част на списъка
      const listHeading = document.createElement("div");
      // Удебелено име на списъка
      const listName = document.createElement("strong");
      // Клас за стилове
      listHeading.className = "todo-list-heading";
      // Името на списъка (или "Списък без име")
      listName.textContent = list.displayName || "Списък без име";
      // Слага името в заглавната част
      listHeading.appendChild(listName);

      // Ако има изпълнени задачи, показва бутон за изчистването им
      if (completedTasks.length > 0) {
        const clearButton = document.createElement("button");
        clearButton.className = "todo-clear-completed";
        clearButton.type = "button";
        // Текст с броя на изпълнените задачи
        clearButton.textContent =
          `Изчисти изпълнените (${completedTasks.length})`;
        // Изключен е, ако сме в период на ограничение
        clearButton.disabled = Date.now() < microsoftRetryUntil;
        // Записва бутона в набора
        microsoftTodoClearButtons.add(clearButton);
        // При клик върху бутона...
        clearButton.addEventListener("click", async () => {
          // ...пита за потвърждение (confirm показва прозорче "ОК/Отказ")
          const confirmed = window.confirm(
            `Това ще изтрие окончателно ${completedTasks.length} изпълнени задачи от списък "${list.displayName || "Списък без име"}" в Microsoft To Do. Продължаване?`,
          );
          // Ако е натиснато "Отказ" - спира
          if (!confirmed) return;

          // Изключва бутона, за да не се натисне два пъти
          clearButton.disabled = true;
          // Отбелязва, че за него тече изтриване
          microsoftTodoPendingClears.add(clearButton);
          try {
            const currentUser = await currentUserPromise;
            // Без валиден id на профила не може
            if (!currentUser?.id) {
              throw new Error("Профилът няма валиден ID.");
            }

            // Изтрива изпълнените задачи една по една
            for (const task of completedTasks) {
              await postMicrosoftTodo(
                "/api/microsoft/todo/tasks/delete",
                {
                  userId: currentUser.id,
                  listId: list.id,
                  taskId: task.id,
                },
              );
            }
          } catch (error) {
            // Показва грешка, освен ако е "тиха"
            if (!error.silent) alert(error.message);
          } finally {
            // Накрая (успех или грешка) маха отметката за изчакване...
            microsoftTodoPendingClears.delete(clearButton);
            // ...и опреснява задачите
            refreshTasks();
          }
        });
        // Слага бутона в заглавната част
        listHeading.appendChild(clearButton);
      }

      // Слага заглавната част в реда на списъка
      listItem.appendChild(listHeading);

      // Вложен списък за самите задачи
      const taskItems = document.createElement("ul");
      // Ако няма задачи...
      if (tasks.length === 0) {
        const empty = document.createElement("li");
        empty.textContent = "Няма задачи в този списък.";
        taskItems.appendChild(empty);
      } else {
        // За всяка задача...
        tasks.forEach((task) => {
          // Ред за задачата
          const taskItem = document.createElement("li");
          // Заглавие: ако е непразен текст - него, иначе "Задача без име"
          const title =
            typeof task.title === "string" && task.title.trim()
              ? task.title
              : "Задача без име";
          // <label> - обвивка, на която може да се кликне
          const taskLabel = document.createElement("label");
          // Отметка (квадратче)
          const taskCheckbox = document.createElement("input");
          // Текстът на задачата
          const taskTitle = document.createElement("span");
          // Дали е изпълнена
          const isCompleted = task.status === "completed";

          // Клас за стилове
          taskLabel.className = "todo-task-row";
          // Добавя клас "is-completed" (зачертава), ако е изпълнена
          taskLabel.classList.toggle("is-completed", isCompleted);
          // Прави полето отметка
          taskCheckbox.type = "checkbox";
          // Отметката е сложена, ако е изпълнена
          taskCheckbox.checked = isCompleted;
          // Изключена при ограничение
          taskCheckbox.disabled = Date.now() < microsoftRetryUntil;
          // Пише името на задачата
          taskTitle.textContent = title;
          // Слага отметката и текста в етикета
          taskLabel.append(taskCheckbox, taskTitle);
          // Слага етикета в реда
          taskItem.appendChild(taskLabel);
          // Запомня отметката в набора
          microsoftTodoTaskCheckboxes.add(taskCheckbox);

          // При промяна на отметката (сложена/махната)...
          taskCheckbox.addEventListener("change", async () => {
            // Запомня предишното състояние, за да го върне при грешка
            const previousStatus = task.status;
            // Новото състояние: изпълнена или "неначната"
            const nextStatus = taskCheckbox.checked
              ? "completed"
              : "notStarted";
            // Изключва отметката, докато се записва
            taskCheckbox.disabled = true;
            microsoftTodoPendingTaskUpdates.add(taskCheckbox);

            try {
              const currentUser = await currentUserPromise;
              if (!currentUser?.id) {
                throw new Error("Профилът няма валиден ID.");
              }

              // Изпраща новото състояние към Microsoft през нашия сървър
              await postMicrosoftTodo("/api/microsoft/todo/tasks/status", {
                userId: currentUser.id,
                listId: list.id,
                taskId: task.id,
                status: nextStatus,
              });
              // Обновява състоянието в паметта...
              task.status = nextStatus;
              // ...и зачертава/отзачертава реда
              taskLabel.classList.toggle(
                "is-completed",
                nextStatus === "completed",
              );
            } catch (error) {
              // При грешка връща отметката както е била
              taskCheckbox.checked = previousStatus === "completed";
              if (!error.silent) alert(error.message);
            } finally {
              // Накрая маха отбелязването "в процес" и включва пак отметката (ако няма ограничение)
              microsoftTodoPendingTaskUpdates.delete(taskCheckbox);
              taskCheckbox.disabled = Date.now() < microsoftRetryUntil;
            }
          });

          // Слага реда на задачата във вложения списък
          taskItems.appendChild(taskItem);
        });
      }

      // Слага списъка със задачи в реда на списъка
      listItem.appendChild(taskItems);
      // Слага реда в "чантата"
      content.appendChild(listItem);
    });

    // Заменя съдържанието на страницата с новото (наведнъж)
    taskList.replaceChildren(content);
  } finally {
    // Сваля знамето "зарежда се"
    taskLoadInProgress = false;
    // Ако междувременно е поискано ново зареждане...
    if (taskReloadPending) {
      // ...маха заявката...
      taskReloadPending = false;
      // ...и зарежда още веднъж
      await loadTasks();
    }
  }
}

// Функция: пълни падащия списък "Списък" във формата за нова задача
function updateMicrosoftTaskListSelect(lists) {
  // Ако падащият списък го няма - край
  if (!microsoftTaskListSelect) return;

  // Кой списък да остане избран: предпочитаният или текущо избраният
  const selectedListId =
    preferredMicrosoftListId || microsoftTaskListSelect.value;
  // Заменя всички опции: първа "Избери списък" + по една за всеки списък
  microsoftTaskListSelect.replaceChildren(
    // new Option(текст, стойност) създава опция
    new Option(
      lists.length ? "Избери списък" : "Създай списък, за да добавиш задача",
      "",
    ),
    // ... разгъва масива в отделни опции
    ...lists.map((list) => new Option(list.displayName, list.id)),
  );

  // Ако предишно избраният още съществува - избира го
  if (lists.some((list) => list.id === selectedListId)) {
    microsoftTaskListSelect.value = selectedListId;
  } else if (lists.length) {
    // Иначе избира първия
    microsoftTaskListSelect.value = lists[0].id;
  }

  // Изключва списъка, ако няма нито един
  microsoftTaskListSelect.disabled = lists.length === 0;
  // Запомня избора
  preferredMicrosoftListId = microsoftTaskListSelect.value;
}

// Функция: изпраща POST заявка към To Do част на сървъра и връща резултата
async function postMicrosoftTodo(endpoint, body) {
  // Праща данните
  const response = await fetch(`${apiBase}${endpoint}`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
    },
    body: JSON.stringify(body),
  });
  // Чете отговора
  const result = await response.json();

  // При неуспех...
  if (!response.ok) {
    // ...взима текста на грешката (от различни възможни места)
    const errorMessage =
      typeof result.error === "string"
        ? result.error
        : result.error?.message || "Неуспешна заявка към Microsoft To Do.";

    // Ако е ограничение - тиха грешка
    if (startCountdownFromThrottleResponse(response, result, errorMessage)) {
      const error = new Error(errorMessage);
      error.silent = true;
      throw error;
    }

    // Иначе - обикновена
    throw new Error(errorMessage);
  }

  // Успех: връща резултата
  return result;
}

// Функция: включва/изключва бутоните на Excel според това какво е избрано
function updateExcelActionAvailability() {
  // Boolean(...) превръща в true/false: има ли избрана работна книга
  const hasWorkbook = Boolean(excelWorkbookSelect?.value);
  // Листовете са заредени, ако има книга И листовете са зареждани точно за нея
  const worksheetsLoaded =
    hasWorkbook &&
    excelWorksheetsLoadedForWorkbook === excelWorkbookSelect.value;
  // Има избран лист, ако листовете са заредени и е избран такъв
  const hasWorksheet = worksheetsLoaded && Boolean(excelWorksheetSelect?.value);

  // Бутонът "Списък с работни листове"
  const listWorksheetsButton = document.getElementById(
    "excel-list-worksheets",
  );
  // Бутонът "Създай лист"
  const createWorksheetButton = document.querySelector(
    "#excel-create-worksheet-form button[type='submit']",
  );
  // Бутонът за листове е включен само при избрана книга (disabled = НЕ hasWorkbook)
  if (listWorksheetsButton) listWorksheetsButton.disabled = !hasWorkbook;
  // Падащият списък с листове е включен само когато листовете са заредени
  if (excelWorksheetSelect) excelWorksheetSelect.disabled = !worksheetsLoaded;
  // "Създай лист" е включен при избрана книга
  if (createWorksheetButton) createWorksheetButton.disabled = !hasWorkbook;

  // За четирите бутона за работа с данни...
  [
    "excel-read-data",
    "excel-write-data",
    "excel-clear-data",
    "excel-search-data",
  ].forEach((id) => {
    const button = document.getElementById(id);
    // ...ги включва само при избран лист
    if (button) button.disabled = !hasWorksheet;
  });
}

// Функция: връща избраната книга и лист; ако нещо липсва - хвърля грешка
function getSelectedExcelTarget() {
  // id на избраната книга
  const workbookId = excelWorkbookSelect?.value;
  // id на избрания лист
  const worksheetId = excelWorksheetSelect?.value;
  // Ако липсва някое от двете...
  if (!workbookId || !worksheetId) {
    throw new Error("Първо избери работна книга и работен лист.");
  }

  // Връща двете стойности
  return { workbookId, worksheetId };
}

// Функция: обща заявка към Excel частта на сървъра. endpoint = коя операция; method = GET/POST; query = параметри в адреса; body = данни за изпращане
async function requestExcel(endpoint, { method = "GET", query, body } = {}) {
  // Ако сме в период на ограничение от Microsoft - отказва веднага
  if (Date.now() < microsoftRetryUntil) {
    throw new Error("Изчакай да изтече таймерът за ограничение на Microsoft 365.");
  }

  // Взима потребителя
  const currentUser = await currentUserPromise;
  // Без валидно id не може да продължи
  if (!currentUser?.id) {
    throw new Error("Профилът няма валиден ID. Влез отново.");
  }

  // Параметри за адреса: винаги userId + допълнителните от query
  const params = new URLSearchParams({
    userId: currentUser.id,
    ...(query || {}),
  });
  // Праща заявката към сървъра
  const response = await fetch(
    `${apiBase}/api/microsoft/excel/${endpoint}?${params.toString()}`,
    {
      method,
      // Ако има данни за изпращане - казва, че са JSON; иначе няма заглавки
      headers: body
        ? { "Content-Type": "application/json" }
        : undefined,
      // Данните (с добавен userId) като JSON текст
      body: body
        ? JSON.stringify({ ...body, userId: currentUser.id })
        : undefined,
    },
  );
  // Чете отговора
  const result = await response.json();

  // При неуспех...
  if (!response.ok) {
    // ...взима текста на грешката
    const message =
      typeof result.error === "string"
        ? result.error
        : "Грешка при заявката към Microsoft Excel 365.";
    // Ако е ограничение - тиха грешка + броене
    if (
      startCountdownFromThrottleResponse(response, result, message)
    ) {
      const error = new Error(message);
      error.silent = true;
      throw error;
    }
    throw new Error(message);
  }

  // Успех - връща резултата
  return result;
}

// Функция: изпълнява действие над Excel, като заключва бутона и показва състояние "Обработва се..."
async function runExcelAction(button, action) {
  // Запомня дали бутонът вече е бил изключен
  const wasDisabled = button?.disabled;
  // Изключва го, за да не се натисне два пъти
  if (button) button.disabled = true;
  // Показва съобщение за изчакване
  if (excel365Status) excel365Status.textContent = "Обработва се заявката...";

  try {
    // Изпълнява подаденото действие
    await action();
  } catch (error) {
    // При грешка (която не е "тиха") я показва в реда за състояние
    if (!error.silent && excel365Status) {
      excel365Status.textContent = error.message;
    }
  } finally {
    // Накрая връща бутона в предишното му състояние
    if (button) button.disabled = wasDisabled;
    // и преизчислява кои бутони трябва да са включени
    updateExcelActionAvailability();
  }
}

// Функция: зарежда работните листове на избрана работна книга
async function loadExcelWorksheets(workbookId = excelWorkbookSelect?.value) {
  // Без избрана книга - няма какво да зарежда
  if (!workbookId) return;

  // Нулира "заредени листове"
  excelWorksheetsLoadedForWorkbook = "";
  // Показва "Зареждане..." в падащия списък
  excelWorksheetSelect.replaceChildren(new Option("Зареждане на листовете...", ""));
  updateExcelActionAvailability();
  if (excel365Status) {
    excel365Status.textContent = "Зареждат се работните листове...";
  }

  try {
    // Иска листовете от сървъра
    const result = await requestExcel("worksheets", {
      query: { workbookId },
    });
    // Ако потребителят междувременно е избрал друга книга - игнорира този (стар) резултат
    if (excelWorkbookSelect?.value !== workbookId) return;

    // Масив с листовете (или празен)
    const worksheets = Array.isArray(result.worksheets)
      ? result.worksheets
      : [];
    // Пълни падащия списък: първа подсказка + по една опция за лист
    excelWorksheetSelect.replaceChildren(
      new Option(
        worksheets.length
          ? "Избери работен лист"
          : "Работната книга няма листове",
        "",
      ),
      ...worksheets.map(
        (worksheet) => new Option(worksheet.name, worksheet.id),
      ),
    );
    // Отбелязва, че листовете за тази книга са заредени
    excelWorksheetsLoadedForWorkbook = workbookId;
    if (excel365Status) {
      excel365Status.textContent =
        `Заредени работни листове: ${worksheets.length}.`;
    }
  } catch (error) {
    // Ако книгата е сменена - игнорира
    if (excelWorkbookSelect?.value !== workbookId) return;
    excelWorksheetSelect.replaceChildren(
      new Option("Грешка при зареждане на листовете", ""),
    );
    if (excel365Status) excel365Status.textContent = error.message;
    // Хвърля грешката нагоре
    throw error;
  } finally {
    updateExcelActionAvailability();
  }
}

// Функция: рисува таблица с данните, прочетени от Excel. values = редове и клетки; address = диапазон
function renderExcelValues(values, address) {
  // Ако няма място за таблицата - край
  if (!excelDataOutput) return;
  // Изчиства старото съдържание
  excelDataOutput.replaceChildren();

  // Ако няма данни...
  if (!Array.isArray(values) || values.length === 0) {
    const empty = document.createElement("p");
    empty.textContent = "Избраният диапазон няма данни.";
    excelDataOutput.appendChild(empty);
    return;
  }

  // Ако е известен диапазонът - показва го като надпис над таблицата
  if (address) {
    const caption = document.createElement("p");
    caption.className = "excel-range-caption";
    caption.textContent = `Диапазон: ${address}`;
    excelDataOutput.appendChild(caption);
  }

  // Създава таблица (<table>)
  const table = document.createElement("table");
  table.className = "excel-data-table";
  // Тяло на таблицата
  const body = document.createElement("tbody");

  // За всеки ред от данните...
  values.forEach((row) => {
    // ...прави ред на таблицата (<tr>)
    const tableRow = document.createElement("tr");
    // ...за всяка клетка на реда (ако редът не е масив - го обвива в масив)
    (Array.isArray(row) ? row : [row]).forEach((value) => {
      // Клетка (<td>)
      const cell = document.createElement("td");
      // Текст: празно, ако няма стойност; иначе стойността като текст
      cell.textContent = value === null || value === undefined ? "" : String(value);
      tableRow.appendChild(cell);
    });
    body.appendChild(tableRow);
  });

  // Сглобява таблицата и я показва
  table.appendChild(body);
  excelDataOutput.appendChild(table);
}

// Функция: превръща написания текст (колони с Tab, редове с нов ред) в масив от редове и клетки
function parseExcelTabularInput(text) {
  // Ако текстът е празен - грешка
  if (!text.length) {
    throw new Error("Въведи данни за запис.");
  }

  const values = text
    // Унифицира различните видове нов ред (\r\n и \r) към \n
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    // Разделя текста на редове
    .split("\n")
    // Премахва празния последен ред (ако има)
    .filter((line, index, lines) => line.length > 0 || index < lines.length - 1)
    // За всеки ред...
    .map((line) =>
      // ...разделя на клетки по Tab и разпознава типа на всяка
      line.split("\t").map((value) => {
        // "true"/"false" става логическа стойност
        if (/^(true|false)$/i.test(value)) {
          return value.toLowerCase() === "true";
        }
        // Ако изглежда като число (цяло или с десетична част) - става число
        if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value)) {
          const number = Number(value);
          if (Number.isFinite(number)) return number;
        }
        // Иначе остава текст
        return value;
      }),
    );

  // Брои общо клетките
  const cellCount = values.reduce((total, row) => total + row.length, 0);
  // Позволени са от 1 до 5000 клетки
  if (cellCount === 0 || cellCount > 5000) {
    throw new Error("Въведи между 1 и 5000 клетки за запис.");
  }

  return values;
}

// Бутон "Списък с файлове"
document.getElementById("excel-list-files")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    // Иска файловете от сървъра
    const result = await requestExcel("files");
    const files = Array.isArray(result.files) ? result.files : [];
    // Изчиства стария списък
    excelFilesList.replaceChildren();

    if (files.length === 0) {
      const empty = document.createElement("li");
      empty.textContent = "Не са намерени файлове.";
      excelFilesList.appendChild(empty);
    } else {
      // За всеки файл добавя ред с името му
      files.forEach((file) => {
        const item = document.createElement("li");
        item.textContent = file.name || "Файл без име";
        excelFilesList.appendChild(item);
      });
    }

    // Съобщение за броя; ако списъкът е съкратен - предупреждава
    excel365Status.textContent = result.truncated
      ? `Заредени файлове: ${files.length}. Списъкът е ограничен; някои папки или страници не са включени.`
      : `Заредени файлове: ${files.length}.`;
  });
});

// Бутон "Списък с работни книги"
document
  .getElementById("excel-list-workbooks")
  ?.addEventListener("click", (event) => {
    runExcelAction(event.currentTarget, async () => {
      const result = await requestExcel("workbooks");
      const workbooks = Array.isArray(result.workbooks)
        ? result.workbooks
        : [];
      // Пълни падащия списък с книги
      excelWorkbookSelect.replaceChildren(
        new Option(
          workbooks.length
            ? "Избери работна книга"
            : "Не са намерени Excel работни книги",
          "",
        ),
        ...workbooks.map(
          (workbook) => new Option(workbook.name, workbook.id),
        ),
      );
      // Нулира списъка с листове
      excelWorksheetSelect.replaceChildren(
        new Option("Избери работна книга", ""),
      );
      excelWorksheetsLoadedForWorkbook = "";
      updateExcelActionAvailability();
      excel365Status.textContent = result.truncated
        ? `Намерени работни книги: ${workbooks.length}. Списъкът е ограничен; някои папки или страници не са включени.`
        : `Намерени работни книги: ${workbooks.length}.`;
    });
  });

// Когато потребителят избере друга работна книга...
excelWorkbookSelect?.addEventListener("change", () => {
  // ...нулира заредените листове
  excelWorksheetsLoadedForWorkbook = "";
  excelWorksheetSelect.replaceChildren(
    new Option(
      excelWorkbookSelect.value
        ? "Зареждане на листовете..."
        : "Избери работна книга",
      "",
    ),
  );
  updateExcelActionAvailability();
  // Ако е избрана книга - автоматично зарежда листовете ѝ
  if (excelWorkbookSelect.value) {
    loadExcelWorksheets().catch((error) => {
      if (!error.silent && excel365Status) {
        excel365Status.textContent = error.message;
      }
    });
  }
});

// Бутон "Списък с работни листове"
document
  .getElementById("excel-list-worksheets")
  ?.addEventListener("click", (event) => {
    runExcelAction(event.currentTarget, async () => {
      const workbookId = excelWorkbookSelect?.value;
      if (!workbookId) throw new Error("Първо избери работна книга.");
      await loadExcelWorksheets(workbookId);
    });
  });

// Когато се смени избраният лист - преизчислява кои бутони са активни
excelWorksheetSelect?.addEventListener(
  "change",
  updateExcelActionAvailability,
);

// Форма "Създай работен лист"
document
  .getElementById("excel-create-worksheet-form")
  ?.addEventListener("submit", (event) => {
    // Спира презареждането на страницата
    event.preventDefault();
    const form = event.currentTarget;
    const button = form.querySelector('button[type="submit"]');

    runExcelAction(button, async () => {
      const workbookId = excelWorkbookSelect?.value;
      // Името без излишни интервали
      const name = document
        .getElementById("excel-new-worksheet-name")
        .value.trim();
      if (!workbookId || !name) {
        throw new Error("Избери работна книга и въведи име на листа.");
      }

      // Праща заявка за създаване на лист
      const createdResult = await requestExcel("worksheets", {
        method: "POST",
        body: { workbookId, name },
      });
      // Изчиства полето за име
      document.getElementById("excel-new-worksheet-name").value = "";

      // Презарежда листовете...
      await loadExcelWorksheets(workbookId);
      // ...и избира новосъздадения
      if (createdResult.worksheet?.id) {
        excelWorksheetSelect.value = createdResult.worksheet.id;
      }
      excel365Status.textContent = `Работният лист „${name}“ е създаден.`;
      updateExcelActionAvailability();
    });
  });

// Бутон "Прочети данни"
document.getElementById("excel-read-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    // Избраните книга и лист
    const target = getSelectedExcelTarget();
    // Диапазонът (може да е празен)
    const address = document
      .getElementById("excel-read-address")
      .value.trim();
    const result = await requestExcel("read", {
      method: "POST",
      body: { ...target, address },
    });
    // Рисува таблицата
    renderExcelValues(result.values, result.address);
    excel365Status.textContent = "Данните от работния лист са заредени.";
  });
});

// Бутон "Запиши данни"
document.getElementById("excel-write-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const target = getSelectedExcelTarget();
    // Началната клетка с ГЛАВНИ букви (напр. a1 -> A1)
    const address = document
      .getElementById("excel-write-address")
      .value.trim()
      .toUpperCase();
    const input = document.getElementById("excel-write-values").value;
    // Проверка: адресът трябва да е като "A1" (1-3 букви + число)
    if (!/^\$?[A-Z]{1,3}\$?\d+$/.test(address)) {
      throw new Error("Въведи валидна начална клетка, например A1.");
    }

    // Превръща написаното в таблица от стойности
    const values = parseExcelTabularInput(input);
    await requestExcel("write", {
      method: "POST",
      body: { ...target, address, values },
    });
    excel365Status.textContent = "Данните са записани в работния лист.";
  });
});

// Клавишът Tab в полето за данни. По подразбиране Tab мести фокуса към следващото поле на страницата и не пише
// нищо в текста, затова колоните не можеха да се разделят. Тук го прихващаме и вмъкваме истински Tab знак.
document.getElementById("excel-write-values")?.addEventListener("keydown", (event) => {
  // Реагираме само на чист Tab. Shift+Tab (назад), Ctrl/Alt/Meta+Tab се оставят на браузъра, така че
  // потребителят пак може да излезе от полето с клавиатура.
  if (event.key !== "Tab" || event.shiftKey || event.ctrlKey || event.altKey || event.metaKey) {
    return;
  }
  // Спираме стандартното преместване на фокуса.
  event.preventDefault();
  const field = event.currentTarget;
  // Заместваме избрания текст (или вмъкваме на мястото на курсора) с Tab знака.
  field.setRangeText("\t", field.selectionStart, field.selectionEnd, "end");
});

// Бутон "Изчисти"
document.getElementById("excel-clear-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const target = getSelectedExcelTarget();
    const address = document
      .getElementById("excel-clear-address")
      .value.trim()
      .toUpperCase();
    // Проверка: трябва да е диапазон като "A1:D20"
    if (!/^\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+$/.test(address)) {
      throw new Error("Въведи валиден диапазон, например A1:D20.");
    }
    // Пита за потвърждение; при "Отказ" спира
    if (!window.confirm(`Сигурен ли си, че искаш да изчистиш съдържанието на ${address}?`)) {
      return;
    }

    await requestExcel("clear", {
      method: "POST",
      body: { ...target, address },
    });
    excel365Status.textContent = `Съдържанието на ${address} е изчистено.`;
  });
});

// Бутон "Търси"
document.getElementById("excel-search-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const target = getSelectedExcelTarget();
    // Търсеният текст
    const query = document
      .getElementById("excel-search-query")
      .value.trim();
    // Диапазонът за търсене (може да е празен)
    const address = document
      .getElementById("excel-search-address")
      .value.trim();
    if (!query) throw new Error("Въведи текст за търсене.");

    const result = await requestExcel("search", {
      method: "POST",
      body: { ...target, query, address },
    });
    // Намерените клетки
    const matches = Array.isArray(result.matches) ? result.matches : [];
    excelSearchResults.replaceChildren();

    if (matches.length === 0) {
      const empty = document.createElement("li");
      empty.textContent = "Няма намерени съвпадения.";
      excelSearchResults.appendChild(empty);
    } else {
      // За всяко съвпадение пише адреса (или ред/колона) и стойността
      matches.forEach((match) => {
        const item = document.createElement("li");
        item.textContent =
          `${match.address || `Ред ${match.row}, колона ${match.column}`}: ${match.value}`;
        excelSearchResults.appendChild(item);
      });
    }

    // Съобщение с броя; ако са ограничени - уточнява
    excel365Status.textContent =
      `Намерени съвпадения: ${matches.length}${result.truncated ? " (показани са първите 100)" : ""
      }.`;
  });
});

// Функция: обща заявка към всички останали Microsoft функции (Outlook, Teams, OneDrive, календар). endpoint = адрес на операцията
async function requestMicrosoftFeature(endpoint, { method = "GET", query, body } = {}) {
  // При ограничение от Microsoft - отказва веднага
  if (Date.now() < microsoftRetryUntil) {
    throw new Error("Изчакай да изтече таймерът за ограничение на Microsoft 365.");
  }

  // Взима потребителя
  const currentUser = await currentUserPromise;
  // Без валидно id - грешка
  if (!currentUser?.id) {
    throw new Error("Профилът няма валиден ID. Влез отново.");
  }

  // Параметри за адреса: userId + допълнителните
  const params = new URLSearchParams({
    userId: currentUser.id,
    ...(query || {}),
  });
  // Тук ще се пази отговорът на сървъра
  let response;
  try {
    // Праща заявката
    response = await fetch(`${apiBase}${endpoint}?${params.toString()}`, {
      method,
      headers: body ? { "Content-Type": "application/json" } : undefined,
      body: body
        ? JSON.stringify({ ...body, userId: currentUser.id })
        : undefined,
    });
  } catch (error) {
    // Ако връзката изобщо не успее и става дума за OneDrive - по-подробно обяснение
    if (endpoint.startsWith("/api/microsoft/onedrive/")) {
      throw new Error("Неуспешна връзка с OneDrive API. Проверете интернет връзката, деплоймента на worker-а и CORS настройките.");
    }
    throw error;
  }

  // Тук ще се пази прочетеният отговор
  let result;
  try {
    // Опитва да чете отговора като JSON
    result = await response.json();
  } catch {
    // Ако не е JSON - съобщение, че сървърът не е върнал валиден отговор
    throw new Error(endpoint.startsWith("/api/microsoft/onedrive/")
      ? "Worker-ът не върна валиден OneDrive отговор. Може route-ът да не е деплоен."
      : "Worker-ът не върна валиден JSON отговор.");
  }

  // При неуспех...
  if (!response.ok) {
    // ...основното съобщение за грешка
    const message =
      typeof result.error === "string"
        ? result.error
        : "Неуспешна заявка към Microsoft 365.";
    // Ако е ограничение - тиха грешка + броене
    if (startCountdownFromThrottleResponse(response, result, message)) {
      const error = new Error(message);
      error.silent = true;
      throw error;
    }
    // За липсващ работен / училищен акаунт техническите детайли не се показват
    const hideDetail = result.graphCode === "WorkOrSchoolAccountRequired";
    // Технически подробности (код, HTTP статус, номер на заявката) за по-лесно откриване на проблеми
    const detail = hideDetail ? [] : [
      result.graphCode ? `Код: ${result.graphCode}` : "",
      result.graphStatus ? `HTTP ${result.graphStatus}` : "",
      result.requestId ? `Request ID: ${result.requestId}` : "",
    ].filter(Boolean);
    // Крайното съобщение: основното + подробностите в скоби
    const error = new Error(detail.length ? `${message} (${detail.join(", ")})` : message);
    error.code = result.code || "";
    error.httpStatus = response.status;
    throw error;
  }

  // Успех - връща резултата
  return result;
}

// Функция: изпълнява действие и показва състоянието в зададен ред (statusElement); заключва бутона за времето на работа
async function runMicrosoftFeature(statusElement, button, action) {
  // Запомня дали бутонът е бил изключен
  const wasDisabled = button?.disabled;
  // Изключва го
  if (button) button.disabled = true;
  // Показва "Обработва се..."
  if (statusElement) statusElement.textContent = "Обработва се заявката...";
  try {
    await action();
  } catch (error) {
    // Показва грешката (ако не е "тиха")
    if (!error.silent && statusElement) {
      // Проверява дали грешката е за липсващ лиценз (Teams иска работен/училищен акаунт)
      const licenseError = /Invoked API requires a valid license|No valid license found/i.test(error.message);
      // За Teams + лиценз - дружелюбно съобщение; иначе - самата грешка
      statusElement.textContent = statusElement === teamsStatus && licenseError
        ? "Нужен е работен / училищен акаунт."
        : error.message;
      // Ако трябва повторно свързване на Microsoft...
      if (error.code === "MICROSOFT_REAUTH_REQUIRED") {
        // ...създава бутон "Свържи Microsoft акаунта отново"
        const reconnect = document.createElement("button");
        reconnect.type = "button";
        reconnect.className = "btn btn-secondary";
        reconnect.textContent = "Свържи Microsoft акаунта отново";
        // При клик "натиска" бутона за свързване от Настройки (once = само веднъж)
        reconnect.addEventListener("click", () => {
          connectMicrosoftBtn?.click();
        }, { once: true });
        // Слага интервал и бутона след съобщението
        statusElement.append(document.createTextNode(" "), reconnect);
      }
    }
  } finally {
    // Връща бутона в предишното му състояние
    if (button) button.disabled = wasDisabled;
  }
}

// Функция: създава малък бутон със скрити данни (action - какво да прави, id и value - с какво)
function createMicrosoftButton(label, action, attributes = {}) {
  const button = document.createElement("button");
  button.type = "button";
  // Клас: подаденият или по подразбиране второстепенен бутон
  button.className = attributes.className || "btn btn-secondary";
  // Текстът на бутона
  button.textContent = label;
  // Записва действието в data-action
  button.dataset.action = action;
  // Записва id (ако има) в data-id
  if (attributes.id) button.dataset.id = attributes.id;
  // Записва стойност (ако има) в data-value
  if (attributes.value) button.dataset.value = attributes.value;
  return button;
}

// Функция: нормализира дата/час от Microsoft - ако няма часова зона, добавя "Z" (UTC време)
function getMicrosoftDateTime(value) {
  // Без стойност - празен текст
  if (!value) return "";
  // Стойността може да е обект {dateTime: ...} или направо текст
  const dateTime = typeof value === "object" ? value.dateTime : value;
  // Ако текстът не завършва на Z или на часова зона (+02:00) - добавя Z
  return typeof dateTime === "string" &&
    !/(?:Z|[+-]\d{2}:\d{2})$/i.test(dateTime)
    ? `${dateTime}Z`
    : dateTime;
}

// Функция: форматира дата за показване по български (ден.месец.година час:минути)
function formatMicrosoftDate(value) {
  if (!value) return "";
  const date = new Date(getMicrosoftDateTime(value));
  // Ако датата е невалидна - връща я като текст; иначе я форматира
  return Number.isNaN(date.getTime())
    ? String(value)
    : date.toLocaleString("bg-BG", {
      hour12: false,
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
    });
}

// Функция: превръща дата в текст "ГГГГ-ММ-ДДTЧЧ:ММ" по МЕСТНОТО време (за полетата за дата)
function getLocalDateTimeValue(date) {
  // Коригира с часовата зона (getTimezoneOffset е в минути; *60000 = милисекунди)
  const localDate = new Date(date.getTime() - date.getTimezoneOffset() * 60000);
  // Взима първите 16 знака на ISO текста
  return localDate.toISOString().slice(0, 16);
}

// Функция: пълни падащите списъци с часове (от 00:00 до 23:45 през 15 минути)
function populateOutlookEventTimeSelects() {
  // За всеки от четирите падащи списъка...
  [
    "outlook-event-start-time",
    "outlook-event-end-time",
    "outlook-events-start-time",
    "outlook-events-end-time",
  ].forEach((id) => {
    const select = document.getElementById(id);
    // Ако го няма - пропуска
    if (!select) return;
    // За всеки час от 0 до 23...
    for (let hour = 0; hour < 24; hour += 1) {
      // ...и за минутите 0, 15, 30, 45
      for (const minute of [0, 15, 30, 45]) {
        // Съставя текст "ЧЧ:ММ"; padStart(2,"0") добавя водеща нула (9 -> 09)
        const value = `${String(hour).padStart(2, "0")}:${String(minute).padStart(2, "0")}`;
        // Добавя опцията
        select.add(new Option(value, value));
      }
    }
  });
}

// Функция: слага дата и час в полетата (dateId = поле за дата, timeId = падащ списък за час)
function setOutlookEventDateTime(dateId, timeId, date) {
  // Местното време като текст
  const value = getLocalDateTimeValue(date);
  // Първите 10 знака са датата
  document.getElementById(dateId).value = value.slice(0, 10);

  // Часът и минутите като числа
  const [hour, minute] = value.slice(11, 16).split(":").map(Number);
  // Закръглява минутите до най-близките 15
  const roundedMinutes = Math.round(minute / 15) * 15;
  // Ако стане 60 минути - минава към следващия час
  const roundedHour = roundedMinutes === 60 ? (hour + 1) % 24 : hour;
  // 60 минути = 0 минути
  const normalizedMinutes = roundedMinutes === 60 ? 0 : roundedMinutes;
  // Слага часа в падащия списък
  document.getElementById(timeId).value =
    `${String(roundedHour).padStart(2, "0")}:${String(normalizedMinutes).padStart(2, "0")}`;
}

// Функция: чете дата+час от полетата и връща обект "Дата" (или null)
function getOutlookEventDateTime(dateId, timeId) {
  const date = document.getElementById(dateId).value;
  const time = document.getElementById(timeId).value;
  // Ако и двете са попълнени - създава дата от тях; иначе null
  return date && time ? new Date(`${date}T${time}:00`) : null;
}

// Функция: връща избрания период за преглед на събития; проверява дали е валиден
function getOutlookCalendarRange() {
  const start = getOutlookEventDateTime("outlook-events-start", "outlook-events-start-time");
  const end = getOutlookEventDateTime("outlook-events-end", "outlook-events-end-time");
  // Грешка, ако липсва начало/край или краят не е СЛЕД началото
  if (!start || !end || end <= start) {
    throw new Error("Избери валиден начален и краен час.");
  }
  // Връща в стандартен вид (ISO)
  return {
    startDateTime: start.toISOString(),
    endDateTime: end.toISOString(),
  };
}

// Функция: зарежда имейлите от входящата кутия
async function loadOutlookMessages() {
  return runMicrosoftFeature(outlookMailStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/outlook/messages");
    // Рисува ги в списъка (false = не са чернови)
    renderOutlookMessages(result.messages || [], false);
    if (outlookMailStatus) {
      outlookMailStatus.textContent = `Заредени имейли: ${(result.messages || []).length}.`;
    }
  });
}

// Функция: зарежда черновите
async function loadOutlookDrafts() {
  return runMicrosoftFeature(outlookMailStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/outlook/drafts");
    // true = това са чернови
    renderOutlookMessages(result.drafts || [], true);
    if (outlookMailStatus) {
      outlookMailStatus.textContent = `Заредени чернови: ${(result.drafts || []).length}.`;
    }
  });
}

// Функция: рисува списъка с имейли или чернови (drafts = true за чернови)
function renderOutlookMessages(messages, drafts) {
  // Изчиства стария списък
  outlookMessagesList.replaceChildren();
  // Скрива подробностите на старо отворено писмо
  outlookMessageDetail.hidden = true;
  // Ако няма нито едно...
  if (!messages.length) {
    const empty = document.createElement("li");
    empty.textContent = drafts ? "Няма чернови." : "Няма имейли във входящата кутия.";
    outlookMessagesList.appendChild(empty);
    return;
  }

  // За всяко съобщение...
  messages.forEach((message) => {
    // Ред в списъка
    const item = document.createElement("li");
    // Кутия с резюме
    const summary = document.createElement("div");
    // Удебелена тема
    const subject = document.createElement("strong");
    subject.textContent = message.subject || "(без тема)";
    // Подател (при чернова - получателите)
    const sender = document.createElement("span");
    sender.textContent = drafts
      ? (message.toRecipients || [])
        .map((recipient) => recipient.emailAddress?.address)
        .filter(Boolean)
        .join(", ") || "Чернова"
      : message.from?.emailAddress?.address || "Неизвестен подател";
    // Дата (при чернова - последна промяна; иначе - получаване)
    const date = document.createElement("small");
    date.textContent = formatMicrosoftDate(
      drafts ? message.lastModifiedDateTime : message.receivedDateTime,
    );
    // Слага темата, подателя и датата един под друг (<br> = нов ред)
    summary.append(subject, document.createElement("br"), sender, document.createElement("br"), date);
    item.appendChild(summary);
    // Ред с бутони за действия
    const actions = document.createElement("div");
    actions.className = "m365-action-row";

    if (drafts) {
      // Бутони за чернова: Избери и Изпрати
      actions.append(
        createMicrosoftButton("Избери чернова", "select-draft", { id: message.id }),
        createMicrosoftButton("Изпрати", "send-draft", { id: message.id }),
      );
    } else {
      // Бутони за имейл: Отвори, Флаг, Приоритет, Изтрий
      actions.append(
        createMicrosoftButton("Отвори", "open-message", { id: message.id }),
        createMicrosoftButton(
          message.flag?.flagStatus === "flagged" ? "Премахни флаг" : "Флаг",
          "flag-message",
          { id: message.id, value: String(message.flag?.flagStatus !== "flagged") },
        ),
        createMicrosoftButton(
          message.importance === "high" ? "Без приоритет" : "Приоритет",
          "prioritize-message",
          { id: message.id, value: String(message.importance !== "high") },
        ),
        createMicrosoftButton("Изтрий", "delete-message", { id: message.id }),
      );
    }
    item.appendChild(actions);
    outlookMessagesList.appendChild(item);
  });
}

// Функция: показва прочетено писмо (тема, подател, текст, прикачени файлове)
function renderOutlookMessage(message) {
  // Изчиства и показва кутията
  outlookMessageDetail.replaceChildren();
  outlookMessageDetail.hidden = false;
  // Заглавие = темата
  const heading = document.createElement("h4");
  heading.textContent = message.subject || "(без тема)";
  // Подател
  const sender = document.createElement("p");
  sender.textContent = `От: ${message.from?.emailAddress?.address || "неизвестен подател"}`;
  // Текст на писмото
  const body = document.createElement("p");
  const content = message.body?.content || message.bodyPreview || "";
  // Ако е HTML - извлича само чистия текст (безопасно, без да изпълнява нищо)
  body.textContent = message.body?.contentType === "html"
    ? new DOMParser().parseFromString(content, "text/html").body.textContent
    : content;
  outlookMessageDetail.append(heading, sender, body);

  // За всеки прикачен файл...
  (message.attachments || []).forEach((attachment) => {
    // ...пропуска вградените (картинки в текста)
    if (attachment.isInline) return;
    // ...добавя бутон за изтегляне
    outlookMessageDetail.appendChild(
      createMicrosoftButton(
        `Изтегли: ${attachment.name || "прикачен файл"}`,
        "download-attachment",
        { id: message.id, value: attachment.id },
      ),
    );
  });
}

// Функция: изтегля прикачен файл от писмо на компютъра на потребителя
async function downloadOutlookAttachment(messageId, attachmentId) {
  // Иска файла от сървъра
  const result = await requestMicrosoftFeature("/api/microsoft/outlook/attachment", {
    query: { messageId, attachmentId },
  });
  // Файлът пристига като base64 текст; atob го декодира
  const binary = atob(result.contentBytes);
  // Превръща го в масив от байтове
  const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
  // Прави "файл в паметта" (Blob) с правилния тип
  const blob = new Blob([bytes], { type: result.contentType });
  // Временен адрес към този файл
  const objectUrl = URL.createObjectURL(blob);
  // Невидима връзка за изтегляне
  const link = document.createElement("a");
  link.href = objectUrl;
  link.download = result.name;
  // "Кликва" я - започва изтеглянето
  link.click();
  // След 1 секунда освобождава паметта
  window.setTimeout(() => URL.revokeObjectURL(objectUrl), 1000);
}

// Когато се кликне върху бутон за изтегляне в подробностите на писмото...
outlookMessageDetail?.addEventListener("click", async (event) => {
  // Намира най-близкия бутон с такова действие
  const button = event.target.closest("button[data-action='download-attachment']");
  if (!button) return;
  await runMicrosoftFeature(outlookMailStatus, button, () =>
    downloadOutlookAttachment(button.dataset.id, button.dataset.value),
  );
});

// Бутон "Зареди входящи"
document.getElementById("outlook-list-messages")?.addEventListener("click", loadOutlookMessages);
// Бутон "Чернови"
document.getElementById("outlook-list-drafts")?.addEventListener("click", loadOutlookDrafts);

// Клик върху бутоните в списъка с имейли (един слушател за всички бутони - "делегиране")
outlookMessagesList?.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-action]");
  if (!button) return;
  // Изважда action, id и value от скритите данни на бутона
  const { action, id, value } = button.dataset;
  await runMicrosoftFeature(outlookMailStatus, button, async () => {
    if (action === "open-message") {
      // ОТВОРИ: взима пълното писмо и го показва
      const result = await requestMicrosoftFeature("/api/microsoft/outlook/message", {
        query: { messageId: id },
      });
      renderOutlookMessage(result.message);
    } else if (action === "select-draft") {
      // ИЗБЕРИ ЧЕРНОВА: запомня я и включва бутона за прикачване
      selectedOutlookDraftId = id;
      document.getElementById("outlook-selected-draft").textContent =
        "Избрана чернова. Можеш да добавиш прикачен файл.";
      document.getElementById("outlook-add-draft-attachment").disabled = false;
    } else if (action === "send-draft") {
      // ИЗПРАТИ ЧЕРНОВА: пита за потвърждение и изпраща
      if (!window.confirm("Изпрати ли избраната чернова?")) return;
      await requestMicrosoftFeature("/api/microsoft/outlook/drafts/send", {
        method: "POST",
        body: { messageId: id },
      });
      await loadOutlookDrafts();
    } else if (action === "flag-message" || action === "prioritize-message") {
      // ФЛАГ / ПРИОРИТЕТ: избира съответния адрес и поле
      const endpoint = action === "flag-message"
        ? "/api/microsoft/outlook/messages/flag"
        : "/api/microsoft/outlook/messages/priority";
      const field = action === "flag-message" ? "flagged" : "prioritized";
      await requestMicrosoftFeature(endpoint, {
        method: "POST",
        // [field] означава "името на полето е стойността на field"
        body: { messageId: id, [field]: value === "true" },
      });
      await loadOutlookMessages();
    } else if (action === "delete-message") {
      // ИЗТРИЙ: пита и изтрива
      if (!window.confirm("Изтрий този имейл?")) return;
      await requestMicrosoftFeature("/api/microsoft/outlook/message", {
        method: "DELETE",
        query: { messageId: id },
      });
      await loadOutlookMessages();
    } else if (action === "download-attachment") {
      await downloadOutlookAttachment(id, value);
    }
  });
});

// Функция: чете получателите, разделени със запетая, и ги връща като масив
function getOutlookRecipients() {
  return document
    .getElementById("outlook-compose-to")
    .value.split(",")
    .map((address) => address.trim())
    .filter(Boolean);
}

// Функция: събира данните от формата за нов имейл
function getOutlookComposeBody() {
  return {
    to: getOutlookRecipients(),
    subject: document.getElementById("outlook-compose-subject").value.trim(),
    body: document.getElementById("outlook-compose-body").value,
  };
}

// Изпращане на формата "Напиши имейл"
document.getElementById("outlook-compose-form")?.addEventListener("submit", (event) => {
  event.preventDefault();
  const form = event.currentTarget;
  const button = form.querySelector('button[type="submit"]');
  runMicrosoftFeature(outlookMailStatus, button, async () => {
    // Изпраща имейла
    await requestMicrosoftFeature("/api/microsoft/outlook/send", {
      method: "POST",
      body: getOutlookComposeBody(),
    });
    // Изчиства формата
    form.reset();
    outlookMailStatus.textContent = "Имейлът е изпратен.";
  });
});

// Бутон "Запази чернова"
document.getElementById("outlook-save-draft")?.addEventListener("click", (event) => {
  runMicrosoftFeature(outlookMailStatus, event.currentTarget, async () => {
    // Изпраща написаното като чернова
    const result = await requestMicrosoftFeature("/api/microsoft/outlook/drafts", {
      method: "POST",
      body: getOutlookComposeBody(),
    });
    // Изчиства формата
    document.getElementById("outlook-compose-form").reset();
    // Запомня id на новата чернова (или празно)
    selectedOutlookDraftId = result.draft?.id || "";
    // Включва бутона за прикачване само ако има избрана чернова
    document.getElementById("outlook-add-draft-attachment").disabled = !selectedOutlookDraftId;
    document.getElementById("outlook-selected-draft").textContent =
      selectedOutlookDraftId ? "Черновата е избрана за прикачване на файл." : "Черновата е запазена.";
    outlookMailStatus.textContent = "Черновата е запазена.";
    // Опреснява списъка с чернови
    await loadOutlookDrafts();
  });
});

// Бутон "Добави прикачен файл" към избрана чернова
document.getElementById("outlook-add-draft-attachment")?.addEventListener("click", (event) => {
  runMicrosoftFeature(outlookMailStatus, event.currentTarget, async () => {
    // Първият избран файл
    const file = document.getElementById("outlook-draft-attachment-file").files[0];
    // Трябва да има и чернова, и файл
    if (!selectedOutlookDraftId || !file) {
      throw new Error("Избери чернова и файл.");
    }
    // Ограничение: най-много 3 MB (3 * 1024 * 1024 байта)
    if (file.size > 3 * 1024 * 1024) {
      throw new Error("Размерът на файла трябва да е до 3 MB.");
    }
    // Чете файла като поредица от байтове
    const bytes = new Uint8Array(await file.arrayBuffer());
    // Ще го превърне в текст (base64), за да може да пътува по интернет
    let binary = "";
    // Обработва на порции по 32 768 байта (0x8000), за да не се препълни паметта
    for (let offset = 0; offset < bytes.length; offset += 0x8000) {
      binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000));
    }
    // Изпраща файла към сървъра
    await requestMicrosoftFeature("/api/microsoft/outlook/drafts/attachment", {
      method: "POST",
      body: {
        messageId: selectedOutlookDraftId,
        name: file.name,
        // Типът на файла; ако е неизвестен - обща стойност
        contentType: file.type || "application/octet-stream",
        // btoa кодира текста в base64
        contentBytes: btoa(binary),
      },
    });
    outlookMailStatus.textContent = `Файлът „${file.name}“ е добавен към черновата.`;
  });
});

// Собствено копче „Избери файл“: показва името на избрания файл на български
document.querySelectorAll(".file-picker").forEach((picker) => {
  // Истинското (скрито) поле за файл
  const input = picker.querySelector('input[type="file"]');
  // Мястото за името на файла
  const name = picker.querySelector(".file-picker-name");
  // Ако нещо липсва - пропуска
  if (!input || !name) return;
  // Запомня първоначалния текст ("Няма избран файл")
  const emptyText = name.textContent;
  // При избор на файл показва името му (или връща първоначалния текст)
  input.addEventListener("change", () => {
    name.textContent = input.files?.[0]?.name || emptyText;
  });
});

// Функция: слага начални стойности на периодите в календара (преглед: днес + 7 дни; ново събитие: следващия половин час + 1 час)
function setDefaultOutlookDateRanges() {
  // Пълни падащите списъци с часове
  populateOutlookEventTimeSelects();
  // Сега
  const now = new Date();
  // Начало на периода = днес в 00:00
  const rangeStart = new Date(now);
  rangeStart.setHours(0, 0, 0, 0);
  // Край на периода = начало + 7 дни
  const rangeEnd = new Date(rangeStart);
  rangeEnd.setDate(rangeEnd.getDate() + 7);
  // Слага ги в полетата за преглед
  setOutlookEventDateTime("outlook-events-start", "outlook-events-start-time", rangeStart);
  setOutlookEventDateTime("outlook-events-end", "outlook-events-end-time", rangeEnd);
  // Ново събитие започва на следващия кръгъл половин час
  const eventStart = new Date(now);
  eventStart.setMinutes(Math.ceil(eventStart.getMinutes() / 30) * 30, 0, 0);
  // ...и продължава 1 час (60*60*1000 мс)
  const eventEnd = new Date(eventStart.getTime() + 60 * 60 * 1000);
  setOutlookEventDateTime("outlook-event-start", "outlook-event-start-time", eventStart);
  setOutlookEventDateTime("outlook-event-end", "outlook-event-end-time", eventEnd);
}

// Функция: зарежда групите, календарите и събитията
async function loadOutlookCalendarData() {
  return runMicrosoftFeature(outlookCalendarStatus, null, async () => {
    // Двете заявки тръгват едновременно
    const [groupsResult, calendarsResult] = await Promise.all([
      requestMicrosoftFeature("/api/microsoft/calendar/groups"),
      requestMicrosoftFeature("/api/microsoft/calendar/calendars"),
    ]);
    // Изчиства старите групи
    outlookCalendarGroups.replaceChildren();
    // За всяка група прави ред с име и бутон "Покажи календари"
    (groupsResult.groups || []).forEach((group) => {
      const item = document.createElement("li");
      item.append(
        document.createTextNode(group.name || "Календарна група "),
        createMicrosoftButton("Покажи календари", "list-group-calendars", { id: group.id }),
      );
      outlookCalendarGroups.appendChild(item);
    });
    // Ако няма групи - съобщение
    if (!groupsResult.groups?.length) {
      const empty = document.createElement("li");
      empty.textContent = "Няма календарни групи.";
      outlookCalendarGroups.appendChild(empty);
    }
    // Пълни падащия списък с календари
    renderOutlookCalendars(calendarsResult.calendars || []);
    // Зарежда събитията
    await loadOutlookEvents();
    outlookCalendarStatus.textContent = `Заредени групи: ${(groupsResult.groups || []).length}; календари: ${(calendarsResult.calendars || []).length}.`;
  });
}

// Функция: пълни падащия списък с календари
function renderOutlookCalendars(calendars) {
  outlookCalendarSelect.replaceChildren(
    new Option("Основен календар", ""),
    ...calendars.map((calendar) => new Option(calendar.name || "Календар", calendar.id)),
  );
}

// Функция: зарежда събитията за избрания период; ако има searchQuery - търси по текст
async function loadOutlookEvents(searchQuery = "") {
  // Валидира и взима периода
  const range = getOutlookCalendarRange();
  const result = await requestMicrosoftFeature(
    // При търсене - адрес за търсене; иначе - за обикновен списък
    searchQuery
      ? "/api/microsoft/calendar/events/search"
      : "/api/microsoft/calendar/events",
    {
      query: {
        ...range,
        calendarId: outlookCalendarSelect.value,
        // Добавя текста за търсене само при търсене
        ...(searchQuery ? { query: searchQuery } : {}),
      },
    },
  );
  renderOutlookEvents(result.events || []);
  if (outlookCalendarStatus) {
    outlookCalendarStatus.textContent =
      `Заредени събития: ${(result.events || []).length}${result.truncated ? " (резултатите са ограничени)" : ""}.`;
  }
}

// Функция: рисува списъка със събития
function renderOutlookEvents(events) {
  outlookEventsList.replaceChildren();
  if (!events.length) {
    const empty = document.createElement("li");
    empty.textContent = "Няма събития за избрания период.";
    outlookEventsList.appendChild(empty);
    return;
  }
  events.forEach((event) => {
    const item = document.createElement("li");
    // Текст: начална дата — заглавие
    const summary = document.createElement("span");
    summary.textContent =
      `${formatMicrosoftDate(event.start?.dateTime)} — ${event.subject || "(без заглавие)"}`;
    // Към него - бутон за отваряне/редакция
    item.append(summary, createMicrosoftButton("Отвори / редактирай", "get-event", { id: event.id }));
    outlookEventsList.appendChild(item);
  });
}

// Функция: превръща HTML описание на събитие в чист текст (за полето "Описание")
function htmlCalendarBodyToText(html) {
  // Без съдържание - празно
  if (!html) return "";
  // Ако няма HTML тагове - вече е чист текст
  if (!/<[a-z][\s\S]*>/i.test(html)) return html;

  // <template> е безопасна "кутия", в която HTML не се изпълнява
  const template = document.createElement("template");
  template.innerHTML = html;

  // Премахва скриптове и стилове
  template.content.querySelectorAll("script,style").forEach((element) => element.remove());

  // Взима само текста
  const text = template.content.textContent || "";
  // Почиства излишните празни редове и интервали
  return text
    .replace(/\r\n?/g, "\n")
    .replace(/[\t ]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .replace(/[\t ]{2,}/g, " ")
    .trim();
}

// Функция: пълни формата за събитие (за редакция) или я нулира (event = null)
function setOutlookEventForm(event) {
  // Запомня id на събитието (или празно)
  selectedCalendarEventId = event?.id || "";
  // Ако няма събитие - нулира и календара
  if (!selectedCalendarEventId) selectedCalendarEventCalendarId = "";
  // Сменя заглавието на формата според режима
  document.getElementById("outlook-event-form-title").textContent =
    selectedCalendarEventId ? "Редактирай събитие" : "Създай събитие";
  // Сменя текста на бутона
  document.getElementById("outlook-save-event").textContent =
    selectedCalendarEventId ? "Запази промените" : "Създай събитие";
  // Показва "Откажи" и "Изтрий" само при редакция
  document.getElementById("outlook-cancel-event-edit").hidden = !selectedCalendarEventId;
  document.getElementById("outlook-delete-event").hidden = !selectedCalendarEventId;
  // Попълва заглавието
  document.getElementById("outlook-event-subject").value = event?.subject || "";
  // Попълва началото и края, ако ги има
  if (event?.start?.dateTime) {
    setOutlookEventDateTime("outlook-event-start", "outlook-event-start-time", new Date(getMicrosoftDateTime(event.start)));
  }
  if (event?.end?.dateTime) {
    setOutlookEventDateTime("outlook-event-end", "outlook-event-end-time", new Date(getMicrosoftDateTime(event.end)));
  }
  // Място и описание
  document.getElementById("outlook-event-location").value = event?.location?.displayName || "";
  document.getElementById("outlook-event-body").value =
    htmlCalendarBodyToText(event?.body?.content || event?.bodyPreview || "");
}

// Клик на "Покажи календари" в списъка с групи
outlookCalendarGroups?.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-action='list-group-calendars']");
  if (!button) return;
  await runMicrosoftFeature(outlookCalendarStatus, button, async () => {
    // Иска календарите само на тази група
    const result = await requestMicrosoftFeature("/api/microsoft/calendar/calendars", {
      query: { groupId: button.dataset.id },
    });
    renderOutlookCalendars(result.calendars || []);
    outlookCalendarStatus.textContent = `Заредени календари в групата: ${(result.calendars || []).length}.`;
  });
});

// Бутон "Календарни групи"
document.getElementById("outlook-list-calendar-groups")?.addEventListener("click", () =>
  runMicrosoftFeature(outlookCalendarStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/calendar/groups");
    outlookCalendarGroups.replaceChildren();
    (result.groups || []).forEach((group) => {
      const item = document.createElement("li");
      item.append(
        document.createTextNode(group.name || "Календарна група "),
        createMicrosoftButton("Покажи календари", "list-group-calendars", { id: group.id }),
      );
      outlookCalendarGroups.appendChild(item);
    });
    outlookCalendarStatus.textContent = `Календарни групи: ${(result.groups || []).length}.`;
  }),
);

// Бутон "Зареди календари"
document.getElementById("outlook-list-calendars")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/calendar/calendars");
    renderOutlookCalendars(result.calendars || []);
    outlookCalendarStatus.textContent = `Календари: ${(result.calendars || []).length}.`;
  }),
);

// Бутон "Зареди събития"
document.getElementById("outlook-list-events")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, () => loadOutlookEvents()),
);

// Бутон "Търси" събитие
document.getElementById("outlook-search-events")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, async () => {
    // Текстът за търсене
    const query = document.getElementById("outlook-event-search").value.trim();
    if (!query) throw new Error("Въведи текст за търсене.");
    await loadOutlookEvents(query);
  }),
);

// Клик на "Отвори / редактирай" в списъка със събития
outlookEventsList?.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-action='get-event']");
  if (!button) return;
  await runMicrosoftFeature(outlookCalendarStatus, button, async () => {
    // Взима пълните данни на събитието
    const result = await requestMicrosoftFeature("/api/microsoft/calendar/event", {
      query: {
        eventId: button.dataset.id,
        calendarId: outlookCalendarSelect.value,
      },
    });
    // Запомня от кой календар е
    selectedCalendarEventCalendarId = outlookCalendarSelect.value;
    // Пълни формата за редакция
    setOutlookEventForm(result.event);
    // Показва кратко описание под списъка
    outlookEventDetail.replaceChildren();
    const detail = document.createElement("p");
    detail.textContent =
      `${result.event.subject || "(без заглавие)"} — ${formatMicrosoftDate(result.event.start?.dateTime)} до ${formatMicrosoftDate(result.event.end?.dateTime)}`;
    outlookEventDetail.appendChild(detail);
    outlookEventDetail.hidden = false;
  });
});

// Изпращане на формата за събитие (създаване или запазване на промени)
document.getElementById("outlook-event-form")?.addEventListener("submit", (event) => {
  event.preventDefault();
  const button = document.getElementById("outlook-save-event");
  runMicrosoftFeature(outlookCalendarStatus, button, async () => {
    // Чете началото и края
    const start = getOutlookEventDateTime("outlook-event-start", "outlook-event-start-time");
    const end = getOutlookEventDateTime("outlook-event-end", "outlook-event-end-time");
    // Валидира: края трябва да е след началото
    if (!start || !end || end <= start) {
      throw new Error("Избери валиден начален и краен час.");
    }
    const startDateTime = start.toISOString();
    const endDateTime = end.toISOString();
    // Събира данните
    const body = {
      calendarId: outlookCalendarSelect.value,
      subject: document.getElementById("outlook-event-subject").value.trim(),
      startDateTime,
      endDateTime,
      location: document.getElementById("outlook-event-location").value.trim(),
      body: document.getElementById("outlook-event-body").value,
    };
    // Ако има избрано събитие - обновява го (PATCH = частична промяна)
    if (selectedCalendarEventId) {
      await requestMicrosoftFeature("/api/microsoft/calendar/event", {
        method: "PATCH",
        body: {
          ...body,
          eventId: selectedCalendarEventId,
          calendarId: selectedCalendarEventCalendarId,
        },
      });
      outlookCalendarStatus.textContent = "Събитието е обновено.";
    } else {
      // Иначе създава ново
      await requestMicrosoftFeature("/api/microsoft/calendar/events", {
        method: "POST",
        body,
      });
      outlookCalendarStatus.textContent = "Събитието е създадено.";
    }
    // Нулира формата и опреснява списъка
    setOutlookEventForm(null);
    outlookEventDetail.hidden = true;
    await loadOutlookEvents();
  });
});

// Бутон "Откажи редакцията"
document.getElementById("outlook-cancel-event-edit")?.addEventListener("click", () => {
  setOutlookEventForm(null);
  outlookEventDetail.hidden = true;
});

// Бутон "Изтрий събитие"
document.getElementById("outlook-delete-event")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, async () => {
    // Без избрано събитие - нищо
    if (!selectedCalendarEventId) return;
    // Потвърждение
    if (!window.confirm("Изтрий избраното събитие?")) return;
    await requestMicrosoftFeature("/api/microsoft/calendar/event", {
      method: "DELETE",
      query: {
        eventId: selectedCalendarEventId,
        calendarId: selectedCalendarEventCalendarId,
      },
    });
    setOutlookEventForm(null);
    outlookEventDetail.hidden = true;
    outlookCalendarStatus.textContent = "Събитието е изтрито.";
    await loadOutlookEvents();
  }),
);

// Функция: зарежда екипите на Microsoft Teams
async function loadMicrosoftTeams() {
  return runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams");
    const teams = result.teams || [];
    // Пълни падащия списък с екипи
    teamsTeamSelect.replaceChildren(new Option("Избери екип", ""),
      ...teams.map((team) => new Option(team.displayName || "Екип", team.id)));
    teamsStatus.textContent = `Заредени екипи: ${teams.length}.`;
  });
}

// Функция: зарежда каналите на избран екип
async function loadMicrosoftTeamChannels(teamId) {
  // Без екип - нищо
  if (!teamId) return;
  await runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams/channels", {
      query: { teamId },
    });
    const channels = result.channels || [];
    // Пълни падащия списък с канали
    teamsChannelSelect.replaceChildren(new Option("Избери канал", ""),
      ...channels.map((channel) => new Option(channel.displayName || "Канал", channel.id)));
    // Включен е само ако има канали
    teamsChannelSelect.disabled = channels.length === 0;
    // Пълни и видимия списък с канали
    teamsChannelsList.replaceChildren();
    channels.forEach((channel) => {
      const item = document.createElement("li");
      item.textContent = channel.displayName || "Канал";
      teamsChannelsList.appendChild(item);
    });
    teamsStatus.textContent = `Заредени канали: ${channels.length}.`;
  });
}

// Функция: зарежда чатовете на Teams
async function loadMicrosoftTeamChats() {
  await runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams/chats");
    const chats = result.chats || [];
    // Пълни падащия списък с чатове (име = тема, иначе тип на чата, иначе "Чат")
    teamsChatSelect.replaceChildren(new Option("Избери чат", ""),
      ...chats.map((chat) => new Option(chat.topic || chat.chatType || "Чат", chat.id)));
    // Включен е само ако има чатове
    teamsChatSelect.disabled = chats.length === 0;
    // Пълни видимия списък
    teamsChatsList.replaceChildren();
    chats.forEach((chat) => {
      const item = document.createElement("li");
      // Личните чатове (oneOnOne) нямат тема, затова пише "Личен чат"
      item.textContent = chat.topic || (chat.chatType === "oneOnOne" ? "Личен чат" : "Чат");
      teamsChatsList.appendChild(item);
    });
    teamsStatus.textContent = `Заредени чатове: ${chats.length}.`;
  });
}

// Функция: рисува съобщения от Teams в списък. list = в кой списък; source = "channel" или "chat"
function renderMicrosoftTeamMessages(list, messages, source) {
  list.replaceChildren();
  if (!messages.length) {
    const empty = document.createElement("li");
    empty.textContent = "Няма съобщения.";
    list.appendChild(empty);
    return;
  }

  messages.forEach((message) => {
    const item = document.createElement("li");
    // Името на изпращача (потребител или приложение)
    const sender = message.from?.user?.displayName || message.from?.application?.displayName || "Неизвестен изпращач";
    const body = message.body?.content || "";
    // Ако е HTML - взима само текста
    const plainBody = message.body?.contentType === "html"
      ? new DOMParser().parseFromString(body, "text/html").body.textContent
      : body;
    // Ред "Име — дата"
    const heading = document.createElement("div");
    heading.textContent = `${sender} — ${formatMicrosoftDate(message.createdDateTime)}`;
    // Текстът на съобщението
    const text = document.createElement("p");
    text.textContent = plainBody;
    item.append(heading, text);

    // Ако съобщението има id - добавя бутон "Отговори"
    if (message.id) {
      const replyButton = createMicrosoftButton("Отговори", source === "channel" ? "teams-reply-channel" : "teams-reply-chat", {
        id: message.id,
      });
      item.appendChild(replyButton);
    }
    list.appendChild(item);
  });
}

// Функция: зарежда съобщенията в избран канал
async function loadMicrosoftChannelMessages() {
  const teamId = teamsTeamSelect.value;
  const channelId = teamsChannelSelect.value;
  // Трябва да са избрани и екип, и канал
  if (!teamId || !channelId) {
    throw new Error("Избери екип и канал.");
  }
  await runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams/channel/messages", {
      query: { teamId, channelId },
    });
    renderMicrosoftTeamMessages(teamsChannelMessagesList, result.messages || [], "channel");
    // Включва бутона за изпращане в канала
    document.getElementById("teams-send-channel-message").disabled = false;
    teamsStatus.textContent = `Заредени съобщения в канала: ${(result.messages || []).length}.`;
  });
}

// Функция: зарежда съобщенията в избран чат
async function loadMicrosoftChatMessages() {
  const chatId = teamsChatSelect.value;
  if (!chatId) throw new Error("Избери чат.");
  await runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams/chat/messages", {
      query: { chatId },
    });
    renderMicrosoftTeamMessages(teamsChatMessagesList, result.messages || [], "chat");
    document.getElementById("teams-send-chat-message").disabled = false;
    teamsStatus.textContent = `Заредени съобщения в чата: ${(result.messages || []).length}.`;
  });
}

// Функция: изпраща съобщение (или отговор) в канал или чат. type = "channel"/"chat"; replyToId = на кое съобщение се отговаря (празно = ново)
async function sendMicrosoftTeamsMessage(type, bodyText, replyToId = "") {
  // Текстът без излишни интервали
  const body = bodyText.trim();
  if (!body) throw new Error("Въведи текст на съобщението.");

  if (type === "channel") {
    const teamId = teamsTeamSelect.value;
    const channelId = teamsChannelSelect.value;
    if (!teamId || !channelId) throw new Error("Избери екип и канал.");
    // Различен адрес за отговор и за ново съобщение
    const endpoint = replyToId
      ? "/api/microsoft/teams/channel/messages/reply"
      : "/api/microsoft/teams/channel/messages";
    await requestMicrosoftFeature(endpoint, {
      method: "POST",
      body: { teamId, channelId, messageId: replyToId, body },
    });
  } else {
    const chatId = teamsChatSelect.value;
    if (!chatId) throw new Error("Избери чат.");
    const endpoint = replyToId
      ? "/api/microsoft/teams/chat/messages/reply"
      : "/api/microsoft/teams/chat/messages";
    await requestMicrosoftFeature(endpoint, {
      method: "POST",
      body: { chatId, messageId: replyToId, body },
    });
  }
}

// Бутон "Списък с екипи"
document.getElementById("teams-list-teams")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftTeams));

// Бутон "Списък с чатове"
document.getElementById("teams-list-chats")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftTeamChats));

// При избор на екип...
teamsTeamSelect?.addEventListener("change", () => {
  // ...изключва каналите и бутоните, докато се заредят новите канали
  teamsChannelSelect.disabled = true;
  document.getElementById("teams-list-channel-messages").disabled = true;
  document.getElementById("teams-send-channel-message").disabled = true;
  loadMicrosoftTeamChannels(teamsTeamSelect.value).catch(() => { });
});

// При избор на канал...
teamsChannelSelect?.addEventListener("change", () => {
  // ...включва бутона за съобщения само ако са избрани и екип, и канал
  const enabled = Boolean(teamsTeamSelect.value && teamsChannelSelect.value);
  document.getElementById("teams-list-channel-messages").disabled = !enabled;
  document.getElementById("teams-send-channel-message").disabled = true;
});

// При избор на чат...
teamsChatSelect?.addEventListener("change", () => {
  document.getElementById("teams-list-chat-messages").disabled = !teamsChatSelect.value;
  document.getElementById("teams-send-chat-message").disabled = true;
});

// Бутон "Списък със съобщения" (канал)
document.getElementById("teams-list-channel-messages")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftChannelMessages));

// Бутон "Списък със съобщения" (чат)
document.getElementById("teams-list-chat-messages")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftChatMessages));

// Бутон "Изпрати в канала"
document.getElementById("teams-send-channel-message")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, async () => {
    // Изпраща текста от полето
    await sendMicrosoftTeamsMessage("channel", document.getElementById("teams-channel-message-body").value);
    // Изчиства полето
    document.getElementById("teams-channel-message-body").value = "";
    // Презарежда съобщенията
    await loadMicrosoftChannelMessages();
    teamsStatus.textContent = "Съобщението е изпратено в канала.";
  }));

// Бутон "Изпрати в чата"
document.getElementById("teams-send-chat-message")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, async () => {
    await sendMicrosoftTeamsMessage("chat", document.getElementById("teams-chat-message-body").value);
    document.getElementById("teams-chat-message-body").value = "";
    await loadMicrosoftChatMessages();
    teamsStatus.textContent = "Съобщението е изпратено в чата.";
  }));

// Клик на "Отговори" в списъка със съобщения на канала
teamsChannelMessagesList?.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-action='teams-reply-channel']");
  if (!button) return;
  // Пита за текста на отговора в малко прозорче
  const body = window.prompt("Отговор в канала:");
  // Ако е празно/отказано - спира
  if (!body) return;
  runMicrosoftFeature(teamsStatus, button, async () => {
    // Изпраща отговора към конкретното съобщение (id е в data-id на бутона)
    await sendMicrosoftTeamsMessage("channel", body, button.dataset.id);
    await loadMicrosoftChannelMessages();
  });
});

// Клик на "Отговори" в списъка със съобщения на чата
teamsChatMessagesList?.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-action='teams-reply-chat']");
  if (!button) return;
  const body = window.prompt("Отговор в чата:");
  if (!body) return;
  runMicrosoftFeature(teamsStatus, button, async () => {
    await sendMicrosoftTeamsMessage("chat", body, button.dataset.id);
    await loadMicrosoftChatMessages();
  });
});

// Бутон "Създай Teams среща"
document.getElementById("teams-create-meeting")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, async () => {
    // Пита за тема
    const subject = window.prompt("Тема на Teams срещата:");
    if (!subject) return;
    // Пита за продължителност (по подразбиране 30 минути)
    const durationText = window.prompt("Продължителност в минути:", "30");
    const duration = Number(durationText);
    // Трябва да е цяло число между 15 и 480
    if (!Number.isInteger(duration) || duration < 15 || duration > 480) {
      throw new Error("Продължителността трябва да е между 15 и 480 минути.");
    }
    // Начало: следващите кръгли 15 минути
    const start = new Date();
    start.setMinutes(Math.ceil(start.getMinutes() / 15) * 15, 0, 0);
    // Край: начало + продължителност (в милисекунди)
    const end = new Date(start.getTime() + duration * 60 * 1000);
    const result = await requestMicrosoftFeature("/api/microsoft/teams/meetings", {
      method: "POST",
      body: { subject, startDateTime: start.toISOString(), endDateTime: end.toISOString() },
    });
    // Показва линка към срещата
    const detail = document.getElementById("teams-meeting-detail");
    detail.replaceChildren();
    const meetingLink = result.meeting?.joinWebUrl;
    if (meetingLink) {
      const link = document.createElement("a");
      link.href = meetingLink;
      // Отваря в нов раздел
      link.target = "_blank";
      // Сигурност: новата страница няма достъп до тази
      link.rel = "noopener noreferrer";
      link.textContent = meetingLink;
      detail.append(link);
    } else {
      detail.textContent = "Teams срещата е създадена.";
    }
    detail.hidden = false;
    teamsStatus.textContent = "Teams срещата е създадена.";
  }));

// ===== OneDrive (облачно хранилище на Microsoft) =====
// Реда за състояние
const onedriveStatus = document.getElementById("onedrive-status");
// Списъкът с файлове и папки
const onedriveItemsList = document.getElementById("onedrive-items-list");
// Кутията с подробности за избран елемент
const onedriveItemDetail = document.getElementById("onedrive-item-detail");

// Функция: превръща размер в байтове в четим вид (B, KB, MB, GB)
function formatOnedriveSize(size) {
  const bytes = Number(size);
  // Ако не е валидно число - "Неизвестен размер"
  if (!Number.isFinite(bytes) || bytes < 0) return "Неизвестен размер";
  // Под 1 KB - в байтове
  if (bytes < 1024) return `${bytes} B`;
  // Под 1 MB - в килобайти (toFixed(1) = 1 цифра след запетаята)
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  // Под 1 GB - в мегабайти
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  // Иначе - в гигабайти
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
}

// Функция: показва подробности за избран файл/папка и включва съответните бутони
function renderOnedriveDetail(item) {
  // Запомня избрания елемент
  selectedOnedriveItem = item;
  onedriveItemDetail.replaceChildren();
  onedriveItemDetail.hidden = false;

  // Заглавие = име
  const heading = document.createElement("h4");
  heading.textContent = item.name || "Елемент без име";

  // Тип: папка, или тип на файла
  const type = item.folder
    ? "Папка"
    : item.file?.mimeType || "Файл";
  // Ред: тип · размер · дата на промяна
  const details = document.createElement("p");
  details.textContent = `${type} · ${formatOnedriveSize(item.size)} · ${formatMicrosoftDate(item.lastModifiedDateTime)}`;
  onedriveItemDetail.append(heading, details);

  // Изтегляне е възможно само за файл (не за папка)
  document.getElementById("onedrive-download").disabled = !item.file;
  // Изтриване и преименуване - за всичко
  document.getElementById("onedrive-delete").disabled = false;
  document.getElementById("onedrive-rename").disabled = false;
  // Слага текущото име в полето за преименуване
  document.getElementById("onedrive-new-name").value = item.name || "";
}

// Функция: рисува списъка с файлове и папки
function renderOnedriveItems(items) {
  onedriveItemsList.replaceChildren();
  if (!items.length) {
    const empty = document.createElement("li");
    empty.textContent = "Няма намерени елементи.";
    onedriveItemsList.appendChild(empty);
    return;
  }

  items.forEach((item) => {
    // Запомня елемента по id (за бърз достъп при клик)
    onedriveItemsById.set(item.id, item);
    const row = document.createElement("li");
    // Име с представка "Папка:" или "Файл:"
    const name = document.createElement("div");
    name.textContent = `${item.folder ? "Папка:" : "Файл:"} ${item.name || "Елемент без име"}`;
    // Малък ред с допълнителна информация
    const meta = document.createElement("small");
    meta.textContent = item.folder
      ? "Папка"
      : `${formatOnedriveSize(item.size)} · ${formatMicrosoftDate(item.lastModifiedDateTime)}`;

    // Ред с бутони
    const actions = document.createElement("div");
    actions.className = "m365-action-row";
    // Бутон "Избери" за всеки елемент
    actions.append(createMicrosoftButton("Избери", "onedrive-select", { id: item.id, value: item.name || "" }));

    if (item.folder) {
      // Папка: бутон "Отвори" (влиза в нея)
      actions.append(createMicrosoftButton("Отвори", "onedrive-open-folder", { id: item.id, value: item.name || "" }));
    } else if (item.webUrl) {
      // Файл с уеб адрес: връзка "Отвори" към OneDrive в нов раздел
      const openLink = document.createElement("a");
      openLink.className = "btn btn-secondary";
      openLink.href = item.webUrl;
      openLink.target = "_blank";
      openLink.rel = "noopener noreferrer";
      openLink.textContent = "Отвори";
      actions.appendChild(openLink);
    }

    row.append(name, meta, actions);
    onedriveItemsList.appendChild(row);
  });
}

// Функция: зарежда съдържанието на папка (по подразбиране основната "root")
async function loadOnedriveFolder(folderId = "root", folderName = "OneDrive") {
  await runMicrosoftFeature(onedriveStatus, null, async () => {
    // За root не се праща id; за друга папка - itemId
    const result = await requestMicrosoftFeature("/api/microsoft/onedrive/items", {
      query: folderId === "root" ? {} : { itemId: folderId },
    });
    // Запомня текущата папка
    onedriveCurrentFolderId = folderId;
    // Ако не е основната - добавя я в историята (ако не е вече последна)
    if (folderId !== "root") {
      const alreadyInHistory = onedriveFolderHistory.at(-1)?.id === folderId;
      if (!alreadyInHistory) onedriveFolderHistory.push({ id: folderId, name: folderName });
    }
    // "Нагоре" е включен само ако има история
    document.getElementById("onedrive-go-up").disabled = onedriveFolderHistory.length === 0;
    renderOnedriveItems(result.items || []);
    onedriveStatus.textContent = `${folderName}: ${(result.items || []).length} елемента.`;
  });
}

// Функция: зарежда последно използваните файлове
async function loadRecentOnedriveFiles() {
  await runMicrosoftFeature(onedriveStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/onedrive/recent");
    renderOnedriveItems(result.items || []);
    onedriveStatus.textContent = `Последни файлове: ${(result.items || []).length}.`;
  });
}

// Клик в списъка с файлове на OneDrive (един слушател за всички бутони)
onedriveItemsList?.addEventListener("click", (event) => {
  // Най-близкият бутон с действие
  const button = event.target.closest("button[data-action]");
  if (!button) return;

  // "Отвори" папка - влиза в нея
  if (button.dataset.action === "onedrive-open-folder") {
    loadOnedriveFolder(button.dataset.id, button.dataset.value).catch(() => { });
  }

  // "Избери" - показва подробностите за елемента
  if (button.dataset.action === "onedrive-select") {
    const itemId = button.dataset.id;
    // Взима елемента от "речника"
    const item = onedriveItemsById.get(itemId);
    if (item) renderOnedriveDetail(item);
  }
});

// Бутон "Прегледай OneDrive" - връща към основната папка
document.getElementById("onedrive-list-root")?.addEventListener("click", () => {
  // Изчиства историята на посетените папки
  onedriveFolderHistory = [];
  // Изключва бутона "Нагоре"
  document.getElementById("onedrive-go-up").disabled = true;
  loadOnedriveFolder("root", "OneDrive").catch(() => { });
});

// Бутон "Последни файлове"
document.getElementById("onedrive-list-recent")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, loadRecentOnedriveFiles));

// Бутон "Нагоре"
document.getElementById("onedrive-go-up")?.addEventListener("click", () => {
  // Маха текущата папка от историята
  onedriveFolderHistory.pop();
  // Родителят е последната останала (at(-1) = последният елемент)
  const parent = onedriveFolderHistory.at(-1);
  // Ако няма родител - връща към основната папка
  loadOnedriveFolder(parent?.id || "root", parent?.name || "OneDrive").catch(() => { });
});

// Бутон "Търси" във OneDrive
document.getElementById("onedrive-search")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    const query = document.getElementById("onedrive-search-query").value.trim();
    if (!query) throw new Error("Въведи текст за търсене във OneDrive.");
    const result = await requestMicrosoftFeature("/api/microsoft/onedrive/search", {
      query: { q: query },
    });
    renderOnedriveItems(result.items || []);
    onedriveStatus.textContent = `Намерени елементи: ${(result.items || []).length}.`;
  }));

// Бутон "Създай папка"
document.getElementById("onedrive-create-folder")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    const name = document.getElementById("onedrive-folder-name").value.trim();
    if (!name) throw new Error("Въведи име на папката.");
    // Създава папката в текущата папка
    await requestMicrosoftFeature("/api/microsoft/onedrive/folders", {
      method: "POST",
      body: { parentItemId: onedriveCurrentFolderId, name },
    });
    document.getElementById("onedrive-folder-name").value = "";
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = `Папката „${name}“ е създадена.`;
  }));

// Бутон "Създай файл" (текстов)
document.getElementById("onedrive-create-text-file")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    const name = document.getElementById("onedrive-text-name").value.trim();
    const content = document.getElementById("onedrive-text-content").value;
    if (!name) throw new Error("Въведи име на файла.");
    // PUT = "запиши/замени"
    await requestMicrosoftFeature("/api/microsoft/onedrive/files/text", {
      method: "PUT",
      body: { parentItemId: onedriveCurrentFolderId, name, content },
    });
    document.getElementById("onedrive-text-name").value = "";
    document.getElementById("onedrive-text-content").value = "";
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = `Файлът „${name}“ е създаден.`;
  }));

// Бутон "Качи" - качва голям файл на части
document.getElementById("onedrive-upload")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    const file = document.getElementById("onedrive-upload-file").files[0];
    if (!file) throw new Error("Избери файл за качване.");

    // Първо иска от Microsoft "сесия за качване" (специален адрес)
    const session = await requestMicrosoftFeature("/api/microsoft/onedrive/upload/session", {
      method: "POST",
      body: { parentItemId: onedriveCurrentFolderId, name: file.name, size: file.size },
    });

    const uploadUrl = session.uploadUrl;
    if (!uploadUrl) throw new Error("Microsoft не върна адрес за качване на файла.");

    // Размер на една част: 5 MB
    const chunkSize = 5 * 1024 * 1024;
    // Качва файла част по част
    for (let start = 0; start < file.size; start += chunkSize) {
      // Краят на частта (не повече от размера на файла)
      const end = Math.min(start + chunkSize, file.size);
      // Изрязва частта
      const chunk = file.slice(start, end);
      const response = await fetch(uploadUrl, {
        method: "PUT",
        headers: {
          // Казва на Microsoft коя част изпращаме (от байт ... до байт ... от общо ...)
          "Content-Range": `bytes ${start}-${end - 1}/${file.size}`,
        },
        body: chunk,
      });
      // При грешка - прекъсва
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(errorText || `Грешка при качване на част от файла (${response.status}).`);
      }
      // Показва процент напредък
      onedriveStatus.textContent = `Качване: ${Math.round((end / file.size) * 100)}%.`;
    }
    // Изчиства полето за файл
    const uploadInput = document.getElementById("onedrive-upload-file");
    uploadInput.value = "";
    uploadInput.dispatchEvent(new Event("change")); // връща „Няма избран файл“
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = `Файлът „${file.name}“ е качен успешно.`;
  }));

// Бутон "Преименувай"
document.getElementById("onedrive-rename")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    if (!selectedOnedriveItem) throw new Error("Избери елемент за преименуване.");
    const name = document.getElementById("onedrive-new-name").value.trim();
    if (!name) throw new Error("Въведи ново име.");
    await requestMicrosoftFeature("/api/microsoft/onedrive/item", {
      method: "PATCH",
      body: { itemId: selectedOnedriveItem.id, name },
    });
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = `Елементът е преименуван на „${name}“.`;
  }));

// Бутон "Изтегли"
document.getElementById("onedrive-download")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    // Само файл може да се изтегли
    if (!selectedOnedriveItem?.file) throw new Error("Избери файл за изтегляне.");
    const result = await requestMicrosoftFeature("/api/microsoft/onedrive/download", {
      query: { itemId: selectedOnedriveItem.id },
    });
    // Декодира base64 текста в байтове
    const binary = atob(result.contentBytes);
    const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
    // Прави файл в паметта
    const blob = new Blob([bytes], { type: result.contentType || "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    // Невидима връзка за изтегляне
    const link = document.createElement("a");
    link.href = url;
    link.download = selectedOnedriveItem.name || "onedrive-file";
    document.body.appendChild(link);
    link.click();
    // Почиства след себе си
    link.remove();
    URL.revokeObjectURL(url);
    onedriveStatus.textContent = `Изтегляне на „${selectedOnedriveItem.name || "файл"}“.`;
  }));

// Бутон "Изтрий"
document.getElementById("onedrive-delete")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    if (!selectedOnedriveItem) throw new Error("Избери елемент за изтриване.");
    // Потвърждение
    if (!window.confirm(`Изтрий „${selectedOnedriveItem.name || "избрания елемент"}“ от OneDrive?`)) return;
    await requestMicrosoftFeature("/api/microsoft/onedrive/item", {
      method: "DELETE",
      body: { itemId: selectedOnedriveItem.id },
    });
    // Нулира избора и изключва бутоните
    selectedOnedriveItem = null;
    onedriveItemDetail.hidden = true;
    document.getElementById("onedrive-download").disabled = true;
    document.getElementById("onedrive-delete").disabled = true;
    document.getElementById("onedrive-rename").disabled = true;
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = "Елементът е изтрит от OneDrive.";
  }));

// Слага началните стойности на датите/часовете в календара
setDefaultOutlookDateRanges();

// Форма "Създай списък" (To Do)
createMicrosoftListForm?.addEventListener("submit", async (event) => {
  event.preventDefault();

  const currentUser = await currentUserPromise;
  // Името на новия списък
  const name = document
    .getElementById("microsoft-list-name")
    .value.trim();
  const submitButton = createMicrosoftListForm.querySelector(
    'button[type="submit"]',
  );

  if (!currentUser?.id) {
    alert("Профилът няма валиден ID. Излезте и влезте отново.");
    return;
  }
  // Без име - нищо не прави
  if (!name) return;

  // Изключва бутона, докато работи
  submitButton.disabled = true;
  try {
    const result = await postMicrosoftTodo("/api/microsoft/todo/lists", {
      userId: currentUser.id,
      displayName: name,
    });
    // Запомня новия списък като предпочитан
    preferredMicrosoftListId = result.list?.id || "";
    createMicrosoftListForm.reset();
    await loadTasks();
  } catch (error) {
    if (!error.silent) alert(error.message);
  } finally {
    // Включва бутона пак (освен при ограничение)
    submitButton.disabled = Date.now() < microsoftRetryUntil;
  }
});

// Форма "Добави задача" (To Do)
createMicrosoftTaskForm?.addEventListener("submit", async (event) => {
  event.preventDefault();

  const currentUser = await currentUserPromise;
  // Избраният списък
  const listId = microsoftTaskListSelect?.value;
  // Заглавието на задачата
  const title = document
    .getElementById("microsoft-task-title")
    .value.trim();
  const submitButton = createMicrosoftTaskForm.querySelector(
    'button[type="submit"]',
  );

  if (!currentUser?.id) {
    alert("Профилът няма валиден ID. Излезте и влезте отново.");
    return;
  }
  // Трябва да има и списък, и заглавие
  if (!listId || !title) return;

  submitButton.disabled = true;
  try {
    await postMicrosoftTodo("/api/microsoft/todo/tasks", {
      userId: currentUser.id,
      listId,
      title,
    });
    createMicrosoftTaskForm.reset();
    // Запомня избрания списък
    preferredMicrosoftListId = listId;
    await loadTasks();
  } catch (error) {
    if (!error.silent) alert(error.message);
  } finally {
    submitButton.disabled = Date.now() < microsoftRetryUntil;
  }
});

// Връзката "Изход"
const logoutBtn =
  document.getElementById(
    "logout-btn"
  );

// При клик върху "Изход"...
logoutBtn?.addEventListener(
  "click",
  (event) => {

    event.preventDefault();

    // ...изтрива записания потребител от браузъра...
    localStorage.removeItem("edunexUser");
    // ...и връща към страницата за вход
    window.location.assign("auth.html#login");

  }
);

// Бутон "Изтрий акаунта и данните"
document.getElementById("delete-account-btn")?.addEventListener("click", async () => {
  // Пита за потвърждение; при "Отказ" спира
  if (!confirm("Изтриването ще премахне акаунта и всички негови запазени данни. Продължавате ли?")) {
    return;
  }

  try {
    const currentUser = await currentUserPromise;
    if (!currentUser?.id) {
      throw new Error("Профилът няма валиден ID. Излезте и влезте отново, след което опитайте пак.");
    }

    // DELETE = "изтрий" - праща заявка за изтриване на акаунта
    const response = await fetch(`${apiBase}/api/auth/account`, {
      method: "DELETE",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ userId: currentUser.id }),
    });
    const result = await response.json();
    if (!response.ok) {
      throw new Error(result.error || "Неуспешно изтриване на акаунта.");
    }
    // След успех - изтрива локалните данни и води към регистрация
    localStorage.removeItem("edunexUser");
    window.location.assign("auth.html#register");
  } catch (error) {
    alert(error.message);
  }
});

// Бутон "Свържи или обнови Microsoft акаунт"
connectMicrosoftBtn?.addEventListener("click", async () => {
  const currentUser = await currentUserPromise;
  if (!currentUser) return;

  // Microsoft имейлът на потребителя (от различни възможни места в данните)
  const microsoftEmail =
    currentUser.email?.microsoft || currentUser.microsoftEmail;
  // Без имейл - не може да продължи
  if (!microsoftEmail) {
    alert("Не е намерен Microsoft имейлът за този потребител.");
    return;
  }

  // Пренасочва браузъра към страницата на сървъра, която започва влизането в Microsoft
  window.location.href =
    `${apiBase}/auth/microsoft/login?email=${encodeURIComponent(
      microsoftEmail,
    )}`;
});