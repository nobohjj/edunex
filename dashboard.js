const localBackend = ["localhost", "127.0.0.1"].includes(
  window.location.hostname,
);
const apiBase = "https://edunex-api.drilskib.workers.dev";
const storedUser = JSON.parse(localStorage.getItem("edunexUser") || "null");
const connectMicrosoftBtn = document.getElementById("connect-microsoft-btn");
const microsoftConnectControls = document.getElementById(
  "microsoft-connect-controls",
);
const microsoftTodoControls = document.getElementById(
  "microsoft-todo-controls",
);
const microsoftTaskListSelect = document.getElementById(
  "microsoft-task-list",
);
const createMicrosoftListForm = document.getElementById(
  "create-microsoft-list-form",
);
const createMicrosoftTaskForm = document.getElementById(
  "create-microsoft-task-form",
);
const excel365Status = document.getElementById("excel365-status");
const excelFilesList = document.getElementById("excel-files-list");
const excelWorkbookSelect = document.getElementById("excel-workbook-select");
const excelWorksheetSelect = document.getElementById("excel-worksheet-select");
const excelDataOutput = document.getElementById("excel-data-output");
const excelSearchResults = document.getElementById("excel-search-results");
let excelWorksheetsLoadedForWorkbook = "";
const outlookMailStatus = document.getElementById("outlook-mail-status");
const outlookMessagesList = document.getElementById("outlook-messages-list");
const outlookMessageDetail = document.getElementById("outlook-message-detail");
const outlookCalendarStatus = document.getElementById("outlook-calendar-status");
const outlookCalendarSelect = document.getElementById("outlook-calendar-select");
const outlookEventsList = document.getElementById("outlook-events-list");
const outlookEventDetail = document.getElementById("outlook-event-detail");
const outlookCalendarGroups = document.getElementById("outlook-calendar-groups");
let selectedOutlookDraftId = "";
let selectedCalendarEventId = "";
let onedriveCurrentFolderId = "root";
let onedriveFolderHistory = [];
let selectedOnedriveItem = null;
const onedriveItemsById = new Map();
let selectedCalendarEventCalendarId = "";
const teamsStatus = document.getElementById("teams-status");
const teamsTeamSelect = document.getElementById("teams-team-select");
const teamsChannelSelect = document.getElementById("teams-channel-select");
const teamsChatSelect = document.getElementById("teams-chat-select");
const teamsChannelsList = document.getElementById("teams-channels-list");
const teamsChatsList = document.getElementById("teams-chats-list");
const teamsChannelMessagesList = document.getElementById("teams-channel-messages-list");
const teamsChatMessagesList = document.getElementById("teams-chat-messages-list");
const microsoftConnectStatus = document.createElement("p");
microsoftConnectStatus.id = "microsoft-connect-status";
if (microsoftConnectControls) {
  microsoftConnectControls.prepend(microsoftConnectStatus);
}

const microsoftThrottleCountdown = document.getElementById(
  "microsoft-throttle-countdown",
);
const microsoftRetryUntilKey = "edunexMicrosoftTodoRetryUntil";
const microsoftTodoSubmitButtons = [
  createMicrosoftListForm?.querySelector('button[type="submit"]'),
  createMicrosoftTaskForm?.querySelector('button[type="submit"]'),
].filter(Boolean);
const microsoftTodoTaskCheckboxes = new Set();
const microsoftTodoClearButtons = new Set();
const microsoftTodoPendingClears = new Set();
const microsoftTodoPendingTaskUpdates = new Set();
const taskRefreshInterval = 30_000;
let taskLoadInProgress = false;
let taskReloadPending = false;
let preferredMicrosoftListId = "";
let microsoftRetryUntil = 0;
let microsoftRetryTimer = null;
const currentUserPromise = localBackend
  ? fetch("/api/auth/session")
    .then(async (response) => {
      if (!response.ok) return null;
      const session = await response.json();
      return session.authenticated ? session.user : null;
    })
    .catch(() => null)
  : Promise.resolve(storedUser);

function updateMicrosoftThrottleCountdown() {
  const remainingSeconds = Math.ceil(
    (microsoftRetryUntil - Date.now()) / 1000,
  );

  if (remainingSeconds <= 0) {
    microsoftRetryUntil = 0;
    sessionStorage.removeItem(microsoftRetryUntilKey);
    if (microsoftRetryTimer !== null) {
      window.clearInterval(microsoftRetryTimer);
      microsoftRetryTimer = null;
    }
    if (microsoftThrottleCountdown) {
      microsoftThrottleCountdown.hidden = true;
      microsoftThrottleCountdown.textContent = "";
    }
    microsoftTodoSubmitButtons.forEach((button) => {
      button.disabled = false;
    });
    microsoftTodoTaskCheckboxes.forEach((checkbox) => {
      checkbox.disabled = microsoftTodoPendingTaskUpdates.has(checkbox);
    });
    microsoftTodoClearButtons.forEach((button) => {
      button.disabled = microsoftTodoPendingClears.has(button);
    });
    refreshTasks();
    return;
  }

  if (microsoftThrottleCountdown) {
    microsoftThrottleCountdown.textContent =
      `Microsoft 365 е временно ограничен. Опитай отново след ${remainingSeconds} сек.`;
    microsoftThrottleCountdown.hidden = false;
  }
  microsoftTodoSubmitButtons.forEach((button) => {
    button.disabled = true;
  });
  microsoftTodoTaskCheckboxes.forEach((checkbox) => {
    checkbox.disabled = true;
  });
  microsoftTodoClearButtons.forEach((button) => {
    button.disabled = true;
  });
}

function startMicrosoftThrottleCountdown(seconds) {
  const duration = Math.max(1, Math.ceil(seconds));
  microsoftRetryUntil = Date.now() + duration * 1000;
  sessionStorage.setItem(microsoftRetryUntilKey, String(microsoftRetryUntil));
  updateMicrosoftThrottleCountdown();

  if (microsoftRetryTimer !== null) {
    window.clearInterval(microsoftRetryTimer);
  }
  microsoftRetryTimer = window.setInterval(
    updateMicrosoftThrottleCountdown,
    1000,
  );
}

function restoreMicrosoftThrottleCountdown() {
  const savedRetryUntil = Number(
    sessionStorage.getItem(microsoftRetryUntilKey),
  );
  if (Number.isFinite(savedRetryUntil) && savedRetryUntil > Date.now()) {
    microsoftRetryUntil = savedRetryUntil;
    updateMicrosoftThrottleCountdown();
    microsoftRetryTimer = window.setInterval(
      updateMicrosoftThrottleCountdown,
      1000,
    );
  } else {
    sessionStorage.removeItem(microsoftRetryUntilKey);
  }
}

function startCountdownFromThrottleResponse(response, result, errorMessage) {
  const isThrottled =
    response.status === 429 ||
    errorMessage.includes("The app or user has been throttled.") ||
    (typeof result.retryAfterSeconds === "number" &&
      Number.isFinite(result.retryAfterSeconds));

  if (!isThrottled) return false;

  const retryAfterSeconds = Number(result.retryAfterSeconds);
  startMicrosoftThrottleCountdown(
    Number.isFinite(retryAfterSeconds) && retryAfterSeconds > 0
      ? retryAfterSeconds
      : 30,
  );
  if (microsoftThrottleCountdown) {
    microsoftThrottleCountdown.textContent =
      `Microsoft 365 е временно ограничен. Опитай отново след ${Math.max(
        1,
        Math.ceil(retryAfterSeconds || 30),
      )} сек.`;
  }
  return true;
}

restoreMicrosoftThrottleCountdown();

currentUserPromise.then((user) => {
  if (!user) {
    window.location.replace("auth.html#register");
    return;
  }

  document.getElementById("profile-name").textContent = user.name || "";
  document.getElementById("profile-role").textContent = user.role || "";
  if (user.name) {
    document.querySelector(".profile-avatar").textContent =
      user.name.trim().charAt(0).toUpperCase();
  }
});

async function refreshMicrosoftConnectionStatus() {
  const currentUser = await currentUserPromise;
  if (!currentUser?.id) return;

  try {
    const params = new URLSearchParams({ userId: currentUser.id });
    const response = await fetch(`${apiBase}/api/microsoft/status?${params.toString()}`);
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || "Неуспешна проверка на Microsoft връзката.");

    microsoftConnectStatus.textContent = result.connected
      ? `Microsoft акаунт свързан: ${result.microsoftEmail || "Свързан"}`
      : "Microsoft акаунт не е свързан.";
  } catch (error) {
    microsoftConnectStatus.textContent = error.message;
  }

  if (microsoftConnectControls) microsoftConnectControls.hidden = false;
}

refreshMicrosoftConnectionStatus();

currentUserPromise.then((user) => {
  if (user) {
    refreshTasks();
    window.setInterval(() => {
      if (!document.hidden) {
        refreshTasks();
      }
    }, taskRefreshInterval);
  }
});

async function refreshHomeMetrics() {
  const setCount = (id, count) => {
    const element = document.getElementById(id);
    if (element) element.textContent = String(count);
  };

  const currentUser = await currentUserPromise;
  if (!currentUser?.id) {
    ["home-documents-count", "home-tasks-count", "home-events-count", "home-messages-count"]
      .forEach((id) => setCount(id, "—"));
    return;
  }

  const userId = encodeURIComponent(currentUser.id);

  Promise.allSettled([
    fetch(`${apiBase}/api/microsoft/excel/files?userId=${userId}`).then((response) => response.json()),
    fetch(`${apiBase}/api/microsoft/todo/lists?userId=${userId}`).then((response) => response.json()),
    fetch(`${apiBase}/api/microsoft/calendar/events?${new URLSearchParams({
      userId: currentUser.id,
      startDateTime: new Date().toISOString(),
      endDateTime: new Date(Date.now() + 30 * 24 * 60 * 60 * 1000).toISOString(),
    })}`).then((response) => response.json()),
    fetch(`${apiBase}/api/microsoft/outlook/messages?userId=${userId}`).then((response) => response.json()),
  ]).then(async ([documentsResult, listsResult, eventsResult, messagesResult]) => {
    if (documentsResult.status === "fulfilled") {
      setCount("home-documents-count", (documentsResult.value.files || []).length);
    } else {
      setCount("home-documents-count", "—");
    }

    if (listsResult.status === "fulfilled" && Array.isArray(listsResult.value.lists)) {
      const taskResults = await Promise.allSettled(
        listsResult.value.lists.map((list) =>
          fetch(`${apiBase}/api/microsoft/todo/tasks?userId=${userId}&listId=${encodeURIComponent(list.id)}`)
            .then((response) => response.json())
        ),
      );
      const incompleteTasks = taskResults.reduce((total, result) =>
        result.status === "fulfilled"
          ? total + (result.value.tasks || []).filter((task) => task.status !== "completed").length
          : total,
        0);
      setCount("home-tasks-count", incompleteTasks);
    } else {
      setCount("home-tasks-count", "—");
    }

    setCount(
      "home-events-count",
      eventsResult.status === "fulfilled" ? (eventsResult.value.events || []).length : "—",
    );

    setCount(
      "home-messages-count",
      messagesResult.status === "fulfilled"
        ? (messagesResult.value.messages || []).filter((message) => message.isRead === false).length
        : "—",
    );
  });
}

refreshHomeMetrics();

function refreshTasks() {
  loadTasks().catch((error) => {
    if (error.silent) return;

    const taskList = document.getElementById("my-tasks");
    if (!taskList) return;

    const message = document.createElement("li");
    message.textContent = error.message;
    taskList.replaceChildren(message);
  });
}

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

document.querySelectorAll(".dashboard-nav-item").forEach((button) => {

  button.addEventListener("click", () => {

    const sectionName = button.dataset.section;

    if (!sectionName) {
      return;
    }

    document
      .querySelectorAll(".dashboard-nav-item")
      .forEach((item) => item.classList.remove("active"));

    button.classList.add("active");

    Object.values(sections).forEach((section) => {
      if (section) {
        section.hidden = true;
      }
    });

    const selectedSection = sections[sectionName];

    if (selectedSection) {
      selectedSection.hidden = false;
    }

    if (sectionName === "documents") {
      document.getElementById("excel-list-workbooks")?.click();
    }
    if (sectionName === "communication") {
      loadOutlookMessages().catch(() => { });
      loadMicrosoftTeams().catch(() => { });
    }
    if (sectionName === "calendar") {
      loadOutlookCalendarData().catch(() => { });
    }
    if (sectionName === "files") {
      loadOnedriveFolder("root", "OneDrive").catch(() => { });
    }

  });

});

const workspaceToggle =
  document.getElementById("workspace-toggle");

const workspaceSubmenu =
  document.getElementById("workspace-submenu");

const workspaceArrow =
  document.getElementById("workspace-arrow");

workspaceToggle?.addEventListener("click", () => {

  workspaceSubmenu.hidden =
    !workspaceSubmenu.hidden;

  workspaceArrow.textContent =
    workspaceSubmenu.hidden ? "▶" : "▼";

});

const difyForm =
  document.getElementById("dify-form");

const difyInput =
  document.getElementById("dify-input");

const difyMessages =
  document.getElementById("dify-messages");

if (difyForm) {

  difyForm.addEventListener(
    "submit",
    async (event) => {

      event.preventDefault();

      const message =
        difyInput.value.trim();

      if (!message) {
        return;
      }

      addMessage(
        message,
        "user-message"
      );

      difyInput.value = "";

      try {

        const currentUser = await currentUserPromise;
        if (!currentUser?.id) {
          throw new Error("Влезте отново, за да използвате AI асистента.");
        }

        const response =
          await fetch(
            `${apiBase}/api/dify/chat`,
            {
              method: "POST",
              headers: {
                "Content-Type": "application/json"
              },
              body: JSON.stringify({
                message,
                userId: currentUser.id,
              })
            }
          );

        const result =
          await response.json();

        if (!response.ok) {

          throw new Error(
            result.error ||
            "Грешка при връзката с EduNex AI."
          );

        }

        addMessage(
          result.answer ||
          "Няма получен отговор.",
          "assistant-message"
        );

      } catch (error) {

        addMessage(
          error.message,
          "assistant-message error-message"
        );

      }

    }
  );

}

function addMessage(text, className) {

  const message =
    document.createElement("div");

  message.className =
    `agent-message ${className}`;

  message.textContent = text;

  difyMessages.appendChild(message);

  difyMessages.scrollTop =
    difyMessages.scrollHeight;

}

document
  .querySelectorAll("[data-create-task]")
  .forEach((createTaskBtn) => {
    createTaskBtn.addEventListener("click", async () => {
      const currentUser = await currentUserPromise;
      if (!currentUser) return;

      const title = prompt(
        "Въведете име на задачата:"
      );

      if (!title) {
        return;
      }

      try {

        const currentUser = await currentUserPromise;
        const response = await fetch(`${apiBase}/api/tasks?userId=${encodeURIComponent(currentUser.id)}`, {
          method: "POST",
          headers: {
            "Content-Type": "application/json"
          },
          body: JSON.stringify({
            title,
            userId: currentUser.id
          })
        });
        const result =
          await response.json();

        if (!response.ok) {
          throw new Error(result.error || "Грешка при създаване на задачата.");
        }

        await loadTasks();
        alert("Задачата е създадена.");
      } catch (error) {
        alert(error.message);
      }
    });
  });

async function loadTasks() {
  const taskList =
    document.getElementById("my-tasks");

  if (!taskList) return;
  if (Date.now() < microsoftRetryUntil) return;
  if (taskLoadInProgress) {
    taskReloadPending = true;
    return;
  }

  const currentUser =
    await currentUserPromise;

  if (!currentUser) return;

  taskLoadInProgress = true;
  try {
    const userId = encodeURIComponent(currentUser.id);
    const listsResponse = await fetch(
      `${apiBase}/api/microsoft/todo/lists?userId=${userId}`,
    );
    const listsResult = await listsResponse.json();

    if (!listsResponse.ok) {
      const errorMessage =
        typeof listsResult.error === "string"
          ? listsResult.error
          : "Неуспешно зареждане на To Do списъците.";
      if (
        startCountdownFromThrottleResponse(
          listsResponse,
          listsResult,
          errorMessage,
        )
      ) {
        const error = new Error(errorMessage);
        error.silent = true;
        throw error;
      }

      if (
        listsResponse.status === 404 &&
        listsResult.error === "Няма свързан Microsoft акаунт."
      ) {
        if (microsoftConnectControls) microsoftConnectControls.hidden = false;
        if (microsoftTodoControls) microsoftTodoControls.hidden = true;
        const message = document.createElement("li");
        message.textContent = listsResult.error;
        taskList.replaceChildren(message);
        return;
      }

      throw new Error(
        listsResult.error || "Неуспешно зареждане на To Do списъците.",
      );
    }

    if (microsoftConnectControls) microsoftConnectControls.hidden = false;
    if (microsoftTodoControls) microsoftTodoControls.hidden = false;

    const lists = Array.isArray(listsResult.lists) ? listsResult.lists : [];
    updateMicrosoftTaskListSelect(lists);
    const listsWithTasks = await Promise.all(
      lists.map(async (list) => {
        const tasksResponse = await fetch(
          `${apiBase}/api/microsoft/todo/tasks?userId=${userId}&listId=${encodeURIComponent(list.id)}`,
        );
        const tasksResult = await tasksResponse.json();

        if (!tasksResponse.ok) {
          const errorMessage =
            typeof tasksResult.error === "string"
              ? tasksResult.error
              : "Неуспешно зареждане на Microsoft To Do задачите.";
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

          throw new Error(
            errorMessage,
          );
        }

        return {
          list,
          tasks: Array.isArray(tasksResult.tasks) ? tasksResult.tasks : [],
        };
      }),
    );

    const content = document.createDocumentFragment();
    if (listsWithTasks.length === 0) {
      const empty = document.createElement("li");
      empty.textContent = "Няма списъци в Microsoft To Do.";
      content.appendChild(empty);
    }

    microsoftTodoTaskCheckboxes.clear();
    microsoftTodoClearButtons.clear();
    listsWithTasks.forEach(({ list, tasks }) => {
      const listItem = document.createElement("li");
      const completedTasks = tasks.filter(
        (task) => task.status === "completed" && task.id,
      );
      const listHeading = document.createElement("div");
      const listName = document.createElement("strong");
      listHeading.className = "todo-list-heading";
      listName.textContent = list.displayName || "Списък без име";
      listHeading.appendChild(listName);

      if (completedTasks.length > 0) {
        const clearButton = document.createElement("button");
        clearButton.className = "todo-clear-completed";
        clearButton.type = "button";
        clearButton.textContent =
          `Изчисти изпълнените (${completedTasks.length})`;
        clearButton.disabled = Date.now() < microsoftRetryUntil;
        microsoftTodoClearButtons.add(clearButton);
        clearButton.addEventListener("click", async () => {
          const confirmed = window.confirm(
            `Това ще изтрие окончателно ${completedTasks.length} изпълнени задачи от списък "${list.displayName || "Списък без име"}" в Microsoft To Do. Продължаване?`,
          );
          if (!confirmed) return;

          clearButton.disabled = true;
          microsoftTodoPendingClears.add(clearButton);
          try {
            const currentUser = await currentUserPromise;
            if (!currentUser?.id) {
              throw new Error("Профилът няма валиден ID.");
            }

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
            if (!error.silent) alert(error.message);
          } finally {
            microsoftTodoPendingClears.delete(clearButton);
            refreshTasks();
          }
        });
        listHeading.appendChild(clearButton);
      }

      listItem.appendChild(listHeading);

      const taskItems = document.createElement("ul");
      if (tasks.length === 0) {
        const empty = document.createElement("li");
        empty.textContent = "Няма задачи в този списък.";
        taskItems.appendChild(empty);
      } else {
        tasks.forEach((task) => {
          const taskItem = document.createElement("li");
          const title =
            typeof task.title === "string" && task.title.trim()
              ? task.title
              : "Задача без име";
          const taskLabel = document.createElement("label");
          const taskCheckbox = document.createElement("input");
          const taskTitle = document.createElement("span");
          const isCompleted = task.status === "completed";

          taskLabel.className = "todo-task-row";
          taskLabel.classList.toggle("is-completed", isCompleted);
          taskCheckbox.type = "checkbox";
          taskCheckbox.checked = isCompleted;
          taskCheckbox.disabled = Date.now() < microsoftRetryUntil;
          taskTitle.textContent = title;
          taskLabel.append(taskCheckbox, taskTitle);
          taskItem.appendChild(taskLabel);
          microsoftTodoTaskCheckboxes.add(taskCheckbox);

          taskCheckbox.addEventListener("change", async () => {
            const previousStatus = task.status;
            const nextStatus = taskCheckbox.checked
              ? "completed"
              : "notStarted";
            taskCheckbox.disabled = true;
            microsoftTodoPendingTaskUpdates.add(taskCheckbox);

            try {
              const currentUser = await currentUserPromise;
              if (!currentUser?.id) {
                throw new Error("Профилът няма валиден ID.");
              }

              await postMicrosoftTodo("/api/microsoft/todo/tasks/status", {
                userId: currentUser.id,
                listId: list.id,
                taskId: task.id,
                status: nextStatus,
              });
              task.status = nextStatus;
              taskLabel.classList.toggle(
                "is-completed",
                nextStatus === "completed",
              );
            } catch (error) {
              taskCheckbox.checked = previousStatus === "completed";
              if (!error.silent) alert(error.message);
            } finally {
              microsoftTodoPendingTaskUpdates.delete(taskCheckbox);
              taskCheckbox.disabled = Date.now() < microsoftRetryUntil;
            }
          });

          taskItems.appendChild(taskItem);
        });
      }

      listItem.appendChild(taskItems);
      content.appendChild(listItem);
    });

    taskList.replaceChildren(content);
  } finally {
    taskLoadInProgress = false;
    if (taskReloadPending) {
      taskReloadPending = false;
      await loadTasks();
    }
  }
}

function updateMicrosoftTaskListSelect(lists) {
  if (!microsoftTaskListSelect) return;

  const selectedListId =
    preferredMicrosoftListId || microsoftTaskListSelect.value;
  microsoftTaskListSelect.replaceChildren(
    new Option(
      lists.length ? "Избери списък" : "Създай списък, за да добавиш задача",
      "",
    ),
    ...lists.map((list) => new Option(list.displayName, list.id)),
  );

  if (lists.some((list) => list.id === selectedListId)) {
    microsoftTaskListSelect.value = selectedListId;
  } else if (lists.length) {
    microsoftTaskListSelect.value = lists[0].id;
  }

  microsoftTaskListSelect.disabled = lists.length === 0;
  preferredMicrosoftListId = microsoftTaskListSelect.value;
}

async function postMicrosoftTodo(endpoint, body) {
  const response = await fetch(`${apiBase}${endpoint}`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
    },
    body: JSON.stringify(body),
  });
  const result = await response.json();

  if (!response.ok) {
    const errorMessage =
      typeof result.error === "string"
        ? result.error
        : result.error?.message || "Неуспешна заявка към Microsoft To Do.";

    if (startCountdownFromThrottleResponse(response, result, errorMessage)) {
      const error = new Error(errorMessage);
      error.silent = true;
      throw error;
    }

    throw new Error(errorMessage);
  }

  return result;
}

function updateExcelActionAvailability() {
  const hasWorkbook = Boolean(excelWorkbookSelect?.value);
  const worksheetsLoaded =
    hasWorkbook &&
    excelWorksheetsLoadedForWorkbook === excelWorkbookSelect.value;
  const hasWorksheet = worksheetsLoaded && Boolean(excelWorksheetSelect?.value);

  const listWorksheetsButton = document.getElementById(
    "excel-list-worksheets",
  );
  const createWorksheetButton = document.querySelector(
    "#excel-create-worksheet-form button[type='submit']",
  );
  if (listWorksheetsButton) listWorksheetsButton.disabled = !hasWorkbook;
  if (excelWorksheetSelect) excelWorksheetSelect.disabled = !worksheetsLoaded;
  if (createWorksheetButton) createWorksheetButton.disabled = !hasWorkbook;

  [
    "excel-read-data",
    "excel-write-data",
    "excel-clear-data",
    "excel-search-data",
  ].forEach((id) => {
    const button = document.getElementById(id);
    if (button) button.disabled = !hasWorksheet;
  });
}

function getSelectedExcelTarget() {
  const workbookId = excelWorkbookSelect?.value;
  const worksheetId = excelWorksheetSelect?.value;
  if (!workbookId || !worksheetId) {
    throw new Error("Първо избери работна книга и работен лист.");
  }

  return { workbookId, worksheetId };
}

async function requestExcel(endpoint, { method = "GET", query, body } = {}) {
  if (Date.now() < microsoftRetryUntil) {
    throw new Error("Изчакай да изтече таймерът за ограничение на Microsoft 365.");
  }

  const currentUser = await currentUserPromise;
  if (!currentUser?.id) {
    throw new Error("Профилът няма валиден ID. Влез отново.");
  }

  const params = new URLSearchParams({
    userId: currentUser.id,
    ...(query || {}),
  });
  const response = await fetch(
    `${apiBase}/api/microsoft/excel/${endpoint}?${params.toString()}`,
    {
      method,
      headers: body
        ? { "Content-Type": "application/json" }
        : undefined,
      body: body
        ? JSON.stringify({ ...body, userId: currentUser.id })
        : undefined,
    },
  );
  const result = await response.json();

  if (!response.ok) {
    const message =
      typeof result.error === "string"
        ? result.error
        : "Грешка при заявката към Microsoft Excel 365.";
    if (
      startCountdownFromThrottleResponse(response, result, message)
    ) {
      const error = new Error(message);
      error.silent = true;
      throw error;
    }
    throw new Error(message);
  }

  return result;
}

async function runExcelAction(button, action) {
  const wasDisabled = button?.disabled;
  if (button) button.disabled = true;
  if (excel365Status) excel365Status.textContent = "Обработва се заявката...";

  try {
    await action();
  } catch (error) {
    if (!error.silent && excel365Status) {
      excel365Status.textContent = error.message;
    }
  } finally {
    if (button) button.disabled = wasDisabled;
    updateExcelActionAvailability();
  }
}

async function loadExcelWorksheets(workbookId = excelWorkbookSelect?.value) {
  if (!workbookId) return;

  excelWorksheetsLoadedForWorkbook = "";
  excelWorksheetSelect.replaceChildren(new Option("Зареждане на листовете...", ""));
  updateExcelActionAvailability();
  if (excel365Status) {
    excel365Status.textContent = "Зареждат се работните листове...";
  }

  try {
    const result = await requestExcel("worksheets", {
      query: { workbookId },
    });
    if (excelWorkbookSelect?.value !== workbookId) return;

    const worksheets = Array.isArray(result.worksheets)
      ? result.worksheets
      : [];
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
    excelWorksheetsLoadedForWorkbook = workbookId;
    if (excel365Status) {
      excel365Status.textContent =
        `Заредени работни листове: ${worksheets.length}.`;
    }
  } catch (error) {
    if (excelWorkbookSelect?.value !== workbookId) return;
    excelWorksheetSelect.replaceChildren(
      new Option("Грешка при зареждане на листовете", ""),
    );
    if (excel365Status) excel365Status.textContent = error.message;
    throw error;
  } finally {
    updateExcelActionAvailability();
  }
}

function renderExcelValues(values, address) {
  if (!excelDataOutput) return;
  excelDataOutput.replaceChildren();

  if (!Array.isArray(values) || values.length === 0) {
    const empty = document.createElement("p");
    empty.textContent = "Избраният диапазон няма данни.";
    excelDataOutput.appendChild(empty);
    return;
  }

  if (address) {
    const caption = document.createElement("p");
    caption.className = "excel-range-caption";
    caption.textContent = `Диапазон: ${address}`;
    excelDataOutput.appendChild(caption);
  }

  const table = document.createElement("table");
  table.className = "excel-data-table";
  const body = document.createElement("tbody");

  values.forEach((row) => {
    const tableRow = document.createElement("tr");
    (Array.isArray(row) ? row : [row]).forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = value === null || value === undefined ? "" : String(value);
      tableRow.appendChild(cell);
    });
    body.appendChild(tableRow);
  });

  table.appendChild(body);
  excelDataOutput.appendChild(table);
}

function parseExcelTabularInput(text) {
  if (!text.length) {
    throw new Error("Въведи данни за запис.");
  }

  const values = text
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .split("\n")
    .filter((line, index, lines) => line.length > 0 || index < lines.length - 1)
    .map((line) =>
      line.split("\t").map((value) => {
        if (/^(true|false)$/i.test(value)) {
          return value.toLowerCase() === "true";
        }
        if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value)) {
          const number = Number(value);
          if (Number.isFinite(number)) return number;
        }
        return value;
      }),
    );

  const cellCount = values.reduce((total, row) => total + row.length, 0);
  if (cellCount === 0 || cellCount > 5000) {
    throw new Error("Въведи между 1 и 5000 клетки за запис.");
  }

  return values;
}

document.getElementById("excel-list-files")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const result = await requestExcel("files");
    const files = Array.isArray(result.files) ? result.files : [];
    excelFilesList.replaceChildren();

    if (files.length === 0) {
      const empty = document.createElement("li");
      empty.textContent = "Не са намерени файлове.";
      excelFilesList.appendChild(empty);
    } else {
      files.forEach((file) => {
        const item = document.createElement("li");
        item.textContent = file.name || "Файл без име";
        excelFilesList.appendChild(item);
      });
    }

    excel365Status.textContent = result.truncated
      ? `Заредени файлове: ${files.length}. Списъкът е ограничен; някои папки или страници не са включени.`
      : `Заредени файлове: ${files.length}.`;
  });
});

document
  .getElementById("excel-list-workbooks")
  ?.addEventListener("click", (event) => {
    runExcelAction(event.currentTarget, async () => {
      const result = await requestExcel("workbooks");
      const workbooks = Array.isArray(result.workbooks)
        ? result.workbooks
        : [];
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

excelWorkbookSelect?.addEventListener("change", () => {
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
  if (excelWorkbookSelect.value) {
    loadExcelWorksheets().catch((error) => {
      if (!error.silent && excel365Status) {
        excel365Status.textContent = error.message;
      }
    });
  }
});

document
  .getElementById("excel-list-worksheets")
  ?.addEventListener("click", (event) => {
    runExcelAction(event.currentTarget, async () => {
      const workbookId = excelWorkbookSelect?.value;
      if (!workbookId) throw new Error("Първо избери работна книга.");
      await loadExcelWorksheets(workbookId);
    });
  });

excelWorksheetSelect?.addEventListener(
  "change",
  updateExcelActionAvailability,
);

document
  .getElementById("excel-create-worksheet-form")
  ?.addEventListener("submit", (event) => {
    event.preventDefault();
    const form = event.currentTarget;
    const button = form.querySelector('button[type="submit"]');

    runExcelAction(button, async () => {
      const workbookId = excelWorkbookSelect?.value;
      const name = document
        .getElementById("excel-new-worksheet-name")
        .value.trim();
      if (!workbookId || !name) {
        throw new Error("Избери работна книга и въведи име на листа.");
      }

      const createdResult = await requestExcel("worksheets", {
        method: "POST",
        body: { workbookId, name },
      });
      document.getElementById("excel-new-worksheet-name").value = "";

      await loadExcelWorksheets(workbookId);
      if (createdResult.worksheet?.id) {
        excelWorksheetSelect.value = createdResult.worksheet.id;
      }
      excel365Status.textContent = `Работният лист „${name}“ е създаден.`;
      updateExcelActionAvailability();
    });
  });

document.getElementById("excel-read-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const target = getSelectedExcelTarget();
    const address = document
      .getElementById("excel-read-address")
      .value.trim();
    const result = await requestExcel("read", {
      method: "POST",
      body: { ...target, address },
    });
    renderExcelValues(result.values, result.address);
    excel365Status.textContent = "Данните от работния лист са заредени.";
  });
});

document.getElementById("excel-write-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const target = getSelectedExcelTarget();
    const address = document
      .getElementById("excel-write-address")
      .value.trim()
      .toUpperCase();
    const input = document.getElementById("excel-write-values").value;
    if (!/^\$?[A-Z]{1,3}\$?\d+$/.test(address)) {
      throw new Error("Въведи валидна начална клетка, например A1.");
    }

    const values = parseExcelTabularInput(input);
    await requestExcel("write", {
      method: "POST",
      body: { ...target, address, values },
    });
    excel365Status.textContent = "Данните са записани в работния лист.";
  });
});

document.getElementById("excel-clear-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const target = getSelectedExcelTarget();
    const address = document
      .getElementById("excel-clear-address")
      .value.trim()
      .toUpperCase();
    if (!/^\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+$/.test(address)) {
      throw new Error("Въведи валиден диапазон, например A1:D20.");
    }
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

document.getElementById("excel-search-data")?.addEventListener("click", (event) => {
  runExcelAction(event.currentTarget, async () => {
    const target = getSelectedExcelTarget();
    const query = document
      .getElementById("excel-search-query")
      .value.trim();
    const address = document
      .getElementById("excel-search-address")
      .value.trim();
    if (!query) throw new Error("Въведи текст за търсене.");

    const result = await requestExcel("search", {
      method: "POST",
      body: { ...target, query, address },
    });
    const matches = Array.isArray(result.matches) ? result.matches : [];
    excelSearchResults.replaceChildren();

    if (matches.length === 0) {
      const empty = document.createElement("li");
      empty.textContent = "Няма намерени съвпадения.";
      excelSearchResults.appendChild(empty);
    } else {
      matches.forEach((match) => {
        const item = document.createElement("li");
        item.textContent =
          `${match.address || `Ред ${match.row}, колона ${match.column}`}: ${match.value}`;
        excelSearchResults.appendChild(item);
      });
    }

    excel365Status.textContent =
      `Намерени съвпадения: ${matches.length}${result.truncated ? " (показани са първите 100)" : ""
      }.`;
  });
});

async function requestMicrosoftFeature(endpoint, { method = "GET", query, body } = {}) {
  if (Date.now() < microsoftRetryUntil) {
    throw new Error("Изчакай да изтече таймерът за ограничение на Microsoft 365.");
  }

  const currentUser = await currentUserPromise;
  if (!currentUser?.id) {
    throw new Error("Профилът няма валиден ID. Влез отново.");
  }

  const params = new URLSearchParams({
    userId: currentUser.id,
    ...(query || {}),
  });
  let response;
  try {
    response = await fetch(`${apiBase}${endpoint}?${params.toString()}`, {
      method,
      headers: body ? { "Content-Type": "application/json" } : undefined,
      body: body
        ? JSON.stringify({ ...body, userId: currentUser.id })
        : undefined,
    });
  } catch (error) {
    if (endpoint.startsWith("/api/microsoft/onedrive/")) {
      throw new Error("Неуспешна връзка с OneDrive API. Проверете интернет връзката, деплоймента на worker-а и CORS настройките.");
    }
    throw error;
  }

  let result;
  try {
    result = await response.json();
  } catch {
    throw new Error(endpoint.startsWith("/api/microsoft/onedrive/")
      ? "Worker-ът не върна валиден OneDrive отговор. Може route-ът да не е деплоен."
      : "Worker-ът не върна валиден JSON отговор.");
  }

  if (!response.ok) {
    const message =
      typeof result.error === "string"
        ? result.error
        : "Неуспешна заявка към Microsoft 365.";
    if (startCountdownFromThrottleResponse(response, result, message)) {
      const error = new Error(message);
      error.silent = true;
      throw error;
    }
    const detail = [
      result.graphCode ? `Код: ${result.graphCode}` : "",
      result.graphStatus ? `HTTP ${result.graphStatus}` : "",
      result.requestId ? `Request ID: ${result.requestId}` : "",
    ].filter(Boolean);
    const error = new Error(detail.length ? `${message} (${detail.join(", ")})` : message);
    error.code = result.code || "";
    error.httpStatus = response.status;
    throw error;
  }

  return result;
}

async function runMicrosoftFeature(statusElement, button, action) {
  const wasDisabled = button?.disabled;
  if (button) button.disabled = true;
  if (statusElement) statusElement.textContent = "Обработва се заявката...";
  try {
    await action();
  } catch (error) {
    if (!error.silent && statusElement) {
      const licenseError = /Invoked API requires a valid license|No valid license found/i.test(error.message);
      statusElement.textContent = statusElement === teamsStatus && licenseError
        ? "Нужен е работен / училищен акаунт."
        : error.message;
      if (error.code === "MICROSOFT_REAUTH_REQUIRED") {
        const reconnect = document.createElement("button");
        reconnect.type = "button";
        reconnect.className = "btn btn-secondary";
        reconnect.textContent = "Свържи Microsoft акаунта отново";
        reconnect.addEventListener("click", () => {
          connectMicrosoftBtn?.click();
        }, { once: true });
        statusElement.append(document.createTextNode(" "), reconnect);
      }
    }
  } finally {
    if (button) button.disabled = wasDisabled;
  }
}

function createMicrosoftButton(label, action, attributes = {}) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = attributes.className || "btn btn-secondary";
  button.textContent = label;
  button.dataset.action = action;
  if (attributes.id) button.dataset.id = attributes.id;
  if (attributes.value) button.dataset.value = attributes.value;
  return button;
}

function getMicrosoftDateTime(value) {
  if (!value) return "";
  const dateTime = typeof value === "object" ? value.dateTime : value;
  return typeof dateTime === "string" &&
    !/(?:Z|[+-]\d{2}:\d{2})$/i.test(dateTime)
    ? `${dateTime}Z`
    : dateTime;
}

function formatMicrosoftDate(value) {
  if (!value) return "";
  const date = new Date(getMicrosoftDateTime(value));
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

function getLocalDateTimeValue(date) {
  const localDate = new Date(date.getTime() - date.getTimezoneOffset() * 60000);
  return localDate.toISOString().slice(0, 16);
}

function populateOutlookEventTimeSelects() {
  [
    "outlook-event-start-time",
    "outlook-event-end-time",
    "outlook-events-start-time",
    "outlook-events-end-time",
  ].forEach((id) => {
    const select = document.getElementById(id);
    if (!select) return;
    for (let hour = 0; hour < 24; hour += 1) {
      for (const minute of [0, 15, 30, 45]) {
        const value = `${String(hour).padStart(2, "0")}:${String(minute).padStart(2, "0")}`;
        select.add(new Option(value, value));
      }
    }
  });
}

function setOutlookEventDateTime(dateId, timeId, date) {
  const value = getLocalDateTimeValue(date);
  document.getElementById(dateId).value = value.slice(0, 10);

  const [hour, minute] = value.slice(11, 16).split(":").map(Number);
  const roundedMinutes = Math.round(minute / 15) * 15;
  const roundedHour = roundedMinutes === 60 ? (hour + 1) % 24 : hour;
  const normalizedMinutes = roundedMinutes === 60 ? 0 : roundedMinutes;
  document.getElementById(timeId).value =
    `${String(roundedHour).padStart(2, "0")}:${String(normalizedMinutes).padStart(2, "0")}`;
}

function getOutlookEventDateTime(dateId, timeId) {
  const date = document.getElementById(dateId).value;
  const time = document.getElementById(timeId).value;
  return date && time ? new Date(`${date}T${time}:00`) : null;
}

function getOutlookCalendarRange() {
  const start = getOutlookEventDateTime("outlook-events-start", "outlook-events-start-time");
  const end = getOutlookEventDateTime("outlook-events-end", "outlook-events-end-time");
  if (!start || !end || end <= start) {
    throw new Error("Избери валиден начален и краен час.");
  }
  return {
    startDateTime: start.toISOString(),
    endDateTime: end.toISOString(),
  };
}

async function loadOutlookMessages() {
  return runMicrosoftFeature(outlookMailStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/outlook/messages");
    renderOutlookMessages(result.messages || [], false);
    if (outlookMailStatus) {
      outlookMailStatus.textContent = `Заредени имейли: ${(result.messages || []).length}.`;
    }
  });
}

async function loadOutlookDrafts() {
  return runMicrosoftFeature(outlookMailStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/outlook/drafts");
    renderOutlookMessages(result.drafts || [], true);
    if (outlookMailStatus) {
      outlookMailStatus.textContent = `Заредени чернови: ${(result.drafts || []).length}.`;
    }
  });
}

function renderOutlookMessages(messages, drafts) {
  outlookMessagesList.replaceChildren();
  outlookMessageDetail.hidden = true;
  if (!messages.length) {
    const empty = document.createElement("li");
    empty.textContent = drafts ? "Няма чернови." : "Няма имейли във входящата кутия.";
    outlookMessagesList.appendChild(empty);
    return;
  }

  messages.forEach((message) => {
    const item = document.createElement("li");
    const summary = document.createElement("div");
    const subject = document.createElement("strong");
    subject.textContent = message.subject || "(без тема)";
    const sender = document.createElement("span");
    sender.textContent = drafts
      ? (message.toRecipients || [])
        .map((recipient) => recipient.emailAddress?.address)
        .filter(Boolean)
        .join(", ") || "Чернова"
      : message.from?.emailAddress?.address || "Неизвестен подател";
    const date = document.createElement("small");
    date.textContent = formatMicrosoftDate(
      drafts ? message.lastModifiedDateTime : message.receivedDateTime,
    );
    summary.append(subject, document.createElement("br"), sender, document.createElement("br"), date);
    item.appendChild(summary);
    const actions = document.createElement("div");
    actions.className = "m365-action-row";

    if (drafts) {
      actions.append(
        createMicrosoftButton("Избери чернова", "select-draft", { id: message.id }),
        createMicrosoftButton("Изпрати", "send-draft", { id: message.id }),
      );
    } else {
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

function renderOutlookMessage(message) {
  outlookMessageDetail.replaceChildren();
  outlookMessageDetail.hidden = false;
  const heading = document.createElement("h4");
  heading.textContent = message.subject || "(без тема)";
  const sender = document.createElement("p");
  sender.textContent = `От: ${message.from?.emailAddress?.address || "неизвестен подател"}`;
  const body = document.createElement("p");
  const content = message.body?.content || message.bodyPreview || "";
  body.textContent = message.body?.contentType === "html"
    ? new DOMParser().parseFromString(content, "text/html").body.textContent
    : content;
  outlookMessageDetail.append(heading, sender, body);

  (message.attachments || []).forEach((attachment) => {
    if (attachment.isInline) return;
    outlookMessageDetail.appendChild(
      createMicrosoftButton(
        `Изтегли: ${attachment.name || "прикачен файл"}`,
        "download-attachment",
        { id: message.id, value: attachment.id },
      ),
    );
  });
}

async function downloadOutlookAttachment(messageId, attachmentId) {
  const result = await requestMicrosoftFeature("/api/microsoft/outlook/attachment", {
    query: { messageId, attachmentId },
  });
  const binary = atob(result.contentBytes);
  const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
  const blob = new Blob([bytes], { type: result.contentType });
  const objectUrl = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = objectUrl;
  link.download = result.name;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(objectUrl), 1000);
}

outlookMessageDetail?.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-action='download-attachment']");
  if (!button) return;
  await runMicrosoftFeature(outlookMailStatus, button, () =>
    downloadOutlookAttachment(button.dataset.id, button.dataset.value),
  );
});

document.getElementById("outlook-list-messages")?.addEventListener("click", loadOutlookMessages);
document.getElementById("outlook-list-drafts")?.addEventListener("click", loadOutlookDrafts);

outlookMessagesList?.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-action]");
  if (!button) return;
  const { action, id, value } = button.dataset;
  await runMicrosoftFeature(outlookMailStatus, button, async () => {
    if (action === "open-message") {
      const result = await requestMicrosoftFeature("/api/microsoft/outlook/message", {
        query: { messageId: id },
      });
      renderOutlookMessage(result.message);
    } else if (action === "select-draft") {
      selectedOutlookDraftId = id;
      document.getElementById("outlook-selected-draft").textContent =
        "Избрана чернова. Можеш да добавиш прикачен файл.";
      document.getElementById("outlook-add-draft-attachment").disabled = false;
    } else if (action === "send-draft") {
      if (!window.confirm("Изпрати ли избраната чернова?")) return;
      await requestMicrosoftFeature("/api/microsoft/outlook/drafts/send", {
        method: "POST",
        body: { messageId: id },
      });
      await loadOutlookDrafts();
    } else if (action === "flag-message" || action === "prioritize-message") {
      const endpoint = action === "flag-message"
        ? "/api/microsoft/outlook/messages/flag"
        : "/api/microsoft/outlook/messages/priority";
      const field = action === "flag-message" ? "flagged" : "prioritized";
      await requestMicrosoftFeature(endpoint, {
        method: "POST",
        body: { messageId: id, [field]: value === "true" },
      });
      await loadOutlookMessages();
    } else if (action === "delete-message") {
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

function getOutlookRecipients() {
  return document
    .getElementById("outlook-compose-to")
    .value.split(",")
    .map((address) => address.trim())
    .filter(Boolean);
}

function getOutlookComposeBody() {
  return {
    to: getOutlookRecipients(),
    subject: document.getElementById("outlook-compose-subject").value.trim(),
    body: document.getElementById("outlook-compose-body").value,
  };
}

document.getElementById("outlook-compose-form")?.addEventListener("submit", (event) => {
  event.preventDefault();
  const form = event.currentTarget;
  const button = form.querySelector('button[type="submit"]');
  runMicrosoftFeature(outlookMailStatus, button, async () => {
    await requestMicrosoftFeature("/api/microsoft/outlook/send", {
      method: "POST",
      body: getOutlookComposeBody(),
    });
    form.reset();
    outlookMailStatus.textContent = "Имейлът е изпратен.";
  });
});

document.getElementById("outlook-save-draft")?.addEventListener("click", (event) => {
  runMicrosoftFeature(outlookMailStatus, event.currentTarget, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/outlook/drafts", {
      method: "POST",
      body: getOutlookComposeBody(),
    });
    document.getElementById("outlook-compose-form").reset();
    selectedOutlookDraftId = result.draft?.id || "";
    document.getElementById("outlook-add-draft-attachment").disabled = !selectedOutlookDraftId;
    document.getElementById("outlook-selected-draft").textContent =
      selectedOutlookDraftId ? "Черновата е избрана за прикачване на файл." : "Черновата е запазена.";
    outlookMailStatus.textContent = "Черновата е запазена.";
    await loadOutlookDrafts();
  });
});

document.getElementById("outlook-add-draft-attachment")?.addEventListener("click", (event) => {
  runMicrosoftFeature(outlookMailStatus, event.currentTarget, async () => {
    const file = document.getElementById("outlook-draft-attachment-file").files[0];
    if (!selectedOutlookDraftId || !file) {
      throw new Error("Избери чернова и файл.");
    }
    if (file.size > 3 * 1024 * 1024) {
      throw new Error("Размерът на файла трябва да е до 3 MB.");
    }
    const bytes = new Uint8Array(await file.arrayBuffer());
    let binary = "";
    for (let offset = 0; offset < bytes.length; offset += 0x8000) {
      binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000));
    }
    await requestMicrosoftFeature("/api/microsoft/outlook/drafts/attachment", {
      method: "POST",
      body: {
        messageId: selectedOutlookDraftId,
        name: file.name,
        contentType: file.type || "application/octet-stream",
        contentBytes: btoa(binary),
      },
    });
    outlookMailStatus.textContent = `Файлът „${file.name}“ е добавен към черновата.`;
  });
});

function setDefaultOutlookDateRanges() {
  populateOutlookEventTimeSelects();
  const now = new Date();
  const rangeStart = new Date(now);
  rangeStart.setHours(0, 0, 0, 0);
  const rangeEnd = new Date(rangeStart);
  rangeEnd.setDate(rangeEnd.getDate() + 7);
  setOutlookEventDateTime("outlook-events-start", "outlook-events-start-time", rangeStart);
  setOutlookEventDateTime("outlook-events-end", "outlook-events-end-time", rangeEnd);
  const eventStart = new Date(now);
  eventStart.setMinutes(Math.ceil(eventStart.getMinutes() / 30) * 30, 0, 0);
  const eventEnd = new Date(eventStart.getTime() + 60 * 60 * 1000);
  setOutlookEventDateTime("outlook-event-start", "outlook-event-start-time", eventStart);
  setOutlookEventDateTime("outlook-event-end", "outlook-event-end-time", eventEnd);
}

async function loadOutlookCalendarData() {
  return runMicrosoftFeature(outlookCalendarStatus, null, async () => {
    const [groupsResult, calendarsResult] = await Promise.all([
      requestMicrosoftFeature("/api/microsoft/calendar/groups"),
      requestMicrosoftFeature("/api/microsoft/calendar/calendars"),
    ]);
    outlookCalendarGroups.replaceChildren();
    (groupsResult.groups || []).forEach((group) => {
      const item = document.createElement("li");
      item.append(
        document.createTextNode(group.name || "Календарна група "),
        createMicrosoftButton("Покажи календари", "list-group-calendars", { id: group.id }),
      );
      outlookCalendarGroups.appendChild(item);
    });
    if (!groupsResult.groups?.length) {
      const empty = document.createElement("li");
      empty.textContent = "Няма календарни групи.";
      outlookCalendarGroups.appendChild(empty);
    }
    renderOutlookCalendars(calendarsResult.calendars || []);
    await loadOutlookEvents();
    outlookCalendarStatus.textContent = `Заредени групи: ${(groupsResult.groups || []).length}; календари: ${(calendarsResult.calendars || []).length}.`;
  });
}

function renderOutlookCalendars(calendars) {
  outlookCalendarSelect.replaceChildren(
    new Option("Основен календар", ""),
    ...calendars.map((calendar) => new Option(calendar.name || "Календар", calendar.id)),
  );
}

async function loadOutlookEvents(searchQuery = "") {
  const range = getOutlookCalendarRange();
  const result = await requestMicrosoftFeature(
    searchQuery
      ? "/api/microsoft/calendar/events/search"
      : "/api/microsoft/calendar/events",
    {
      query: {
        ...range,
        calendarId: outlookCalendarSelect.value,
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
    const summary = document.createElement("span");
    summary.textContent =
      `${formatMicrosoftDate(event.start?.dateTime)} — ${event.subject || "(без заглавие)"}`;
    item.append(summary, createMicrosoftButton("Отвори / редактирай", "get-event", { id: event.id }));
    outlookEventsList.appendChild(item);
  });
}

function htmlCalendarBodyToText(html) {
  if (!html) return "";
  if (!/<[a-z][\s\S]*>/i.test(html)) return html;

  const template = document.createElement("template");
  template.innerHTML = html;

  template.content.querySelectorAll("script,style").forEach((element) => element.remove());

  const text = template.content.textContent || "";
  return text
    .replace(/\r\n?/g, "\n")
    .replace(/[\t ]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .replace(/[\t ]{2,}/g, " ")
    .trim();
}

function setOutlookEventForm(event) {
  selectedCalendarEventId = event?.id || "";
  if (!selectedCalendarEventId) selectedCalendarEventCalendarId = "";
  document.getElementById("outlook-event-form-title").textContent =
    selectedCalendarEventId ? "Редактирай събитие" : "Създай събитие";
  document.getElementById("outlook-save-event").textContent =
    selectedCalendarEventId ? "Запази промените" : "Създай събитие";
  document.getElementById("outlook-cancel-event-edit").hidden = !selectedCalendarEventId;
  document.getElementById("outlook-delete-event").hidden = !selectedCalendarEventId;
  document.getElementById("outlook-event-subject").value = event?.subject || "";
  if (event?.start?.dateTime) {
    setOutlookEventDateTime("outlook-event-start", "outlook-event-start-time", new Date(getMicrosoftDateTime(event.start)));
  }
  if (event?.end?.dateTime) {
    setOutlookEventDateTime("outlook-event-end", "outlook-event-end-time", new Date(getMicrosoftDateTime(event.end)));
  }
  document.getElementById("outlook-event-location").value = event?.location?.displayName || "";
  document.getElementById("outlook-event-body").value =
    htmlCalendarBodyToText(event?.body?.content || event?.bodyPreview || "");
}

outlookCalendarGroups?.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-action='list-group-calendars']");
  if (!button) return;
  await runMicrosoftFeature(outlookCalendarStatus, button, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/calendar/calendars", {
      query: { groupId: button.dataset.id },
    });
    renderOutlookCalendars(result.calendars || []);
    outlookCalendarStatus.textContent = `Заредени календари в групата: ${(result.calendars || []).length}.`;
  });
});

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

document.getElementById("outlook-list-calendars")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/calendar/calendars");
    renderOutlookCalendars(result.calendars || []);
    outlookCalendarStatus.textContent = `Календари: ${(result.calendars || []).length}.`;
  }),
);

document.getElementById("outlook-list-events")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, () => loadOutlookEvents()),
);

document.getElementById("outlook-search-events")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, async () => {
    const query = document.getElementById("outlook-event-search").value.trim();
    if (!query) throw new Error("Въведи текст за търсене.");
    await loadOutlookEvents(query);
  }),
);

outlookEventsList?.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-action='get-event']");
  if (!button) return;
  await runMicrosoftFeature(outlookCalendarStatus, button, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/calendar/event", {
      query: {
        eventId: button.dataset.id,
        calendarId: outlookCalendarSelect.value,
      },
    });
    selectedCalendarEventCalendarId = outlookCalendarSelect.value;
    setOutlookEventForm(result.event);
    outlookEventDetail.replaceChildren();
    const detail = document.createElement("p");
    detail.textContent =
      `${result.event.subject || "(без заглавие)"} — ${formatMicrosoftDate(result.event.start?.dateTime)} до ${formatMicrosoftDate(result.event.end?.dateTime)}`;
    outlookEventDetail.appendChild(detail);
    outlookEventDetail.hidden = false;
  });
});

document.getElementById("outlook-event-form")?.addEventListener("submit", (event) => {
  event.preventDefault();
  const button = document.getElementById("outlook-save-event");
  runMicrosoftFeature(outlookCalendarStatus, button, async () => {
    const start = getOutlookEventDateTime("outlook-event-start", "outlook-event-start-time");
    const end = getOutlookEventDateTime("outlook-event-end", "outlook-event-end-time");
    if (!start || !end || end <= start) {
      throw new Error("Избери валиден начален и краен час.");
    }
    const startDateTime = start.toISOString();
    const endDateTime = end.toISOString();
    const body = {
      calendarId: outlookCalendarSelect.value,
      subject: document.getElementById("outlook-event-subject").value.trim(),
      startDateTime,
      endDateTime,
      location: document.getElementById("outlook-event-location").value.trim(),
      body: document.getElementById("outlook-event-body").value,
    };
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
      await requestMicrosoftFeature("/api/microsoft/calendar/events", {
        method: "POST",
        body,
      });
      outlookCalendarStatus.textContent = "Събитието е създадено.";
    }
    setOutlookEventForm(null);
    outlookEventDetail.hidden = true;
    await loadOutlookEvents();
  });
});

document.getElementById("outlook-cancel-event-edit")?.addEventListener("click", () => {
  setOutlookEventForm(null);
  outlookEventDetail.hidden = true;
});

document.getElementById("outlook-delete-event")?.addEventListener("click", (event) =>
  runMicrosoftFeature(outlookCalendarStatus, event.currentTarget, async () => {
    if (!selectedCalendarEventId) return;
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

async function loadMicrosoftTeams() {
  return runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams");
    const teams = result.teams || [];
    teamsTeamSelect.replaceChildren(new Option("Избери екип", ""),
      ...teams.map((team) => new Option(team.displayName || "Екип", team.id)));
    teamsStatus.textContent = `Заредени екипи: ${teams.length}.`;
  });
}

async function loadMicrosoftTeamChannels(teamId) {
  if (!teamId) return;
  await runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams/channels", {
      query: { teamId },
    });
    const channels = result.channels || [];
    teamsChannelSelect.replaceChildren(new Option("Избери канал", ""),
      ...channels.map((channel) => new Option(channel.displayName || "Канал", channel.id)));
    teamsChannelSelect.disabled = channels.length === 0;
    teamsChannelsList.replaceChildren();
    channels.forEach((channel) => {
      const item = document.createElement("li");
      item.textContent = channel.displayName || "Канал";
      teamsChannelsList.appendChild(item);
    });
    teamsStatus.textContent = `Заредени канали: ${channels.length}.`;
  });
}

async function loadMicrosoftTeamChats() {
  await runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams/chats");
    const chats = result.chats || [];
    teamsChatSelect.replaceChildren(new Option("Избери чат", ""),
      ...chats.map((chat) => new Option(chat.topic || chat.chatType || "Чат", chat.id)));
    teamsChatSelect.disabled = chats.length === 0;
    teamsChatsList.replaceChildren();
    chats.forEach((chat) => {
      const item = document.createElement("li");
      item.textContent = chat.topic || (chat.chatType === "oneOnOne" ? "Личен чат" : "Чат");
      teamsChatsList.appendChild(item);
    });
    teamsStatus.textContent = `Заредени чатове: ${chats.length}.`;
  });
}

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
    const sender = message.from?.user?.displayName || message.from?.application?.displayName || "Неизвестен изпращач";
    const body = message.body?.content || "";
    const plainBody = message.body?.contentType === "html"
      ? new DOMParser().parseFromString(body, "text/html").body.textContent
      : body;
    const heading = document.createElement("div");
    heading.textContent = `${sender} — ${formatMicrosoftDate(message.createdDateTime)}`;
    const text = document.createElement("p");
    text.textContent = plainBody;
    item.append(heading, text);

    if (message.id) {
      const replyButton = createMicrosoftButton("Отговори", source === "channel" ? "teams-reply-channel" : "teams-reply-chat", {
        id: message.id,
      });
      item.appendChild(replyButton);
    }
    list.appendChild(item);
  });
}

async function loadMicrosoftChannelMessages() {
  const teamId = teamsTeamSelect.value;
  const channelId = teamsChannelSelect.value;
  if (!teamId || !channelId) {
    throw new Error("Избери екип и канал.");
  }
  await runMicrosoftFeature(teamsStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/teams/channel/messages", {
      query: { teamId, channelId },
    });
    renderMicrosoftTeamMessages(teamsChannelMessagesList, result.messages || [], "channel");
    document.getElementById("teams-send-channel-message").disabled = false;
    teamsStatus.textContent = `Заредени съобщения в канала: ${(result.messages || []).length}.`;
  });
}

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

async function sendMicrosoftTeamsMessage(type, bodyText, replyToId = "") {
  const body = bodyText.trim();
  if (!body) throw new Error("Въведи текст на съобщението.");

  if (type === "channel") {
    const teamId = teamsTeamSelect.value;
    const channelId = teamsChannelSelect.value;
    if (!teamId || !channelId) throw new Error("Избери екип и канал.");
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

document.getElementById("teams-list-teams")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftTeams));

document.getElementById("teams-list-chats")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftTeamChats));

teamsTeamSelect?.addEventListener("change", () => {
  teamsChannelSelect.disabled = true;
  document.getElementById("teams-list-channel-messages").disabled = true;
  document.getElementById("teams-send-channel-message").disabled = true;
  loadMicrosoftTeamChannels(teamsTeamSelect.value).catch(() => { });
});

teamsChannelSelect?.addEventListener("change", () => {
  const enabled = Boolean(teamsTeamSelect.value && teamsChannelSelect.value);
  document.getElementById("teams-list-channel-messages").disabled = !enabled;
  document.getElementById("teams-send-channel-message").disabled = true;
});

teamsChatSelect?.addEventListener("change", () => {
  document.getElementById("teams-list-chat-messages").disabled = !teamsChatSelect.value;
  document.getElementById("teams-send-chat-message").disabled = true;
});

document.getElementById("teams-list-channel-messages")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftChannelMessages));

document.getElementById("teams-list-chat-messages")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, loadMicrosoftChatMessages));

document.getElementById("teams-send-channel-message")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, async () => {
    await sendMicrosoftTeamsMessage("channel", document.getElementById("teams-channel-message-body").value);
    document.getElementById("teams-channel-message-body").value = "";
    await loadMicrosoftChannelMessages();
    teamsStatus.textContent = "Съобщението е изпратено в канала.";
  }));

document.getElementById("teams-send-chat-message")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, async () => {
    await sendMicrosoftTeamsMessage("chat", document.getElementById("teams-chat-message-body").value);
    document.getElementById("teams-chat-message-body").value = "";
    await loadMicrosoftChatMessages();
    teamsStatus.textContent = "Съобщението е изпратено в чата.";
  }));

teamsChannelMessagesList?.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-action='teams-reply-channel']");
  if (!button) return;
  const body = window.prompt("Отговор в канала:");
  if (!body) return;
  runMicrosoftFeature(teamsStatus, button, async () => {
    await sendMicrosoftTeamsMessage("channel", body, button.dataset.id);
    await loadMicrosoftChannelMessages();
  });
});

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

document.getElementById("teams-create-meeting")?.addEventListener("click", (event) =>
  runMicrosoftFeature(teamsStatus, event.currentTarget, async () => {
    const subject = window.prompt("Тема на Teams срещата:");
    if (!subject) return;
    const durationText = window.prompt("Продължителност в минути:", "30");
    const duration = Number(durationText);
    if (!Number.isInteger(duration) || duration < 15 || duration > 480) {
      throw new Error("Продължителността трябва да е между 15 и 480 минути.");
    }
    const start = new Date();
    start.setMinutes(Math.ceil(start.getMinutes() / 15) * 15, 0, 0);
    const end = new Date(start.getTime() + duration * 60 * 1000);
    const result = await requestMicrosoftFeature("/api/microsoft/teams/meetings", {
      method: "POST",
      body: { subject, startDateTime: start.toISOString(), endDateTime: end.toISOString() },
    });
    const detail = document.getElementById("teams-meeting-detail");
    detail.replaceChildren();
    const meetingLink = result.meeting?.joinWebUrl;
    if (meetingLink) {
      const link = document.createElement("a");
      link.href = meetingLink;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      link.textContent = meetingLink;
      detail.append(link);
    } else {
      detail.textContent = "Teams срещата е създадена.";
    }
    detail.hidden = false;
    teamsStatus.textContent = "Teams срещата е създадена.";
  }));

const onedriveStatus = document.getElementById("onedrive-status");
const onedriveItemsList = document.getElementById("onedrive-items-list");
const onedriveItemDetail = document.getElementById("onedrive-item-detail");

function formatOnedriveSize(size) {
  const bytes = Number(size);
  if (!Number.isFinite(bytes) || bytes < 0) return "Неизвестен размер";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
}

function renderOnedriveDetail(item) {
  selectedOnedriveItem = item;
  onedriveItemDetail.replaceChildren();
  onedriveItemDetail.hidden = false;

  const heading = document.createElement("h4");
  heading.textContent = item.name || "Елемент без име";

  const type = item.folder
    ? "Папка"
    : item.file?.mimeType || "Файл";
  const details = document.createElement("p");
  details.textContent = `${type} · ${formatOnedriveSize(item.size)} · ${formatMicrosoftDate(item.lastModifiedDateTime)}`;
  onedriveItemDetail.append(heading, details);

  document.getElementById("onedrive-download").disabled = !item.file;
  document.getElementById("onedrive-delete").disabled = false;
  document.getElementById("onedrive-rename").disabled = false;
  document.getElementById("onedrive-new-name").value = item.name || "";
}

function renderOnedriveItems(items) {
  onedriveItemsList.replaceChildren();
  if (!items.length) {
    const empty = document.createElement("li");
    empty.textContent = "Няма намерени елементи.";
    onedriveItemsList.appendChild(empty);
    return;
  }

  items.forEach((item) => {
    onedriveItemsById.set(item.id, item);
    const row = document.createElement("li");
    const name = document.createElement("div");
    name.textContent = `${item.folder ? "Папка:" : "Файл:"} ${item.name || "Елемент без име"}`;
    const meta = document.createElement("small");
    meta.textContent = item.folder
      ? "Папка"
      : `${formatOnedriveSize(item.size)} · ${formatMicrosoftDate(item.lastModifiedDateTime)}`;

    const actions = document.createElement("div");
    actions.className = "m365-action-row";
    actions.append(createMicrosoftButton("Избери", "onedrive-select", { id: item.id, value: item.name || "" }));

    if (item.folder) {
      actions.append(createMicrosoftButton("Отвори", "onedrive-open-folder", { id: item.id, value: item.name || "" }));
    } else if (item.webUrl) {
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

async function loadOnedriveFolder(folderId = "root", folderName = "OneDrive") {
  await runMicrosoftFeature(onedriveStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/onedrive/items", {
      query: folderId === "root" ? {} : { itemId: folderId },
    });
    onedriveCurrentFolderId = folderId;
    if (folderId !== "root") {
      const alreadyInHistory = onedriveFolderHistory.at(-1)?.id === folderId;
      if (!alreadyInHistory) onedriveFolderHistory.push({ id: folderId, name: folderName });
    }
    document.getElementById("onedrive-go-up").disabled = onedriveFolderHistory.length === 0;
    renderOnedriveItems(result.items || []);
    onedriveStatus.textContent = `${folderName}: ${(result.items || []).length} елемента.`;
  });
}

async function loadRecentOnedriveFiles() {
  await runMicrosoftFeature(onedriveStatus, null, async () => {
    const result = await requestMicrosoftFeature("/api/microsoft/onedrive/recent");
    renderOnedriveItems(result.items || []);
    onedriveStatus.textContent = `Последни файлове: ${(result.items || []).length}.`;
  });
}

onedriveItemsList?.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-action]");
  if (!button) return;

  if (button.dataset.action === "onedrive-open-folder") {
    loadOnedriveFolder(button.dataset.id, button.dataset.value).catch(() => { });
  }

  if (button.dataset.action === "onedrive-select") {
    const itemId = button.dataset.id;
    const item = onedriveItemsById.get(itemId);
    if (item) renderOnedriveDetail(item);
  }
});

document.getElementById("onedrive-list-root")?.addEventListener("click", () => {
  onedriveFolderHistory = [];
  document.getElementById("onedrive-go-up").disabled = true;
  loadOnedriveFolder("root", "OneDrive").catch(() => { });
});

document.getElementById("onedrive-list-recent")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, loadRecentOnedriveFiles));

document.getElementById("onedrive-go-up")?.addEventListener("click", () => {
  onedriveFolderHistory.pop();
  const parent = onedriveFolderHistory.at(-1);
  loadOnedriveFolder(parent?.id || "root", parent?.name || "OneDrive").catch(() => { });
});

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

document.getElementById("onedrive-create-folder")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    const name = document.getElementById("onedrive-folder-name").value.trim();
    if (!name) throw new Error("Въведи име на папката.");
    await requestMicrosoftFeature("/api/microsoft/onedrive/folders", {
      method: "POST",
      body: { parentItemId: onedriveCurrentFolderId, name },
    });
    document.getElementById("onedrive-folder-name").value = "";
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = `Папката „${name}“ е създадена.`;
  }));

document.getElementById("onedrive-create-text-file")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    const name = document.getElementById("onedrive-text-name").value.trim();
    const content = document.getElementById("onedrive-text-content").value;
    if (!name) throw new Error("Въведи име на файла.");
    await requestMicrosoftFeature("/api/microsoft/onedrive/files/text", {
      method: "PUT",
      body: { parentItemId: onedriveCurrentFolderId, name, content },
    });
    document.getElementById("onedrive-text-name").value = "";
    document.getElementById("onedrive-text-content").value = "";
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = `Файлът „${name}“ е създаден.`;
  }));

document.getElementById("onedrive-upload")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    const file = document.getElementById("onedrive-upload-file").files[0];
    if (!file) throw new Error("Избери файл за качване.");

    const session = await requestMicrosoftFeature("/api/microsoft/onedrive/upload/session", {
      method: "POST",
      body: { parentItemId: onedriveCurrentFolderId, name: file.name, size: file.size },
    });

    const uploadUrl = session.uploadUrl;
    if (!uploadUrl) throw new Error("Microsoft не върна адрес за качване на файла.");

    const chunkSize = 5 * 1024 * 1024;
    for (let start = 0; start < file.size; start += chunkSize) {
      const end = Math.min(start + chunkSize, file.size);
      const chunk = file.slice(start, end);
      const response = await fetch(uploadUrl, {
        method: "PUT",
        headers: {
          "Content-Range": `bytes ${start}-${end - 1}/${file.size}`,
        },
        body: chunk,
      });
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(errorText || `Грешка при качване на част от файла (${response.status}).`);
      }
      onedriveStatus.textContent = `Качване: ${Math.round((end / file.size) * 100)}%.`;
    }
    document.getElementById("onedrive-upload-file").value = "";
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = `Файлът „${file.name}“ е качен успешно.`;
  }));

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

document.getElementById("onedrive-download")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    if (!selectedOnedriveItem?.file) throw new Error("Избери файл за изтегляне.");
    const result = await requestMicrosoftFeature("/api/microsoft/onedrive/download", {
      query: { itemId: selectedOnedriveItem.id },
    });
    const binary = atob(result.contentBytes);
    const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
    const blob = new Blob([bytes], { type: result.contentType || "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = selectedOnedriveItem.name || "onedrive-file";
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    onedriveStatus.textContent = `Изтегляне на „${selectedOnedriveItem.name || "файл"}“.`;
  }));

document.getElementById("onedrive-delete")?.addEventListener("click", (event) =>
  runMicrosoftFeature(onedriveStatus, event.currentTarget, async () => {
    if (!selectedOnedriveItem) throw new Error("Избери елемент за изтриване.");
    if (!window.confirm(`Изтрий „${selectedOnedriveItem.name || "избрания елемент"}“ от OneDrive?`)) return;
    await requestMicrosoftFeature("/api/microsoft/onedrive/item", {
      method: "DELETE",
      body: { itemId: selectedOnedriveItem.id },
    });
    selectedOnedriveItem = null;
    onedriveItemDetail.hidden = true;
    document.getElementById("onedrive-download").disabled = true;
    document.getElementById("onedrive-delete").disabled = true;
    document.getElementById("onedrive-rename").disabled = true;
    await loadOnedriveFolder(onedriveCurrentFolderId, "Папка");
    onedriveStatus.textContent = "Елементът е изтрит от OneDrive.";
  }));

setDefaultOutlookDateRanges();

createMicrosoftListForm?.addEventListener("submit", async (event) => {
  event.preventDefault();

  const currentUser = await currentUserPromise;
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
  if (!name) return;

  submitButton.disabled = true;
  try {
    const result = await postMicrosoftTodo("/api/microsoft/todo/lists", {
      userId: currentUser.id,
      displayName: name,
    });
    preferredMicrosoftListId = result.list?.id || "";
    createMicrosoftListForm.reset();
    await loadTasks();
  } catch (error) {
    if (!error.silent) alert(error.message);
  } finally {
    submitButton.disabled = Date.now() < microsoftRetryUntil;
  }
});

createMicrosoftTaskForm?.addEventListener("submit", async (event) => {
  event.preventDefault();

  const currentUser = await currentUserPromise;
  const listId = microsoftTaskListSelect?.value;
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
  if (!listId || !title) return;

  submitButton.disabled = true;
  try {
    await postMicrosoftTodo("/api/microsoft/todo/tasks", {
      userId: currentUser.id,
      listId,
      title,
    });
    createMicrosoftTaskForm.reset();
    preferredMicrosoftListId = listId;
    await loadTasks();
  } catch (error) {
    if (!error.silent) alert(error.message);
  } finally {
    submitButton.disabled = Date.now() < microsoftRetryUntil;
  }
});

const logoutBtn =
  document.getElementById(
    "logout-btn"
  );

logoutBtn?.addEventListener(
  "click",
  (event) => {

    event.preventDefault();

    const finishLogout = () => {
      localStorage.removeItem("edunexUser");
      window.location.assign("auth.html#login");
    };

    if (!localBackend) {
      finishLogout();
      return;
    }

    fetch("/api/auth/logout", { method: "POST" })
      .then((response) => {
        if (!response.ok) throw new Error("Неуспешен изход от акаунта.");
        finishLogout();
      })
      .catch((error) => alert(error.message));

  }
);

document.getElementById("delete-account-btn")?.addEventListener("click", async () => {
  if (!confirm("Изтриването ще премахне акаунта и всички негови запазени данни. Продължавате ли?")) {
    return;
  }

  try {
    const currentUser = (await currentUserPromise) || storedUser;
    if (!currentUser?.id) {
      throw new Error("Профилът няма валиден ID. Излезте и влезте отново, след което опитайте пак.");
    }

    const url = localBackend
      ? "/api/auth/account"
      : `${apiBase}/api/auth/account`;
    const response = await fetch(url, {
      method: "DELETE",
      headers: { "Content-Type": "application/json" },
      body: localBackend ? undefined : JSON.stringify({ userId: currentUser.id }),
    });
    const result = await response.json();
    if (!response.ok) {
      throw new Error(result.error || "Неуспешно изтриване на акаунта.");
    }
    localStorage.removeItem("edunexUser");
    localStorage.removeItem("edunexMicrosoftConsent");
    window.location.assign("auth.html#register");
  } catch (error) {
    alert(error.message);
  }
});

connectMicrosoftBtn?.addEventListener("click", async () => {
  const currentUser = await currentUserPromise;
  if (!currentUser) return;

  const microsoftEmail =
    currentUser.email?.microsoft || currentUser.microsoftEmail;
  if (!microsoftEmail) {
    alert("Не е намерен Microsoft имейлът за този потребител.");
    return;
  }

  window.location.href =
    `${apiBase}/auth/microsoft/login?email=${encodeURIComponent(
      microsoftEmail,
    )}`;
});