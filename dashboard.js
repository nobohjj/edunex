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

        const response =
          await fetch(
            `${apiBase}/api/dify/chat`,
            {
              method: "POST",
              headers: {
                "Content-Type": "application/json"
              },
              body: JSON.stringify({
                message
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

    if (microsoftConnectControls) microsoftConnectControls.hidden = true;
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
      `Намерени съвпадения: ${matches.length}${
        result.truncated ? " (показани са първите 100)" : ""
      }.`;
  });
});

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
    const response = await fetch("/api/auth/account", { method: "DELETE" });
    const result = await response.json();
    if (!response.ok) {
      throw new Error(result.error || "Неуспешно изтриване на акаунта.");
    }
    localStorage.removeItem("edunexUser");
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