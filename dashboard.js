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
      `Microsoft To Do е временно ограничен. Опитай отново след ${remainingSeconds} сек.`;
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