export default {
  async fetch(request, env) {
    const corsHeaders = {
      "Access-Control-Allow-Origin": "https://nobohjj.github.io",
      "Access-Control-Allow-Methods": "GET, POST, PUT, PATCH, DELETE, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type"
    };

    const json = (data, status = 200) =>
      Response.json(data, { status, headers: corsHeaders });

    const readBody = async () => {
      try {
        const body = await request.json();
        return body && typeof body === "object" && !Array.isArray(body)
          ? body
          : null;
      } catch {
        return null;
      }
    };

    const hashPassword = async (password) => {
      const digest = await crypto.subtle.digest(
        "SHA-256",
        new TextEncoder().encode(password)
      );

      return Array.from(new Uint8Array(digest))
        .map((byte) => byte.toString(16).padStart(2, "0"))
        .join("");
    };

    const encodeBase64Url = (bytes) =>
      btoa(String.fromCharCode(...bytes))
        .replace(/\+/g, "-")
        .replace(/\//g, "_")
        .replace(/=+$/, "");

    const microsoftScopes = [
      "openid",
      "profile",
      "email",
      "offline_access",
      "User.Read",
      "Tasks.ReadWrite",
      "Mail.ReadWrite",
      "Mail.Send",
      "Calendars.ReadWrite",
      "Chat.Read",
      "Chat.ReadWrite",
      "ChatMessage.Send",
      "Team.ReadBasic.All",
      "Channel.ReadBasic.All",
      "ChannelMessage.Read.All",
      "ChannelMessage.Send",
      "OnlineMeetings.ReadWrite",
      "Files.ReadWrite",
      "Sites.ReadWrite.All"
    ];

    const fetchGraphWithRetry = async (input, init) => {
      const maxRetries = 3;
      let response;

      for (let attempt = 0; attempt <= maxRetries; attempt += 1) {
        response = await fetch(input, init);

        if (response.status !== 429 || attempt === maxRetries) {
          return response;
        }

        const retryAfterMs = response.headers.get("x-ms-retry-after-ms");
        const retryAfter = response.headers.get("Retry-After");
        let delayMs;

        if (retryAfterMs !== null && Number.isFinite(Number(retryAfterMs))) {
          delayMs = Math.max(0, Number(retryAfterMs));
        } else if (retryAfter !== null) {
          const retryAfterSeconds = Number(retryAfter);
          if (Number.isFinite(retryAfterSeconds)) {
            delayMs = Math.max(0, retryAfterSeconds * 1000);
          } else {
            const retryAt = Date.parse(retryAfter);
            delayMs = Number.isNaN(retryAt)
              ? 1000 * 2 ** attempt
              : Math.max(0, retryAt - Date.now());
          }
        } else {
          delayMs = 1000 * 2 ** attempt;
        }

        await new Promise((resolve) => setTimeout(resolve, delayMs));
      }

      return response;
    };

    const getRetryAfterSeconds = (response) => {
      const retryAfterMs = response.headers.get("x-ms-retry-after-ms");
      if (retryAfterMs !== null) {
        const milliseconds = Number(retryAfterMs);
        if (Number.isFinite(milliseconds) && milliseconds > 0) {
          return Math.max(1, Math.ceil(milliseconds / 1000));
        }
      }

      const retryAfter = response.headers.get("Retry-After");
      if (retryAfter !== null) {
        const seconds = Number(retryAfter);
        if (Number.isFinite(seconds) && seconds > 0) {
          return Math.max(1, Math.ceil(seconds));
        }

        const retryAt = Date.parse(retryAfter);
        if (Number.isFinite(retryAt)) {
          return Math.max(1, Math.ceil((retryAt - Date.now()) / 1000));
        }
      }

      return 30;
    };

    const microsoftReauthError = () => {
      const error = new Error(
        "Microsoft сесията е изтекла. Свържи Microsoft акаунта отново."
      );
      error.code = "MICROSOFT_REAUTH_REQUIRED";
      return error;
    };

    const getMicrosoftAccessToken = async (
      userId,
      tokenRecord,
      forceRefresh = false
    ) => {
      let currentToken = tokenRecord;

      if (!currentToken || forceRefresh) {
        currentToken = await env.DB.prepare(`
          SELECT access_token, refresh_token, expires_at
          FROM microsoft_tokens
          WHERE user_id = ?
          LIMIT 1
        `)
          .bind(userId)
          .first();
      }

      if (!currentToken) return null;

      const expiresAt = Number(currentToken.expires_at);
      if (
        !forceRefresh &&
        typeof currentToken.access_token === "string" &&
        currentToken.access_token &&
        Number.isFinite(expiresAt) &&
        expiresAt > Date.now() + 5 * 60 * 1000
      ) {
        return currentToken.access_token;
      }

      if (
        typeof currentToken.refresh_token !== "string" ||
        !currentToken.refresh_token ||
        !env.MICROSOFT_CLIENT_ID ||
        !env.MICROSOFT_CLIENT_SECRET
      ) {
        throw microsoftReauthError();
      }

      let refreshResponse;
      try {
        refreshResponse = await fetch(
          "https://login.microsoftonline.com/common/oauth2/v2.0/token",
          {
            method: "POST",
            headers: {
              "Content-Type": "application/x-www-form-urlencoded"
            },
            body: new URLSearchParams({
              client_id: env.MICROSOFT_CLIENT_ID,
              client_secret: env.MICROSOFT_CLIENT_SECRET,
              grant_type: "refresh_token",
              refresh_token: currentToken.refresh_token,
              scope: microsoftScopes.join(" ")
            })
          }
        );
      } catch (error) {
        console.error("Microsoft token refresh request failed", error);
        throw microsoftReauthError();
      }

      let refreshedTokens;
      try {
        refreshedTokens = await refreshResponse.json();
      } catch (error) {
        console.error("Microsoft token refresh returned invalid JSON", error);
        throw microsoftReauthError();
      }

      if (
        !refreshResponse.ok ||
        typeof refreshedTokens.access_token !== "string" ||
        typeof refreshedTokens.expires_in !== "number"
      ) {
        console.error(
          "Microsoft token refresh failed",
          refreshResponse.status,
          refreshedTokens.error
        );
        throw microsoftReauthError();
      }

      const refreshToken =
        typeof refreshedTokens.refresh_token === "string" &&
          refreshedTokens.refresh_token
          ? refreshedTokens.refresh_token
          : currentToken.refresh_token;

      await env.DB.prepare(`
        UPDATE microsoft_tokens
        SET access_token = ?,
            refresh_token = ?,
            expires_at = ?,
            updated_at = ?
        WHERE user_id = ?
      `)
        .bind(
          refreshedTokens.access_token,
          refreshToken,
          Date.now() + refreshedTokens.expires_in * 1000,
          new Date().toISOString(),
          userId
        )
        .run();

      return refreshedTokens.access_token;
    };

    const fetchMicrosoftGraph = async (
      userId,
      input,
      init,
      initialAccessToken
    ) => {
      const fetchWithToken = (accessToken) => {
        const headers = new Headers(init?.headers || {});
        headers.set("Authorization", `Bearer ${accessToken}`);
        return fetchGraphWithRetry(input, { ...init, headers });
      };

      let response = await fetchWithToken(initialAccessToken);
      if (response.status !== 401) return response;

      const refreshedAccessToken = await getMicrosoftAccessToken(
        userId,
        null,
        true
      );
      if (!refreshedAccessToken) throw microsoftReauthError();

      response = await fetchWithToken(refreshedAccessToken);
      return response;
    };

    const microsoftTodoErrorResponse = (error, fallbackMessage) => {
      if (error?.code === "MICROSOFT_REAUTH_REQUIRED") {
        return json(
          { error: error.message, code: error.code },
          401
        );
      }

      console.error(error);
      return json({ error: fallbackMessage }, 500);
    };

    const excelGraphResult = async (response, fallbackMessage) => {
      let result = null;
      if (response.status !== 204) {
        try {
          result = await response.json();
        } catch (error) {
          if (response.ok) throw error;
        }
      }

      if (!response.ok) {
        const error = new Error(
          result?.error?.message || fallbackMessage
        );
        error.graphStatus = response.status;
        if (response.status === 429) {
          error.retryAfterSeconds = getRetryAfterSeconds(response);
        }
        throw error;
      }

      return result;
    };

    const excelErrorResponse = (error, fallbackMessage) => {
      if (error?.code === "MICROSOFT_REAUTH_REQUIRED") {
        return json(
          { error: error.message, code: error.code },
          401
        );
      }

      if (error?.code === "MICROSOFT_ACCOUNT_NOT_CONNECTED") {
        return json({ error: error.message }, 404);
      }

      if (Number.isInteger(error?.graphStatus)) {
        const status = error.graphStatus === 429 ? 503 : error.graphStatus;
        return json(
          {
            error: error.message || fallbackMessage,
            ...(error.graphStatus === 429
              ? { retryAfterSeconds: error.retryAfterSeconds || 30 }
              : {})
          },
          status
        );
      }

      if (Number.isInteger(error?.httpStatus)) {
        return json({ error: error.message }, error.httpStatus);
      }

      console.error(error);
      return json({ error: fallbackMessage }, 500);
    };

    const requestMicrosoftGraphApi = async (userId, path, init = {}) => {
      const tokenRecord = await env.DB.prepare(`
        SELECT access_token, refresh_token, expires_at
        FROM microsoft_tokens
        WHERE user_id = ?
        LIMIT 1
      `)
        .bind(userId)
        .first();

      if (!tokenRecord) {
        const error = new Error("Няма свързан Microsoft акаунт.");
        error.code = "MICROSOFT_ACCOUNT_NOT_CONNECTED";
        throw error;
      }

      const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
      const response = await fetchMicrosoftGraph(
        userId,
        `https://graph.microsoft.com/v1.0${path}`,
        init,
        accessToken
      );
      let result = null;
      if (response.status !== 204) {
        const responseText = await response.text();
        if (responseText) {
          try {
            result = JSON.parse(responseText);
          } catch (error) {
            if (response.ok) throw error;
          }
        }
      }

      if (!response.ok) {
        const error = new Error(
          result?.error?.message || "Microsoft Graph заявката е отказана."
        );
        error.graphStatus = response.status;
        error.graphCode = result?.error?.code || "";
        error.requestId =
          response.headers.get("request-id") ||
          response.headers.get("x-ms-request-id") ||
          "";
        if (response.status === 429) {
          error.retryAfterSeconds = getRetryAfterSeconds(response);
        }
        throw error;
      }

      return result;
    };

    const microsoftApiErrorResponse = (error, fallbackMessage) => {
      if (error?.code === "MICROSOFT_REAUTH_REQUIRED") {
        return json({ error: error.message, code: error.code }, 401);
      }
      if (error?.code === "MICROSOFT_ACCOUNT_NOT_CONNECTED") {
        return json({ error: error.message }, 404);
      }
      if (Number.isInteger(error?.graphStatus)) {
        const graphMessage = String(error.message || "");
        if (
          error.graphStatus === 401 &&
          (/valid license/i.test(graphMessage) || /license/i.test(graphMessage))
        ) {
          return json(
            {
              error: "Нужен е работен / училищен акаунт.",
              graphStatus: error.graphStatus,
              graphCode: "WorkOrSchoolAccountRequired",
              ...(error.requestId ? { requestId: error.requestId } : {})
            },
            403
          );
        }
        const status = error.graphStatus === 429 ? 503 : error.graphStatus;
        return json(
          {
            error: error.message || fallbackMessage,
            graphStatus: error.graphStatus,
            ...(error.graphCode ? { graphCode: error.graphCode } : {}),
            ...(error.requestId ? { requestId: error.requestId } : {}),
            ...(error.graphStatus === 429
              ? { retryAfterSeconds: error.retryAfterSeconds || 30 }
              : {})
          },
          status
        );
      }
      if (Number.isInteger(error?.httpStatus)) {
        return json({ error: error.message }, error.httpStatus);
      }

      console.error(error);
      return json({ error: fallbackMessage }, 500);
    };

    const withExcelWorkbook = async (
      userId,
      workbookId,
      persistChanges,
      callback
    ) => {
      const tokenRecord = await env.DB.prepare(`
        SELECT access_token, refresh_token, expires_at
        FROM microsoft_tokens
        WHERE user_id = ?
        LIMIT 1
      `)
        .bind(userId)
        .first();

      if (!tokenRecord) {
        const error = new Error("Няма свързан Microsoft акаунт.");
        error.code = "MICROSOFT_ACCOUNT_NOT_CONNECTED";
        throw error;
      }

      const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
      const workbookUrl =
        `https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(workbookId)}/workbook`;
      const sessionResponse = await fetchMicrosoftGraph(
        userId,
        `${workbookUrl}/createSession`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ persistChanges })
        },
        accessToken
      );
      const session = await excelGraphResult(
        sessionResponse,
        "Неуспешно отваряне на Excel работната книга."
      );

      if (typeof session?.id !== "string" || !session.id) {
        throw new Error("Microsoft Graph не върна Excel session ID.");
      }

      try {
        return await callback({ workbookUrl, sessionId: session.id, accessToken });
      } finally {
        try {
          const closeResponse = await fetchMicrosoftGraph(
            userId,
            `${workbookUrl}/closeSession`,
            {
              method: "POST",
              headers: { "workbook-session-id": session.id }
            },
            accessToken
          );
          if (!closeResponse.ok) {
            console.error(
              "Could not close Excel workbook session",
              closeResponse.status
            );
          }
        } catch (error) {
          console.error("Could not close Excel workbook session", error);
        }
      }
    };

    const excelWorkbookRequest = async (
      userId,
      workbookUrl,
      sessionId,
      accessToken,
      path,
      init = {}
    ) => {
      const headers = new Headers(init.headers || {});
      headers.set("workbook-session-id", sessionId);
      return fetchMicrosoftGraph(
        userId,
        `${workbookUrl}${path}`,
        { ...init, headers },
        accessToken
      );
    };

    const getDriveFiles = async (userId) => {
      const tokenRecord = await env.DB.prepare(`
        SELECT access_token, refresh_token, expires_at
        FROM microsoft_tokens
        WHERE user_id = ?
        LIMIT 1
      `)
        .bind(userId)
        .first();

      if (!tokenRecord) {
        const error = new Error("Няма свързан Microsoft акаунт.");
        error.code = "MICROSOFT_ACCOUNT_NOT_CONNECTED";
        throw error;
      }

      const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
      const folders = [
        {
          url: "https://graph.microsoft.com/v1.0/me/drive/root/children?$select=id,name,webUrl,size,lastModifiedDateTime,file,folder&$top=100",
          depth: 0
        }
      ];
      const files = [];
      let folderCount = 0;
      let truncated = false;

      while (folders.length > 0) {
        if (folderCount >= 50) {
          truncated = true;
          break;
        }

        const folder = folders.shift();
        let nextUrl = folder.url;
        let pageCount = 0;
        folderCount += 1;

        while (nextUrl && pageCount < 10) {
          const response = await fetchMicrosoftGraph(
            userId,
            nextUrl,
            {},
            accessToken
          );
          const page = await excelGraphResult(
            response,
            "Неуспешно зареждане на OneDrive файловете."
          );
          const items = Array.isArray(page.value) ? page.value : [];
          files.push(...items.filter((item) => item.file));
          if (folder.depth < 4) {
            items
              .filter((item) => item.folder && item.id)
              .forEach((item) => {
                folders.push({
                  url: `https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(item.id)}/children?$select=id,name,webUrl,size,lastModifiedDateTime,file,folder&$top=100`,
                  depth: folder.depth + 1
                });
              });
          } else if (items.some((item) => item.folder)) {
            truncated = true;
          }
          nextUrl = page["@odata.nextLink"] || "";
          pageCount += 1;
        }

        if (nextUrl) truncated = true;
      }

      return { files, truncated };
    };

    const validateExcelAddress = (address, allowRange = true) => {
      const cellPattern = "\\$?([A-Z]{1,3})\\$?(\\d+)";
      const pattern = allowRange
        ? new RegExp("^" + cellPattern + "(?::" + cellPattern + ")?$", "i")
        : new RegExp("^" + cellPattern + "$", "i");
      const match = pattern.exec(address);
      if (!match) return false;

      const validCell = (column, row) => {
        let columnNumber = 0;
        for (const character of column.toUpperCase()) {
          columnNumber = columnNumber * 26 + character.charCodeAt(0) - 64;
        }
        const rowNumber = Number(row);
        return columnNumber <= 16384 && rowNumber >= 1 && rowNumber <= 1048576;
      };

      const cellMatches = [...address.matchAll(/\$?([A-Z]{1,3})\$?(\d+)/gi)];
      return cellMatches.length > 0 &&
        cellMatches.every((cell) => validCell(cell[1], cell[2]));
    };

    const getExcelAddressCellCount = (address) => {
      const cells = [...address.matchAll(/\$?([A-Z]{1,3})\$?(\d+)/gi)];
      if (cells.length === 0) return 0;

      const toColumnNumber = (column) =>
        column.toUpperCase().split("").reduce(
          (total, character) => total * 26 + character.charCodeAt(0) - 64,
          0
        );
      const startColumn = toColumnNumber(cells[0][1]);
      const startRow = Number(cells[0][2]);
      const endColumn =
        cells.length > 1 ? toColumnNumber(cells[1][1]) : startColumn;
      const endRow = cells.length > 1 ? Number(cells[1][2]) : startRow;
      if (endColumn < startColumn || endRow < startRow) return 0;
      return (endColumn - startColumn + 1) * (endRow - startRow + 1);
    };

    const isValidExcelAddress = (address, allowRange = true) =>
      validateExcelAddress(address, allowRange) &&
      getExcelAddressCellCount(address) > 0;

    if (request.method === "OPTIONS") {
      return new Response(null, { status: 204, headers: corsHeaders });
    }

    const url = new URL(request.url);

    if (request.method === "DELETE" && url.pathname === "/api/auth/account") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";

      if (!userId) {
        return json({ error: "Липсва потребителски ID." }, 400);
      }

      try {
        const userRecord = await env.DB.prepare(`
          SELECT id
          FROM users
          WHERE id = ?
          LIMIT 1
        `).bind(userId).first();

        if (!userRecord) {
          return json({ error: "Акаунтът не беше намерен." }, 404);
        }

        await env.DB.prepare(`DELETE FROM microsoft_oauth_states WHERE user_id = ?`).bind(userId).run();
        await env.DB.prepare(`DELETE FROM microsoft_tokens WHERE user_id = ?`).bind(userId).run();
        await env.DB.prepare(`DELETE FROM tasks WHERE user_id = ?`).bind(userId).run();
        const result = await env.DB.prepare(`DELETE FROM users WHERE id = ?`).bind(userId).run();

        if (result.meta?.changes === 0) {
          return json({ error: "Акаунтът не беше намерен." }, 404);
        }

        return json({ deleted: true });
      } catch (error) {
        console.error(error);
        return json({ error: "Неуспешно изтриване на акаунта." }, 500);
      }
    }

    if (request.method === "POST" && url.pathname === "/api/auth/register") {
      const body = await readBody();

      if (
        !body ||
        ![
          body.name,
          body.role,
          body.googleEmail,
          body.microsoftEmail,
          body.password
        ].every((value) => typeof value === "string" && value.trim())
      ) {
        return json({ error: "Всички полета са задължителни." }, 400);
      }

      try {
        const id = crypto.randomUUID();
        const passwordHash = await hashPassword(body.password);

        await env.DB.prepare(`
          INSERT INTO users (
            id, name, role, google_email, microsoft_email, password_hash, created_at
          )
          VALUES (?, ?, ?, ?, ?, ?, ?)
        `)
          .bind(
            id,
            body.name,
            body.role,
            body.googleEmail,
            body.microsoftEmail,
            passwordHash,
            new Date().toISOString()
          )
          .run();

        return json({ success: true });
      } catch {
        return json({ error: "Възникна грешка при регистрацията." }, 500);
      }
    }

    if (request.method === "POST" && url.pathname === "/api/auth/login") {
      const body = await readBody();

      if (
        !body ||
        ![body.googleEmail, body.microsoftEmail, body.password]
          .every((value) => typeof value === "string" && value.length > 0)
      ) {
        return json({ error: "Невалиден имейл или парола." }, 400);
      }

      try {
        const passwordHash = await hashPassword(body.password);
        const user = await env.DB.prepare(`
          SELECT id, name, role, google_email, microsoft_email
          FROM users
          WHERE google_email = ?
            AND microsoft_email = ?
            AND password_hash = ?
          LIMIT 1
        `)
          .bind(body.googleEmail, body.microsoftEmail, passwordHash)
          .first();

        if (!user) {
          return json({ error: "Невалиден имейл или парола." }, 401);
        }

        return json({
          success: true,
          user: {
            id: user.id,
            name: user.name,
            role: user.role,
            email: {
              google: user.google_email,
              microsoft: user.microsoft_email
            },
            googleEmail: user.google_email,
            microsoftEmail: user.microsoft_email
          }
        });
      } catch {
        return json({ error: "Възникна грешка при вход." }, 500);
      }
    }

    if (request.method === "GET" && url.pathname === "/auth/microsoft/login") {
      const email = url.searchParams.get("email")?.trim().toLowerCase();

      if (
        !email ||
        !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)
      ) {
        return json({ error: "Липсва валиден имейл." }, 400);
      }

      if (
        !env.MICROSOFT_TENANT_ID ||
        !env.MICROSOFT_CLIENT_ID ||
        !env.MICROSOFT_CLIENT_SECRET ||
        !env.MICROSOFT_REDIRECT_URI
      ) {
        return json(
          { error: "Microsoft OAuth не е конфигуриран." },
          503
        );
      }

      try {
        const matchingUsers = await env.DB.prepare(`
          SELECT id
          FROM users
          WHERE lower(microsoft_email) = ?
          LIMIT 2
        `)
          .bind(email)
          .all();

        if (matchingUsers.results.length !== 1) {
          return json(
            { error: "Няма единствен потребител с този Microsoft имейл." },
            404
          );
        }

        const userId = matchingUsers.results[0].id;
        const stateBytes = crypto.getRandomValues(new Uint8Array(32));
        const verifierBytes = crypto.getRandomValues(new Uint8Array(32));
        const state = encodeBase64Url(stateBytes);
        const codeVerifier = encodeBase64Url(verifierBytes);
        const challengeDigest = await crypto.subtle.digest(
          "SHA-256",
          new TextEncoder().encode(codeVerifier)
        );
        const codeChallenge = encodeBase64Url(
          new Uint8Array(challengeDigest)
        );
        const expiresAt = Date.now() + 10 * 60 * 1000;

        await env.DB.prepare(`
          DELETE FROM microsoft_oauth_states
          WHERE expires_at <= ?
        `)
          .bind(Date.now())
          .run();

        await env.DB.prepare(`
          INSERT INTO microsoft_oauth_states (
            state, user_id, email, code_verifier, expires_at
          )
          VALUES (?, ?, ?, ?, ?)
        `)
          .bind(state, userId, email, codeVerifier, expiresAt)
          .run();

        const authUrl = new URL(
          `https://login.microsoftonline.com/${"common"}/oauth2/v2.0/authorize`
        );

        authUrl.search = new URLSearchParams({
          client_id: env.MICROSOFT_CLIENT_ID,
          response_type: "code",
          redirect_uri: env.MICROSOFT_REDIRECT_URI,
          response_mode: "query",
          scope: microsoftScopes.join(" "),
          prompt: "consent",
          state,
          code_challenge: codeChallenge,
          code_challenge_method: "S256"
        });

        return Response.redirect(authUrl.toString(), 302);
      } catch {
        return json(
          { error: "Възникна грешка при започване на Microsoft OAuth." },
          500
        );
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/auth/microsoft/callback"
    ) {
      if (
        !env.MICROSOFT_TENANT_ID ||
        !env.MICROSOFT_CLIENT_ID ||
        !env.MICROSOFT_CLIENT_SECRET ||
        !env.MICROSOFT_REDIRECT_URI
      ) {
        return json(
          { error: "Microsoft OAuth не е конфигуриран." },
          503
        );
      }

      const stateValue = url.searchParams.get("state");

      if (!stateValue) {
        return json({ error: "Липсва OAuth state." }, 400);
      }

      try {
        const oauthState = await env.DB.prepare(`
          SELECT user_id, email, code_verifier
          FROM microsoft_oauth_states
          WHERE state = ?
            AND expires_at > ?
        `)
          .bind(stateValue, Date.now())
          .first();

        if (!oauthState) {
          return json(
            { error: "OAuth сесията е невалидна или е изтекла." },
            400
          );
        }

        await env.DB.prepare(`
          DELETE FROM microsoft_oauth_states
          WHERE state = ?
        `)
          .bind(stateValue)
          .run();

        if (!oauthState) {
          return json(
            { error: "OAuth сесията е невалидна или е изтекла." },
            400
          );
        }

        const oauthError = url.searchParams.get("error");
        if (oauthError) {
          return json(
            { error: "Microsoft отказа удостоверяването." },
            400
          );
        }

        const code = url.searchParams.get("code");
        if (!code) {
          return json(
            { error: "Липсва authorization code." },
            400
          );
        }

        const tokenResponse = await fetch(
          "https://login.microsoftonline.com/common/oauth2/v2.0/token",
          {
            method: "POST",
            headers: {
              "Content-Type": "application/x-www-form-urlencoded"
            },
            body: new URLSearchParams({
              client_id: env.MICROSOFT_CLIENT_ID,
              client_secret: env.MICROSOFT_CLIENT_SECRET,
              code,
              redirect_uri: env.MICROSOFT_REDIRECT_URI,
              grant_type: "authorization_code",
              code_verifier: oauthState.code_verifier
            })
          }
        );

        if (!tokenResponse.ok) {
          return json(
            { error: "Microsoft не успя да издаде токен." },
            502
          );
        }

        const tokenData = await tokenResponse.json();

        if (
          typeof tokenData.access_token !== "string" ||
          typeof tokenData.refresh_token !== "string" ||
          typeof tokenData.expires_in !== "number"
        ) {
          return json(
            { error: "Microsoft върна невалиден token response." },
            502
          );
        }

        const graphResponse = await fetchGraphWithRetry(
          "https://graph.microsoft.com/v1.0/me?$select=id,mail,userPrincipalName",
          {
            headers: {
              Authorization: `Bearer ${tokenData.access_token}`
            }
          }
        );

        if (!graphResponse.ok) {
          return json(
            { error: "Неуспешна проверка на Microsoft профила." },
            502
          );
        }

        const microsoftProfile = await graphResponse.json();
        const microsoftEmail = (
          microsoftProfile.mail ||
          microsoftProfile.userPrincipalName ||
          ""
        )
          .trim()
          .toLowerCase();

        if (!microsoftEmail || microsoftEmail !== oauthState.email) {
          return json(
            { error: "Microsoft имейлът не съвпада с подадения имейл." },
            403
          );
        }

        const user = await env.DB.prepare(`
          SELECT id
          FROM users
          WHERE id = ?
            AND lower(microsoft_email) = ?
          LIMIT 1
        `)
          .bind(oauthState.user_id, oauthState.email)
          .first();

        if (!user) {
          return json(
            { error: "Не е намерен съответстващ потребителски акаунт." },
            404
          );
        }

        const existingTokenOwner = await env.DB.prepare(`
          SELECT user_id
          FROM microsoft_tokens
          WHERE lower(microsoft_email) = ?
            AND user_id != ?
          LIMIT 1
        `)
          .bind(oauthState.email, oauthState.user_id)
          .first();

        if (existingTokenOwner) {
          return json(
            { error: "Този Microsoft акаунт вече е свързан с друг потребител." },
            409
          );
        }

        await env.DB.prepare(`
          INSERT INTO microsoft_tokens (
            user_id,
            microsoft_email,
            microsoft_subject,
            access_token,
            refresh_token,
            expires_at,
            updated_at
          )
          VALUES (?, ?, ?, ?, ?, ?, ?)
          ON CONFLICT(user_id) DO UPDATE SET
            microsoft_email = excluded.microsoft_email,
            microsoft_subject = excluded.microsoft_subject,
            access_token = excluded.access_token,
            refresh_token = excluded.refresh_token,
            expires_at = excluded.expires_at,
            updated_at = excluded.updated_at
        `)
          .bind(
            oauthState.user_id,
            microsoftEmail,
            microsoftProfile.id || null,
            tokenData.access_token,
            tokenData.refresh_token,
            Date.now() + tokenData.expires_in * 1000,
            new Date().toISOString()
          )
          .run();

        return Response.redirect(
          "https://nobohjj.github.io/edunex/auth.html?microsoftConnected=1#login",
          302
        );
      } catch {
        return json(
          { error: "Възникна грешка при Microsoft OAuth callback." },
          500
        );
      }
    }

    if (request.method === "POST" && url.pathname === "/api/dify/chat") {
      const body = await readBody();

      if (!body || typeof body.message !== "string" || !body.message.trim()) {
        return json({ error: "Липсва съобщение." }, 400);
      }

      if (typeof body.userId !== "string" || !body.userId.trim()) {
        return json({ error: "Липсва потребител." }, 400);
      }

      if (!env.DIFY_API_KEY) {
        return json({ error: "Dify API ключът не е конфигуриран." }, 503);
      }

      try {
        const response = await fetch("https://api.dify.ai/v1/chat-messages", {
          method: "POST",
          headers: {
            Authorization: `Bearer ${env.DIFY_API_KEY}`,
            "Content-Type": "application/json"
          },
          body: JSON.stringify({
            inputs: {},
            query: body.message,
            response_mode: "blocking",
            conversation_id: "",
            user: body.userId.trim()
          })
        });

        const result = await response.json();

        if (!response.ok) {
          return json(
            { error: result.message || "Грешка при заявката към Dify." },
            response.status
          );
        }

        return json({ answer: result.answer });
      } catch {
        return json({ error: "Възникна грешка при заявката към Dify." }, 500);
      }
    }

    if (request.method === "GET" && url.pathname === "/api/tasks") {
      const userId = url.searchParams.get("userId");

      if (!userId || !userId.trim()) {
        return json({ error: "Липсва потребител." }, 400);
      }

      try {
        const result = await env.DB.prepare(`
          SELECT *
          FROM tasks
          WHERE user_id = ?
          ORDER BY created_at DESC
        `)
          .bind(userId.trim())
          .all();

        return json({ tasks: result.results });
      } catch {
        return json(
          { error: "Възникна грешка при зареждане на задачите." },
          500
        );
      }
    }

    if (request.method === "POST" && url.pathname === "/api/tasks") {
      const body = await readBody();

      if (typeof body?.title !== "string" || !body.title.trim()) {
        return json({ error: "Липсва заглавие на задачата." }, 400);
      }

      if (typeof body.userId !== "string" || !body.userId.trim()) {
        return json({ error: "Липсва потребител." }, 400);
      }

      try {
        const user = await env.DB.prepare(`
          SELECT id
          FROM users
          WHERE id = ?
          LIMIT 1
        `)
          .bind(body.userId.trim())
          .first();

        if (!user) {
          return json({ error: "Потребителят не съществува." }, 404);
        }

        await env.DB.prepare(`
          INSERT INTO tasks (id, user_id, title, status, created_at)
          VALUES (?, ?, ?, ?, ?)
        `)
          .bind(
            crypto.randomUUID(),
            body.userId.trim(),
            body.title.trim(),
            "todo",
            new Date().toISOString()
          )
          .run();

        return json({ success: true });
      } catch {
        return json(
          { error: "Възникна грешка при създаване на задачата." },
          500
        );
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/todo/lists"
    ) {
      const body = await readBody();
      const userId =
        typeof body?.userId === "string" ? body.userId.trim() : "";
      const displayName =
        typeof body?.displayName === "string" ? body.displayName.trim() : "";

      if (!userId || !displayName || displayName.length > 255) {
        return json(
          { error: "Въведете име на списъка до 255 символа." },
          400
        );
      }

      try {
        const tokenRecord = await env.DB.prepare(`
          SELECT access_token, refresh_token, expires_at
          FROM microsoft_tokens
          WHERE user_id = ?
          LIMIT 1
        `)
          .bind(userId)
          .first();

        if (!tokenRecord) {
          return json({ error: "Няма свързан Microsoft акаунт." }, 404);
        }

        const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);

        const graphResponse = await fetchMicrosoftGraph(
          userId,
          "https://graph.microsoft.com/v1.0/me/todo/lists",
          {
            method: "POST",
            headers: {
              Authorization: `Bearer ${accessToken}`,
              "Content-Type": "application/json"
            },
            body: JSON.stringify({ displayName })
          },
          accessToken
        );
        const result = await graphResponse.json();

        if (!graphResponse.ok) {
          const status =
            graphResponse.status === 429 ? 503 : graphResponse.status;
          return json(
            {
              error:
                graphResponse.status === 429
                  ? "Microsoft To Do временно ограничи заявките. Изчакайте малко и опитайте отново."
                  : result.error?.message ||
                  "Неуспешно създаване на Microsoft To Do списък.",
              ...(graphResponse.status === 429
                ? { retryAfterSeconds: getRetryAfterSeconds(graphResponse) }
                : {})
            },
            status
          );
        }

        return json({ list: result }, 201);
      } catch (error) {
        return microsoftTodoErrorResponse(
          error,
          "Възникна грешка при създаване на списък."
        );
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/todo/lists"
    ) {
      const userId = url.searchParams.get("userId");

      if (!userId || !userId.trim()) {
        return json(
          {
            error: "Липсва потребител."
          },
          400
        );
      }

      try {
        const tokenRecord =
          await env.DB.prepare(`
            SELECT access_token, refresh_token, expires_at
            FROM microsoft_tokens
            WHERE user_id = ?
            LIMIT 1
          `)
            .bind(userId.trim())
            .first();

        if (!tokenRecord) {
          return json(
            {
              error: "Няма свързан Microsoft акаунт."
            },
            404
          );
        }

        const accessToken = await getMicrosoftAccessToken(userId.trim(), tokenRecord);

        const graphResponse =
          await fetchMicrosoftGraph(
            userId.trim(),
            "https://graph.microsoft.com/v1.0/me/todo/lists",
            {
              headers: {
                Authorization:
                  `Bearer ${accessToken}`
              }
            },
            accessToken
          );

        const result =
          await graphResponse.json();

        if (!graphResponse.ok) {
          const status =
            graphResponse.status === 429 ? 503 : graphResponse.status;
          return json(
            {
              error:
                graphResponse.status === 429
                  ? "Microsoft To Do временно ограничи заявките. Изчакайте малко и опитайте отново."
                  : result.error?.message || "Microsoft Graph грешка.",
              ...(graphResponse.status === 429
                ? { retryAfterSeconds: getRetryAfterSeconds(graphResponse) }
                : {})
            },
            status
          );
        }

        return json({
          lists: result.value || []
        });
      } catch (error) {
        return microsoftTodoErrorResponse(
          error,
          "Неуспешно зареждане на Microsoft To Do списъците."
        );
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/todo/tasks"
    ) {
      const body = await readBody();
      const userId =
        typeof body?.userId === "string" ? body.userId.trim() : "";
      const listId =
        typeof body?.listId === "string" ? body.listId.trim() : "";
      const title =
        typeof body?.title === "string" ? body.title.trim() : "";

      if (!userId || !listId || !title || title.length > 255) {
        return json(
          { error: "Изберете списък и въведете задача до 255 символа." },
          400
        );
      }

      try {
        const tokenRecord = await env.DB.prepare(`
          SELECT access_token, refresh_token, expires_at
          FROM microsoft_tokens
          WHERE user_id = ?
          LIMIT 1
        `)
          .bind(userId)
          .first();

        if (!tokenRecord) {
          return json({ error: "Няма свързан Microsoft акаунт." }, 404);
        }

        const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
        const graphResponse = await fetchMicrosoftGraph(
          userId,
          `https://graph.microsoft.com/v1.0/me/todo/lists/${encodeURIComponent(listId)}/tasks`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ title })
          },
          accessToken
        );
        const result = await graphResponse.json();

        if (!graphResponse.ok) {
          const status = graphResponse.status === 429 ? 503 : graphResponse.status;
          return json(
            {
              error:
                graphResponse.status === 429
                  ? "Microsoft To Do временно ограничи заявките. Изчакайте малко и опитайте отново."
                  : result.error?.message ||
                  "Неуспешно създаване на Microsoft To Do задача.",
              ...(graphResponse.status === 429
                ? { retryAfterSeconds: getRetryAfterSeconds(graphResponse) }
                : {})
            },
            status
          );
        }

        return json({ task: result }, 201);
      } catch (error) {
        return microsoftTodoErrorResponse(
          error,
          "Възникна грешка при създаване на задача."
        );
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/todo/tasks/status"
    ) {
      const body = await readBody();
      const userId =
        typeof body?.userId === "string" ? body.userId.trim() : "";
      const listId =
        typeof body?.listId === "string" ? body.listId.trim() : "";
      const taskId =
        typeof body?.taskId === "string" ? body.taskId.trim() : "";
      const taskStatus = body?.status;

      if (
        !userId ||
        !listId ||
        !taskId ||
        !["completed", "notStarted"].includes(taskStatus)
      ) {
        return json({ error: "Невалидни данни за промяна на задачата." }, 400);
      }

      try {
        const tokenRecord = await env.DB.prepare(`
          SELECT access_token, refresh_token, expires_at
          FROM microsoft_tokens
          WHERE user_id = ?
          LIMIT 1
        `)
          .bind(userId)
          .first();

        if (!tokenRecord) {
          return json({ error: "Няма свързан Microsoft акаунт." }, 404);
        }

        const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
        const graphResponse = await fetchMicrosoftGraph(
          userId,
          `https://graph.microsoft.com/v1.0/me/todo/lists/${encodeURIComponent(listId)}/tasks/${encodeURIComponent(taskId)}`,
          {
            method: "PATCH",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ status: taskStatus })
          },
          accessToken
        );
        const result =
          graphResponse.status === 204 ? null : await graphResponse.json();

        if (!graphResponse.ok) {
          const status = graphResponse.status === 429 ? 503 : graphResponse.status;
          return json(
            {
              error:
                graphResponse.status === 429
                  ? "Microsoft To Do временно ограничи заявките. Изчакайте малко и опитайте отново."
                  : result?.error?.message ||
                  "Неуспешна промяна на статуса на задачата.",
              ...(graphResponse.status === 429
                ? { retryAfterSeconds: getRetryAfterSeconds(graphResponse) }
                : {})
            },
            status
          );
        }

        return json({ success: true, task: result });
      } catch (error) {
        return microsoftTodoErrorResponse(
          error,
          "Възникна грешка при промяна на задачата."
        );
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/todo/tasks/delete"
    ) {
      const body = await readBody();
      const userId =
        typeof body?.userId === "string" ? body.userId.trim() : "";
      const listId =
        typeof body?.listId === "string" ? body.listId.trim() : "";
      const taskId =
        typeof body?.taskId === "string" ? body.taskId.trim() : "";

      if (!userId || !listId || !taskId) {
        return json({ error: "Липсват данни за изтриване на задачата." }, 400);
      }

      try {
        const tokenRecord = await env.DB.prepare(`
      SELECT access_token, refresh_token, expires_at
      FROM microsoft_tokens
      WHERE user_id = ?
      LIMIT 1
    `)
          .bind(userId)
          .first();

        if (!tokenRecord) {
          return json({ error: "Няма свързан Microsoft акаунт." }, 404);
        }

        const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
        const graphResponse = await fetchMicrosoftGraph(
          userId,
          `https://graph.microsoft.com/v1.0/me/todo/lists/${encodeURIComponent(listId)}/tasks/${encodeURIComponent(taskId)}`,
          { method: "DELETE" },
          accessToken
        );

        if (!graphResponse.ok) {
          const result = await graphResponse.json();
          const status =
            graphResponse.status === 429 ? 503 : graphResponse.status;

          return json(
            {
              error:
                graphResponse.status === 429
                  ? "Microsoft To Do временно ограничи заявките. Изчакайте малко и опитайте отново."
                  : result.error?.message ||
                  "Неуспешно изтриване на задачата.",
              ...(graphResponse.status === 429
                ? { retryAfterSeconds: getRetryAfterSeconds(graphResponse) }
                : {})
            },
            status
          );
        }

        return json({ success: true });
      } catch (error) {
        return microsoftTodoErrorResponse(
          error,
          "Възникна грешка при изтриване на задачата."
        );
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/todo/tasks"
    ) {
      const userId = url.searchParams.get("userId");
      const listId = url.searchParams.get("listId");
      if (!userId || !listId) {
        return json({ error: "Липсват параметри." }, 400);
      }

      try {
        const tokenRecord = await env.DB.prepare(`
          SELECT access_token, refresh_token, expires_at
          FROM microsoft_tokens
          WHERE user_id = ?
          LIMIT 1
        `)
          .bind(userId)
          .first();
        if (!tokenRecord) {
          return json({ error: "Няма свързан Microsoft акаунт." }, 404);
        }

        const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
        const graphResponse = await fetchMicrosoftGraph(
          userId,
          `https://graph.microsoft.com/v1.0/me/todo/lists/${encodeURIComponent(listId)}/tasks`,
          { headers: { Authorization: `Bearer ${accessToken}` } },
          accessToken
        );
        const result = await graphResponse.json();
        if (!graphResponse.ok) {
          const status = graphResponse.status === 429 ? 503 : graphResponse.status;
          return json(
            {
              error:
                graphResponse.status === 429
                  ? "Microsoft To Do временно ограничи заявките. Изчакайте малко и опитайте отново."
                  : result.error?.message,
              ...(graphResponse.status === 429
                ? { retryAfterSeconds: getRetryAfterSeconds(graphResponse) }
                : {})
            },
            status
          );
        }
        return json({ tasks: result.value || [] });
      } catch (error) {
        return microsoftTodoErrorResponse(error, "Неуспешно зареждане на задачите.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/excel/files"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);

      try {
        const result = await getDriveFiles(userId);
        return json(result);
      } catch (error) {
        return excelErrorResponse(error, "Неуспешно зареждане на OneDrive файловете.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/excel/workbooks"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);

      try {
        const { files, truncated } = await getDriveFiles(userId);
        const workbooks = files.filter((file) =>
          /\.(xlsx|xlsm|xlsb)$/i.test(file.name || "")
        );
        return json({ workbooks, truncated });
      } catch (error) {
        return excelErrorResponse(error, "Неуспешно зареждане на Excel работните книги.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/excel/worksheets"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const workbookId = url.searchParams.get("workbookId")?.trim();
      if (!userId || !workbookId) {
        return json({ error: "Липсват данни за работната книга." }, 400);
      }

      try {
        const worksheets = await withExcelWorkbook(
          userId,
          workbookId,
          false,
          async ({ workbookUrl, sessionId, accessToken }) => {
            const response = await excelWorkbookRequest(
              userId,
              workbookUrl,
              sessionId,
              accessToken,
              "/worksheets"
            );
            const result = await excelGraphResult(
              response,
              "Неуспешно зареждане на работните листове."
            );
            return result.value || [];
          }
        );
        return json({ worksheets });
      } catch (error) {
        return excelErrorResponse(error, "Неуспешно зареждане на работните листове.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/excel/worksheets"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const workbookId = typeof body?.workbookId === "string" ? body.workbookId.trim() : "";
      const name = typeof body?.name === "string" ? body.name.trim() : "";
      if (
        !userId ||
        !workbookId ||
        !name ||
        name.length > 31 ||
        /[\[\]:*?/\\]/.test(name) ||
        name.startsWith("'") ||
        name.endsWith("'")
      ) {
        return json({ error: "Въведи валидно име на работния лист (до 31 символа)." }, 400);
      }

      try {
        const worksheet = await withExcelWorkbook(
          userId,
          workbookId,
          true,
          async ({ workbookUrl, sessionId, accessToken }) => {
            const response = await excelWorkbookRequest(
              userId,
              workbookUrl,
              sessionId,
              accessToken,
              "/worksheets/add",
              {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ name })
              }
            );
            return excelGraphResult(response, "Неуспешно създаване на работен лист.");
          }
        );
        return json({ success: true, worksheet }, 201);
      } catch (error) {
        return excelErrorResponse(error, "Неуспешно създаване на работен лист.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/excel/read"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const workbookId = typeof body?.workbookId === "string" ? body.workbookId.trim() : "";
      const worksheetId = typeof body?.worksheetId === "string" ? body.worksheetId.trim() : "";
      const address = typeof body?.address === "string" ? body.address.trim().toUpperCase() : "";
      if (!userId || !workbookId || !worksheetId || (address && !isValidExcelAddress(address))) {
        return json({ error: "Избери работна книга и лист и въведи валиден диапазон." }, 400);
      }
      if (address && getExcelAddressCellCount(address) > 20000) {
        return json({ error: "Диапазонът е твърде голям за прочитане (максимум 20000 клетки)." }, 413);
      }

      try {
        const data = await withExcelWorkbook(
          userId,
          workbookId,
          false,
          async ({ workbookUrl, sessionId, accessToken }) => {
            const path = address
              ? `/range(address='${address}')`
              : "/usedRange(valuesOnly=true)";
            const response = await excelWorkbookRequest(
              userId,
              workbookUrl,
              sessionId,
              accessToken,
              `/worksheets/${encodeURIComponent(worksheetId)}${path}`
            );
            const result = await excelGraphResult(response, "Неуспешно прочитане на данните от листа.");
            const values = Array.isArray(result.values) ? result.values : [];
            const cellCount = values.reduce(
              (total, row) => total + (Array.isArray(row) ? row.length : 0),
              0
            );
            if (cellCount > 20000) {
              const error = new Error(
                "Използваният диапазон е твърде голям за прочитане. Въведи по-малък диапазон."
              );
              error.httpStatus = 413;
              throw error;
            }
            return { values, address: result.address || address };
          }
        );
        return json(data);
      } catch (error) {
        return excelErrorResponse(error, "Неуспешно прочитане на данните от листа.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/excel/write"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const workbookId = typeof body?.workbookId === "string" ? body.workbookId.trim() : "";
      const worksheetId = typeof body?.worksheetId === "string" ? body.worksheetId.trim() : "";
      const address = typeof body?.address === "string" ? body.address.trim().toUpperCase() : "";
      const values = body?.values;
      const cellCount = Array.isArray(values)
        ? values.reduce((total, row) => total + (Array.isArray(row) ? row.length : 0), 0)
        : 0;
      const rowWidth = Array.isArray(values?.[0]) ? values[0].length : 0;
      const valuesValid =
        Array.isArray(values) &&
        values.length > 0 &&
        rowWidth > 0 &&
        values.every((row) =>
          Array.isArray(row) &&
          row.length === rowWidth &&
          row.every((value) =>
            value === null ||
            typeof value === "string" ||
            typeof value === "number" ||
            typeof value === "boolean"
          )
        );
      if (!userId || !workbookId || !worksheetId || !isValidExcelAddress(address, false) || !valuesValid || cellCount > 5000) {
        return json({ error: "Невалидни данни за запис (максимум 5000 клетки)." }, 400);
      }

      try {
        await withExcelWorkbook(
          userId,
          workbookId,
          true,
          async ({ workbookUrl, sessionId, accessToken }) => {
            const response = await excelWorkbookRequest(
              userId,
              workbookUrl,
              sessionId,
              accessToken,
              `/worksheets/${encodeURIComponent(worksheetId)}/range(address='${address}')`,
              {
                method: "PATCH",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ values })
              }
            );
            await excelGraphResult(response, "Неуспешен запис на данните в работния лист.");
          }
        );
        return json({ success: true, address });
      } catch (error) {
        return excelErrorResponse(error, "Неуспешен запис на данните в работния лист.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/excel/clear"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const workbookId = typeof body?.workbookId === "string" ? body.workbookId.trim() : "";
      const worksheetId = typeof body?.worksheetId === "string" ? body.worksheetId.trim() : "";
      const address = typeof body?.address === "string" ? body.address.trim().toUpperCase() : "";
      if (!userId || !workbookId || !worksheetId || !isValidExcelAddress(address)) {
        return json({ error: "Избери работна книга, лист и валиден диапазон." }, 400);
      }
      if (getExcelAddressCellCount(address) > 100000) {
        return json({ error: "Диапазонът е твърде голям за изчистване (максимум 100000 клетки)." }, 413);
      }

      try {
        await withExcelWorkbook(
          userId,
          workbookId,
          true,
          async ({ workbookUrl, sessionId, accessToken }) => {
            const response = await excelWorkbookRequest(
              userId,
              workbookUrl,
              sessionId,
              accessToken,
              `/worksheets/${encodeURIComponent(worksheetId)}/range(address='${address}')/clear`,
              {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ applyTo: "Contents" })
              }
            );
            await excelGraphResult(response, "Неуспешно изчистване на диапазона.");
          }
        );
        return json({ success: true, address });
      } catch (error) {
        return excelErrorResponse(error, "Неуспешно изчистване на диапазона.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/excel/search"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const workbookId = typeof body?.workbookId === "string" ? body.workbookId.trim() : "";
      const worksheetId = typeof body?.worksheetId === "string" ? body.worksheetId.trim() : "";
      const query = typeof body?.query === "string" ? body.query.trim() : "";
      const address = typeof body?.address === "string" ? body.address.trim().toUpperCase() : "";
      if (!userId || !workbookId || !worksheetId || !query || (address && !isValidExcelAddress(address))) {
        return json({ error: "Въведи текст за търсене и избери работна книга и лист." }, 400);
      }
      if (address && getExcelAddressCellCount(address) > 50000) {
        return json({ error: "Диапазонът е твърде голям за търсене (максимум 50000 клетки)." }, 413);
      }

      try {
        const result = await withExcelWorkbook(
          userId,
          workbookId,
          false,
          async ({ workbookUrl, sessionId, accessToken }) => {
            const rangePath = address
              ? `/range(address='${address}')`
              : "/usedRange(valuesOnly=true)";
            const response = await excelWorkbookRequest(
              userId,
              workbookUrl,
              sessionId,
              accessToken,
              `/worksheets/${encodeURIComponent(worksheetId)}${rangePath}`
            );
            const data = await excelGraphResult(response, "Неуспешно търсене в работния лист.");
            const values = Array.isArray(data.values) ? data.values : [];
            const columnCount = values.reduce(
              (maximum, row) => Math.max(maximum, Array.isArray(row) ? row.length : 0),
              0
            );
            const cellCount = values.length * columnCount;
            if (cellCount > 50000) {
              const error = new Error("Използваният диапазон е твърде голям за търсене. Въведи по-малък диапазон.");
              error.httpStatus = 413;
              throw error;
            }

            const rangeAddress = (data.address || address || "").split("!").pop();
            const firstCell = /^\$?([A-Z]{1,3})\$?(\d+)/i.exec(rangeAddress);
            let startColumn = 1;
            let startRow = 1;
            if (firstCell) {
              startColumn = firstCell[1].toUpperCase().split("").reduce(
                (total, character) => total * 26 + character.charCodeAt(0) - 64,
                0
              );
              startRow = Number(firstCell[2]);
            }
            const columnName = (columnNumber) => {
              let value = columnNumber;
              let label = "";
              while (value > 0) {
                const remainder = (value - 1) % 26;
                label = String.fromCharCode(65 + remainder) + label;
                value = Math.floor((value - 1) / 26);
              }
              return label;
            };
            const matches = [];
            let truncated = false;
            const needle = query.toLowerCase();

            for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
              const row = Array.isArray(values[rowIndex]) ? values[rowIndex] : [];
              for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
                const value = row[columnIndex];
                if (value !== null && value !== undefined && String(value).toLowerCase().includes(needle)) {
                  if (matches.length === 100) {
                    truncated = true;
                    break;
                  }
                  matches.push({
                    address: `${columnName(startColumn + columnIndex)}${startRow + rowIndex}`,
                    row: startRow + rowIndex,
                    column: columnName(startColumn + columnIndex),
                    value: String(value)
                  });
                }
              }
              if (truncated) break;
            }
            return { matches, truncated };
          }
        );
        return json(result);
      } catch (error) {
        return excelErrorResponse(error, "Неуспешно търсене в работния лист.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/outlook/messages"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      const query = new URLSearchParams({
        "$select": "id,subject,from,toRecipients,receivedDateTime,isRead,hasAttachments,importance,flag,bodyPreview",
        "$top": "50",
        "$orderby": "receivedDateTime desc"
      });

      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/me/mailFolders/inbox/messages?${query}`
        );
        return json({ messages: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на входящите имейли.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/outlook/message"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const messageId = url.searchParams.get("messageId")?.trim();
      if (!userId || !messageId) {
        return json({ error: "Липсва избран имейл." }, 400);
      }

      try {
        const query = new URLSearchParams({
          "$select": "id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,hasAttachments,importance,flag,body,webLink",
          "$expand": "attachments($select=id,name,contentType,size,isInline)"
        });
        const message = await requestMicrosoftGraphApi(
          userId,
          `/me/messages/${encodeURIComponent(messageId)}?${query}`
        );
        return json({ message });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на имейла.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/outlook/attachment"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const messageId = url.searchParams.get("messageId")?.trim();
      const attachmentId = url.searchParams.get("attachmentId")?.trim();
      if (!userId || !messageId || !attachmentId) {
        return json({ error: "Липсват данни за прикачения файл." }, 400);
      }

      try {
        const attachment = await requestMicrosoftGraphApi(
          userId,
          `/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`
        );
        if (
          attachment?.["@odata.type"] !== "#microsoft.graph.fileAttachment" ||
          typeof attachment.contentBytes !== "string"
        ) {
          return json({ error: "Този тип прикачен файл не може да бъде изтеглен." }, 415);
        }
        if (attachment.size > 5 * 1024 * 1024) {
          return json({ error: "Файлът е твърде голям за изтегляне през EduNex (максимум 5 MB)." }, 413);
        }
        return json({
          name: attachment.name || "attachment",
          contentType: attachment.contentType || "application/octet-stream",
          contentBytes: attachment.contentBytes
        });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изтегляне на прикачения файл.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/outlook/send"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const to = Array.isArray(body?.to) ? body.to : [];
      const subject = typeof body?.subject === "string" ? body.subject.trim() : "";
      const messageBody = typeof body?.body === "string" ? body.body : "";
      const emailPattern = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
      if (
        !userId ||
        !to.length ||
        to.length > 50 ||
        to.some((address) => typeof address !== "string" || !emailPattern.test(address.trim())) ||
        !subject ||
        subject.length > 255 ||
        !messageBody ||
        messageBody.length > 100000
      ) {
        return json({ error: "Провери получателите, темата и съдържанието на имейла." }, 400);
      }

      try {
        await requestMicrosoftGraphApi(userId, "/me/sendMail", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            message: {
              subject,
              body: { contentType: "Text", content: messageBody },
              toRecipients: to.map((address) => ({
                emailAddress: { address: address.trim() }
              }))
            },
            saveToSentItems: true
          })
        });
        return json({ success: true }, 202);
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изпращане на имейла.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/outlook/drafts"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      const query = new URLSearchParams({
        "$select": "id,subject,toRecipients,lastModifiedDateTime,bodyPreview,hasAttachments",
        "$top": "50",
        "$orderby": "lastModifiedDateTime desc"
      });

      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/me/mailFolders/drafts/messages?${query}`
        );
        return json({ drafts: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на черновите.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/outlook/drafts"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const to = Array.isArray(body?.to) ? body.to : [];
      const subject = typeof body?.subject === "string" ? body.subject.trim() : "";
      const messageBody = typeof body?.body === "string" ? body.body : "";
      const emailPattern = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
      if (
        !userId ||
        to.length > 50 ||
        to.some((address) => typeof address !== "string" || !emailPattern.test(address.trim())) ||
        !subject ||
        subject.length > 255 ||
        messageBody.length > 100000
      ) {
        return json({ error: "Провери получателите, темата и съдържанието на черновата." }, 400);
      }

      try {
        const draft = await requestMicrosoftGraphApi(userId, "/me/messages", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            subject,
            body: { contentType: "Text", content: messageBody },
            toRecipients: to.map((address) => ({
              emailAddress: { address: address.trim() }
            }))
          })
        });
        return json({ draft }, 201);
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно запазване на черновата.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/outlook/drafts/send"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const messageId = typeof body?.messageId === "string" ? body.messageId.trim() : "";
      if (!userId || !messageId) {
        return json({ error: "Липсва избрана чернова." }, 400);
      }

      try {
        await requestMicrosoftGraphApi(
          userId,
          `/me/messages/${encodeURIComponent(messageId)}/send`,
          { method: "POST" }
        );
        return json({ success: true }, 202);
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изпращане на черновата.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/outlook/drafts/attachment"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const messageId = typeof body?.messageId === "string" ? body.messageId.trim() : "";
      const name = typeof body?.name === "string" ? body.name.trim() : "";
      const contentType = typeof body?.contentType === "string"
        ? body.contentType
        : "application/octet-stream";
      const contentBytes = typeof body?.contentBytes === "string" ? body.contentBytes : "";
      if (
        !userId ||
        !messageId ||
        !name ||
        name.length > 255 ||
        !contentBytes ||
        contentBytes.length > 4 * 1024 * 1024
      ) {
        return json({ error: "Избери файл до 3 MB и чернова." }, 400);
      }

      try {
        const attachment = await requestMicrosoftGraphApi(
          userId,
          `/me/messages/${encodeURIComponent(messageId)}/attachments`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              "@odata.type": "#microsoft.graph.fileAttachment",
              name,
              contentType,
              contentBytes
            })
          }
        );
        return json({ attachment }, 201);
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно добавяне на прикачения файл.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/outlook/messages/flag"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const messageId = typeof body?.messageId === "string" ? body.messageId.trim() : "";
      if (!userId || !messageId || typeof body?.flagged !== "boolean") {
        return json({ error: "Липсват данни за маркиране на имейла." }, 400);
      }

      try {
        await requestMicrosoftGraphApi(
          userId,
          `/me/messages/${encodeURIComponent(messageId)}`,
          {
            method: "PATCH",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              flag: { flagStatus: body.flagged ? "flagged" : "notFlagged" }
            })
          }
        );
        return json({ success: true, flagged: body.flagged });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно променяне на флага на имейла.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/outlook/messages/priority"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const messageId = typeof body?.messageId === "string" ? body.messageId.trim() : "";
      if (!userId || !messageId || typeof body?.prioritized !== "boolean") {
        return json({ error: "Липсват данни за промяна на важността на имейла." }, 400);
      }

      try {
        await requestMicrosoftGraphApi(
          userId,
          `/me/messages/${encodeURIComponent(messageId)}`,
          {
            method: "PATCH",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              importance: body.prioritized ? "high" : "normal"
            })
          }
        );
        return json({ success: true, prioritized: body.prioritized });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно променяне на важността на имейла.");
      }
    }

    if (
      request.method === "DELETE" &&
      url.pathname === "/api/microsoft/outlook/message"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const messageId = url.searchParams.get("messageId")?.trim();
      if (!userId || !messageId) {
        return json({ error: "Липсва избран имейл." }, 400);
      }

      try {
        await requestMicrosoftGraphApi(
          userId,
          `/me/messages/${encodeURIComponent(messageId)}`,
          { method: "DELETE" }
        );
        return json({ success: true });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изтриване на имейла.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/calendar/groups"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);

      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          "/me/calendarGroups?$select=id,name,classId&$top=100"
        );
        return json({ groups: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на календарните групи.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/calendar/calendars"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const groupId = url.searchParams.get("groupId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      const path = groupId
        ? `/me/calendarGroups/${encodeURIComponent(groupId)}/calendars`
        : "/me/calendars";

      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `${path}?$select=id,name,owner,canEdit,canShare&$top=100`
        );
        return json({ calendars: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на календарите.");
      }
    }

    if (
      request.method === "GET" &&
      [
        "/api/microsoft/calendar/events",
        "/api/microsoft/calendar/events/search"
      ].includes(url.pathname)
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const calendarId = url.searchParams.get("calendarId")?.trim();
      const startDateTime = url.searchParams.get("startDateTime")?.trim();
      const endDateTime = url.searchParams.get("endDateTime")?.trim();
      const searchQuery = url.searchParams.get("query")?.trim() || "";
      const startDate = Date.parse(startDateTime || "");
      const endDate = Date.parse(endDateTime || "");
      if (
        !userId ||
        !Number.isFinite(startDate) ||
        !Number.isFinite(endDate) ||
        endDate <= startDate ||
        endDate - startDate > 366 * 24 * 60 * 60 * 1000 ||
        (url.pathname.endsWith("/search") && !searchQuery)
      ) {
        return json({ error: "Въведи валиден календар и период до 366 дни." }, 400);
      }

      const query = new URLSearchParams({
        startDateTime,
        endDateTime,
        "$select": "id,subject,bodyPreview,start,end,location,organizer,isAllDay,webLink,showAs",
        "$orderby": "start/dateTime",
        "$top": "100"
      });
      const calendarPath = calendarId
        ? `/me/calendars/${encodeURIComponent(calendarId)}/calendarView`
        : "/me/calendarView";

      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `${calendarPath}?${query}`,
          { headers: { Prefer: 'outlook.timezone="UTC"' } }
        );
        let events = Array.isArray(result?.value) ? result.value : [];
        let truncated = Boolean(result?.["@odata.nextLink"]);
        if (searchQuery) {
          const needle = searchQuery.toLocaleLowerCase();
          events = events.filter((event) =>
            [
              event.subject,
              event.bodyPreview,
              event.location?.displayName,
              event.organizer?.emailAddress?.address
            ]
              .filter(Boolean)
              .some((value) => String(value).toLocaleLowerCase().includes(needle))
          );
        }
        return json({ events, truncated });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на календарните събития.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/calendar/schedule"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const schedules = Array.isArray(body?.schedules) ? body.schedules : [];
      const startDateTime = typeof body?.startDateTime === "string" ? body.startDateTime : "";
      const endDateTime = typeof body?.endDateTime === "string" ? body.endDateTime : "";
      if (
        !userId ||
        !schedules.length ||
        schedules.length > 20 ||
        schedules.some((email) => typeof email !== "string" || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email.trim())) ||
        !Number.isFinite(Date.parse(startDateTime)) ||
        !Number.isFinite(Date.parse(endDateTime)) ||
        Date.parse(endDateTime) <= Date.parse(startDateTime) ||
        Date.parse(endDateTime) - Date.parse(startDateTime) > 62 * 24 * 60 * 60 * 1000
      ) {
        return json({ error: "Провери имейлите и периода за проверка на заетостта." }, 400);
      }

      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          "/me/calendar/getSchedule",
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              schedules: schedules.map((email) => email.trim()),
              startTime: {
                dateTime: new Date(startDateTime).toISOString().replace(/Z$/, ""),
                timeZone: "UTC"
              },
              endTime: {
                dateTime: new Date(endDateTime).toISOString().replace(/Z$/, ""),
                timeZone: "UTC"
              },
              availabilityViewInterval: 30
            })
          }
        );
        return json({ schedules: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешна проверка на заетостта.");
      }
    }

    if (
      request.method === "POST" &&
      url.pathname === "/api/microsoft/calendar/events"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const calendarId = typeof body?.calendarId === "string" ? body.calendarId.trim() : "";
      const subject = typeof body?.subject === "string" ? body.subject.trim() : "";
      const startDateTime = typeof body?.startDateTime === "string" ? body.startDateTime : "";
      const endDateTime = typeof body?.endDateTime === "string" ? body.endDateTime : "";
      const location = typeof body?.location === "string" ? body.location.trim() : "";
      const eventBody = typeof body?.body === "string" ? body.body : "";
      if (
        !userId ||
        !subject ||
        subject.length > 255 ||
        !Number.isFinite(Date.parse(startDateTime)) ||
        !Number.isFinite(Date.parse(endDateTime)) ||
        Date.parse(endDateTime) <= Date.parse(startDateTime)
      ) {
        return json({ error: "Провери заглавието и началния и крайния час на събитието." }, 400);
      }

      const path = calendarId
        ? `/me/calendars/${encodeURIComponent(calendarId)}/events`
        : "/me/events";
      try {
        const event = await requestMicrosoftGraphApi(userId, path, {
          method: "POST",
          headers: { "Content-Type": "application/json", Prefer: 'outlook.timezone="UTC"' },
          body: JSON.stringify({
            subject,
            start: {
              dateTime: new Date(startDateTime).toISOString().replace(/Z$/, ""),
              timeZone: "UTC"
            },
            end: {
              dateTime: new Date(endDateTime).toISOString().replace(/Z$/, ""),
              timeZone: "UTC"
            },
            location: { displayName: location },
            body: { contentType: "Text", content: eventBody }
          })
        });
        return json({ event }, 201);
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно създаване на събитието.");
      }
    }

    if (
      request.method === "GET" &&
      url.pathname === "/api/microsoft/calendar/event"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const eventId = url.searchParams.get("eventId")?.trim();
      const calendarId = url.searchParams.get("calendarId")?.trim();
      if (!userId || !eventId) {
        return json({ error: "Липсва избрано събитие." }, 400);
      }

      try {
        const event = await requestMicrosoftGraphApi(
          userId,
          calendarId
            ? `/me/calendars/${encodeURIComponent(calendarId)}/events/${encodeURIComponent(eventId)}`
            : `/me/events/${encodeURIComponent(eventId)}`,
          { headers: { Prefer: 'outlook.timezone="UTC"' } }
        );
        return json({ event });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на събитието.");
      }
    }

    if (
      request.method === "PATCH" &&
      url.pathname === "/api/microsoft/calendar/event"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const eventId = typeof body?.eventId === "string" ? body.eventId.trim() : "";
      const calendarId = typeof body?.calendarId === "string" ? body.calendarId.trim() : "";
      const subject = typeof body?.subject === "string" ? body.subject.trim() : "";
      const startDateTime = typeof body?.startDateTime === "string" ? body.startDateTime : "";
      const endDateTime = typeof body?.endDateTime === "string" ? body.endDateTime : "";
      if (
        !userId ||
        !eventId ||
        !subject ||
        subject.length > 255 ||
        !Number.isFinite(Date.parse(startDateTime)) ||
        !Number.isFinite(Date.parse(endDateTime)) ||
        Date.parse(endDateTime) <= Date.parse(startDateTime)
      ) {
        return json({ error: "Провери данните за редактиране на събитието." }, 400);
      }

      try {
        const event = await requestMicrosoftGraphApi(
          userId,
          calendarId
            ? `/me/calendars/${encodeURIComponent(calendarId)}/events/${encodeURIComponent(eventId)}`
            : `/me/events/${encodeURIComponent(eventId)}`,
          {
            method: "PATCH",
            headers: { "Content-Type": "application/json", Prefer: 'outlook.timezone="UTC"' },
            body: JSON.stringify({
              subject,
              start: {
                dateTime: new Date(startDateTime).toISOString().replace(/Z$/, ""),
                timeZone: "UTC"
              },
              end: {
                dateTime: new Date(endDateTime).toISOString().replace(/Z$/, ""),
                timeZone: "UTC"
              },
              location: {
                displayName: typeof body.location === "string" ? body.location.trim() : ""
              },
              body: {
                contentType: "Text",
                content: typeof body.body === "string" ? body.body : ""
              }
            })
          }
        );
        return json({ success: true, event });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно редактиране на събитието.");
      }
    }

    if (
      request.method === "DELETE" &&
      url.pathname === "/api/microsoft/calendar/event"
    ) {
      const userId = url.searchParams.get("userId")?.trim();
      const eventId = url.searchParams.get("eventId")?.trim();
      const calendarId = url.searchParams.get("calendarId")?.trim();
      if (!userId || !eventId) {
        return json({ error: "Липсва избрано събитие." }, 400);
      }

      try {
        await requestMicrosoftGraphApi(
          userId,
          calendarId
            ? `/me/calendars/${encodeURIComponent(calendarId)}/events/${encodeURIComponent(eventId)}`
            : `/me/events/${encodeURIComponent(eventId)}`,
          { method: "DELETE" }
        );
        return json({ success: true });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изтриване на събитието.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/teams") {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          "/me/joinedTeams?$select=id,displayName,description&$top=100"
        );
        return json({ teams: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на Teams екипите.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/teams/channels") {
      const userId = url.searchParams.get("userId")?.trim();
      const teamId = url.searchParams.get("teamId")?.trim();
      if (!userId || !teamId) return json({ error: "Липсва екип или потребител." }, 400);
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/teams/${encodeURIComponent(teamId)}/channels?$select=id,displayName,description&$top=100`
        );
        return json({ channels: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на каналите.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/teams/channel/messages") {
      const userId = url.searchParams.get("userId")?.trim();
      const teamId = url.searchParams.get("teamId")?.trim();
      const channelId = url.searchParams.get("channelId")?.trim();
      if (!userId || !teamId || !channelId) {
        return json({ error: "Липсва екип, канал или потребител." }, 400);
      }
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/teams/${encodeURIComponent(teamId)}/channels/${encodeURIComponent(channelId)}/messages?$top=50`
        );
        return json({ messages: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на съобщенията в канала.");
      }
    }

    if (request.method === "POST" && url.pathname === "/api/microsoft/teams/channel/messages") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const teamId = typeof body?.teamId === "string" ? body.teamId.trim() : "";
      const channelId = typeof body?.channelId === "string" ? body.channelId.trim() : "";
      const content = typeof body?.body === "string" ? body.body.trim() : "";
      if (!userId || !teamId || !channelId || !content) {
        return json({ error: "Липсва екип, канал или текст на съобщението." }, 400);
      }
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/teams/${encodeURIComponent(teamId)}/channels/${encodeURIComponent(channelId)}/messages`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ body: { content } }),
          }
        );
        return json({ message: result });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изпращане на съобщението в канала.");
      }
    }

    if (request.method === "POST" && url.pathname === "/api/microsoft/teams/channel/messages/reply") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const teamId = typeof body?.teamId === "string" ? body.teamId.trim() : "";
      const channelId = typeof body?.channelId === "string" ? body.channelId.trim() : "";
      const messageId = typeof body?.messageId === "string" ? body.messageId.trim() : "";
      const content = typeof body?.body === "string" ? body.body.trim() : "";
      if (!userId || !teamId || !channelId || !messageId || !content) {
        return json({ error: "Липсват данни за отговора в канала." }, 400);
      }
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/teams/${encodeURIComponent(teamId)}/channels/${encodeURIComponent(channelId)}/messages/${encodeURIComponent(messageId)}/replies`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ body: { content } }),
          }
        );
        return json({ message: result });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изпращане на отговора в канала.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/teams/chats") {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          "/me/chats?$select=id,topic,chatType&$top=100&$expand=members($select=id,userId,displayName)"
        );
        return json({ chats: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на Teams чатове.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/teams/chat/messages") {
      const userId = url.searchParams.get("userId")?.trim();
      const chatId = url.searchParams.get("chatId")?.trim();
      if (!userId || !chatId) return json({ error: "Липсва чат или потребител." }, 400);
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/me/chats/${encodeURIComponent(chatId)}/messages?$top=50`
        );
        return json({ messages: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на съобщенията в чата.");
      }
    }

    if (request.method === "POST" && url.pathname === "/api/microsoft/teams/chat/messages") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const chatId = typeof body?.chatId === "string" ? body.chatId.trim() : "";
      const content = typeof body?.body === "string" ? body.body.trim() : "";
      if (!userId || !chatId || !content) {
        return json({ error: "Липсва чат или текст на съобщението." }, 400);
      }
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/me/chats/${encodeURIComponent(chatId)}/messages`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ body: { content } }),
          }
        );
        return json({ message: result });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изпращане на съобщението в чата.");
      }
    }

    if (request.method === "POST" && url.pathname === "/api/microsoft/teams/chat/messages/reply") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const chatId = typeof body?.chatId === "string" ? body.chatId.trim() : "";
      const messageId = typeof body?.messageId === "string" ? body.messageId.trim() : "";
      const content = typeof body?.body === "string" ? body.body.trim() : "";
      if (!userId || !chatId || !messageId || !content) {
        return json({ error: "Липсват данни за отговора в чата." }, 400);
      }
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/me/chats/${encodeURIComponent(chatId)}/messages`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ body: { content } }),
          }
        );
        return json({ message: result });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изпращане на отговора в чата.");
      }
    }

    if (request.method === "POST" && url.pathname === "/api/microsoft/teams/meetings") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const subject = typeof body?.subject === "string" ? body.subject.trim() : "";
      const startDateTime = typeof body?.startDateTime === "string" ? body.startDateTime : "";
      const endDateTime = typeof body?.endDateTime === "string" ? body.endDateTime : "";
      if (!userId || !subject || !Number.isFinite(Date.parse(startDateTime)) || !Number.isFinite(Date.parse(endDateTime)) || Date.parse(endDateTime) <= Date.parse(startDateTime)) {
        return json({ error: "Липсват валидни данни за Teams срещата." }, 400);
      }
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          "/me/onlineMeetings",
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              subject,
              startDateTime: new Date(startDateTime).toISOString(),
              endDateTime: new Date(endDateTime).toISOString(),
            }),
          }
        );
        return json({ meeting: result });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно създаване на Teams срещата.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/onedrive/items") {
      const userId = url.searchParams.get("userId")?.trim();
      const itemId = url.searchParams.get("itemId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      try {
        const path = itemId
          ? `/me/drive/items/${encodeURIComponent(itemId)}/children?$select=id,name,webUrl,size,lastModifiedDateTime,file,folder&$top=100`
          : "/me/drive/root/children?$select=id,name,webUrl,size,lastModifiedDateTime,file,folder&$top=100";
        const result = await requestMicrosoftGraphApi(userId, path);
        return json({ items: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на OneDrive папката.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/onedrive/recent") {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          "/me/drive/recent?$select=id,name,webUrl,size,lastModifiedDateTime,file,folder&$top=50"
        );
        return json({ items: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно зареждане на последните OneDrive файлове.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/onedrive/search") {
      const userId = url.searchParams.get("userId")?.trim();
      const query = url.searchParams.get("q")?.trim();
      if (!userId || !query) return json({ error: "Липсва потребител или текст за търсене." }, 400);
      try {
        const result = await requestMicrosoftGraphApi(
          userId,
          `/me/drive/root/search(q='${encodeURIComponent(query)}')?$select=id,name,webUrl,size,lastModifiedDateTime,file,folder&$top=100`
        );
        return json({ items: result?.value || [] });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно търсене във OneDrive.");
      }
    }

    if (request.method === "POST" && url.pathname === "/api/microsoft/onedrive/folders") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const parentItemId = typeof body?.parentItemId === "string" ? body.parentItemId.trim() : "";
      const name = typeof body?.name === "string" ? body.name.trim() : "";
      if (!userId || !name) return json({ error: "Липсват потребител или име на папката." }, 400);
      try {
        const path = parentItemId && parentItemId !== "root"
          ? `/me/drive/items/${encodeURIComponent(parentItemId)}/children`
          : "/me/drive/root/children";
        const result = await requestMicrosoftGraphApi(userId, path, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "rename" }),
        });
        return json({ item: result }, 201);
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно създаване на папката.");
      }
    }

    if (request.method === "PUT" && url.pathname === "/api/microsoft/onedrive/files/text") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const parentItemId = typeof body?.parentItemId === "string" ? body.parentItemId.trim() : "";
      const name = typeof body?.name === "string" ? body.name.trim() : "";
      const content = typeof body?.content === "string" ? body.content : "";
      if (!userId || !name) return json({ error: "Липсват потребител или име на файла." }, 400);
      if (new TextEncoder().encode(content).length > 4 * 1024 * 1024) {
        return json({ error: "Файлът може да бъде до 4 MB." }, 400);
      }
      try {
        const parentPath = parentItemId && parentItemId !== "root"
          ? `/me/drive/items/${encodeURIComponent(parentItemId)}:/`
          : "/me/drive/root:/";
        const path = `${parentPath}${encodeURIComponent(name)}:/content`;
        const result = await requestMicrosoftGraphApi(userId, path, {
          method: "PUT",
          headers: { "Content-Type": "text/plain; charset=utf-8" },
          body: content,
        });
        return json({ item: result }, 201);
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно създаване на текстовия файл.");
      }
    }

    if (request.method === "POST" && url.pathname === "/api/microsoft/onedrive/upload/session") {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const parentItemId = typeof body?.parentItemId === "string" ? body.parentItemId.trim() : "";
      const name = typeof body?.name === "string" ? body.name.trim() : "";
      const size = typeof body?.size === "number" ? body.size : 0;
      if (!userId || !name || !Number.isFinite(size) || size <= 0) return json({ error: "Липсват потребител, име или размер на файла." }, 400);
      try {
        const parentPath = parentItemId && parentItemId !== "root"
          ? `/me/drive/items/${encodeURIComponent(parentItemId)}:/`
          : "/me/drive/root:/";
        const path = `${parentPath}${encodeURIComponent(name)}:/createUploadSession`;
        const result = await requestMicrosoftGraphApi(userId, path, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            item: {
              "@microsoft.graph.conflictBehavior": "rename",
              name,
            },
          }),
        });
        return json({ uploadUrl: result?.uploadUrl, expirationDateTime: result?.expirationDateTime });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно качване на файла.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/onedrive/download") {
      const userId = url.searchParams.get("userId")?.trim();
      const itemId = url.searchParams.get("itemId")?.trim();
      if (!userId || !itemId) return json({ error: "Липсват потребител или елемент." }, 400);
      try {
        const tokenRecord = await env.DB.prepare(`
          SELECT access_token, refresh_token, expires_at
          FROM microsoft_tokens
          WHERE user_id = ?
          LIMIT 1
        `).bind(userId).first();
        if (!tokenRecord) return json({ error: "Няма свързан Microsoft акаунт." }, 404);
        const accessToken = await getMicrosoftAccessToken(userId, tokenRecord);
        const response = await fetchMicrosoftGraph(
          userId,
          `https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(itemId)}/content`,
          {},
          accessToken
        );
        if (!response.ok) {
          const text = await response.text();
          let result = null;
          try { result = text ? JSON.parse(text) : null; } catch { }
          return microsoftApiErrorResponse(
            new Error(result?.error?.message || "Неуспешно изтегляне на файла."),
            "Неуспешно изтегляне на файла."
          );
        }
        const bytes = new Uint8Array(await response.arrayBuffer());
        let binary = "";
        for (let offset = 0; offset < bytes.length; offset += 0x8000) {
          binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000));
        }
        return json({
          contentBytes: btoa(binary),
          contentType: response.headers.get("content-type") || "application/octet-stream"
        });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешно изтегляне на файла.");
      }
    }

    if (
      (request.method === "PATCH" || request.method === "DELETE") &&
      url.pathname === "/api/microsoft/onedrive/item"
    ) {
      const body = await readBody();
      const userId = typeof body?.userId === "string" ? body.userId.trim() : "";
      const itemId = typeof body?.itemId === "string" ? body.itemId.trim() : "";
      if (!userId || !itemId) return json({ error: "Липсват потребител или елемент." }, 400);
      try {
        if (request.method === "DELETE") {
          await requestMicrosoftGraphApi(userId, `/me/drive/items/${encodeURIComponent(itemId)}`, { method: "DELETE" });
          return json({ success: true });
        }
        const name = typeof body?.name === "string" ? body.name.trim() : "";
        if (!name) return json({ error: "Липсва ново име." }, 400);
        const result = await requestMicrosoftGraphApi(
          userId,
          `/me/drive/items/${encodeURIComponent(itemId)}`,
          {
            method: "PATCH",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ name }),
          }
        );
        return json({ item: result });
      } catch (error) {
        return microsoftApiErrorResponse(error, "Неуспешна промяна на OneDrive елемента.");
      }
    }

    if (request.method === "GET" && url.pathname === "/api/microsoft/status") {
      const userId = url.searchParams.get("userId")?.trim();
      if (!userId) return json({ error: "Липсва потребител." }, 400);
      try {
        const user = await env.DB.prepare(`
          SELECT microsoft_email
          FROM users
          WHERE id = ?
          LIMIT 1
        `).bind(userId).first();

        let tokenRecord = await env.DB.prepare(`
          SELECT microsoft_email
          FROM microsoft_tokens
          WHERE user_id = ?
          LIMIT 1
        `).bind(userId).first();

        if (!tokenRecord && user?.microsoft_email) {
          tokenRecord = await env.DB.prepare(`
            SELECT microsoft_email
            FROM microsoft_tokens
            WHERE lower(microsoft_email) = ?
            LIMIT 1
          `).bind(String(user.microsoft_email).trim().toLowerCase()).first();
        }
        return json({
          connected: Boolean(tokenRecord),
          microsoftEmail: tokenRecord?.microsoft_email || "",
        });
      } catch (error) {
        console.error(error);
        return json({ error: "Неуспешна проверка на Microsoft връзката." }, 500);
      }
    }

    if (request.method === "GET" && url.pathname === "/test-todo") {
      return json({ todoEndpointLoaded: true });
    }

    return json({ error: "Няма такъв endpoint." }, 404);
  }
};

