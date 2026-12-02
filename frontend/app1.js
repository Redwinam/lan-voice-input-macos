      let ws;
      let timer = null;
      let isComposing = false;
      let currentMode = "text";
      let isConnecting = false;
      let manualClosing = false;
      let isManualSendMode = true; // Default to Manual

      let lastSentText = "";
      let lastSentMsg = "";
      let lastSentTime = 0;
      let lastManualText = "";
      const DUP_WINDOW_MS = 1500;

      const MAX_LOG_LINES = 100;
      let reconnectTimer = null;
      let reconnectAttempt = 0;
      let pendingConnectToken = 0;
      let dialingWs = null;
      const CONNECT_TIMEOUT_MS = 2500;
      const RECONNECT_BASE_MS = 500;
      const RECONNECT_MAX_MS = 5000;
      const RECONNECT_JITTER_MS = 300;
      const WS_PORT_CACHE_KEY = "lanvoice_ws_port";
      const SEND_MODE_CACHE_KEY = "lanvoice_send_mode";
      const INPUT_MODE_CACHE_KEY = "lanvoice_input_mode";
      const HEALTH_CHECK_INTERVAL_MS = 3000;
      const HEALTH_CHECK_TIMEOUT_MS = 1200;
      let healthTimer = null;
      let lastInputFocused = false;

      function log(msg) {
        const el = document.getElementById("log");
        const time = new Date().toLocaleTimeString("en-US", { hour12: false, hour: "2-digit", minute: "2-digit", second: "2-digit" });

        const div = document.createElement("div");
        div.className = "log-entry";
        div.innerHTML = `<span class="log-time">[${time}]</span><span class="log-msg">${msg}</span>`;

        el.insertBefore(div, el.firstChild);

        if (el.children.length > MAX_LOG_LINES) {
          el.removeChild(el.lastChild);
        }
      }

      function setStatus(msg, type = "normal") {
        const badge = document.getElementById("statusBadge");
        const text = document.getElementById("statusText");

        text.textContent = msg;
        badge.className = "status-badge";

        if (type === "online") {
          badge.classList.add("connected");
        } else if (type === "offline") {
          badge.classList.add("disconnected");
        } else if (type === "checking") {
          badge.classList.add("connecting");
        } else if (msg.includes("已连接")) {
          badge.classList.add("connected");
        } else if (msg.includes("断开") || msg.includes("错误")) {
          badge.classList.add("disconnected");
        } else if (msg.includes("连接") || msg.includes("中")) {
          badge.classList.add("connecting");
        }
      }

      // Send Mode Logic
      function setSendMode(manual) {
        isManualSendMode = manual;
        document.getElementById("tabAuto").classList.toggle("active", !manual);
        document.getElementById("tabManual").classList.toggle("active", manual);
        localStorage.setItem(SEND_MODE_CACHE_KEY, manual ? "manual" : "auto");
        log("ℹ️ 切换为：" + (manual ? "手动发送" : "自动发送"));
        if (manual) {
          startHealthPolling();
          stopWsDialing();
          if (ws && (ws.readyState === 0 || ws.readyState === 1)) {
            manualClosing = true;
            ws.close();
          }
        } else {
          stopHealthPolling();
          setStatus("连接中", "checking");
          connectWS(true);
        }
      }

      document.getElementById("tabAuto").onclick = () => setSendMode(false);
      document.getElementById("tabManual").onclick = () => setSendMode(true);

      // Text/Cmd Mode Logic
      function toggleInputMode() {
        const isCmd = document.getElementById("modeToggle").checked;
        currentMode = isCmd ? "cmd" : "text";
        localStorage.setItem(INPUT_MODE_CACHE_KEY, currentMode);
        document.getElementById("modeLabel").textContent = isCmd ? "⌨️ 命令模式" : "✍️ 文字模式";
        log("✅ 切换模式：" + (isCmd ? "命令" : "文字"));
      }

      document.getElementById("modeToggle").onchange = toggleInputMode;
      const savedSendMode = localStorage.getItem(SEND_MODE_CACHE_KEY);
      if (savedSendMode === "auto" || savedSendMode === "manual") {
        setSendMode(savedSendMode === "manual");
      }
      const savedInputMode = localStorage.getItem(INPUT_MODE_CACHE_KEY);
      if (savedInputMode === "cmd" || savedInputMode === "text") {
        const modeToggle = document.getElementById("modeToggle");
        modeToggle.checked = savedInputMode === "cmd";
        toggleInputMode();
      }

      // Popover click handling for mobile
      const helpIcon = document.querySelector(".help-icon");
      helpIcon.addEventListener("click", (e) => {
        e.stopPropagation();
        helpIcon.classList.toggle("active");
      });
      document.addEventListener("click", () => {
        helpIcon.classList.remove("active");
      });

      const fragmentToken = new URLSearchParams(location.hash.slice(1)).get("token");
      if (fragmentToken) {
        sessionStorage.setItem("lanvi_token", fragmentToken);
        history.replaceState(null, "", location.pathname + location.search);
      }
      const sessionToken = sessionStorage.getItem("lanvi_token") || "";

      const clientId = Array.from(crypto.getRandomValues(new Uint8Array(16)),
        (byte) => byte.toString(16).padStart(2, "0")).join("");
      let nextSequence = 0;

      function getWSFromQuery() {
        const url = new URL(location.href);
        return url.searchParams.get("ws");
      }

      function normalizePort(port) {
        if (port === undefined || port === null) return null;
        const value = String(port).trim();
        return value ? value : null;
      }

      async function fetchWSPortWithTimeout(timeoutMs) {
        const controller = new AbortController();
        const timerId = setTimeout(() => controller.abort(), timeoutMs);
        try {
          const res = await fetch("/config", { signal: controller.signal, cache: "no-store" });
          const cfg = await res.json();
          return normalizePort(cfg && cfg.ws_port);
        } catch (e) {
          return null;
        } finally {
          clearTimeout(timerId);
        }
      }

      async function resolveWSPortCandidates() {
        const candidates = [];
        const sources = [];
        const wsFromQuery = normalizePort(getWSFromQuery());
        if (wsFromQuery) {
          candidates.push(wsFromQuery);
          sources.push(`query=${wsFromQuery}`);
        }
        const cached = normalizePort(localStorage.getItem(WS_PORT_CACHE_KEY));
        if (cached) {
          candidates.push(cached);
          sources.push(`cache=${cached}`);
        }
        const configPort = await fetchWSPortWithTimeout(800);
        if (configPort) {
          candidates.push(configPort);
          sources.push(`config=${configPort}`);
        }
        candidates.push("8765");
        sources.push("default=8765");
        log("🔎 WS 候选端口：" + sources.join(", "));
        return [...new Set(candidates)];
      }

