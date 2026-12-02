      async function fetchHealthWithTimeout(timeoutMs) {
        const controller = new AbortController();
        const timerId = setTimeout(() => controller.abort(), timeoutMs);
        try {
          const res = await fetch("/health", { signal: controller.signal, cache: "no-store" });
          if (!res.ok) return null;
          return await res.json();
        } catch (e) {
          return null;
        } finally {
          clearTimeout(timerId);
        }
      }

      async function checkHealth(announce = false) {
        const data = await fetchHealthWithTimeout(HEALTH_CHECK_TIMEOUT_MS);
        if (data && data.ok) {
          setStatus("在线", "online");
          if (announce) log("✅ 健康检查通过");
        } else {
          setStatus("离线", "offline");
          if (announce) log("❌ 健康检查失败");
        }
      }

      function startHealthPolling() {
        if (healthTimer) return;
        checkHealth();
        healthTimer = setInterval(checkHealth, HEALTH_CHECK_INTERVAL_MS);
      }
      function stopHealthPolling() {
        if (!healthTimer) return;
        clearInterval(healthTimer);
        healthTimer = null;
      }

      function scheduleReconnect() {
        if (manualClosing || isManualSendMode) return;
        if (reconnectTimer) return;
        const delay = Math.min(RECONNECT_MAX_MS, RECONNECT_BASE_MS * Math.pow(2, reconnectAttempt));
        const jitter = Math.floor(Math.random() * RECONNECT_JITTER_MS);
        const wait = delay + jitter;
        reconnectAttempt += 1;
        log("🔄 " + Math.round(wait / 1000) + "s 后重连...");
        reconnectTimer = setTimeout(() => {
          reconnectTimer = null;
          connectWS();
        }, wait);
      }

      function attachWsRuntimeHandlers() {
        if (!ws) return;
        ws.onclose = (event) => {
          isConnecting = false;
          if (manualClosing) {
            manualClosing = false;
            log("🔌 已手动断开");
            return;
          }
          const code = event && typeof event.code === "number" ? event.code : "unknown";
          const reason = event && typeof event.reason === "string" ? event.reason : "";
          log("❌ 连接断开 code=" + code + (reason ? " reason=" + reason : ""));
          if (!isManualSendMode) setStatus("离线", "offline");
          scheduleReconnect();
        };

        ws.onerror = () => {
          isConnecting = false;
          const state = ws ? ws.readyState : -1;
          log("❌ WebSocket 错误 state=" + state);
          if (!isManualSendMode) setStatus("离线", "offline");
          if (!manualClosing) scheduleReconnect();
        };

        ws.onmessage = (event) => {
          try {
            const data = JSON.parse(event.data);
            if (data && data.type === "cmd_result") {
              log("✅ 命令结果：" + data.message);
            }
          } catch (e) {}
        };
      }

      function tryConnectPort(port, connectId) {
        return new Promise((resolve) => {
          const wsUrl = `ws://${location.hostname}:${port}`;
          const startedAt = Date.now();
          log("⏳ 正在连接到：" + wsUrl);
          let finished = false;
          let wsInstance = null;
          let timeoutId = setTimeout(() => {
            if (finished) return;
            finished = true;
            try {
              if (wsInstance && wsInstance.readyState !== 3) wsInstance.close();
            } catch (e) {}
            const state = wsInstance ? wsInstance.readyState : -1;
            log("⏱️ 连接超时：" + wsUrl + " state=" + state);
            resolve(false);
          }, CONNECT_TIMEOUT_MS);

          try {
            wsInstance = new WebSocket(wsUrl);
          } catch (e) {
            clearTimeout(timeoutId);
            log("❌ 创建连接失败：" + wsUrl);
            resolve(false);
            return;
          }
          dialingWs = wsInstance;

          const cleanup = () => {
            if (timeoutId) {
              clearTimeout(timeoutId);
              timeoutId = null;
            }
          };

          wsInstance.onopen = () => {
            if (finished) return;
            finished = true;
            cleanup();
            if (connectId !== pendingConnectToken) {
              try {
                wsInstance.close();
              } catch (e) {}
              log("⚠️ 连接被新请求替换：" + wsUrl);
              resolve(false);
              return;
            }
            isConnecting = false;
            manualClosing = false;
            reconnectAttempt = 0;
            localStorage.setItem(WS_PORT_CACHE_KEY, String(port));
            ws = wsInstance;
            if (dialingWs === wsInstance) dialingWs = null;
            log("✅ 已连接到服务器（" + (Date.now() - startedAt) + "ms）");
            if (!isManualSendMode) setStatus("已连接", "online");
            attachWsRuntimeHandlers();
            resolve(true);
          };

          wsInstance.onclose = (event) => {
            if (finished) return;
            finished = true;
            cleanup();
            const code = event && typeof event.code === "number" ? event.code : "unknown";
            const reason = event && typeof event.reason === "string" ? event.reason : "";
            log("❌ 连接关闭：" + wsUrl + " code=" + code + (reason ? " reason=" + reason : ""));
            if (dialingWs === wsInstance) dialingWs = null;
            resolve(false);
          };

          wsInstance.onerror = () => {
            if (finished) return;
            finished = true;
            cleanup();
            const state = wsInstance ? wsInstance.readyState : -1;
            log("❌ 连接错误：" + wsUrl + " state=" + state);
            if (dialingWs === wsInstance) dialingWs = null;
            resolve(false);
          };
        });
      }

