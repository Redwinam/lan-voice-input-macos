      async function connectWS(force = false) {
        if (isManualSendMode) return;
        if (isConnecting && !force) return;
        isConnecting = true;
        if (force) {
          pendingConnectToken += 1;
        }
        const connectId = ++pendingConnectToken;
        log("🧭 开始连接（force=" + (force ? "1" : "0") + "）");
        if (reconnectTimer) {
          clearTimeout(reconnectTimer);
          reconnectTimer = null;
        }
        if (force) {
          try {
            if (ws && (ws.readyState === 0 || ws.readyState === 1)) {
              manualClosing = true;
              ws.close();
            }
          } catch (e) {}
          try {
            if (dialingWs && dialingWs.readyState !== 3) dialingWs.close();
          } catch (e) {}
        }
        const candidates = await resolveWSPortCandidates();
        for (const port of candidates) {
          if (connectId !== pendingConnectToken) return;
          const ok = await tryConnectPort(port, connectId);
          if (ok) return;
        }
        log("⚠️ 所有候选端口连接失败");
        isConnecting = false;
        scheduleReconnect();
      }
      if (!isManualSendMode) connectWS();
      if (isManualSendMode) startHealthPolling();

      window.onload = () => {
        setTimeout(() => document.getElementById("inputBox").focus(), 200);
      };

      window.addEventListener("online", () => {
        if (!isManualSendMode && (!ws || ws.readyState !== 1)) connectWS();
      });

      document.addEventListener("visibilitychange", () => {
        if (!isManualSendMode && !document.hidden && (!ws || ws.readyState !== 1)) connectWS();
      });

      async function sendPayload(type, text, force = false, useHttp = false) {
        text = (text || "").trim();
        if (!text) return;

        const now = Date.now();
        const dedupKey = type + "::" + text;
        if (!force && dedupKey === lastSentMsg && now - lastSentTime < DUP_WINDOW_MS) {
          log("⏭️ 忽略重复发送");
          return;
        }
        lastSentMsg = dedupKey;
        lastSentTime = now;

        const payload = { type, string: text, token: sessionToken, client_id: clientId, seq: nextSequence++ };
        if (useHttp) {
          try {
            const res = await fetch("/send", {
              method: "POST",
              headers: { "Content-Type": "application/json", "Authorization": "Bearer " + sessionToken },
              body: JSON.stringify(payload),
              cache: "no-store",
            });
            if (!res.ok) {
              log("⚠️ 发送失败");
              return;
            }
            const data = await res.json().catch(() => null);
            if (data && data.type === "cmd_result") {
              log("✅ 命令结果：" + data.message);
            } else {
              log("📤 " + (type === "text" ? "发送" : "命令") + "：" + text);
            }
          } catch (e) {
            log("⚠️ 发送失败");
          }
          return;
        }

        if (ws && ws.readyState === 1) {
          ws.send(JSON.stringify(payload));
          log("📤 " + (type === "text" ? "发送" : "命令") + "：" + text);
        } else {
          log("⚠️ 未连接，发送失败");
        }
      }

      function sendText(text, force = false, useHttp = false) {
        return sendPayload(currentMode, text, force, useHttp);
      }

      function handleManualSend() {
        const box = document.getElementById("inputBox");
        const text = box.value;
        if (text) {
          lastManualText = text;
          sendText(text, false, isManualSendMode);
          box.value = "";
          lastSentText = "";
          box.focus();
        } else {
          log("⚠️ 内容为空");
        }
      }

      document.getElementById("sendForm").addEventListener("submit", (e) => {
        e.preventDefault();
        handleManualSend();
      });

      document.getElementById("resendBtn").onclick = () => {
        if (!lastManualText) {
          log("⚠️ 无历史内容");
          return;
        }
        log("🔄 重发...");
        sendText(lastManualText, true, isManualSendMode);
      };

      document.getElementById("refreshBtn").onclick = async () => {
        if (isManualSendMode) {
          log("🔌 健康检查...");
          checkHealth(true);
          return;
        }
        log("🔌 重连...");
        reconnectAttempt = 0;
        connectWS(true);
      };

      function stopWsDialing() {
        if (reconnectTimer) {
          clearTimeout(reconnectTimer);
          reconnectTimer = null;
        }
        reconnectAttempt = 0;
        pendingConnectToken += 1;
        isConnecting = false;
        try {
          if (dialingWs && dialingWs.readyState !== 3) dialingWs.close();
        } catch (e) {}
        dialingWs = null;
      }

      const inputBox = document.getElementById("inputBox");
      document.querySelectorAll(".func-btn").forEach((btn) => {
        btn.onmousedown = () => {
          lastInputFocused = document.activeElement === inputBox;
        };
        btn.onclick = (e) => {
          e.preventDefault();
          const cmd = btn.dataset.cmd;
          if (!cmd) return;

          const map = {
            enter: "回车",
            tab: "tab",
            esc: "esc",
          };
          const text = map[cmd] || cmd;
          sendPayload("text", text, true, isManualSendMode);
          if (lastInputFocused) {
            inputBox.focus();
            lastInputFocused = false;
          }
        };
      });

      document.getElementById("clearBtn").onclick = () => {
        const box = document.getElementById("inputBox");
        box.value = "";
        lastSentText = "";
        document.getElementById("log").innerHTML = "";
        box.focus();
      };

