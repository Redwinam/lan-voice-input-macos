      document.getElementById("testBtn").onclick = () => {
        log("🧪 测试注入指令");
        sendText("__TEST_INJECT__");
      };

      inputBox.addEventListener("compositionstart", () => (isComposing = true));
      inputBox.addEventListener("compositionend", () => {
        isComposing = false;
        flushDelta();
      });
      inputBox.addEventListener("keydown", (e) => {
        if (isManualSendMode && e.key === "Enter" && !e.shiftKey && !isComposing) {
          e.preventDefault();
          const form = document.getElementById("sendForm");
          if (form.requestSubmit) {
            form.requestSubmit();
          } else {
            form.dispatchEvent(new Event("submit", { cancelable: true }));
          }
        }
      });

      inputBox.addEventListener("input", () => {
        clearTimeout(timer);
        if (isComposing) return;
        timer = setTimeout(flushDelta, 500);
      });

      function flushDelta() {
        // Check global variable instead of checkbox
        if (isManualSendMode) return;

        const current = inputBox.value;
        if (!current.trim()) return;

        if (current.startsWith(lastSentText)) {
          const delta = current.slice(lastSentText.length).trim();
          if (delta) {
            sendText(delta);
            lastSentText = current;
          }
        } else {
          log("✏️ 检测到历史编辑，请手动发送");
        }
      }
