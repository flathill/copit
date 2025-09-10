let popup = null;
let lastRange = null;

// Escキーでポップアップを削除
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && popup) {
    popup.remove();
    popup = null;
  }
});

// マウスアップでテキスト選択を検出
document.addEventListener("mouseup", (e) => {
  // 少し遅延させて選択完了を待つ
  setTimeout(() => {
    handleTextSelection(e);
  }, 10);
});

function handleTextSelection(e) {
  try {
    // 既存のポップアップがあれば削除
    if (popup) {
      popup.remove();
      popup = null;
    }

    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;

    const text = sel.toString().trim();
    if (!text) return;

    // 選択範囲を保存
    try {
      lastRange = sel.getRangeAt(0).cloneRange();
    } catch (err) {
      lastRange = null;
    }

    // 入力欄の中なら表示しない
    const anchorNode = sel.anchorNode;
    const parentEl = anchorNode.nodeType === Node.ELEMENT_NODE ? anchorNode : anchorNode.parentElement;
    
    if (isInEditableArea(parentEl)) {
      return;
    }

    // ポップアップを作成
    createPopup(e.clientX, e.clientY, text);

  } catch (err) {
    console.error("[copit] Error:", err);
  }
}

function isInEditableArea(el) {
  if (!el) return false;
  
  // 基本的な入力要素
  const tagName = el.tagName ? el.tagName.toLowerCase() : '';
  if (tagName === 'input' || tagName === 'textarea') return true;
  
  // contenteditable要素（ただしTeamsのメッセージ表示部分は除外）
  let current = el;
  while (current && current !== document.body) {
    const editable = current.getAttribute('contenteditable');
    if (editable === 'true') {
      // Teamsのメッセージ作成エリアかどうか確認
      const isComposer = current.closest('[data-tid*="compose"], [data-tid*="composer"], [data-tid*="messageEditor"]');
      if (isComposer) return true;
      
      // それ以外のcontenteditable（メッセージ表示部分など）は許可
      return false;
    }
    current = current.parentElement;
  }
  
  return false;
}

function createPopup(x, y, selectedText) {
  const isTeams = window.location.hostname.includes("teams.microsoft.com");
  
  const container = document.createElement("div");
  container.style.cssText = `
    position: fixed;
    left: ${x - 16}px;
    top: ${y + 16}px;
    background: rgba(0, 0, 0, 0.9);
    color: white;
    font-size: 12px;
    padding: 5px 10px;
    border-radius: 6px;
    z-index: 2147483647;
    user-select: none;
    font-family: system-ui, -apple-system, sans-serif;
    cursor: pointer;
    box-shadow: 0 2px 8px rgba(0,0,0,0.3);
    transition: all 0.2s ease;
  `;

  container.textContent = isTeams ? "コピッと（書式付き）" : "コピっと";

  container.onmouseover = () => {
    container.style.background = "rgba(106, 90, 205, 0.95)";
    container.style.transform = "scale(1.05)";
  };
  
  container.onmouseout = () => {
    container.style.background = "rgba(0, 0, 0, 0.9)";
    container.style.transform = "scale(1)";
  };
  
  container.onclick = async (e) => {
    e.stopPropagation();
    container.remove();
    popup = null;
    await handleEnhancedCopy(x, y, selectedText);
  };

  // ポップアップ自体のイベントを停止
  container.onmousedown = (e) => e.stopPropagation();
  container.onmouseup = (e) => e.stopPropagation();

  document.body.appendChild(container);
  popup = container;

  // 3秒後に自動削除
  setTimeout(() => {
    if (popup === container) {
      container.remove();
      popup = null;
    }
  }, 3000);
}

// 強化された書式付きコピー
async function handleEnhancedCopy(x, y, selectedText) {
  try {
    const isTeams = window.location.hostname.includes("teams.microsoft.com");
    let payload;

    if (isTeams && lastRange) {
      payload = buildTeamsRichPayload();
    } else if (lastRange) {
      payload = buildGenericRichPayload();
    } else {
      // フォールバック：プレーンテキスト
      payload = {
        html: `<div>${escapeHtml(selectedText)}</div>`,
        text: selectedText
      };
    }

    // Clipboard APIで書式付きコピー
    if (window.ClipboardItem) {
      try {
        const item = new ClipboardItem({
          "text/html": new Blob([payload.html], { type: "text/html" }),
          "text/plain": new Blob([payload.text], { type: "text/plain" })
        });
        await navigator.clipboard.write([item]);
        showFeedback(x, y, "書式付きコピー完了！", "#28a745");
      } catch (clipErr) {
        // HTMLが大きすぎる場合はテキストのみ
        console.warn("[copit] HTML copy failed, falling back to text:", clipErr);
        await navigator.clipboard.writeText(payload.text);
        showFeedback(x, y, "テキストコピー完了", "#17a2b8");
      }
    } else {
      // フォールバック
      await navigator.clipboard.writeText(payload.text);
      showFeedback(x, y, "テキストコピー完了", "#17a2b8");
    }
    
  } catch (err) {
    console.error("[copit] Copy failed:", err);
    showFeedback(x, y, "コピー失敗", "#dc3545");
  }
}

// Teams用の書式付きペイロード構築
function buildTeamsRichPayload() {
  try {
    if (!lastRange) return { html: "", text: "" };

    const container = lastRange.commonAncestorContainer;
    const parentEl = container.nodeType === Node.ELEMENT_NODE ? container : container.parentElement;
    
    // メッセージコンテナを探す
    let messageEl = findTeamsMessageContainer(parentEl);
    
    if (messageEl) {
      return extractFullTeamsMessage(messageEl);
    } else {
      // メッセージコンテナが見つからない場合は選択範囲のみ
      return buildGenericRichPayload();
    }
    
  } catch (err) {
    console.error("[copit] Teams payload failed:", err);
    return buildGenericRichPayload();
  }
}

// Teamsメッセージコンテナを探す
function findTeamsMessageContainer(startEl) {
  let el = startEl;
  for (let i = 0; i < 15 && el && el !== document.body; i++) {
    if (!el.getAttribute) {
      el = el.parentElement;
      continue;
    }
    
    const dataTid = el.getAttribute("data-tid") || "";
    const role = el.getAttribute("role") || "";
    
    // メッセージコンテナの判定
    if (dataTid.includes("message") || 
        dataTid.includes("chat-message") ||
        dataTid.includes("threadMessage") ||
        (role === "listitem" && el.querySelector('[data-tid*="messageBody"]'))) {
      return el;
    }
    
    el = el.parentElement;
  }
  return null;
}

// Teamsメッセージ全体を抽出（画像重複バグ修正版）
function extractFullTeamsMessage(messageEl) {
  try {
    const lines = [];
    const htmlParts = [];
    
    // 選択範囲のHTMLを取得
    const fragment = lastRange.cloneContents();
    const tempDiv = document.createElement("div");
    tempDiv.appendChild(fragment);
    
    // リアクション関連要素とアバターアイコンのみを削除
    removeUnwantedElements(tempDiv);
    
    // 「XXXが作成」という文字列を削除
    cleanupCreatedByText(tempDiv);
    
    // 投稿者情報を探す（重複防止）
    let authorProcessed = false;
    const authorEl = tempDiv.querySelector('[data-tid*="author"], [class*="author"], [class*="displayname"]');
    if (authorEl && !authorProcessed) {
      const author = authorEl.textContent.trim();
      if (author && !author.includes('が作成')) {
        const timestampEl = tempDiv.querySelector('[data-tid*="timestamp"], [class*="timestamp"], time');
        const timestamp = timestampEl ? timestampEl.textContent.trim() : "";
        
        htmlParts.push(`
          <div style="background: linear-gradient(90deg, #0078d4, #106ebe); color: white; padding: 8px 12px; border-radius: 6px 6px 0 0; margin-bottom: 8px;">
            <strong>${escapeHtml(author)}</strong>
            ${timestamp ? `<span style="float: right; opacity: 0.9; font-size: 0.9em;">${escapeHtml(timestamp)}</span>` : ""}
          </div>
        `);
        lines.push(`${author}${timestamp ? ` (${timestamp})` : ""}`);
        lines.push("");
        authorProcessed = true;
        
        // 処理済みの要素を削除
        authorEl.remove();
        if (timestampEl) timestampEl.remove();
      }
    }
    
    // 🔧 修正: 画像の処理（src属性は上書きしない）
    const images = tempDiv.querySelectorAll('img');
    images.forEach(img => {
      // 1. まず、クローン側の画像のsrcを絶対URLに変換（既存のsrcを保持）
      if (img.src && !img.src.startsWith('http') && !img.src.startsWith('data:')) {
        try {
          img.src = new URL(img.src, window.location.href).href;
        } catch (e) {
          console.warn("[copit] Failed to convert image URL to absolute:", e);
        }
      }

      // 2. 元の画像要素を探す（既存ロジックを維持）
      const originalImg = findOriginalImage(messageEl, img);
      
      if (originalImg) {
        // 3. 🚨 重要: src属性以外の必要な属性のみをコピー
        const safeAttributesToCopy = ['alt', 'title', 'width', 'height', 'loading', 'decoding'];
        safeAttributesToCopy.forEach(attrName => {
          const value = originalImg.getAttribute(attrName);
          if (value !== null && value !== undefined) {
            img.setAttribute(attrName, value);
          }
        });
      }

      // 4. スタイル調整（常に適用）
      img.style.maxWidth = "100%";
      img.style.height = "auto";
      img.style.display = "block";
      img.style.margin = "8px 0";
    });
    
    // 本文のHTML
    const bodyHtml = tempDiv.innerHTML.trim();
    const bodyContent = tempDiv.textContent.trim();
    
    if (bodyHtml) {
      htmlParts.push(`
        <div style="padding: 12px; background: #f8f9fa; border-left: 4px solid #0078d4; margin-bottom: 8px;">
          ${bodyHtml}
        </div>
      `);
      lines.push(bodyContent);
    }
    
    // 画像の数をカウント
    if (images.length > 0) {
      lines.push(`[画像: ${images.length}枚含む]`);
    }
    
    const wrapperHtml = `
      <div style="font-family: 'Segoe UI', 'Helvetica Neue', Arial, sans-serif; max-width: 700px; border: 2px solid #0078d4; border-radius: 8px; overflow: hidden; background: white; box-shadow: 0 4px 12px rgba(0,0,0,0.1);">
        ${htmlParts.join('')}
      </div>
    `;
    
    return {
      html: wrapperHtml,
      text: lines.join("\n").trim()
    };
    
  } catch (err) {
    console.error("[copit] Failed to extract Teams message:", err);
    return buildGenericRichPayload();
  }
}

// 「XXXが作成」を削除
function cleanupCreatedByText(container) {
  // テキストノードを直接処理
  const walker = document.createTreeWalker(
    container,
    NodeFilter.SHOW_TEXT,
    null,
    false
  );
  
  const nodesToUpdate = [];
  while (walker.nextNode()) {
    const node = walker.currentNode;
    if (node.textContent.includes('が作成')) {
      nodesToUpdate.push(node);
    }
  }
  
  nodesToUpdate.forEach(node => {
    node.textContent = node.textContent.replace(/.*が作成/g, '').trim();
  });
}

// 不要な要素のみを削除（画像は基本的に保持）
function removeUnwantedElements(container) {
  // リアクション関連のセレクタ
  const reactionSelectors = [
    '[data-tid*="reaction"]',
    '[aria-label*="いいね"]',
    '[aria-label*="like"]',
    '[aria-label*="リアクション"]',
    '[class*="reaction"]',
    '[class*="emoji-reaction"]',
    '[role="button"][aria-label*="いいね"]',
    '[role="button"][aria-label*="like"]',
    '[role="button"][aria-label*="reaction"]',
    '[class*="reaction-count"]',
    '[class*="reactions-count"]',
    '[data-tid*="reaction-count"]',
    '[data-tid="message-like-button"]',
    '[data-tid*="add-reaction"]',
    '[aria-label*="その他のリアクション"]',
    '[aria-label*="more reactions"]'
  ];
  
  // リアクション要素を削除
  reactionSelectors.forEach(selector => {
    try {
      container.querySelectorAll(selector).forEach(el => {
        el.remove();
      });
    } catch (e) {
      // セレクタエラーは無視
    }
  });
  
  // 明らかにアバター画像と分かるものだけを削除
  container.querySelectorAll('img').forEach(img => {
    const src = img.src || img.getAttribute('src') || '';
    const parentDataTid = img.parentElement?.getAttribute('data-tid') || '';
    
    // アバター画像の特徴的なパターンのみ削除
    if (src.includes('/avatar/') || 
        src.includes('/profile/') ||
        parentDataTid.includes('avatar') ||
        parentDataTid.includes('compose-inline-image-error')) {
      console.log("[copit] Removing avatar/error image");
      img.remove();
    }
  });
}

// 元の画像要素を探す（既存ロジックを維持）
function findOriginalImage(container, clonedImg) {
  // src, alt, classなどの属性で元の画像を特定
  const possibleSelectors = [];
  
  if (clonedImg.alt) {
    possibleSelectors.push(`img[alt="${clonedImg.alt}"]`);
  }
  if (clonedImg.className) {
    possibleSelectors.push(`img.${clonedImg.className.split(' ').join('.')}`);
  }
  
  // srcの一部でも一致する画像を探す
  const allImages = container.querySelectorAll('img');
  for (const img of allImages) {
    const imgSrc = img.src || img.getAttribute('src') || '';
    const clonedSrc = clonedImg.src || clonedImg.getAttribute('src') || '';
    
    // URLの末尾部分で比較
    if (imgSrc && clonedSrc) {
      const imgPath = imgSrc.split('/').pop().split('?')[0];
      const clonedPath = clonedSrc.split('/').pop().split('?')[0];
      
      if (imgPath && clonedPath && imgPath === clonedPath) {
        return img;
      }
    }
    
    // alt属性で比較
    if (img.alt && clonedImg.alt && img.alt === clonedImg.alt) {
      return img;
    }
  }
  
  // セレクタで検索
  for (const selector of possibleSelectors) {
    try {
      const found = container.querySelector(selector);
      if (found) return found;
    } catch (e) {
      // セレクタエラーは無視
    }
  }
  
  return null;
}

// 汎用的な書式付きペイロード構築
function buildGenericRichPayload() {
  try {
    if (!lastRange) return { html: "", text: "" };

    const fragment = lastRange.cloneContents();
    const tempDiv = document.createElement("div");
    tempDiv.appendChild(fragment);

    // リアクション要素のみ削除
    removeUnwantedElements(tempDiv);
    
    // 「XXXが作成」を削除
    cleanupCreatedByText(tempDiv);

    // 画像のsrc属性を確実に保持
    const images = tempDiv.querySelectorAll('img');
    images.forEach(img => {
      // srcが相対パスの場合は絶対パスに変換
      if (img.src && !img.src.startsWith('http') && !img.src.startsWith('data:')) {
        try {
          img.src = new URL(img.src, window.location.href).href;
        } catch (e) {
          console.warn("[copit] Failed to convert image URL:", e);
        }
      }
      
      // スタイル調整
      img.style.maxWidth = "100%";
      img.style.height = "auto";
    });

    // 不要な要素を削除
    tempDiv.querySelectorAll('script, style, link').forEach(el => el.remove());
    
    // 危険な属性を削除（ただしimg要素のsrcは保持）
    tempDiv.querySelectorAll('*').forEach(el => {
      Array.from(el.attributes).forEach(attr => {
        if (attr.name.startsWith('on') || (attr.name === 'id' && el.tagName !== 'IMG')) {
          el.removeAttribute(attr.name);
        }
      });
    });

    const html = `
      <div style="font-family: 'Segoe UI', Arial, sans-serif; font-size: 14px; line-height: 1.5; color: #333; padding: 8px;">
        ${tempDiv.innerHTML}
      </div>
    `;

    const text = tempDiv.textContent.trim();

    // デバッグ：画像の数を確認
    console.log(`[copit] Images found: ${images.length}`);
    images.forEach((img, i) => {
      console.log(`[copit] Image ${i + 1}: ${img.src}`);
    });

    return { html, text };
    
  } catch (err) {
    console.error("[copit] Failed to build generic payload:", err);
    return { html: "", text: "" };
  }
}

// HTMLエスケープ
function escapeHtml(text) {
  const div = document.createElement("div");
  div.textContent = text || "";
  return div.innerHTML;
}

// フィードバック表示
function showFeedback(x, y, message, color) {
  const feedback = document.createElement("div");
  feedback.textContent = message;
  feedback.style.cssText = `
    position: fixed;
    left: ${x - 16}px;
    top: ${y + 16}px;
    background: ${color};
    color: white;
    font-size: 12px;
    padding: 6px 12px;
    border-radius: 6px;
    z-index: 2147483647;
    user-select: none;
    font-family: system-ui, -apple-system, sans-serif;
    box-shadow: 0 2px 8px rgba(0,0,0,0.3);
    animation: fadeIn 0.2s ease;
  `;

  document.body.appendChild(feedback);
  
  setTimeout(() => {
    feedback.style.animation = "fadeOut 0.2s ease";
    setTimeout(() => feedback.remove(), 200);
  }, 1200);
}

// アニメーション用CSS追加
if (!document.getElementById('copit-styles')) {
  const style = document.createElement('style');
  style.id = 'copit-styles';
  style.textContent = `
    @keyframes fadeIn {
      from { opacity: 0; transform: translateY(-5px); }
      to { opacity: 1; transform: translateY(0); }
    }
    @keyframes fadeOut {
      from { opacity: 1; transform: translateY(0); }
      to { opacity: 0; transform: translateY(5px); }
    }
  `;
  document.head.appendChild(style);
}
