/**
 * Gmail PowerPoint 添付ガード - content.js
 * 送信（ボタン / Ctrl+Enter / Cmd+Enter）の直前に、送信対象の作成コンテナ内に
 * .pptx / .ppt の添付があれば送信をブロックし、確認モーダルを表示する。
 */
(() => {
  'use strict';

  // ---------- 設定 ----------
  const PPT_RE = /\.pptx?(?![a-z0-9])/i; // .ppt / .pptx（.pptm 等は対象外）
  // 送信ボタンのラベル（Gmail表示言語ごと）。「送信済み」「その他の送信オプション」等は除外される。
  const SEND_LABEL_RE =
    /^(送信|Send|Enviar|Envoyer|Senden|Invia|Verzenden|发送|傳送|보내기|Отправить)(?:$|[\s(\uff08\u202a\u202c\u200e])/i;
  const MESSAGE =
    'PowerPointファイル（.pptx / .ppt）が添付されています。\nPDFに変換し忘れていませんか？\nこのまま送信してもよろしいですか？';
  const BODY_EDITOR_SEL =
    '[g_editable="true"], div[role="textbox"][contenteditable="true"]';

  // ---------- 状態 ----------
  let modalOpen = false;
  let bypassUntil = 0; // OK後の再送信中は検知をスキップ（無限ループ防止）

  // ---------- DOM ヘルパー ----------
  const labelOf = (el) =>
    (el.getAttribute('data-tooltip') || el.getAttribute('aria-label') || '').trim();

  /** 要素がGmailの「送信」ボタン（またはその子孫）なら、そのボタンを返す */
  function findSendButton(target) {
    if (!(target instanceof Element)) return null;
    const btn = target.closest('[role="button"]');
    if (!btn) return null;
    if (!SEND_LABEL_RE.test(labelOf(btn))) return null;
    if (!getComposeRoot(btn)) return null; // 作成コンテナ外（フィードバック送信等）は無視
    return btn;
  }

  /** 送信対象の作成コンテナ（1通分）を特定する */
  function getComposeRoot(el) {
    if (!(el instanceof Element)) return null;
    // 1) Gmailが作成ウィンドウ / 返信欄ごとに付与する属性
    const byId = el.closest('[data-compose-id]');
    if (byId) return byId;
    // 2) フォールバック: 本文エディタと送信ボタンを両方含む最小の祖先
    for (let p = el.parentElement, depth = 0; p && p !== document.body && depth < 30; p = p.parentElement, depth++) {
      const editors = p.querySelectorAll(BODY_EDITOR_SEL);
      if (editors.length > 1) return null; // 複数の作成欄を跨いだら打ち切り
      if (editors.length === 1 && hasSendButton(p)) return p;
    }
    return null;
  }

  function hasSendButton(root) {
    return !!getSendButtonIn(root);
  }

  function getSendButtonIn(root) {
    for (const b of root.querySelectorAll('[role="button"]')) {
      if (SEND_LABEL_RE.test(labelOf(b))) return b;
    }
    return null;
  }

  const isVisible = (el) => el.getClientRects().length > 0;

  /** 作成コンテナ内の添付ファイル名を探索し、PowerPointがあれば true */
  function hasPowerPointAttachment(root) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT, {
      acceptNode(node) {
        // 本文（引用部分含む）・入力欄は添付ではないので除外
        if (node.isContentEditable || node.matches('input, textarea, [contenteditable="true"]')) {
          return NodeFilter.FILTER_REJECT;
        }
        return NodeFilter.FILTER_ACCEPT;
      },
    });

    for (let el = walker.currentNode; el; el = walker.nextNode()) {
      if (el === root) continue;
      const candidates = [
        el.getAttribute('download'),
        el.getAttribute('title'),
        el.getAttribute('aria-label'),
        el.getAttribute('data-tooltip'),
        ownText(el),
      ];
      for (const c of candidates) {
        if (c && PPT_RE.test(c.trim()) && isVisible(el)) return true;
      }
    }
    return false;
  }

  /** 要素直下のテキストノードのみ連結（子要素のテキストは含めない） */
  function ownText(el) {
    let t = '';
    for (const n of el.childNodes) if (n.nodeType === Node.TEXT_NODE) t += n.nodeValue;
    return t;
  }

  // ---------- 送信のやり直し（OK選択時） ----------
  function resend(root) {
    const btn = getSendButtonIn(root);
    if (!btn) return;
    bypassUntil = Date.now() + 2000;
    const opts = { bubbles: true, cancelable: true, view: window, button: 0 };
    btn.dispatchEvent(new PointerEvent('pointerdown', opts));
    btn.dispatchEvent(new MouseEvent('mousedown', opts));
    btn.dispatchEvent(new PointerEvent('pointerup', opts));
    btn.dispatchEvent(new MouseEvent('mouseup', opts));
    btn.dispatchEvent(new MouseEvent('click', opts));
  }

  function block(e) {
    e.preventDefault();
    e.stopPropagation();
    e.stopImmediatePropagation();
  }

  /** 送信操作を検知した時の共通処理。ブロックした場合 true */
  function guard(e, root) {
    if (Date.now() < bypassUntil) return false;
    if (modalOpen) { block(e); return true; }
    if (!hasPowerPointAttachment(root)) return false; // 対象外 → 何もしない（通常送信）

    block(e);
    showModal().then((ok) => {
      if (ok) resend(root);
    });
    return true;
  }

  // ---------- パターンA: 送信ボタン ----------
  // Gmailのボタンは mousedown/mouseup で動作するため、押下の最初の段階で割り込む
  const POINTER_EVENTS = ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click'];
  let gestureBlockedUntil = 0;

  function onPointer(e) {
    if (Date.now() < bypassUntil) return;
    const btn = findSendButton(e.target);
    if (!btn) return;
    if (e.button !== undefined && e.button !== 0) return;

    // 同一クリック操作の後続イベント（mouseup/click等）もまとめて止める
    if (modalOpen || Date.now() < gestureBlockedUntil) { block(e); return; }

    if (e.type === 'pointerdown' || e.type === 'mousedown' || e.type === 'click') {
      if (guard(e, getComposeRoot(btn))) gestureBlockedUntil = Date.now() + 1000;
    }
  }
  POINTER_EVENTS.forEach((t) => window.addEventListener(t, onPointer, true));

  // ---------- パターンB: Ctrl+Enter / Cmd+Enter（＋ボタンにフォーカスしてEnter/Space） ----------
  function onKey(e) {
    if (modalOpen) return; // モーダル表示中はモーダル側で処理
    if (Date.now() < bypassUntil) return;

    const isEnter = e.key === 'Enter' || e.keyCode === 13;
    const isShortcut = isEnter && (e.ctrlKey || e.metaKey) && !e.altKey;
    const sendBtn = findSendButton(e.target);
    const isButtonKey = sendBtn && (isEnter || e.key === ' ');

    if (!isShortcut && !isButtonKey) return;
    const root = getComposeRoot(sendBtn || e.target);
    if (!root) return;
    guard(e, root);
  }
  window.addEventListener('keydown', onKey, true);
  // keypress/keyup 側で送信される場合に備え、モーダル表示中は止める
  ['keypress', 'keyup'].forEach((t) =>
    window.addEventListener(t, (e) => { if (modalOpen) block(e); }, true)
  );

  // ---------- 確認モーダル（Shadow DOMでGmailのCSSから隔離） ----------
  function showModal() {
    return new Promise((resolve) => {
      modalOpen = true;
      const prevFocus = document.activeElement;

      const host = document.createElement('div');
      host.id = 'gpg-modal-host';
      const shadow = host.attachShadow({ mode: 'closed' });
      shadow.innerHTML = `
        <style>
          .overlay{position:fixed;inset:0;background:rgba(0,0,0,.45);display:flex;
            align-items:center;justify-content:center;font-family:"Google Sans",Roboto,"Hiragino Sans","Meiryo",sans-serif}
          .box{background:#fff;color:#202124;border-radius:12px;width:min(440px,90vw);
            padding:24px;box-shadow:0 12px 40px rgba(0,0,0,.3)}
          .title{display:flex;align-items:center;gap:10px;font-size:18px;font-weight:600;margin:0 0 12px}
          .icon{width:28px;height:28px;border-radius:50%;background:#fce8e6;color:#d93025;
            display:flex;align-items:center;justify-content:center;font-weight:700}
          .msg{font-size:14px;line-height:1.7;white-space:pre-line;margin:0 0 20px}
          .btns{display:flex;justify-content:flex-end;gap:8px}
          button{font:inherit;font-size:14px;padding:8px 18px;border-radius:18px;cursor:pointer;border:1px solid transparent}
          .cancel{background:#0b57d0;color:#fff}
          .ok{background:#fff;color:#d93025;border-color:#dadce0}
          button:focus-visible{outline:3px solid #a8c7fa;outline-offset:2px}
        </style>
        <div class="overlay" role="presentation">
          <div class="box" role="alertdialog" aria-modal="true" aria-labelledby="t" aria-describedby="m">
            <p class="title" id="t"><span class="icon">!</span>送信前の確認</p>
            <p class="msg" id="m"></p>
            <div class="btns">
              <button class="cancel" type="button">キャンセル</button>
              <button class="ok" type="button">OK（送信する）</button>
            </div>
          </div>
        </div>`;
      shadow.getElementById('m').textContent = MESSAGE;
      const btnCancel = shadow.querySelector('.cancel');
      const btnOk = shadow.querySelector('.ok');
      const buttons = [btnCancel, btnOk];

      const close = (result) => {
        window.removeEventListener('keydown', onModalKey, true);
        host.remove();
        // 後続のマウスイベントが送信ボタンに届かないよう、少し遅らせて解除
        setTimeout(() => { modalOpen = false; }, 0);
        if (!result && prevFocus && prevFocus.focus) prevFocus.focus();
        resolve(result);
      };

      // モーダル表示中のキー操作はすべてここで処理し、Gmailのショートカットに渡さない
      function onModalKey(e) {
        block(e);
        const idx = buttons.indexOf(shadow.activeElement);
        if (e.key === 'Escape') close(false);
        else if (e.key === 'Tab') buttons[(idx + (e.shiftKey ? -1 : 1) + 2) % 2].focus();
        else if (e.key === 'Enter' || e.key === ' ') close(idx === 1);
      }

      btnCancel.addEventListener('click', () => close(false));
      btnOk.addEventListener('click', () => close(true));
      window.addEventListener('keydown', onModalKey, true);

      (document.body || document.documentElement).appendChild(host);
      btnCancel.focus(); // 誤操作防止のため既定フォーカスはキャンセル
    });
  }
})();
