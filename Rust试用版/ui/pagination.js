// 此脚本仅由本地程序在经过白名单过滤的预览页加载后注入。
window.startPreview = () => {
  const main = document.querySelector("main");
  if (!main || main.dataset.ready) return;
  const send = data => window.previewBridge.postMessage(JSON.stringify(data));
  // 仅在用户主动选择双向编辑时加载块映射。标准 A4 分页与剪贴板仍走原有路径。
  const source = document.getElementById("mdw-source");
  if (source) {
    const blocks = JSON.parse(source.textContent);
    const sourceLines = JSON.parse(source.dataset.lines);
    let version = Number(source.dataset.version);
    source.remove();
    main.dataset.ready = "1";
    main.classList.add("editing");
    let active = false;
    const automatic = source.dataset.auto === "1";
    const numberCell = "table.md2word-equation > tbody > tr > td:last-child";
    // 编号编辑不替换公式节点，也不发送 Markdown 修改消息。
    function editNumber(cell, index) {
      const original = cell.textContent.trim();
      const current = original.slice(1,-1);
      const field = document.createElement("input");
      field.className = "number-input";
      field.type = "text";
      field.maxLength = 20;
      field.autocomplete = "off";
      field.spellcheck = false;
      field.setAttribute("aria-label","公式编号");
      field.value = current;
      const hint = document.createElement("span");
      hint.className = "number-hint";
      hint.setAttribute("role","status");
      hint.textContent = (/[.-]/.test(current) ? "本章" : "全文") + "连续编号 · Enter 确认 · Esc 取消";
      cell.title = "";
      cell.classList.add("number-edit");
      cell.append(field, hint);
      // 当前行靠近视口底部时将说明放到上方。
      if (hint.getBoundingClientRect().bottom > window.innerHeight) hint.classList.add("above");
      window.getSelection()?.removeAllRanges();
      field.focus({preventScroll:true});
      field.select();

      function close() {
        field.onblur = null;
        document.removeEventListener("pointerdown", outside, true);
        field.remove();
        hint.remove();
        cell.classList.remove("number-edit");
        cell.title = "双击修改编号";
        active = false;
        delete window.finishNumberEdit;
      }
      function commit() {
        if (field.readOnly) return;
        const value = field.value.trim();
        if (value === current) return close();
        field.readOnly = true;
        send({type:"edit-number",version,index,current,value});
      }
      function outside(e) {
        if (!cell.contains(e.target) && e.button === 0) commit();
      }
      field.onkeydown = e => {
        if (field.readOnly || e.isComposing || e.keyCode===229) return;
        if (e.key==="Escape") {e.preventDefault(); close();}
        if (e.key==="Enter") {e.preventDefault(); commit();}
      };
      window.finishNumberEdit = (v, change, error) => {
        if (v!==version || !field.readOnly) return;
        if (error) {
          field.readOnly = false;
          field.setAttribute("aria-invalid","true");
          hint.classList.add("invalid");
          hint.textContent = error;
          field.focus({preventScroll:true});
          field.select();
          return;
        }
        close();
        // 一次遍历内完成替换，避免相邻编号相互覆盖。仅处理真实的交叉引用。
        const [oldPrefix,oldStart,prefix,start,count] = change;
        const replacements = new Map();
        for (let i=0; i<count; i++)
          replacements.set("(" + oldPrefix + (oldStart+i) + ")", "(" + prefix + (start+i) + ")");
        for (const node of main.querySelectorAll(numberCell + ", span.mdw-ref")) {
          const next = replacements.get(node.textContent.trim());
          if (next) node.textContent = next;
        }
      };
      field.onblur = commit;
      document.addEventListener("pointerdown", outside, true);
    }
    if (automatic) for (const cell of main.querySelectorAll(numberCell)) {
      cell.classList.add("editable-number");
      cell.title = "双击修改编号";
    }

    // 源码使用左侧的实际行号。长行折行时留空，不额外增加行号。
    function formulaEditor(box, field, index, first, number) {
      box.classList.add("formula-editor");
      const title = document.createElement("div");
      title.className = "formula-title";
      const heading = document.createElement("strong");
      heading.textContent = "编辑公式" + (number ? "  " + number : "");
      const current = document.createElement("span");
      title.append(heading,current);
      const row = document.createElement("div");
      row.className = "source-row";
      const gutter = document.createElement("div");
      gutter.className = "source-lines";
      gutter.setAttribute("aria-hidden","true");
      const measure = document.createElement("div");
      measure.className = "measure-lines";
      measure.setAttribute("aria-hidden","true");
      field.before(title,row);
      row.append(gutter,field,measure);
      field.setAttribute("aria-label","LaTeX 公式源码");
      field.spellcheck = false;
      let previous = -1, pending = 0;
      function highlight() {
        const active = field.value.slice(0,field.selectionEnd).split("\n").length - 1;
        if (previous !== active) {
          gutter.children[previous]?.classList.remove("current");
          previous = active;
          current.textContent = "Markdown 第 " + (first + active) + " 行";
          send({type:"edit-line",version,index,line:first+active});
        }
        gutter.children[active]?.classList.add("current");
        gutter.scrollTop = field.scrollTop;
      }
      function layout() {
        pending = 0;
        if (field.readOnly || !field.isConnected) return;
        if (field.value.length > 32768) {
          measure.replaceChildren();
          gutter.replaceChildren();
          highlight();
          return;
        }
        const lines = field.value.split("\n");
        // 仅测量正在编辑的公式，并合并同一帧内的多次键入。
        measure.style.width = field.clientWidth + "px";
        measure.replaceChildren(...lines.map(text=>{
          const el = document.createElement("div");
          el.textContent = text || "\u200b";
          return el;
        }));
        const heights = Array.from(measure.children, el=>el.offsetHeight);
        gutter.replaceChildren(...heights.map((height,i)=>{
          const el = document.createElement("div");
          el.textContent = first+i;
          el.style.height = height+"px";
          return el;
        }));
        highlight();
      }
      const refresh = () => {if (!pending) pending = requestAnimationFrame(layout);};
      field.addEventListener("input",refresh);
      field.addEventListener("scroll",()=>{gutter.scrollTop = field.scrollTop;});
      for (const name of ["click","keyup","select","selectionchange"]) field.addEventListener(name,highlight);
      new ResizeObserver(refresh).observe(field);
      refresh();
    }
    // 常规输入只同步原文。数学预览使用独立序号更新局部节点，不重载页面。
    function liveMath(box, field, actions, index, initial) {
      const panel = document.createElement("div");
      panel.className = "live-math";
      const status = document.createElement("div");
      status.className = "math-state";
      const output = document.createElement("div");
      output.className = "math-result";
      panel.append(status, output);
      if (initial) output.append(initial.cloneNode(true));
      status.textContent = "公式预览";
      let seq = 0, timer = 0, last = 0;
      function request() {
        if (field.readOnly) return;
        const text = field.value;
        if (!initial && !panel.isConnected && !/\$|\\(?:\(|\[)|(?:\x60{3,}|~{3,})math\b/.test(text)) return;
        if (!panel.isConnected) box.insertBefore(panel, actions);
        seq++;
        clearTimeout(timer);
        if (text.length > 32768) {
          panel.classList.add("pending");
          status.textContent = "当前编辑块过长，完成后查看排版";
          return;
        }
        // 短暂停顿后渲染，持续输入时也定期取最新内容。
        timer = setTimeout(() => {
          last = performance.now();
          const caret = Array.from(field.value.slice(0,field.selectionEnd)).length;
          send({type:"math-preview", version, index, seq, text:field.value, caret});
        }, Math.max(0, Math.min(75, last + 180 - performance.now())));
      }
      window.showLiveMath = (v, block, id, markup, error) => {
        if (v !== version || block !== index || id !== seq || field.readOnly) return;
        if (error) {
          panel.classList.add("pending");
          status.textContent = error + (output.firstChild ? " · 显示上次结果" : "");
          return;
        }
        // 仅接受本地转换并经同一预览白名单过滤的 MathML。
        const math = new DOMParser().parseFromString(markup,"text/html").body.firstElementChild;
        if (!math || math.localName !== "math") return;
        panel.classList.remove("pending");
        status.textContent = "公式预览";
        output.replaceChildren(math);
      };
      if (initial) box.insertBefore(panel, actions);
      else request();
      // 光标移到同段另一条行内公式时切换预览。
      function reposition() {
        if (panel.isConnected && !/^\s*(?:\$\$|\\\[)/.test(field.value)) request();
      }
      field.addEventListener("click", reposition);
      field.addEventListener("keyup", e => {
        if (!e.isComposing && /^(Arrow|Home|End)/.test(e.key)) reposition();
      });
      return {request, stop() {clearTimeout(timer); seq++;}};
    }
    for (const box of main.querySelectorAll(':scope > :is(div,section)[class^="mdw-"]')) {
      const index = Number(box.className.slice(4));
      if (typeof blocks[index] !== "string") continue;
      box.title = "双击编辑，Ctrl + Enter 完成，Esc 撤销本次编辑";
      box.ondblclick = event => {
        event.stopPropagation();
        if (active) return;
        active = true;
        const numberTarget = event.target.closest(".editable-number");
        if (numberTarget) return editNumber(numberTarget,index);
        box.title = "";
        const old = blocks[index];
        const field = document.createElement("textarea");
        const note = document.createElement("small");
        const actions = document.createElement("div");
        actions.className = "edit-actions";
        const accept = document.createElement("button");
        const cancel = document.createElement("button");
        accept.type = cancel.type = "button";
        accept.textContent = "完成";
        cancel.textContent = "取消";
        accept.title = "完成编辑 (Ctrl + Enter)";
        cancel.title = "撤销本次编辑 (Esc)";
        note.textContent = "Ctrl + Enter 完成 · Esc 取消";
        actions.append(note, cancel, accept);
        // 普通标题直接编辑文字。管道表格双击单元格只修改该格，其余情况编辑局部源码。
        let begin = (old.match(/^#{1,6}[ \t]+(?![\s\S]*\n)/) || [""])[0].length;
        let end = old.length;
        const cell = event.target.closest("td,th");
        if (cell && !cell.closest(".md2word-equation")) {
          const lines = old.split("\n");
          const row = cell.parentNode.rowIndex;
          // 手写表题可能在表格前，行号从真实表头开始计算。
          const header = lines.findIndex(line=>/^\s*\|/.test(line));
          const r = header + (row === 0 ? 0 : row + 1);
          const line = lines[r] || "";
          const stops = [...line.matchAll(/\|/g)].map(m=>m.index);
          if (/^\s*\|/.test(line) && /\|\s*$/.test(line) && !line.includes("\\|")
              && stops.length === cell.parentNode.cells.length + 1 && header >= 0) {
            const col = cell.cellIndex;
            const offset = r ? lines.slice(0,r).join("\n").length + 1 : 0;
            begin = offset + stops[col] + 1;
            end = offset + stops[col+1];
          }
        }
        const target = event.target.closest("math");
        const caption = event.target.closest("caption,figcaption");
        const initial = target || (caption || (cell && !cell.closest(".md2word-equation") ? cell : box)).querySelector("math");
        // 相邻公式没有空行时，按点中的公式定位，避免把邻近公式一并交给编辑框。
        if (target?.getAttribute("display") === "block" && !begin && end === old.length) {
          const displayed = Array.from(box.querySelectorAll('math[display="block"]'));
          const matches = [...old.matchAll(/(?<!\\)\$\$[\s\S]*?(?<!\\)\$\$|\\\[[\s\S]*?\\\]/g)];
          if (matches.length === displayed.length) {
            const match = matches[displayed.indexOf(target)];
            if (match) {
              begin = match.index;
              end = begin + match[0].length;
            }
          }
        }
        field.value = old.slice(begin,end);
        const before = old.slice(0,begin), after = old.slice(end);
        const scroll = window.scrollY;
        const number = initial?.closest(".md2word-equation")?.querySelector("td:last-child")?.textContent.trim();
        box.replaceChildren(field,actions);
        if (initial) {
          const first = sourceLines[index] + before.split("\n").length - 1;
          formulaEditor(box, field, index, first, number);
          note.textContent = "Ctrl + Enter 完成  ·  Esc 取消";
        }
        const live = liveMath(box,field,actions,index,initial);
        field.focus();
        function adjust() {
          field.style.height = "auto";
          field.style.height = Math.min(500, field.scrollHeight+8) + "px";
        }
        adjust();
        // 编辑公式时把光标放在公式内容末尾，保留定界符、标签和编号。
        const text = field.value;
        const math = /^\s*(?:\$\$|\\\[|(?:\x60{3,}|~{3,})math\b)/.test(text);
        const suffix = math && text.match(/(?:\s*\\(?:tag|label)\s*\{[^{}]*\})*\s*(?:\$\$|\\\]|\n\s*(?:\x60{3,}|~{3,}))\s*$/);
        if (suffix) field.setSelectionRange(suffix.index, suffix.index);
        else if (target) {
          const tex = target.querySelector("annotation")?.textContent;
          const position = tex ? text.indexOf(tex) : -1;
          if (position >= 0) field.setSelectionRange(position + tex.length,position + tex.length);
        } else field.select();
        // 只在打开公式时露出预览和操作按钮，键入时不反复滚动。
        if (initial && box.offsetHeight < window.innerHeight) box.scrollIntoView({block:"nearest"});

        let composing = false;
        const change = (done=false, undo=false) => {
          if (field.readOnly) return;
          if (!done) { adjust(); live.request(); }
          else live.stop();
          send({type:"edit",version,index,done,scroll,
                text:undo ? old : before + field.value + after});
        };
        function finish(undo) {
          if (field.readOnly || composing) return;
          change(true,undo);
          field.readOnly = true;
          accept.disabled = cancel.disabled = true;
          note.textContent = "正在刷新预览…";
        }
        field.oncompositionstart = () => {composing = true; live.stop();};
        field.oncompositionend = () => {composing = false; change();};
        field.oninput = e => {if (!composing && !e.isComposing) change();};
        field.onkeydown = e => {
          if (composing || e.isComposing || e.keyCode === 229) return;
          if (e.key === "Escape" || (e.ctrlKey && e.key === "Enter")) {
            e.preventDefault();
            finish(e.key === "Escape");
          }
        };
        window.resumeBlockEdit = nextVersion => {
          if (!field.readOnly || nextVersion <= version) return;
          version = nextVersion;
          field.readOnly = accept.disabled = cancel.disabled = false;
          note.textContent = "排版失败，请修改后再完成，或点取消";
          live.request();
          field.focus();
        };
        accept.onclick = () => finish(false);
        cancel.onclick = () => finish(true);
        // 切换窗口、输入法候选框等也会触发 blur，只有用户在预览内主动点到块外才提交。
        document.addEventListener("click", e => {
          if (!box.contains(e.target) && e.button === 0) finish(false);
        });
      };
    }
    send({type:"edit-ready", version});
    return;
  }
  const original = main.cloneNode(true);
  const pages = [];
  let area, current = 0, bottom;
  function nextPage() {
    const slot = document.createElement("section");
    slot.className = "sheet";
    slot.dataset.page = pages.length + 1;
    slot.innerHTML = '<div class="paper"><div class="content"></div></div>';
    main.append(slot);
    pages.push(slot);
    area = slot.firstChild.firstChild;
    bottom = area.getBoundingClientRect().bottom;
  }
  const fits = (node, reserve=0) => node.getBoundingClientRect().bottom + reserve <= bottom + 0.5;
  function place(node, reserve=0) {
    const occupied = !!area.firstChild;
    area.append(node);
    if (fits(node, reserve)) return;
    const height = node.getBoundingClientRect().height;
    if (height > area.clientHeight && node.matches("p,pre,blockquote,li") && !node.querySelector("table,ul,ol")) {
      splitText(node, occupied);
      return;
    }
    if (occupied) {
      node.remove();
      nextPage();
      area.append(node);
    }
    if (!fits(node)) shrink(node);
  }

  // 单页也容纳不下的整行表格或超高图片，缩小后仍然能看全。
  function shrink(node) {
    const ratio = (area.clientHeight - 32) / node.getBoundingClientRect().height;
    if (ratio < 1) node.style.zoom = String(ratio);
  }

  // 利用 Range 的实际行框定位跨页处，数学对象始终作为一个整体。
  function splitText(node, occupied) {
    while (!fits(node)) {
      const walker = document.createTreeWalker(node, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, {
        acceptNode(n) {
          if (n.nodeType === 3) return NodeFilter.FILTER_ACCEPT;
          if (n.localName === "math" || n.localName === "br") return NodeFilter.FILTER_ACCEPT;
          return NodeFilter.FILTER_SKIP;
        }
      });
      const r = document.createRange();
      r.setStart(node, 0);
      let n, found = false;
      while ((n = walker.nextNode())) {
        if (n.parentElement.closest("math")) continue;
        r.setEndAfter(n);
        if (fits(r)) continue;
        if (n.nodeType === 3) {
          let lo = 0, hi = n.length;
          while (lo < hi) {
            const mid = Math.ceil((lo + hi) / 2);
            r.setEnd(n, mid);
            if (fits(r)) lo = mid; else hi = mid - 1;
          }
          if (lo && /[\uD800-\uDBFF]/.test(n.data[lo-1])) lo--;
          r.setEnd(n, lo);
        } else r.setEndBefore(n);
        found = true;
        break;
      }
      if (!found || !r.toString().trim()) {
        if (!occupied) { shrink(node); break; }
        node.remove();
        nextPage();
        area.append(node);
        occupied = false;
        continue;
      }
      const first = node.cloneNode(false);
      first.append(r.extractContents());
      node.before(first);
      node.remove();
      // 跨页后的第一行仍然属于原段落，不能再缩进一次。
      if (node.matches("p")) {
        node.style.textIndent = "0";
        node.setAttribute("style",node.getAttribute("style").replace(/mso-char-indent-count:[^;]*;/gi,""));
      }
      nextPage();
      area.append(node);
      occupied = false;
    }
  }

  let tableId = 0;
  function placeTable(table) {
    if (table.classList.contains("md2word-equation") || !table.tBodies.length ||
        table.querySelector("[rowspan]")) return place(table);
    // 先按整张表测量列宽，再按行放置，续页表头不参与复制。
    area.append(table);
    if (fits(table)) return;
    const rows = Array.from(table.tBodies).flatMap(body => Array.from(body.rows));
    if (!rows.length) { table.remove(); return place(table); }
    const cells = Array.from(table.rows).find(row => [...row.cells].every(c=>c.colSpan===1))?.cells;
    const widths = cells ? Array.from(cells,c=>c.getBoundingClientRect().width) : [];
    table.remove();
    const shell = table.cloneNode(false);
    shell.dataset.logicalTable = String(++tableId);
    shell.style.tableLayout = "fixed";
    if (widths.length) {
      const cols = document.createElement("colgroup");
      // 使用相对列宽，选区复制到更窄的 Word 版心时也能等比缩放。
      const total = widths.reduce((a,b)=>a+b,0) || 1;
      for (const width of widths) {
        const col = document.createElement("col");
        col.style.width = (100 * width / total) + "%";
        cols.append(col);
      }
      shell.append(cols);
    }
    if (table.tHead) shell.append(table.tHead.cloneNode(true));
    function part(repeat) {
      const t = shell.cloneNode(true);
      if (repeat && t.tHead) t.tHead.dataset.repeat = "1";
      if (!repeat && table.caption) t.prepend(table.caption);
      t.createTBody();
      area.append(t);
      return t;
    }
    let t = part(false);
    for (const row of rows) {
      t.tBodies[0].append(row);
      if (fits(t)) continue;
      row.remove();
      if (!t.tBodies[0].rows.length) {
        const empty = area.children.length === 1;
        t.remove();
        if (!empty) nextPage();
        area.append(t);
      } else {
        nextPage();
        t = part(true);
      }
      t.tBodies[0].append(row);
      if (!fits(t)) shrink(t);
    }
    if (table.tFoot) t.append(table.tFoot);
  }

  function placeList(list) {
    let number = list.start || 1;
    let part = list.cloneNode(false);
    const items = Array.from(list.children);
    area.append(part);
    for (const item of items) {
      part.append(item);
      if (!fits(item)) {
        item.remove();
        if (!part.children.length) part.remove();
        if (area.firstChild) nextPage();
        part = list.cloneNode(false);
        if (part.tagName === "OL") part.start = number;
        area.append(part);
        part.append(item);
        if (!fits(item)) shrink(part);
      }
      number++;
    }
  }

  let zoom = 1;
  function resize() {
    const fit = Math.min(1,Math.max(.2,(document.documentElement.clientWidth-24)/794));
    main.style.setProperty("--fit",fit * zoom);
  }
  function report() {
    const frame = pages[0].getBoundingClientRect();
    const index = Math.min(pages.length, Math.max(1,1+Math.floor((innerHeight*.38-frame.top)/(frame.height+20))));
    if (index !== current) {
      current = index;
      send({type:"pages",page:index,count:pages.length});
    }
  }
  function paginate() {
    const input = Array.from(main.childNodes);
    main.replaceChildren();
    main.classList.add("paged");
    nextPage();
    for (let i=0;i<input.length;i++) {
      let n = input[i];
      if (n.nodeType === 3 && !n.textContent.trim()) continue;
      if (n.nodeType !== 1) {
        const p = document.createElement("p");
        p.append(n); n = p;
      }
      if (n.style.pageBreakBefore === "always" && area.childElementCount) nextPage();
      if (n.matches("table")) placeTable(n);
      else if (n.matches("ul,ol")) placeList(n);
      else {
        const next = input.slice(i+1,i+5).find(x=>x.nodeType===1);
        let reserve = n.matches("h1,h2,h3,h4,h5,h6") && next ? 42 : 0;
        if (next?.matches("p[align=center],.md2word-equation") &&
            !n.matches("p[align=center],.md2word-equation")) {
          area.append(next);
          reserve = Math.min(area.clientHeight / 2, next.getBoundingClientRect().height + 22);
          next.remove();
        }
        place(n,reserve);
      }
    }
    for (const slot of pages) {
      const label = document.createElement("span");
      label.className = "pageNo";
      label.dataset.text = slot.dataset.page + " / " + pages.length;
      slot.firstChild.append(label);
    }
    window.mdPager = {
      setZoom(factor) {
        zoom = factor;
        resize();
        report();
      },
      go(delta) {
        const index = Math.min(pages.length,Math.max(1,current+delta));
        window.scrollTo(window.scrollX, pages[index-1].offsetTop-12);
      }
    };
    resize();
    report();
    window.addEventListener("resize",()=>{resize();report();});
    window.addEventListener("scroll",report,{passive:true});
  }

  // 将选区端点扩展到整个公式，移除页框、页码和重复表头。
  function selection() {
    const s = getSelection();
    if (!s.rangeCount || s.isCollapsed) return null;
    const r = s.getRangeAt(0).cloneRange();
    if (!r.intersectsNode(main)) return null;
    if (!main.contains(r.startContainer)) r.setStart(main,0);
    if (!main.contains(r.endContainer)) r.setEnd(main,main.childNodes.length);
    const element = n=>n.nodeType===1 ? n : n.parentElement;
    const a=element(r.startContainer).closest("math"), b=element(r.endContainer).closest("math");
    if (a) r.setStartBefore(a);
    if (b) r.setEndAfter(b);
    // 从公式中间开始拖选到编号时，Range 会略过左侧空单元格。
    // 保留完整的三列结构。只复制公式或只选编号时不扩展选区。
    const startCell = element(r.startContainer).closest("td");
    if (startCell?.cellIndex === 1 && !startCell.contains(r.endContainer)) {
      const table = startCell.closest("table");
      const cells = startCell.parentElement.cells;
      if (table?.rows.length === 1 && cells.length === 3 &&
          !cells[0].textContent.trim() && startCell.querySelector('math[display="block"]') &&
          /^\(.+\)$/.test(cells[2].textContent.trim())) r.setStartBefore(table);
    }
    const wrap=document.createElement("div");
    let frag=r.cloneContents();
    for (let el=element(r.commonAncestorContainer); el && el!==main && !el.classList.contains("content"); el=el.parentElement) {
      if (el.matches("td,th")) break;
      if (el.matches("p,li,ul,ol,em,strong,b,i,code,pre,blockquote,h1,h2,h3,h4,h5,h6,tr,tbody,thead,tfoot,table,caption,figcaption")) {
        const parent=el.cloneNode(false);
        parent.append(frag);
        frag=parent;
        if (el.matches("caption,figcaption")) break;
      }
    }
    wrap.append(frag);
    wrap.querySelectorAll(".pageNo,thead[data-repeat]").forEach(n=>n.remove());
    wrap.querySelectorAll(".sheet,.paper,.content").forEach(n=>n.replaceWith(...n.childNodes));
    // 将跨页选区还原成同一张表，避免 Word 在分页处插入空段或第二张表。
    const pieces = new Map();
    for (const t of wrap.querySelectorAll("table[data-logical-table]")) {
      const id = t.dataset.logicalTable;
      delete t.dataset.logicalTable;
      if (!pieces.has(id)) {
        pieces.set(id,t);
        continue;
      }
      const first = pieces.get(id);
      const body = first.tBodies[0] || first.createTBody();
      for (const part of Array.from(t.tBodies)) body.append(...part.childNodes);
      if (t.tFoot) first.append(t.tFoot);
      t.remove();
    }
    return wrap.innerHTML;
  }
  function copy(html) {
    if (html) send({type:"copy",html});
  }
  const menu = document.createElement("div");
  menu.id="copyMenu";
  menu.hidden=true;
  document.body.append(menu);
  const hide=()=>{menu.hidden=true;};
  function option(text,fn) {
    const button = document.createElement("button");
    button.textContent=text;
    button.onmousedown=e=>e.preventDefault();
    button.onclick=()=>{hide();fn();};
    menu.append(button);
  }
  document.addEventListener("contextmenu",e=>{
    e.preventDefault();
    const formula=e.target.closest("math");
    const selected=selection();
    menu.replaceChildren();
    if(selected) option("复制",()=>copy(selected));
    if(formula) {
      option("复制公式",()=>copy(formula.outerHTML));
      const tex=formula.querySelector("annotation");
      if(tex) option("复制 LaTeX",()=>send({type:"text",text:tex.textContent}));
    }
    option("复制全部（含公式）",()=>copy(original.innerHTML));
    option("全选",()=>getSelection().selectAllChildren(main));
    menu.hidden=false;
    menu.style.left=Math.max(2,Math.min(e.clientX,innerWidth-menu.offsetWidth-6))+"px";
    menu.style.top=Math.max(2,Math.min(e.clientY,innerHeight-menu.offsetHeight-6))+"px";
  });
  document.addEventListener("mousedown",e=>{if(!menu.contains(e.target)) hide();});
  document.addEventListener("keydown",e=>{
    if(e.key==="Escape") hide();
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase()==="a") {
      e.preventDefault();
      hide();
      getSelection().selectAllChildren(main);
    }
  });
  window.addEventListener("blur",hide);
  window.addEventListener("scroll",hide,{passive:true});
  document.addEventListener("copy",e=>{
    const selected=selection();
    if(selected) {e.preventDefault();copy(selected);}
  });
  main.dataset.ready="1";
  try { paginate(); }
  catch (err) {
    main.classList.remove("paged");
    main.replaceChildren(...original.cloneNode(true).childNodes);
    send({type:"error",message:String(err)});
  }
};
