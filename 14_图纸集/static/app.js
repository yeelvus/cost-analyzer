const state = {
  projects: [],
  project: null,
  mode: "workshop",
  tree: null,
  drawing: null,
  versionId: null,
  compare: null,
};

const $ = (id) => document.getElementById(id);
const status = (text) => { $("status").textContent = text || ""; };

async function api(path, options = {}) {
  const response = await fetch(path, options);
  const type = response.headers.get("content-type") || "";
  if (type.includes("application/json")) {
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "请求没有完成。");
    return data;
  }
  if (!response.ok) throw new Error("请求没有完成。");
  return response;
}

function dialog(html) {
  const node = $("dialog");
  node.innerHTML = html;
  node.showModal();
  return node;
}

function closeDialog() {
  $("dialog").close();
}

async function refreshProjects(selectId) {
  const data = await api("/api/projects");
  state.projects = data.projects;
  const select = $("project-select");
  select.innerHTML = state.projects.map((item) => `<option value="${item.id}">${escapeHtml(item.name)}</option>`).join("");
  if (!state.projects.length) {
    select.innerHTML = `<option value="">还没有工程</option>`;
    state.project = null;
    $("tree").innerHTML = "";
    return;
  }
  const id = selectId || state.project?.id || state.projects[0].id;
  select.value = id;
  await openProject(id);
}

async function openProject(id) {
  state.project = await api(`/api/projects/${id}`);
  state.mode = state.project.view_mode;
  markMode();
  await loadTree();
  state.drawing = null;
  renderDetail();
  clearView();
}

function markMode() {
  $("mode-workshop").classList.toggle("on", state.mode === "workshop");
  $("mode-discipline").classList.toggle("on", state.mode === "discipline");
}

async function loadTree() {
  state.tree = await api(`/api/projects/${state.project.id}/tree?mode=${state.mode}`);
  const root = $("tree");
  root.innerHTML = "";
  if (state.tree.head) {
    const line = document.createElement("p");
    line.className = "hint";
    line.textContent = `当前套 S${state.tree.head.seq} ${state.tree.head.message}`;
    root.appendChild(line);
  }
  const childKey = state.mode === "discipline" ? "workshops" : "disciplines";
  for (const node of state.tree.nodes) {
    const block = document.createElement("div");
    block.className = "node";
    block.innerHTML = `<div class="name">${escapeHtml(node.name)}</div>`;
    for (const child of node[childKey] || []) {
      const sub = document.createElement("div");
      sub.className = "node";
      sub.innerHTML = `<div>${escapeHtml(child.name)}</div>`;
      for (const drawing of child.drawings) {
        const button = document.createElement("button");
        button.type = "button";
        button.className = "sheet" + (drawing.status === "void" ? " void" : "") + (state.drawing?.id === drawing.id ? " current" : "");
        const mark = drawing.status === "void" ? "作废 " : "";
        const behind = drawing.pdf_behind ? " · PDF未跟上" : "";
        const setMark = drawing.in_set === false
          ? " · 不在当前套"
          : (drawing.set_seq && drawing.set_seq !== drawing.current_seq ? ` · 当前套V${drawing.set_seq}` : "");
        button.textContent = `${mark}${drawing.number}｜${drawing.title || "未命名"} · V${drawing.current_seq || "-"}${behind}${setMark}`;
        button.onclick = () => selectDrawing(drawing.id);
        sub.appendChild(button);
      }
      block.appendChild(sub);
    }
    root.appendChild(block);
  }
}

async function selectDrawing(id) {
  state.drawing = await api(`/api/drawings/${state.project.id}/${id}`);
  const current = state.drawing.versions.find((item) => item.is_current) || state.drawing.versions[0];
  state.versionId = current ? current.id : null;
  renderDetail();
  await showVersion(state.versionId);
  await loadTree();
}

function renderDetail() {
  const body = $("detail-body");
  const drawing = state.drawing;
  if (!drawing) {
    body.innerHTML = "";
    return;
  }
  const versions = drawing.versions.map((version) => {
    const forms = version.files.map((file) => file.form === "cad" ? "CAD" : "PDF").join("、") || "无文件";
    return `<tr class="${version.id === state.versionId ? "version-on" : ""}">
      <td><button type="button" data-version="${version.id}">V${version.seq}${version.is_current ? " 当前" : ""}</button></td>
      <td>${escapeHtml(version.received_on || "")}<br>${escapeHtml(version.batch || "")}</td>
      <td>${escapeHtml(version.owner_rev || "")}</td>
      <td>${forms}<br>${escapeHtml(version.note || "")}</td>
    </tr>`;
  }).join("");
  body.innerHTML = `
    <p><strong>${escapeHtml(drawing.workshop_name)}／${escapeHtml(drawing.discipline_name)}／${escapeHtml(drawing.number)}</strong><br>${escapeHtml(drawing.title || "")}</p>
    ${drawing.pdf_behind ? `<p class="hint">PDF 还停在较早版本，最新输出不会拿旧 PDF 充当当前版。</p>` : ""}
    <label>图名 <input id="edit-title" value="${escapeAttr(drawing.title || "")}"></label>
    <label>图号 <input id="edit-number" value="${escapeAttr(drawing.number)}"></label>
    <label>车间
      <select id="edit-workshop">${options(state.project.workshops, drawing.workshop_id)}</select>
    </label>
    <label>专业
      <select id="edit-discipline">${options(state.project.disciplines, drawing.discipline_id)}</select>
    </label>
    <button type="button" id="save-correct">保存管理信息</button>
    <button type="button" id="toggle-void">${drawing.status === "void" ? "取消作废" : "标记作废"}</button>
    <p class="hint">改车间、专业、图号或图名只记为管理修正，不新开一版。</p>
    <table>
      <thead><tr><th>版本</th><th>收图</th><th>业主修订号</th><th>文件</th></tr></thead>
      <tbody>${versions}</tbody>
    </table>`;
  body.querySelectorAll("[data-version]").forEach((button) => {
    button.onclick = () => showVersion(button.dataset.version);
  });
  $("save-correct").onclick = saveCorrect;
  $("toggle-void").onclick = toggleVoid;
}

function options(list, selected) {
  return list.map((item) => `<option value="${item.id}" ${item.id === selected ? "selected" : ""}>${escapeHtml(item.name)}</option>`).join("");
}

async function saveCorrect() {
  try {
    state.drawing = await api(`/api/drawings/${state.project.id}/${state.drawing.id}/correct`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        title: $("edit-title").value,
        number: $("edit-number").value,
        workshop_id: $("edit-workshop").value,
        discipline_id: $("edit-discipline").value,
      }),
    });
    status("已保存管理信息，没有新增版本。");
    renderDetail();
    await loadTree();
  } catch (error) {
    status(error.message);
  }
}

async function toggleVoid() {
  const statusValue = state.drawing.status === "void" ? "active" : "void";
  state.drawing = await api(`/api/drawings/${state.project.id}/${state.drawing.id}/status`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ status: statusValue }),
  });
  renderDetail();
  await loadTree();
}

function clearView() {
  $("view-single").innerHTML = "";
  $("view-left").innerHTML = "";
  $("view-right").innerHTML = "";
  $("warnings").textContent = "";
}

async function showVersion(versionId) {
  if (!versionId) return;
  state.versionId = versionId;
  state.compare = null;
  $("view-split").hidden = true;
  $("view-single").hidden = false;
  const version = state.drawing.versions.find((item) => item.id === versionId);
  const cadFile = version.files.find((file) => file.form === "cad" && (file.has_geometry || file.geometry_rel));
  const pdf = version.files.find((file) => file.form === "pdf");
  if (cadFile) {
    $("view-single").innerHTML = `<img alt="CAD 预览" src="/api/versions/${state.project.id}/${versionId}/cad.svg?ts=${Date.now()}">`;
  } else if (pdf) {
    $("view-single").innerHTML = `<img alt="PDF 预览" src="/api/versions/${state.project.id}/${versionId}/page.png?ts=${Date.now()}">`;
  } else {
    $("view-single").innerHTML = `<p class="hint">这个版本没有可查看的图形。</p>`;
  }
  renderDetail();
}

function newProjectDialog() {
  const node = dialog(`
    <h3>新建工程</h3>
    <label>项目名称 <input id="p-name" placeholder="例如：某某厂区"></label>
    <label>车间／栋号，一行一个 <textarea id="p-shops" rows="4">A车间\nB车间</textarea></label>
    <label>专业，一行一个 <textarea id="p-discs" rows="4">建筑\n结构</textarea></label>
    <label>默认目录
      <select id="p-mode"><option value="workshop">先车间，后专业</option><option value="discipline">先专业，后车间</option></select>
    </label>
    <p class="hint">两种目录是同一批图纸的两种看法。以后可以切换，图纸不会复制一份。</p>
    <button type="button" class="primary" id="p-create">建立</button>
    <button type="button" id="p-cancel">取消</button>`);
  node.querySelector("#p-cancel").onclick = closeDialog;
  node.querySelector("#p-create").onclick = async () => {
    try {
      const created = await api("/api/projects", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          name: node.querySelector("#p-name").value,
          workshops: node.querySelector("#p-shops").value.split(/\n+/),
          disciplines: node.querySelector("#p-discs").value.split(/\n+/),
          view_mode: node.querySelector("#p-mode").value,
        }),
      });
      closeDialog();
      await refreshProjects(created.id);
      status("工程已建立。");
    } catch (error) {
      status(error.message);
    }
  };
}

function importDialog() {
  if (!state.project) return;
  const node = dialog(`
    <h3>导入来图</h3>
    <label>DXF、DWG 或 PDF <input id="file" type="file" accept=".dxf,.dwg,.pdf"></label>
    <p class="hint">原始文件会留下。登记和以后的查看用工作副本。DWG 会转成 DXF 再按图框管理。</p>
    <button type="button" class="primary" id="go">导入</button>
    <button type="button" id="cancel">取消</button>`);
  node.querySelector("#cancel").onclick = closeDialog;
  node.querySelector("#go").onclick = async () => {
    const file = node.querySelector("#file").files[0];
    if (!file) return;
    const body = new FormData();
    body.append("file", file);
    status("正在导入…");
    try {
      const imported = await api(`/api/projects/${state.project.id}/import`, { method: "POST", body });
      closeDialog();
      (imported.warnings || []).forEach((item) => status(item));
      registerDialog(imported);
    } catch (error) {
      status(error.message);
    }
  };
}

function registerDialog(imported) {
  const shops = options(state.project.workshops);
  const discs = options(state.project.disciplines);
  const node = dialog(`
    <h3>登记图框 · ${escapeHtml(imported.filename)}</h3>
    <div class="frame-box" id="pick"></div>
    <p class="hint" id="pick-hint">在图上拖一个范围。不拖则按整张图或整页登记。</p>
    <div id="pdf-page"></div>
    <div class="grid">
      <label>车间 <select id="r-shop">${shops}</select></label>
      <label>专业 <select id="r-disc">${discs}</select></label>
      <label>图号 <input id="r-number" placeholder="建施-01"></label>
      <label>图名 <input id="r-title" placeholder="一层平面图"></label>
      <label>收图日期 <input id="r-date" type="date"></label>
      <label>收图批次 <input id="r-batch"></label>
      <label>业主修订号 <input id="r-owner"></label>
      <label>出图日期 <input id="r-plot" type="date"></label>
    </div>
    <label>更新说明 <input id="r-note"></label>
    <label class="inline"><input id="r-hist" type="checkbox"> 历史补录，不替换当前采用版本</label>
    <label class="inline"><input id="r-attach" type="checkbox"> 这是当前图纸同一版本的另一种文件</label>
    <p class="hint">登记信息写在工程里，不会改业主图签上的字。</p>
    <button type="button" class="primary" id="save">登记这一张</button>
    <button type="button" id="stage">放入待提交</button>
    <button type="button" id="done">完成</button>`);
  const bounds = { value: null };
  if (imported.kind === "pdf") {
    const page = document.createElement("label");
    page.textContent = "页码（从 1 开始）";
    const input = document.createElement("input");
    input.id = "r-page";
    input.type = "number";
    input.min = "1";
    input.value = "1";
    page.appendChild(input);
    node.querySelector("#pdf-page").appendChild(page);
    loadPdfPick(imported, 0, bounds);
    input.onchange = () => loadPdfPick(imported, Number(input.value) - 1, bounds);
  } else {
    const img = document.createElement("img");
    img.src = `/api/projects/${state.project.id}/imports/${imported.id}/preview.svg?ts=${Date.now()}`;
    img.onload = () => bindSvgPick(img, bounds);
    node.querySelector("#pick").appendChild(img);
  }
  node.querySelector("#done").onclick = () => { closeDialog(); loadTree(); };
  node.querySelector("#save").onclick = () => saveRegistration(imported, bounds);
  node.querySelector("#stage").onclick = () => stageRegistration(imported, bounds);
}

async function loadPdfPick(imported, page, bounds) {
  bounds.value = null;
  const meta = await api(`/api/projects/${state.project.id}/imports/${imported.id}/page.json?page=${page}`);
  const img = document.createElement("img");
  img.src = `/api/projects/${state.project.id}/imports/${imported.id}/page.png?page=${page}&ts=${Date.now()}`;
  img.dataset.zoom = meta.zoom;
  img.dataset.page = page;
  const box = $("dialog").querySelector("#pick");
  box.innerHTML = "";
  box.appendChild(img);
  img.onload = () => bindImagePick(img, bounds);
}

function bindSvgPick(img, bounds) {
  // SVG 用 img 显示时读不到 data 属性。改成内嵌对象。
  fetch(img.src).then((response) => response.text()).then((text) => {
    const box = img.parentElement;
    box.innerHTML = text;
    const svg = box.querySelector("svg");
    const xmin = Number(svg.dataset.xmin);
    const ymin = Number(svg.dataset.ymin);
    const xmax = Number(svg.dataset.xmax);
    const ymax = Number(svg.dataset.ymax);
    let start = null;
    svg.onpointerdown = (event) => {
      start = cadPoint(svg, event, xmin, ymin, xmax, ymax);
    };
    svg.onpointerup = (event) => {
      if (!start) return;
      const end = cadPoint(svg, event, xmin, ymin, xmax, ymax);
      bounds.value = normalize(start, end);
      $("dialog").querySelector("#pick-hint").textContent =
        `图框 ${fmt(bounds.value.xmin)},${fmt(bounds.value.ymin)} — ${fmt(bounds.value.xmax)},${fmt(bounds.value.ymax)}`;
      start = null;
    };
  });
}

function cadPoint(svg, event, xmin, ymin, xmax, ymax) {
  const rect = svg.getBoundingClientRect();
  const vx = (event.clientX - rect.left) / rect.width * (xmax - xmin);
  const vy = (event.clientY - rect.top) / rect.height * (ymax - ymin);
  return { x: xmin + vx, y: ymax - vy };
}

function bindImagePick(img, bounds) {
  const zoom = Number(img.dataset.zoom || 1.4);
  let start = null;
  img.onpointerdown = (event) => { start = pdfPoint(img, event, zoom); };
  img.onpointerup = (event) => {
    if (!start) return;
    const end = pdfPoint(img, event, zoom);
    bounds.value = { x0: Math.min(start.x, end.x), y0: Math.min(start.y, end.y), x1: Math.max(start.x, end.x), y1: Math.max(start.y, end.y) };
    $("dialog").querySelector("#pick-hint").textContent = "已选页面区域。";
    start = null;
  };
}

function pdfPoint(img, event, zoom) {
  const rect = img.getBoundingClientRect();
  const px = (event.clientX - rect.left) / rect.width * img.naturalWidth;
  const py = (event.clientY - rect.top) / rect.height * img.naturalHeight;
  return { x: px / zoom, y: py / zoom };
}

function normalize(a, b) {
  return {
    xmin: Math.min(a.x, b.x),
    ymin: Math.min(a.y, b.y),
    xmax: Math.max(a.x, b.x),
    ymax: Math.max(a.y, b.y),
  };
}

function sheetFromDialog(imported, bounds) {
  const node = $("dialog");
  const sheet = {
    workshop_id: node.querySelector("#r-shop").value,
    discipline_id: node.querySelector("#r-disc").value,
    number: node.querySelector("#r-number").value,
    title: node.querySelector("#r-title").value,
    received_on: node.querySelector("#r-date").value,
    batch: node.querySelector("#r-batch").value,
    owner_rev: node.querySelector("#r-owner").value,
    plot_date: node.querySelector("#r-plot").value,
    note: node.querySelector("#r-note").value,
    historical: node.querySelector("#r-hist").checked,
    confirm_same_version: node.querySelector("#r-attach").checked,
  };
  if (imported.kind === "pdf") {
    sheet.page_index = Number(node.querySelector("#r-page").value) - 1;
    if (bounds.value && bounds.value.x1 - bounds.value.x0 > 2) sheet.region = bounds.value;
  } else if (bounds.value && bounds.value.xmax - bounds.value.xmin > 0.01) {
    sheet.boundary = bounds.value;
  }
  if (sheet.confirm_same_version && state.versionId) sheet.attach_version_id = state.versionId;
  return sheet;
}

async function stageRegistration(imported, bounds) {
  const node = $("dialog");
  const sheet = sheetFromDialog(imported, bounds);
  try {
    const result = await api(`/api/projects/${state.project.id}/stage`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ import_id: imported.id, sheets: [sheet] }),
    });
    status(`已放入待提交，共 ${result.sheets.length} 张。还没有新版本。`);
    node.querySelector("#r-number").value = "";
    node.querySelector("#r-title").value = "";
    bounds.value = null;
  } catch (error) {
    status(error.message);
  }
}

async function saveRegistration(imported, bounds) {
  const node = $("dialog");
  const sheet = sheetFromDialog(imported, bounds);
  try {
    const result = await api(`/api/projects/${state.project.id}/register`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ import_id: imported.id, sheets: [sheet] }),
    });
    const item = result.sheets[0];
    status(item.action === "attach" ? "已挂到同一版本。" : `已登记为 V${item.seq}。`);
    node.querySelector("#r-number").value = "";
    node.querySelector("#r-title").value = "";
    bounds.value = null;
    await loadTree();
  } catch (error) {
    status(error.message);
  }
}

function compareDialog() {
  if (!state.drawing) {
    status("先在左侧选一张图。");
    return;
  }
  const versions = state.drawing.versions.map((item) => `<option value="${item.id}">V${item.seq}</option>`).join("");
  const node = dialog(`
    <h3>对比 ${escapeHtml(state.drawing.number)}</h3>
    <div class="grid">
      <label>较旧的一版 <select id="c-old">${versions}</select></label>
      <label>较新的一版 <select id="c-new">${versions}</select></label>
      <label>平移 X <input id="c-dx" type="number" value="0" step="0.1"></label>
      <label>平移 Y <input id="c-dy" type="number" value="0" step="0.1"></label>
      <label>旋转 <select id="c-rot"><option value="0">0°</option><option value="90">90°</option><option value="180">180°</option><option value="270">270°</option></select></label>
      <label class="inline"><input id="c-title" type="checkbox"> 不比较图签</label>
    </div>
    <p class="hint">灰色是相同部分，绿色是新增，红色虚线是删除或修改前的轮廓。对比色不写回原图，也不会为了对齐去拉伸图纸。</p>
    <button type="button" class="primary" id="run">比较</button>
    <button type="button" id="cancel">关闭</button>`);
  node.querySelector("#cancel").onclick = closeDialog;
  node.querySelector("#run").onclick = async () => {
    try {
      const result = await api(`/api/projects/${state.project.id}/compare`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          old_id: node.querySelector("#c-old").value,
          new_id: node.querySelector("#c-new").value,
          align: {
            dx: Number(node.querySelector("#c-dx").value || 0),
            dy: Number(node.querySelector("#c-dy").value || 0),
            rot: Number(node.querySelector("#c-rot").value || 0),
          },
          ignore_title: node.querySelector("#c-title").checked,
          same_opacity: 0.35,
        }),
      });
      const oldId = node.querySelector("#c-old").value;
      const newId = node.querySelector("#c-new").value;
      closeDialog();
      state.compare = result;
      const warnings = (result.warnings || []).join(" ");
      const stats = result.stats || {};
      $("warnings").textContent = `相同 ${stats.same || stats.same_ink || 0}，新增 ${stats.added || 0}，删除 ${stats.removed || 0}，修改 ${stats.modified || 0}。${warnings}`;
      if (result.kind === "cad") {
        $("view-single").hidden = false;
        $("view-split").hidden = true;
        $("view-single").innerHTML = result.svg;
      } else {
        $("view-single").hidden = false;
        $("view-split").hidden = true;
        $("view-single").innerHTML = `<img alt="PDF 差异" src="/api/projects/${state.project.id}/download?rel=${encodeURIComponent(result.image)}&inline=1">`;
      }
      if ($("side-by-side").checked) await showSideByIds(oldId, newId);
    } catch (error) {
      status(error.message);
    }
  };
  const oldSelect = node.querySelector("#c-old");
  const newSelect = node.querySelector("#c-new");
  if (state.drawing.versions.length > 1) {
    oldSelect.value = state.drawing.versions[state.drawing.versions.length - 1].id;
    newSelect.value = state.drawing.versions[0].id;
  }
}

async function showSideByIds(oldId, newId) {
  if (!oldId || !newId) return;
  $("view-single").hidden = true;
  $("view-split").hidden = false;
  const paint = (target, versionId) => {
    const version = state.drawing.versions.find((item) => item.id === versionId);
    const cadFile = version.files.find((file) => file.form === "cad" && (file.has_geometry || file.geometry_rel));
    const src = cadFile
      ? `/api/versions/${state.project.id}/${versionId}/cad.svg`
      : `/api/versions/${state.project.id}/${versionId}/page.png`;
    target.innerHTML = `<img alt="版本" src="${src}?ts=${Date.now()}">`;
  };
  paint($("view-left"), oldId);
  paint($("view-right"), newId);
}

function exportDialog() {
  if (!state.project) return;
  const node = dialog(`
    <h3>汇编导出</h3>
    <label>范围
      <select id="e-scope">
        <option value="all">整个项目</option>
        <option value="workshop">指定车间／栋号</option>
        <option value="discipline">指定专业</option>
        <option value="both">车间＋专业</option>
      </select>
    </label>
    <label>车间 <select id="e-shop">${options(state.project.workshops)}</select></label>
    <label>专业 <select id="e-disc">${options(state.project.disciplines)}</select></label>
    <label>版本 <select id="e-hist"><option value="0">当前套。还没有套图提交时，用每张图的当前采用版本</option><option value="1">包含全部历史版本，分列不叠加</option></select></label>
    <label>顺序 <select id="e-order"><option value="workshop">车间 → 专业 → 图号</option><option value="discipline">专业 → 车间 → 图号</option></select></label>
    <p class="hint">CAD 汇编是一个 DWG，只收已登记的图框范围，不把整份原图复制进去。没有 CAD 的图会写进说明，不会悄悄用旧版代替。提交过套图之后，不勾选历史时只输出当前套里的版本。</p>
    <button type="button" class="primary" data-form="cad">CAD 汇编</button>
    <button type="button" data-form="pdf">PDF 图册</button>
    <button type="button" data-form="delivery">最新交付包</button>
    <button type="button" data-form="package">完整工程包</button>
    <button type="button" id="cancel">关闭</button>`);
  node.querySelector("#cancel").onclick = closeDialog;
  node.querySelectorAll("[data-form]").forEach((button) => {
    button.onclick = () => runExport(button.dataset.form);
  });
}

async function runExport(form) {
  const node = $("dialog");
  const scope = node.querySelector("#e-scope").value;
  const payload = {
    form,
    history: node.querySelector("#e-hist").value === "1",
    order: node.querySelector("#e-order").value,
    workshop_id: scope === "workshop" || scope === "both" ? node.querySelector("#e-shop").value : "",
    discipline_id: scope === "discipline" || scope === "both" ? node.querySelector("#e-disc").value : "",
  };
  status("正在导出…");
  try {
    const result = await api(`/api/projects/${state.project.id}/export`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const warnings = (result.warnings || []).join(" ");
    $("warnings").textContent = warnings;
    const rel = result.dwg || result.dxf || result.path;
    if (rel) {
      const link = document.createElement("a");
      link.href = `/api/projects/${state.project.id}/download?rel=${encodeURIComponent(rel)}`;
      link.textContent = result.complete === false ? "下载（内容不完整，请先看说明）" : "下载";
      $("warnings").appendChild(document.createElement("br"));
      $("warnings").appendChild(link);
    }
    status(result.complete === false ? "导出完成，但有图纸没写进去。" : "导出完成。");
    closeDialog();
  } catch (error) {
    status(error.message);
  }
}

function openPackage() {
  const node = dialog(`
    <h3>打开完整工程包</h3>
    <label>选择以前导出的完整工程包 <input id="pkg" type="file" accept=".zip"></label>
    <button type="button" class="primary" id="go">打开</button>
    <button type="button" id="cancel">取消</button>`);
  node.querySelector("#cancel").onclick = closeDialog;
  node.querySelector("#go").onclick = async () => {
    const file = node.querySelector("#pkg").files[0];
    if (!file) return;
    const body = new FormData();
    body.append("file", file);
    try {
      const project = await api("/api/packages", { method: "POST", body });
      closeDialog();
      await refreshProjects(project.id);
      status("工程包已打开。");
    } catch (error) {
      status(error.message);
    }
  };
}

const CHANGE_LABEL = {
  added: "新增",
  modified: "修改",
  unchanged: "未变",
  removed: "移除",
  carried: "沿用",
  uncertain: "待核",
};

function statLine(stats) {
  if (!stats) return "";
  return Object.keys(CHANGE_LABEL)
    .filter((key) => stats[key])
    .map((key) => `${CHANGE_LABEL[key]} ${stats[key]}`)
    .join("，");
}

function diffTable(items) {
  const rows = items.map((item) => `<tr>
    <td class="chg-${item.change}">${CHANGE_LABEL[item.change] || item.change}</td>
    <td>${escapeHtml(item.workshop_name)}／${escapeHtml(item.discipline_name)}</td>
    <td>${escapeHtml(item.number)}${item.seq ? ` · V${item.seq}` : ""}</td>
    <td>${escapeHtml(item.reason || "")}${(item.warnings || []).length ? `<br>${escapeHtml(item.warnings.join(" "))}` : ""}</td>
  </tr>`).join("");
  return `<div class="diff-scroll"><table class="diff-table">
    <thead><tr><th>差异</th><th>分类</th><th>图号</th><th>说明</th></tr></thead>
    <tbody>${rows}</tbody>
  </table></div>`;
}

function snapshotPayload(node) {
  const mode = node.querySelector("input[name='s-mode']:checked").value;
  return {
    message: node.querySelector("#s-message").value,
    received_on: node.querySelector("#s-date").value,
    mode,
    ignore_title: !node.querySelector("#s-title").checked,
  };
}

async function snapshotDialog() {
  if (!state.project) return;
  const projectId = state.project.id;
  let stage;
  let history;
  try {
    [stage, history] = await Promise.all([
      api(`/api/projects/${projectId}/stage`),
      api(`/api/projects/${projectId}/snapshots`),
    ]);
  } catch (error) {
    status(error.message);
    return;
  }
  const node = dialog(`
    <h3>提交一套</h3>
    <p class="hint">待提交里的图会和当前套比较。几何相同的沿用原版本，不开新版本。补图保留这次没交来的图；整套则把它们移出当前套。读不全的图不会被当成没有差异。</p>
    <div id="stage-list"></div>
    <div class="grid">
      <label>提交说明 <input id="s-message" placeholder="第二套施工图"></label>
      <label>收图日期 <input id="s-date" type="date"></label>
    </div>
    <label class="inline"><input type="radio" name="s-mode" value="patch" checked> 补图，没交来的沿用上一套</label>
    <label class="inline"><input type="radio" name="s-mode" value="full"> 整套，没交来的从当前套移除</label>
    <label class="inline"><input id="s-title" type="checkbox"> 图签里的变化也算修改</label>
    <button type="button" id="s-plan">查看差异</button>
    <button type="button" class="primary" id="s-commit" disabled>提交这一套</button>
    <button type="button" id="cancel">关闭</button>
    <div id="s-diff"></div>
    <h3>已提交的套</h3>
    <div id="s-history"></div>`);
  let planned = false;
  const markStale = () => {
    planned = false;
    node.querySelector("#s-commit").disabled = true;
  };
  const paintStage = (data) => {
    const box = node.querySelector("#stage-list");
    if (!data.sheets.length) {
      box.innerHTML = `<p class="hint">待提交是空的。导入来图后，用「放入待提交」把图放进来。</p>`;
      return;
    }
    box.innerHTML = `<ul>${data.sheets.map((item) =>
      `<li>${escapeHtml(item.workshop_name)}／${escapeHtml(item.discipline_name)}／${escapeHtml(item.number)} ${escapeHtml(item.title || "")}
        <button type="button" data-unstage="${item.id}">移出</button></li>`).join("")}</ul>`;
    box.querySelectorAll("[data-unstage]").forEach((button) => {
      button.onclick = async () => {
        try {
          const next = await api(`/api/projects/${projectId}/stage/remove`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ id: button.dataset.unstage }),
          });
          paintStage(next);
          markStale();
        } catch (error) {
          status(error.message);
        }
      };
    });
  };
  const paintHistory = (data) => {
    const box = node.querySelector("#s-history");
    if (!data.snapshots.length) {
      box.innerHTML = `<p class="hint">还没有提交过套图。</p>`;
      return;
    }
    const options = data.snapshots.map((item) => `<option value="${item.id}">S${item.seq} ${escapeHtml(item.message)}</option>`).join("");
    box.innerHTML = `<ul>${data.snapshots.map((item) => {
      const kind = item.mode === "full" ? "整套" : "补图";
      return `<li>S${item.seq} ${escapeHtml(item.message)} · ${kind}${item.received_on ? ` · ${escapeHtml(item.received_on)}` : ""}<br>${escapeHtml(statLine(item.stats) || "没有差异记录")}</li>`;
    }).join("")}</ul>
    ${data.snapshots.length > 1 ? `<div class="grid">
      <label>较旧的一套 <select id="h-old">${options}</select></label>
      <label>较新的一套 <select id="h-new">${options}</select></label>
    </div><button type="button" id="h-diff">比较这两套</button><div id="h-result"></div>` : ""}`;
    if (data.snapshots.length > 1) {
      const selects = box.querySelectorAll("select");
      selects[0].value = data.snapshots[1].id;
      selects[1].value = data.snapshots[0].id;
      box.querySelector("#h-diff").onclick = async () => {
        try {
          const result = await api(`/api/projects/${projectId}/snapshots/diff`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              old_id: box.querySelector("#h-old").value,
              new_id: box.querySelector("#h-new").value,
            }),
          });
          box.querySelector("#h-result").innerHTML = `<p>S${result.old.seq} → S${result.new.seq}：${escapeHtml(statLine(result.stats) || "没有差异")}</p>${diffTable(result.items)}`;
        } catch (error) {
          status(error.message);
        }
      };
    }
  };
  paintStage(stage);
  paintHistory(history);
  node.querySelector("#cancel").onclick = closeDialog;
  node.querySelectorAll("input[name='s-mode'], #s-title").forEach((input) => {
    input.onchange = markStale;
  });
  node.querySelector("#s-plan").onclick = async () => {
    try {
      const plan = await api(`/api/projects/${projectId}/snapshots/plan`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(snapshotPayload(node)),
      });
      const intro = plan.parent_seq ? `对照 S${plan.parent_seq}` : "这是第一套";
      const outside = (plan.outside || []).map((item) =>
        `${item.workshop_name}／${item.discipline_name}／${item.number}`).join("、");
      node.querySelector("#s-diff").innerHTML = `<p>${intro}：${escapeHtml(statLine(plan.stats) || "没有差异")}</p>${diffTable(plan.items)}
        ${outside ? `<p class="hint">这些图不在本次提交里：${escapeHtml(outside)}</p>` : ""}`;
      const changed = ["added", "modified", "uncertain", "removed"].some((key) => plan.stats[key]);
      planned = changed;
      node.querySelector("#s-commit").disabled = !changed;
      if (!changed) status("和当前套没有差异，不能提交。");
    } catch (error) {
      status(error.message);
    }
  };
  node.querySelector("#s-commit").onclick = async () => {
    if (!planned) return;
    try {
      const result = await api(`/api/projects/${projectId}/snapshots`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(snapshotPayload(node)),
      });
      closeDialog();
      await loadTree();
      status(`已提交 S${result.seq}。${statLine(result.stats)}`);
    } catch (error) {
      status(error.message);
    }
  };
}

function escapeHtml(text) {
  return String(text).replace(/[&<>]/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[char]));
}
function escapeAttr(text) {
  return escapeHtml(text).replace(/"/g, "&quot;");
}
function fmt(number) {
  return Number(number).toFixed(2);
}

$("project-select").onchange = (event) => openProject(event.target.value);
$("new-project").onclick = newProjectDialog;
$("open-package").onclick = openPackage;
$("import-file").onclick = importDialog;
$("snapshot").onclick = () => { snapshotDialog().catch((error) => status(error.message)); };
$("compare").onclick = compareDialog;
$("export").onclick = exportDialog;
$("mode-workshop").onclick = async () => {
  if (!state.project) return;
  await api(`/api/projects/${state.project.id}/view`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ view_mode: "workshop" }) });
  state.mode = "workshop";
  markMode();
  await loadTree();
};
$("mode-discipline").onclick = async () => {
  if (!state.project) return;
  await api(`/api/projects/${state.project.id}/view`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ view_mode: "discipline" }) });
  state.mode = "discipline";
  markMode();
  await loadTree();
};
$("side-by-side").onchange = () => {
  if (!$("side-by-side").checked) {
    $("view-split").hidden = true;
    $("view-single").hidden = false;
  }
};

refreshProjects().catch((error) => status(error.message));
