const dom = (id) => document.getElementById(id);

const state = {
  students: {},
  rooms: [],
  suspended: [],
  warnings: [],
  advice: [],
  roomSize: 4,
  filterGender: "全部",
  search: "",
  selectedId: null,
  generatedAt: null,
  versions: loadVersions(),
};

let draggedId = null;
let toastTimer = null;

function init() {
  dom("loginForm").addEventListener("submit", handleLogin);
  dom("demoBtn").addEventListener("click", loadDemo);
  dom("uploadForm").addEventListener("submit", uploadAndMatch);
  dom("saveVersionBtn").addEventListener("click", saveVersion);
  dom("restoreVersionBtn").addEventListener("click", restoreVersion);
  dom("deleteVersionBtn").addEventListener("click", deleteVersion);
  dom("exportBtn").addEventListener("click", exportExcel);
  dom("searchInput").addEventListener("input", (event) => {
    state.search = event.target.value.trim();
    render();
  });
  document.querySelectorAll(".tab").forEach((tab) => {
    tab.addEventListener("click", () => {
      state.filterGender = tab.dataset.gender;
      document.querySelectorAll(".tab").forEach((item) => item.classList.remove("active"));
      tab.classList.add("active");
      render();
    });
  });

  document.addEventListener("dragstart", handleDragStart);
  document.addEventListener("dragover", handleDragOver);
  document.addEventListener("dragleave", handleDragLeave);
  document.addEventListener("drop", handleDrop);
  document.addEventListener("dragend", () => {
    draggedId = null;
    document.querySelectorAll(".drag-over").forEach((item) => item.classList.remove("drag-over"));
  });
  renderVersions();
  render();
}

function handleLogin(event) {
  event.preventDefault();
  const username = dom("username").value.trim();
  const password = dom("password").value;
  if (username === "admin" && password === "admin123") {
    dom("loginView").classList.add("hidden");
    dom("appView").classList.remove("hidden");
    return;
  }
  showToast("账号或密码不正确。默认账号 admin，密码 admin123。");
}

async function loadDemo() {
  try {
    setBusy(true);
    const response = await fetch("/api/demo");
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "示例数据加载失败");
    applyResult(data);
    showToast("已生成示例分配方案。");
  } catch (error) {
    showToast(error.message);
  } finally {
    setBusy(false);
  }
}

async function uploadAndMatch(event) {
  event.preventDefault();
  const official = dom("officialFile").files[0];
  const survey = dom("surveyFile").files[0];
  if (!official || !survey) {
    showToast("请同时上传官方名单和问卷汇总表。");
    return;
  }

  const formData = new FormData();
  formData.append("official", official);
  formData.append("survey", survey);
  formData.append("roomSize", dom("roomSize").value || "4");

  try {
    setBusy(true);
    const response = await fetch("/api/match", { method: "POST", body: formData });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "导入匹配失败");
    applyResult(data);
    showToast("智能匹配完成。");
  } catch (error) {
    showToast(error.message);
  } finally {
    setBusy(false);
  }
}

function applyResult(data) {
  state.students = Object.fromEntries((data.students || []).map((student) => [student.id, student]));
  state.rooms = data.rooms || [];
  state.suspended = data.suspended || [];
  state.warnings = data.warnings || [];
  state.advice = data.advice || [];
  state.roomSize = data.roomSize || 4;
  state.generatedAt = data.generatedAt || Date.now();
  state.selectedId = Object.keys(state.students)[0] || null;
  recomputeRooms();
  render();
}

function setBusy(isBusy) {
  [dom("demoBtn"), dom("exportBtn"), dom("saveVersionBtn")].forEach((button) => {
    button.disabled = isBusy;
  });
}

function handleDragStart(event) {
  const card = event.target.closest(".student-card");
  if (!card) return;
  draggedId = card.dataset.studentId;
  event.dataTransfer.effectAllowed = "move";
  event.dataTransfer.setData("text/plain", draggedId);
}

function handleDragOver(event) {
  if (!draggedId) return;
  const target = event.target.closest(".student-card, .drop-zone");
  if (!target) return;
  event.preventDefault();
  target.classList.add("drag-over");
}

function handleDragLeave(event) {
  const target = event.target.closest(".student-card, .drop-zone");
  if (target) target.classList.remove("drag-over");
}

function handleDrop(event) {
  if (!draggedId) return;
  const targetCard = event.target.closest(".student-card");
  const targetZone = event.target.closest(".drop-zone");
  event.preventDefault();
  document.querySelectorAll(".drag-over").forEach((item) => item.classList.remove("drag-over"));

  if (targetCard && targetCard.dataset.studentId && targetCard.dataset.studentId !== draggedId) {
    swapStudents(draggedId, targetCard.dataset.studentId);
    return;
  }
  if (targetZone?.dataset.dropZone === "suspended") {
    moveToSuspended(draggedId);
    return;
  }
  if (targetZone?.dataset.roomId) {
    moveToRoom(draggedId, targetZone.dataset.roomId);
  }
}

function locateStudent(id) {
  for (let roomIndex = 0; roomIndex < state.rooms.length; roomIndex += 1) {
    const index = state.rooms[roomIndex].students.indexOf(id);
    if (index !== -1) return { type: "room", roomIndex, index };
  }
  const suspendedIndex = state.suspended.indexOf(id);
  if (suspendedIndex !== -1) return { type: "suspended", index: suspendedIndex };
  return null;
}

function removeStudent(id) {
  const loc = locateStudent(id);
  if (!loc) return null;
  if (loc.type === "room") {
    state.rooms[loc.roomIndex].students.splice(loc.index, 1);
  } else {
    state.suspended.splice(loc.index, 1);
  }
  return loc;
}

function setLocation(loc, id) {
  if (loc.type === "room") {
    state.rooms[loc.roomIndex].students[loc.index] = id;
  } else {
    state.suspended[loc.index] = id;
  }
}

function moveToRoom(id, roomId) {
  const room = state.rooms.find((item) => item.id === roomId);
  if (!room || room.students.includes(id)) return;
  if (room.students.length >= state.roomSize) {
    showToast("目标寝室已满。拖到具体学生卡片上可以互换位置。");
    return;
  }
  removeStudent(id);
  room.students.push(id);
  state.selectedId = id;
  afterManualChange([roomId]);
}

function moveToSuspended(id) {
  if (state.suspended.includes(id)) return;
  const loc = removeStudent(id);
  if (!loc) return;
  state.suspended.push(id);
  state.selectedId = id;
  const affected = loc.type === "room" ? [state.rooms[loc.roomIndex].id] : [];
  afterManualChange(affected);
}

function swapStudents(firstId, secondId) {
  const firstLoc = locateStudent(firstId);
  const secondLoc = locateStudent(secondId);
  if (!firstLoc || !secondLoc) return;
  setLocation(firstLoc, secondId);
  setLocation(secondLoc, firstId);
  state.selectedId = firstId;
  const affected = [firstLoc, secondLoc]
    .filter((loc) => loc.type === "room")
    .map((loc) => state.rooms[loc.roomIndex].id);
  afterManualChange([...new Set(affected)]);
}

function afterManualChange(affectedRoomIds) {
  recomputeRooms();
  render();
  const affectedRooms = state.rooms.filter((room) => affectedRoomIds.includes(room.id));
  const conflictRoom = affectedRooms.find((room) => room.conflicts.length);
  if (conflictRoom) {
    showToast(`${conflictRoom.id} 出现硬性冲突：${conflictRoom.conflicts[0]}`);
    return;
  }
  const tieRoom = affectedRooms.find((room) => room.ties.length);
  if (tieRoom) {
    showToast(`${tieRoom.id} 形成地缘纽带：${tieRoom.ties[0]}`);
    return;
  }
  showToast("调整已应用。");
}

function recomputeRooms() {
  state.rooms.forEach((room) => {
    const members = room.students.map((id) => state.students[id]).filter(Boolean);
    const meta = roomMeta(members);
    room.score = meta.score;
    room.conflicts = meta.conflicts;
    room.ties = meta.ties;
    room.anchors = meta.anchors;
  });
}

function hardConflicts(a, b) {
  const conflicts = [];
  if (a.gender !== b.gender) conflicts.push("性别不一致");
  if ((a.smoking === "sensitive" && b.smoking === "smoker") || (b.smoking === "sensitive" && a.smoking === "smoker")) {
    conflicts.push("抽烟底线冲突");
  }
  if (new Set([a.sleep, b.sleep]).size === 2 && [a.sleep, b.sleep].includes("early") && [a.sleep, b.sleep].includes("late")) {
    conflicts.push("极端作息冲突");
  }
  if (a.avoidRoommateIds?.includes(b.id) || b.avoidRoommateIds?.includes(a.id)) {
    conflicts.push("备注回避同住");
  }
  return conflicts;
}

function pairScore(a, b) {
  const conflicts = hardConflicts(a, b);
  if (conflicts.length) return conflicts.length * 10000;
  const sleep = { early: 0, normal: 1, late: 2 };
  const game = { low: 0, medium: 1, high: 2 };
  const noise = { sensitive: 0, moderate: 1, tolerant: 2 };
  const ac = { cool: 0, mid: 1, warm: 2 };
  let score = 0;
  score += Math.abs((sleep[a.sleep] ?? 1) - (sleep[b.sleep] ?? 1)) * 100;
  score += Math.abs((game[a.gameFreq] ?? 1) - (game[b.gameFreq] ?? 1)) * 18;
  if ((a.gameFreq === "high" && b.gameTolerance === "sensitive") || (b.gameFreq === "high" && a.gameTolerance === "sensitive")) {
    score += 45;
  }
  score += Math.abs((noise[a.noise] ?? 1) - (noise[b.noise] ?? 1)) * 16;
  if (a.hygiene !== b.hygiene) score += 10;
  score += Math.abs((ac[a.acTemp] ?? 1) - (ac[b.acTemp] ?? 1)) * 8;
  if (a.nap !== b.nap && ![a.nap, b.nap].includes("flexible")) score += 8;
  if (a.social !== b.social && ![a.social, b.social].includes("neutral")) score += 8;
  if (preferredPair(a, b)) score -= 5000;
  if (a.undergradSchool && a.undergradSchool === b.undergradSchool) score -= 14;
  else if (a.undergradCity && a.undergradCity === b.undergradCity) score -= 10;
  else if (a.origin && a.origin === b.origin) score -= 5;
  return score;
}

function preferredPair(a, b) {
  return a.preferredRoommateIds?.includes(b.id) || b.preferredRoommateIds?.includes(a.id);
}

function unmatchedPreferencePenalty(student, members) {
  if (!student.preferredRoommateIds?.length) return 0;
  const roomIds = new Set(members.filter((member) => member.id !== student.id).map((member) => member.id));
  return student.preferredRoommateIds.some((id) => roomIds.has(id)) ? 0 : 2500;
}

function roomMeta(members) {
  const conflicts = [];
  const ties = [];
  let score = 0;
  for (let i = 0; i < members.length; i += 1) {
    for (let j = i + 1; j < members.length; j += 1) {
      const first = members[i];
      const second = members[j];
      hardConflicts(first, second).forEach((conflict) => {
        conflicts.push(`${first.name} / ${second.name}：${conflict}`);
      });
      if (first.undergradSchool && first.undergradSchool === second.undergradSchool) {
        ties.push(`${first.name} / ${second.name}：本科同校 ${first.undergradSchool}`);
      } else if (first.undergradCity && first.undergradCity === second.undergradCity) {
        ties.push(`${first.name} / ${second.name}：本科同城 ${first.undergradCity}`);
      } else if (first.origin && first.origin === second.origin) {
        ties.push(`${first.name} / ${second.name}：生源同乡 ${first.origin}`);
      }
      if (preferredPair(first, second)) {
        ties.push(`${first.name} / ${second.name}：备注意向同住`);
      }
      score += pairScore(first, second);
    }
  }
  members.forEach((student) => {
    score += unmatchedPreferencePenalty(student, members);
  });
  if (members.length && !members.some((student) => student.isHomeSchool || student.isLocal)) score += 20;
  const anchors = members.filter((student) => student.isHomeSchool || student.isLocal).map((student) => student.name);
  return { score, conflicts, ties, anchors };
}

function render() {
  recomputeRooms();
  renderStats();
  renderRooms();
  renderSuspended();
  renderDetail();
  renderWarnings();
  renderVersions();
}

function renderStats() {
  const total = Object.keys(state.students).length;
  const conflicts = state.rooms.filter((room) => room.conflicts.length).length;
  dom("totalCount").textContent = total;
  dom("roomCount").textContent = state.rooms.length;
  dom("suspendedCount").textContent = state.suspended.length;
  dom("conflictCount").textContent = conflicts;
  dom("versionCount").textContent = state.versions.length;
  dom("generatedAt").textContent = state.generatedAt ? `方案时间：${new Date(state.generatedAt).toLocaleString()}` : "等待导入数据";
}

function renderRooms() {
  const grid = dom("roomGrid");
  const empty = dom("emptyState");
  grid.innerHTML = "";
  const hasData = Object.keys(state.students).length > 0;
  empty.classList.toggle("hidden", hasData);
  grid.classList.toggle("hidden", !hasData);
  if (!hasData) return;

  const rooms = state.rooms.filter(roomVisible);
  if (!rooms.length) {
    grid.innerHTML = '<div class="empty-state"><h2>没有符合筛选条件的寝室</h2><p>可切换筛选或清空搜索。</p></div>';
    return;
  }

  rooms.forEach((room) => {
    const roomSize = Number(state.roomSize) || 4;
    const members = room.students.map((id) => state.students[id]).filter(Boolean);
    const slotCount = Math.max(roomSize, members.length, 4);
    const slots = Array.from({ length: slotCount }, (_item, index) => members[index] || null);
    const roomNode = document.createElement("article");
    roomNode.className = ["room", room.conflicts.length ? "conflict" : "", room.ties.length ? "tie" : ""].filter(Boolean).join(" ");
    roomNode.dataset.roomId = room.id;
    roomNode.classList.add("drop-zone");
    roomNode.style.display = "block";
    roomNode.style.height = "auto";
    roomNode.style.overflow = "visible";
    roomNode.innerHTML = `
      <header class="room-head">
        <div class="room-title">
          <strong>${escapeHtml(room.id)}</strong>
          <span>${escapeHtml(room.gender)}生 · ${members.length}/${roomSize} 人</span>
        </div>
        ${roomStatus(room)}
      </header>
      <div class="room-body">
        <div class="bed-list">
          ${slots.map((student, index) => renderBedSlot(student, index)).join("")}
        </div>
        ${renderRoomFoot(room)}
      </div>
    `;
    grid.appendChild(roomNode);
  });
}

function roomStatus(room) {
  if (room.conflicts.length) return '<span class="room-status danger">需复核</span>';
  if (room.ties.length || room.anchors.length) return '<span class="room-status good">有纽带</span>';
  return '<span class="room-status">稳定</span>';
}

function roomVisible(room) {
  if (state.filterGender === "风险" && !room.conflicts.length) return false;
  if (["男", "女"].includes(state.filterGender) && room.gender !== state.filterGender) return false;
  if (!state.search) return true;
  const keyword = state.search.toLowerCase();
  return room.students.some((id) => studentMatches(state.students[id], keyword));
}

function studentMatches(student, keyword) {
  if (!student) return false;
  return [
    student.id,
    student.name,
    student.gender,
    student.origin,
    student.undergradSchool,
    student.undergradCity,
    student.sleepLabel,
    student.gameLabel,
  ]
    .filter(Boolean)
    .some((value) => String(value).toLowerCase().includes(keyword));
}

function renderRoomFoot(room) {
  const conflicts = room.conflicts || [];
  const ties = room.ties || [];
  const anchors = room.anchors || [];
  const classes = ["room-foot", conflicts.length ? "conflict-text" : ties.length ? "tie-text" : ""].filter(Boolean);
  const text = roomFootText(conflicts, ties, anchors);
  return `<footer class="${classes.join(" ")}" title="${escapeHtml(text)}">${escapeHtml(text)}</footer>`;
}

function roomFootText(conflicts, ties, anchors) {
  if (conflicts.length) return `风险：${summarizeReasons(conflicts).join("；")}`;
  if (ties.length) return `纽带：${summarizeReasons(ties).join("；")}`;
  if (anchors.length) return `本地/本校带动：${compactNames(anchors)}`;
  return "暂无明显本科/生源纽带";
}

function summarizeReasons(items) {
  const reasons = [];
  items.forEach((item) => {
    const reason = String(item).split("：").slice(1).join("：").trim() || String(item).trim();
    if (!reasons.includes(reason)) reasons.push(reason);
  });
  const visible = reasons.slice(0, 4);
  const rest = reasons.length - visible.length;
  return rest > 0 ? [...visible, `另有 ${rest} 类原因`] : visible;
}

function compactNames(names) {
  const visible = names.slice(0, 4).join("、");
  return names.length > 4 ? `${visible} 等 ${names.length} 人` : visible;
}

function renderBedSlot(student, index) {
  if (student) return renderStudentCard(student);
  return `
    <div class="empty-bed">
      <strong>空床位 ${index + 1}</strong>
      <span>可拖入学生</span>
    </div>
  `;
}

function renderStudentCard(student) {
  const classes = [
    "student-card",
    student.id === state.selectedId ? "selected" : "",
    student.missingSurvey ? "missing" : "",
    student.smoking === "smoker" ? "smoker" : "",
    student.smoking === "sensitive" ? "sensitive" : "",
    student.sleep === "early" ? "early" : "",
    student.sleep === "late" ? "late" : "",
  ].filter(Boolean);
  return `
    <div class="${classes.join(" ")}" draggable="true" data-student-id="${escapeHtml(student.id)}" onclick="selectStudent('${escapeAttr(student.id)}')">
      <div class="student-main">
        <strong title="${escapeHtml(student.name)}">${escapeHtml(student.name)} <span class="student-sex">${escapeHtml(student.gender)}</span></strong>
        <span>${escapeHtml(student.id)}</span>
      </div>
      <div class="tag-row">
        ${studentTags(student).join("")}
      </div>
    </div>
  `;
}

function studentTags(student) {
  const tags = [];
  if (student.sleepLabel) tags.push(tag(student.sleepLabel, student.sleep === "late" ? "amber" : student.sleep === "early" ? "green" : ""));
  const smokingTag = smokingLabelTag(student);
  if (smokingTag) tags.push(tag(smokingTag.text, smokingTag.color));
  if (student.isLocal) tags.push(tag("本地", "green"));
  if (student.isHomeSchool) tags.push(tag("本校", "green"));
  if (student.remarkRoommates?.length) tags.push(tag("备注同住", "green"));
  if (student.avoidRoommates?.length) tags.push(tag("避免同住", "red"));
  if (student.roomPreference) tags.push(tag("宿舍要求", "amber"));
  if (student.gameFreq === "high") tags.push(tag("游戏高频", "amber"));
  if (student.missingSurvey) tags.push(tag("漏报", "amber"));
  return tags;
}

function smokingLabelTag(student) {
  if (student.smoking === "smoker") return { text: "抽烟", color: "red" };
  if (student.smoking === "sensitive") return { text: "介意烟味", color: "green" };
  const raw = String(student.smokingLabel || "").trim();
  if (["是", "yes", "y", "true", "1"].includes(raw.toLowerCase())) {
    return { text: "抽烟", color: "red" };
  }
  if (["否", "无", "不", "no", "n", "false", "0"].includes(raw.toLowerCase())) {
    return { text: "不抽烟", color: "" };
  }
  if (raw) {
    return { text: raw, color: "" };
  }
  return { text: "不抽烟", color: "" };
}

function tag(text, color) {
  if (!text) return "";
  const label = compactTagText(text);
  const title = label === text ? "" : ` title="${escapeHtml(text)}"`;
  return `<span class="tag ${color || ""}"${title}>${escapeHtml(label)}</span>`;
}

function compactTagText(text) {
  const value = String(text || "").trim();
  if (["是", "yes", "y", "true", "1"].includes(value.toLowerCase())) return "抽烟";
  if (["否", "无", "不", "no", "n", "false", "0"].includes(value.toLowerCase())) return "不抽烟";
  if (value.length <= 10) return value;
  if (/呼噜|鼾/.test(value)) return "怕打呼";
  if (/安静|吵|噪音|噪声|声音|外放/.test(value)) return "安静需求";
  if (/不抽烟|无烟|吸烟|抽烟/.test(value)) return "无烟需求";
  if (/同寝|同住|室友|舍友|寝室/.test(value)) return "备注要求";
  if (/朝南|南向|阳面|采光/.test(value)) return "朝南需求";
  if (/游戏|开麦|连麦|语音/.test(value)) return "游戏要求";
  if (/作息|早睡|晚睡|熬夜|睡/.test(value)) return "作息要求";
  return "备注要求";
}

function renderSuspended() {
  const pool = dom("suspendedPool");
  pool.innerHTML = "";
  if (!state.suspended.length) {
    pool.innerHTML = '<div class="muted">暂无混寝挂起人员。</div>';
  } else {
    state.suspended.forEach((id) => {
      const student = state.students[id];
      if (!student) return;
      const wrapper = document.createElement("div");
      wrapper.innerHTML = renderStudentCard(student);
      pool.appendChild(wrapper.firstElementChild);
    });
  }

  const adviceList = dom("adviceList");
  adviceList.innerHTML = "";
  (state.advice || []).forEach((text) => {
    const item = document.createElement("div");
    item.className = "advice";
    item.textContent = text;
    adviceList.appendChild(item);
  });
}

function renderDetail() {
  const detail = dom("studentDetail");
  const student = state.students[state.selectedId];
  if (!student) {
    detail.className = "student-detail muted";
    detail.textContent = "单击学生卡片查看表单填写结果。";
    return;
  }
  detail.className = "student-detail";
  const remarkRoommates = student.remarkRoommates?.length ? student.remarkRoommates.join("、") : "无";
  const avoidRoommates = student.avoidRoommates?.length ? student.avoidRoommates.join("、") : "无";
  const optionalRows = [
    detailRowIf("备注意向", remarkRoommates, student.remarkRoommates?.length),
    detailRowIf("备注回避", avoidRoommates, student.avoidRoommates?.length),
    detailRowIf("宿舍要求", student.roomPreference, student.roomPreference),
  ].join("");
  detail.innerHTML = `
    <div class="detail-name">
      <h3>${escapeHtml(student.name)}</h3>
      <span>${escapeHtml(student.id)}</span>
    </div>
    <dl class="detail-grid">
      ${detailRow("性别", student.gender)}
      ${detailRow("手机", student.phone || "未填")}
      ${detailRow("生源地", student.origin || "未填")}
      ${detailRow("本科院校", student.undergradSchool || "未填")}
      ${detailRow("本科所在地", student.undergradCity || "未填")}
      ${detailRow("本地/本校", `${student.isLocal ? "本地 " : ""}${student.isHomeSchool ? "本校" : ""}` || "否")}
      ${optionalRows}
      ${detailRow("抽烟", student.smokingLabel)}
      ${detailRow("作息", student.sleepLabel)}
      ${detailRow("游戏", student.gameLabel)}
      ${detailRow("噪音", student.noiseLabel)}
      ${detailRow("备注", student.remark || "无")}
    </dl>
  `;
}

function detailRow(label, value) {
  return `<dt>${escapeHtml(label)}</dt><dd>${escapeHtml(value)}</dd>`;
}

function detailRowIf(label, value, condition) {
  return condition ? detailRow(label, value) : "";
}

function renderWarnings() {
  const list = dom("warningList");
  list.innerHTML = "";
  const roomWarnings = state.rooms.flatMap((room) => room.conflicts.map((text) => `${room.id}：${text}`));
  const warnings = [...roomWarnings, ...(state.warnings || [])];
  if (!warnings.length) {
    list.innerHTML = '<div class="muted">暂无异常提示。</div>';
    return;
  }
  warnings.slice(0, 80).forEach((text) => {
    const item = document.createElement("div");
    item.className = `warning ${text.includes("冲突") ? "danger" : ""}`;
    item.textContent = text;
    list.appendChild(item);
  });
}

window.selectStudent = function selectStudent(id) {
  state.selectedId = id;
  render();
};

function saveVersion() {
  if (!Object.keys(state.students).length) {
    showToast("当前还没有可保存的方案。");
    return;
  }
  const name = `版本 ${new Date().toLocaleString()}`;
  const snapshot = {
    id: String(Date.now()),
    name,
    savedAt: Date.now(),
    students: Object.values(state.students),
    rooms: structuredClone(state.rooms),
    suspended: [...state.suspended],
    warnings: [...state.warnings],
    advice: [...state.advice],
    roomSize: state.roomSize,
    generatedAt: state.generatedAt,
  };
  state.versions.unshift(snapshot);
  persistVersions();
  renderVersions();
  showToast("当前方案已保存。");
}

function restoreVersion() {
  const id = dom("versionSelect").value;
  const version = state.versions.find((item) => item.id === id);
  if (!version) {
    showToast("请选择一个已保存版本。");
    return;
  }
  state.students = Object.fromEntries(version.students.map((student) => [student.id, student]));
  state.rooms = structuredClone(version.rooms);
  state.suspended = [...version.suspended];
  state.warnings = [...version.warnings];
  state.advice = [...version.advice];
  state.roomSize = Number(version.roomSize) || 4;
  state.generatedAt = version.generatedAt;
  state.selectedId = Object.keys(state.students)[0] || null;
  render();
  showToast("已恢复所选版本。");
}

function deleteVersion() {
  const id = dom("versionSelect").value;
  if (!id) return;
  state.versions = state.versions.filter((item) => item.id !== id);
  persistVersions();
  renderVersions();
  showToast("版本已删除。");
}

function renderVersions() {
  const select = dom("versionSelect");
  const current = select.value;
  select.innerHTML = "";
  if (!state.versions.length) {
    const option = document.createElement("option");
    option.textContent = "暂无保存版本";
    option.value = "";
    select.appendChild(option);
    return;
  }
  state.versions.forEach((version) => {
    const option = document.createElement("option");
    option.value = version.id;
    option.textContent = version.name;
    select.appendChild(option);
  });
  if (current && state.versions.some((version) => version.id === current)) {
    select.value = current;
  }
}

function loadVersions() {
  try {
    return JSON.parse(localStorage.getItem("dormitoryVersions") || "[]");
  } catch {
    return [];
  }
}

function persistVersions() {
  localStorage.setItem("dormitoryVersions", JSON.stringify(state.versions.slice(0, 20)));
}

async function exportExcel() {
  if (!Object.keys(state.students).length) {
    showToast("当前还没有可导出的方案。");
    return;
  }
  try {
    setBusy(true);
    const payload = {
      students: Object.values(state.students),
      rooms: state.rooms,
      suspended: state.suspended,
      roomSize: state.roomSize,
    };
    const response = await fetch("/api/export", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    if (!response.ok) {
      const data = await response.json();
      throw new Error(data.error || "导出失败");
    }
    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `新生寝室分配_${new Date().toISOString().slice(0, 10)}.xlsx`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    showToast("Excel 已导出。");
  } catch (error) {
    showToast(error.message);
  } finally {
    setBusy(false);
  }
}

function showToast(text) {
  const toast = dom("toast");
  toast.textContent = text;
  toast.classList.remove("hidden");
  window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => toast.classList.add("hidden"), 3200);
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function escapeAttr(value) {
  return escapeHtml(value).replaceAll("\\", "\\\\");
}

init();
