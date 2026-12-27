const CATEGORIES = ["全部", "名詞", "動詞", "形容詞", "其他"];
const POS_MAP = {
  名詞: "名詞",
  名词: "名詞",
  noun: "名詞",
  n: "名詞",
  動詞: "動詞",
  动词: "動詞",
  verb: "動詞",
  v: "動詞",
  形容詞: "形容詞",
  形容词: "形容詞",
  adjective: "形容詞",
  adj: "形容詞",
  な形容詞: "形容詞",
  い形容詞: "形容詞",
  其他: "其他",
  其它: "其他",
  other: "其他",
  adverb: "其他",
  副詞: "其他",
};

const state = {
  words: [],
  category: "全部",
  mode: "auto",
  index: 0,
  revealed: false,
  autoHide: "meaning",
};

const els = {
  fileInput: document.getElementById("file-input"),
  tabs: document.getElementById("category-tabs"),
  mode: document.getElementById("quiz-mode"),
  status: document.getElementById("status"),
  posChip: document.getElementById("pos-chip"),
  kanji: document.getElementById("kanji"),
  clue: document.getElementById("clue"),
  answer: document.getElementById("answer"),
  answerBody: document.getElementById("answer-body"),
  revealBtn: document.getElementById("reveal-btn"),
  nextBtn: document.getElementById("next-btn"),
  prevBtn: document.getElementById("prev-btn"),
  shuffleBtn: document.getElementById("shuffle-btn"),
  progress: document.getElementById("progress"),
};

function normalizeHeader(value) {
  return String(value || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "");
}

function pickColumn(headers, aliases) {
  const normalized = headers.map(normalizeHeader);
  for (const alias of aliases) {
    const idx = normalized.indexOf(normalizeHeader(alias));
    if (idx !== -1) return headers[idx];
  }
  return null;
}

function normalizePos(value) {
  const key = String(value || "其他").trim().toLowerCase();
  return POS_MAP[key] || POS_MAP[String(value || "").trim()] || "其他";
}

function rowsToWords(rows) {
  if (!rows.length) return [];
  const headers = Object.keys(rows[0]);
  const kanjiKey = pickColumn(headers, ["漢字", "汉字", "kanji", "word", "單字", "单词"]);
  const readingKey = pickColumn(headers, ["拼音", "讀音", "读音", "假名", "かな", "reading", "yomi", "furigana"]);
  const meaningKey = pickColumn(headers, ["中文", "意思", "含義", "含义", "meaning", "chinese"]);
  const posKey = pickColumn(headers, ["詞性", "词性", "品詞", "品词", "type", "pos", "分類", "分类"]);

  if (!kanjiKey && !readingKey) {
    throw new Error("找不到「漢字」或「拼音」欄。請確認 Excel 欄位名稱。");
  }

  return rows
    .map((row) => ({
      pos: normalizePos(posKey ? row[posKey] : "其他"),
      kanji: String((kanjiKey && row[kanjiKey]) || "").trim(),
      reading: String((readingKey && row[readingKey]) || "").trim(),
      meaning: String((meaningKey && row[meaningKey]) || "").trim(),
    }))
    .filter((word) => isUsableWord(word));
}

function headText(word) {
  return word.kanji || word.reading || word.meaning || "";
}

function isUsableWord(word) {
  const head = headText(word);
  if (!head) return false;
  return Boolean(word.reading || word.meaning);
}

function parseWorkbook(file) {
  return file.arrayBuffer().then((buffer) => {
    if (typeof XLSX === "undefined") {
      throw new Error("Excel 解析套件尚未載入，請確認網路連線後重新整理。");
    }
    const workbook = XLSX.read(buffer, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    return rowsToWords(rows);
  });
}

function filteredWords() {
  if (state.category === "全部") return state.words;
  return state.words.filter((word) => word.pos === state.category);
}

function currentWord() {
  return filteredWords()[state.index];
}

function chooseAutoHide(word) {
  if (!word.kanji) return word.meaning ? "meaning" : "reading";
  if (word.reading && word.meaning) {
    return Math.random() < 0.5 ? "meaning" : "reading";
  }
  if (word.meaning) return "meaning";
  return "reading";
}

function renderTabs() {
  els.tabs.innerHTML = "";
  CATEGORIES.forEach((category) => {
    const count =
      category === "全部"
        ? state.words.length
        : state.words.filter((word) => word.pos === category).length;
    const button = document.createElement("button");
    button.className = `tab${state.category === category ? " active" : ""}`;
    button.type = "button";
    button.textContent = `${category} ${count}`;
    button.addEventListener("click", () => {
      state.category = category;
      state.index = 0;
      showWord(true);
    });
    els.tabs.appendChild(button);
  });
}

function setStatus(message) {
  els.status.textContent = message;
}

function renderCard() {
  const words = filteredWords();
  const word = currentWord();
  els.progress.textContent = `${words.length ? state.index + 1 : 0} / ${words.length}`;

  if (!word) {
    els.posChip.textContent = state.category;
    els.kanji.textContent = "沒有單字";
    els.clue.textContent = "請匯入 Excel，或改選其他分類。";
    els.answer.classList.add("hidden");
    els.revealBtn.disabled = true;
    return;
  }

  els.revealBtn.disabled = false;
  els.posChip.textContent = word.pos;
  const head = headText(word);
  els.kanji.textContent = head;

  let clue = "";
  let answer = "";

  if (state.mode === "kanji-only") {
    clue = "？";
    answer = [word.reading, word.meaning].filter((part) => part && part !== head).join("　／　") ||
      [word.reading, word.meaning].filter(Boolean).join("　／　");
  } else if (state.mode === "show-reading") {
    clue = word.reading && word.reading !== head ? word.reading : "？";
    answer = word.meaning || "（沒有中文）";
  } else if (state.mode === "show-meaning") {
    clue = word.meaning || "（沒有中文）";
    answer = word.reading || "（沒有拼音）";
  } else if (state.autoHide === "meaning") {
    clue = word.reading && word.reading !== head ? word.reading : "？";
    answer = word.meaning || word.reading;
  } else {
    clue = word.meaning || "（沒有中文，請看答案）";
    answer = word.reading || word.meaning;
  }

  els.clue.textContent = clue;
  els.answerBody.textContent = answer;
  els.answer.classList.toggle("hidden", !state.revealed);
  els.revealBtn.textContent = state.revealed ? "已公布" : "公布答案";
}

function render() {
  renderTabs();
  renderCard();
}

function showWord(resetAuto = true) {
  const word = currentWord();
  state.revealed = false;
  if (resetAuto && word) state.autoHide = chooseAutoHide(word);
  render();
}

function reveal() {
  if (!currentWord()) return;
  state.revealed = true;
  renderCard();
}

function go(delta) {
  const words = filteredWords();
  if (!words.length) return;
  state.index = (state.index + delta + words.length) % words.length;
  showWord(true);
}

function shuffle() {
  const words = filteredWords();
  if (words.length < 2) return;
  const pool = [...words];
  for (let i = pool.length - 1; i > 0; i -= 1) {
    const j = Math.floor(Math.random() * (i + 1));
    [pool[i], pool[j]] = [pool[j], pool[i]];
  }
  if (state.category === "全部") {
    state.words = pool;
  } else {
    const others = state.words.filter((word) => word.pos !== state.category);
    state.words = [...others, ...pool];
  }
  state.index = 0;
  showWord(true);
}

function loadWords(words, message, version = "user-import") {
  state.words = words;
  state.index = 0;
  state.revealed = false;
  localStorage.setItem("nihongo-flashcards", JSON.stringify(words));
  localStorage.setItem("nihongo-flashcards-version", version);
  setStatus(message);
  showWord(true);
}

els.fileInput.addEventListener("change", async (event) => {
  const file = event.target.files[0];
  if (!file) return;
  try {
    const words = await parseWorkbook(file);
    if (!words.length) {
      setStatus("這個檔案沒有可用單字。請確認漢字或拼音，以及可公布的答案。");
      return;
    }
    loadWords(words, `已載入 ${words.length} 個單字：${file.name}`, "user-import");
  } catch (error) {
    setStatus(error.message || "匯入失敗。");
  } finally {
    event.target.value = "";
  }
});

els.mode.addEventListener("change", () => {
  state.mode = els.mode.value;
  showWord(true);
});

els.revealBtn.addEventListener("click", reveal);
els.nextBtn.addEventListener("click", () => go(1));
els.prevBtn.addEventListener("click", () => go(-1));
els.shuffleBtn.addEventListener("click", shuffle);

document.addEventListener("keydown", (event) => {
  if (event.target.matches("input, select, textarea")) return;
  if (event.code === "Space") {
    event.preventDefault();
    if (state.revealed) go(1);
    else reveal();
  } else if (event.key === "ArrowRight") {
    go(1);
  } else if (event.key === "ArrowLeft") {
    go(-1);
  }
});

const bundledVersion = window.SAMPLE_VERSION || "bundled";
const savedVersion = localStorage.getItem("nihongo-flashcards-version");
const saved = localStorage.getItem("nihongo-flashcards");
if (savedVersion === "user-import" && saved) {
  try {
    const words = JSON.parse(saved);
    if (Array.isArray(words) && words.length) {
      loadWords(words, `已還原你匯入的 ${words.length} 個單字。`, "user-import");
    } else {
      loadWords(window.SAMPLE_WORDS, `已載入試算表 ${window.SAMPLE_WORDS.length} 個單字。`, bundledVersion);
    }
  } catch {
    loadWords(window.SAMPLE_WORDS, `已載入試算表 ${window.SAMPLE_WORDS.length} 個單字。`, bundledVersion);
  }
} else {
  loadWords(window.SAMPLE_WORDS, `已載入試算表 ${window.SAMPLE_WORDS.length} 個單字。`, bundledVersion);
}
