import { useState, useEffect, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

// ── 타입 ──
interface Word {
  front: string;
  back: string;
}

// ── 유틸 ──
const BATCH = 20;
const STORAGE_KEY = "teps_words";
const BG = "linear-gradient(135deg,#1a3a5c 0%,#2d6a9f 60%,#4a9ede 100%)";

function shuf<T>(arr: T[]): T[] {
  return [...arr].sort(() => Math.random() - 0.5);
}

function makeChoices(correct: Word, pool: Word[]): Word[] {
  const others = shuf(pool.filter((w) => w.front !== correct.front)).slice(0, 3);
  return shuf([correct, ...others]);
}

function parseCSV(text: string): Word[] {
  const lines = text.split(/\r?\n/).filter((l) => l.trim());
  const words: Word[] = [];
  let start = 0;
  const first = lines[0]?.split("\t") || lines[0]?.split(",") || [];
  if (
    String(first[0]).toLowerCase().includes("word") ||
    String(first[0]).includes("영어") ||
    String(first[0]).includes("단어")
  )
    start = 1;

  for (let i = start; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!line) continue;
    // 탭 구분 우선, 없으면 쉼표
    const sep = line.includes("\t") ? "\t" : ",";
    const cols = line.split(sep);
    if (cols.length < 2) continue;
    const front = cols[0].trim();
    const back = cols.slice(1).join(sep).trim();
    if (front && back) words.push({ front, back });
  }
  return words;
}

function parseExcel(buffer: ArrayBuffer): Word[] {
  const wb = XLSX.read(new Uint8Array(buffer), { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows: string[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  const words: Word[] = [];
  let start = 0;
  const first = rows[0] || [];
  if (
    String(first[0]).toLowerCase().includes("word") ||
    String(first[0]).includes("영어") ||
    String(first[0]).includes("단어")
  )
    start = 1;

  for (let i = start; i < rows.length; i++) {
    const row = rows[i];
    const front = String(row[0] || "").trim();
    const back = String(row[1] || "").trim();
    if (front && back) words.push({ front, back });
  }
  return words;
}

// ── 스타일 상수 ──
const navBtnStyle: React.CSSProperties = {
  background: "rgba(255,255,255,0.15)",
  border: "none",
  color: "#fff",
  borderRadius: 10,
  padding: "8px 14px",
  fontSize: 12,
  cursor: "pointer",
  fontWeight: 600,
};

const batchBtnStyle: React.CSSProperties = {
  padding: "11px 4px",
  borderRadius: 10,
  border: "2px solid rgba(255,255,255,0.35)",
  background: "rgba(255,255,255,0.12)",
  color: "#fff",
  fontSize: 13,
  fontWeight: 600,
  cursor: "pointer",
};

function circBtnStyle(disabled: boolean): React.CSSProperties {
  return {
    width: 50,
    height: 50,
    borderRadius: "50%",
    border: "none",
    background: disabled ? "rgba(255,255,255,0.1)" : "rgba(255,255,255,0.25)",
    color: disabled ? "rgba(255,255,255,0.3)" : "#fff",
    cursor: disabled ? "not-allowed" : "pointer",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    fontSize: 22,
  };
}

// ══════════════════════════════════════
// 업로드 화면
// ══════════════════════════════════════
function UploadScreen({ onLoad }: { onLoad: (words: Word[], name: string) => void }) {
  const [dragging, setDragging] = useState(false);
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  const handle = async (file: File | null) => {
    if (!file) return;
    setLoading(true);
    setError("");
    try {
      const ext = file.name.split(".").pop()?.toLowerCase();
      let words: Word[] = [];
      if (ext === "csv" || ext === "txt") {
        const text = await file.text();
        words = parseCSV(text);
      } else if (ext === "xlsx" || ext === "xls") {
        const buf = await file.arrayBuffer();
        words = parseExcel(buf);
      } else {
        setError("CSV 또는 Excel(.xlsx) 파일만 지원해요.");
        setLoading(false);
        return;
      }
      if (!words.length) {
        setError("단어를 찾을 수 없어요. 형식을 확인해주세요.");
        setLoading(false);
        return;
      }
      // localStorage에 저장
      localStorage.setItem(STORAGE_KEY, JSON.stringify({ name: file.name, words }));
      onLoad(words, file.name);
    } catch (e: any) {
      setError("파일을 읽는 중 오류가 발생했어요: " + e.message);
      setLoading(false);
    }
  };

  return (
    <div
      style={{
        minHeight: "100vh",
        background: BG,
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        fontFamily: "'Noto Sans KR', sans-serif",
        padding: "24px 16px",
        boxSizing: "border-box",
      }}
    >
      <div style={{ width: "100%", maxWidth: 440, textAlign: "center" }}>
        <div style={{ fontSize: 52, marginBottom: 12 }}>📚</div>
        <h1 style={{ color: "#fff", fontSize: 26, fontWeight: 700, margin: "0 0 8px" }}>
          텝스 단어 플래시카드
        </h1>
        <p style={{ color: "rgba(255,255,255,0.7)", fontSize: 14, marginBottom: 32 }}>
          단어장 파일을 업로드하면 브라우저에 저장돼요
        </p>

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragging(false);
            handle(e.dataTransfer.files[0]);
          }}
          onClick={() => inputRef.current?.click()}
          style={{
            border: `2px dashed ${dragging ? "#fff" : "rgba(255,255,255,0.5)"}`,
            borderRadius: 20,
            padding: "44px 24px",
            cursor: "pointer",
            background: dragging ? "rgba(255,255,255,0.18)" : "rgba(255,255,255,0.08)",
            transition: "all .2s",
            marginBottom: 16,
          }}
        >
          {loading ? (
            <>
              <div style={{ fontSize: 32, marginBottom: 8 }}>⏳</div>
              <div style={{ color: "#fff", fontWeight: 600 }}>파일 읽는 중...</div>
            </>
          ) : (
            <>
              <div style={{ fontSize: 36, marginBottom: 12 }}>⬆️</div>
              <div style={{ color: "#fff", fontWeight: 700, fontSize: 16, marginBottom: 6 }}>
                파일을 여기에 끌어다 놓거나 클릭하세요
              </div>
              <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 13 }}>
                CSV / Excel(.xlsx) 지원
              </div>
            </>
          )}
          <input
            ref={inputRef}
            type="file"
            accept=".csv,.xlsx,.xls,.txt"
            style={{ display: "none" }}
            onChange={(e) => handle(e.target.files?.[0] ?? null)}
          />
        </div>

        {error && (
          <div
            style={{
              color: "#ffb3b3",
              fontSize: 13,
              marginBottom: 14,
              background: "rgba(255,0,0,0.1)",
              borderRadius: 10,
              padding: "10px 14px",
            }}
          >
            {error}
          </div>
        )}

        <div
          style={{
            background: "rgba(255,255,255,0.1)",
            borderRadius: 14,
            padding: "14px 18px",
            textAlign: "left",
          }}
        >
          <div style={{ color: "rgba(255,255,255,0.9)", fontSize: 13, fontWeight: 600, marginBottom: 8 }}>
            📋 파일 형식 안내
          </div>
          <div style={{ color: "rgba(255,255,255,0.65)", fontSize: 12, lineHeight: 2 }}>
            • A열: 영어 단어 / B열: 한국어 뜻
            <br />
            • 탭(TSV) 또는 쉼표(CSV) 구분 모두 가능
            <br />
            • 첫 줄 헤더 있어도 자동으로 건너뜀
          </div>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════
// 메뉴
// ══════════════════════════════════════
function Menu({
  words,
  fileName,
  onFlash,
  onQuiz,
  onReset,
}: {
  words: Word[];
  fileName: string;
  onFlash: (from: number, size: number, shuffle: boolean) => void;
  onQuiz: (from: number, size: number, shuffle: boolean) => void;
  onReset: () => void;
}) {
  const [doShuf, setDoShuf] = useState(false);
  const totalBatches = Math.ceil(words.length / BATCH);

  return (
    <div
      style={{
        minHeight: "100vh",
        background: BG,
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        fontFamily: "'Noto Sans KR', sans-serif",
        padding: "24px 16px",
        boxSizing: "border-box",
      }}
    >
      <div style={{ width: "100%", maxWidth: 480 }}>
        <div style={{ textAlign: "center", marginBottom: 24 }}>
          <div style={{ fontSize: 40, marginBottom: 6 }}>📚</div>
          <h1 style={{ color: "#fff", fontSize: 24, fontWeight: 700, margin: 0 }}>
            텝스 단어 플래시카드
          </h1>
          <p style={{ color: "rgba(255,255,255,0.6)", marginTop: 4, fontSize: 12 }}>{fileName}</p>
          <p style={{ color: "rgba(255,255,255,0.8)", marginTop: 2, fontSize: 14 }}>
            총{" "}
            <strong style={{ color: "#fff", fontSize: 18 }}>{words.length}</strong>개 단어
          </p>
        </div>

        {[
          { label: "📇 플래시카드", sub: "카드 넘기며 학습", key: "flash" },
          { label: "✏️ 단어 시험", sub: "4지선다 객관식", key: "quiz" },
        ].map((t) => (
          <div
            key={t.key}
            style={{
              background: "rgba(255,255,255,0.12)",
              borderRadius: 18,
              padding: 20,
              marginBottom: 14,
              backdropFilter: "blur(8px)",
            }}
          >
            <div style={{ color: "#fff", fontWeight: 700, fontSize: 15, marginBottom: 3 }}>
              {t.label}
            </div>
            <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 12, marginBottom: 12 }}>
              {t.sub}
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 10 }}>
              <button
                onClick={() =>
                  t.key === "flash"
                    ? onFlash(0, words.length, doShuf)
                    : onQuiz(0, words.length, false)
                }
                style={batchBtnStyle}
              >
                전체 ({words.length}개)
              </button>
              <button
                onClick={() =>
                  t.key === "flash"
                    ? onFlash(0, words.length, true)
                    : onQuiz(0, words.length, true)
                }
                style={batchBtnStyle}
              >
                🔀 랜덤 전체
              </button>
            </div>
            <div style={{ fontSize: 12, color: "rgba(255,255,255,0.7)", marginBottom: 8, fontWeight: 600 }}>
              구간별 (20개씩)
            </div>
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(3, 1fr)",
                gap: 6,
                maxHeight: 200,
                overflowY: "auto",
              }}
            >
              {Array.from({ length: totalBatches }, (_, i) => {
                const from = i * BATCH;
                const to = Math.min(from + BATCH, words.length);
                return (
                  <button
                    key={i}
                    onClick={() =>
                      t.key === "flash"
                        ? onFlash(from, BATCH, doShuf)
                        : onQuiz(from, BATCH, false)
                    }
                    style={{ ...batchBtnStyle, fontSize: 11, padding: "9px 4px" }}
                  >
                    {from + 1}~{to}번
                  </button>
                );
              })}
            </div>
            {t.key === "flash" && (
              <div style={{ marginTop: 12, display: "flex", alignItems: "center", gap: 8 }}>
                <input
                  type="checkbox"
                  id="sh"
                  checked={doShuf}
                  onChange={(e) => setDoShuf(e.target.checked)}
                  style={{ width: 16, height: 16, cursor: "pointer" }}
                />
                <label htmlFor="sh" style={{ color: "#fff", fontSize: 13, cursor: "pointer" }}>
                  구간 학습 시 순서 섞기
                </label>
              </div>
            )}
          </div>
        ))}

        <div style={{ textAlign: "center", marginTop: 8 }}>
          <button
            onClick={onReset}
            style={{
              background: "rgba(255,255,255,0.1)",
              border: "1px solid rgba(255,255,255,0.3)",
              color: "rgba(255,255,255,0.7)",
              borderRadius: 10,
              padding: "8px 18px",
              fontSize: 12,
              cursor: "pointer",
            }}
          >
            📂 다른 파일 불러오기
          </button>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════
// 플래시카드
// ══════════════════════════════════════
function FlashMode({ cards, onBack }: { cards: Word[]; onBack: () => void }) {
  const [idx, setIdx] = useState(0);
  const [flipped, setFlipped] = useState(false);
  const [anim, setAnim] = useState(false);
  const [deck, setDeck] = useState(cards);

  const go = useCallback(
    (d: number) => {
      if (anim) return;
      const n = idx + d;
      if (n < 0 || n >= deck.length) return;
      setAnim(true);
      setTimeout(() => {
        setFlipped(false);
        setIdx(n);
        setTimeout(() => setAnim(false), 50);
      }, 120);
    },
    [anim, idx, deck.length]
  );

  useEffect(() => {
    const h = (e: KeyboardEvent) => {
      if (e.key === "ArrowRight") go(1);
      if (e.key === "ArrowLeft") go(-1);
      if (e.key === "ArrowUp" || e.key === "ArrowDown") {
        e.preventDefault();
        setFlipped((f) => !f);
      }
    };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [go]);

  const card = deck[idx];
  const pct = Math.round(((idx + 1) / deck.length) * 100);
  const fs =
    card.front.length > 25 ? 15 : card.front.length > 15 ? 20 : card.front.length > 10 ? 26 : 32;

  return (
    <div
      style={{
        minHeight: "100vh",
        background: BG,
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        justifyContent: "center",
        fontFamily: "'Noto Sans KR', sans-serif",
        padding: "24px 16px",
        boxSizing: "border-box",
      }}
    >
      <div
        style={{
          width: "100%",
          maxWidth: 520,
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          marginBottom: 14,
        }}
      >
        <button onClick={onBack} style={navBtnStyle}>← 메뉴</button>
        <span style={{ color: "#fff", fontWeight: 700, fontSize: 15 }}>
          {idx + 1} / {deck.length}
        </span>
        <button
          onClick={() => { setDeck(shuf(deck)); setIdx(0); setFlipped(false); }}
          style={navBtnStyle}
        >
          🔀 섞기
        </button>
      </div>

      {/* 진행바 */}
      <div
        style={{
          width: "100%",
          maxWidth: 520,
          height: 6,
          background: "rgba(255,255,255,0.2)",
          borderRadius: 99,
          marginBottom: 20,
          overflow: "hidden",
        }}
      >
        <div
          style={{
            height: "100%",
            width: `${pct}%`,
            background: "#fff",
            borderRadius: 99,
            transition: "width .3s",
          }}
        />
      </div>

      {/* 카드 */}
      <div style={{ width: "100%", maxWidth: 520, perspective: 1000, marginBottom: 22 }}>
        <div
          onClick={() => setFlipped((f) => !f)}
          style={{
            position: "relative",
            height: 240,
            cursor: "pointer",
            transformStyle: "preserve-3d",
            transition: "transform 0.5s",
            transform: flipped ? "rotateY(180deg)" : "rotateY(0deg)",
            opacity: anim ? 0 : 1,
          }}
        >
          {/* 앞면 */}
          <div
            style={{
              position: "absolute",
              inset: 0,
              background: "#fff",
              borderRadius: 22,
              boxShadow: "0 8px 28px rgba(0,0,0,0.18)",
              backfaceVisibility: "hidden",
              display: "flex",
              flexDirection: "column",
              alignItems: "center",
              justifyContent: "center",
              padding: 24,
              boxSizing: "border-box",
            }}
          >
            <div style={{ fontSize: 10, color: "#bbb", fontWeight: 600, letterSpacing: 2, marginBottom: 12 }}>
              ENGLISH
            </div>
            <div style={{ fontSize: fs, fontWeight: 700, color: "#1a3a5c", textAlign: "center", lineHeight: 1.4 }}>
              {card.front}
            </div>
            <div style={{ marginTop: "auto", fontSize: 11, color: "#ccc" }}>
              ↑↓ 또는 클릭하여 뒤집기
            </div>
          </div>
          {/* 뒷면 */}
          <div
            style={{
              position: "absolute",
              inset: 0,
              background: "linear-gradient(135deg,#1a3a5c,#2d6a9f)",
              borderRadius: 22,
              boxShadow: "0 8px 28px rgba(0,0,0,0.18)",
              backfaceVisibility: "hidden",
              transform: "rotateY(180deg)",
              display: "flex",
              flexDirection: "column",
              alignItems: "center",
              justifyContent: "center",
              padding: 28,
              boxSizing: "border-box",
            }}
          >
            <div style={{ fontSize: 10, color: "rgba(255,255,255,0.5)", fontWeight: 600, letterSpacing: 2, marginBottom: 10 }}>
              KOREAN
            </div>
            <div
              style={{
                fontSize: card.back.length > 30 ? 15 : card.back.length > 20 ? 17 : 19,
                fontWeight: 600,
                color: "#fff",
                textAlign: "center",
                lineHeight: 1.7,
              }}
            >
              {card.back}
            </div>
          </div>
        </div>
      </div>

      {/* 버튼 */}
      <div style={{ display: "flex", alignItems: "center", gap: 18 }}>
        <button onClick={() => go(-1)} disabled={idx === 0} style={circBtnStyle(idx === 0)}>‹</button>
        <button
          onClick={() => { setIdx(0); setFlipped(false); }}
          style={{ ...circBtnStyle(false), width: 42, height: 42, fontSize: 16 }}
        >
          ↺
        </button>
        <button onClick={() => go(1)} disabled={idx === deck.length - 1} style={circBtnStyle(idx === deck.length - 1)}>›</button>
      </div>
      <div style={{ marginTop: 14, color: "rgba(255,255,255,0.55)", fontSize: 11 }}>
        ← → 방향키 이동 · ↑↓ 뒤집기
      </div>
    </div>
  );
}

// ══════════════════════════════════════
// 퀴즈
// ══════════════════════════════════════
function QuizMode({ cards, pool, onBack }: { cards: Word[]; pool: Word[]; onBack: () => void }) {
  const [deck] = useState(() => shuf(cards));
  const [qIdx, setQIdx] = useState(0);
  const [choices, setChoices] = useState<Word[]>(() => makeChoices(shuf(cards)[0], pool));
  const [selected, setSelected] = useState<Word | null>(null);
  const [score, setScore] = useState(0);
  const [wrong, setWrong] = useState<{ q: Word; chosen: Word }[]>([]);
  const [done, setDone] = useState(false);

  useEffect(() => {
    if (qIdx < deck.length) setChoices(makeChoices(deck[qIdx], pool));
  }, [qIdx, deck, pool]);

  const answer = (ch: Word) => {
    if (selected) return;
    setSelected(ch);
    if (ch.front === deck[qIdx].front) setScore((s) => s + 1);
    else setWrong((w) => [...w, { q: deck[qIdx], chosen: ch }]);
    setTimeout(() => {
      if (qIdx + 1 >= deck.length) { setDone(true); return; }
      setQIdx((i) => i + 1);
      setSelected(null);
    }, 900);
  };

  if (done) {
    const total = deck.length;
    const pct = Math.round((score / total) * 100);
    return (
      <div
        style={{
          minHeight: "100vh",
          background: BG,
          display: "flex",
          flexDirection: "column",
          alignItems: "center",
          justifyContent: "center",
          fontFamily: "'Noto Sans KR', sans-serif",
          padding: "24px 16px",
          boxSizing: "border-box",
        }}
      >
        <div
          style={{
            width: "100%",
            maxWidth: 480,
            background: "rgba(255,255,255,0.12)",
            borderRadius: 24,
            padding: 32,
            textAlign: "center",
          }}
        >
          <div style={{ fontSize: 52, marginBottom: 12 }}>
            {pct >= 80 ? "🎉" : pct >= 60 ? "😊" : "💪"}
          </div>
          <h2 style={{ color: "#fff", fontSize: 24, fontWeight: 700, margin: "0 0 6px" }}>시험 완료!</h2>
          <div style={{ color: "rgba(255,255,255,0.75)", fontSize: 14, marginBottom: 24 }}>
            {total}문제 중{" "}
            <span style={{ color: "#7ee8a2", fontWeight: 700, fontSize: 20 }}>{score}</span>개 정답 ({pct}%)
          </div>
          {wrong.length > 0 && (
            <div style={{ textAlign: "left", marginBottom: 24 }}>
              <div style={{ color: "#ffb3b3", fontWeight: 700, fontSize: 14, marginBottom: 10 }}>
                ❌ 틀린 단어 ({wrong.length}개)
              </div>
              <div style={{ maxHeight: 240, overflowY: "auto" }}>
                {wrong.map((w, i) => (
                  <div
                    key={i}
                    style={{
                      background: "rgba(255,255,255,0.08)",
                      borderRadius: 10,
                      padding: "10px 14px",
                      marginBottom: 8,
                    }}
                  >
                    <div style={{ color: "#fff", fontWeight: 700, fontSize: 13 }}>{w.q.front}</div>
                    <div style={{ color: "rgba(255,255,255,0.55)", fontSize: 12, marginTop: 2 }}>
                      정답: {w.q.back}
                    </div>
                    <div style={{ color: "#ff8080", fontSize: 12 }}>내 답: {w.chosen.back}</div>
                  </div>
                ))}
              </div>
            </div>
          )}
          <div style={{ display: "flex", gap: 10, justifyContent: "center" }}>
            <button
              onClick={() => { setQIdx(0); setSelected(null); setScore(0); setWrong([]); setDone(false); }}
              style={{ padding: "12px 22px", borderRadius: 12, border: "none", background: "rgba(255,255,255,0.2)", color: "#fff", fontWeight: 700, cursor: "pointer", fontSize: 14 }}
            >
              🔄 다시 풀기
            </button>
            <button
              onClick={onBack}
              style={{ padding: "12px 22px", borderRadius: 12, border: "none", background: "#fff", color: "#1a3a5c", fontWeight: 700, cursor: "pointer", fontSize: 14 }}
            >
              메뉴로
            </button>
          </div>
        </div>
      </div>
    );
  }

  const cur = deck[qIdx];
  const progress = Math.round((qIdx / deck.length) * 100);
  const qfs = cur.front.length > 25 ? 15 : cur.front.length > 15 ? 20 : 26;

  return (
    <div
      style={{
        minHeight: "100vh",
        background: BG,
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        justifyContent: "center",
        fontFamily: "'Noto Sans KR', sans-serif",
        padding: "24px 16px",
        boxSizing: "border-box",
      }}
    >
      <div
        style={{
          width: "100%",
          maxWidth: 520,
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          marginBottom: 14,
        }}
      >
        <button onClick={onBack} style={navBtnStyle}>← 메뉴</button>
        <span style={{ color: "#fff", fontWeight: 700, fontSize: 14 }}>{qIdx + 1} / {deck.length}</span>
        <span style={{ color: "#7ee8a2", fontWeight: 700, fontSize: 14 }}>✓ {score}</span>
      </div>

      <div
        style={{
          width: "100%",
          maxWidth: 520,
          height: 6,
          background: "rgba(255,255,255,0.2)",
          borderRadius: 99,
          marginBottom: 24,
          overflow: "hidden",
        }}
      >
        <div
          style={{
            height: "100%",
            width: `${progress}%`,
            background: "#7ee8a2",
            borderRadius: 99,
            transition: "width .3s",
          }}
        />
      </div>

      <div
        style={{
          width: "100%",
          maxWidth: 520,
          background: "rgba(255,255,255,0.13)",
          borderRadius: 20,
          padding: 24,
          marginBottom: 20,
          textAlign: "center",
        }}
      >
        <div style={{ fontSize: 11, color: "rgba(255,255,255,0.55)", letterSpacing: 2, marginBottom: 10, fontWeight: 600 }}>
          다음 표현의 뜻은?
        </div>
        <div style={{ fontSize: qfs, fontWeight: 700, color: "#fff", lineHeight: 1.4 }}>{cur.front}</div>
      </div>

      <div style={{ width: "100%", maxWidth: 520, display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
        {choices.map((ch, i) => {
          const isCorrect = ch.front === cur.front;
          const isSelected = selected?.front === ch.front;
          let bg = "rgba(255,255,255,0.13)";
          let border = "2px solid rgba(255,255,255,0.2)";
          let col = "#fff";
          if (selected) {
            if (isCorrect) { bg = "rgba(100,220,130,0.25)"; border = "2px solid #7ee8a2"; col = "#7ee8a2"; }
            else if (isSelected) { bg = "rgba(255,80,80,0.25)"; border = "2px solid #ff8080"; col = "#ff8080"; }
          }
          return (
            <button
              key={i}
              onClick={() => answer(ch)}
              style={{
                padding: "14px 10px",
                borderRadius: 14,
                border,
                background: bg,
                color: col,
                fontSize: 12,
                fontWeight: 600,
                cursor: selected ? "default" : "pointer",
                textAlign: "center",
                lineHeight: 1.5,
                transition: "all .2s",
                minHeight: 64,
              }}
            >
              {String.fromCharCode(9312 + i)} {ch.back}
            </button>
          );
        })}
      </div>
    </div>
  );
}

// ══════════════════════════════════════
// 루트
// ══════════════════════════════════════
export default function App() {
  const [words, setWords] = useState<Word[] | null>(null);
  const [fileName, setFileName] = useState("");
  const [screen, setScreen] = useState<"menu" | "flash" | "quiz">("menu");
  const [flashCards, setFlashCards] = useState<Word[]>([]);
  const [quizCards, setQuizCards] = useState<Word[]>([]);

  // 앱 시작 시 localStorage에서 단어 불러오기
  useEffect(() => {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      try {
        const { name, words: savedWords } = JSON.parse(saved);
        setWords(savedWords);
        setFileName(name);
      } catch {
        localStorage.removeItem(STORAGE_KEY);
      }
    }
  }, []);

  const onLoad = (w: Word[], name: string) => {
    setWords(w);
    setFileName(name);
    setScreen("menu");
  };

  const onReset = () => {
    localStorage.removeItem(STORAGE_KEY);
    setWords(null);
    setScreen("menu");
  };

  const goFlash = (from: number, size: number, doShuf: boolean) => {
    let s = words!.slice(from, from + size);
    if (doShuf) s = shuf(s);
    setFlashCards(s);
    setScreen("flash");
  };

  const goQuiz = (from: number, size: number, doShuf: boolean) => {
    let s = words!.slice(from, from + size);
    if (doShuf) s = shuf(s);
    setQuizCards(s);
    setScreen("quiz");
  };

  if (!words) return <UploadScreen onLoad={onLoad} />;
  if (screen === "flash") return <FlashMode cards={flashCards} onBack={() => setScreen("menu")} />;
  if (screen === "quiz") return <QuizMode cards={quizCards} pool={words} onBack={() => setScreen("menu")} />;
  return <Menu words={words} fileName={fileName} onFlash={goFlash} onQuiz={goQuiz} onReset={onReset} />;
}
