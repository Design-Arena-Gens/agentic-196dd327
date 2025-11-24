"use client";

import { useCallback, useMemo, useRef, useState } from "react";

export default function Home() {
  const [rawInput, setRawInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [fileName, setFileName] = useState("");
  const [error, setError] = useState("");
  const fileRef = useRef(null);

  const handlePickFile = useCallback(() => fileRef.current?.click(), []);

  const onFileSelected = useCallback(async (e) => {
    setError("");
    const file = e.target.files?.[0];
    if (!file) return;
    setFileName(file.name);

    try {
      if (file.type === "text/plain") {
        const text = await file.text();
        setRawInput(text);
        return;
      }

      // .docx via mammoth browser build
      if (file.name.toLowerCase().endsWith(".docx")) {
        const { default: mammoth } = await import("mammoth/mammoth.browser");
        const arrayBuffer = await file.arrayBuffer();
        const { value: html } = await mammoth.convertToHtml({ arrayBuffer });
        const text = html
          .replace(/<style[\s\S]*?<\/style>/gi, " ")
          .replace(/<script[\s\S]*?<\/script>/gi, " ")
          .replace(/<\/?(p|div|h[1-6]|br|li|ul|ol|strong|em|span)[^>]*>/gi, (m) =>
            /<\/(p|div|h[1-6]|li)>/i.test(m) || /<br\s*\/?/i.test(m) ? "\n" : " "
          )
          .replace(/<[^>]+>/g, " ")
          .replace(/\n{3,}/g, "\n\n")
          .replace(/\s{2,}/g, " ")
          .trim();
        setRawInput(text);
        return;
      }

      setError("???? ????? ??? ??????. ?????? ??? .docx ?? .txt ???.");
    } catch (err) {
      console.error(err);
      setError("????? ????? ?????. ?????? ???????? ??????.");
    } finally {
      e.target.value = ""; // reset chooser
    }
  }, []);

  const cleanText = useMemo(() => {
    return (rawInput || "")
      .replace(/\r/g, "")
      .replace(/\t/g, " ")
      .replace(/\u00A0/g, " ")
      .trim();
  }, [rawInput]);

  function splitParagraphs(text) {
    return text
      .split(/\n\s*\n+/)
      .map((p) => p.trim())
      .filter(Boolean);
  }

  function splitSentences(text) {
    return text
      .split(/(?<=[\.!?\?])\s+/)
      .map((s) => s.trim())
      .filter(Boolean);
  }

  function detectSections(text) {
    const lines = text.split(/\n+/).map((l) => l.trim()).filter(Boolean);

    const dictionary = {
      title: ["???????", "title"],
      authors: ["????????", "??????", "authors", "author"],
      abstract: ["??????", "abstract"],
      introduction: ["???????", "???????", "introduction", "background"],
      methods: ["????????", "??????", "?????", "methods", "methodology", "materials and methods"],
      results: ["???????", "results"],
      discussion: ["????????", "discussion"],
      conclusion: ["???????", "?????????", "???????", "conclusion", "conclusions", "summary"],
      recommendations: ["????????", "recommendations"],
      references: ["???????", "???????", "references"],
    };

    const normalize = (s) =>
      s.toLowerCase().replace(/[\\s:??.]+$/g, "").trim();

    const startsWithAny = (line, arr) => {
      const n = normalize(line);
      return arr.some((k) => n.startsWith(normalize(k)));
    };

    const entries = Object.entries(dictionary).map(([key, arr]) => ({ key, arr }));

    const indices = [];
    for (let i = 0; i < lines.length; i++) {
      for (const e of entries) {
        if (startsWithAny(lines[i], e.arr)) {
          indices.push({ key: e.key, idx: i, title: lines[i] });
          break;
        }
      }
    }

    if (indices.length === 0) {
      return { sections: [], title: lines[0] || "??? ??????" };
    }

    const sections = [];
    for (let i = 0; i < indices.length; i++) {
      const cur = indices[i];
      const next = indices[i + 1]?.idx ?? lines.length;
      const body = lines.slice(cur.idx + 1, next).join("\n").trim();
      sections.push({ key: cur.key, heading: cur.title, content: body });
    }

    const titleCandidate =
      (lines[0] && lines[0].length > 12)
        ? lines[0]
        : (sections.find((s) => s.key === "title")?.content.split("\n")[0] || "??? ??????");

    return { sections, title: titleCandidate };
  }

  function summarizeParagraph(p, maxSentences = 1) {
    const sentences = splitSentences(p);
    const picked = sentences.slice(0, Math.max(1, maxSentences));
    return picked.join(" ");
  }

  function bulletsFromText(text, maxBullets = 5) {
    const paras = splitParagraphs(text);
    const bullets = [];
    for (const p of paras) {
      if (bullets.length >= maxBullets) break;
      const s = summarizeParagraph(p, 1);
      if (s) bullets.push(s);
    }
    return bullets;
  }

  async function generatePPT() {
    setError("");
    if (!cleanText) {
      setError("?????? ??? ?? ?????? ?? ??? ???.");
      return;
    }

    setLoading(true);
    try {
      const [{ default: PptxGenJS }] = await Promise.all([
        import("pptxgenjs"),
      ]);

      const pptx = new PptxGenJS();
      pptx.author = "Agentic Generator";
      pptx.company = "Presentation Builder";
      pptx.layout = "16x9";

      const theme = {
        bg: "#0b1020",
        fg: "#e9ecf1",
        accent: "#5b9df9",
        accent2: "#7bd389",
      };

      function addTitleSlide(title, subtitle) {
        const slide = pptx.addSlide({ bkgd: theme.bg });
        slide.addText(title, {
          x: 0.6, y: 1.2, w: 9.2, h: 1.2,
          fontFace: "Segoe UI", fontSize: 40, bold: true,
          color: theme.fg, align: "center",
        });
        if (subtitle) {
          slide.addText(subtitle, {
            x: 0.6, y: 2.6, w: 9.2, h: 0.8,
            fontFace: "Segoe UI", fontSize: 20,
            color: theme.accent, align: "center",
          });
        }
      }

      function addBulletsSlide(title, bullets) {
        const slide = pptx.addSlide({ bkgd: theme.bg });
        slide.addText(title, {
          x: 0.6, y: 0.6, w: 9.2, h: 0.6,
          fontFace: "Segoe UI", fontSize: 28, bold: true,
          color: theme.accent,
        });
        const text = bullets.map((b) => ({ text: b, options: { bullet: true } }));
        slide.addText(text, {
          x: 0.8, y: 1.4, w: 8.8, h: 4.6,
          fontFace: "Segoe UI", fontSize: 18, color: theme.fg,
          rtlMode: true,
        });
      }

      // Parse content
      const { sections, title } = detectSections(cleanText);

      // Title slide
      const subtitle = fileName ? `??: ${fileName}` : "????? ?? ?? ?????";
      addTitleSlide(title, subtitle);

      if (sections.length > 0) {
        for (const s of sections) {
          const heading = s.heading.replace(/^\d+\.?\s*/, "").trim();
          const bullets = bulletsFromText(s.content, 6);
          if (bullets.length > 0) addBulletsSlide(heading, bullets);
        }
      } else {
        // No headings detected: create generic slides
        const paras = splitParagraphs(cleanText);
        const chunkSize = 5;
        for (let i = 0; i < paras.length; i += chunkSize) {
          const chunk = paras.slice(i, i + chunkSize).join("\n");
          const bullets = bulletsFromText(chunk, 6);
          const heading = `???? ?????? ${Math.floor(i / chunkSize) + 1}`;
          if (bullets.length > 0) addBulletsSlide(heading, bullets);
        }
      }

      // Closing slide
      addBulletsSlide("?????", bulletsFromText(cleanText.split(/\n+/).slice(-10).join("\n"), 5));

      const outName = `???-????-???????.pptx`;
      await pptx.writeFile({ fileName: outName });
    } catch (err) {
      console.error(err);
      setError("??? ??? ????? ????? ?????. ?????? ???????? ??????.");
    } finally {
      setLoading(false);
    }
  }

  return (
    <main>
      <header style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 24 }}>
        <div style={{ width: 10, height: 10, borderRadius: 6, background: "#5b9df9" }} />
        <h1 style={{ fontSize: 22, margin: 0 }}>????? ???? PowerPoint ???????? ??????????</h1>
      </header>

      <section style={{
        background: "#121735",
        border: "1px solid #1b2247",
        borderRadius: 12,
        padding: 16,
        marginBottom: 16,
      }}>
        <p style={{ marginTop: 0, color: "#b9c3d1" }}>
          ???? ?? ?????? ???? ?? ?? ???? ??? <b>.docx</b> ?? <b>.txt</b>.
        </p>

        <div style={{ display: "grid", gridTemplateColumns: "1fr", gap: 12 }}>
          <textarea
            dir="auto"
            value={rawInput}
            onChange={(e) => setRawInput(e.target.value)}
            placeholder="???? ???? ???..."
            style={{
              minHeight: 220,
              padding: 12,
              background: "#0b1020",
              color: "#e9ecf1",
              border: "1px solid #1b2247",
              borderRadius: 8,
              resize: "vertical",
              lineHeight: 1.7,
            }}
          />

          <div style={{ display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
            <input
              ref={fileRef}
              type="file"
              accept=".docx,.txt,text/plain,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              style={{ display: "none" }}
              onChange={onFileSelected}
            />
            <button onClick={handlePickFile} disabled={loading} style={btnStyle("#5b9df9")}>
              ???? ?????
            </button>
            {fileName && (
              <span style={{ color: "#8ea2c2" }}>?????: {fileName}</span>
            )}
          </div>

          {error && (
            <div style={{ color: "#ff8080", fontSize: 14 }}>{error}</div>
          )}

          <div style={{ display: "flex", gap: 12, justifyContent: "flex-start" }}>
            <button onClick={generatePPT} disabled={loading} style={btnStyle("#7bd389")}>
              {loading ? "??? ???????..." : "????? ??? PowerPoint"}
            </button>
            <button
              onClick={() => { setRawInput(""); setFileName(""); setError(""); }}
              disabled={loading}
              style={btnOutlineStyle()}
            >
              ???
            </button>
          </div>
        </div>
      </section>

      <footer style={{ color: "#8ea2c2", fontSize: 12 }}>
        ???? ?????? ?? ???????? ??? ??? ??? ?????? ??? ??????.
      </footer>
    </main>
  );
}

function btnStyle(bg) {
  return {
    background: bg,
    color: "#0b1020",
    border: "none",
    borderRadius: 8,
    padding: "10px 16px",
    fontSize: 16,
    cursor: "pointer",
    fontWeight: 600,
  };
}

function btnOutlineStyle() {
  return {
    background: "transparent",
    color: "#e9ecf1",
    border: "1px solid #3a4578",
    borderRadius: 8,
    padding: "10px 16px",
    fontSize: 16,
    cursor: "pointer",
    fontWeight: 600,
  };
}
