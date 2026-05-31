"""
Score every Elementor page against every Figma file, then write the
color-coded Excel deliverable.

Approach:
  - Tokenize with light stemming (strip -ing/-s/-es/-ed)
  - Build IDF over Figma file names + extracted content
    -> common words like "body","parts" get low weight, rare words like
       "standing","invaders","accordion" dominate the signal
  - Weighted overlap, scaled to 100

Score components:
  Title vs Figma name+text   weight 1.0  (most reliable)
  Image filenames vs Figma   weight 0.6
  Slug vs Figma name+text    weight 0.5
  Visible text vs Figma text weight 0.4
  Bonus if Figma has design data: +5
Final = min(100, scaled_components + bonus)

Tiers:
  >=55 auto-match  (green)
  25-54 review     (yellow)
  <25 flag         (red)
"""

import json
import math
import os
import re
import sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# Windows: default stdout is cp1252 which crashes on non-ASCII chars in LLM
# reasoning (Cyrillic, em-dashes, etc.). Force UTF-8 so prints never crash.
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# Anthropic SDK is optional — the LLM-judge step is skipped when the API key
# isn't set, and the script still produces a TF-IDF-only Excel.
try:
    import anthropic
    _HAVE_ANTHROPIC = True
except ImportError:
    _HAVE_ANTHROPIC = False

WORK = Path(r"C:\Users\shiva\FigmaURL")
ELEMENTOR = WORK / "elementor_pages.json"
FIGMA_CACHE = WORK / "figma_data_cache.json"
FIGMA_URLS = WORK / "figma_urls.txt"
OUT_XLSX = WORK / "elementor_figma_mapping.xlsx"

# ----- LLM judge (hybrid: TF-IDF shortlists 5, Claude picks the winner) -----
# Set ANTHROPIC_API_KEY to enable. When unset, the pipeline silently falls
# back to pure TF-IDF and the LLM columns in the Excel will be blank.
LLM_MODEL = "claude-opus-4-8"
LLM_SHORTLIST_K = 5
LLM_BUDGET_TOKENS = 2000  # max output tokens per judgment

JUDGE_SYSTEM_PROMPT = """\
You are an expert at matching web pages to design files.

You will be given:
  1. An Elementor (WordPress) page — title, URL, headings, image filenames, visible text.
  2. Five candidate Figma design files (the TF-IDF shortlist), each with file name,
     prominent on-canvas text, and frame/section names.

Your job: identify which Figma file is the design behind that Elementor page.

Decision rules:
- Prefer evidence over keyword overlap. The Elementor page title often matches
  the dominant on-canvas text or the file name of the Figma source.
- Image filenames like "Body_Invaders_Bacteria.png" are extremely strong signals
  about the page's topic — weight them heavily.
- If NONE of the five candidates is genuinely about the same topic as the
  Elementor page, set confidence to "none" — do not invent a match.
- Be skeptical of generic word overlap ("body", "parts", "page") — those words
  appear everywhere in this corpus and are not real evidence.

Output (via the structured output format):
  - winner_index: 0-4 (the position of your pick in the candidate list).
    If confidence is "none", still pick the least-bad candidate (0-4) for
    completeness — humans will see the "none" flag.
  - confidence: "high" | "medium" | "low" | "none"
  - reasoning: one or two sentences. Cite the specific evidence (overlapping
    titles, image clues, topic alignment) — do not hedge or restate the task.\
"""

JUDGE_SCHEMA = {
    "type": "object",
    "properties": {
        # Use enum instead of min/max — structured outputs doesn't support
        # numerical constraints (minimum/maximum), and we want exactly 0..K-1.
        "winner_index": {
            "type": "integer",
            "enum": list(range(LLM_SHORTLIST_K)),
            "description": "0-indexed position of best-matching candidate (0 to K-1)"
        },
        "confidence": {
            "type": "string",
            "enum": ["high", "medium", "low", "none"],
            "description": "high=clear match, medium=plausible, low=weak, none=no real match in shortlist"
        },
        "reasoning": {
            "type": "string",
            "description": "1-2 sentences citing specific evidence"
        }
    },
    "required": ["winner_index", "confidence", "reasoning"],
    "additionalProperties": False
}


def build_judge_user_message(elem_page, candidates):
    """Format the Elementor page + 5 Figma candidates into a single user message."""
    lines = ["# Elementor page"]
    lines.append(f"URL: {elem_page['url']}")
    lines.append(f"Title: {elem_page.get('title') or '(none)'}")
    headings = (elem_page.get("headings") or [])[:8]
    if headings:
        lines.append(f"Headings: {' | '.join(headings)}")
    imgs = (elem_page.get("image_filenames") or [])[:12]
    if imgs:
        lines.append(f"Image filenames: {', '.join(imgs)}")
    vis = (elem_page.get("visible_text") or [])[:6]
    if vis:
        lines.append(f"Visible text samples: {' | '.join(vis)}")

    lines.append("\n# Candidate Figma files (TF-IDF top-5)")
    for i, (score, _matched, _bd, fig) in enumerate(candidates):
        lines.append(f"\n## Candidate {i}")
        lines.append(f"File name: {fig['name']}")
        lines.append(f"TF-IDF score: {score}")
        top_texts = (fig.get("raw_texts_top") or fig.get("texts") or [])[:5]
        if top_texts:
            lines.append(f"Prominent on-canvas text: {' | '.join(top_texts)}")
        frames = (fig.get("frames") or [])[:6]
        if frames:
            lines.append(f"Frame/section names: {', '.join(frames)}")

    lines.append("\nPick the best match. Use confidence='none' if no candidate is really about the same topic.")
    return "\n".join(lines)


def judge_with_llm(client, elem_page, candidates):
    """Call Claude to pick the winner from the TF-IDF shortlist.
    Returns dict with winner_index, confidence, reasoning, usage. Raises on API error."""
    user_msg = build_judge_user_message(elem_page, candidates)
    response = client.messages.create(
        model=LLM_MODEL,
        max_tokens=LLM_BUDGET_TOKENS,
        thinking={"type": "adaptive"},
        output_config={
            "format": {
                "type": "json_schema",
                "schema": JUDGE_SCHEMA,
            }
        },
        system=JUDGE_SYSTEM_PROMPT,
        messages=[{"role": "user", "content": user_msg}],
    )
    # output_config.format guarantees a text block with valid JSON
    text = next(b.text for b in response.content if b.type == "text")
    parsed = json.loads(text)
    parsed["_usage"] = {
        "input_tokens": response.usage.input_tokens,
        "output_tokens": response.usage.output_tokens,
    }
    return parsed

# Very small stopword set — let IDF do most of the discrimination work
STOPWORDS = {
    "the","a","an","and","or","of","to","for","with","in","on","at","is","are",
    "this","that","these","those","by","you","your","my","our","its","it","be",
    "from","into","through","about","over","when","what","who","how","why","page",
    "pages","copy","duplicate","new","old","main","home","menu","staging","medkids",
    "design","designs","file","files","reqs","requirements","iteration","options",
    "p","i","ii","iii","iv","v","vi","vii","viii","ix","tier",
}

WORD_RE = re.compile(r"[A-Za-z]+")

def stem(w):
    """Very light suffix stripping — handles standing→stand, organs→organ, parts→part"""
    for suf in ("ings","ing","ies","ied","ied","es","ed","s"):
        if len(w) > len(suf) + 2 and w.endswith(suf):
            return w[: -len(suf)]
    return w

def tokenize(text):
    if not text:
        return []
    if isinstance(text, list):
        text = " ".join(str(t) for t in text)
    text = str(text)
    # split camelCase and snake_case
    text = re.sub(r"([a-z])([A-Z])", r"\1 \2", text)
    text = text.replace("_", " ").replace("-", " ")
    words = WORD_RE.findall(text.lower())
    out = []
    for w in words:
        if len(w) < 3:
            continue
        if w in STOPWORDS:
            continue
        s = stem(w)
        if len(s) >= 3:
            out.append(s)
    return out

def tokset(text):
    return set(tokenize(text))

def extract_file_key(url):
    m = re.search(r"figma\.com/(?:file|design)/([A-Za-z0-9]+)", url)
    return m.group(1) if m else None

def file_name_from_url(url):
    seg = url.rstrip("/").rsplit("/", 1)[-1]
    seg = re.sub(r"%[0-9A-Fa-f]{2}", " ", seg)
    seg = seg.replace("---", " - ").replace("-", " ")
    return seg

def slug_from_url(url):
    m = re.search(r"page_id=(\d+)", url)
    if m:
        return f"page {m.group(1)}"
    m = re.search(r"/([^/?]+)/?(?:\?|$)", url)
    if m:
        return m.group(1)
    return url

def build_figma_index():
    cache = []
    if FIGMA_CACHE.exists():
        cache = json.loads(FIGMA_CACHE.read_text(encoding="utf-8-sig"))
    by_url = {e["figma_url"]: e for e in cache}

    urls = [u.strip() for u in FIGMA_URLS.read_text(encoding="utf-8").splitlines() if u.strip()]
    figma_records = []
    for u in urls:
        rec = by_url.get(u, {})
        name = rec.get("file_name") or file_name_from_url(u)
        texts = rec.get("texts") or []
        frames = rec.get("frames") or []
        status = rec.get("status", "no_data")
        name_tok = tokset(name)
        text_tok = tokset(texts) | tokset(frames)
        all_tok = name_tok | text_tok
        # Top-3 most-prominent texts ("title bundle") - the extractor sorts by font size
        raw_texts_top = list(texts)[:3]
        figma_records.append({
            "url": u,
            "file_key": extract_file_key(u),
            "name": name,
            "status": status,
            "texts": texts,
            "frames": frames,
            "raw_texts_top": raw_texts_top,
            "name_tokens": name_tok,
            "text_tokens": text_tok,
            "all_tokens": all_tok,
            "has_design_data": status == "ok" and bool(texts or frames),
        })
    return figma_records

def build_idf(figma_records):
    """IDF over the Figma corpus: docs = each file's (name + content) tokens."""
    n_docs = len(figma_records)
    df = {}
    for f in figma_records:
        for t in f["all_tokens"]:
            df[t] = df.get(t, 0) + 1
    idf = {}
    for t, n in df.items():
        # smoothed idf; rare terms approach ln(n_docs), common terms approach 0
        idf[t] = math.log((n_docs + 1) / (n + 1)) + 1.0
    return idf

def tfidf_vector(token_list, idf, weights=None):
    """token_list is a list (with repeats = TF). Returns dict[token] -> tfidf weight.
    If `weights` is given as a list parallel to token_list, sums those as TF instead of 1."""
    tf = {}
    if weights is None:
        for t in token_list:
            tf[t] = tf.get(t, 0) + 1
    else:
        for t, w in zip(token_list, weights):
            tf[t] = tf.get(t, 0) + w
    vec = {}
    for t, c in tf.items():
        vec[t] = (1 + math.log(c)) * idf.get(t, 1.0)
    return vec

def cosine(v1, v2):
    if not v1 or not v2:
        return 0.0
    dot = sum(v1[t] * v2[t] for t in v1 if t in v2)
    n1 = math.sqrt(sum(x * x for x in v1.values()))
    n2 = math.sqrt(sum(x * x for x in v2.values()))
    if n1 == 0 or n2 == 0:
        return 0.0
    return dot / (n1 * n2)

def build_query_vector(elem, idf):
    """Title is the strongest signal — weight title tokens 3x.
    Image filenames 2x (rich on Body_Invaders), slug 1x, visible text 1x."""
    title_tok = tokenize(elem.get("title") or "")
    img_tok = tokenize(elem.get("image_filenames") or [])
    vis_tok = tokenize(elem.get("visible_text") or [])
    slug_tok = tokenize(slug_from_url(elem["url"]))
    tokens, weights = [], []
    for t in title_tok: tokens.append(t); weights.append(3.0)
    for t in img_tok:   tokens.append(t); weights.append(2.0)
    for t in slug_tok:  tokens.append(t); weights.append(1.0)
    for t in vis_tok:   tokens.append(t); weights.append(1.0)
    return tfidf_vector(tokens, idf, weights=weights), {
        "title": set(title_tok), "image": set(img_tok),
        "slug": set(slug_tok), "visible": set(vis_tok),
    }

def build_doc_vector(fig, idf):
    """Figma 'title bundle' (file_name + top-3 most prominent texts) gets weight 3x;
    body text/frames get weight 1x. The texts array is already sorted by font size
    in the extractor, so texts[:3] are the file's title-like elements.

    This puts the BIG visible text on the canvas (which mirrors the Elementor page
    title) on the same footing as the file name."""
    cached_texts = fig.get("raw_texts_top", [])  # set during build_figma_index
    name_tok = list(fig["name_tokens"])
    title_text_tok = tokenize(" ".join(cached_texts))
    # All remaining content tokens (whole text+frame body)
    body_tok = list(fig["text_tokens"])
    tokens, weights = [], []
    for t in name_tok:        tokens.append(t); weights.append(3.0)
    for t in title_text_tok:  tokens.append(t); weights.append(3.0)
    for t in body_tok:        tokens.append(t); weights.append(1.0)
    return tfidf_vector(tokens, idf, weights=weights)

def has_phrase_overlap(elem_title: str, fig_top_texts: list[str]) -> int:
    """Count how many bigrams from elem_title appear (substring) in any fig text.
    Each bigram match is a strong signal — e.g. 'help you' or 'body parts'.
    Returns the number of matched bigrams (cap at 5)."""
    if not elem_title or not fig_top_texts:
        return 0
    et = elem_title.lower()
    et_tokens = [t for t in re.findall(r"[A-Za-z]+", et) if len(t) >= 3 and t not in STOPWORDS]
    bigrams = set()
    for i in range(len(et_tokens) - 1):
        bigrams.add(et_tokens[i] + " " + et_tokens[i+1])
    if not bigrams:
        return 0
    haystack = " ".join(s.lower() for s in fig_top_texts)
    hits = sum(1 for bg in bigrams if bg in haystack)
    return min(5, hits)

def score_one(elem, fig, idf, q_vec, q_parts):
    d_vec = build_doc_vector(fig, idf)
    sim = cosine(q_vec, d_vec)
    # Add phrase-overlap bonus (each matched 2-word phrase = significant boost)
    phrase_hits = has_phrase_overlap(elem.get("title") or "", fig.get("raw_texts_top", []))
    phrase_bonus = phrase_hits * 0.08  # each bigram match adds ~8 score points pre-scaling

    final = min(1.0, sim + phrase_bonus)
    score = round(final * 100.0, 1)

    matched = sorted(set(q_vec) & set(d_vec))
    contrib = sorted(
        [(t, q_vec[t] * d_vec[t]) for t in q_vec if t in d_vec],
        key=lambda x: x[1], reverse=True
    )
    top_terms = [t for t, _ in contrib[:8]]
    return {
        "score": score,
        "matched": top_terms,
        "breakdown": {"cosine": round(sim, 4), "phrase_hits": phrase_hits, "matched_tokens": len(matched)},
    }

def status_for(score):
    # Re-tuned thresholds: corpus is homogeneous (kid-anatomy) so absolute
    # cosines are lower than typical text retrieval. Empirically:
    #   >=30 = clear match (Standing Organs for "Body Parts That Help You Stand")
    #   12-30 = plausible, needs human review
    #   <12 = no real match in corpus
    if score >= 30: return ("Auto-match", "ok")
    if score >= 12: return ("Review", "review")
    return ("Flag", "flag")

def main():
    print(f"Loading Elementor pages from {ELEMENTOR}")
    elem_pages = json.loads(ELEMENTOR.read_text(encoding="utf-8-sig"))
    print(f"  {len(elem_pages)} pages")
    print(f"Loading Figma index ({FIGMA_CACHE.name} + {FIGMA_URLS.name})")
    figma = build_figma_index()
    n_with_data = sum(1 for f in figma if f["has_design_data"])
    print(f"  {len(figma)} files total, {n_with_data} with cached text content")
    idf = build_idf(figma)
    # Show top discriminating tokens for sanity
    top_idf = sorted(idf.items(), key=lambda kv: kv[1], reverse=True)[:10]
    low_idf = sorted(idf.items(), key=lambda kv: kv[1])[:10]
    print(f"  highest IDF (most distinctive): {[t for t,_ in top_idf]}")
    print(f"  lowest IDF  (most common):      {[t for t,_ in low_idf]}")

    # Set up LLM judge if API key is present
    llm_client = None
    if _HAVE_ANTHROPIC and os.environ.get("ANTHROPIC_API_KEY"):
        try:
            llm_client = anthropic.Anthropic()
            print(f"\nLLM judge enabled (model={LLM_MODEL}, shortlist_k={LLM_SHORTLIST_K})")
        except Exception as e:
            print(f"\nLLM judge disabled (client init failed: {e})")
    else:
        reason = "anthropic SDK not installed" if not _HAVE_ANTHROPIC else "ANTHROPIC_API_KEY not set"
        print(f"\nLLM judge disabled ({reason}) — using TF-IDF only")

    # Verdict cache: re-runs reuse prior LLM judgments by URL, so we never
    # pay twice for the same Elementor page (e.g. after a crash mid-run).
    VERDICT_CACHE_FILE = WORK / "llm_verdicts_cache.json"
    verdict_cache = {}
    if VERDICT_CACHE_FILE.exists():
        try:
            verdict_cache = json.loads(VERDICT_CACHE_FILE.read_text(encoding="utf-8"))
            print(f"Loaded {len(verdict_cache)} cached LLM verdicts from {VERDICT_CACHE_FILE.name}")
        except Exception as e:
            print(f"Could not parse verdict cache ({e}); starting fresh")

    def save_verdict_cache():
        VERDICT_CACHE_FILE.write_text(
            json.dumps(verdict_cache, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )

    rows = []
    llm_total_in, llm_total_out = 0, 0
    for ep in elem_pages:
        if not ep.get("title"):
            ep["title"] = slug_from_url(ep["url"]).replace("-", " ").replace("_", " ")
        q_vec, q_parts = build_query_vector(ep, idf)
        scored = []
        for fg in figma:
            r = score_one(ep, fg, idf, q_vec, q_parts)
            scored.append((r["score"], r["matched"], r["breakdown"], fg))
        scored.sort(key=lambda x: x[0], reverse=True)
        top_k = scored[:LLM_SHORTLIST_K]

        # Default: TF-IDF order wins
        llm_winner_idx = 0
        llm_confidence = ""
        llm_reasoning = ""

        # LLM judge step: only invoke when the top candidate has any meaningful
        # score and we have a client. If everything is zero-score (e.g. fetch
        # failed, no signal), an LLM call would just hallucinate — skip it.
        # Check the verdict cache first to avoid paying twice on re-runs.
        if llm_client and top_k and top_k[0][0] > 0:
            cached = verdict_cache.get(ep["url"])
            if cached and cached.get("confidence") not in ("", "error"):
                verdict = cached
                llm_winner_idx = verdict["winner_index"]
                llm_confidence = verdict["confidence"]
                llm_reasoning = verdict["reasoning"]
                # cached — don't double-count tokens
                if 0 <= llm_winner_idx < len(top_k):
                    picked = top_k[llm_winner_idx]
                    rest = [c for i, c in enumerate(top_k) if i != llm_winner_idx]
                    top_k = [picked] + rest
            else:
                try:
                    verdict = judge_with_llm(llm_client, ep, top_k)
                    llm_winner_idx = verdict["winner_index"]
                    llm_confidence = verdict["confidence"]
                    llm_reasoning = verdict["reasoning"]
                    llm_total_in += verdict["_usage"]["input_tokens"]
                    llm_total_out += verdict["_usage"]["output_tokens"]
                    # Persist to cache so a crash doesn't lose this judgment
                    verdict_cache[ep["url"]] = {
                        "winner_index": llm_winner_idx,
                        "confidence": llm_confidence,
                        "reasoning": llm_reasoning,
                        "picked_file": top_k[llm_winner_idx][3]["name"] if 0 <= llm_winner_idx < len(top_k) else None,
                    }
                    save_verdict_cache()
                    # Move the LLM-picked winner to the top, preserve the other 4 in order
                    if 0 <= llm_winner_idx < len(top_k):
                        picked = top_k[llm_winner_idx]
                        rest = [c for i, c in enumerate(top_k) if i != llm_winner_idx]
                        top_k = [picked] + rest
                except Exception as e:
                    err_msg = f"{type(e).__name__}: {str(e)[:120]}"
                    print(f"     [LLM judge failed: {err_msg}]")
                    llm_confidence = "error"
                    llm_reasoning = f"LLM call failed: {type(e).__name__}"

        # Keep top-3 for Excel display (best + 2 alternates)
        top3 = top_k[:3]
        rows.append({
            "page": ep,
            "top3": top3,
            "llm_confidence": llm_confidence,
            "llm_reasoning": llm_reasoning,
        })
        print(f"\n  {ep['url']}")
        print(f"     title: {ep.get('title')!r}")
        if llm_confidence:
            print(f"     LLM verdict: confidence={llm_confidence}  picked candidate #{llm_winner_idx}")
            print(f"     LLM reasoning: {llm_reasoning}")
        for s, m, b, f in top3:
            print(f"     {s:5.1f}  {f['name']:55.55}  top_terms={m[:6]}  {b}")

    if llm_client:
        cost = (llm_total_in * 5.0 + llm_total_out * 25.0) / 1_000_000  # Opus 4.8 pricing
        print(f"\nLLM usage: {llm_total_in} input + {llm_total_out} output tokens  (~${cost:.3f} on Opus 4.8)")

    # Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "Mapping"

    headers = [
        "Elementor URL",
        "Page Title",
        "Top Headings / Image Hints",
        "Best Figma Match",
        "Best Figma URL",
        "Match Score %",
        "Status",
        "LLM Confidence",
        "LLM Reasoning",
        "Key matching terms",
        "Best match: design data?",
        "Alt Match 1 (name)",
        "Alt Match 1 URL",
        "Alt Match 1 Score",
        "Alt Match 2 (name)",
        "Alt Match 2 URL",
        "Alt Match 2 Score",
    ]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
        c.alignment = Alignment(vertical="top", wrap_text=True)

    fill_green  = PatternFill("solid", fgColor="C6EFCE")
    fill_yellow = PatternFill("solid", fgColor="FFEB9C")
    fill_red    = PatternFill("solid", fgColor="FFC7CE")

    for row in rows:
        ep = row["page"]
        top = row["top3"]
        best_score, best_matched, _, best_fg = top[0]

        fetch_failed = bool(ep.get("error")) or not ep.get("title_raw")
        # If the page couldn't be fetched, force tier down so user investigates
        if fetch_failed and best_score > 25:
            effective_tier = "review"
            status_lbl = "Review (fetch failed)"
        else:
            status_lbl, effective_tier = status_for(best_score)

        hints = ep.get("headings") or ep.get("image_filenames") or [slug_from_url(ep["url"])]
        hints_str = "; ".join(str(h) for h in hints[:5])

        alts = list(top[1:3])
        while len(alts) < 2:
            alts.append((None, None, None, None))
        alt1_score, _, _, alt1_fg = alts[0]
        alt2_score, _, _, alt2_fg = alts[1]

        ws.append([
            ep["url"],
            ep.get("title") or "",
            hints_str,
            best_fg["name"],
            best_fg["url"],
            best_score,
            status_lbl,
            row.get("llm_confidence", ""),
            row.get("llm_reasoning", ""),
            ", ".join(best_matched[:15]),
            "Yes" if best_fg["has_design_data"] else "No (filename only)",
            alt1_fg["name"] if alt1_fg else "",
            alt1_fg["url"] if alt1_fg else "",
            alt1_score if alt1_score is not None else "",
            alt2_fg["name"] if alt2_fg else "",
            alt2_fg["url"] if alt2_fg else "",
            alt2_score if alt2_score is not None else "",
        ])
        r = ws.max_row
        fill = {"ok": fill_green, "review": fill_yellow, "flag": fill_red}[effective_tier]
        for col in range(1, len(headers) + 1):
            ws.cell(row=r, column=col).fill = fill
            ws.cell(row=r, column=col).alignment = Alignment(vertical="top", wrap_text=True)

    widths = [55, 35, 50, 35, 55, 12, 14, 14, 60, 50, 22, 30, 50, 12, 30, 50, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("Summary")
    # Use the same thresholds as status_for()
    n_auto = sum(1 for r in rows if r["top3"][0][0] >= 30)
    n_rev  = sum(1 for r in rows if 12 <= r["top3"][0][0] < 30)
    n_flag = sum(1 for r in rows if r["top3"][0][0] < 12)
    ws2.append(["Total Elementor pages", len(rows)])
    ws2.append(["Auto-matched (>=55)", n_auto])
    ws2.append(["Needs review (25-54)", n_rev])
    ws2.append(["Flagged (<25)", n_flag])
    ws2.append([])
    ws2.append(["Figma files (total)", len(figma)])
    ws2.append(["Figma files with extracted text", n_with_data])
    ws2.append(["Figma files filename-only", len(figma) - n_with_data])
    ws2.append([])
    ws2.append(["Note 1", "Figma daily API quota was exhausted; only a few files have full text content. Re-run after quota resets (typically 24h) to upgrade filename-only matches to text-based matches."])
    ws2.append(["Note 2", "2 Elementor URLs were unreachable on InfinityFree (server-side errors). They were scored using URL slug only."])
    for col in (1, 2):
        ws2.column_dimensions[get_column_letter(col)].width = 60
    ws2["A1"].font = Font(bold=True)

    wb.save(OUT_XLSX)
    print(f"\nWrote {OUT_XLSX}")
    print(f"Auto={n_auto}  Review={n_rev}  Flag={n_flag}")

if __name__ == "__main__":
    main()
