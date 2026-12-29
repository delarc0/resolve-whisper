"""
SRT subtitle file generation from word-level timestamps.
Groups words into readable caption blocks with proper timing.
"""
import logging
import re
from config import CAPTION_SYMBOLS, cfg

log = logging.getLogger(__name__)

# Words that shouldn't END a caption -- ending here makes the line read as a
# fragment ("Thomas Sjögren i" / "Mästerkocken..."). When the chunker is
# about to break and the last word matches this set, it suppresses the break
# so the connector sticks to the next word. Hard punctuation still wins.
_NOBREAK_TRAILING = {
    # Swedish prepositions / particles
    "i", "av", "till", "för", "på", "om", "med", "från", "vid", "som",
    "över", "under", "mot", "genom", "mellan", "utan",
    # Conjunctions / discourse markers
    "att", "och", "eller", "men", "så", "när", "om", "innan", "efter",
    "fast", "trots", "ifall",
    # Articles / determiners
    "den", "det", "de", "en", "ett",
    # Auxiliaries
    "är", "var", "har", "hade", "ska", "skulle", "kan", "kunde", "får",
    "fick", "vill", "ville", "måste", "borde",
    # Pronouns
    "jag", "du", "han", "hon", "vi", "ni", "min", "din", "sin", "vår", "er",
    # English equivalents (for mixed/auto-detect)
    "a", "an", "the", "of", "to", "in", "on", "at", "for", "with", "by",
    "and", "or", "but", "so", "as", "is", "are", "was", "were",
}


# Abbreviations ending in '.' that must NOT trigger a sentence break.
# Lowercased, exact match on the full word.
_ABBREVIATIONS = {
    # Swedish
    "t.ex.", "bl.a.", "m.m.", "osv.", "dvs.", "d.v.s.", "p.g.a.", "s.k.",
    "fr.o.m.", "t.o.m.", "ca.", "st.", "kr.", "nr.", "tel.", "kl.",
    # English
    "e.g.", "i.e.", "etc.", "vs.", "mr.", "mrs.", "dr.", "st.",
}


def _strip_trailing_punct(s: str) -> str:
    return s.rstrip(".,!?;:…")


def _format_timestamp(seconds: float) -> str:
    """Convert seconds to SRT timestamp format: HH:MM:SS,mmm"""
    if seconds < 0:
        seconds = 0.0
    total_ms = round(seconds * 1000)
    h = total_ms // 3_600_000
    total_ms %= 3_600_000
    m = total_ms // 60_000
    total_ms %= 60_000
    s = total_ms // 1000
    ms = total_ms % 1000
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def _split_into_lines(text: str, max_chars: int) -> list:
    """Split text into lines respecting max character width."""
    words = text.split()
    lines = []
    current_line = ""

    for word in words:
        test = f"{current_line} {word}".strip()
        if len(test) <= max_chars:
            current_line = test
        else:
            if current_line:
                lines.append(current_line)
            current_line = word

    if current_line:
        lines.append(current_line)

    return lines


_SOLO_DURATION = 0.45   # prefer a solo cue for a held word


class _TimedWord:
    """Lightweight stand-in used when word timings need rewriting.

    The chunkers only ever read .text/.start/.end, so this is enough and
    avoids mutating the caller's Whisper objects.
    """
    __slots__ = ("text", "start", "end", "probability")

    def __init__(self, text, start, end, probability=1.0):
        self.text = text
        self.start = start
        self.end = end
        self.probability = probability


def _normalise_word_times(words: list) -> list:
    """Force word stamps to be monotonic and non-inverted.

    Whisper (both backends) occasionally returns a word that starts before
    the previous one ended, or start == end. Left alone these produce
    overlapping cues, zero-duration cues, and -- when the finished captions
    were sorted to compensate -- a reordered transcript.
    """
    import math
    out = []
    prev_end = None
    dropped = 0
    for w in words:
        try:
            start = float(w.start)
            end = float(w.end)
        except (TypeError, ValueError):
            dropped += 1
            continue
        # NaN/inf would survive the float() call and then blow up in the
        # millisecond rounding further down.
        if not (math.isfinite(start) and math.isfinite(end)):
            dropped += 1
            continue
        if prev_end is not None and start < prev_end:
            start = prev_end
        if end < start:
            end = start
        out.append(_TimedWord(w.text, start, end,
                              getattr(w, "probability", 1.0)))
        prev_end = end
    if dropped:
        # Never drop words silently: that is the failure mode this module
        # exists to prevent.
        log.warning(f"Dropped {dropped} word(s) with unusable timestamps.")
    return out


def _merge_zero_duration(captions: list) -> list:
    """Remove cues that would still write as zero-duration.

    Only reachable when several words share one timestamp so tightly that
    the clamps cannot separate them at millisecond resolution. Merging the
    text into a neighbour keeps every word instead of emitting a cue that
    strict SRT parsers reject.
    """
    if len(captions) < 2:
        return captions
    out = []
    for i, cap in enumerate(captions):
        if round(cap["end"] * 1000) > round(cap["start"] * 1000):
            out.append(cap)
            continue
        if out:
            out[-1]["text"] = _join_words([out[-1]["text"], cap["text"]])
        elif i + 1 < len(captions):
            # No previous cue to absorb it: hand the text to the next one.
            nxt = captions[i + 1]
            nxt["text"] = _join_words([cap["text"], nxt["text"]])
        else:
            out.append(cap)
    return out or captions


# Characters that attach to the PRECEDING word, so no space goes before
# them. KB-Whisper in particular splits "3,5" into the tokens "3" and ",5",
# which a naive space-join renders as "3 ,5" -- and which then defeats the
# decimal protection in strip_punct_text, giving "3 5".
_BIND_LEFT = ",.;:!?%)]}…’"


def _merge_bound_tokens(words: list) -> list:
    """Fuse a token that binds leftwards into the previous word.

    KB-Whisper splits "3,5" into the tokens "3" and ",5". Joining them
    correctly inside a caption is not enough: the chunker can put them in
    DIFFERENT captions, which renders as "3" / "5" on two cards -- a wrong
    number on screen. Merging at the word level (and extending the timing to
    cover both) makes them inseparable, and stops a caption from ever ending
    on a dangling comma.
    """
    out = []
    for w in words:
        text = (w.text or "").strip()
        if not text:
            continue
        if (out and w.start - out[-1].end < 0.5
                and re.fullmatch(r"[+−-]?\d{1,3}(?: \d{3})*", out[-1].text)
                and re.fullmatch(r"\d{3}(?:[.,]\d+)?[%‰]?[.,!?]?", text)):
            out[-1].text += " " + text
            out[-1].end = max(out[-1].end, w.end)
            continue
        if out and text[0] in _BIND_LEFT:
            prev = out[-1]
            prev.text = prev.text + text
            prev.end = max(prev.end, w.end)
            continue
        out.append(_TimedWord(text, w.start, w.end,
                              getattr(w, "probability", 1.0)))
    return out


def _join_words(texts) -> str:
    """Join word tokens into caption text with correct spacing."""
    out = ""
    for raw in texts:
        t = str(raw).strip()
        if not t:
            continue
        if not out:
            out = t
        elif t[0] in _BIND_LEFT:
            out += t
        else:
            out += " " + t
    return out


# Both modes use the same search over legal breaks. Podcast balances line
# lengths. Reels favours short groups but can move a break back a word to
# avoid flashing an orphan before the next phrase.
_SHORT_CUE = 0.250
_STRETCH_PAUSE = 0.6          # silence >= this always separates captions
_CONNECTOR_PENALTY = 1000.0   # breaking after "och"/"i"/"att"/...
_SOFT_PUNCT_BONUS = 300.0     # breaking after , ; :
_PAUSE_BONUS_MAX = 600.0      # breaking on a pause, scaled up to _STRETCH_PAUSE


def _split_stretches(words: list, reels: bool) -> list:
    """Split words at hard boundaries: sentence punctuation or real silence."""
    stretches = []
    current = []
    for i, w in enumerate(words):
        current.append(w)
        text = w.text.rstrip()
        hard_punct = (
            text.endswith((".", "!", "?"))
            and text.lower() not in _ABBREVIATIONS
        )
        pause = words[i + 1].start - w.end if i + 1 < len(words) else 0.0
        breath = (reels and pause > 0.18
                  and _strip_trailing_punct(text.lower()) not in _NOBREAK_TRAILING)
        if hard_punct or pause >= _STRETCH_PAUSE or breath:
            stretches.append(current)
            current = []
    if current:
        stretches.append(current)
    return stretches


def _break_cost(prev, cur) -> float:
    """Cost of placing a caption break between two adjacent words."""
    cost = 0.0
    if _strip_trailing_punct(prev.text.lower()) in _NOBREAK_TRAILING:
        cost += _CONNECTOR_PENALTY
    if prev.text.rstrip().endswith((",", ";", ":")):
        cost -= _SOFT_PUNCT_BONUS
    pause = max(0.0, cur.start - prev.end)
    cost -= min(pause, _STRETCH_PAUSE) / _STRETCH_PAUSE * _PAUSE_BONUS_MAX
    return cost


def _reels_cost(words, j, i, after):
    """Score each legal group in units of one extra caption."""
    cost = 1.0
    next_start = words[i].start if i < len(words) else after
    available = next_start - words[j].start
    # Prefer keeping an emphasized word with a neighbour over flashing
    # a fragment. Also consider the time to the next sentence.
    if available < _SHORT_CUE - 1e-6:
        cost += 10.0 + (_SHORT_CUE - available) / _SHORT_CUE
    if i < len(words):
        cost += _break_cost(words[i - 1], words[i]) / 500
    if i - j > 1:
        for k in range(j, i):
            if words[k].end - words[k].start >= _SOLO_DURATION:
                cost += 2.5
    return cost


def _partition_stretch(words: list, max_chars: int, max_lines: int,
                       max_dur: float, max_words: int, after: float) -> list:
    """Find the minimum-cost partition of one stretch into captions."""
    n = len(words)
    capacity = max_chars * max_lines
    # Prefix sums of word lengths for O(1) chunk-text length.
    plen = [0] * (n + 1)
    for i, w in enumerate(words):
        plen[i + 1] = plen[i] + len(w.text)

    def chunk_len(j, i):
        return plen[i] - plen[j] + (i - j - 1)

    def chunk_fits(j, i):
        if i - j == 1:
            return True  # a single word can't be split further
        if words[i - 1].end - words[j].start > max_dur:
            return False
        text = _join_words(w.text for w in words[j:i])
        lines = _split_into_lines(text, max_chars)
        return len(lines) <= max_lines and all(len(l) <= max_chars for l in lines)

    best = [float("inf")] * (n + 1)
    back = [0] * (n + 1)
    best[0] = 0.0
    for i in range(1, n + 1):
        # Grow the candidate chunk backwards; once it stops fitting, longer
        # chunks can't fit either (length and duration are monotonic).
        for j in range(i - 1, -1, -1):
            if max_words and i - j > max_words:
                break
            if i - j > 1 and not chunk_fits(j, i):
                break
            if max_words:
                cost = best[j] + _reels_cost(words, j, i, after)
            else:
                slack = max(0, capacity - chunk_len(j, i))
                cost = best[j] + slack * slack
                if j > 0:
                    cost += _break_cost(words[j - 1], words[j])
            if cost < best[i]:
                best[i] = cost
                back[i] = j

    chunks = []
    i = n
    while i > 0:
        j = back[i]
        chunks.append(words[j:i])
        i = j
    chunks.reverse()
    return [
        {
            "start": c[0].start,
            "end": c[-1].end,
            "text": _join_words(w.text for w in c),
        }
        for c in chunks
    ]


def _ease_short_cues(captions, target):
    """Borrow at most 80 ms on either side when the text cannot fit together.

    Never cross a neighbouring start, shorten another cue below target,
    or accumulate a shift down the timeline. Single-word mode stays exact.
    """
    for i, cue in enumerate(captions[:-1]):
        nxt = captions[i + 1]
        missing = target - (nxt["start"] - cue["start"])
        if missing <= 0:
            continue
        left = 0.0
        if i:
            left = min(0.080, max(0.0, cue["start"] - captions[i - 1]["start"] - target))
        right = 0.080
        if i + 2 < len(captions):
            right = min(right, max(0.0, captions[i + 2]["start"] - nxt["start"] - target))
        advance = min(left, max(missing / 2, missing - right))
        cue["start"] -= advance
        nxt["start"] += min(right, missing - advance)


def words_to_captions(segments: list, fps: float = 24.0,
                      offset_s: float = 0.0) -> list:
    """
    Group transcription segments into caption blocks.

    offset_s shifts every caption later by that many seconds. Used when the
    audio was rendered from an in/out range: Whisper timestamps are zero-based
    at the IN point, but Resolve maps an imported SRT's 00:00:00 to the
    timeline start, so without the shift captions land at the top of the
    timeline instead of over the speech.

    Reels limits words and scores available display time. Plain subtitles
    use balanced line lengths. Cue starts follow the first word of each group.

    Returns list of dicts: [{"start": float, "end": float, "text": str}, ...]
    Each dict represents one caption with timing in seconds.
    """
    max_words = cfg["max_words_per_caption"]
    max_chars = cfg["max_chars_per_line"]
    max_lines = cfg["max_lines"]
    min_dur = cfg["min_duration_s"]
    max_dur = cfg["max_duration_s"]
    gap_frames = cfg["gap_frames"]

    gap_s = gap_frames / fps if fps > 0 else gap_frames / 24.0

    # Flatten all words from all segments
    all_words = []
    for seg in segments:
        all_words.extend(seg.words)

    if not all_words:
        return []

    # Normalise word timing BEFORE chunking. Whisper occasionally emits
    # duplicated or inverted stamps; sorting the finished captions (the old
    # approach) reordered the transcript and still let overlapping cues
    # through. Clamping here fixes overlap, zero-duration and reordering at
    # the source, and restores the monotonicity the balanced chunker's
    # feasibility pruning assumes.
    all_words = _normalise_word_times(all_words)
    # Fuse tokens like ",5" into the preceding word BEFORE chunking, so a
    # split can never put "3" and "5" on separate caption cards.
    all_words = _merge_bound_tokens(all_words)
    if not all_words:
        return []

    captions = []
    stretches = _split_stretches(all_words, max_words > 0)
    for i, stretch in enumerate(stretches):
        after = stretches[i + 1][0].start if i + 1 < len(stretches) else float("inf")
        captions.extend(_partition_stretch(stretch, max_chars, max_lines, max_dur, max_words, after))
    # A short reply between sentences can flash just as quickly as a
    # Reels fragment. Only word-by-word mode requires exact starts.
    if max_words != 1:
        _ease_short_cues(captions, min(min_dur, max_dur, _SHORT_CUE))

    # Enforce minimum duration and add gaps
    for i, cap in enumerate(captions):
        spoken_end = cap["end"]
        dur = cap["end"] - cap["start"]
        if dur < min_dur:
            cap["end"] = cap["start"] + min_dur
        # A single unsplittable word with a runaway Whisper timestamp would
        # otherwise sit on screen for its full (bogus) duration.
        if cap["end"] - cap["start"] > max_dur:
            cap["end"] = cap["start"] + max_dur

        # Ensure end never overlaps with next caption's start
        if i < len(captions) - 1:
            next_start = captions[i + 1]["start"]
            # Reels can change on consecutive frames. Put blank frames in
            # actual pauses, never over the last spoken word. Short cues
            # in either mode get priority over an artificial gap.
            gap = min(gap_s, max(0.0, next_start - spoken_end)) if max_words else gap_s
            gap = min(gap, max(0.0, next_start - cap["start"] - _SHORT_CUE))
            cap["end"] = min(cap["end"], next_start - gap)
        # Never emit start >= end. The comparison is in MILLISECONDS because
        # that is the SRT's resolution: a 0.3ms sliver passes a float
        # comparison but writes as a zero-duration cue, which makes strict
        # importers reject the whole file. The bump must not run past the
        # next cue either -- otherwise fixing a zero-duration cue creates an
        # overlapping one. If there is genuinely no room, the cue is left
        # zero-length and _merge_zero_duration folds its text into a
        # neighbour so no words are lost.
        if round(cap["end"] * 1000) <= round(cap["start"] * 1000):
            bumped = cap["start"] + 0.001
            if i < len(captions) - 1:
                bumped = min(bumped, captions[i + 1]["start"])
            cap["end"] = bumped

    captions = _merge_zero_duration(captions)

    # Shift into timeline time last: a uniform shift preserves ordering, so
    # every clamp above stays valid.
    if offset_s:
        for cap in captions:
            cap["start"] += offset_s
            cap["end"] += offset_s

    return captions


# Sentinels that survive the punctuation delete (they are not \w, so they
# are listed explicitly in the keep-set below).
_DEC_COMMA = ""
_DEC_POINT = ""
_SEP_COLON = ""
_SEP_SLASH = ""


def strip_punct_text(text: str) -> str:
    """Remove sentence punctuation but keep word-internal characters.

    Three things this must NOT do:
      - corrupt words: "don't" -> "dont", "e-post" -> "epost" (apostrophes
        and hyphens are kept inside words, trimmed only at the edges);
      - fuse tokens: deleting a separator without leaving a space turned
        "går—nu" into "gårnu", so removals become spaces;
      - corrupt numbers: "3,5 miljoner" must not become "35 miljoner".
        Decimal separators BETWEEN DIGITS are protected, along with '%',
        because these end up burned into client deliverables where a wrong
        figure is both invisible in review and materially wrong.
    """
    import re
    # Sentinels are private-use codepoints; strip any that arrived in the
    # input so they can't be mistaken for our own markers.
    text = text.replace(_DEC_COMMA, "").replace(_DEC_POINT, "")
    text = text.replace(_SEP_COLON, "").replace(_SEP_SLASH, "")
    # En/em dashes separate words ("går—nu").
    text = re.sub(r"[–—]", " ", text)
    # Protect separators that live INSIDE a token. Removing them (or even
    # replacing them with a space) changes the meaning:
    #   "3,5 miljoner" / "1.500 kr"  decimals and thousands
    #   "kl 14:30"                   times
    #   "S:t Eriksgatan", "5:e"      Swedish colon abbreviations/ordinals
    #   "50/50"                      ratios
    _PROTECT = {",": _DEC_COMMA, ".": _DEC_POINT,
                ":": _SEP_COLON, "/": _SEP_SLASH}
    text = re.sub(r"(?<=\d)[.,](?=\d)", lambda m: _PROTECT[m.group(0)], text)
    text = re.sub(r"(?<=\w)[.:/](?=\w)", lambda m: _PROTECT[m.group(0)], text,
                  flags=re.UNICODE)
    # Replace (not delete) everything except word chars, whitespace,
    # apostrophes, hyphens, percent and the sentinels.
    text = re.sub(
        rf"[^\w\s'’\-−{re.escape(CAPTION_SYMBOLS)}{_DEC_COMMA}{_DEC_POINT}{_SEP_COLON}{_SEP_SLASH}]",
        " ", text, flags=re.UNICODE)
    text = (text.replace(_DEC_COMMA, ",").replace(_DEC_POINT, ".")
                .replace(_SEP_COLON, ":").replace(_SEP_SLASH, "/"))
    # Trim the keepers when they sit at word edges ("'hello-" -> "hello").
    words = []
    for token in text.split():
        word = token.strip("'’").rstrip("'’-−")
        words.append(word if re.match(r"[-−]\d", word) else word.lstrip("'’-−"))
    return " ".join(w for w in words if w)


def words_to_srt(segments: list, fps: float = 24.0, strip_punctuation: bool = False,
                 offset_s: float = 0.0) -> str:
    """Convert transcription segments into SRT subtitle format.

    offset_s shifts captions into timeline time (see words_to_captions).
    """
    captions = words_to_captions(segments, fps, offset_s=offset_s)
    if not captions:
        return ""

    max_chars = cfg["max_chars_per_line"]
    max_lines = cfg["max_lines"]

    uppercase = bool(cfg.get("uppercase", False))
    srt_lines = []
    index = 0
    for cap in captions:
        text = strip_punct_text(cap["text"]) if strip_punctuation else cap["text"]
        if uppercase:
            text = text.upper()
        text = text.strip()
        # A caption whose text is entirely punctuation (Whisper emits bare
        # "-" / "..." tokens) collapses to "" under --strip-punctuation. An
        # empty body line breaks SRT block framing and every cue after it,
        # so skip the cue and renumber.
        if not text:
            continue

        lines = _split_into_lines(text, max_chars)
        # Deliberately NOT truncated to max_lines. The chunker enforces the
        # limit on the raw text; a transform applied afterwards (uppercase
        # widening "ß" to "SS", a dash becoming a word break) can add a line,
        # and dropping the overflow silently deleted words from the caption.
        # An occasional extra line is a cosmetic issue; losing words is not.
        if len(lines) > max_lines:
            log.debug(f"Caption exceeds {max_lines} line(s) after text "
                      f"transform; keeping all words: {text!r}")

        index += 1
        srt_lines.append(str(index))
        srt_lines.append(
            f"{_format_timestamp(cap['start'])} --> {_format_timestamp(cap['end'])}"
        )
        srt_lines.append("\n".join(lines))
        srt_lines.append("")  # blank line separator

    return "\n".join(srt_lines)


def write_srt(segments: list, output_path: str, fps: float = 24.0,
              strip_punctuation: bool = False, offset_s: float = 0.0):
    """Generate SRT and write to file."""
    content = words_to_srt(segments, fps, strip_punctuation=strip_punctuation,
                           offset_s=offset_s)
    if not content:
        log.warning("No captions generated - empty transcription.")
        return False

    # Write-then-rename: a cancel (SIGTERM) landing mid-write would otherwise
    # leave a truncated file, and in `--file --output existing.srt` mode that
    # file belongs to the user.
    import os
    tmp_path = f"{output_path}.{os.getpid()}.tmp"
    try:
        with open(tmp_path, "w", encoding="utf-8-sig") as f:
            f.write(content)
            if not content.endswith("\n"):
                f.write("\n")
        os.replace(tmp_path, output_path)
    except OSError:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise

    # Count caption blocks (blank-line separated). Counting digit-only lines
    # would also match caption text that happens to be a bare number.
    count = sum(1 for block in content.strip().split("\n\n") if block.strip())
    log.info(f"Wrote {count} captions to {output_path}")
    return True
