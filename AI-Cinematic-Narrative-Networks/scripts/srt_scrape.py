import os
import re
import sys
import pandas as pd

# List of hyphenated words to protect from splitting
def default_safe_words():
    return [
        'Wall-E',  # add more protected terms here
    ]

# Placeholder for hyphens in protected words
PLACEHOLDER = '<HYPH>'

#tt0017136
#tt0076759
#tt0078748
#tt0083658
#tt0088247
#tt0090605
#tt0093870
#tt0103064
#tt0133093
#tt0129167
#tt0212720
#tt0133240
#tt0234215
#tt0343818
#tt0121766
#tt0371746
#tt0910970
#tt1182345
#tt0375568
#tt1104001
#tt0848228
#tt1446714
#tt1371111
#tt1798709
#tt1483013
#tt0816692
#tt0470752
#tt2245084
#tt2395427
#tt3748528
#tt4788944
#tt1856101
#tt4154796
#tt13087796
#tt6264654
#tt7979580
#tt8760708
#tt13130024
#tt11858890
#tt29623480
#tt20859464
#tt14967618
#tt7766378

def parse_srt(filepath, pattern_mode, safe_words=None):
    """
    Parse an SRT file and return a list of subtitle entries:
    { "index": int, "time": str, "text": str, "mutually_exclusive": 0 or 1 }
    pattern_mode: 'A' or 'B'
    safe_words: list of hyphenated terms whose hyphens should not cause splits
    """
    entries = []
    tag_re = re.compile(r"</?i>")
    split_re = re.compile(r"\s*[-–]\s*")

    # load default safe words if none provided
    if safe_words is None:
        safe_words = default_safe_words()

    with open(filepath, 'r', encoding='utf-8') as f:
        content = f.read().strip()

    blocks = re.split(r'\n\s*\n', content)
    for block in blocks:
        lines = block.strip().splitlines()
        if len(lines) < 3:
            print(f"[ERROR] Unexpected block format:\n{block}\n", file=sys.stderr)
            continue

        timecode = lines[1].strip()
        raw_lines = [tag_re.sub('', ln).strip() for ln in lines[2:]]
        merged = ' '.join(raw_lines)

        # protect hyphens in safe words by temporary placeholder
        for term in safe_words:
            escaped = re.escape(term)
            merged = re.sub(escaped, term.replace('-', PLACEHOLDER), merged)

        parts = []

        # Pattern A
        if pattern_mode == 'A' and merged.count('-') >= 2:
            parts = [p.strip() for p in split_re.split(merged) if p.strip()]
            if len(parts) != 2:
                parts = []
        # Pattern B
        elif pattern_mode == 'B' and ('-' in merged or '–' in merged):
            parts = [p.strip() for p in split_re.split(merged) if p.strip()]

        if parts:
            # restore placeholders and assign exclusivity
            for i, p in enumerate(parts):
                text = p.replace(PLACEHOLDER, '-')
                entries.append({
                    "time": timecode,
                    "text": text,
                    "mutually_exclusive": 0 if i == 0 else 1
                })
            continue

        # Fallback: no splitting
        entries.append({
            "time": timecode,
            "text": merged.replace(PLACEHOLDER, '-'),
            "mutually_exclusive": 0
        })

    # Merge across timecodes when prev endswith '...' and next startswith '...'
    merged_entries = []
    i = 0
    n = len(entries)
    while i < n:
        curr = entries[i]
        ends_ellipsis = curr['text'].rstrip().endswith('...') or curr['text'].rstrip().endswith('…')
        if i < n - 1 and ends_ellipsis:
            curr_text = curr['text'].rstrip(' .…').replace(PLACEHOLDER, '-')
            texts = [curr_text]
            start_time = curr['time'].split(' --> ')[0]
            j = i + 1
            while j < n and (entries[j]['text'].lstrip().startswith('...') or entries[j]['text'].lstrip().startswith('…')):
                next_text = entries[j]['text'].lstrip(' .…').replace(PLACEHOLDER, '-')
                texts.append(next_text)
                j += 1
            end_time = entries[j - 1]['time'].split(' --> ')[1]
            merged_entries.append({
                "time": f"{start_time} --> {end_time}",
                "text": ' '.join(texts),
                "mutually_exclusive": curr['mutually_exclusive']
            })
            i = j
        else:
            entry = {
                "time": curr['time'],
                "text": curr['text'].replace(PLACEHOLDER, '-'),
                "mutually_exclusive": curr['mutually_exclusive']
            }
            merged_entries.append(entry)
            i += 1

    # Assign indices
    for index, e in enumerate(merged_entries, 1):
        e['index'] = index

    return merged_entries


def main():
    desktop = os.path.expanduser("~/Desktop")
    srt_path = os.path.join(desktop, "tt0848228.srt")
    out_path = os.path.join(desktop, "tt0848228_parsed.xlsx")

    print("Choose dash-splitting pattern:")
    print("A: split exactly two dash parts")
    print("B: split any dash occurrences")
    choice = input("Enter pattern [A/B]: ").strip().upper()
    pattern_mode = choice if choice in ('A', 'B') else 'A'

    # allow user to input additional safe words
    extra = input("Enter comma-separated safe terms (e.g. Wall-E): ").strip()
    safe = [w.strip() for w in extra.split(',') if w.strip()]
    entries = parse_srt(srt_path, pattern_mode, safe_words=default_safe_words() + safe)

    df = pd.DataFrame(entries, columns=["index", "time", "text", "mutually_exclusive"])
    df.to_excel(out_path, index=False, sheet_name="Subtitles")
    print(f"Exported to {out_path}")

if __name__ == '__main__':
    main()
