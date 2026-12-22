"""Excel文字Lint ルールの参照実装。

src/TextLint.bas の NormalizeText と同じ仕様を Python で実装したもの。
仕様を変えるときは VBA 側・cases.json・このファイルを一緒に更新すること。
"""

from dataclasses import dataclass


@dataclass
class LintConfig:
    fullwidth_to_halfwidth: bool = True   # a. 全角英数字・記号 -> 半角
    halfwidth_kana_to_fullwidth: bool = True  # b. 半角カナ -> 全角カナ
    normalize_spaces: bool = True         # c. スペース整理
    unify_symbols: bool = True            # d. 記号ゆれ統一
    wave_dash_to_fullwidth: bool = True   # d方向: True=U+301C->U+FF5E / False=逆
    remove_invisible: bool = True         # e. 制御文字・ゼロ幅文字除去
    trim_lines: bool = True               # f. 前後の改行・タブ整理


_HALF_KANA = (
    "。「」、・ヲァィゥェォャュョッー"
    "アイウエオカキクケコサシスセソタチツテトナニヌネノ"
    "ハヒフヘホマミムメモヤユヨラリルレロワン"
)  # U+FF61 .. U+FF9D に対応
_DAKUTEN = dict(zip("カキクケコサシスセソタチツテトハヒフヘホウ",
                    "ガギグゲゴザジズゼゾダヂヅデドバビブベボヴ"))
_HANDAKUTEN = dict(zip("ハヒフヘホ", "パピプペポ"))
_DASHES = {"\u2010", "\u2011", "\u2013", "\u2014"}
_INVISIBLE = {"\u200b", "\u200c", "\u200d", "\u2060", "\ufeff"}


def normalize(text: str, config: LintConfig | None = None) -> tuple[str, list[str]]:
    """変換後文字列と、適用されたルール名のリストを返す。"""
    cfg = config or LintConfig()
    applied: list[str] = []

    def mark(name: str) -> None:
        if name not in applied:
            applied.append(name)

    out: list[str] = []
    for ch in text:
        code = ord(ch)

        # e. 制御文字・ゼロ幅文字（改行とタブは f で扱うのでここでは残す）
        if cfg.remove_invisible and (
            ch in _INVISIBLE or code == 0x7F or (code < 0x20 and ch not in "\n\t\r")
        ):
            mark("制御文字・ゼロ幅除去")
            continue

        # d. 記号ゆれ統一（a より先に判定する）
        if cfg.unify_symbols:
            if ch == "\u301c" and cfg.wave_dash_to_fullwidth:
                out.append("\uff5e"); mark("記号統一"); continue
            if ch == "\uff5e" and not cfg.wave_dash_to_fullwidth:
                out.append("\u301c"); mark("記号統一"); continue
            if ch == "\uff5e" and cfg.wave_dash_to_fullwidth:
                out.append(ch); continue  # a で半角化しない
            if ch == "\u2212" or ch in _DASHES:
                out.append("-"); mark("記号統一"); continue
            if ch == "\uffe5":  # ￥ -> ¥
                out.append("\u00a5"); mark("記号統一"); continue

        # b. 半角カナ -> 全角カナ（濁点・半濁点は直前のカナと合成）
        if cfg.halfwidth_kana_to_fullwidth and 0xFF61 <= code <= 0xFF9F:
            if code == 0xFF9E and out and out[-1] in _DAKUTEN:
                out[-1] = _DAKUTEN[out[-1]]
            elif code == 0xFF9F and out and out[-1] in _HANDAKUTEN:
                out[-1] = _HANDAKUTEN[out[-1]]
            elif code in (0xFF9E, 0xFF9F):
                out.append("\u309b" if code == 0xFF9E else "\u309c")
            else:
                out.append(_HALF_KANA[code - 0xFF61])
            mark("半角カナ→全角")
            continue

        # a. 全角英数字・記号 -> 半角（カタカナは対象外）
        if cfg.fullwidth_to_halfwidth and 0xFF01 <= code <= 0xFF5E:
            out.append(chr(code - 0xFEE0)); mark("全角→半角"); continue

        # c. 全角スペース -> 半角スペース
        if cfg.normalize_spaces and ch == "\u3000":
            out.append(" "); mark("スペース整理"); continue

        out.append(ch)

    result = "".join(out)

    # f. タブ整理・前後の改行除去 / c. 行ごとの前後スペース除去と連続スペース圧縮
    if cfg.trim_lines or cfg.normalize_spaces:
        lines = result.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        new_lines = []
        for line in lines:
            new = line
            if cfg.trim_lines:
                new = new.replace("\t", " ")
            if cfg.normalize_spaces:
                while "  " in new:
                    new = new.replace("  ", " ")
                new = new.strip(" ")
            elif cfg.trim_lines:
                new = new.strip(" \t")
            new_lines.append(new)
        if cfg.trim_lines:
            while new_lines and new_lines[0] == "":
                new_lines.pop(0)
            while new_lines and new_lines[-1] == "":
                new_lines.pop()
        joined = "\n".join(new_lines)
        if joined != result:
            mark("スペース整理" if cfg.normalize_spaces else "改行・タブ整理")
        result = joined

    return result, applied
