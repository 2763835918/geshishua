"""单元测试：formatter/word_com_engine.py 中的 LaTeX 正则与货币过滤纯函数。"""

from __future__ import annotations

from formatter.word_com_engine import RE_TEX_SPAN, _looks_like_currency


def test_re_tex_span_matches_inline_display_and_bracket():
    # Arrange
    text = r"行内 $E=mc^2$，双美元 $$a+b=c$$，方括号 \[x^2+y^2=1\] 结束。"

    # Act
    matches = [m.group(0) for m in RE_TEX_SPAN.finditer(text)]

    # Assert
    assert matches == ["$E=mc^2$", "$$a+b=c$$", r"\[x^2+y^2=1\]"]


def test_looks_like_currency_filters_prices():
    # Arrange & Act & Assert
    assert _looks_like_currency("100") is True
    assert _looks_like_currency("1,250.50") is True
    assert _looks_like_currency(" 99.9 ") is True

    assert _looks_like_currency("E=mc^2") is False
    assert _looks_like_currency("x_1 + x_2") is False
    assert _looks_like_currency(r"\alpha") is False


def test_spaced_dollar_signs_not_matched_as_inline_tex():
    # Arrange
    text = "The budget is $ 50 for A and $ 100 for B."

    # Act
    matches = [m.group(0) for m in RE_TEX_SPAN.finditer(text)]

    # Assert
    assert matches == []


def test_multiple_inline_equations_in_same_paragraph():
    # Arrange
    text = r"设 $\alpha > 0$ 且 $\beta = \frac{1}{2}$，则 $\alpha + \beta > 0$。"

    # Act
    matches = [m.group(0) for m in RE_TEX_SPAN.finditer(text)]

    # Assert
    assert len(matches) == 3
    assert matches[0] == r"$\alpha > 0$"
    assert matches[1] == r"$\beta = \frac{1}{2}$"
    assert matches[2] == r"$\alpha + \beta > 0$"


def test_single_dollar_currency_does_not_pair_with_later_formula():
    # Arrange
    text = "成本为 $100，能量公式为$E=mc^2$。"

    # Act
    matches = [m.group(0) for m in RE_TEX_SPAN.finditer(text)]

    # Assert
    assert matches == ["$E=mc^2$"]

