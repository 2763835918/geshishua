"""单元测试：formatter/omml_to_latex.py OMML XML 到 LaTeX 转换。"""

from __future__ import annotations

from docx.oxml import parse_xml

from formatter.omml_to_latex import omml_to_latex


M_DECL = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'


def _parse_omath(inner_xml: str):
    return parse_xml(f"<m:oMath {M_DECL}>{inner_xml}</m:oMath>")


def test_fraction():
    # Arrange
    el = _parse_omath(
        "<m:f>"
        "<m:num><m:r><m:t>a+b</m:t></m:r></m:num>"
        "<m:den><m:r><m:t>c</m:t></m:r></m:den>"
        "</m:f>"
    )
    # Act & Assert
    assert omml_to_latex(el) == r"\frac{a+b}{c}"


def test_sup_sub_and_subsup():
    # Arrange
    el = _parse_omath(
        "<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>"
        "<m:r><m:t>+</m:t></m:r>"
        "<m:sSub><m:e><m:r><m:t>y</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub>"
        "<m:r><m:t>+</m:t></m:r>"
        "<m:sSubSup><m:e><m:r><m:t>z</m:t></m:r></m:e>"
        "<m:sub><m:r><m:t>k</m:t></m:r></m:sub>"
        "<m:sup><m:r><m:t>n</m:t></m:r></m:sup></m:sSubSup>"
    )
    # Act & Assert
    assert omml_to_latex(el) == "{x}^{2}+{y}_{i}+{z}_{k}^{n}"


def test_radical_sqrt_and_nth_root():
    # Arrange
    sqrt_el = _parse_omath("<m:rad><m:deg/><m:e><m:r><m:t>x+1</m:t></m:r></m:e></m:rad>")
    nth_el = _parse_omath(
        "<m:rad><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e><m:r><m:t>8</m:t></m:r></m:e></m:rad>"
    )
    # Act & Assert
    assert omml_to_latex(sqrt_el) == r"\sqrt{x+1}"
    assert omml_to_latex(nth_el) == r"\sqrt[3]{8}"


def test_nary_sum_and_integral():
    # Arrange
    el = _parse_omath(
        "<m:nary>"
        '<m:naryPr><m:chr m:val="∑"/></m:naryPr>'
        "<m:sub><m:r><m:t>i=1</m:t></m:r></m:sub>"
        "<m:sup><m:r><m:t>n</m:t></m:r></m:sup>"
        "<m:e><m:r><m:t>x</m:t></m:r></m:e>"
        "</m:nary>"
    )
    # Act & Assert
    assert omml_to_latex(el) == r"\sum_{i=1}^{n} x"


def test_delimiters_and_braces_escape():
    # Arrange
    el = _parse_omath(
        "<m:d>"
        '<m:dPr><m:begChr m:val="{"/><m:endChr m:val="}"/></m:dPr>'
        "<m:e><m:r><m:t>a</m:t></m:r></m:e>"
        "<m:e><m:r><m:t>b</m:t></m:r></m:e>"
        "</m:d>"
    )
    # Act & Assert
    assert omml_to_latex(el) == r"\left\{a,b\right\}"


def test_matrix_and_eqarr():
    # Arrange
    mat_el = _parse_omath(
        "<m:m>"
        "<m:mr><m:e><m:r><m:t>1</m:t></m:r></m:e><m:e><m:r><m:t>2</m:t></m:r></m:e></m:mr>"
        "<m:mr><m:e><m:r><m:t>3</m:t></m:r></m:e><m:e><m:r><m:t>4</m:t></m:r></m:e></m:mr>"
        "</m:m>"
    )
    eq_el = _parse_omath(
        "<m:eqArr>"
        "<m:e><m:r><m:t>x=1</m:t></m:r></m:e>"
        "<m:e><m:r><m:t>y=2</m:t></m:r></m:e>"
        "</m:eqArr>"
    )
    # Act & Assert
    assert omml_to_latex(mat_el) == r"\begin{matrix}1 & 2 \\ 3 & 4\end{matrix}"
    assert omml_to_latex(eq_el) == r"\begin{aligned}x=1 \\ y=2\end{aligned}"


def test_accent_and_bar():
    # Arrange
    acc_el = _parse_omath(
        '<m:acc><m:accPr><m:chr m:val="→"/></m:accPr><m:e><m:r><m:t>v</m:t></m:r></m:e></m:acc>'
    )
    bar_el = _parse_omath(
        '<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:bar>'
    )
    # Act & Assert
    assert omml_to_latex(acc_el) == r"\vec{v}"
    assert omml_to_latex(bar_el) == r"\overline{x}"


def test_greek_and_math_symbols():
    # Arrange
    el = _parse_omath("<m:r><m:t>α≤β×∞≠γ</m:t></m:r>")
    # Act
    out = omml_to_latex(el)
    # Assert
    for token in (r"\alpha", r"\le", r"\beta", r"\times", r"\infty", r"\ne", r"\gamma"):
        assert token in out


def test_nested_quadratic_formula():
    # Arrange
    el = _parse_omath(
        "<m:r><m:t>x=</m:t></m:r>"
        "<m:f>"
        "<m:num>"
        "<m:r><m:t>-b±</m:t></m:r>"
        "<m:rad><m:deg/><m:e>"
        "<m:sSup><m:e><m:r><m:t>b</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>"
        "<m:r><m:t>-4ac</m:t></m:r>"
        "</m:e></m:rad>"
        "</m:num>"
        "<m:den><m:r><m:t>2a</m:t></m:r></m:den>"
        "</m:f>"
    )
    # Act
    out = omml_to_latex(el)
    # Assert
    assert out == r"x=\frac{-b\pm \sqrt{{b}^{2}-4ac}}{2a}"
