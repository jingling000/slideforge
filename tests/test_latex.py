"""LaTeX input: beamer frames, article sections, inline macros and assets."""

import pytest
from pptx import Presentation

from slideforge.builder import build_deck
from slideforge.latex import demo_latex, latex_to_markdown, parse_latex
from slideforge.parser import looks_like_latex, parse_any, parse_markdown
from slideforge.themes import get_theme

BEAMER = r"""
\documentclass[11pt]{beamer}
\title{图学习导论}
\subtitle{从消息传递到应用}
\author{张三 \and 李四}
\date{2026}

\begin{document}

\begin{frame}
  \titlepage
\end{frame}

\section{背景}

\begin{frame}{为什么要 GNN}
  图数据无处不在。
  \begin{itemize}
    \item 节点分类
    \item 链接预测
    \begin{enumerate}
      \item 小规模
      \item 大规模
    \end{enumerate}
  \end{itemize}
\end{frame}

\begin{frame}{消息传递}
  更新规则为
  \begin{equation}
    h_i' = \sum_{j \in \mathcal{N}(i)} W h_j
    \label{eq:mp}
  \end{equation}
  见式~\eqref{eq:mp}。
\end{frame}

\begin{frame}{结果}
  \begin{table}
    \centering
    \caption{Cora 上的准确率}
    \begin{tabular}{lcc}
      \toprule
      模型 & 准确率 & 耗时 \\
      \midrule
      GCN & 81.5 & 12\,ms \\
      GAT & 83.0 & 20\,ms \\
      \bottomrule
    \end{tabular}
  \end{table}
\end{frame}

\end{document}
"""


def test_beamer_structure():
    deck = parse_latex(BEAMER, "talk.tex")
    assert deck["source"] == "latex"
    assert deck["meta"]["title"] == "图学习导论"
    assert deck["meta"]["subtitle"] == "从消息传递到应用"
    assert deck["meta"]["author"] == "张三 · 李四"
    layouts = [s["layout"] for s in deck["slides"]]
    assert layouts == ["cover", "section", "bullets", "bullets", "table"]
    assert deck["slides"][2]["title_text"] == "为什么要 GNN"
    # section name becomes the small eyebrow label on later pages
    assert deck["slides"][2]["section"] == "背景"


def test_nested_list_levels():
    deck = parse_latex(BEAMER, "talk.tex")
    bullets = deck["slides"][2]["blocks"][1]
    assert bullets["type"] == "bullets"
    assert [item["level"] for item in bullets["items"]] == [0, 0, 1, 1]


def test_equation_and_eqref():
    deck = parse_latex(BEAMER, "talk.tex")
    slide = deck["slides"][3]
    assert slide["blocks"][1]["type"] == "math"
    assert "sum" in slide["blocks"][1]["tex"]
    assert deck["warnings"] == []
    # "\eqref" was resolved to the equation number
    assert "式 (1)" in "".join(seg.get("text", "") for seg in slide["blocks"][2]["inlines"])


def test_booktabs_table_and_caption():
    deck = parse_latex(BEAMER, "talk.tex")
    slide = deck["slides"][4]
    assert slide["layout"] == "table"
    table = slide["blocks"][0]
    assert table["type"] == "table"
    assert table["caption"] == "Cora 上的准确率"
    assert len(table["header"]) == 3
    assert len(table["rows"]) == 2
    assert "81.5" in "".join(seg.get("text", "") for seg in table["rows"][0][1])


def test_columns_figure_and_ref(tmp_path):
    (tmp_path / "fig.png").write_bytes(b"")
    tex = r"""
\documentclass{beamer}
\begin{document}
\begin{frame}{两栏}
  \begin{columns}
    \begin{column}{0.48\textwidth}
      左栏文字
    \end{column}
    \begin{column}{0.48\textwidth}
      \begin{itemize}
        \item 右栏要点
      \end{itemize}
    \end{column}
  \end{columns}
\end{frame}
\begin{frame}{图}
  \begin{figure}
    \centering
    \includegraphics[width=0.6\textwidth]{fig.png}
    \caption{收敛曲线}
    \label{fig:curve}
  \end{figure}
  如图~\ref{fig:curve} 所示。
\end{frame}
\end{document}
"""
    deck = parse_latex(tex, str(tmp_path / "x.tex"))
    assert deck["slides"][0]["layout"] == "columns"
    assert any(b["type"] == "column-break" for b in deck["slides"][0]["blocks"])
    image = deck["slides"][1]["blocks"][0]
    assert image["type"] == "image" and image["src"] == "fig.png"
    assert image["caption"] == "收敛曲线"
    text = "".join(seg.get("text", "") for seg in deck["slides"][1]["blocks"][1]["inlines"])
    assert "图 1" in text


def test_article_sections_and_subsections():
    tex = r"""
\documentclass{article}
\title{A Paper}
\author{Alice}
\begin{document}
\maketitle
\begin{abstract}
We study graphs.
\end{abstract}
\section{Introduction}
Graphs are everywhere.
\section{Method}
\subsection{Message passing}
The rule is $h_i' = \sum_j W h_j$.
\subsection{Complexity}
It is linear.
\section{Conclusion}
Done.
\end{document}
"""
    deck = parse_latex(tex, "paper.tex")
    titles = [(s["layout"], s["title_text"]) for s in deck["slides"]]
    assert titles[0] == ("cover", "A Paper")
    assert ("bullets", "Abstract") in titles
    assert ("section", "Method") in titles
    # a subsection page leads with its section
    assert ("bullets", "Method | Message passing") in titles
    method = next(s for s in deck["slides"] if s["title_text"] == "Method | Message passing")
    # no chapter label above the heading — the title says it already
    assert method["kicker"] == ""


def test_article_long_section_is_split():
    paragraphs = "\n\n".join("这是一段用于测试自动分页的正文，长度大约三十个字符。" for _ in range(12))
    tex = "\\documentclass{article}\n\\title{T}\n\\begin{document}\n\\section{Long}\n" + paragraphs + "\n\\end{document}\n"
    deck = parse_latex(tex, "long.tex")
    pages = [s for s in deck["slides"] if s["title_text"] == "Long"]
    assert len(pages) >= 2
    # the section title stays on every page, verbatim, with no "（续）" suffix
    assert all(s["title_text"] == "Long" for s in deck["slides"][1:])


def test_code_listing_language_and_caption():
    tex = r"""
\documentclass{beamer}
\begin{document}
\begin{frame}[fragile]{实现}
\begin{lstlisting}[language=Python, caption=核心循环]
for i in range(3):
    print(i)
\end{lstlisting}
\end{frame}
\end{document}
"""
    deck = parse_latex(tex, "code.tex")
    code = deck["slides"][0]["blocks"][0]
    assert code["type"] == "code"
    assert code["lang"] == "python"
    assert code["caption"] == "核心循环"
    assert "print(i)" in code["code"]


def test_theorem_environment_numbering():
    tex = r"""
\documentclass{beamer}
\begin{document}
\begin{frame}{定理}
\begin{theorem}[收敛]
梯度下降收敛。
\end{theorem}
\begin{theorem}
第二个定理。
\end{theorem}
\end{frame}
\end{document}
"""
    md, warnings = latex_to_markdown(tex)
    assert warnings == []
    assert "**定理 1（收敛）.**" in md
    assert "**定理 2.**" in md


def test_comments_escapes_and_overlays():
    tex = r"""
\documentclass{beamer}
\begin{document}
\begin{frame}{转义}
50\% 的样本，价格 \$5。 % 这行注释会被丢掉
\begin{itemize}
  \item<1-> 一直显示
  \item<2-> \only<2>{第二页}内容
\end{itemize}
\end{frame}
\end{document}
"""
    md, _ = latex_to_markdown(tex)
    assert "50%" in md and "\\$5" in md
    assert "这行注释" not in md
    assert "一直显示" in md and "第二页内容" in md
    assert "<2->" not in md


def test_input_expansion(tmp_path):
    (tmp_path / "sec").mkdir()
    (tmp_path / "sec" / "intro.tex").write_text(
        "\\section{引言}\n\\begin{frame}{来自子文件}\n子文件内容\n\\end{frame}\n", encoding="utf-8"
    )
    (tmp_path / "main.tex").write_text(
        "\\documentclass{beamer}\n\\begin{document}\n\\input{sec/intro}\n\\end{document}\n", encoding="utf-8"
    )
    deck = parse_latex((tmp_path / "main.tex").read_text(encoding="utf-8"), str(tmp_path / "main.tex"))
    assert [s["title_text"] for s in deck["slides"]] == ["引言", "来自子文件"]


def test_missing_figure_warns_but_keeps_going():
    tex = r"""
\documentclass{beamer}
\begin{document}
\begin{frame}{图}
\includegraphics[width=0.5\textwidth]{assets/missing.pdf}
\end{frame}
\end{document}
"""
    deck = parse_latex(tex, "x.tex")
    assert deck["slides"]
    assert any("PDF" in w for w in deck["warnings"])


def test_unknown_environment_is_unwrapped():
    tex = r"""
\documentclass{beamer}
\begin{document}
\begin{frame}{未知}
\begin{weirdbox}
仍然要保留的文字
\end{weirdbox}
\end{frame}
\end{document}
"""
    deck = parse_latex(tex, "x.tex")
    assert "仍然要保留的文字" in "".join(
        seg.get("text", "") for b in deck["slides"][0]["blocks"] for seg in b.get("inlines", [])
    )
    assert any("weirdbox" in w for w in deck["warnings"])


def test_latex_detected_from_content():
    assert looks_like_latex("\\documentclass{beamer}\n")
    assert not looks_like_latex("# 标题\n\n普通段落")
    deck = parse_any("\\documentclass{beamer}\\title{T}\\begin{document}\\begin{frame}{A}x\\end{frame}\\end{document}", "deck.md")
    assert deck["source"] == "latex"


def test_empty_latex_raises():
    from slideforge.parser import ParseError

    with pytest.raises(ParseError):
        parse_latex("\\documentclass{beamer}\n\\begin{document}\n\\end{document}\n", "empty.tex")


def test_demo_latex_builds(tmp_path):
    deck = parse_latex(demo_latex(), "demo.tex")
    assert len(deck["slides"]) >= 6
    assert deck["meta"]["title"]
    prs, _ = build_deck(deck, get_theme("thesis"))
    out = tmp_path / "demo.pptx"
    prs.save(str(out))
    assert len(Presentation(str(out)).slides) == len(deck["slides"])


def test_markdown_untouched_by_latex_branch():
    deck = parse_markdown("# 标题\n\n正文 $x^2$\n")
    assert deck["source"] == "markdown"


def test_complex_tabular_spec_and_row_spacing():
    tex = r"""
\documentclass{article}
\section{宽表}
\begin{table}
\caption{宽表}
\begin{tabularx}{\textwidth}{>{\bfseries}l p{3cm} c}
\toprule
模型 & 说明 & 分数 \\
\midrule
GCN & 图卷积 & 81.5 \\[2pt]
GAT & 注意力 & 83.0 \\
\bottomrule
\end{tabularx}
\end{table}
"""
    deck = parse_latex(tex, "wide.tex")
    table = deck["slides"][0]["blocks"][0]
    assert len(table["header"]) == 3
    assert len(table["rows"]) == 2
    first_cell = "".join(seg.get("text", "") for seg in table["rows"][1][0])
    assert first_cell == "GAT"
