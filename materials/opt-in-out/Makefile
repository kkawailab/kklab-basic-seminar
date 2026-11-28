# オプトインとオプトアウト　ワークシートと最終課題のビルド
#   make        原稿（build.py の DOC と ANSWERS）から .tex / .md / .docx を書き出し、PDF を組む
#               記入用（opt-in-out-worksheet.*）と、模範解答・記入例版（opt-in-out-worksheet-answers.*、教員用）の両方
#   make gen    .tex / .md / .docx の書き出しだけ（python-docx は uv が一時的に用意する）
#   make pdf    PDF だけ（両方の版）
#   make clean  中間ファイルを消す
NAME     := opt-in-out-worksheet
LUALATEX := lualatex -interaction=nonstopmode -halt-on-error -file-line-error
BUILD    := build

.PHONY: all gen pdf clean

all: gen pdf

gen:
	uv run -q build.py

pdf: $(NAME).pdf $(NAME)-answers.pdf

# フッターの部名と、横並びの記入欄の高さを揃えるため2回組む
%.pdf: %.tex preamble.tex | $(BUILD)
	$(LUALATEX) -output-directory=$(BUILD) $< >/dev/null
	$(LUALATEX) -output-directory=$(BUILD) $< >/dev/null
	cp $(BUILD)/$@ $@

$(BUILD):
	mkdir -p $@

clean:
	rm -rf $(BUILD)
