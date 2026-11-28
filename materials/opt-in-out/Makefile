# オプトインとオプトアウト　ワークシートと最終課題のビルド
#   make        原稿（build.py の DOC）から .tex / .md / .docx を書き出し、PDF を組む
#   make gen    .tex / .md / .docx の書き出しだけ（python-docx は uv が一時的に用意する）
#   make pdf    PDF だけ
#   make clean  中間ファイルを消す
NAME     := opt-in-out-worksheet
LUALATEX := lualatex -interaction=nonstopmode -halt-on-error -file-line-error
BUILD    := build

.PHONY: all gen pdf clean

all: gen pdf

gen:
	uv run -q build.py

pdf: $(NAME).pdf

# フッターの部名を揃えるため2回組む
$(NAME).pdf: $(NAME).tex preamble.tex | $(BUILD)
	$(LUALATEX) -output-directory=$(BUILD) $(NAME).tex >/dev/null
	$(LUALATEX) -output-directory=$(BUILD) $(NAME).tex >/dev/null
	cp $(BUILD)/$(NAME).pdf $@

$(BUILD):
	mkdir -p $@

clean:
	rm -rf $(BUILD)
