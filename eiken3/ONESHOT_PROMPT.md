# ワンショットプロンプト（別のPCで同じ英検アプリを用意する）

別のPCで Claude Code を開き、下の枠の中をそのまま貼りつけて送ってください。
アプリはリポジトリにある完成品のファイルをそのまま使うので、まったく同じものになります。

- 必要なもの：Git、Chrome、マイク（Python は作り直すときだけ必要）
- 学習記録はPCごとに別になります（引き継がれません）

---

```text
英検3級 面接トレーナー（eiken3）を、このPCで使えるようにしてください。説明は短く、1手順ずつお願いします。

【用意するもの】
- リポジトリ：https://github.com/platzgod/PLATZAI-
- ブランチ：claude/sleepy-ptolemy-kuvieu
- 作業フォルダ：C:\PLATZAI\01_eiken（Mac・Linux なら ~/PLATZAI/01_eiken）

【手順】
1. 作業フォルダがなければ作る。
   - リポジトリがまだこのPCになければ：
     git clone -b claude/sleepy-ptolemy-kuvieu https://github.com/platzgod/PLATZAI-.git C:\PLATZAI\01_eiken
   - リポジトリがすでにあれば、そこで git fetch origin をしてから
     git worktree add C:\PLATZAI\01_eiken claude/sleepy-ptolemy-kuvieu
     （ほかの作業中のフォルダではブランチを切り替えない）
   - 作業フォルダがすでにあれば、そこで git pull だけする。
2. 次の4つのファイルがあることを確かめる：
   eiken3/index.html、eiken3/app.html、eiken3/build.py、eiken3/SYSTEM.md
   そして git log --oneline -1 -- eiken3 でいまのコミットを教える。
   （2026-12-01 時点は c11315b。これより新しくてもよい）
3. 仕様は eiken3/SYSTEM.md に書いてある。読んで、内容を3行で教える。
4. eiken3/index.html を Chrome で開く（開けなければ、ファイルを Chrome にドラッグするよう案内する）。
   「マイクの使用」を許可するよう案内する。
5. 次の5点を、私が話して1つずつ確認する。1点ずつ手順を出して、私の返事を待つ。
   - 面接委員のセリフが英語の音声で流れるか
   - 話した英語が画面に文字で表示されるか
   - 話し終えて2〜3秒たつと、自動で次に進むか
   - 「Pardon?」と言うと、質問をくり返すか
   - 授業モードで、本番形式2回が12分前後に収まるか

【直すとき】
- 直すのは eiken3/app.html。直したら python3 eiken3/build.py（Windows は py eiken3/build.py）で index.html を作り直す。
- SYSTEM.md の「動作確認の状況」も新しくする。
- ブランチ claude/sleepy-ptolemy-kuvieu にコミットしてプッシュする。ほかのブランチにはプッシュしない。

【リポジトリが取れないとき】
GitHub に入れない場合は、そのことを伝えて止まる。勝手にアプリを一から作り直さない
（作り直すと同じものにならないため）。
```
