# SESSION_STATE

圧縮(compact)で会話が要約されても作業を続けられるように、今の状態を短く書いておく。
完了した項目は「完了した作業」に1行で残し、細部は消す(ためこまない)。

## 現在の作業目的
- VBA「UF検査判定」を Python の Web アプリ(Flask + waitress + 標準ライブラリ)へ移す。ライン PC は Python 3.12、Flask・waitress は入っている(同梱しない)。
- 本番ではまだ使わない(仕上がるまで)。ユーザーがライン PC で試し、気づいたことを直していく段階。

## 完了した作業
- PR #63〜#135 まで main に入れた(0.3.25)。0.3.28 作業中(#136 まで main)。GitHub は gh api(REST)で(MCP の github は無くなった)。
- 0.3.2: 最小化して放置→「バックエンドに接続できません」から戻らない件(Edge の同じ相手 6 本の通り道が詰まる)。api.js に時間の上限・abortAll、health.js で約1分で読み込み直し。
- 0.3.3: 測定:公差 80:20/外観は押すだけで複数選択(不良は1つ)/Min/Max が何もしない時に理由を出しタブへ移る/保守 測定機器ID の受信記録で画面が飛ばない/Aインプットを Min/Max 無しでは開けない(Test でも)・上 Auto(情報)/下 Manual(入力)・高さNG で測り直しを促す・「前回」列。
- 0.3.4: 保守「出力の確認」(Aインプット CSV・hostsend / 検査結果 PDF / 検査結果 CSV / 梱包検査ﾃﾞｰﾀ の最後の行。見るだけ。output_check.py)と「アイカスのライン」(伝送用ファイル 表「アイカスラインコード」。既定 = VBA の LinConv。icas_lines.py)。
- 0.3.5: 保守「日報」= all-tools の日報の紙(print_format)を写した nippou_print.py。いまの日報シートと書き出した 集計明細_*.csv を紙で出す(集計の段は出さない)。
- 0.3.6: 日報の開始 = ロット登録の時刻(workers.daily_lot_start。開始が入っている行=Aインプット送信後の次行は触らない)。検査員登録の Daily_Create は見出しだけ(start=False)。golden は Daily 3 行目だけ差(説明済み)。
- 0.3.7: キャスクに不良要因の登録(窓。不良要因印刷_<ライン> の 3 行目「ｷｬｽｸ」)・印刷で不良要因票も開く・ｻｰﾊﾞｰ保存で <Lot>_不良要因 の PDF を手元と工場共有へ(通常検査と同じ)。
- 0.3.8: デスクトップ版(Tauri。src-tauri/・bridge.py は python-web-tools から写して改名。UFKENSA_* の環境変数)。Rust は窓・起動・多重起動・Python 見張りだけ、業務は Python のまま。ブラウザ版は予備で残す。同時起動は launch_guard.hold_app_lock(両方向確認済み)。帳票 HTML に印刷/閉じる帯(report_html.PRINT_BAR)。window.open → desktop.openWindow。CI: .github/workflows/desktop-windows.yml(Windows exe)。docs/09_デスクトップ版.md。#118 で stop.bat がデスクトップ版の窓も止める(Windows CI 通過、成果物 UFKensa-windows)。実機確認待ち: 音・印刷・読み上げ・ドラッグ&ドロップ・受信機。
- 0.3.9: 画面が自動で移る(検査員登録→校正、校正→検査)前に鳴っている音を待つ(sound.waitSounds)。使用パス「Aインプットの CSV」(ainput_csv。空なら 検査履歴\<L>\<L>_Ainput。ainput.ainput_csv_root)。使用パスを 入力/出力(検査で使う)/出力(その他)/道具 と枠で分ける(paths.SECTIONS、設定画面は tbody ごと)。
- 0.3.10: VC の貼る面を大きな札で(view.vc.face = ab/a/b。VC の種類で決まり写真の有無に関係ない)。片面は貼らない面に「貼らない」の空き枠、右の列の枠の色も A=青・B=橙。golden は face の追加だけ。
- 0.3.11: Aインプット 山高さの実測を大きく・いま測った山に緑(data-just)/今回の送信結果を枠で、結果コードの一覧は畳んだ参考に/歪の面ボタンを A=青・B=橙で強く(歪タブも色)/Min/Max・Aインプット・印刷保存を「検査の流れ」の枠に出し操作タブから外す。
- 0.3.12: 使用パス「測定DB(梱包検査ﾃﾞｰﾀ)」(measure_db。空なら 工場共有\【測定DB】梱包\梱包検査ﾃﾞｰﾀ.sqlite3)、無いときは「作りますか」と聞く(measure_db_create)。Min/Max でロットの厚が空・0 のとき TypeMismatch で止まった→厚は 0.000 書式で出す。同じ返事に他の音があれば *_wait の音は鳴らさない(screen_op)。
- 0.3.13: 測定DB を「測定DB のフォルダ」(measure_db、dir、既定 = 工場共有\【測定DB】梱包)+「測定DB のファイル名」(measure_db_name、kind=name、既定 梱包検査ﾃﾞｰﾀ.sqlite3)に分けた(paths.measure_db_file。.sqlite3 で終わる旧設定はそのまま)。
- 0.3.14: 保守 出力の確認のタブ初期化エラー(init を最後に)・使用パスから下のフォルダを選んで見る。
- 0.3.15: 管理者は保存なしで新規検査。
- 0.3.16: lot.read_lot_row(第1パスは必ず第1の名前 first_lot_file。第1の値を保持し空だけ第2で補う。ロット登録・キャスク・全ヵ所で共通)。キャスク: ロット無し/ゼロ校正未は測定値を入れない・受信値はゼロ校正へ回す・大きな札。全ヵ所: ロット無しは入れない。focus_guard.js で文字を選べる。
- 0.3.17: 公差 0 の本当の原因 = 「控え(第2)から読む」(D28)・DBflag のとき第1を見ずに圧縮版だけ読んでいた(ライン PC は第1=Read\\【New】仕掛\\台帳、第2=梱包課共有\\仕掛 で別フォルダ。0.3.16 の「同じフォルダ」説は誤り)。read_lot_row はいつも第1が元。毎回ログ「ロット X の仕掛台帳: 元=…」。起動ログに版。キャスク・全ヵ所も公差 0 の理由を出す。
- 0.3.18(現場の決まり): SIKALOT の行 = オンラインは第1が正・空/無い所だけ第2で補う、オフライン・控え・DBflag は第2が正・空/無い所(公差など)だけ第1で補う。引当・受注は lot_ledger のまま(オンライン第1+第2で足りない引当を足す、オフライン第2だけ)。0.3.15〜17 の「いつも第1が元」はやめた(試験の期待も 0.3.14 に戻した)。実ファイル(SIKALOT.xlsx 由来の第1+受領の圧縮版)で 30 ロット全モード公差 OK。公差 0 は「第1にロットが無い」ときだけ再現(圧縮版にだけあるロット)→ 知らせに理由。
- 0.3.19: キャスク・全ヵ所の表を「Excel の良いところだけ」(sheet_input.js): 入力欄・Back space/この欄を消す ボタンを無くし、選んだセルに直接打つ(打っている文字をセルに重ねる)・Enter 確定・Esc・矢印で移動・Delete で消す(キャスク cask.clear_cell、判定も)・Back space はキャスク=直前の取り消し/全ヵ所=消す。日本語入力の確定 Enter で送らない(外観に文字が入らなかった原因)。キャスク外観(AB)は巾丈測定 OFF でも錠なし、錠の欄は分かる言葉で。読み上げ: ON で「読み上げ オン」・声の名前・読み上げ中を表示。ゼロ校正の許容値は保守 → 寸法のしきい値「キャスクのゼロ校正の許容値」(size_thresholds zero_micro/zero_noguisu/zero_convex。既定 0.01/0.01/0.5。VBA は 0/0/0.5)。固まる件: × の確かめを 10 分待ち→5 秒で「応答なし。終了しますか」(Rust call_within)、bridge は終了・生存確認を別の通り道、30 秒超の要求は全スレッドの呼び出しをログ。
- 0.3.20: 公差 0 再発(H8083P3、知らせ「第1パスの台帳を読めません」)。受領の第1(ff30e6f7)には H8083P3 と製造公差あり = 写しの段で落ちていた。lot_copy: Windows で開いている写しを置き換えられないときは別名に置く(_place)、共有に届かない・写せないときは前に写した姿を使う(_fallback。フォルダに届いて本当に無いときは使わない)、理由を last_error で知らせに添える。paths.readable・datasource.open_ro も共有の is_file を先に見ない。PDF(終了コード 0・0.39 秒): make_pdf は毎回別の --user-data-dir(開いている Edge に仕事を渡して何も作らず終わっていた)・ファイルが現れるまで 3 秒待つ・Edge の標準エラーを知らせる。キャスク・全ヵ所の新規を受け付けない: 途中で抜けた操作の Tag="off" が残っていた → 操作の始めで戻す。ボタン名「キャスク新規検査」。
- 0.3.21: キャスク 外観は押すと窓(appDlg)で入れる/入力必須欄は変えたらすぐセル(Y2・Y3・Z2・Z3・Z4)へ、対角公差も含め作業中保存 JSON の form に残し開くときに戻す(_kept_form)/巾丈測定 ON=濃い緑の札・OFF=灰色、ボタンは「ON にする/OFF にする」/全ヵ所 重量の確認・処理再開 を無くした(キャスクの処理再開の帯も。止まった判定は操作の始めに自動で戻る)。
- 0.3.22: 判定を別窓で大きく(/judge-window?screen=cask|zenkasho、judge_window.html。VBA UFcount と同じ並び 判定板NO・判定位置(黄)・大きな ○×。画面どうしは judge_bus.js = BroadcastChannel+localStorage、サーバへは聞かない。全ヵ所は view.flash_info を足した)。キャスクの表: 巾丈測定 OFF で入れられない欄(td.lock)を濃い灰色の斜線に。
- 0.3.23: 保守「帳票の見本」(print_samples.py): 作業(H/少枚数/スラブ/耳付/N・L・T 薄板)×山数×厚2/4×検入×ラテラル×直角度×フリー反り の 440 通り。本物の作業選択(SampleHooks で見本の DB)で画面を作り、見本の値を入れて本物の print_transfer → HTML。使い捨ての手元DB。画面: 左に欄の並び、右に帳票、全部作って確かめる一覧。API /api/maint/samples/{options,make,all}。
- 0.3.24: 1 連の流れの試験 tests/test_flow_patterns.py(HTTP で カード→ロット→作業→山数・厚2ヵ所・検入→次に測る に従って全部測る→歪 A/B・外観・ラテラル・検入高さ→Min/Max(見えている位置の範囲)→印刷前チェック→印刷・保存→新規。厚板 H・少枚数(高さ 30)・スラブ(Test)・耳付(耳用に保存)・薄板 1〜4 山(LVC)。マイクロは設備の機器で)。見つけた不具合: スラブ両方ゲージで歪の公差が空だと G 側が TypeMismatch(judge.hizumi_judg、Z 側と同じく判定しない)/設備仕様 NG でロットの寸法が入らないまま測ると CDbl('') で止まる(session._receive で理由を出して断る)。
- 0.3.25: 管理者でなく検査員未登録ならキャスク・全ヵ所へ行けない(shell.worker_gate・レールは灰色+理由、URL は /kensa?need=worker へ。cask_session.need_worker)/少枚数のラテラルボー欄は枚数に合わせる(最大 3。checks._lateral_by_sheets。VBA は検査回数で出していた)/帳票の見本: ラテラル有はロットのラテラル公差(lateral_text_tag 有)も入れて帳票に列が出る、直角度有は VBA どおり(欄が開くのは 住精・R115・強制。公差 3.0 は出る)、フリー反り有は huris・歪の値も入れる、画面に歪の行。
- 0.3.26(現場の決まり): 直角度は 品質基準「ラテフリ直角」の 直角度=要(JudgeLotAllocations need_right)に従う。画面 layout.right_need_display(L10+対角のある位置の DiagXKou)、少枚数 checks.small_number_count(need_right)、帳票 snap.right_need → J=直角度・K=ラテラルボー(VBA の R115 決め打ちと U10 の列消しをやめた)。golden は right_need:false の追加だけ(12 か所、説明済み)。
- 0.3.27: 決め打ちの洗い出し。用途 R115 の決め打ちを state.cache.right_need(ラテフリ直角 の 直角度=要)に置換: layout の直角度欄を隠す所・薄板3山の DiagU/DKou、checks 印刷前チェックの直角度(L10 が出ているとき)・少枚数、report_model の列。フリー反りは表どおり(決め打ち無し)。ラテラルの要否・公差(数/別表A 白銅滑川/別表B 日車)も表どおり。残り: quality.dbreturn_item の『該当なし』で 日本車輌・ナメカワ・K.T.N・日本発条 を名前で書いている所(Sumisei.Caption と 検査不要の文言)→ 0.3.28 で解決: quality.lateral_near_miss(表の ラテラルボー=要 の行で、お客様(名前の書いた納入先/取引先。≠除外だけの列は数えない)が当たった行の最初に外れた条件 → 「ﾗﾃﾗﾙﾎﾞｰ検査不要_<条件>」)。住精用の並びにはしない。
- 0.3.29(PR #138): 保守の全タブ通し試験 tests/test_maint_all.py(21 件。読む→変える→保存→読み直し→悪い値→鍵で断る)。不具合は見つからず。
- 0.3.30: 保守は管理者(auth.can_edit)だけ。shell.admin_gate・ADMIN_ONLY_SCREENS(レールに理由)、maint.py の before_app_request で /maint・/maint/・/api/maint/ を全部止める(画面は /kensa?need=admin へ、API は 403 locked)。
- 0.3.31: 測定表を横向き(位置 S・S1・2・E1・E が行、厚1…判定が列、公差は一番下の行。kensa.js sideways()、色は c-grp--*、範囲の色は th.posh)。1500px 以下は字を詰める。使用パスを保存・既定に戻したら「読み込む」と同じことをして画面も読み込み直す(settings.js reloadAfterChange)。
- 0.3.32(案2+案3): 測定表の上に「次に測る」帯(#nextBar、黄色のセルの位置・項目・公差)、各値の下に公差の中の位置の線(.tbar 緑/黄/赤、表示だけ)、判定の列に大きな札(.jbig OK/NG、許容などの印は大きく)、測定中は左レールを番号だけ(body.rail-slim)。字は #mgridWrap の幅(cqi)で決める。表が 1 つのタブのとき(すべてタブ・低い画面)は行を高さいっぱいに、測定+タブは中身なり。
- 0.3.33: 「次に測る」の言葉をやめて「現在カーソル位置」に(表の上の帯・右の欄。ステップの札は「カーソル: 」)。DT・#L で飛ぶ先は変わるため(現場の声)。
- 0.3.34: 使用パスを関連ごとの枠に(paths.SECTIONS を ①台帳・マスタ ②画面と音 ③印刷・保存で書く ④日報・ログ ⑤道具、親と「空欄なら親の下」の子を同じ枠)。各パスに 見るもの/書くもの と 影響する所(paths.GUIDE、overview の sees/affects、設定画面 .pguide)。
- 0.3.35: キャスク・全ヵ所の表を通常検査と同じ見せ方に(sheet_look.js/.css): 表の上に「現在カーソル位置」帯(板No・項目・公差)、まとまりの色(厚青・巾緑・丈橙・対角紫)、キャスクは公差の行、数の下に公差の中の位置の線、行の最後に OK/NG 札(右端に留める)、字は表の幅で、測定中はレールを番号だけ。並び(板No・位置・回数)とサーバは変えない。キャスクの上の欄は 1 段に詰めて表に高さを回す。全ヵ所はカーソル合わせで画面全体を動かさない。
- 0.3.36: キャスクの右の欄をよく押す順に(判定の札→操作 印刷・ｻｰﾊﾞｰ保存・不良要因・判定を別窓で→転送→読み上げ・受信→下に離して 新規・閉じる)。右の現在カーソル位置は表の上の帯と重なるので隠した。
- 0.3.37: 全ヵ所の右の欄もキャスクと同じ並び(操作 検査印刷・厚の空き欄へ・判定を別窓で→受信→記録→下に離して ｼｰﾄ発行(新規)。左の「シート」枠は無くした。右の現在カーソル位置は隠す)。
- 0.3.38→0.3.39: 0.3.38 の DBflag 前提の直しは取り消し(本ツールに DBflag の切替は無い)。0.3.39(ご指示): オンラインでも第1のフォルダに PLEASE WAIT.txt があればオフラインと同じ読み方(第2が元・足りない公差は第1で補う。paths.lot_mode / updating_minutes、2 秒覚え)。30 分以上古ければ「作り直しが止まっています」、新しければ「作り直しの途中」と知らせる(lot.acc_reflec)。試験 tests/test_please_wait_next.py(7 件)。
- 0.3.43(ご依頼): 第3パス(公差だけの SIKA公差.sqlite3。lot_third.py、設定は paths.KEY_THIRD、空=使わない)。第2の行で公差を第1で補えないとき(第1が無い・壊れ・ロット無し・公差空・製造寸法違い)だけ開き、オーダー番号と製造寸法が同じなら第2に無い列だけ埋めて作成時刻つきで知らせる。板厚・板幅の公差が取れなければ登録を止める(lot.third_check。画面を変える前)。ついでに: 壊れた台帳は写さず「読めない」扱い(lot_copy._broken)、第2で ｵｰﾀﾞｰ板丈 が数の 0 のロットが見つからなかったのを直した(_select_lot の CAST)。tests/test_lot_third.py。
- Claude Code の圧縮対策(この SESSION_STATE.md と .claude/hooks/session_state.py、.claude/settings.json の PreCompact / SessionStart hook)。

## 未完了の作業
- 固まる件の本当の原因はまだ(次に固まったらログの「要求が N 秒たっても終わりません」とスレッドの呼び出しで特定する)。
- ユーザーの返事待ち: Min/Max の開始・終了を選んだ時点で即計算するか(今は VBA どおりボタンを押した時だけ)。
- ライン PC は 0.3.0 のまま動いていた → 0.3.3 へ入れ替えて確かめてもらう(QF空冷時間チェックリストの使用パス欄もそれで出る)。
- 放置で切れる件は、実物の Edge で 1 時間以上の確かめが未(こちらでは応答停止→復帰の再現で確認済み)。

## 重要な仕様・設計上の決定
- 作業の流れ: ブランチ `claude/hopeful-newton-lc006l` で作業 → PR → squash で main へ(聞かずに入れてよい)→ `git fetch -q origin main && git merge -q -s ours origin/main -m "sync main" && git push -q`。
- 版は config/app.json の version。ライン PC で入れ替えを見分けるため、直すたびに上げる。
- 業務の動き・保存/印刷のセル位置は、意図して決めない限り変えない。VBA の文言(MsgBox の原文)は変えない(試験が原文を見ている)。
- golden(tests/golden)は差を説明せずに作り直さない(UFKENSA_GOLDEN_UPDATE=1)。
- 会社の DB・xlsx(アップロードされたもの)は確かめるためだけに使い、コミットしない。個人情報をコミットしない。コミットにモデル名を書かない。
- 返事は日本語・やさしい言葉。全体像はアーティファクトで(ダウンロード方式は使わない)。
- 試験: `timeout 900 python -m pytest -q tests`(約 1443 通過・7〜8 分。背景で回す)、画面の通し `UFKENSA_E2E=1 E2E_SHOTS=<dir> python -m tests.e2e`。試験の時計は env.now() 1 回で 7 秒進む(呼ぶ回数を増やさない)。

## 発生した不具合と解決状況
- 放置後に接続が戻らない → 0.3.2 で対処(実機での長時間確認は未)。
- Aインプットが Min/Max 無しで開けた(Test ラインの素通し)→ 0.3.3 で止めた。

## 変更したファイル
- 直近(0.3.3): app/static/css/kensa.css, app/static/js/views/kensa.js, app/templates/kensa.html, ufkensa/kensa/minmax.py, app/static/js/views/maint.js, app/static/js/views/master_grid.js, ufkensa/kensa/ainput_session.py, app/templates/ainput.html, app/static/js/views/ainput.js, app/static/css/ainput.css, tests/e2e/screens.spec.js, config/app.json
- 0.3.2: app/static/js/api.js, app/static/js/health.js

## 次に実行する作業
- ユーザーの次の指摘を待つ。来たら直す → 関係する試験 → 全件試験(背景)→ 版を上げる → PR・squash → 同期 → 日本語で報告。
- 0.3.44(ご依頼): 少枚数の位置を枚数どおりに(layout._small_positions・view の位置・履歴の SmallNumberCount履歴・帳票の見本)。H は厚4ヵ所だけ。見本の「差」は 0.0。tests/test_small_positions.py。マージは確認待ち。
- 0.3.45(現場の決まり): 厚2/4ヵ所 の選択は N・K・S・F はいつも有り(2HI・6mm超でも。B56 は VBA の実動が正)、T・H は4固定。5山以上は全ヵ所で7回の案内。tests/test_inspection_rules.py。H で6mm以下(薄板ボタンしか出ない)の扱いはありえないとの回答(H は 8mm 以上)。
- 0.3.46(ご依頼): 2HI 材は 厚2/4ヵ所 の選択を隠し4か所固定(0.3.45 の 2HI の分を戻した)。6mm超は選べるまま。
- 0.3.47(ご依頼): layout.fit_extras = 直角度は対角の位置だけ・ラテラルは幅丈の位置だけ・スラブ/極厚はどちらも無し。帳票の見本は測らない所を枠ごと消し、スラブ・耳付の✓を出さない。ユーザーの手元は main 0.3.43 で 0.3.44〜47 は PR #151 で main に入れた。
- 説明書(HTML)を検査編・設定編の2ページで作成済み(アーティファクト。リポジトリには無い)。設定画面と docs/08 の古い説明(「オフラインは第2だけ」)と、配布設定の表示の重なりは、直すかをユーザーに確認中。

<!-- AUTO:GIT BEGIN(圧縮の直前に hook が書き直す。手で直さない) -->
### Git の状況(自動 2026-12-25 23:45:49 / 圧縮 auto)
- ブランチ: `claude/hopeful-newton-lc006l`
- 最後のコミット: 0dd9ff7 0.3.44 少枚数の測る位置を枚数どおりにする・H の厚は4か所だけ
- まだコミットしていない変更: なし
<!-- AUTO:GIT END -->
