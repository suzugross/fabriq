# Changelog

本プロジェクトのすべての注目すべき変更はこのファイルに記録されます。

フォーマットは [Keep a Changelog 1.1.0](https://keepachangelog.com/ja/1.1.0/) に基づき、
バージョニングは [Semantic Versioning 2.0.0](https://semver.org/lang/ja/) に従います。

カテゴリの意味:
- **Added**: 新機能
- **Changed**: 既存機能の変更（後方互換）
- **Deprecated**: 将来削除予定の機能
- **Removed**: 削除された機能
- **Fixed**: バグ修正
- **Security**: セキュリティ関連

## [Unreleased]

### Security
- apps/fabriq_operator: **hostlist.csv の Pin（BitLocker の PIN）を、画面に平文で出さないようにした**。Status Monitor の
  「PC Info Comparison」に値が出ていて、モジュールごとの自動の写真（auto_capture）にも写っていた。値の代わりに `(set)` と出す。
  - セッション開始画面のホスト一覧の Pin 列も `(set)` にする。BitLocker の設定に使う値は変わらない。
  - 以前の版で撮った写真には PIN が残る。証跡を渡す前に確かめること。
  - テスト tests/operator/PinMasking.tests.ps1 を追加。

### Changed
- modules/standard/evidence_config (v1.10.0 → v1.11.0 / MINOR): **認証されていない Office が、22 番（Office License）で「licensed」になる
  問題を修正**。`NOTIFICATIONS` がないだけで licensed としていたため、キーがないとき、猶予期間中、OSPP.vbs を読めないときも合格に
  なっていた。`LICENSE STATUS` がすべて `LICENSED` のときだけ licensed とする（サブスクリプション版の判定は変わらない）。
  - 結論の文は、licensed のときは今までと同じ。ほかに `CONCLUSION: VL/buy-once Office, ` に続けて `no product key installed.`、
    `activation required (OSPP status: ...).`、`activation status could not be read.` の 3 つを追加。
  - **動作の変更**: この 3 つのとき、manifest の 22 番は Failed になる（files は空）。収集の失敗には数えないので、モジュールの結果は変わらない。
  - テスト tests/modules/evidence_config/OfficeLicense.tests.ps1 を追加。
- modules/extended/desktop_icon_config (v1.1.0 → v1.2.0 / MINOR): **復元したアイコンの配置が、サインアウトや再起動で元に戻る問題を修正**。
  エクスプローラーは今の配置を覚えていて、サインアウトのときに、復元した値へ上書きしていた。結果は Success だった。
  - **動作の変更**: 復元の最後に、エクスプローラーを強制終了して起動し直す。配置はすぐに反映され、サインアウトは不要になった。
    タスクバーが一瞬消え、開いているフォルダーの窓は閉じる。起動し直せなかったときは Success・Verified=False。
  - 保存と復元の前に .reg の中身を確かめる。途中で切れたファイル、配置の値（IconLayouts）がないファイル、別のキーが
    入ったファイルは、Success ではなく Error にし、何も変更しない。復元の後は、レジストリを読み返して比べる。
  - 最新の控えは、更新日時ではなく、ファイル名の日時で決める。今までの控えもそのまま使える。
  - fabriq のフォルダー名に `[ ]` があると、控えが見つからない問題を修正。
  - テスト tests/modules/desktop_icon_config/BackupRestore.tests.ps1 を追加。
- modules/standard/evidence_config (v1.9.0 → v1.10.0 / MINOR): **実行ユーザーの RSoP データがない PC で、24 番（Group Policy Report）が
  失敗して AutoPilot が止まる問題を修正**。Sysprep のあとの PC で、`gpresult /h` が 0 を返すのにファイルを作らないことがあった。
  このときだけ `gpresult /scope computer /h` で取り直し、コンピュータ側だけを記録する。
  - 24 番は Partial になり、`manifest.json` の reason とサマリに、ユーザー側がないことを書く。失敗には数えない。
  - 終了コードが 0 以外のとき、取り直してもファイルがないときは、これまでどおり Failed。
  - サマリに `Report scope` の行を追加。
  - テスト tests/modules/evidence_config/GroupPolicyReport.tests.ps1 を追加。
- modules/extended/reg_template (v1.2.0 → v1.3.0 / MINOR): **保存と復元の結果を、`reg.exe` の終了コードではなく中身で判定するようにした**。
  `reg.exe` は、読めないサブキーを抜かして保存しても、途中で切れたファイルを読み込んでも 0 を返すため、Success になっていた。
  - 保存では、実際のサブキーの一覧と照合する。抜けがあれば Success・Verified=False とし、抜けたキーを表示する。
  - 復元では、読み込む前にファイルを確認し、壊れたファイルと、別のキーが混ざったファイルは読み込まない。
    読み込んだ後は、もう一度書き出して控えと比べ、結果を Verified に出す。
  - 保存のときに `.reg.sha256` を隣に作る。これのない今までの控えも使える（警告を出す）。
  - 先頭の 80 文字が同じキーや、`\` と `_` だけが違うキーを同時に保存すると、後の保存が前を上書きしていた問題を修正。
  - HKEY_CURRENT_USER は、fabriq を別のアカウントで動かしていても、サインイン中のユーザーのものを保存・復元する。
  - 改行を含む文字列の値が、復元しても戻らない問題を修正（`reg.exe` が黙って読み飛ばしていた）。
  - `HKLM\`、`HKLM:\`、レジストリエディターから写したパス、末尾の `\`、`[ ]` を含むキーに対応。
  - **動作の変更**: 控えのない行は、スキップではなく失敗にする。最新の控えは、更新日時ではなく、ファイル名の日時で決める。
  - テスト tests/modules/reg_template/BackupImport.tests.ps1 を追加。
- modules/standard/process_killer (v1.0.0 → v1.1.0 / MINOR): **終了したことと、すぐに起動し直していないことを確かめるようにした**。
  起動し直したときは Success・Verified=False とし、名前を警告に出す（explorer は Windows が起動し直すので合格）。
  - `powershell` や `conhost` と書くと、fabriq 自身が止まっていた問題を修正。fabriq が使っているものは残す。
  - `xxx.exe` と書いた行、前後に空白がある行、`[ ]` を含む名前が、動いているのに「停止済み」になる問題を修正。
  - 名前が空の行があると、ほかの行も実行されなかった問題を修正。
  - **動作の変更**: 空の名前、`*` や `?` だけの名前、Windows の動作に欠かせないもの（lsass、svchost など）に当たる行は、実行せずに失敗にする。
  - 同梱の `process_list.csv` の文字化けを直した。
  - テスト tests/modules/process_killer/Stop.tests.ps1 を追加。
- modules/standard/bloatware_remove (v1.0.1 → v1.1.0 / MINOR): **終了コードではなく、アプリの登録が消えたかどうかで判定するようにした**。
  Copilot のように、消えたのに 0 以外を返すアプリが Error になっていた。逆に、0 を返して何も消さないものは Success になっていた。
  - 0 を返したのに残っている場合は、最大 30 秒待ってから失敗にする。3010 / 1641 で残っている場合は再起動待ち（Success、Verified=False）。
  - PC 内のどれか 1 つのアプリの登録に壊れた値があると、全体が止まって何も削除できなかった問題を修正。
  - `[ ]` を含むアプリ名やキー名が見つからず、残っているのに「削除済み」になる問題を修正。
  - 同じ名前のアプリが 64bit と 32bit の両方にあるときは、両方を削除する。
  - **動作の変更**: 今のユーザーだけに入ったアプリ（OneDrive など）は、削除せずに警告を出し、Verified=False にする（これまでは「見つからない」で合格）。
  - **動作の変更**: `*` や `?` だけの `MatchPattern` は実行せず、失敗にする。削除方法の登録がないアプリも、スキップではなく失敗にする。
- modules/standard/firewall_rule_config (v1.2.0 → v1.3.0 / MINOR): **復元に失敗したら、復元する前の設定に戻すようにした**。
  直前の設定を保存してから復元し、`netsh` のエラー、ルールの欠け、ルールが 1 つもない場合は、元に戻して Error にする。
  - 保存先にすでに `policy.wfw` があるときは、その下の `<PC名>_<日時>` に保存する。これまでは 2 回目から必ず失敗していた。
  - 相対パスの `DestinationPath` は `backup\` を基準にする。
  - **動作の変更**: `.wfw` だけを渡した復元は、比べるものがないので Verified を空欄にする（これまでは Verified=True）。
  - **動作の変更**: `Mode` が Export / Import 以外の行は、無視せずに失敗と数える。
  - CSV の列と保存の形式は変わらない。1.2.0 以前の保存データも復元できる。
  - テスト tests/modules/firewall_rule_config/ExportImport.tests.ps1 を追加。
- modules/standard/spi_config (v1.2.0 → v1.3.0 / MINOR): **CopyProfile を使った Sysprep のあとの PC でも、視覚効果の 8 項目が
  新規ユーザーに届くようにした**。既定プロファイルに `DefaultApplied` があると、Windows は HKLM の DefaultValue を適用しない。
  これまでは Success・Verified=True なのに届いていなかった。有効な行の項目の `DefaultApplied` を既定プロファイルから削除する。
  - スキップの判定と Post-Apply Verification も、`DefaultApplied` が残っていないことを確かめる。
  - 既定プロファイルのハイブを読み込めない・外せないときは、視覚効果の行を Fail にする。
  - **動作の変更**: 視覚効果の行があるとき、管理者権限なしでは、設定済みの PC でも Verified=False になる。
  - CSV の列は変わらない。テスト tests/modules/spi_config/NewUserDefaults.tests.ps1 にケースを追加。
- modules/standard/acl_config (v1.1.0 → v1.2.0 / MINOR): **終了コードではなく、項目を 1 つずつ照合して成否を決めるようにした**。
  `icacls` は `/C` を付けると、処理できない項目があっても終了コード 0 を返すため、一部だけの保存や復元が Success になっていた。
  - 保存: 全項目がそろったときだけ、前回の控えと入れ替える。これまでは、読めないフォルダを除いた控えで上書きしていた。
  - 復元: Post-Apply Verification に対応。復元した後に保存し直し、控えと比べる。控えにある項目が消えていれば Verified=False。
  - **動作の変更**: 控えのない復元、`Id` とフォルダ名が同じ 2 行、相対パス、ファイルの指定は Error にする。
  - 控えの形式と CSV の列は変わらない。1.1.0 以前の控えも復元できる。
  - テスト tests/modules/acl_config/BackupRestore.tests.ps1 を追加。
- modules/standard/profile_delete (v1.2.1 → v1.3.0 / MINOR): **同じ名前のローカルアカウントのプロファイルを、フォルダ名が
  違っても削除するようにした**。同じ名前のフォルダが先にあると、Windows は `<UserName>.<PC名>` で作る。これまでは残ったまま
  Skipped・Verified=True になっていた。アカウントは SID で照合する。
  - フォルダがなく、Windows の登録だけが残っている場合も削除する（これまでは Skipped・Verified=True）。
  - **動作の変更**: `Public` / `Default` / `Default User` / `All Users`、リンクになっているフォルダは、削除せずに Error にする。
  - 持ち主を確かめられない `<UserName>.<何か>` は残し、警告と結果のメッセージに出す。
  - CSV の列は変わらない。テスト tests/modules/profile_delete/Targets.tests.ps1 を追加。
- modules/standard/partition_config (v1.1.2 → v1.2.0 / MINOR): **すべての行を実行前に点検し、1 行でも問題があれば、何も変えずに
  Error で止めるようにした**。これまでは、作れないと分かる前に C: を縮小したり、作っていないのに Success にしたりしていた。
  - **動作の変更**: `NewDriveLetter` のドライブがすでにあっても、ディスク・ファイルシステム・ラベル・サイズのどれかが CSV と
    違えば、Skipped ではなく Error になる。すべて同じなら、これまでどおり Skipped。
  - **動作の変更**: 新しいパーティションは、縮小対象のドライブと同じディスクに作る。`DiskNumber` は確認用で、違えば警告を出す。
    ディスクの番号は再起動で入れ替わることがあり、別のディスクに作っていた。
  - 容量不足、縮小できる下限、残り 1 GB 未満、CSV の値の誤り、ネットワークドライブが使っている文字も、実行前に止める。
  - 縮小に失敗したらパーティションを作らない。作成に失敗したら、後ろの行も作らない。
  - Post-Apply Verification で、ディスク・ラベル・空き領域の使い残しも見る。
  - CSV の列は変わらない。テスト tests/modules/partition_config/Preflight.tests.ps1 を追加。
- modules/standard/spi_config (v1.1.2 → v1.2.0 / MINOR): **視覚効果の 8 項目を新規ユーザーに反映する方法を、Active Setup から
  HKLM の `Explorer\VisualEffects\<項目名>\DefaultValue` に変更**。Windows は初回サインイン時にこの値を新規ユーザーへ
  書き込むため、サインイン時にスクリプトを動かさなくてよくなった。CSV の書き方は変わらない。
  - 8 項目以外の bool の行（`0x1001` など）は、これまでどおり Active Setup を使う。
  - bool の行があり、Active Setup の対象が 1 件もないときは、旧版が残した登録と `apply_spi.ps1` を削除する。
  - Post-Apply Verification に対応。いまのユーザーの値、HKLM の値、Active Setup の登録を読み返す。
  - **注意**: 8 項目が届くのは、このあと初めてサインインするユーザー。一度サインインしたことのある別のユーザーには届かない。
  - テスト tests/modules/spi_config/NewUserDefaults.tests.ps1 を追加。
- modules/standard/reg_hklm_config (v1.2.1 → v1.2.2 / PATCH): 標準の `reg_hklm_list.csv` に、最小化/最大化アニメーションを
  新規ユーザーで無効にする行（`VisualEffects\AnimateMinMax\DefaultValue`）を追加。`reg_hkcu_config` の MinAnimate の行は
  既定プロファイルにも書くが、初回サインインで上書きされ、新規ユーザーには残らなかった。

### Fixed
- modules/standard/gpo_config (v0.2.1 → v0.2.2 / PATCH): **`DeleteAllValues` が同じキーの `Set` の後ろに書かれると、`Set` した値まで
  消えていた**。Windows は Registry.pol を上から順に処理する。CSV での行の順番が逆のとき、`Set` を適用したあとで
  `DeleteAllValues` を足したときに起きた。User の行では、消えるのに Verified=True になっていた。
  - `DeleteAllValues` を、いつも同じキーの先頭に書く。すでに並びが悪い PC は、流し直すと直る。
  - Post-Apply Verification で、並びも確かめる。
  - テスト tests/modules/gpo_config/PolFile.tests.ps1 にケースを追加。
- modules/standard/gpo_config (v0.2.0 → v0.2.1 / PATCH): **同じキーに `DeleteAllValues` と `Set` の行があると、正しく適用できても
  Verified=False になっていた**（Machine の行だけ）。`Set` で入れた値を消し残りと数えていた。同じキーの `Set` の行にない値が
  残っているときだけ、不一致にする。
  - テスト tests/modules/gpo_config/PolFile.tests.ps1 にケースを追加。
- modules/standard/acl_config (v1.2.1 → v1.2.2 / PATCH): **正しく復元できたのに「バックアップと違う」と失敗になることがある問題**。
  引き継ぎの目印がない古い形のアクセス権を復元すると、Windows が親と同じ許可を引き継ぎとして書き足すことがある。直接の許可と
  まったく同じ内容の引き継ぎは、アクセスの可否を変えないので、比べるときに数えない。1 つでも違えば、これまでどおり失敗にする。
- modules/standard/firewall_rule_config (v1.2.0 → v1.3.0): **壊れた `.wfw` を復元すると、ファイアウォールのルールがすべて消えたまま
  Success になっていた**。`netsh` は壊れたファイルもエラーなしで読み込む。`manifest.txt` の SHA256 と違えば、何も変えずに拒否する。
- modules/standard/firewall_rule_config (v1.2.0 → v1.3.0): `[ ]` を含むパスに保存・復元できない、CSV の見出しが引用符付きだと復元用の
  行が空行で追加される、の 2 点を修正。
- modules/standard/generic_process_runner (v1.3.0 → v1.3.1 / PATCH)、generic_batch_runner (v1.1.1 → v1.1.2 / PATCH)、
  acl_config (v1.2.0 → v1.2.1 / PATCH): **すぐに終わるプログラムの終了コードを読めず、成功したのに失敗と数えることがある
  問題**。`Start-Process` は、ハンドルを読む前に終わったプロセスの終了コードを返せない。`[Diagnostics.Process]::Start` で
  起動するようにした。generic_process_runner で変わるのは `NoNewWindow=1` の行だけ。
  - テスト tests/modules/generic_batch_runner/BatchLaunch.tests.ps1、tests/modules/acl_config/BackupRestore.tests.ps1 に、
    プロセスが早く終わる場合の確認を追加。
- modules/standard/acl_config (v1.2.0): **フォルダの中にリンクがあると、対象の外にあるリンク先のアクセス権まで復元で
  書き換えていた**のを修正。リンクとリンク先は、保存も復元もしない。
- modules/standard/acl_config (v1.2.0): `D:\SharedData` のようなドライブ直下のフォルダを復元できない、`D:\` や末尾が `\` の
  パスを保存できない、`[ ]` を含むパスを「見つからない」とする、の 3 点を修正。
- modules/standard/profile_delete (v1.2.1 → v1.3.0): `UserName` の `[` `]` がワイルドカードとして働き、`user[1]` と書くと
  `user1` を削除していた。名前は完全一致で比べる。
- modules/standard/profile_delete (v1.2.1 → v1.3.0): プロファイルの一覧を読めないとき、登録のないフォルダとみなして
  削除に進んでいた。何も変えずに Error で止める。
- modules/standard/partition_config (v1.1.2 → v1.2.0): **すでにあるパーティションをフォーマットすることがあった**。ファイル
  システムを読めないドライブを「未フォーマット」とみなしていたが、BitLocker でロック中のドライブも同じに見える。
  フォーマットするのは、その実行で作ったパーティションだけにした。
- modules/standard/spi_config (v1.1.2 → v1.2.0): いまのユーザーの設定がすべて目標どおりだと Skipped で終わり、新規ユーザー向けの
  登録をしていなかった。両方が目標どおりのときだけ Skipped にする。
- modules/standard/spi_config (v1.1.2 → v1.2.0): Guide の対応表で `0x0060` / `0x0067` / `0x006B` / `0x0011` の ValueMode が誤っていた
  （正しくは uiParam）。最初の 3 つは表のとおりに書くと、API が成功を返すのに別の値になる。
- modules/standard/spi_config (v1.1.2 → v1.2.0): Startup Batch（既定で無効）が、pvParam の行で値ではなくメモリの番地を渡していた。

## [3.9.0] - 2026-12-27

### Added
- kernel/common.ps1, kernel/main.ps1, apps/fabriq_operator, profiles (kernel 3.8.0 → 3.9.0 / MINOR): **プロファイルの行を、
  選んだ PC によって動かし分ける任意の列 `HostGroup` を追加**。`hostlist.csv` の `HostGroup` に PC が持つ名前を `;` 区切りで
  書き、プロファイルの行の `HostGroup` に名前を 1 つ書くと、その名前を持つ PC だけで動く。空の行は全台で動く。
  - 列のない今までの CSV は、動きが変わらない。
  - 対象でない行は Skipped と記録し、FlexProfile では選べない。HTML チェックリストでは `N/A` とし、件数と判定に入れない。
    実行結果が残っている行は、対象でなくなってもその結果を出す（失敗が N/A に隠れない）。
  - 次の場合は始める前に止める: `hostlist.csv` に列がない、1 行に名前が 2 つ以上ある、`__AUTO_to_<User>__` 以外の
    特殊マーカーの行に名前がある。3.8.0 以前のカーネルが書いた再開の記録から続けるときも止め、記録は消さない。
    選んだ PC に `HostGroup` 列がなくて再開を止めたときは、起動し直しても進まないので、New Session で PC を
    選び直して初めから流すよう案内する。
  - 環境変数 `SELECTED_HOST_GROUP` を追加。PC を選ぶ画面にも、列があるときだけ `HostGroup` を出す。
  - **注意**: 3.8.0 以前のカーネルはこの列を無視し、全行を全台で動かす。
  - テスト tests/kernel/HostGroup.tests.ps1 を追加。
- modules/standard/generic_process_runner (v1.2.2 → v1.3.0 / MINOR): **`process_list.csv` に任意の列 `Required` を追加**。
  `1` の行は、EXE が見つからない（`ExecutablePath` が空欄の場合を含む）ときに Skipped ではなく失敗に数える。これまでは、
  ほかの行が成功していると全体が Success になり、抜けたことが結果から分からなかった。
  - 列がない・空欄・`0` は従来どおり Skipped。それ以外の値は警告を出して `1` と同じ扱いにする。
  - 後ろのモジュールを確実に止めるには `__GATE__` を置く（`ErrorMode=skip` と、`retry` を使い切った場合は次へ進む）。
  - テスト tests/modules/generic_process_runner/RequiredRows.tests.ps1 を追加。

### Changed
- kernel/common.ps1: **HTML チェックリストの説明文を、`ScriptPath` ではなく `Order` で引くようにした**。同じモジュールを
  2 行に分けると、両方に後の行の `Description` が出ていた。`ScriptPath` を `/` 区切りで書いたプロファイルでは説明文が
  出ていなかったが、これも出るようになる。
- modules/standard/printer_driver_config (v1.4.0 → v1.5.0 / MINOR): **`printer_config` が、登録済みのプリンターを一覧の内容に
  合わせて直すようにした**。これまでは同じ名前のプリンターがあると、ポートやドライバーが違っていても Skipped
  （Verified=False）で終わり、流し直しても直らなかった。
  - 違う項目だけを変える。プリンターの削除と作り直しはせず、元のポートも残す。実行前の一覧に `[CREATE]` / `[CHANGE]` /
    `[SKIP]` / `[BLOCKED]` と「旧 -> 新」を出す。
  - **動作の変更**: 手で直した設定も、一覧と違えば一覧の値に戻る。USB・WSD の同名プリンターも一覧の IP に向け直す。
  - 直せないときは変更せずに失敗にする: 登録済みのプリンターに指定するドライバーが未インストールまたは空欄、共有プリンターへの
    接続、`IP_<address>` という名前なのに実際のアドレスが違うポート、同じ名前で内容の違う行（先の行を採用）。
    アドレスの違うポートは、これまで新規のプリンターにもそのまま使っていた。
  - 名前は完全一致で探す（`MFP[1F]` のような名前がワイルドカードとして扱われていた）。
  - テスト tests/modules/printer_driver_config/RegisterPrinters.tests.ps1 を追加。
- modules/extended/dpi_config (v1.1.1 → v1.2.0 / MINOR): **次の行は、書き込まずに Error になる**（これまでは成功になることがあった）。
  - `HardwareID` で指定した画面がつながっていない（レジストリにキーが残っていても書かない。つなぐ前に書いておく
    使い方はできなくなる）。
  - いまの解像度で使えない拡大率。**解像度を変えるモジュールは、拡大率より先に置くこと**。
  - 複製表示の画面と、AutoPilot・FlexProfile の [Run This] で `HardwareID` か `ScalePercent` が空欄の行。

### Fixed
- modules/standard/system_finalize (v1.0.1 → v1.0.2 / PATCH): **キャッシュの削除中に Windows がファイルを先に消すと、
  失敗と数えて Partial になることがある問題**。1 ファイルずつ消し、消せずに残ったファイルだけを警告にする。
  - テスト tests/modules/system_finalize/CacheRemoval.tests.ps1 を追加。
- modules/standard/printer_driver_config (v1.5.0 → v1.5.1 / PATCH): **`pnputil` が 3010（登録済み・再起動が必要）を返すと、
  `printer_driver_install` が失敗と数え、ドライバーの登録に進まない問題**。成功として続け、再起動が必要だと警告する。
  - テスト tests/modules/printer_driver_config/DriverInstallVerify.tests.ps1 に終了コードごとの確認を追加。
- modules/standard/printer_driver_config (v1.5.0 に含む): **`printer_driver_install` で INF にないドライバー名が失敗しても、
  Verified=True になる問題**。検証の対象が INF に一致した名前だけだった。指定した全部の名前を読み返すようにした。
  - テスト tests/modules/printer_driver_config/DriverInstallVerify.tests.ps1 を追加。
- modules/extended/dpi_config (v1.1.1 → v1.2.0 / MINOR): **`AUTO` が無人の実行で入力を待って止まる問題**。
  `PerMonitorSettings` が空の PC で、過去の画面のキーが `GraphicsDrivers\Configuration` に残っていると、対話選択に
  落ちていた。つながっている主画面の ID を Windows に問い合わせ、その画面のキーを使う。決められないときは、
  AutoPilot と [Run This] では待たずに Error、手動の実行では対話選択にする。
- modules/extended/dpi_config: **推奨の拡大率が分からない画面を 150% とみなし、違う値を書いて Success・Verified=True に
  する問題**。推奨 100% の画面で 125% を指定すると 100% になった。推奨値はつながっている画面から取り、取れなければ
  書かない。適用後は画面を調べ直し、書いた値が CSV の拡大率になることを確かめる。前の版が書いた違う値は、流し直すと直る。
  - 画面の ID の取得には、Microsoft が公開していない取得専用の API を使う。使えない PC では書かずに Error になる。
  - REQUIRES_KERNEL 2.0.0 → 3.1.0（`$global:AutoConfirmMode`）。
  - テスト tests/modules/dpi_config/DisplayTarget.tests.ps1、StructLayout.tests.ps1 を追加。
- modules/standard/dpi_api_config (v1.1.0 → v1.1.1 / PATCH): 画面の情報を受け取る構造体が 8 バイト小さく、2 枚目以降の
  画面を正しく読めない問題を修正。`MonitorIndex` の 0 が必ず主画面を指すようにした（これまでは Windows が返す順の先頭）。

## [3.8.0] - 2026-12-25

### Security
- kernel/common.ps1 + modules/standard/sysprep_config (v1.4.0 → v1.5.0 / MINOR): **`__RESTART__` のあと Sysprep で終わる
  プロファイルで、`kernel/json/resume_state.json` がマスターイメージに残る問題**。DPAPI で保護したマスターパスフレーズと
  PIN を含むうえ、同じ PC で fabriq を開くと Sysprep まで自動で流れることがあった。
  - 公開関数 `Clear-FabriqResumeState` を追加（`KERNEL_API.md` §1.10）。
    `sysprep_config` が Sysprep の起動直前に呼び、**消えたと確認できなければ Sysprep を実行せずに Error にする**。
  - Sysprep が失敗しても元に戻さない。エラー画面の Retry と FlexProfile の画面からのやり直しは、これまでどおりできる。
    失敗後に fabriq を閉じると、次は通常の起動になる。
  - **kernel と `sysprep_config` は両方を更新すること**（REQUIRES_KERNEL 3.7.0 → 3.8.0）。カーネルが古いと、何も配置せずに
    Error で止まる。モジュールが古いと、ファイルは残る。
  - **作成済みのイメージには効かない**。そこから展開した PC では、ファイルを手動で削除する。
  - テスト tests/modules/sysprep_config/ResumeStateRemoval.tests.ps1 を追加し、既存の ResumeState と ResultCheck を拡張。
- kernel/common.ps1 + kernel/main.ps1 + modules/standard/autologon_config (v1.2.0 → v1.3.0 / MINOR):
  **プロファイルの完了後も、自動サインインの平文パスワードがレジストリに残る問題**。Windows が `DefaultPassword` を
  消すのはサインインの次の起動のときで、再起動せずに終えると `AutoAdminLogon=1` とともに残っていた。
  - fabriq が、使用済みの設定を次の起動時（再開を含む）と FlexProfile を閉じたときに、未使用も含めて Complete と
    New Session のときに消す。消したあと読み戻し、残っていれば警告する（Complete では実行履歴に Error）。
  - `autologon_config` がパスワードより先に印 `FabriqAutoLogon` を Winlogon キーに書き、印があるときだけ消す。
    `reg_hklm_config` などで常設した自動サインインには触れない。印を書けなければ Error で中止する。
  - **動作の変更**: プロファイルの最後に `__AUTO_to_<User>__` を置き、Complete 後の再起動でサインインさせる
    使い方はできなくなる。
  - kernel と `autologon_config` は両方を更新すること（片方だけでは消えない）。公開 API への影響は `KERNEL_API.md`
    §4.2。REQUIRES_KERNEL は不変。
  - テスト tests/kernel/AutoLogonCleanup.tests.ps1、tests/modules/autologon_config/CleanupMarker.tests.ps1 を追加。
- kernel/main.ps1: Windows Update の `Clear-WindowsUpdateAutoLogon` が、消せなかったときも「cleared」と表示する問題を修正。
  上と同じ処理を使い、読み戻しで確かめる。
- modules/extended/history_destroyer (v1.5.0 → v1.5.1 / PATCH): `destroy_list.csv` の `AutoLogon` グループに、印
  `FabriqAutoLogon` を消す行を追加（パスワードが残っているときは印も残す）。

### Fixed
- kernel/main.ps1 + kernel/common.ps1: **FlexProfile で最後に実行する行が `__RESTART__` のとき、再起動後に Complete の
  押し忘れに気づけない問題**。赤い「PENDING FINALIZE」も、Back のときの確認も出なかった。完了待ちの印がメモリにしかなく、
  再起動後に残りの行を実行したときだけ付け直していたため。印を `resume_state.json` に保存し、再開した画面をその値で開く。
  - 再起動後の自動再開を Esc で中止したときと、完了待ちのまま [Restart Now] で再起動したときも、同じ原因で
    消えていたため直した。何も実行していないときと Complete 済みのときは、これまでどおり出ない。
  - 実行は AutoPilot、完了は手動のまま（自動で Complete しない）。Linear の状態ファイルは不変。旧版が書いた状態ファイルは、
    `__RESTART__` によるものなら完了待ちとして開く。公開 API への影響なし（`KERNEL_API.md` §6 の内部実装）。
  - テスト tests/kernel/FlexPendingFinalize.tests.ps1 を追加。
- kernel/main.ps1 + kernel/common.ps1: **FlexProfile で Complete したチェックリストの ELAPSED TIME がいつも `00:00:00` になる問題**。
  Complete が経過時間を渡していなかった。最初に行を実行した時刻から、最後の実行または再起動が終わった時刻までを出す。
  何回かに分けて流しても、再起動をまたいでも、最初から数える。Complete を押すまでの待ち時間は入らない。
  - [Restart Now] が、最初の開始ではなくボタンを押した時刻を `resume_state.json` に保存していたのも直した（項目の追加はない）。
  - メイン画面の Regenerate Checklist も同じ時間を出す（これまでは、普通のプロファイルのあとでも `00:00:00`）。
  - **表示の変更**: 時間が分からないとき（何も実行していない、時計が戻された）は、`00:00:00` ではなく `-` と出す。
  - 約 24.8 日を超えると、テレメトリの `finalize.start` が記録されない問題も直した。公開 API への影響なし。
  - テスト tests/kernel/ProfileElapsedTime.tests.ps1 を追加。
- modules/standard/bitlocker_config (v1.2.0 → v1.3.0 / MINOR): **自動ロック解除が使えない状態でも Success になる問題**。
  `Enable-BitLockerAutoUnlock` の失敗が警告だけで成功に数えられ、鍵が実行したユーザー専用に保存されたとき
  （ほかのユーザーとサインイン前には開かない）も分からなかった。
  - 設定後に読み戻し、有効でない行を失敗に数える。有効でも、鍵が PC 全体に保存されたと確認できなければ
    警告を出して `Verified=False` にする。**後ろに `__GATE__` があるプロファイルは、その行で止まるようになる。**
  - 適用済みのドライブでも設定と確認を行う。再実行で自動ロック解除だけを直せる。
  - ロック中の `AutoUnlock=TRUE` のドライブを、存在しないものとして外さず、失敗に数える。
  - OS ドライブの `AutoUnlock=TRUE` は警告して無視する。CSV の列、暗号化、回復キーの保存、REQUIRES_KERNEL は不変。
  - テスト tests/modules/bitlocker_config/AutoUnlock.tests.ps1 を追加（実際のドライブには触れない）。
- modules/standard/reg_hkcu_config, reg_hklm_config (いずれも v1.2.0 → v1.2.1 / PATCH): **2147483648 以上の REG_DWORD が、
  正しく書けているのに検証で失敗する問題**（Verified=False になり `__GATE__` で止まる）。`Get-ItemProperty` は
  この範囲の値を UInt32 で返すため、比較の `[int]` へのキャストが例外になり、不一致と判定していた。
  読み戻した値も、期待値と同じ変換関数に通してから比べる。
  - 9223372036854775808 以上の REG_QWORD も同じ原因で失敗していたため、あわせて直した。
  - `0xFFFFFFFF` や `-1` と書いた行も検証を通る。適用前の `[Current]` / `[Change]` の表示も正しくなる。
  - 書き込みの処理、CSV の列、REQUIRES_KERNEL は不変。
  - テスト tests/modules/reg_config/NumericValueMatch.tests.ps1 を追加（HKCU の一時キーに書いて読み戻す）。
- modules/standard/generic_batch_runner (v1.1.0 → v1.1.1 / PATCH): **引用符を含む引数（例: `a1 "b 2"`）でバッチが起動しない問題**と、
  **すぐ終わるバッチが成功しても Error になる問題**。
  - cmd.exe が `/c` のあとの最初と最後の引用符を外すため、起動の形を `/s /c ""パス" 引数"` にした。`&` や `^` などを含む
    パスのバッチも起動するようになった。
  - 起動直後にプロセスのハンドルを保持し、待つ前に終わったバッチの終了コードも読めるようにした。それでも読めないときは、
    理由を出して失敗にする。
  - **書き直しが必要な場合**: 以前の問題を避けるために前後に余分な `"` を足した引数（例: `" a1 "b 2""`）は、`a1 "b 2"` に
    書き直す。`"" a1` のような空の引数は、消えずにそのまま渡るようになった。CSV の列は不変。
- modules/standard/generic_process_runner (v1.2.1 → v1.2.2 / PATCH): `NoNewWindow=1` の行で、すぐ終わるプロセスが成功しても
  Error になる問題。上と同じ直し方で、終了コードが読めないときは理由を出して失敗にする。
- modules/standard/app_config (v1.1.1 → v1.1.2 / PATCH): bat のインストーラーが、引用符を含む `SilentArgs` で起動しない問題。
  前後に余分な `"` を足して避けていた場合は、書き直しが必要（generic_batch_runner と同じ）。
- modules/standard/bloatware_remove (v1.0.0 → v1.0.1 / PATCH): アンインストールの文字列に引用符付きの引数があると起動しない問題。
  - テスト tests/modules/generic_batch_runner/BatchLaunch.tests.ps1、tests/modules/app_config/BatInstaller.tests.ps1 を追加。
- modules/standard/sysprep_config (v1.3.1 → v1.4.0 / MINOR): **Sysprep が検証で止まっても Success になる問題**（TM t-0126）。
  終了コードだけで判定していたため、「Windows のインストールを検証できませんでした」の窓で OK を押すと成功と記録されていた。
  終了コードが 0、レジストリの ImageState が期待値（oobe / audit ごと）、今回の実行で書かれた Sysprep_succeeded.tag が
  ある、の 3 つがそろったときだけ Success（`-Verified $true`）とする（最大 10 秒待つ）。ImageState は Sysprep の
  開始直後にも数秒間期待値になる（Windows 11 26H2 で確認）ため、tag を必須にした。
  - それ以外は Error（`-Verified $false`）。終了コード、ImageState、今回の実行で setuperr.log に増えた分から読んだ
    原因のアプリ名をメッセージに出す。成功時にも `BCD:` のエラーが記録されるため、エラー行の有無では判定しない。
  - Mode が oobe / audit 以外なら、何も配置せずに Error にする。CSV の列、ファイルの生成、REQUIRES_KERNEL は不変。
  - テスト tests/modules/sysprep_config/ResultCheck.tests.ps1 を追加（実際の sysprep は起動しない）。
- modules/standard/storeapp_config (v1.0.1 → v1.1.0 / MINOR): **ほかのユーザーに入っているストアアプリが残り、そのあとの
  Sysprep が失敗する問題**（TM t-0127）。確認・削除・検証の対象が、サインイン中のユーザーとプロビジョニング済み
  パッケージだけだったため。対象を PC の全ユーザーに広げた（一覧のアプリは全ユーザーから消える）。
  - バンドルを先に、残った本体をあとに削除する。成否は例外ではなく、削除後にもう一度確認した結果で決める。
  - アプリが残っているユーザーがいるときは、プロビジョニング済みパッケージを消さずに失敗にする
    （それだけを消した状態が Sysprep の失敗の原因になるため）。
  - 確認の失敗を「インストールされていない」と扱わず、失敗にする。検証に失敗しても Success になっていたのも直した。
  - 残ったアプリとユーザーを画面と結果メッセージに出す（例: `Remaining: MSTeams (user1, user2)`）。
  - `storeapp_list.csv` は変更なし。テスト tests/modules/storeapp_config/AllUsersRemoval.tests.ps1 を追加。
- apps/fabriq_operator (session_form.ps1): **Session Setup で、PC 名を全部入力してもホストを選べないことがある問題**。
  `PC-001` と `TKY-PC-001` のように、ある PC 名が別の PC 名の末尾と同じとき、`PC-001` を全部入力しても候補が 2 台の
  ままで開始できなかった。NewPCName が入力と完全に一致する行（大文字小文字は区別しない）がちょうど 1 件なら、
  それを選ぶようにした。
  - 完全一致が 2 件以上（PC 名の重複）のときと、完全一致がないとき（末尾一致、4 文字以上）の動きは変更なし。
  - ほかにも末尾が一致する PC 名があるときは一覧に残し、状態表示にその台数を出す（似た名前の取り違えに気づくため）。
  - テスト tests/operator/SessionHostSelect.tests.ps1 にケースを追加。
- modules/standard/windows_feature_config (v0.2.0 → v0.3.0 / MINOR): **Windows にない機能を無効化しようとすると
  失敗になり、無人の実行が止まる問題**（例: Windows 11 26H2 の MicrosoftWindowsPowerShellV2Root）。
  無効化の対象がないときは Skip に数え、検証にも数えない。全行がそうなら Skipped（`-Verified $null`）になる。
  有効化の対象がないときは、これまでどおり失敗。
  - 「ない」と扱うのは、名前での照会が空で、機能の一覧にもその名前がないときだけ。`Get-WindowsOptionalFeature` は
    名前での照会の失敗も空で返しうるため、一覧で裏付けを取る。状態が分からないときは、無効化でも理由を出して失敗にする。
  - 打ち間違いに気付けるよう、画面と結果メッセージに機能名を出す（例: `(not found, skipped: SMB1Protcol)`）。
  - CSV の列と REQUIRES_KERNEL は不変。テスト tests/modules/windows_feature_config/MissingFeature.tests.ps1 を追加
    （DISM は呼ばない）。

## [3.7.1] - 2026-12-24

### Added
- modules/extended/history_destroyer (v1.4.0 → v1.5.0 / MINOR): **PowerShell（PSReadLine）のコマンド履歴ファイル
  `ConsoleHost_history.txt` を削除対象に追加**（TM t-0116）。`destroy_list.csv` に `PowerShellHistory` グループの
  `DeletePath` 行を 1 行追加したのみで、`history_destroyer.ps1` のロジックは不変（新規制御フロー・新規状態なし）。
  削除対象は `%APPDATA%\Microsoft\Windows\PowerShell\PSReadLine\ConsoleHost_history.txt` の単一ファイルで、
  `Expand-UserEnvironmentVariables` によりログオンユーザーのプロファイルへ解決される。`IfNotFound=Skip` のため
  履歴ファイル不在の端末では Skip（冪等）、破壊的操作ガード `Test-FabriqProtectedPath` を通過する（9 セグメント・
  保護ルート非該当）。`fabriq_ios` が既定の PSReadLine 永続化（SaveIncrementally）で `set <col> <secret>` 等の
  入力行を平文で同ファイルへ残し得る（TM t-0043）ため、納品前クリーンアップでの明示削除を追加した。
  `(Get-PSReadLineOption).HistorySavePath` は fabriq を実行しているユーザーのパスを返し、昇格時に別の管理者
  アカウントで実行しているとログオン中のユーザーの履歴にならないため採用せず、PSReadLine 既定の固定パスを
  明示指定した（`%APPDATA%` はログオン中のユーザーへ展開される）。既定の保存先を改変する運用は想定しない。
- tests: **モジュールデータのパスがオーバーレイの解決関数を通っているかの静的検査**を新設
  (tests/modules/ModuleDataPaths.Static.tests.ps1 + tests/_helpers/module_data_path_scan.ps1、TM t-0114)。
  `modules/` 配下の全 .ps1 とモジュールテンプレートを AST で走査し、`$PSScriptRoot` から組み立てた
  パスが `Resolve-ModuleDataPath` / `Get-ModuleDataFiles` / `Import-ModuleCsv` を通らずに
  `Test-Path` / 列挙 / 書き込み / helper 呼出 / return に渡る箇所を検出する。手作業の棚卸しで 3 度漏れた
  (2026-09-16 汎用ランナー、2026-10-23 gpo_config / feature 系 / evidence_config)ための機械化。
  例外は理由付きの許可リスト(現在は feature 系 2 本の helper のみ。helper 自身が解決していることも検査)。
  過去に漏れていた修正前の実ファイル 10 本すべてで検出できることを確認済み。

### Fixed
- modules/extended/directory_cleaner (v1.1.0 → v1.1.1), modules/extended/display_config (v1.1.0 → v1.1.1),
  modules/extended/dpi_config (v1.1.0 → v1.1.1), modules/standard/file_delete (v1.1.1 → v1.1.2),
  modules/standard/profile_delete (v1.2.0 → v1.2.1), modules/standard/spi_config (v1.1.1 → v1.1.2)、いずれも PATCH,
  apps/bloatware_exporter, profiles/easy_template/easyprofile.ps1: **英語版などの Windows で構文エラーになり動かない問題**
  （TM t-0122）。BOM のないファイルの文字列に `—`（U+2014）があり、コードページ 1252 では最後の 1 バイトが `"` と
  読まれて文字列が途中で切れていた。日本語版（932）では動くが、該当する表示が文字化けしていた。
  8 ファイルに UTF-8 BOM を付けた（コードは 1 文字も変更なし）。CI（英語版）の失敗もこれが原因。
  日本語版の開発機でも検出できるよう、BOM のない全 .ps1 を 1252 と 932 の両方で構文解析するテスト
  tests/dev/ScriptEncoding.Static.tests.ps1 を追加。
- dev/launcher (Fabriq.exe v2.1.0 → v2.1.1, Fabriq_IOS.exe v0.1.0 → v0.1.1、両方とも再ビルド), kernel/main.ps1,
  apps/fabriq_ios (v0.7.2 → v0.7.3 / PATCH): **初めてサインインするユーザーで、再起動のあと fabriq が立ち上がらない問題**
  （TM t-0119）。サインインの直後は conhost.exe が powershell.exe を起動しないまま約 0.1 秒で終わることがあり、
  Launcher は結果を見ずに終わっていたため、1 回きりの RunOnce が無言で失われていた。Launcher は、スクリプトが
  動き始めるまで conhost.exe を 0.5 秒おきにやり直す（合計 30 秒で打ち切り、終了コードをエラー画面に出す）。
  - 動き始めたかは終了コードではなく、スクリプトの先頭から送る合図（環境変数 `FABRIQ_LAUNCH_SIGNAL` が指す
    名前付きイベント）で判断する。conhost.exe は起動に失敗しても 0 を返すことがあるため。合図のあとは、
    スクリプトがすぐ `exit 1` で終わってもやり直さない（二重に起動しない）。
  - テスト用 VM では 7 回のサインインすべてで再開した。conhost.exe の失敗は 2 回目以降のサインインでも起き、
    最長 7.4 秒（12 回）続いたため、打ち切りの 30 秒は短くしない。
  - 合図がなくても 5 秒動いていれば起動したとみなす（古い main.ps1 との組み合わせ、遅い PC）。
  - 共通処理は dev/launcher/ConhostStarter.cs。テスト tests/launcher/ConhostStarter.tests.ps1 を追加。
- modules/standard/robocopy_config (v1.1.2 → v1.1.3 / PATCH): **同じサーバーに違うユーザーの行が続くと、正しいパスワードでも
  ときどき error 64・error 1219 で失敗する問題と、接続できないときに 20 秒以上かかる問題**（TM t-0125）。切断しても
  サーバー側に前のユーザーの接続がしばらく残るため。この 2 つのエラーのときだけ 2 秒おきにやり直す（30 秒または 15 回で
  打ち切り）。間違ったパスワード（1326 など）はやり直さない。接続先を SMB に固定し、断られたあとに WebDAV を
  試さないようにした。テストを ShareAuthentication.tests.ps1 に追加。
- modules/standard/robocopy_config (v1.1.1 → v1.1.2 / PATCH): **コピー元がサインインの必要な共有にあると、サインインする前に
  「Source not found」で失敗する問題**（TM t-0124）。AuthUser / AuthPass があり、コピー元が共有のときだけ、有無の確認を
  サインインのあとに移した。サインイン後にもない場合は、切断してから失敗にする。実行前の一覧でもその共有には触らず、
  `[CHECK AFTER SIGN-IN]` と表示する。ローカルのコピー元と、AuthUser のない行の動作は不変。
- modules/standard/credential_config (v0.1.0 → v0.1.2 / PATCH): **登録できていないのに成功と表示する問題と、`"` や空白を
  含むパスワードを登録できない問題**（TM t-0120）。v0.1.0 は `"` を含む値を誤った値で登録していた。**v0.1.1 は普通の
  パスワードも登録できないため使わないこと**（引数を丸ごと囲むと、cmdkey.exe は何もせずに終了コード 0 を返す）。
  cmdkey.exe をやめ、CredWrite で登録する。1 行ごとに CredRead で読み戻し、確認できた行だけを成功と数える
  （Domain は Windows がパスワードを返さないため、有無とユーザー名まで）。パスワードが引数に出ないので、
  プロセス作成の監査にも残らない。CSV の列、保存の種類、上書きの動作、`-Verified`（`$null`）は不変。
  テスト tests/modules/credential_config/VaultWrite.tests.ps1 を追加（使い捨ての名前で実際に登録し、読み戻して消す）。
- modules/standard/robocopy_config (v1.1.0 → v1.1.1 / PATCH): **AuthUser / AuthPass が正しくても共有の認証に失敗する問題**
  （TM t-0123）。v1.0.1 から net use に標準入力でパスワードを渡していたが、VM の画面から実行しても
  エラー 1326 になっていた。WNetAddConnection2 での接続に変えた。パスワードが引数に出ない点は変わらず、
  `"` や日本語も使える。失敗時の表示は「Connection failed (error 番号)」と Windows の説明になる。失敗した行を
  飛ばす動作、切断、集計は不変。テスト tests/modules/robocopy_config/ShareAuthentication.tests.ps1 を追加。
- modules/extended/log_uploader (v1.1.1 → v1.1.2 / PATCH): **パスワードに `"` があると、変わった値が net.exe に渡り
  認証に失敗する問題**（TM t-0120）。Windows PowerShell 5.1 の引数の渡し方によるもので、空白を含み末尾が `\` の値でも
  起きる。引数を規則どおりに囲んで渡すローカル関数 `ConvertTo-NativeArgument` / `Invoke-NativeQuiet` を追加した。
  net.exe の出力は表示しない。成否の判定（終了コード）は不変。標準入力は閉じて渡すため、入力待ちで止まらない。
  テスト tests/modules/log_uploader/PasswordArgument.tests.ps1 を追加。
- kernel/common.ps1 (`Register-FabriqRunOnce`), modules/standard/restart_config (v1.0.0 → v1.0.1 / PATCH),
  apps/fabriq_ios (v0.7.3、`reload`): **「インターネットから」の印（Mark of the Web）が付いた Fabriq.exe が、再起動のあと
  「開いているファイル - セキュリティの警告」の窓で止まる問題**（TM t-0121、t-0118 の RunOnce 側）。RunOnce に登録する
  前に、既存の公開関数 Remove-ZoneIdentifier で起動する exe の印を外す。外せない場合は Show-Warning を出して登録を
  続ける。戻り値と登録内容、REQUIRES_KERNEL は不変。テストを Register-FabriqRunOnce / reload の既存テストと
  tests/modules/restart_config/MarkOfTheWeb.tests.ps1 に追加。
- modules/standard/app_config (v1.1.0 → v1.1.1 / PATCH), modules/standard/generic_process_runner (v1.2.0 → v1.2.1 / PATCH):
  **ダウンロードした exe が「開いているファイル - セキュリティの警告」の窓で止まる問題**（TM t-0118）。
  ブラウザで入手した zip をエクスプローラーで展開すると Mark of the Web（Zone.Identifier）が付き、
  Start-Process（-NoNewWindow なし）が無人実行でも窓を出して戻らなかった。起動前に既存の公開関数
  Remove-ZoneIdentifier で印を外す（app_config は file/ 全体、generic_process_runner は起動する exe のみ）。
  読み取り専用などで印が残った場合は Show-Warning を出して続行する。成否判定と REQUIRES_KERNEL は不変。
  テスト tests/modules/app_config/MarkOfTheWeb.tests.ps1 を追加。
- modules/standard/printer_driver_config (v1.3.0 → v1.4.0 / MINOR): **機種の節に OS の版が付いた INF
  （`[EPSON.NTamd64.10.0]` 等）からドライバー名を読めず「No INF files found for current architecture」で止まる問題**（TM t-0117）。
  エプソン PX-S505（PXS505_STD_JP_38005_W64、DriverVer 3.80.05.00）の E1WF1CAJ.INF は `[Manufacturer]` が
  `EPSON,NTarm64,NTamd64.5.2,NTamd64.10.0` で、機種の行は `[EPSON.NTamd64.10.0]` にだけあり、`Get-ValidInfFiles`
  の `^\[.*\.NTamd64\]` に一致しなかった。`printer_driver_install.ps1` の機種の節の読み取りを、Windows（setupapi）と
  同じ選び方に変更した（新規ローカル関数 `Get-InfTargetOsInfo` / `ConvertFrom-InfDecoration` /
  `Test-InfDecorationApplies` / `Get-InfModelNames`）。
  - 見出し `[<名前>.<アーキ>]` と `[<名前>.<アーキ>.<Major>.<Minor>.<ProductType>.<SuiteMask>.<Build>]` の両方を読む
    （空欄の欄 `10.0...19041`・16 進 SuiteMask・見出し末尾のコメント可、大文字小文字は区別しない）。アーキは従来どおり
    64 ビット OS で `NTamd64`、32 ビット OS で `NTx86` のみ（`NTarm64` 等は読まない）。
  - 節は**名前ごと**に、OS 以下でいちばん新しい Major.Minor（Build があれば OS 以下、ProductType は OS と一致、
    SuiteMask は OS に含まれること）を 1 つ選ぶ（同じ Major.Minor では Build の大きいもの → ProductType 付き →
    SuiteMask 付きを優先）。合う節がなければ版のない節を使う。選んだ節が空なら 0 件（版のない節へは戻らない）。
    `.Services` 等、版として読めない装飾の節は対象外。
  - OS の版・ProductType・SuiteMask は `Win32_OperatingSystem` を 1 実行につき 1 回読む（失敗時は
    `[Environment]::OSVersion` で代用し、ProductType / SuiteMask 付きの節は「合わない」側に倒す）。
    開始時に `INF target: NTamd64 10.0.<Build> (ProductType: N)` を表示する。
  - **INF の種別（ClassGUID）の確認を追加**（`Test-InfIsPrinterClass`）。`[Version]` がプリンタ以外の種別
    （ClassGUID ≠ `{4D36E979-E325-11CE-BFC1-08002BE10318}`、GUID の記載がなければ `Class` ≠ Printer）を宣言する
    INF は対象外。同じ PX-S505 パッケージに `CopyINF` で同梱される E_WGENEP.INF（Class=USB）は、版付きの節を読む
    ようになったことで Windows 7 相当では「EPSON Printer Utility xxxx」がドライバー候補に出るため。種別を宣言しない
    INF は従来どおり対象とする。
  - 同じパッケージの E2WF1CAJ.INF（同名の機種が `[EPSON.NTamd64.5.2]` にだけある）は、Windows 10/11 では空の 10.0 節が
    選ばれて対象外となり、E1WF1CAJ.INF と二重に候補へ出ない。ARM64 用 E1BF1CAJ.INF は従来どおり対象外。
  - 互換性: 版のない `[〜.NTamd64]` だけの INF（富士フイルム FFLKPJL.inf、キヤノン LIPS 等）は従来と同じ経路で読まれ、
    結果は不変。版のない節と版の付いた節の両方を持つ INF は、名前の一覧が Windows の選ぶ版付きの節のものに変わる。
    `pnputil /add-driver` と `Add-PrinterDriver` は不変。`REQUIRES_KERNEL` 3.7.0 据え置き（新規の公開 API 依存なし）。
  - テスト: `tests/modules/printer_driver_config/InfModelSection.tests.ps1` を新設（37 件。PX-S505 パッケージ 4 INF の
    節構成を再現した合成 INF、UTF-16LE の INF ファイル読み取りを含む）。
- modules/standard/sysprep_config: **Windows 11 26H2 で sysprep 後にキーボードの物理配列が英語配列(101/102)になる**
  事象への対策として、既定の setupcomplete_list.csv に日本語配列の再設定と再起動を追加 (TM t-0115、1.3.0 → 1.3.1)。
  Order 900〜903 で `HKLM\SYSTEM\CurrentControlSet\Services\i8042prt\Parameters` の 4 値
  (`LayerDriver JPN`=kbd106.dll / `OverrideKeyboardIdentifier`=PCAT_106KEY / `OverrideKeyboardType`=7 /
  `OverrideKeyboardSubtype`=2) を書き、Order 999 で `shutdown /r /t 3`。SetupComplete は OOBE の後・初回ログオンの前に
  動くため、デスクトップ到達前に再起動が 1 回入る。応答ファイルの `InputLocale` は入力方式しか決めず、物理配列を
  指定できる `LayeredDriver` は windowsPE パス専用のため、sysprep の流れでは SetupComplete で書くしかない。
  方式は tonebender-controller のイメージプレップで実績のあるもの (同 079b35b、再起動を挟んでデスクトップ到達まで確認済み)。
  CSV データのみの変更でコードは不変。**既定の動作が変わる点に注意**: SetupComplete の最後に再起動が 1 回入る。
  英語配列の機種では該当 5 行の Enabled を 0 にする。配布済みツリーには同じ 5 行のコピーが必要。

## [3.7.0] - 2026-10-23

### Added
- modules/standard/windows_license_config (v1.2.0 → v1.3.0 / MINOR): **PC のファームウェアに記録されている
  OEM プロダクトキーを読み出してインストールするスクリプト `windows_license_oem_install.ps1`
  （メニュー「Install OEM Product Key」）を追加**（TM t-0110）。`SoftwareLicensingService` の
  `OA3xOriginalProductKey` を読み、`InstallProductKey` で投入する。設定ファイルは無く、キーは常に実行した
  PC 自身のもの。マスターイメージの展開などで別のキーが入った PC を、出荷時の OEM ライセンスへ戻す用途。
  別モジュールにはせず、既存の `windows_license_install.ps1` / `windows_license_auth.ps1` /
  `license_key.csv` は変更していない（どちらの Install を使うかは、プロファイルに登録するスクリプトで選ぶ）。
  認証は行わない（従来どおり Activate Windows License）。
- modules/standard/windows_license_config: `windows_license_oem_install.ps1` の結果 — インストール後に
  末尾 5 桁の読み返しが一致すれば Success（Verified=true）、OEM キーが既にインストール済みなら Skipped
  （Verified=true）。**ファームウェアに OEM キーが無い PC（仮想マシン・ボリュームライセンス機・自作機）は
  Error で止まり、`license_key.csv` や手動入力には切り替えない**（OEM キーを入れるつもりの PC に、別のキーが
  入ったまま正常終了するのを防ぐ。`Read-Host` を持たないので、AutoPilot でキーの入力待ちにならない）。
  キーの形式が想定外・インストール失敗・インストール後も別のキーが残る場合も Error。現在のキーが読めない
  ときは「インストール済み」とみなさず、インストールへ進む。インストールに失敗したときは、OEM キーの
  エディション表記（`OA3xOriginalProductKeyDescription`）を併せて表示する（エディション不一致の切り分け用。
  エディションの変更は行わない）。キーは末尾 5 桁以外を伏せて表示し、生のキーはヘルパー関数と
  `InstallProductKey` にしか渡さない。
- modules/standard/windows_license_config: `windows_license_oem_install.ps1` の判定を純関数にして
  `tests/modules/windows_license_config/OemKeyVerdict.tests.ps1`（39 ケース）で固定。仮想マシンには OEM キーが
  無く、Success / Skipped の経路は開発機・CI・検証 VM のどれでも再現できないため。「キーの入力を求めない」
  「CSV を読まない」「生のキーを表示系のコマンドに渡さない」「`Get-MaskedKey` / `Get-LicenseStatusText` が
  `windows_license_install.ps1` と同一」も同じテストで固定した。`test.psd1` を新設（VM で到達できる
  「OEM キー無し → Error」の 1 シナリオのみ。他は対象外と明記）。Guide.txt に 3 本目のスクリプトを追記し、
  Install Product Key の Post-Apply Verification の記述を v1.1.0 の実装に合わせて修正。
  **物理の OEM 機での Success / Skipped の確認は未実施。**
- modules/standard/hostlist_precheck (新規 0.1.0): **hostlist と PC の現在の設定を突き合わせる、読み取り専用の
  検問モジュール**（TM t-0108）。他の業者がホスト名や IP アドレスだけを先に設定した PC を Fabriq で続けて
  キッティングする際に、設定の誤りや hostlist の行の選び間違いを、後続モジュールが動く前に検出する。
  照合した項目がすべて一致すれば Success、1 件でも一致しなければ Error を返す(Partial は返さない)。
  PC には一切書き込まない。
- modules/standard/hostlist_precheck: 照合項目は `precheck_list.csv` の `CheckItem` 列で選ぶ
  (`NewPCName` / `OldPCName` / `EthernetIP` / `EthernetSubnet` / `EthernetGateway` / `EthernetDNS` /
  `WifiIP` / `WifiSubnet` / `WifiGateway` / `WifiDNS`)。有効にした項目は hostlist 側の値が空欄でない限り
  照合し、空欄の項目は照合対象外になる。全項目が対象外なら Skipped。DNS1〜4 は両アダプタ共通の列なので、
  DNS の項目は **hostlist にそのアダプタの IP アドレスがあるときだけ**照合する(`ipaddress_config` が DNS を
  設定する条件と同じ。有線だけを設定する hostlist で、DHCP の Wi-Fi の DNS が不一致になるのを防ぐ)。
  出荷時は Wi-Fi 系と `OldPCName` が無効。未知の `CheckItem` は何も照合せず Error。
- modules/standard/hostlist_precheck: **静的アドレスかどうかは 2 つの根拠のどちらかで確認する** — 保存されている
  設定(レジストリ `Tcpip\Parameters\Interfaces\{GUID}` の `EnableDHCP=0` と `IPAddress`)、または現在の通信状態の
  Manual 由来アドレス(`ipaddress_config` の `Test-IpConfigMatch` と同じ見方)。DHCP で配られたアドレスは
  どちらにも当たらないので、たまたま同じアドレスでも不一致になる。**インターフェース単位の DHCP フラグ
  だけで「静的か DHCP か」を決めてはいけない** — 開発中の版はそうしており(最初は `Get-NetIPInterface`、次に
  レジストリの `EnableDHCP`)、fabriq 自身が静的 IP を設定済みの実機を DHCP と誤判定した(2026-10-07 の実機報告
  2 件を受けて修正。どちらの版で 2 件目が出たかは未確認)。ゲートウェイと静的 DNS は保存されている設定から
  読み、静的 DNS が無いアダプタに限り、いま使われている DNS(`Get-DnsClientServerAddress`)と比べる。値が
  読めない項目とアダプタ不在は Error 側に数える。画面にはアダプタごとに、静的アドレスをどちらの根拠で
  確認したか(`Static IPv4`)と保存設定上の DHCP(`Saved DHCP`、表示のみ)を出す。開発機(リンクアップ・静的
  設定)では両方の根拠が一致することを確認した。**修正後の実機(リンク断を含む)での再確認はまだ**。
- modules/standard/hostlist_precheck: `dev/template` からの逸脱が 2 点ある。実行確認を置かない(`Cancelled` は
  `__GATE__` を通過するため、確認で N を押すと未チェックのまま先へ進めてしまう)。結果は `New-BatchResult`
  ではなく `New-ModuleResult` で返す(一部失敗を Partial にしないため)。`Verified` は照合結果そのもの
  (全一致 `$true` / 不一致あり `$false` / 照合なし `$null`)。プロファイルの先頭に置き、直後に `__GATE__` を
  置く運用を想定する。判定は純関数 `Get-PrecheckItemResult` / `Get-PrecheckOutcome` に切り出し、
  テスト `tests/modules/hostlist_precheck/PrecheckVerdict.tests.ps1` と、`test.psd1` の VM 用シナリオ 5 本を
  追加した。kernel と既存モジュールは変更していない。

### Changed
- dev/template: `REQUIRES_KERNEL` を 3.5.0 → 3.7.0 に更新(CLAUDE.md §F「新規モジュールのテンプレートは
  現行カーネル版」に同期。3.6.x のリリース時に追随漏れになっていた)。
- apps/fabriq_operator (session_form.ps1): **セッション開始時のホスト選択で、既定で選ばれている行を無くし、
  明示的な入力を必須にした**（TM t-0113）。従来は自動検出が無いと一覧の先頭行が選択済みになり（検索の
  たびにも先頭の一致行が選ばれる）、そのまま Start Session を押すと、誰も選んでいないホストでキッティングが
  始まり得た。新しい規則:
  - 自動検出（NewPCName = この PC 名、無ければ `__SELF__` 行）は従来どおり入力なしで確定する。
  - それ以外は「PC name」欄に **NewPCName の末尾**（例: `PC2026010002` なら `0002`）を入力し、候補が
    **ちょうど 1 台**のときだけ確定する。入力は 4 文字以上（4 文字未満はフルネーム一致のときのみ）。0 台・
    2 台以上・4 文字未満では Start Session に進めない。照合は末尾一致だけで、名前の途中（例: 未登録の
    `PC2026010105` を探して打った `0105` が `PC2026010510` の途中に当たる）や管理 ID には当てない。入力が
    あれば自動検出より優先し、入力を消すと自動検出に戻る。Enter でパスフレーズ欄へ移る操作は従来どおり。
  - 行クリックでは選択されない。DataGridView は自分で先頭行を選ぶ（ハンドル生成時・フォーカス時・行の
    再構築時。2026-10-23 実測）ため、確定ホスト以外へのハイライトは毎回打ち消す。Start Session は確定
    ホストが画面上でも選択されているときだけ通す（fail-closed）。
  - 一覧の下に状態（候補数／一致なし＝未登録の可能性／文字数不足）と、確定ホストを大きく表示する（PC の
    ラベルと見比べる用）。
  - 判定は画面を持たない関数 `Find-SessionAutoHost` / `Get-SessionHostCandidates` /
    `Resolve-SessionHostSelection` に切り出し、テスト `tests/operator/SessionHostSelect.tests.ps1` を追加。
    `ENC:` で暗号化された NewPCName は照合できない（パスフレーズ入力前のため。自動検出も同じ制約）—
    その行は選べずに止まる。作業者一覧の先頭行が既定で選ばれる挙動は変更していない。
- modules/standard/local_user_config (1.3.0 → 1.4.0): **`Password` 列が空欄の行を、パスワードなしの
  ユーザーとして作成するようにした**。従来は `ConvertTo-SecureString` が空文字を拒否し、その行だけ
  失敗していた。**これまで失敗していた空欄の行が、更新後は成功してパスワードなしのアカウントになる**
  (パスワードの入力漏れも同じ扱い)。空欄の行は実行前の一覧に `Password: (none)` と表示し、作成する
  ときに `Show-Warning` を 1 行出す。作成は `New-LocalUser -Password <空の SecureString>` で行う。
  `-NoPassword` は実測(2026-10-05、PS 5.1.26100)で「次回ログオン時にパスワード変更を強制」の状態で
  作られ、`-PasswordNeverExpires` も同時に指定できないため使わない。
- modules/standard/local_user_config: 行の判定を純関数 `Get-LocalUserCreatePlan` に切り出した。
  `UserName` が空の行と、行が途中で切れて `Password` の欄そのものが無い行(`Import-Csv` が `$null` を
  返す)は、作成前に理由つきで失敗にする(一覧では `[INVALID]`)。後者を空欄と同一視すると壊れた行が
  パスワードなしのアカウントになるため区別する。この 2 種の行は同名ユーザーが既に居ても失敗になる
  (従来は既存チェックが先で Skip)。
- modules/standard/local_user_config: CSV スキーマ・`preset.csv`・`REQUIRES_KERNEL`(3.7.0)は変更なし。
  `autologon_config` の `__AUTO_to_[HOSTUSER]__` は無改修で、対象がパスワードなしのユーザーなら従来どおり
  Error で止まる。テスト `tests/modules/local_user_config/LocalUserCreatePlan.tests.ps1` と、`test.psd1` の
  VM 用シナリオ `nopassword` を追加。

### Fixed
- kernel/common.ps1 / kernel/main.ps1 / apps/fabriq_operator: **同じセッションで 2 つのプロファイルを
  扱うと、前のプロファイルの実行結果が、別のプロファイルの同じ Order の行に表示される問題**（TM t-0111）。
  プロファイル A の Order 10（ホスト名変更）が Success のあとプロファイル B の FlexProfile を開くと、
  B の Order 10（アプリインストール・未実行）も Success と表示されていた。実行結果を「セッション +
  Order」だけで識別しており、Order はプロファイルごとのローカル番号なのに、どのプロファイルの結果かを
  記録していなかったのが原因。識別キーを「セッション + プロファイル名 + Order」に変更した。
  漏れていたのは次の 5 箇所で、すべてプロファイル一致で束縛した。
  - FlexProfile ダッシュボードの行状態（履歴 CSV の参照と、直前バッチ結果の上書きの 2 経路）
  - **HTML チェックリスト**: B で未実行の行に A の結果が載り、OK として納品物に出ていた
    （Flex で一部だけ実行して [Complete] を押した場合、Linear でゲートに止められた行・中断後の行）
  - ダッシュボードのゲート判定（A の Error が B の行をグレーアウトさせる）
  - kernel の `__GATE__` seed。Order + モジュール名で束縛済みだったが、同じモジュールが同じ Order に
    ある 2 プロファイルでは、別プロファイルの新しい Success が自プロファイルの Error を隠してゲートが開いた
  - FlexProfile の [Log] ボタン（B の行で A のログが開く）
- kernel/common.ps1: 実行履歴 CSV（`execution_history.csv`）の末尾に 14 列目 `Profile` を追加。
  プロファイル外の実行（Modules タブからの単発・複数実行、`[RESTART NOW]`、ログアップロード）は空欄。
  `Add-ExecutionResult` / `Write-ExecutionHistory` に任意引数 `-ProfileName` を追加
  （どちらも KERNEL_API.md §6 の内部関数。モジュールからの呼び出しは無い）。
- kernel/common.ps1: **旧ヘッダの履歴ファイルに追記した行の末尾列が読めなくなる問題を予防**。履歴ファイルは
  作成時のヘッダを持ち続け、`Import-Csv` はヘッダより後ろの値を黙って捨てる。履歴はメディアごと kernel の
  更新をまたぐので、13 列ヘッダのファイルに新しい kernel が追記した行は `Profile` が読めず、どの行にも
  照合されなくなるところだった。ディスク上のヘッダが現行の列リストの先頭部分と一致する場合は、現行の
  列リストで位置読みする（`Read-ExecutionHistoryCsv`）。それ以外のヘッダは従来どおり列名で読む。
  ファイルは書き換えない。
- kernel/common.ps1: HTML チェックリストの MenuName フォールバックを「Order を持たない結果のみ」に限定。
  従来は「Order が一致する結果」も受け入れており、Order 照合をプロファイルで束縛しても、同じモジュール名・
  同じ Order の別プロファイルの結果がここから入り直す形になっていた。
- apps/fabriq_operator: ダッシュボードの行状態の解決を、画面を持たない関数 `Get-FlexModuleStateMap` に
  切り出した（`tests/operator/FlexStateMap.tests.ps1` で固定）。プロファイルで絞ったあとは到達しなく
  なった MenuName フォールバックの分岐を削除。`Get-ModuleTelemetryLog` / `Show-ModuleLogViewer` に
  `-ProfileName` を追加し、テレメトリの `envelope.start.profileName` で照合する。
- 上記の既知の制限: この修正より前の kernel が**同じセッション内で**書いた行（`__RESTART__` をまたぐ途中で
  kernel を差し替えた場合のみ）は `Profile` が空なので、どのプロファイルの行にも照合されない。ダッシュボードは
  Pending、チェックリストは Not Run になり、`__GATE__` はその行の失敗を参照しない。該当した場合は
  ダッシュボードで該当行を実行し直す。
- modules/standard/generic_batch_runner (1.0.0 → 1.1.0) / modules/standard/generic_process_runner
  (1.1.0 → 1.2.0): **汎用ランナー 2 種がプロファイル別データオーバーレイに片肺だった問題**
  (dev/PROFILE_DATA_OVERLAY_PLAN.md §7.2.1)。`batch_list.csv` / `process_list.csv` 自体は
  `Import-ModuleCsv` 経由で PDF 側が採用されるのに、その CSV が指す `BatchPath` / `ExecutablePath`
  の相対パスは `Join-Path $PSScriptRoot` でモジュール本体側に固定されており、**PDF 側に .bat / .exe を
  置いても実行できなかった**。Phase 2 の棚卸しが「固定フォルダ名」だけを対象にしたため CSV 列由来の
  相対パスが漏れていたもの。両モジュールの相対パス解決を `Resolve-ModuleDataPath` 経由に統一
  (`odt_config` の `AssetsFolder` と同型)。`generic_batch_runner` は不在時 `Show-Skip` のため、
  PDF に資材を置いた運用では**プロファイルが何も実行せず完走**する経路になっていた(§8 R1 に該当)。
- modules/standard/generic_batch_runner: 作業ディレクトリを `Resolve-ModuleDataPath -Path $PSScriptRoot`
  (= モジュールデータルート)に変更。「CWD = モジュールルート」というセマンティクスは保ったまま、
  バッチ内の `.\` 相対参照が有効なデータセット側を向く。オーバーレイ不在時は恒等写像で従来と完全同一。
  `generic_process_runner` の `WorkingDirectory` 空欄時の既定も同様。
- modules/standard/generic_batch_runner: `BatchPath` に `%TEMP%` 等の環境変数を書けるようにした
  (`Expand-UserEnvironmentVariables`。`generic_process_runner` には元からあった挙動を揃えたもの)。
- modules/standard/generic_batch_runner / generic_process_runner: パス列が空欄の行が
  `Join-Path` の例外を投げていたのを、`[NOT FOUND]` → `Show-Skip` の既存経路に載せた。存在判定を
  `-PathType Leaf` に厳格化し、ディレクトリを実行対象と誤認しないようにした。パス解決は事前に
  1 回だけ行って `_ResolvedPath` に保持する形に整理し(`script_looper` と同じパターン)、
  プレビュー一覧と実行ループが別々に解決して食い違う余地を無くした。
- modules/standard/gpo_config (0.1.0 → 0.2.0 / MINOR、REQUIRES_KERNEL 3.5.0 → 3.7.0): **プロファイル別
  データオーバーレイに未対応だった**(TM t-0114。オーバーレイの棚卸し後に新設されたため改修対象から漏れていた)。
  `gpo_list*.csv` の列挙が本体フォルダ基準の `Get-ChildItem` だったため、PDF にだけ置いた CSV は**警告なしに
  無視され**、本体にだけある CSV は PDF 側と混ざって適用されていた(計画書 §4.4 の all-or-nothing 違反)。
  列挙を `Get-ModuleDataFiles` に替え、`reg_hklm_config` と同じモジュール単位の all-or-nothing にした。
  適用前の退避(`gpo_config.ps1`)と `gpo_backup.ps1` の出力先も `Resolve-ModuleDataPath -ForWrite` 経由にし、
  他の backup 系と同じく有効なデータセット側に書く(§4.6)。オーバーレイ不在時は恒等写像で従来と同一。
- modules/standard/windows_feature_config (0.1.1 → 0.2.0 / MINOR) / modules/extended/server_feature_config
  (0.1.1 → 0.2.0 / MINOR)(各 REQUIRES_KERNEL 2.0.0 → 3.7.0): CSV の `Source` 列の**相対パスがモジュール
  本体側に固定**されていた問題(TM t-0114。`generic_batch_runner` で直した §7.2.1 と同型)。CSV は PDF から
  読まれるのに、`/payload/dotnetfx35` のような相対指定はモジュール本体の `payload/` を指していた。
  `Resolve-FeatureSourcePath` の相対分岐を `Resolve-ModuleDataPath` 経由にし、フォルダ単位の
  all-or-nothing とフォールバック警告が効くようにした。ドライブ指定・UNC の `Source` は従来どおり。
- modules/standard/evidence_config (1.8.1 → 1.9.0 / MINOR、REQUIRES_KERNEL 2.0.0 → 3.7.0):
  `evidence_list.csv` の存在確認が解決前のパスに対して行われており、**PDF にだけ置いた CSV が警告なしに
  無視されて全セクションが実行されていた**(TM t-0114。計画書 §7.1 で直した Test-Path 前置き 13 箇所と同型の
  14 箇所目)。`Resolve-ModuleDataPath` で解決してから存在確認するように修正。
- apps/local_user_setup / apps/desktop_icon_backup_app: **キッティング中に `fabriq_app_launcher` から
  起動されたとき、PDF を無視して本体側のファイルを読み書きしていた**(TM t-0114)。local_user_setup は
  ウィザードの入力を本体の `local_user_list.csv` に書くため、PDF に同名 CSV があると後続の
  `local_user_config` は PDF 側を読み、**入力内容が反映されなかった**。desktop_icon_backup_app の出力も
  本体側に書かれ、PDF 側の restore からは見えなかった。プロファイル実行中は環境変数
  `FABRIQ_PROFILE_DATA_DIR` が子プロセスに継承されるので、それが設定されているときだけ
  `kernel/common.ps1` を読み込み、local_user_setup は読み解決(PDF 優先・本体は警告付きフォールバック)、
  desktop_icon_backup_app は `-ForWrite`(`desktop_icon_backup.ps1` と同じ規則)でパスを決める。
  単体起動・メニュー起動では kernel を読み込まず、挙動は従来と同一。開発 PC 向けの
  bloatware_exporter / storeapp_editor / winget_gui は Studio と役割が重なるため対象外(csv_editor と同じ扱い)。

### Removed
- kernel/main.ps1 + apps/fabriq_operator (dashboard_form.ps1): **Linear 実行の GUI 導線を撤去**（TM t-0112・
  Linear 廃止の第 1 段）。ダッシュボード Profiles タブの `[Execute Profile]` ボタン、それ専用の AutoPilot
  チェックボックス、main.ps1 の `"ExecuteProfile"` アクションを削除した。プロファイル実行は
  `[Execute (Flex)]` に一本化し、このボタンを旧 `[Execute Profile]` の位置（右端）へ移した（押し慣れた位置を
  押しても FlexProfile ダッシュボードが開くだけで、何も実行されない）。**Linear の再開経路・
  `Invoke-BatchExecution -ExecutionMode` の既定 `'Linear'`・resume_state v1 の保存と読込は残す** — 更新前に
  `__RESTART__` を跨いで中断した Linear 実行（現場に残った v1 の `resume_state.json`）を再開するため。
  Modules タブの一括実行も引き続き `executionMode="Linear"` でテレメトリに出る。**`dashboard_form.ps1` と
  `main.ps1` は同じパッチで配ること**（新しい main.ps1 と古いダッシュボードの組み合わせで旧ボタンを押すと、
  未知のアクションとして fabriq が終了する）。公開 API・Profile CSV スキーマは変更なし。
- modules/standard/generic_batch_runner: `batch_list.csv` の `Encoding` 列。必須列として要求しながら
  コード中で一度も参照していない死に列で、PDF 側で CSV を書き起こす際に「機能しない列を書かないと
  読込エラーになる」罠になっていた。列が残っている既存 CSV はそのまま動く(余剰列は無視される)。

### Added
- modules/standard/autologon_config (1.1.0 → 1.2.0) + kernel/common.ps1: **hostlist に紐づくローカルユーザーへの
  自動ログオン**（TM t-0104）。プロファイルに `__AUTO_to_[HOSTUSER]__` と書くと、`autologon_list.csv` ではなく
  `local_user_config` の `local_user_host_list.csv` から「選択中の PC 用に作られたローカルユーザー」を引いて
  自動ログオンする。PC ごとにユーザーが違う案件でプロファイルを台数分作る必要がなくなり、パスワードの二重管理も
  消える。対象の決定は純関数 `Get-HostAutoLogonTarget` に切り出し、絞り込みは NewPCName → Enabled=1 → Segment →
  任意列 `AutoLogon=1`（同一 PC の候補が複数のときの指名）の順。**曖昧な状態はすべて Error**（PC 未選択 / 候補 0 件 /
  候補複数で指名なし / `AutoLogon=1` が複数 / 同名ユーザーでパスワード不一致 / 空パスワード / ENC: 復号失敗 /
  対象ユーザーが未作成・無効）。`DefaultDomainName` は `"."`（この PC の SAM）を設定する — AD ラボ実測
  （2026-09-16・ドメイン参加済み / ワークグループの両方）で、コンピューター名の焼き込み（改名で壊れる）と
  空値（同名ドメインユーザーで曖昧）の両方を避けられることを確認した。`local_user_host_list.csv` に任意列
  `AutoLogon` を追加（`local_user_config` 1.2.0 → 1.3.0・コードは不変、列が無い旧 CSV もそのまま動く）。
  新規テスト 25 ケース（tests/modules/autologon_config/HostAutoLogonLogic.tests.ps1 の決定表 22 +
  tests/kernel/Resolve-ProfileModules.tests.ps1 の AUTO 行 3）、run_tests 516/516 PASS。
- kernel/common.ps1: **プロファイル別データオーバーレイ Phase 2 / W0(カーネル拡張)**
  (dev/PROFILE_DATA_OVERLAY_PLAN.md §12.1 / TM t-0095)。`Resolve-ModuleDataPath` を**ディレクトリ解決**に
  拡張し(資材フォルダ driver/ certs/ xml/ file/ source/ INF/ prompt/ 等を**フォルダ単位 all-or-nothing** で
  解決 — PDF 側にフォルダがあれば空でも採用し、本体側ファイルでの補完はしない)、モジュールルート自体
  (`<rel>` 空)の写像を追加(ディレクトリとしてのみ照合するため `modules\<tier>\<file>` は従来どおり不変)。
  新公開 API `Get-ModuleDataFiles -Directory -Filter`(§1.2)で複数 CSV の列挙を**モジュール単位
  all-or-nothing** に対応(PDF 側に一致が 1 件以上あればそちらのみ、合成しない)。ディレクトリ対応が効くのは
  「PDF 側にフォルダが存在する」場合だけで、コンテキスト無し・フォルダ無しは Phase 1 と同一の恒等写像。
  内部ヘルパ `Get-FabriqOverlayCandidate` / `Write-FabriqDataResolution` / `Get-FabriqDataOrigin` を新設し
  (§6 に追認記載)、公開 2 関数が同一の写像・表示規則を共有する。
  新規テスト 18 ケース(tests/kernel/ProfileDataOverlay.tests.ps1 の Phase 2 ブロック)、run_tests 455/455 PASS。
- kernel/common.ps1: HTML チェックリストの Meta に **`Data Set`** を追加(オーバーレイ計画書 §4.3 の
  「エビデンスへの採用元記録」)。実行中の PDF 名、無ければ `(module defaults)` を表示。`[cl]` 再生成でも
  出るよう、env が無い場合は `ProfilePath` から導出する。
- modules (10 件・13 箇所): **データオーバーレイ Phase 2 / W1(資材フォルダ)**。資材フォルダの
  `Join-Path $PSScriptRoot "<folder>"` を `Resolve-ModuleDataPath` 経由にし、プロファイル側
  `profiles/<name>/modules/<module>/<folder>/` に資材一式を置けるようにした(**フォルダ単位
  all-or-nothing** — PDF 側にフォルダがあれば空でも採用。「フォルダ不在 → Error」「ファイル不在 →
  NOT FOUND」の既存表示はそのまま PDF 側に対して働くため、部分欠落は従来どおり顕在化する)。
  driver_config 1.2.0 (driver/) / cert_config 1.1.0 (certs/) / odt_config 1.2.0 (assets/ + 行ごとの
  相対 `AssetsFolder` 3 箇所) / default_app_config 1.1.0 (xml/) / app_config 1.1.0 (file/) /
  copyfile_config 1.1.0 (source/) / wallpaper_config 1.3.0 (wallpaper/) / ppkg_config 1.2.0 (file/) /
  manual_kitting_assistant 1.1.0 (prompt/) / pianist 2.1.0 (profiles/)。各 MINOR、`REQUIRES_KERNEL` 3.7.0。
- modules/standard/reg_hklm_config + reg_hkcu_config (各 1.2.0): **データオーバーレイ Phase 2 / W2(列挙系)**。
  `reg_*_list*.csv` の列挙 4 箇所(config / delete × HKLM / HKCU)を `Get-ModuleDataFiles` 経由にし、
  プロファイル側に `reg_*_list*.csv` を 1 つでも置けば**そちらのみ**が使われるようにした
  (モジュール単位 all-or-nothing = 本体側との合成をしない。どの行がどこから来たか操作者が追えるため)。
  一致ゼロ／フォルダ無しは従来どおり本体側を列挙(フォールバック警告)、0 件時の Error 判定も不変。
  `REQUIRES_KERNEL` 3.7.0。
- modules (4 件・8 箇所): **データオーバーレイ Phase 2 / W3(パイプライン族)**。読み書きが同一フォルダで
  閉じる族について、解決後のフォルダを読み書き共用にした(§4.6「書き込みは当面本体側」に対する
  承認済み例外 — 入力だけ PDF・出力だけ本体に分かれると同一族の前後工程が食い違うため)。
  startlayout_config 1.1.0 (json/ xml/ ppkg/ — backup → build → import が PDF 内で閉じる) /
  sysprep_config 1.3.0 (source/) + taskbar_config 1.3.0 (`..\sysprep_config\source` へのクロス書き。
  両者が同一の PDF パスに解決されることを確認済み) / printer_driver_config 1.3.0 (INF/ — アーカイブ
  展開先 `INF\<BaseName>` と §8 封じ込めガードも解決後ルートに追随。`tools\7z.exe` はフレームワーク
  資産のため本体側のまま)。**プロファイル側にフォルダを作れば入出力ともそこに閉じる**運用。
  各 MINOR、`REQUIRES_KERNEL` 3.7.0。
- kernel/common.ps1 + modules (6 対): **データオーバーレイ Phase 3(書き込み系)**
  (計画書 §13)。公開 API に `Resolve-ModuleDataPath -ForWrite` を追加し、backup / export の
  **書き込み先をプロファイルデータフォルダ側**に寄せた。backup → restore の対が PDF 内で閉じ、
  **ある案件の捕捉物が別案件に混ざらない**。`-ForWrite` は存在判定なしで PDF 側パスを返す
  (書く先は一意でフォールバックの概念が無い)が、**ディレクトリは作成しない** — 解決の副作用で
  空フォルダが生えると後続の読み解決が「PDF にフォルダあり」に化けるため(6 本の書き側は全て
  自前でディレクトリを生成済み)。表示は `-> profile (X) [write]` と向きで読みと区別し、dedup キーも
  独立させて同一バッチ内の読み行を潰さない。restore / import 側は通常の読み解決(PDF 優先・
  欠落時は本体側へ Warning 付きフォールバック)。
  acl_config 1.1.0 / reg_template 1.2.0 / firewall_rule_config 1.2.0 / desktop_icon_config 1.1.0 /
  driver_config 1.3.0 / default_app_config 1.2.0(各 MINOR、`REQUIRES_KERNEL` 3.7.0)。
  既存の再帰削除ガード 2 箇所(acl_backup / driver_export)は解決後ベースへの containment 判定の
  ため自動追随し、カーネルのガード変更は不要だった。新規テスト 9 ケース、run_tests 464/464 PASS。
- modules/standard/domain_join 2.1.0 → **2.2.0** (MINOR): **参加先 OU の指定に対応**。
  `domain.csv` に**任意列 `ou`** を追加し、値があれば `Add-Computer -OUPath <DN>` へ渡す
  (未指定・列自体が無い旧 CSV は従来どおりドメイン既定コンテナ = パラメータ自体を渡さない)。
  `-OUPath` は WMI `Win32_ComputerSystem.JoinDomainOrWorkgroup` の `AccountOU` → `NetJoinDomain`
  の `lpMachineAccountOU` に届く。あわせて (1) **DN 形式の事前検証** — フル DN でない/`DC=` 成分が
  無い値は `Add-Computer` を呼ぶ前に Error(CSV で DN をダブルクォートし忘れてカンマで切れた値を
  水際で止める。エスケープ済みカンマ `OU=Sales\,EMEA` は許容 — 実 AD で参加成功を確認済み)、
  **先頭 RDN が `OU=` でない値(`CN=Computers` 等のコンテナ)も同様に事前 Error**
  (参加 API が `Specified path '<dn>' is not an OU` として status `0x2` で必ず失敗することを
  Windows Server 2025 + Windows 11 で実測。ネットワーク往復を払う前に止める)、
  (2) **適用前プレビュー表示**(computer/domain/account/dns/ou、
  パスワードは非表示)、(3) **失敗時の診断ブロック** — 固定チェックリスト(OU の存在 / 作成権限の
  2 経路と `ms-DS-MachineAccountQuota` 枯渇 / 既存アカウントの再利用ブロック KB5020276 / 資格情報と
  DC 到達性)と `C:\Windows\Debug\netsetup.log` の `NetpDoDomainJoin: status: 0x...` を表示。
  **エラー本文の文字列照合は行わない** — `Add-Computer` の例外末尾は Win32 由来で日本語版 Windows
  では日本語化されるため、英語部分文字列マッチは本番で必ず外れる。代わりに言語非依存な
  netsetup.log の status コード(**0x2**/0x8b0/0xaac/0x5/0x525/0x534/0x54b/0x6ba/0x2030)を解釈する
  (`0x2` = OU 不在 / 非 OU。実測で判明した本命コードで、当初予想した `ERROR_DS_*` 系ではない)。
  OU 検証は冪等性チェックの**後**に置き、`ou` にタイプミスがあっても参加済み機は Skip のまま。
  (4) **OU 配置は検証しない**ことを実測で確定し、その理由を Guide に明記。当初は LDAP で
  `distinguishedName` を読み返す Post-Apply Verification を実装したが、実 AD で測ったところ
  **参加 API 自身が OU を検証しており、食い違えば必ず失敗する**ことが判明したため撤去した
  (`NetpGetComputerObjectDn` が要求 DN と実在 DN を突き合わせる。DN 長で先に比較し、長さが
  一致する場合は文字列で比較 — 同長 OU を作って**両経路とも実測**。不一致は status `0x8b0`)。
  「参加成功なのに別 OU に居る」という結末が存在しないため、読み返しても答えは常に「一致」に
  なる。**落ちない検証は検証ではない**ので、そのために LDAP 依存を増やさない判断。
  成功時は `[INFO] Requested OU: ...(enforced by the join API, not re-read here)` と情報表示。
  (5) **失敗時診断の強化** — 上記の裏返しで、OU に関する問題は必ず「参加の失敗」として現れる
  ため、投資先を検証から診断へ移した。`0x8b0` は Windows のメッセージが「アカウントは既に
  存在します」としか言わず**真因 (OU 不一致) も対処も分からない**ので、`ou` 指定時は
  「要求 OU と実在 OU が違う」ことと対処 3 通り (旧オブジェクト削除 / `ou` を実在 OU に合わせる /
  `ou` を空欄にする) を明示する。あわせて再キッティングのチェックリストに**関門 0 = OU 一致**を追加
  (従来の KB5020276 ポリシー・ACL の 2 関門より手前で弾かれる)。
  (6) **保留中の改名を検出して改名後の名前で参加**(`-Options AccountCreate,JoinWithNewName`)。
  `hostname_config` の `Rename-Computer` は再起動まで保留されるため、間に `__RESTART__` を挟まない
  プロファイルでは AD に**旧名**でオブジェクトが作られ、再起動後にマシン名とアカウント名が食い違って
  納品前から信頼関係が壊れる。`ComputerName` と `ActiveComputerName` の差で検出し、差があるときだけ
  自動適用する(`__RESTART__` を正しく挟んだ既存プロファイルはこの分岐に入らない = 後方互換)。
  `-Options` は**既定値 `AccountCreate` を置換する**ため両フラグをセットで渡す必要がある(実測)。
  確認ダイアログは追加していない(既存の操作フロー・AutoPilot 分岐は不変)。`REQUIRES_KERNEL` 据置。
  新規テスト 8 ケース(tests/modules/domain_join/DomainJoinLogic.tests.ps1 — 出荷モジュールに
  `-LoadOnly` を足さず AST で関数定義だけ抽出して評価する方式)、run_tests 488/488 PASS。

### Changed
- kernel/common.ps1: `Resolve-ProfileModules` が **`__AUTO_to_<User>__` 行の `Segment` 列も通常行と同様に
  伝播**するようにした（`_Segment` → `FABRIQ_SEGMENT`、表示名に `[seg:<値>]`）。従来は AUTO 行の `Segment` が
  黙って無視され、マーカー先のモジュールが読む CSV に Segment を効かせられなかった（`__AUTO_to_[HOSTUSER]__` が
  `local_user_host_list.csv` の Segment 付き行を拾えない）。既存プロファイルへの影響は「AUTO 行に `Segment` を
  書いていた場合に `autologon_list.csv` へもフィルタが掛かる」点のみで、従来その記述は無効だったため実質ゼロ。
  KERNEL_API.md §3.2 / §4.2 / §8 を同コミットで更新（予想影響 = kernel MINOR・未リリースの 3.7.0 に合流）。

### Fixed
- kernel/common.ps1: **ENC: 列を持つ全モジュールで出ていた偽の復号失敗警告と、秘密値マスクの無効化を修正**。
  秘密値レジストリ(`Register-FabriqSecret` / `Get-FabriqMaskedText` / `Clear-FabriqSecrets`、A7)の保持変数を
  `$script:` から `$global:` に変更。`$script:` は呼び出し時点の直近スクリプトスコープに解決されるため、
  `& module.ps1` として動くモジュール内ではレジストリが `$null` になり、`Import-ModuleCsv` が ENC: を
  **復号・代入した後**に登録で例外 → catch が `Failed to decrypt field '<列>' ... null 値の式ではメソッドを
  呼び出せません` を表示していた(値は正しく復号済みで、動作は成功)。同時にモジュール内からの登録が
  すべて失われ、A7 のマスクはモジュール経由では実質無効だった(0c159f9 以降・同期/非同期の両経路で再現)。
  既存テストは common.ps1 を読み込んだテストスクリプトから直接呼んでいたため検出できなかった。
  回帰テスト 2 ケース(tests/kernel/SecretRegistry.tests.ps1 — 子スクリプトから `Import-ModuleCsv` /
  `Register-FabriqSecret` を呼ぶ。修正前 FAIL を確認済み)。
- modules/standard/cert_config (1.1.1): 明示モード(AutoRoute=0)で証明書を読めなかったときに、理由
  (例: PFX パスワード不一致)を捨てて `Failed to read certificate` しか出していなかったのを修正。
  `Get-CertificateThumbprint` が `@{ Thumbprint; Error }` を返すようにし、プレビューの `[READ ERROR]` に
  `Reason:` 行、適用時の `Show-Error` に理由を付けた。件数・冪等性判定・結果契約は不変。`REQUIRES_KERNEL` 据置。
- kernel/common.ps1: **スクリーンショットの見切れを修正**。`Capture-ScreenEvidence` /
  `Save-Screenshot` の撮影矩形を `Screen.PrimaryScreen.Bounds` から、キャッシュされない Win32
  `GetSystemMetrics(SM_CXSCREEN/SM_CYSCREEN)`(新ヘルパ `Get-PhysicalScreenBounds`・内部関数)に変更。
  WinForms の `Screen` はモニタ情報をプロセス静的にキャッシュし、**CenterScreen のフォームを 1 枚
  表示するだけ**で埋まる。operator GUI はモジュール実行前に出るため、キャッシュは DPI 非対応の
  論理サイズ(125% 環境で 1536x864)で固定され、その後 `Capture-ScreenEvidence` が
  `SetProcessDPIAware` でプロセスを aware 化しても古い値を返し続けていた。結果、実デスクトップ
  1920x1080 に対して 1536x864 のビットマップで左上だけを切り取っていた(退行は operator GUI 導入時
  = 6c38910・2026-03-31 から。125%/150% 環境のみ発現)。取得は現在の DPI モードに追随するため、
  `Save-Screenshot` は従来どおり DPI モードを変えないまま全画面を撮る。実機 125% で
  1920x1080 の全画面 PNG を確認、run_tests 464/464 PASS。
- kernel/common.ps1: `Import-ModuleCsv` の csv.load テレメトリ `resolvedFrom` が、呼出側から**すでに
  PDF 側のパス**を渡された場合に `module` と誤記録されていた(判定が「`Resolve-ModuleDataPath` でパスが
  変化したか」だったため)。判定を「最終パスが PDF 配下か」に是正。Phase 1 の全経路では結果は同値で、
  Phase 2 の列挙経路(`Get-ModuleDataFiles` が返す PDF 側パス)で採用元エビデンスが嘘をつくのを防ぐ。

### Added
- kernel/common.ps1 + kernel/main.ps1: **プロファイル別データオーバーレイ Phase 1**
  (dev/PROFILE_DATA_OVERLAY_PLAN.md / TM t-0095)。プロファイル `profiles/<name>.csv` に併設した
  `profiles/<name>/modules/<module>/<csv>` を、プロファイル実行中はモジュール本体 CSV より優先して
  読む。公開 API `Resolve-ModuleDataPath`(§1.2)と環境変数 `FABRIQ_PROFILE_DATA_DIR`(§3.2)を
  追加し、`Import-ModuleCsv` の読込前に解決を適用(88 ファイル/100 呼出をモジュール無改修で吸収)。
  Profile-First 原則: 本体 CSV へのフォールバックは非推奨の救済措置として毎回 Show-Warning で
  可視化(1 バッチ 1 ファイル 1 回)、PROFILE 採用も Show-Info で採用元を表示。コンテキストは
  `Invoke-BatchExecution` に閉じ(Linear / Flex / resume 二段目を単一点でカバー、finally で必ず
  解除)、無ければ恒等写像で**従来動作と完全同一**(後方互換)。resume_state.json に
  `ProfileDataDir` を追加し、再起動後にフォルダが消えていれば残モジュールを実行せず停止
  (fail-closed、state 温存。abort は `[RESTART]` の Error 結果として履歴に記録され、完了バナーは
  `Completed with Errors` 側になる)。WU 再起動ループはメニュー起動のみのためコンテキスト外で
  動く旨を明示表示(復元不要と確認済み)。
  `Reset-FabriqState` の env クリア対象に追加。kernel MINOR 相当(3.7.0 節に追記、実昇格はリリース時)。
  新規 tests/kernel/ProfileDataOverlay.tests.ps1 18 ケース + ResumeState 1 + Invoke-BatchExecution 5。
  VM リグ(dev/test_rig)の envelope に `profileDataDir` を追加し、test_harness_config/test.psd1 の
  overlay-profile / overlay-fallback シナリオで実 VM 上の解決・フォールバック・後方互換を検証済み(3/3 PASS)。
- profiles: 手動 E2E 用フィクスチャ `_test_overlay.csv`(`__RESTART__` 跨ぎ)と併設データフォルダ
  `_test_overlay/modules/test_harness_config/test_harness_list.csv` を追加(計画書 §15.3 の手順で使用)。
- modules (8 件・13 箇所): CSV の `Test-Path` 前置きを `Resolve-ModuleDataPath` 経由に変更し、
  「本体に無く PDF にある」構成での無言スキップを防止。firewall_config 1.1.0 / firewall_rule_config
  1.1.0 / local_user_config 1.2.0 / office_license_config 1.2.0 / printer_delete 1.1.0 /
  printer_driver_config 1.2.0 / windows_license_config 1.2.0 / history_destroyer 1.3.0
  (各 MINOR、REQUIRES_KERNEL 3.7.0)。
- modules/standard/gpo_config: **ローカルグループポリシー設定モジュール**を新設 (v0.1.0)。
  `gpo_list*.csv`（Scope / KeyPath / ValueName / Action=Set|Delete|DeleteAllValues|CreateKey|Unmanage /
  Type / Value / PolicyRef）を `%SystemRoot%\System32\GroupPolicy\{Machine,User}\Registry.pol` へ
  **マージ**（既存エントリは保持、`Unmanage` で未構成化）し、gpt.ini の版数（下位 16bit=Machine /
  上位 16bit=User）を更新して `gpupdate /force` を実行する。LGPO.exe は再配布不可のため不採用、
  MS-GPREG "PReg" 形式の codec を `lib/PolFile.ps1` に純 PowerShell で実装（原子的置換・
  書き込み前バックアップ・行検証 fail-closed・32bit プロセス拒否）。Post-Apply Verification は
  Machine 行 = Registry.pol 再読込 + HKLM 読み返し、User 行 = Registry.pol 再読込（受理検証）。
  併せて `gpo_backup.ps1`（実機の Registry.pol → gpo_list 形式 CSV 書き出し）と
  `tests/modules/gpo_config/PolFile.tests.ps1`（codec 29 ケース、gpedit 実出力の fixture で
  バイト一致往復）を追加。同梱 `gpo_list.csv` は「自動更新を構成する=無効」等の実例。

### Fixed
- kernel/common.ps1: `Import-ModuleCsv` が**単一行 CSV をスカラーに unroll して返すバグ**を修正
  (`return ,@($allItems)` 化)。PS 5.1 では PSCustomObject 単体の `.Count` が `$null` のため、
  `.Count -gt 0` 型の門番を持つ呼出側がデータ 1 行の CSV を「空」と誤判定していた
  (windows_license_install が無言でマニュアル入力へ落ちる現場事象の根本原因、
  2026-02-17 以降全世代で発症)。KERNEL_API.md §1.2 の戻り値契約に配列保証を明文化、
  tests/kernel/Import-ModuleCsv.tests.ps1 に単一行ピン留め 3 ケース追加。
- modules/standard/windows_license_config: windows_license_install の 3 点修正 (v1.1.1)。
  (1) CSV 門番を `@($allKeys).Count` 化 — 旧カーネルと組み合わせても単一行 CSV で
  マニュアルモードに落ちない呼出側防御。(2) 有効行の ProductKey が空の場合に警告を表示
  (従来は無言で手入力へ。ProductKey 列欠損時の `.Trim()` クラッシュも `[string]` キャストで解消)。
  (3) 既存キーの事前 UninstallProductKey 工程を削除 — SoftwareLicensingService に存在しない
  メソッドを呼ぶ死にコードで初版から一度も成功しておらず、キー保有機で毎回偽 WARNING を
  出していた (InstallProductKey が上書きするため機能損失なし、Step 6 の read-back 検証は維持)。

### Added
- modules/standard/taskbar_config: taskbar_list.csv に任意列 `AppId` を追加し、
  `DesktopApplicationID` 形式のピン留め(例: Microsoft.Windows.Explorer / MSEdge)を
  LinkPath 形式と混在サポート。有効行は LinkPath / AppId のどちらか一方のみ必須
  (両方・両方空は Error / fail-closed)、列欠損の旧 CSV は全行 LinkPath 扱いで後方互換。
  あわせて XML 属性値のエスケープを追加(& 含みパスで不正 XML になる潜在バグ修正)し、
  Post-Apply Verification を混在形式対応に更新(v1.2.0 / MINOR)。
- modules/standard/sysprep_config: sysprep_list.csv に任意列 `DeploySetupComplete`(true / false、
  列欠損・空値 = true で後方互換)を追加。false 指定で SetupComplete.cmd の生成・配置、
  source/ ステージング、`C:\Windows\Setup\Scripts` ディレクトリ作成をすべてスキップし、
  unattend.xml の配置と sysprep 実行のみ行う。true / false 以外の値は Error(fail-closed)。
  false 時はプレビューに無効化表示 + 有効アクション行の IGNORED 警告 + 既存
  SetupComplete.cmd 残存警告を表示(v1.2.0 / MINOR)。

### Fixed
- kernel/common.ps1: DPI レイアウト崩れ対策の基盤として `New-UiFont` を新設(**§1.11 公開 API**・
  次リリースで KERNEL_VERSION **MINOR**(3.7.0)昇格予定。当初 §6 内部としたが、モジュールが呼ぶ
  以上「モジュールの内部 API 依存禁止」に抵触するため公開へ変更。DPI 調査 2026-07-21 案 B / Phase 1)。本プロセスは起動時 DPI 非対応で、モジュール初回実行時の
  Capture-ScreenEvidence(SetProcessDPIAware)で**不可逆に DPI-aware 化**するため、以後生成される
  pt フォントの WinForms UI は 125%/150% 環境で膨張しレイアウトが崩れる。New-UiFont は pt を
  96dpi 等価 px(pt×4/3)に換算し GraphicsUnit.Pixel で固定 — 非対応フェーズではピクセル一致・
  aware 化後も不変(fabriq_checksheet で実証済みの方式)。等価ハーネス 16/16 PASS
  (DrawToBitmap+SHA256、スコープ内全フォント形状)。execution_toolbar は独自 dpiScale 追随のため
  対象外(自前のローカルフォント定義で theme 非依存であることを確認済み)。
- apps/fabriq_operator + kernel/ps1: DPI 案 B Phase 2 — theme.ps1 のフォント 6 箇所 +
  manifesto.ps1 の 5 箇所を New-UiFont 化。operator の全 6 フォームは Set-FormStyle 経由 +
  Form.Font 設定済みのため、**Set-FormStyle 1 箇所の Size→ClientSize 化**(クローム実測 W16/H39
  控除)で aware 化後の下端欠けを一括防止(非対応フェーズでは外寸・クライアント寸とも従来と同一 =
  見た目無変化をハーネスで確認)。manifesto は BorderStyle=None でクローム無しのため寸法変換不要。
  Phase 2 検証 11/11 PASS(parse / theme 全フォント px 固定 / Set-FormStyle 実挙動)。
- modules(pianist / manual_kitting_assistant / temp_ipaddress_config / printer_delete): DPI 案 B
  Phase 3 — モジュール UI のフォント 41 箇所を New-UiFont 化 + フォーム補修 3 件(pianist samples
  ダイアログと temp_ipaddress の Form.Font 未設定 = OS 既定フォント継承の隠れ経路を封鎖 /
  temp_ipaddress・printer_delete の Form.Size を ClientSize 化)。pianist は元から全フォーム
  ClientSize 済み。検証: 置換残ゼロ + toolbar 非接触(6 箇所 pt 維持)を機械確認、全ファイル
  parse 0 エラー、New-UiFont 呼出 54 箇所の引数形状 AST 検査、pianist 3A ハーネス 17/17 維持、
  回帰 381 全 green。実機 125%/150% での目視スモーク(モジュール実行後の UI)は次回実使用時。
  VERSION: pianist 2.0.0→2.0.1 / manual_kitting_assistant 1.0.0→1.0.1 /
  temp_ipaddress_config 1.0.1→1.0.2 / printer_delete 1.0.0→1.0.1(いずれも PATCH)。
  **REQUIRES_KERNEL: 4 件とも 3.7.0 に bump**(公開 API New-UiFont への依存追加・§G)。
- modules/standard/office_license_config: office_license_install の /dstatus 検証が**構造的に
  一度も PASS できなかった**バグを修正(2026-07-17 現地報告: 登録成功・アクティベーション成功
  なのに verify が偽 FAIL)。原因は `Get-InstalledPartialKeys` の `return ,@($partials)`(カンマ
  付き配列返し)と呼出側の `@(...)` 包みの組み合わせで結果が**入れ子配列**になり、
  `-contains <末尾5文字>` が要素(Object[])と文字列の比較で常に False になっていたこと。
  `,@()` 慣用句は直接代入の呼出契約(Import-ModuleCsv 型)専用であり、ここでは誤用 → 素の
  return に修正。リポ全体を走査し、本番コードで同じ「カンマ返し + @() 包み」の組は他に
  ゼロを確認(kernel の Import-ModuleCsv / fabriq_ios は直接代入契約で正しい)。
  あわせて検証を「即時 + 2 秒後 1 回」から **5 秒間隔・最大 90 秒の期限付きポーリング**に変更
  (/inpkey は即時成功を返すが /dstatus への反映は sppsvc 非同期でコールド機では数十秒かかる —
  同現地ログで /inpkey 26 秒後の activate 時点に反映を確認。一致で即 PASS、タイムアウト=FAIL
  で fail-closed 維持)。隔離ハーネス 11/11 PASS(即時一致/3 回目一致/タイムアウト/inpkey 非 0、
  cscript 関数シャドウ + LASTEXITCODE 制御)。VERSION 1.1.0→1.1.1(PATCH)。

### Security
- kernel/common.ps1: 秘密値レジストリを新設(crypto 再レビュー A7)。`Import-ModuleCsv` が透過復号した
  ENC: 平文が、その後 Show-*/エラーメッセージ経由で**納品 transcript・telemetry・実行履歴
  (= 納品 HTML チェックリスト)へ素通りする系統的ギャップ**を封鎖(pianist の実流出と同クラス。
  従来は pianist/license 系の module-local 対処のみで、新規モジュールが同じ轍を踏む構造だった)。
  実装: 内部関数 `Register-FabriqSecret` / `Get-FabriqMaskedText` / `Clear-FabriqSecrets`(§6)。
  登録チョークポイント 4 箇所 = Import-ModuleCsv 復号直後(全モジュールの CSV 秘密値)/
  Test-MasterPassphrase 成功時(パスフレーズ)/ Unprotect-PassphraseFromResume(resume 復元の
  パスフレーズ+PIN)/ Set-SelectedHostEnvironment の PIN 設定直後。マスク sink 3 系統 =
  Show-* 5 関数の入口(console/transcript/telemetry show イベントを一括)/ telemetry 書込
  2 チョークポイント(JSON エンコード前の平文段階で置換 + RedactMap へ PIN 同様の
  hard-[REDACTED] 合流)/ Write-ExecutionHistory message。longest-first 置換・最短長 3 文字
  ガード(誤マスク防止)・Reset-FabriqState でクリア(顧客跨ぎ遮断)。モジュール側の変更ゼロで
  全モジュール+将来のモジュールに defense-in-depth。既知の分界: async 子 Runspace 内の
  Show-*/telemetry は子側レジストリで正しくマスクされるが、親側の履歴書込はモジュール内で
  復号された CSV 秘密値を知らない(パスフレーズ/PIN は親でも登録済みで常時マスク)。
  Write-Host 直書きの preview 表示は対象外(§2 の Show-* 必須規律で担保)。
  新規テスト 13 本(tests/kernel/SecretRegistry.tests.ps1、368→381 全 green)。
- modules/extended/history_destroyer: **自動ログオン情報の消去を追加**(destroy_list.csv に
  `AutoLogon` グループ 6 行、`.ps1` は無変更)。`autologon_config` が HKLM Winlogon に書く
  `DefaultPassword` は**平文**で、Windows の自動クリーンアップ(AutoLogonCount が 0 に達した時点で
  AutoAdminLogon / DefaultPassword を削除)は**再起動回数が予定より少なくカウントが余ると発火しない**。
  加えて kernel の `Clear-WindowsUpdateAutoLogon` は Windows Update ループ経路でしか呼ばれず、
  `DefaultUserName` / `DefaultDomainName` も削除しないため、納品機にキッティング用アカウントの
  パスワードが残り得る系統的な取りこぼしがあった。追加行は `AutoAdminLogon` を "0" に設定し、
  `DefaultUserName` / `DefaultPassword` / `DefaultDomainName` / `AutoLogonCount` を値名指定で削除する
  (ユーザー提示の 4 コマンドに `DefaultDomainName` を追加。`ClearRegistry` は Winlogon の
  `Shell` / `Userinit` まで消して OS を起動不能にするため使用禁止 — Guide.txt に明記)。
  最終行 `AutoLogonResidue` は削除後の読み返し検証で、`DefaultPassword` / `AutoLogonCount` の残存または
  `AutoAdminLogon` = "1" を検出すると throw して当該行を Fail に落とす(fail-closed。`Command` は
  `ErrorActionPreference = Stop` 下で実行されるため、コード改修なしで Post-Apply Verification 相当が成立)。
  配置制約: 本モジュールより後ろに `__RESTART__` を置かないこと(kernel は `__RESTART__` で自動ログオンを
  張り直さず `autologon_config` の撒いた `AutoLogonCount` に依存するため)。同梱の sysprep.csv /
  Master_Config04.csv はいずれも終端付近に配置済みで制約を満たす。history_destroyer 1.3.0 → 1.4.0
  (MINOR / `REQUIRES_KERNEL` 3.7.0 据置 — 新規の公開 API 依存なし)。

## [3.6.2] - 2026-07-02

### Security
- modules/extended/pianist: 打鍵系の fail-open を fail-closed 化(再監査 H1/H2/H3/M1/M3・Wave 3A)。
  (1) **Step 失敗で Phase を即中断**(従来は失敗後も残 Step を実行し続け、想定と異なる画面へ
  復号済み秘密を打鍵し得た)。(2) **AppFocus/WaitWin はフォーカス確立を GetForegroundWindow
  読み返しで検証**(SetForegroundWindow の silent 拒否を検出。WaitWin はタイムアウトまで再試行)。
  (3) **Type はリテラル送信化** — SendKeys メタ文字 `+^%~(){}[]` を自動エスケープ(記号入り
  パスワードの Alt/Ctrl 誤発火を根絶。キー構文は Key アクション専用に役割分離)。(4) **未解決
  $VarName / 復号失敗 ENC: 変数を参照する Step は失敗**(リテラル `$Var` や暗号文の打鍵を防止。
  置換時収集方式のため解決済み値に含まれる `$文字列` の誤検出なし)。(5) **実行中のフォーム閉鎖は
  Stop 要求へ変換**(閉鎖はキャンセルし停止後に再クローズ。自動化の野放し継続と破棄済み UI への
  アクセスを防止)。付随: 起動バナーを VERSION ファイル動的読取に(v1.6.0 陳腐化解消)、StepNo が
  行順と食い違う procedure.csv へのロード時 WARN(実行順は従来どおり行順・不変更)。
  GetForegroundWindow は別型 PianistWin32Fg として追加(PSTypeName ガード済み既存型は同一
  プロセス再実行で再定義されないため)。AST 抽出ハーネス 17/17 PASS。
  VERSION 1.6.1→2.0.0(**MAJOR**: 既存 procedure.csv の実行意味論が変わる — 失敗時中断 +
  Type のメタ文字リテラル化。Type でメタ文字を効かせていたプロファイルは Key へ書き換えが必要)。

### Fixed
- apps/fabriq_operator: FlexProfile dashboard の行状態誤表示 2 件を修正(再監査 F1/F2・Wave 3D)。
  (1) 右クリック「Mark as Pending」が**カーソル下の行ではなく既存選択行**をリセットしていた
  (ゲート上流の Error 行を誤解除し得る)→ CellMouseDown でクリック行を選択してからメニューを
  開き、データ行以外では Opening をキャンセル。(2) 履歴照合の MenuName フォールバックが
  Order 無し候補を無条件受理し、**Modules タブの ad-hoc 実行が同名プロファイル行を塗る**
  (未実行行の false green / false UI ゲート)→ Order 一致時のみ受理に変更。この分岐が守っていた
  「Order 列なしレガシー履歴」は session-scoped な execution_history.csv + 現行 kernel の
  全プロファイル実行 Order 書込により発生し得ないため互換影響なし。kernel 側の __GATE__ 判定は
  元より Order+ModuleName 両照合で本件の影響を受けない(UI 表示のみの修正)。
- modules/standard/acl_config: acl_backup の再帰削除を CLAUDE.md §8 ガードで保護(再監査 M-1・
  Wave 3C)。CSV 由来 `Id` が無検証のまま backup ディレクトリ名に入り `Remove-Item -Recurse` に
  到達していた(`Id=..\..\x` で backup/ 外を削除し得る)。driver_export_config の実績パターンを
  移植: `Test-FabriqSafePathComponent` による成分検証(不正=Fail 計上で fail-closed)+ 削除直前の
  containment assert(GetFullPath で backup/ 配下確認)。隔離ハーネス 5/5 PASS(悪性 Id 拒否・
  正常行非破壊)。VERSION 1.0.1→1.0.2(PATCH)、**REQUIRES_KERNEL 2.0.0→3.5.0**
  (Test-FabriqSafePathComponent 依存追加・§G)。
- modules/standard/printer_driver_config: printer_driver_install の展開失敗クリーンアップ
  (自作展開先の再帰削除)に containment assert を追加(遵守率監査での新検出・Wave 3C)。削除対象は
  CSV 非依存(実ファイル名由来)だが、Join-Path 崩壊クラス(過去の実事故類型)に対する §8 の
  belt-and-suspenders。INF/ 配下と確認できない場合は削除しない。VERSION 1.1.2→1.1.3(PATCH)。

- modules/extended/script_looper: legacy 子スクリプト(ModuleResult 非対応の .bat/.exe/.ps1)の
  exit code を検査するよう修正(再監査 M6・Wave 3B)。従来は「例外のみ」が失敗条件で、`exit 1` で
  失敗を通知する子が Success 扱いになり **OnError リトライ(本モジュールの存在意義)が一生発火
  しなかった**。新判定: ModuleResult あり=従来どおり優先 / なし+exit≠0=Error / なし+exit 0=Success。
  各試行前に `$global:LASTEXITCODE=0` をリセットし前コマンドの残骸誤検出を防止。.ps1 子の
  native コマンド exit code 漏れは fail-closed として文書化(子は末尾 `exit 0` 推奨、Guide 追記)。
  隔離ハーネス 8/8 PASS(exit 0/2 の .bat・exit 3 の .ps1・native 漏れ exit 5・ModuleResult 子・
  OnError リトライ発火)。VERSION 1.0.0→2.0.0(**MAJOR**: ヘッダ明記の legacy 契約
  「no exception = Success」の変更)。

### Removed
- modules/extended/userdata_backup: モジュール撤去(printer_backup に続く backup 系 2 件目、
  ユーザー判断 2026-07-02)。導入時から「v0.1.0, untested」の試作品(VERSION 0.1.2 のまま)で、
  同機能は satellite アプリ fabriq_backuper の userdata セクション(backup/restore + 編集 UI +
  aggregate manifest)として実装承継・本番運用中。これにより fabriq 本体の backup 系モジュールは
  ゼロになり、「backup モジュール群の単一統合」構想は fabriq_backuper が実現形として閉じる。
  リポ内参照は README カテゴリ表のみ(コード依存ゼロ)。README モジュール数 61/17 → 61/16。
  既配備先では overlay 更新はモジュールを削除しない(§9.6)ため手動削除が必要。
- modules/extended/printer_backup: モジュール撤去(printer_backup.ps1 / printer_restore.ps1 ほか
  全 8 ファイル)。プリンタ設定の backup/restore 要件は satellite アプリ fabriq_backuper が承継して
  おり、fabriq 側での使用想定がなくなったため(ユーザー判断 2026-07-02)。第 2 次再監査の指摘
  H4(スキャン失敗 warning-only で空バックアップが Success+Verified)/ M5(設定リプレイ失敗が
  Verified に不可視)は修正ではなく撤去により解消。残参照の整理: userdata_backup のコメント/Guide
  の設計系譜言及を書き換え(コードは無変更・VERSION 据置)、README のモジュール数(60/16 → 実数
  61/17)とカテゴリ表を同期。既配備先では overlay 更新はモジュールを削除しない(§9.6 site-custom
  保持)ため、撤去を反映するには手動削除が必要。
- tests: Reset-FabriqState 状態網羅性テストを新設(tests/kernel/ResetFabriqState.Coverage.tests.ps1、
  5 テスト)。kernel(common.ps1 + main.ps1)が代入する全 $global: 変数と全 SELECTED_*/FABRIQ_*
  環境変数を AST 静的解析で列挙し、「Reset-FabriqState がクリアする集合 ∪ 理由付き許可リスト」に
  含まれることを機械検査する。過去 2 回発生した「セッション状態の追加時に Reset 更新漏れ →
  次セッション/次顧客へ残存」(SELECTED_PIN t-0022 / マスターパスフレーズ t-0052)のバグ類型を
  設計時に検出する。許可リスト自体も陳腐化検査付き(未使用エントリ・Reset 済エントリを FAIL)。
  kernel コードの変更なし。

### Changed
- kernel/KERNEL_API.md: モジュールから実使用されているにもかかわらず未宣言だった common.ps1
  関数 11 件を公開 API として追認宣言(§1.7〜§1.10 新設。逆方向 drift 解消)。対象:
  Expand-UserEnvironmentVariables / Resolve-HkcuRoot(各 9 モジュール使用)、Get-HardwareUniqueId、
  Wait-SystemReady、Register-FabriqActiveSetup、Deploy-FabriqUserSetupLauncher、
  Deploy-FabriqStartupTrigger、Invoke-CountdownRestart、Invoke-CountdownSignout、
  Remove-ZoneIdentifier、Capture-ScreenEvidence(後2者は §6 内部一覧から公開へ移動)。
  §2 に $global:FabriqUniqueId を追加、§8 の 2.0.0 baseline 表へ全件追記
  ($global:_LastModuleResult の baseline 表漏れも補完)。全件 2.0.0 baseline 以前から存在する
  ためドキュメントのみの変更 — KERNEL_VERSION 据置・全モジュールの REQUIRES_KERNEL 影響なし。
  以後これらの関数のシグネチャ変更は §7 の公開 API 変更ルール(MINOR/MAJOR)に服する。

### Fixed
- modules/extended/group_config: メンバー照合を SID 一次・名前フォールバックの 2 層に変更(Wave 3)。
  3.6.1 の authority 照合(FQDN + 先頭ラベル=NetBIOS 近似)は、**NetBIOS 名が DNS 先頭ラベルと異なる
  ドメイン**(レガシー移行環境、例 contoso.local / CONTOSO-CORP)でメンバーを見落とし、
  (a) group_remove の事前チェックが「Already not a member」で **Remove を呼ばず黙って空振り**
  (fail-open・消すべきメンバーシップが納品機に残存)、(b) group_config の新規 add 後 verify が
  偽 FAIL(fail-closed・__GATE__ 不当ブロック)を起こした。新実装: 期待 principal を
  NTAccount.Translate で SID 化し(FQDN 可・解決不能=$null)、Get-LocalGroupMember の .SID /
  ADSI objectSid と **SID 完全一致で照合**(名前形式に非依存)。SID 不一致・取得不能メンバーには
  従来の authority 受理集合による名前照合を併用(cross-authority false-PASS 封鎖は SID 層でも
  名前層でも維持、オフドメインは従来と同一挙動=悪化経路なし)。呼び出し側 4 箇所・実行系・
  OS シグナル救済(MemberExists/MemberNotFound)・ADSI 列挙フォールバックは不変。
  VM 実機検証 5 本 PASS(cross-authority 封鎖回帰 / LocalUser skip 回帰 / 強制 ADSI フォールバック
  (objectSid 経路) / **custom-NetBIOS 模擬 add=SID 一致で正しく Skip** / **同 remove=実削除・
  残存なし**、cmdlet shadow で「SID 一致・名前 authority 不一致」を忠実に再現)。
  VERSION 1.2.1→1.2.2(PATCH)。

## [3.6.1] - 2026-07-02

### Security
- modules/extended/pianist: ENC: セルから復号した秘密値が平文のままログ面へ流れていた問題を修正
  (2026-07-02 監査 D-1・Wave 2A)。step ログ(`P1.3 Type: <値>`)が Write-PianistLog → Show-* 経由で
  session transcript(logs/*.log = log_uploader が納品先へコピー)と telemetry に平文で残り、ENC: の
  存在意義を納品物側で無効化していた。復号 2 経路(Resolve-PianistEncryptedCell / legacy Encrypted=1)で
  復号値を script スコープに登録し、唯一のログ出口 Write-PianistLog の冒頭で全登録値を `***` へ置換
  (最長一致優先・UI logBox / コンソール / transcript / telemetry を同時被覆)。SendKeys / Paste へ渡す
  実値は不変(マスクは表示層のみ)。VERSION 1.6.0→1.6.1(PATCH)。

### Added
- apps/fabriq_operator: Execution Toolbar に実行結果パネル(Execution Summary + Details)を復活。in-process 化
  (kernel 3.4.0)で旧・別プロセス Status Monitor から移植されず失われていた「Phase / 件数集計(Success/Error/
  Skipped/Cancelled/Partial) + モジュール別 Details 一覧([OK]/[ER]/[SK]/[CA]/[PT]/[WN]、復元行 `^`、セッション
  区切り線)」を、PC Info / Execution / Surkitinisme の3パネル縦積みで再追加。データ源は `Write-StatusFile` が
  毎モジュール出力する `kernel/json/status.json` の `Execution` ノード(既存契約・read-only consumer)で、Toolbar
  公開 API(Show/Hide/Update-ExecutionToolbar)のシグネチャ・パラメータは不変。新規 `Update-ExecutionDisplay`
  関数が独自の LastWriteTime change-guard 付きで status.json を読み 1 秒タイマで描画(status.json 不在/読取失敗/
  パース失敗は前フレーム保持で握り潰し)。`Set-ColorizedText` の markerMap に実行ステータス記号を加算、フォーム
  高 700→940(working area でクランプ)。KERNEL_API/KERNEL_VERSION 影響なし。
- modules/standard/ipaddress_config: 厳格な pre-apply skip(冪等性)を追加。各アダプタの適用前に新ヘルパ
  `Test-IpConfigMatch` で実状態と目標を照合し、**完全一致時のみ netsh を呼ばず skip**(単一 Manual IPv4==IP/prefix
  ∧ 単一既定GW==target ∧ DNS が個数+順序まで完全一致)。1つでも不一致/読取り例外は fail-closed で適用側に倒す
  (false-skip 回避が最優先=非対称リスク)。skip は「既に目的状態」として configured 計上(失敗ではない・全 skip=Skipped)、
  skip したアダプタも Step 5.5 verify に通す。Step 5.5(適用後検証)の既存 lenient 判定は意図的に据置(skip だけ厳格化、
  verify を厳しくすると DHCP 由来の余分 DNS 等で `__GATE__` 下流ブロックが増える非対称ゆえ混ぜない)。skip は netsh を
  呼ばないため WinRM 瞬断なし。test.psd1 を新設(category C・winrmSafe=$false=mgmt NIC 変更で rig 自身が切断するため
  apply 経路は rig 非実行・skip は制御スクリプトで実証)。VERSION 1.0.0→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/extended/directory_cleaner: Post-Apply Verification を追加(-Verified)。削除を実行した項目を
  読返す absence oracle (file_delete/profile_delete 同 idiom): directory モード=フォルダ消失(Test-Path false)、
  contents モード=フォルダ残置かつ空(子要素ゼロ)。検証対象は実削除した項目のみ(Blocked/不在/既に空 の Skip は
  対象外)、実削除ゼロは Verified=$null。偽PASS は構造的に無し(残ファイルは必ず観測される)。唯一のエッジは
  稼働プロセスによる再生成での偽FAIL(安全側・偽PASS ではない)で、temp 行を __GATE__ 配下に置く場合のみ下流
  ブロックに注意。本モジュールの主用途はショートカット/不要フォルダ一掃で再生成は起きない。contents 部分削除
  (ロック残)も verify が residue で Verified=False に表面化。Guide の「verify 非実装」記述を更新。test descriptor を
  fixture+absence oracle の自動実行可能版へ更新(従来 stub=snapshot/self-verified)。
  VERSION 1.0.0→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/extended/builtin_admin_config: Post-Apply Verification を追加(-Verified)。Enable/Set 成功後に
  Get-LocalUser を読返し (1)Enabled==true (2)PasswordExpires の null 性==PasswordNeverExpires
  (3)Description 完全一致(apply が設定した場合のみ) を照合。Password は SAM ハッシュ読返不可のため検証対象外
  (presence チェックは偽PASS=credential_config 同系・Guide L47)。readback 例外/不一致は Success 維持+
  Verified=False(fail-closed)。PasswordNeverExpires=0 かつ system policy MaxPasswordAge=0 の偽FAIL エッジは
  安全側として許容(偽PASS ではない)。apply は all-or-nothing のため verify は Success パスのみ実行。
  VERSION 1.0.1→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/standard/bitlocker_config: Post-Apply Verification を追加(-Verified)。Enable-BitLocker 後に
  「暗号化受理」署名を読返照合。受理は2形態を許容: (a)即時=VolumeStatus∈{EncryptionInProgress,FullyEncrypted}
  かつ EncryptionMethod≠None(データドライブ/OS+SkipHardwareTest)、(b)延期=OS ドライブで SkipHardwareTest なしの
  場合 暗号化が次回 reboot へ予約され VolumeStatus=FullyDecrypted のまま RecoveryPassword protector が在る状態
  (CLAUDE.md §6 の reboot-pending=受理検証)。ProtectionStatus は不使用(完了/reboot まで Off=偽FAIL)。
  既暗号化 skip=desired-state 確認、readback 不一致は Success 維持+Verified=False。会計は $verifyFail のみ追加し
  verified 式に failCount を織込(失敗 continue 群は非改変=回帰最小)。$null=対象ドライブなし。
  VERSION 1.0.0→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/standard/dpi_api_config: Post-Apply Verification を追加(-Verified)。SetDpi 成功後に同一
  native チャネルの GetCurrentDpi(idx) で読返し ScalePercent と照合(冪等性チェックと同経路・偽PASS Low)。
  skip=idempotency-verified/$null=対象なし。VERSION 1.0.0→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/standard/taskbar_config: Post-Apply Verification を追加(-Verified)。LayoutModification.xml 書込後に
  読返し、(1)DesktopApplicationLinkPath 出現数==$items.Count(切り詰め/余剰検出) かつ (2)各 LinkPath 値が
  実在(ordinal .Contains・値の正しさ担保)の両方を照合(内容レベル・BOM/末尾改行非依存)。
  VERSION 1.0.0→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/standard/profile_delete: Post-Apply Verification を追加(-Verified)。削除成功後に 2 信号
  (フォルダ Test-Path 不在 かつ Win32_UserProfile に該当 LocalPath 無し)で照合。存在せず=desired state 達成で
  verifyPass、Guard-blocked/catch=verifyFail。VERSION 1.1.0→1.2.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/extended/reg_template(reg_backup): Post-Apply Verification を追加(-Verified)。reg.exe export
  ExitCode 0 後に書出ファイルの存在 かつ '^\[' キー節の有無を照合(reg.exe が exit 0 でヘッダのみ書く
  hollow-export を封鎖)。reg_import は不透明 .reg のため対象外。VERSION 1.0.0→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/standard/restore_point: Post-Apply Verification を追加(-Verified)。24h-limit は適用後に既存
  Test-RestoreRegistryValue で読返検証、restore-point 作成は既存の pre/post MAX SequenceNumber 比較
  (L259-281)を -Verified に接続。enable_protection は RPSessionInterval(>=1=有効。Enable-ComputerRestore が
  0→1 にする)で直接検証し、冪等性チェックも同指標へ修正(従来の DisableSR=0 は modern Windows で常時 ABSENT な
  死指標〔clean=0/disabled=0/enabled=1 を VM 実測〕で skip が一度も効いていなかった既存バグを解消)。
  set_storage_size のみ vssadmin parse 脆弱で対象外(success/fail 計上は従来通り)。
  $null=検証対象ゼロ/skip は idempotency-verified。VERSION 1.1.1→1.2.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/extended/ipv6_config: Post-Apply Verification を追加(-Verified)。適用後に各対象アダプタの
  Get-NetAdapterBinding(ms_tcpip6).Enabled を読返し targetState と照合(即時反映・再glob せず適用集合のみ)。
  バインドのみ対象で DisabledComponents 不使用=単一機構・偽PASS Low。$null=対象アダプタなし。
  VERSION 1.0.0→1.1.0(MINOR・REQUIRES_KERNEL 据置)。
- modules/extended/display_config: Post-Apply Verification を追加(-Verified)。適用後に書込んだ正確な
  subkey($subKeyPath)から PrimSurfSize.cx/cy を読返し target と照合(write-acceptance・live は reboot)。
  skip=idempotency-verified/$null=対象なし。VERSION 1.0.0→1.1.0(MINOR)。
  (VM headless 検証は AUTO 経路の生 Read-Host ハング〔別件・t-0056〕のため検証フェーズで非 AUTO fixture で実施予定)
- modules/extended/dpi_config: Post-Apply Verification を追加(-Verified)。Write-DpiValue 内で HKCU /
  Default-hive 各経路の書込後に Get-CurrentDpiValue で読返し DpiValue([int]・符号付)を照合し集計。
  skip=idempotency-verified/$null=対象なし。VERSION 1.0.0→1.1.0(MINOR)。
  (dpi も interactive 経路に Read-Host あり=VM 検証は非 interactive fixture で実施予定)
  VM 検証で Get-CurrentDpiValue の符号付き DWORD バグ(PS5.1 が 0xFFFFFFFF を 4294967295 と読み [int]
  オーバーフロー→null 返却)を発見・修正(負の DPI オフセットで読返・冪等性が壊れていた既存バグ)。
- modules/extended/group_config: Post-Apply Verification を追加(-Verified)。Add-LocalGroupMember 後に既存
  Test-LocalGroupMemberExists でメンバ存在を読返(leaf 名照合=presence 証明)、skip=idempotency-verified、
  group 不在/add 失敗=verifyFail。$null=対象なし。VERSION 1.1.0→1.2.0(MINOR)。
- modules/standard/scheduled_task_config (enable/disable 両 .ps1): Post-Apply Verification を追加(-Verified)。
  適用後に Get-ScheduledTask で State を読返(disable=State==Disabled / enable=State!=Disabled〔Running 許容〕)。
  skip=idempotency-verified、task 不在/失敗=verifyFail。$null=対象なし。VERSION 1.0.0→1.1.0(MINOR)。
- modules/standard/resolution_api_config: Post-Apply Verification を追加(-Verified)。DISP_CHANGE_SUCCESSFUL 行は
  EnumDisplaySettings(ENUM_CURRENT) で live 解像度を読返し W×H 照合(refresh 未設定=非照合・nearest mode 強制は正しく FAIL)。
  DISP_CHANGE_RESTART 行は pending(再起動まで live 不変)=検証除外。skip=idempotency-verified、fail/例外=verifyFail。
  $null=対象なし。VERSION 1.0.0→1.1.0(MINOR)。
- modules/standard/time_sync_config: Post-Apply Verification を追加(-Verified・acceptance-level)。適用後に
  W32Time の Running+Automatic と registry NtpServer/Type(=CSV ピア)を照合(locale-fragile な w32tm テキスト
  parse を回避・registry ベース)。sync 完了は非同期のため -Verified に載せない(従来 Partial 判定は不変)。
  0件モードは service のみ検証。VERSION 1.0.0→1.1.0(MINOR)。
- modules/standard/startup_command_config: Post-Apply Verification を追加(-Verified)。配備3成果物
  (apply_startup_commands.ps1 / fabriq_user_setup.ps1 / Default-user の FabriqUserSetup.cmd)の Test-Path と
  Deploy ヘルパ戻り値 bool の AND で検証(shared 成果物の pre-existence 偽PASS を bool で抑止)。
  VERSION 1.0.0→1.1.0(MINOR)。

### Changed
- kernel/KERNEL_API.md: `Verified` のセマンティクスを規約として明文化(Wave 2A)。scoped Verified
  (今回実行で適用した範囲の読返し着地を証言・行レベル失敗は Status が運ぶ・Fail>0 と Verified=true は
  共存し得る)を公式仕様とし、「検証ゼロ件で $true 返却は禁止(→$null)」「契約ターゲットの検証不能な欠落は
  fail-closed で $false 側に計上を推奨」を必須ルール化。既存挙動の文書化のみで API 変更なし
  (KERNEL_VERSION 据置)。
- modules/standard/windows_update: 実装に読み手が存在しない設定 4 行を windows_update_list.csv から
  削除(2026-07-02 監査・Wave 2A) — ScanTimeoutMinutes / DownloadTimeoutMinutes / InstallTimeoutMinutes
  (30/60/120 分を約束するが .ps1 は一切参照せず、hang 時にも効かない誤解を招く設定)と
  AutoLaunchFabriq(WU ループが Fabriq 内で完結し RunOnce が Fabriq を再起動する現行設計で廃止済みの概念)。
  Guide.txt の該当記述も同期削除。kernel が読む MaxRebootLoops / RebootCountdownSeconds /
  AutoLogonEnabled と module が読む 4 設定は不変。VERSION 1.1.1→1.1.2(PATCH)。

### Fixed
- modules/standard/startup_command_config: 検証パス文字列に混入した form-feed 化け(python 編集起因の
  `\f` 制御文字)で fabriq_user_setup.ps1 の Test-Path が常に False になり Verified=False を返す問題を
  修正(2026-06-17、VM 実機テストで検出→修正後 Verified=True。他 8 モジュールに制御文字混入なしを監査
  確認。VERSION 据置 1.1.0 = 未リリース同サイクル内の -Verified 追加分の修正)。
  ※本項は 2026-07-02 の遵守率監査で記載漏れが判明し追記した errata(コードは 3.6.1 で出荷済み)。
- modules/standard/bitlocker_config: TpmAndPin 昇格まわりの false-Fail / PIN バイパス残存リスクを修正
  (2026-07-02 監査 I-1/I-2・Wave 2C)。(1) 「適用済み」判定が ProtectionStatus=On のみで、自 module の
  verify が受理する延期形(FullyDecrypted + RecoveryPassword protector = 次回ブート予約)や
  EncryptionInProgress を認めず、延期ウィンドウ中の再実行が Enable-BitLocker に再突入して false-Fail に
  なっていた → skip 判定を verify の受理形に整合。(2) TPM-only→TpmAndPin 昇格で「Add 成功後の
  Remove-old-Tpm が stale KeyProtectorId で 0x80070490(要素なし)を投げる」— 一部 Windows は
  TpmAndPin 追加時に bare Tpm を自動除去するため — を修正: Remove 前に volume を読み直し、
  「既に消えている」を成功扱い(false-Error 解消)。(3) TpmPin と bare Tpm が併存する残存状態
  (Add 成功・Remove 失敗の履歴で PIN が恒久バイパスされる危険形)を skip せず bare Tpm を除去する
  self-heal 分岐を追加。(4) PIN 行の Step 5.5 verify に「TpmPin あり かつ bare Tpm なし」の protector
  形状読返しを追加(適用パス・昇格パス両方)。VM 実機検証(OS ドライブ・延期 enable・reboot なし・
  finally で全 protector 除去): 延期ウィンドウ昇格 / 冪等 re-run skip / 残存 self-heal の 3 本 PASS、
  teardown で FullyDecrypted・protector 0 復元。VERSION 1.1.0→1.2.0(MINOR・verify 強化 = 後方互換な
  機能追加)。
- modules/extended/group_config: メンバー照合が CSV の Domain 列を無視した leaf 名ワイルドカード一致
  (`-like "*\<MemberName>"`)だったため、**別 authority の同名 principal が「既にメンバー」skip を誘発し
  意図したドメイン principal が永遠に追加されない** cross-authority false-PASS を修正
  (2026-07-02 監査 V-4・Wave 2B)。新照合 = leaf 完全一致(`-ieq`・メタ文字問題も同時解消) + authority
  受理集合(ローカル型={COMPUTERNAME, 裸名} / ドメイン型={CSV Domain の FQDN, その先頭ラベル=NetBIOS 近似
  — Get-LocalGroupMember は NetBIOS 表記を返すため FQDN 完全一致だけでは恒常 false-FAIL になる} /
  CurrentUser=Resolve-CurrentUser の authority 部)。あわせて (1) 列挙を Get-LocalGroupMemberNames に分離し、
  孤立 SID で Get-LocalGroupMember が throw する PS5.1 バグに ADSI(WinNT://) 列挙でフォールバック
  (ベンチ false-FAIL 解消)、(2) Add の MemberExists / Remove の MemberNotFound 例外を OS の権威シグナル
  として Skip 計上(カスタム NetBIOS 名で matcher が見えない場合の安全網・再実行 false-Fail 解消)。
  group_config.ps1 / group_remove.ps1 の両コピーに同一適用。VM 実機検証: cross-authority 封鎖(ローカル
  同名ユーザで skip せず add 試行=Error) / LocalUser skip 回帰 / 孤立 SID / 強制 ADSI フォールバック
  (cmdlet shadow)の 4 本 PASS。VERSION 1.2.0→1.2.1(PATCH)。
- kernel/common.ps1: `$global:_LastModuleResult` フォールバック(pipeline 未捕捉時の救済)が無警告で
  発動していた問題を修正(2026-07-02 監査 K-1・Wave 2A)。モジュール中間で構築された結果を最終結果として
  拾うと stale な Success を報告し得るため、sync(Invoke-SafeCommand)/async(Invoke-SafeCommandAsync)の
  両フォールバック発動点に Show-Warning を追加(挙動不変・可視化のみ。根本封鎖はフォールバック廃止に
  なるが正当な救済経路も殺すため非採用)。公開 API 不変。
- modules/standard/ipaddress_config: 「ターゲット設定あり・アダプタ不在」が検証対象から黙って消え、
  Status=Partial なのに Verified=true になり得た問題を修正(2026-07-02 監査・Wave 2A)。不在ターゲットを
  [VERIFY FAILED] として verifyFail 計上し、$null 判定は「チェックも不在ターゲットもゼロ」の場合のみに変更。
  Status=Partial が既に __GATE__ を塞ぐため新規ブロックは発生しない(Verified の過大主張のみ是正)。
  既存の lenient 検証(DHCP 由来 DNS 等の意図的許容)は不変。VERSION 1.1.0→1.1.1(PATCH)。
- kernel/common.ps1: HTML チェックリスト(Export-HtmlChecklist)の総合 OK/NG 判定がモジュール行の
  Post-Apply Verification 失敗(Verified=FAIL)と Partial を見ておらず、Success+Verified=FAIL や Partial 混在
  でも総合バッジ OK のまま納品され得た問題を修正(2026-07-02 監査 D-2)。(1) Verified=FAIL 行を `$hasVerifyNG`
  に合流させ総合 NG へ、(2) Partial を OK 集計から NG 集計(chip-ng)へ移動。行バッジ表示(Partial=amber /
  FAIL=red)は不変で、集計だけを kernel semantics(__GATE__ は Error/Partial/Verified=FAIL をブロック)に整合。
  tests/kernel/HistoryChecklistChain.tests.ps1 に総合判定の釘打ち 3 ケースを追加。公開 API 不変。
- kernel/common.ps1: Write-ExecutionHistory のリトライ枯渇(3回)が完全サイレントだった問題を修正
  (2026-07-02 監査 K-2)。履歴 CSV が掴まれたまま(Excel 等)だと行が無警告で消失し、HTML チェックリスト欠落
  + __RESTART__ 跨ぎの __GATE__ 種付けが失敗知識を失うため、枯渇時に Show-Warning でモジュール名と原因の
  典型(history.csv を開いているアプリ)を通知する。fail-open(実行継続)は従来通り。公開 API 不変。
- modules/extended/userdata_backup: Verified の false-PASS を修正(2026-07-02 監査 V-1・最重要)。
  (1) `$verified` 判定が `$failCount` を無視していたため robocopy 全滅(exit>=8)でも Verified=true を返せた
  → `$failCount -eq 0` を含める(兄弟 userdata_restore と同式)。(2) verify がモジュール自身の事前作成
  ディレクトリへの Test-Path のみで Failed エントリにも [VERIFIED] を出していた → status=Failed の非 skip
  エントリを明示的に [VERIFY FAILED] 計上。(3) エントリ dir 作成失敗が manifest 非登録で検証・証跡の両方から
  消えていた → Failed エントリとして manifest に記録。backup PASS を根拠に移行元を消す運用での
  データ消失リスクを封鎖。VERSION 0.1.1→0.1.2(PATCH)。
- modules/standard/browser_addon_config: 全行が検証不能(非対応ブラウザ/ID 解決不能)のとき Verified=true
  を返す集計バグを修正(2026-07-02 監査 V-3)。invalid 行は verify ループから除外されるため検証ゼロ件でも
  `$verifyFail -eq 0` が真になっていた → 検証実施ゼロ件は `$null`(検証未実施)を返す。
  VERSION 1.0.0→1.0.1(PATCH)。
- modules/standard/reg_hkcu_config: (1) Default プロファイルのハイブ load 失敗時、HIVE 側 verify が丸ごと
  スキップされ「Default プロファイル半分が未適用のまま Success+Verified=true」になる false-PASS を修正
  (2026-07-02 監査)— hive 未ロード時は各行の HIVE 半分を [VERIFY FAILED] 計上(unload 失敗処理と対称の
  fail-closed)。(2) REG_EXPAND_SZ 行が「Get-ItemProperty の展開後値 vs CSV の生 %VAR%」比較で恒常
  false-FAIL になる問題を修正 — `Test-RegistryValueMatch` に ExpandString 分岐を追加し
  DoNotExpandEnvironmentNames で未展開生値を読んで比較。VERSION 1.1.1→1.1.2(PATCH)。
- modules/standard/reg_hklm_config: REG_EXPAND_SZ の恒常 false-FAIL を修正(reg_hkcu_config と同一の
  ExpandString 分岐を `Test-RegistryValueMatch` に追加)。VERSION 1.1.1→1.1.2(PATCH)。
- modules/standard/partition_config: shrink の verify 述語が apply 契約と非対称だった問題を修正
  (2026-07-02 監査 P-2)。apply は「target 以下なら適用済み=Skip」を受理するのに verify は ±5% の等値を
  要求し、正当により小さい partition が Verified=false → __GATE__ を不当ブロックしていた
  → 述語を「actual <= target+5%」に整合。あわせて partition サイズ読取不能(0)を fail-closed で
  [VERIFY FAILED] に(旧等値式では自然に FAIL だったが新述語では 0 が通過するため明示ガード)。
  VERSION 1.1.1→1.1.2(PATCH)。
- modules/standard/power_config: Power Mode overlay の Getter API(PowerGetUserConfigured{AC,DC}PowerMode)
  の HRESULT を [void] で破棄していた問題を修正(2026-07-02 監査 P-1)。読取失敗時に sentinel の
  [Guid]::Empty が残り、これが BALANCED overlay GUID(全ゼロ)と衝突するため、overlay 非対応ハードや
  バッテリ無しデスクトップの DC 読取で「BALANCED 目標なら false-PASS / それ以外なら false-FAIL」になっていた。
  (1) Step 5.5 verify: hr!=0 は [VERIFY SKIPPED](検証不能・pass/fail どちらにも計上しない)、
  (2) 冪等性 skip 判定: hr!=0 は skip せず適用側へ(false-skip 封鎖・fail-closed)。overlay 非対応ハードで
  apply が Warning のみ(非 Fail)とする既存方針と整合。VERSION 1.1.0→1.1.1(PATCH)。
- modules/standard/restore_point: enable_protection の Step 3 preview が、モジュール自身が「modern Windows
  には存在しない」と文書化している DisableSR 指標を参照し常に [APPLY] 表示だった問題を修正 — apply ループと
  同じ Test-SystemRestoreEnabled(RPSessionInterval>=1)に統一(表示のみ・apply/verify は従来から正)。
  VERSION 1.2.0→1.2.1(PATCH)。
- modules/standard/restore_point (test.psd1・非出荷テスト記述子): idempotent.secondRun の期待値
  'Skipped' が仕様と不一致だった問題を修正 — 本モジュールは自ら remove_24h_limit で 24h スロットルを外し
  create_restore_point は毎回新規ポイントを作る設計のため、2回目 status は 'Success' が正
  (-Idempotency の本モジュール初実走で露見、VM 実測で確認)。
- apps/fabriq_operator (execution_toolbar.ps1): Execution Toolbar の Surkitinisme アートパネルが、UI
  再読み込み(エクスプローラー再起動 / ディスプレイ・解像度変更)を挟むとクラッシュダイアログを出す不具合を
  修正。真因は `Initialize-ArtBuffer` の dispose 順序: PictureBox(`$artCanvas`)が `.Image` で保持中の
  back-buffer Bitmap を、切り離さずに `Dispose()` していた。表示変化由来の Resize が `Initialize-ArtBuffer`
  を呼び古い Bitmap を破棄 → 次の描画 tick で差し替わる前に再起動由来の WM_PAINT が走り、`PictureBox.OnPaint`
  内の `Image.get_Width()` が死んだ GDI+ ハンドルを読んで `ArgumentException`("使用されたパラメーターが有効では
  ありません") を投げ、UI スレッド未処理例外としてダイアログ化していた。(A) Dispose 前に `$artCanvas.Image=$null`
  で切り離し、新バッファ生成後に即再アタッチ(disposed-image 窓を消滅)、(B) `FormClosing` でも Dispose 前に
  Image 切り離し、(C) フォーム生成前に `SetUnhandledExceptionMode(CatchException)`+空 `ThreadException` で
  UI スレッド未処理例外がダイアログ化しない保険(WinForms 内部 paint 例外は PS try/catch 不可のため)、
  (D) アート描画 tick を try/catch で包み描画失敗時はバッファ再生成で能動回復。`Show-/Hide-/Update-ExecutionToolbar`
  シグネチャ・公開 API 不変、kernel/KERNEL_VERSION 影響なし。
- kernel/common.ps1 (Export-HtmlChecklist): `__GATE__` を含むプロファイルで HTML チェックリスト総合が
  常に「Incomplete」になっていた不具合を修正。`__GATE__` は前進バリアで設計上 ExecutionResult を残さない
  ([main.ps1] で `Add-ExecutionResult` を呼ばず continue)ため、`[GATE]` 行が `$DefinedModules` に残ったまま
  result 無し=「Not Run」計上され `notRunTotal>0` で総合 Incomplete に確定していた([RESTART]/[REEXPLORER] は
  Success を残すので非該当)。`_IsGate`(MenuName `[GATE]` フォールバック)行を完了集計(notRunTotal / Total /
  Not-Run チップ)から除外し、トレーサビリティのため中立な非計上チェックポイント行(status `Gate`、新 CSS
  `.gate`、marker-row 体裁)として描画。kernel 3.6.0 で `__GATE__` 追加時の集計更新漏れ。公開 API/出力契約は
  不変(HTML 表示集計のみ)。
- modules/extended/builtin_admin_config: 到達不能だった Disable 分岐を除去し、Guide の誤った
  「`Enabled=0` で Administrator を無効化／`-FilterEnabled` 不使用」という記述を実態へ修正。
  実際は初版から `-FilterEnabled`（[common.ps1] `Where-Object {$_.Enabled -eq "1"}`）で `Enabled=0`
  行が除外されており、Disable 分岐は一度も到達していなかった（Guide が動かない機能を記載していた）。
  本モジュールは「有効化＋パスワード等設定」専用、`Enabled` は標準どおり 1=実行/0=スキップに統一。
  到達可能な挙動は不変。VERSION 1.0.0→1.0.1（PATCH）。

## [3.6.0] - 2026-06-16

### Added
- kernel + apps/fabriq_operator: 特殊マーカー `__GATE__`（前進バリア）を追加 (TM t-0073)。
  Profile に `__GATE__` 行を置くと、直前ゲート〜当該マーカの窓に `Error`/`Partial` または
  **Post-Apply Verification 失敗（`Verified=False`）** を持つ
  モジュールが残る間、`Invoke-BatchExecution` が当該マーカ以降の `Order` の実行を拒否する
  （下流依存モジュールが上流失敗の上で走るのを防ぐ）。判定は各モジュール実行直前に live な状態
  （当該 run の蓄積 + session history。`__RESTART__` 跨ぎも history 経由で保持）で動的に行い、
  フォワード実行中に発生した失敗でもゲートで止まる。`Success`/`Skipped`/`Cancelled`/`Pending` は
  非ブロック（失敗を防ぐが省略は防がない）。ブロックされたモジュールは `Pending` 据え置きで
  `ModuleResult` 契約は不変。FlexProfile dashboard は同じ判定で該当行をグレーアウト（チェックボックス
  + Run 無効化・`Log` は有効）し、enforcement の権威は kernel 側に置く。内部ヘルパ
  `Get-FabriqGateBarrier`（common.ps1・純関数）を新設。`__GATE__` を含まない既存 profile は挙動完全不変。
  KERNEL_API §4 マーカ表 + §8 に 3.6.0（MINOR・Unreleased）として追記。新規テスト
  `tests/kernel/GateBarrier.tests.ps1`。
- apps/fabriq_operator: FlexProfile ダッシュボードに per-row `[Log]` ボタンと専用ログビューワを追加
  (TM t-0074)。各モジュールエントリの実行ログ（Show-* の出力）を、conhost 窓や生 transcript を
  追わずにその場で色分け表示できる。新規 `lib/log_viewer.ps1` の `Get-ModuleTelemetryLog`
  （純データ関数）が既存のエントリ別テレメトリ JSONL（`logs/telemetry/<SessionID>/modules/`）を
  read-only で読み、`Show-ModuleLogViewer`（モーダル）が RichTextBox に level 別の色で描画する。
  分離ログは新設せず既存テレメトリを流用（transcript と異なり async 子ランスペースの行も欠落しない）。
  堅牢性: 現 `$script:SessionID` フォルダのみ参照（オーファン/他 Profile を隔離）、エントリ識別は
  `envelope.start.profileOrder`（本番では `Invoke-SafeCommand[Async]` が `Start-ModuleTelemetry` を
  `-Order` 無しで呼ぶため `order` は常に 0。profile context 由来の `profileOrder` が正。`order` は
  フォールバック扱い。ファイル名 seq は `__RESTART__` でリセット衝突するため不使用）、同一 Order の
  複数 run は `LastWriteTimeUtc` 最大＝最新を選択、壊れた JSONL 行はスキップ、未捕捉時は空表示。
  表示は redact 済みテキスト、巨大ログは上限超過を明示（サイレント切り捨てなし）。kernel 公開 API は不変・
  テレメトリは read-only 消費のみ。新規テスト `tests/operator/LogViewer.tests.ps1`。
- modules/standard/wallpaper_config v1.1.0 → v1.2.0 (TM t-0038): キッティング向けに堅牢化。
  (1) Type=Image の画像を相対/絶対を問わず `C:\Windows\Web\Wallpaper\fabriq\` へ正規化コピーし、
  レジストリ/SystemParametersInfo にはコピー後のローカルパスのみを書き込む（USB を抜く/再起動/
  ドライブレター変更で壁紙が消える問題を解消）。コピーは SHA256 一致でスキップ（冪等）。
  (2) キッティング後に作成される新規ユーザーへの反映は **Active Setup**（初回ログオン1回・各ユーザーに
  `SystemParametersInfo` で再適用するスクリプトを `C:\ProgramData\fabriq\` へ配備し HKLM 登録）で行う。
  既定プロファイル `NTUSER.DAT` の `Control Panel\Desktop\WallPaper` を書く方式は Windows 10/11 では
  初回ログオン時にテーマエンジンが上書きするため新規ユーザーに反映されない（実機で確認）ことから、
  テーマ適用後に走り壁紙が変更可能なまま残る Active Setup を採用。既存の現在/次回ログオンユーザー反映は維持。
  複数 Image 時は最後に適用した壁紙を新規ユーザーへ反映。(3) Desktop Spotlight（背景自動切替）が
  静的壁紙より優先されるため、壁紙適用前に `DesktopSpotlight\Settings\EnabledState=0`(REG_DWORD) を
  現在ユーザー HKCU と既定プロファイル hive（`reg load`/`unload`）へ書き込んで無効化（EnabledState は
  テーマ管理外の通常設定のため既定 hive 書込が新規ユーザーに継承される）。(4) Post-Apply Verification を実装
  （Spotlight 値 + コピー先存在 + 現在ユーザーの WallPaper 値読み返し + Active Setup 登録確認）し `-Verified` を返す。
  Active Setup 登録失敗・Spotlight 書込失敗は degrade（Verified=FAIL + メッセージ）、hive unload 失敗は
  ntuser.dat ロック残りで Fail に倒す。§8 ガードとして leaf を
  `Test-FabriqSafePathComponent` で検証 + 解決後 dest がベース配下であることを確認。REQUIRES_KERNEL
  2.0.0 → 3.5.0（新規公開 API 依存 `Test-FabriqSafePathComponent`（since 3.5.0）。§G。Active Setup 登録は
  内部関数 `Register-FabriqActiveSetup` を使用）。kernel 公開 API サーフェスは不変。
- dev/build_preset_patch.ps1: 各モジュールの `preset.csv`（UI ドロップダウン定義）だけを
  ミラーした狭いパッチフォルダ（`Apply-Presets.ps1` + README 同梱）を生成するターゲット型
  パッチビルダーを追跡に追加。`build_framework_patch.ps1`（全ツリー型）の単一アーティファクト
  版カウンターパート。`preset.csv` は framework whitelist 済みでターゲット上書き安全。
- apps/fabriq_ios v0.6.1 → v0.7.0 (TM t-0035): ModuleConfig のスキーマ自動検出を一般化。
  `*_list.csv` が無いモジュールでも、`module.csv`/`preset.csv` を除く単一の `*.csv` に
  フォールバックして `module <name>` → `set <col> <val>` で設定実行できるようにした
  （例: `domain_join` の `domain.csv`、`driver_config` の `driver.csv` 等）。カタログの
  文字列エントリのまま動くため追加登録は不要。CSV が 2 件以上ある場合は曖昧として未解決の
  まま（従来どおり JSON の明示 `csv` 上書きが必要）で、マルチ CSV モジュールが誤解決しない。
  `*_list.csv` を持つ既存 62 モジュールはフォールバック不到達で挙動不変。kernel 公開 API
  不変・REQUIRES_KERNEL 据置。
- apps/fabriq_ios v0.5.0 → v0.6.0 (TM t-0031): Cisco IOS 風の `ping` / `traceroute` を実装（User EXEC /
  Privileged EXEC、`do ping` / `do traceroute` も可）。Windows の ping.exe/tracert.exe は使わず
  ICMP（System.Net.NetworkInformation.Ping、traceroute は PingOptions.Ttl を 1→30）で IOS の
  既定値・出力を再現: ping=5 回 / 2s / 100-byte で `!`(応答) `.`(timeout) `U`(unreachable) +
  "Success rate is N percent (r/s), round-trip min/avg/max = a/b/c ms"、traceroute=hop あたり
  3 プローブ / 3s / max TTL 30 で各 RTT を "N msec"、無応答は `*`。中断は Ctrl+C ではなく
  各プローブを非同期発行して Esc キーをポーリング検出（"Type escape sequence to abort." が
  実機能、シェルは落ちない）。引数なしは `% Incomplete`、名前解決失敗は `% Unrecognized host
  or address`。kernel 公開 API 不変・REQUIRES_KERNEL 据置。
- apps/fabriq_ios v0.4.1 → v0.5.0 (TM t-0034): `reload` をスタブから本実装。Cisco 風の
  `Proceed with reload? [confirm]` 確認（Enter / y で続行、それ以外で中止）→ 再起動後に
  `Fabriq_IOS.exe` を立ち上げ直す HKLM RunOnce を武装（カーネルの `FabriqAutoStart` と衝突
  しない別名 `FabriqIosAutoStart`）→ RESTART syslog + manifesto のシュルキティニスム演出を
  間を取って流す → `Restart-Computer -Force`。RunOnce 武装に失敗した場合は fail-closed で
  再起動せず中止（IOS が戻れない状態で reboot しない）。RunOnce は次回ログオン時に 1 度だけ
  発火するため、autologon 設定済みなら自動復帰、未設定ならログオン後に IOS が起動する
  （autologon の自動設定は対象外）。`do reload` も同じ確認・再起動経路を通る。IOS はステート
  レスのため復帰は fresh 起動でカーネル resume_state は使わない。kernel 公開 API 不変・
  REQUIRES_KERNEL 据置。
- apps/fabriq_ios v0.3.5 → v0.4.0 (TM t-0030): Cisco IOS 風の `do <EXEC command>`
  をコンフィグ系モード（GlobalConfig / InterfaceConfig / ModuleConfig）に追加。
  `(config)# do sh run` のように、現在のモード・コンテキスト（選択中インターフェース /
  モジュール設定）を離れずに特権 EXEC コマンドを 1 発実行できる。許可は副作用が
  モード/ライフサイクルを変えない `show` / `reload` のホワイトリスト限定で、
  `configure` / `disable` / `exit` は `% ... cannot be run ... with 'do'` で拒否
  （モード遷移・シェル終了の混入を防止）。`do` は REPL で厳密一致のみ介入し
  リゾルバ語彙には載せない（略語化・ディスパッチャ漏れ回避）。help にも表示。
  Tab 補完への候補追加は次段（範囲外）。kernel 公開 API 不変・REQUIRES_KERNEL 据置。

### Changed
- dev/launcher/Launcher_IOS.cs (Fabriq_IOS.exe 再ビルド): .exe 起動時のブートストラップ
  コンソール（conhost 待機窓）を最小化起動に変更（`WindowStyle = Minimized`）。この窓は
  自己 spawn ガードを実行して子シェルの終了を待つだけで、従来は対話シェルの隣にブランクの
  待機窓として表示されていた。対話シェル（子プロセス）は従来どおり通常表示・フォーカスで開く。
  ランチャ経路のみの変更で、operator ダッシュボード（in-process `& $appPath`）経路は無影響。

### Removed
- Deploy.bat (TM t-0042): USB→対象 PC デプロイツールを廃止（運用で一度も使用しておらず不要）。
  `source_media.id`(MediaSerial の Priority 2)の唯一の生成元だったが、消費側は
  `Get-VolumeSerial` フォールバック付き(common.ps1 / main.ps1)のため MediaSerial に影響なし
  (未使用環境では元々フォールバック経路)。README / KERNEL_API.md(§I 対象パス) /
  dev/build_framework_patch.ps1 の参照と common.ps1 の Priority 2 コメントを整理。
  先行の t-0042 /MIR purge 修正(d11420b)はファイル削除により moot。

### Security
- kernel/common.ps1 `Reset-FabriqState` (TM t-0052): セッション切替時に**前の顧客の
  マスターパスフレーズがプロセスメモリに残存**する漏れを修正。`Reset-FabriqState` は
  「全インメモリセッション状態をリセット」する関数だが、env var(SELECTED_*/PIN 等)・
  SessionInfo・履歴は消す一方、**ENC: CSV 秘密の復号鍵 `$global:FabriqMasterPassphrase`
  を消していなかった**。唯一の呼出元 NewSession(main.ps1:1907) は確定時に新パスフレーズで
  上書きするが、**新セッション設定をキャンセルすると旧顧客のパスフレーズが残留**（B2B/B2G
  多顧客での機密残留）。`$global:FabriqMasterPassphrase = $null` を Reset のクリアに追加。
  確定経路は上書き済で無害・キャンセル経路の漏えいのみ解消。意図的保持でないことを呼出元
  flow・t-0022 差分・関数 docstring(「Resets ALL in-memory session state」)で確認済。
  ResumeState.tests.ps1 の Reset クリアリスト AST 契約にパスフレーズクリアを追加。
- kernel/common.ps1 `Test-FabriqProtectedPath` (TM t-0041): 破壊的削除ガードの
  バイパスを修正。保護ルート一覧はドライブレター形（`C:\...`）だが
  `[IO.Path]::GetFullPath` が `\\?\`（拡張長）・`\\.\`（device）・`\\?\UNC\` /
  `\\host\c$`（UNC 管理共有）プレフィクスを保持するため、`\\?\C:\Windows` や
  `\\localhost\c$\Windows` 等が `IsSafe=$true` となり、caller（file_delete /
  history_destroyer）が `Remove-Item -Force -Recurse` で保護ルートを再帰削除し得た
  （PS5.1 で実測確認。AutoPilot では確認 auto-Y のため本ガードが唯一の砦）。修正は
  評価前に `/`→`\` 正規化のうえ device/拡張長・UNC を純文字列で fail-closed ブロックし、
  GetFullPath 後がドライブレター形（`^[a-z]:\`）でなければブロック（多層防御）。
  device/UNC 判定は文字列のみで既存のワイルドカード leaf 機能に非干渉。キッティングの
  削除対象は常にローカル `X:\...` のため誤検出ゼロ。8.3短縮名は GetFullPath が展開し既に
  捕捉済。`PathGuards.tests.ps1` に全バイパスベクタ（forward-slash/混在含む）回帰を追加。
  公開 API 署名・戻り値形不変。
- kernel/common.ps1 (Write-ExecutionHistory): 実行履歴 CSV / HTML チェックリストの
  Message 欄に host PIN が混入した場合に備え、telemetry と同じハードリダクト
  （SELECTED_PIN → [REDACTED]）を CSV エスケープ前の単一チョークポイントに追加
  (TM t-0029(1))。能動漏えいは未確認だが多層防御。納品物の性質上 PC 名・管理番号は
  平文のまま（仕様）。kernel 内部実装（KERNEL_API §6）のため PATCH 相当・公開 API 不変。
- kernel/common.ps1 (Save-/Load-ResumeState): 別 PC の resume_state.json を共有メディア
  経由で持ち込んだ際の誤再開を防止 (TM t-0029(4))。Save が書き手 PC の HardwareUniqueId
  （BIOS SN / MAC 由来・ホスト名変更を跨いで安定）を記録し、Load が現在値と照合。
  両側が非空かつ相違のときのみ拒否（Show-Error + return $null）し、ファイルは削除しない
  （他 PC の正規 state を破壊しないため）。HardwareUniqueId を持たない旧 state は照合スキップ
  で後方互換。新規テスト ResumeState +6 / Write-ExecutionHistory +3。

### Fixed
- kernel/main.ps1 を純 ASCII 化（非 ASCII 12箇所: em-dash `—`→`-`、矢印 `→`→`->`、
  集合記号 `∩`→`intersect`。コメント11 + ログ文字列1）。BOM 無し UTF-8 ファイルに非 ASCII が
  混在しており、既定 ANSI が CP932 でないロケール（CI の en-US ランナー等）で PS 5.1 が文字列リテラル内の
  em-dash を `"` 化けと誤読 → 文字列を早期終了 → `main.ps1` パース不能となり、AST 抽出する kernel テスト
  3本（Invoke-BatchExecution / Set-SelectedHostEnvironment / Invoke-WindowsUpdateLoop）が CI で失敗していた。
  ロケール非依存でパース安定。制御フロー・公開 API・ログ挙動は不変（句読点のみ）。
- kernel/main.ps1 FlexProfile 右クリック「Mark as Pending (reset state)」が即座に反映されない
  バグを修正 (TM t-0080)。`ResetState` ハンドラは history.csv と `$script:ExecutionResults` を
  Pending 化していたが、ダッシュボードのステータス合成で**最優先（最後に上書き）される
  `$script:LastBatchResults`** を更新していなかったため、直前バッチの古いステータスが history の
  Pending を上書きし、リセットが見えなかった（別モジュール実行で `LastBatchResults` が作り直されて
  初めて反映）。`ResetState` 分岐に、該当 Order の `LastBatchResults` エントリを Pending へ in-place
  更新する1段を追加。新規状態なし・公開 API 不変。コード上で再現確認 → 修正後即反映を harness で検証。
- kernel/main.ps1 Invoke-BatchExecution `__RESTART__` (TM t-0045): RunOnce 登録失敗時の
  **fail-open を fail-closed に修正**。`Register-FabriqRunOnce` が `$false`（Fabriq.exe 不在 /
  HKLM RunOnce 書込例外）を返すと、Error 記録後に `continue` してバッチ foreach の次要素
  （＝**再起動後に走る予定のモジュール群**）を**再起動せず同一セッションで実行**していた。
  hostname 変更後の domain join 等が旧システム状態で走り誤設定の恐れ。`continue` → `break`
  に変更し、`Show-Error` で「restart aborted・残りスキップ」を明示。残りモジュールは実行せず
  自然完了経路で finalize（Error 記録済）して返る。**正常系（RunOnce 登録成功 → 再起動 →
  resume）は完全に不変**（変更は登録失敗ブロック内に閉じている）。FlexProfile ダッシュボードの
  RestartNow(main.ps1:901) は `continue`=ダッシュボード復帰で元から fail-closed のため不変。
  Invoke-BatchExecution.tests.ps1 の旧 fail-open ピン留めを fail-closed 契約へ更新。
- modules/standard/evidence_config v1.8.0 → v1.8.1 (TM t-0050): Section 29（Memory Slots）が
  DIMM の `PartNumber`/`SerialNumber` null で `.Trim()` 例外 → セクション失陥していた問題を修正。
  `Win32_PhysicalMemory` の PartNumber/SerialNumber は **はんだ付け LPDDR ノート PC・一部
  Hyper-V/OEM SMBIOS** で null になり、`($m.PartNumber).Trim()`（evidence_config.ps1:2439-2440）が
  Export-Csv より前の foreach 内で throw → 外側 catch で Section 29 が `Failed` + `$failCount++` →
  (1) `29_MemorySlots.csv` が**生成されず欠落**、(2) `$failCount` が `New-BatchResult -Fail` に入り
  **evidence_config モジュールが Partial/Fail として記録**（納品に失敗フラグ）。修正は null 安全な
  文字列キャスト `"$($m.PartNumber)".Trim()` / `"$($m.SerialNumber)".Trim()`（Section 10/22/33 と
  同方針）。null → 空欄、非 null 値の trim 挙動は不変（実測確認）。Section 29 内で null 無防備なのは
  この 2 行のみ（他フィールドは null 耐性あり）。
- modules/standard/ssid_config v1.0.0 → v1.0.1 (TM t-0051): WLAN 可用性判定
  (ssid_config.ps1:47)の正規表現から冗長な日本語リテラル `プロファイル` を削除し、
  コメント内の em-dash 3 箇所を ASCII 化してファイルを純 ASCII 化（§7 英語オンリー準拠・
  BOM 不要・check_ps1_encoding の JP-NO-BOM 積み残し 5→4）。BOM 無し UTF-8 を JP CP932 で
  読むと `プロファイル` が mojibake する encoding fragility を解消。**挙動は不変**: 英語
  キーワード `Wi-Fi|Wireless|WLAN|Profile`（`netsh wlan show profiles` 出力のインターフェイス
  名 `Wi-Fi` 等）がマッチを担い、`プロファイル` は実運用で判定を決めていなかった（JP 環境で
  SSID 配布が正常動作していた実績と整合）。当初の監査(t-0051)が想定した「WLAN 検出が壊れる」
  機能バグは実機では非該当で、本件は §7/encoding hygiene として対応。
- kernel/common.ps1 `Import-ModuleCsv` (TM t-0044): 全行 Disabled / Segment 不一致で対象ゼロの
  CSV が、本来 Skip であるべきところを **偽 Error** にしていた systemic バグを修正。原因は
  `return @()` が PS5.1 で呼出側スカラ代入時に `$null` へ unroll され、各モジュールの
  `if ($null -eq $items) { Error }` が発火、`if ($items.Count -eq 0) { Skipped }` が到達不能
  死コード化していたこと（実測確認）。出荷 `delete_list.csv`（全行 Enabled=0）で file_delete が
  箱出しで偽 Error を返すなど、`-FilterEnabled` を使う約 58 モジュールに波及。修正は `return @()`
  → **`return ,@()`**（有効ゼロ／Segment ゼロの 2 箇所）で空配列を呼出側へ保持し、既存の
  `Count -eq 0 → Skipped` 分岐を一斉に復活（モジュール側は無変更で改善）。真のロード失敗は
  従来どおり `$null` → Error を維持し、両者を区別可能化。KERNEL_API.md §1.2 に戻り値契約を明文化。
  `Import-ModuleCsv.tests.ps1` の旧「`$null` 潰れ」ピン留め 2 件を新契約（空配列・Count 0）へ更新。
- modules/standard/office_update v1.1.0 → v1.1.1 (TM t-0044): 上記修正で全行 Disabled 時に
  `$null` チェックを素通りして既定値で Office Update を実行してしまう経路を、明示的な
  `if ($configItems.Count -eq 0) { Skipped }` ガードで封鎖。
- modules/standard/windows_update v1.1.0 → v1.1.1 (TM t-0044): 同様に全行 Disabled 時へ
  `Count -eq 0 → Status="Skipped"`（同形ハッシュテーブル / RebootRequired=$false / InstalledCount=0）
  ガードを追加し、既定設定での WU 実行を防止（ループ消費側は Status 記録のみで再起動しない）。
- apps/fabriq_ios v0.7.0 → v0.7.1 (TM t-0036): ModuleConfig で `Enabled` カラムをオペレータ
  から隠蔽。`show` の列一覧・Tab 補完・インライン `?` の候補から `Enabled` を除外し、`show` の
  Notes からも Enabled の記述を削除（オペレータが Enabled の存在を意識しないようにする要望）。
  `Enabled` は従来どおり ephemeral 実行時に暗黙で `1` になるため明示 `set` は不要。隠蔽列は
  `$script:FabriqIosHiddenColumns`（現状 `Enabled` のみ）+ `Get-FabriqIosVisibleColumns` で
  一元管理。明示的な `set Enabled <v>` はバリデーション上は引き続き受理（隠れているだけで
  capability は削らない）。kernel 公開 API 不変。
- apps/fabriq_ios v0.6.0 → v0.6.1 (TM t-0033): `end` が config モードで効かず `>>` 継続
  プロンプトを出して `% Unknown command: end` になり privileged EXEC に戻らない不具合を修正。
  原因は `end` が PowerShell の予約キーワードのため、PSReadLine が未完成文と解釈して継続
  プロンプトを表示し、確定後のバッファが `end⏎`（埋め込み改行付き）で返ること。
  `ConvertTo-FabriqIosTokens` が空白/タブだけで分割し改行を区切りにしていなかったため、
  トークンが `end⏎` の 1 語になり語彙の `end` に一致していなかった。トークナイザが
  CR/LF も区切りにするよう修正（`end` 以外の PS キーワード衝突にも効く防御）。`exit` が
  無事だったのは完成した文として即確定されるため。なお `end` 入力時に `>>` が一瞬表示され
  Enter 2 回になるのは PowerShell キーワード由来で PSReadLine 仕様上残る（機能は正常化）。
  kernel 公開 API 不変。
- apps/fabriq_ios v0.4.0 → v0.4.1 (TM t-0031): インライン `?`（バッファに入力がある状態）で
  大量候補（`module ?` 等のカテゴリ動詞＝12〜44 件）を出した後、コマンドを確定すると候補行が
  消えずに残る不具合を修正。インライン `?` は候補をプロンプト下に書いて `InvokePrompt` で
  プロンプトのみ再描画する設計のため、確定後は短く非パディングなコマンド出力（config-mod
  突入の 2 行）が候補行を部分上書きするだけで、断片（例 `azure_ad_join_check` → `d_join_check`）
  とオーファン行が残っていた。REPL の `ReadLine` 戻り直後に `Clear-FabriqIosPendingHelpRows`
  を呼び、記録済みの候補行数ぶんを出力開始位置から全幅ブランクで消去するよう修正。候補が
  少ない `?` や空 `?`（REPL 委譲経路）は元から正常で、挙動は不変。kernel 公開 API 不変。
- modules/standard/winget_install v1.1.0 → v1.1.1 (Fixed: 偽 Success / 偽 Error の縁,
  TM t-0029(6)): winget 自己更新の unknown-exit-code 分岐で、(a) 更新前バージョンが
  読めなかった（versionBefore 空）場合に「version が変わった」判定が成立して偽 Success +
  Verified=true になり得たのを、baseline 不明時は exit code 準拠の Error に倒す
  （fail-closed）よう修正。(b) MSIX 再登録待ちのプローブ上限 6s（3×2s）を 18s（6×3s）に
  拡大し、遅いディスクでの偽 Error を解消。正常 exit code 経路（0/3010/up-to-date）は不変。
- modules/standard/ppkg_config v1.1.0 → v1.1.1 (Fixed: Phase3 再クエリの fail-open,
  TM t-0029(7)): アンインストール検証の store 再クエリ（Get-ProvisioningPackage）が
  SilentlyContinue のみで、クエリ自体が失敗すると $verifyPkg=$null → 「パッケージ消滅」
  扱いで verified に誤判定していた。-ErrorVariable でクエリ失敗を捕捉し、その場合は
  still-present と同様に pending（Success + Verified=false + 再起動後 re-run 案内）へ合流。
  absent→verified / present→pending の正常 2 経路と再起動跨ぎ契約は不変。
- modules/extended/history_destroyer v1.2.0 → v1.2.1 (Fixed: ClearRegistry 読み返しの
  fail-open, TM t-0029(8)): クリア後の値読み返しが catch{} で握り潰され、読み返し自体が
  失敗（アクセス拒否等）しても $remainingValues=0 のまま Success になっていた。
  $verdictReadable フラグで読み返し不能を Error 計上（fail-closed）に分離。読み返しが
  成功する経路（残値あり=Error / ゼロ=Success）は不変。
- modules/standard/firewall_rule_make_config v1.1.0 → v1.1.1 (Fixed: 数値プロトコルの
- modules/standard/evidence_config v1.7.1 → v1.8.0 (Added: §32 Credential Manager +
  §33 Outlook Mail Accounts, TM t-0002): fabriq_backuper の実装を evidence 向けに移植。
  §32 = CredEnumerateW で実行ユーザー vault のメタデータのみ列挙（32_Credentials.csv。
  CredentialBlob は読み取りも記録もせず、復号 API は不使用。DPAPI 制約により対象は
  構造的に実行ユーザーのみで SourceUser 列に明記。OS ノイズは除外せず IsSystemNoise
  フラグ。空 vault はヘッダーのみ CSV で Success）。§33 = Office {16.0,15.0} Outlook
  Profiles レジストリのメタデータ走査（33_OutlookAccounts.csv + 33_OutlookDataFiles.csv。
  Resolve-HkcuRoot でログオン中ユーザーへ redirect し読んだハイブを SourceUser 列に
  自己記述。POP3/IMAP/SMTP サーバ・ポート・SSL と配信先 PST の 3 段解決
  〔EntryID バイナリスキャン→ファイル名一致→単一候補〕。Password 系レジストリ値は
  存在確認すら行わない。Profiles キー不在は intrinsic Skipped、アカウント単位の
  読取失敗は Partial 降格で CSV は書き切る）。manifest schemaVersion 1 据置
  （セクション ID 追加は EVIDENCE_MANIFEST.md §4.1 前方互換ルールの範囲内、
  evidence_manager は未知セクションを raw シートへ自動出力）。

### Fixed
- modules/standard/firewall_rule_make_config v1.1.0 → v1.1.1 (Fixed: 数値プロトコルの
  偽 MISMATCH, TM t-0028(1)): バリデーションは 0-255 の数値 Protocol を許可するのに
  正規化 switch が 6→TCP/17→UDP のみで、Protocol=1(ICMPv4)/58(ICMPv6) の行は作成成功
  なのに post-apply 検証が偽 FAIL・再実行の already-exists 照合も偽 MISMATCH → Error
  になっていた。switch に 1→ICMPv4/58→ICMPv6 を追加（Test-CreatedRule 共用のため
  両経路が同時に解消）。その他の数値は OS も数値で読み返すため不変。
- modules/standard/system_finalize v1.0.0 → v1.0.1 (Fixed: regsvr32 の exit code 不問の
  偽成功, TM t-0028(2)): Start-Process を -PassThru なしで起動しており、/s（サイレント）
  で失敗ダイアログも出ないため regsvr32 非 0 終了が無条件 Success 計上されていた。
  -PassThru + ExitCode 検査で非 0（$null 含む fail-closed）を Error 計上に変更。
  Phase A 失敗時に後続 Phase B-D が続行する既存設計は不変。
- modules/standard/restore_point v1.1.0 → v1.1.1 (Fixed: baseline の列挙順依存,
  TM t-0028(3)): 読み返し検証の baseline が Select-Object -Last 1
  （WMI 列挙順は契約上非保証）で、過小 baseline だと過去の同名復元ポイントが
  「新規作成」として偽 PASS し得た。Measure-Object -Maximum による最大 SequenceNumber
  に変更。復元ポイント 0 件時の baseline=0 は不変。
- modules/standard/storeapp_config v1.0.0 → v1.0.1 (Fixed: Sort 内 [int] 直キャストの
  モジュール即死, TM t-0028(4)): No 列が空欄/非数値の行が 1 つでもあるとキャスト例外で
  モジュール全体が落ち、全アプリ削除が不実行になっていた。[int]::TryParse 化
  （script_looper と同パターン）でパース不能行は警告 1 回 + 末尾送りで処理継続。
  正常 CSV の並び順は不変。
- modules/standard/generic_process_runner v1.0.0 → v1.1.0 (Fixed: TimeoutSec=0 時の
  WaitProcessName ポーリング無限化を既定上限で封鎖, TM t-0027(A-2)): Guide は
  「TimeoutSec はポーリングフェーズにも適用（無限ハング防止）」と約束するが、0/空欄では
  while($true) が無限化していた（出荷サンプル CSV の Office Update 行がまさにこの構成）。
  TimeoutSec=0 のときポーリングフェーズのみ既定上限 3600 秒を適用 — 到達時は対象プロセスを
  **強制終了せず**（正当に遅いインストーラの誤殺防止）、実行継続のまま Error 計上して
  operator / ErrorMode に判断を渡す。明示 TimeoutSec の kill 挙動と、本体 Wait-Process の
  無制限待機（GUI 操作待ちの文書化済み仕様）は不変。Guide.txt に既定上限を明記。

### Security
- modules/standard/partition_config v1.1.0 → v1.1.1 (Security: RAW 判定の $null fail-open を
  封鎖, TM t-0027(A-1)): レター使用中の判定（Get-Partition/WMI）と RAW 判定（Get-Volume）が
  別プロバイダのため、「Get-Partition は成功・Get-Volume だけ一時失敗」の窓で $null が
  RAW 扱いされ、健全なデータ入りボリュームが Format-Volume に流れ得た（再監査 2026-06-12
  の敵対レビューで検出、v1.1.0 の self-heal 導入時に混入）。$null = 読取不能は Error
  （format 不実行・再実行で収束）とし、RAW は「ボリュームオブジェクト実在かつ FS 無し」の
  肯定的シグナル必須に変更。本物の RAW self-heal と健全 Skip の挙動は不変。
- kernel/common.ps1 + kernel/main.ps1: SELECTED_PIN が resume_state.json に平文で
  再起動を跨いで残留する非対称を解消 (TM t-0022(1)): パスフレーズは DPAPI 保護・
  テレメトリは PIN を hard-redact 済みの中、resume 経路だけ素通しだった。
  Save-ResumeState の HostEnvironment スナップショットから SELECTED_PIN を除外し、
  既存の Protect-PassphraseForResume（DPAPI LocalMachine）で `ProtectedPin` フィールド
  として保存（暗号化失敗時は Warning + 平文フォールバックなし = fail-closed）。
  main.ps1 の resume 復元で復号して env へ再設定。旧形式ファイル（平文 PIN 入り
  HostEnvironment）は Restore-HostEnvironment が従来どおり復元（後方互換）。
  状態 JSON スキーマ変更 = 公開 API 不変（KERNEL_API.md 更新なし、§B PATCH 相当）。
- kernel/common.ps1: Reset-FabriqState の環境変数クリアリストに SELECTED_PIN /
  FABRIQ_WORKER_NAME / FABRIQ_SEGMENT を追加 (TM t-0022(2)): Refabriq/NewSession 後も
  前ターゲット PC の PIN 等がプロセス環境に残存していた。WORKER_NAME は直後の
  Initialize-Session 強制再選択で再設定される。

### Added
- tests/kernel/ResumeState.tests.ps1: SELECTED_PIN 保護の回帰テスト 6 件追加
  （平文不在 / スナップショット除外 / DPAPI round-trip / 空時の ProtectedPin 省略 /
  旧形式平文 PIN の互換復元 / Reset クリアリストの AST 契約）。スイート 266 → 272。

### Fixed
- modules/standard/test_harness_config v1.0.0 → v1.0.1 (Fixed: retry_success シナリオの
  DefaultAsync 非互換と Error+Verified=true の矛盾を修正, TM t-0026): (1) FailFirstN の
  試行カウンタが $global:FabriqTestHarnessState（プロセス内 global 前提）で、DefaultAsync
  の子 Runspace では実行ごとに使い捨て → attempt が常に 1 で retry_success が永遠に
  成功しない（auto-retry 15 連続 Error の実機報告で発覚。kernel のリトライ機構自体は正常）。
  プロセススコープ環境変数 FABRIQ_TESTHARNESS_* に移設 — 同一プロセスの全 Runspace で共有、
  レジストリ非接触、プロセス終了で消滅（ターゲット PC 残留物ゼロ）。(2) FailFirstN の
  forced-fail が CSV の成功時用 Verified 値（true）をそのまま集約し Error+Verified=PASS
  という実モジュールであり得ない組み合わせを生んでいた → forced-fail 時は "false" を
  積む（リトライ系列が Error+VF → Error+VF → Success+Verified=true と自然になる）。
- modules/standard/printer_driver_config v1.1.1 → v1.1.2 (Fixed: Driver Store 削除失敗時の
  虚偽サマリ行を修正, TM t-0023(5)): pnputil /delete-driver が失敗（INF 共有等）しても
  サマリが「Store: oemNN.inf deleted」を緑表示していた。exit code から $storeDeleted を
  追跡し、失敗時は黄「NOT deleted (in use by another driver?)」+ Message に
  "(store cleanup skipped)" 付記。Status は Success のまま（Store 削除は共有 INF で失敗
  して当然の best-effort フェーズのため、Fail 化は正当ケースの偽 Fail になる）。
- modules/standard/volume_config v1.0.0 → v1.0.1 (Fixed: 有効 0 件時の偽 Error を修正,
  TM t-0023(4)): -FilterEnabled 後の 0 件チェックが無く @($enabledItems)[0] が $null →
  「Invalid Volume value」Error になっていた。テンプレート標準の
  Skipped("No enabled entries") ガードを挿入。
- modules/extended/desktop_icon_config v1.0.0 → v1.0.1 (Fixed: desktop_icon_backup の
  到達不能状態を解消, TM t-0023(3)): module.csv で backup のみ Enabled=0 だったため、
  メニューにもプロファイル解決（Resolve-ProfileModules はレジストリ未登録行を invalidPaths
  扱い）にも乗らず、Master_Config02 の Order 40 参照がサイレント未実行だった。意図的な
  無効化だったが「これだけ無効も変」とのユーザー判断で Enabled=1 に変更（メニューの
  Desktop カテゴリに 1 項目追加、コード変更なし）。
- modules/standard/wallpaper_config v1.0.0 → v1.1.0 (Fixed: HKCU リダイレクト時の偽 Success
  と昇格管理者への誤適用を修正, TM t-0023(2)): SystemParametersInfo はセッション API のため、
  別管理者で昇格した実行（Redirected=true）では SPI が昇格管理者のデスクトップに適用され
  （SPIF_UPDATEINIFILE が WallPaper 値を管理者の HKCU に書く）、対象ユーザーはスタイル値
  のみで壁紙未設定のまま Success、かつ管理者自身の壁紙が書き換わる副作用もあった。
  Redirected 時は SPI をスキップし、WallPaper パスを対象ユーザーの hive に直書きする
  staged 適用（次回ログオンで Explorer が反映、メッセージに "staged ... applies at next
  logon" 明示）に変更。SolidColor 行も同様に SPI スキップ（レジストリ書込は元々対象 hive
  向けで完結）。非リダイレクト時の経路は既存文を else 側に温存し挙動完全不変。
- modules/standard/sysprep_config v1.1.0 → v1.1.1 (Fixed: unattend.xml の生埋め込みと
  SetupComplete.cmd の UTF-8 BOM を修正, TM t-0023(1)): (1) CSV 由来の値（AdminPassword /
  ComputerName / TestUserName / OOBE 値 / generalize 値、計 7 箇所）が無エスケープで XML に
  連結され、& < > を含むパスワードで不正 XML → OOBE 停止のリスクがあった。ssid_config と
  同じ [System.Security.SecurityElement]::Escape を全挿入点に適用（XML パーサが復号する
  ため適用値は CSV と同一、特殊文字なしの既存 CSV では出力バイト不変）。
  (2) SetupComplete.cmd の -Encoding UTF8（BOM 付き）→ Default（ANSI）に変更 — cmd.exe は
  UTF-8 BOM をスキップせず 1 行目（@echo off）が必ず化ける（開発機で実証: BOM 付きは
  1 行目エラー + echo オン、2 行目以降は実行継続 = 従来実害が顕在化しなかった理由）。
  ANSI はシステムコードページ（日本語 Windows = CP932）で日本語アクションパスも保全。
- modules/extended/userdata_backup v0.1.0 → v0.1.1 (Fixed: 0 件バックアップが Verified PASS
  になる検証穴を修正, TM t-0020(5)): Step 5.6 の per-entry 検証が Skipped エントリを素通り
  するため、全ソース欠落（別プロファイル指定ミス・ドライブ未マウント等）で 0 ファイルの
  バックアップが PASS 表示だった — 「PASS = 旧 PC を初期化してよい」と読まれると不可逆の
  データ喪失につながる最重量の偽 PASS。実バックアップ 0 件（全エントリ Skipped）のとき
  VERIFY FAIL「no data was backed up」を加算し Verified=false に。一部欠落は設計どおり
  PASS のまま（日常ケースで、warnings / manifest missingSource / Skip 数で可視化済み）。
  userdata_restore は不変更。
- modules/standard/acl_config v1.0.0 → v1.0.1 (Fixed: 個別フェーズ失敗の偽 Success と
  manifest の幻エントリを修正, TM t-0020(9)): (1) backup/restore とも個別フェーズ
  （非継承サブディレクトリの icacls /save / /restore）の失敗が Warning + 内部カウンタのみで
  item は無条件 Success だった — 個別失敗は「継承伝播による非継承 ACL の上書き」を復元時に
  残す実害があるため、indivFail>0 の item を Fail に計上（複数 item では BatchResult が
  Partial を導出）。(2) backup の manifest 追記が icacls の成否に関係なく行われ、存在しない
  BackupFile を主張する幻エントリが restore 時の not-found 警告として顕在化していた —
  成功時のみ追記に変更（当該サブツリーは Phase 1 フルバックアップに含まれており欠落しない。
  旧資産の幻エントリ入り manifest も restore 側の既存 not-found 処理で互換）。
  acl_config の Verified 除外方針（偽 PASS リスク）は維持 — 今回は Status 計上のみの修正。
- modules/standard/fabriq_app_launcher v1.0.0 → v1.0.1 (Fixed: wait モードの exit code 不問
  Success を修正, TM t-0020(10)): `-PassThru` で取得したプロセスを `$null =` で捨てており、
  アプリがクラッシュ（powershell -File は未捕捉例外で exit 1）しても「Completed」+ Success
  だった。ExitCode 判定を追加 — 0 → Success / 非 0 → Fail「App exited with code N」。
  background モード（fire-and-forget）と Skip / 起動失敗 catch は不変更。
- modules/standard/ppkg_config v1.0.0 → v1.1.0 (Fixed: ppkg_uninstall の偽 Success/偽 Skip を
  修正 — 再起動跨ぎ運用と両立する Verified ベースの正直化, TM t-0020(7)): フラグ推論の
  Phase 3 が「cmdlet 失敗 + ファイル削除成功 → Success (Cleaned up)」「cmdlet 失敗 +
  ファイル無し → Skip (Already clean)」と、ストアに登録が残ったままでも成功系を報告して
  いた。実運用は __RESTART__ 前後の 2 回実行でロック解除→実態削除を行うため、単純な
  fail-closed 化は実行①の正常な中間状態を偽 Fail 化してしまう。採った設計（案B改）:
  (1) verdict をストア再クエリに変更 — エントリ残存（cmdlet throw 含む）は
  Success + **Verified=false**「Pending - re-run after restart」（ErrorMode 非発火で
  フロー互換、checklist VERIFY 欄で可視化、Fail への自動昇格はパッケージ依存の必要再起動
  回数を決め打ちできないため仕様として持たない）/ 完遂のみ Verified=true。
  (2) ファイルロック残存時は MoveFileEx(DELAY_UNTIL_REBOOT) で削除予約 — エントリ消滅後は
  PackagePath が辿れなくなる「実態ファイル永久残留」経路（Wi-Fi キー等を含み得る）を、
  パス既知のうちに OS へ削除委任して閉鎖。モジュール Verified は pending>0 → false +
  MessageSuffix で件数明記 / 全完遂 → true / 処理ゼロ → null。
- modules/standard/winget_install v1.0.0 → v1.1.0 (Fixed: winget_update の未知 exit code
  無条件 Success と Wait-NetworkReady 無限ブロック×3 を修正, TM t-0020(6)):
  (1) winget_update の default 分岐が任意の未知 exit code を Success 扱いしていた。背景には
  「AppInstaller 自己更新が実行中の winget.exe を殺し、成功でも異常 code が返る」正当ケース
  があるため、単純な Error 反転ではなく**バージョン読み返し判定**に変更 — 実行前に
  `winget --version` を記録し、未知 code 時に再読（2 秒間隔×最大 3 回で MSIX 登録遅延を
  吸収）: version 変化 → Success + Verified=true（自己更新 kill の救済）/ 不変・読取不能 →
  Error（exit code 併記）。winget_install / winget_upgrade の exit code 処理は元々健全で不変更。
  (2) 3 ファイルの Wait-NetworkReady（無限ループ）を有界プローブ（Test-Connection 2 発 →
  Error 返却）に置換。Error は AutoPilot 既定（ErrorMode 空 = Ask）でブロッキングダイアログ
  に捕捉され、無断で次工程に進まないことを kernel 実装（main.ps1 ErrorMode 分岐）で確認済み。
- modules/standard/windows_update v1.0.1 → v1.1.0 (Changed: ネットワーク待ちを有界化,
  TM t-0020(6)): Wait-NetworkReady（無限ループ）を猶予窓方式に置換 — 10 秒間隔で最大 120 秒
  ポーリングし、未達なら既存の Error 契約（hashtable）で可視に失敗。WU はキッティングの
  根幹ゲートのため、ダイアログを出す前に 2 分粘る設計。kernel の Wait-NetworkReady 本体は
  公開 API のため据置（モジュール側の呼び出し元はゼロになった — 撤去は別途判断）。
- modules/standard/windows_license_config v1.0.1 → v1.1.0 (Fixed + Post-Apply Verification
  追加: 旧キー残留でも Success になる検証穴を修正, TM t-0020(2)): Step 6 が「Partial Key を
  持つ Windows 製品の存在」しか見ておらず、旧キーが残っているだけでも Success、読み返し
  失敗でも Success（verification pending）だった。投入キー末尾 5 桁（Get-MaskedKey が元々
  可視にする部分 = 新規露出なし）と一致する PartialProductKey の製品を探す照合に変更 —
  一致 → Success + Verified=true / 製品はあるが全不一致（旧キー残留の確定証拠）→ Error
  （expected/actual 併記）/ 製品ゼロ（WMI 読取不能）→ Success + Verified=false（install は
  throw しておらず失敗の証拠もないため）。WMI 反映遅延は 2 秒間隔×最大 3 回の再読で吸収
  （固定 Sleep 1 を置換）。windows_license_auth.ps1 は不変更。
- modules/standard/spi_config v1.0.1 → v1.1.1 (Fixed: GET 失敗時に目標値 0 の行が
  偽 SKIP（未適用のまま Skip 計上）になるバグを修正, TM t-0020(4)): C# ヘルパー GetValue
  が SystemParametersInfo の BOOL 戻り値を捨て、0 初期化バッファをそのまま返していたため、
  GET 失敗端末で「現在値 0」と誤認 → 視覚効果 OFF 系（目標値 0）の行が Skip されていた。
  戻り値 false で Win32Exception（エラーコード + アクション番号）を throw するよう修正 —
  PS 側は既存の catch → null → APPLY 経路がそのまま機能（PS 側変更なし）。開発機で
  実挙動検証済み（正常 GET=実値 / 無効 GET=throw、e:\tmp\verify_spi.ps1）。
- modules/standard/restore_point v1.0.1 → v1.1.0 (Fixed: 24h スロットルで復元ポイント
  未作成でも Success になる偽成功を修正, TM t-0020(3)): Checkpoint-Computer は throttle
  抑止時に throw せず WARNING + 正常 return するため -ErrorAction Stop をすり抜けて
  Success 計上されていた。作成前に Get-ComputerRestorePoint の最新 SequenceNumber を
  記録し、作成後に「baseline 超の SequenceNumber + Description 一致」の新規ポイントを
  読み返し確認 — 見つからなければ Fail（-WarningVariable で捕捉した throttle 警告文を
  併記）。読み返し不能も Fail 側（fail-closed）。他 3 setting は変更なし。
- modules/standard/firewall_rule_make_config v1.0.0 → v1.1.0 (Fixed: 名前存在のみで
  Skipped+Verified=true を返す偽 PASS を修正, TM t-0020(1)): 冪等チェックが Name/DisplayName
  の存在だけで Skip し、CSV 編集後の再実行が古い内容のルールのまま checklist PASS になって
  いた。既存ルールに内容比較を適用 — 候補のうち 1 つでも完全一致 → Skip（真の冪等）/
  全候補不一致 → 新プラン Mismatch（差分列挙 + fail-closed で Fail 計上、preview に
  [MISMATCH] 表示）。自動再作成は不採用（DisplayName が Windows 組み込みルールと衝突した
  場合に組み込みを削除する破壊リスクのため）。比較関数 Test-CreatedRule を拡張:
  DisplayName 比較 + Get-NetFirewallPortFilter による Protocol/LocalPort/RemotePort/
  IcmpType 比較（CSV 空欄='Any' 期待、6→TCP/17→UDP 正規化）— Step 5.5 の作成後検証も
  同時に強化。全行 Skip 時の Verified=true は内容一致に裏打ちされた真の PASS になった。
- modules/standard/office_update v1.0.0 → v1.1.0 (Fixed: 更新失敗が「already up to date」
  Skipped に化ける fail-open と Wait-NetworkReady 無限ブロックを修正, TM t-0020(8)):
  (1) idle 脱出 + バージョン不変の経路に post-mortem 検死を追加 —
  `ClickToRun\Updates` キー（実機 2 台で値の実在/形式を確認、REG_SZ・端末依存）を読み、
  UpdatesReadyToApply が非 '0' → Error「staged but not applied」/
  UpdateDetectionLastRunTime がトリガ前後で不変 → Error「detection did not run」/
  どちらでもない（または値欠損）→ Skipped（メッセージを "No version change (treated as
  up to date)" に正直化 — 断言しない）。検出後ダウンロード中断の無痕跡クリーンアップは
  `Scenario\UPDATE\LastUpdateError`（非 '0' → Error、実機発見）で捕捉。
  (2) Wait-NetworkReady（無限ループ）を有界プローブに置換（Test-Connection 2 発 →
  失敗で Error 返却、domain_join と同パターン）。
  (3) 待機ループの Signal 3 が「Scenario キーの存在 = 実行中」と誤解釈しており、完了後も
  恒久残留するキー（実機確認: 初回 ODT インストールの INSTALL シナリオが
  TASKSTATE_COMPLETED 全件で残存）のため idle 脱出が到達不能 → 更新無し実行が毎回
  60 分タイムアウトの偽 Error だった。状態認識型 `Test-C2RScenarioActive`（TasksState に
  COMPLETED/FAILED/CANCELLED 以外があるときのみ active、未知状態は active 扱いで
  タイムアウトが防壁）に置換。実機ポーリング 750 秒継続の現象報告で発覚。
- modules/standard/partition_config v1.0.0 → v1.1.0 (Fixed: RAW ボリュームの自己修復不能と
  preview/実行の重複排除キー不一致を修正, TM t-0019④):
  (1) New-Partition 成功 + Format-Volume 失敗の半端状態（レター付き RAW）が、再実行で
  「already exists」永久 Skip になり修復不能だった。already-exists 分岐を 2 分割: 健全な
  ボリューム（FS あり）は従来どおり Skip（CSV と FS が違っても再フォーマットしない =
  データ保護、不一致は検証が警告）/ RAW・ボリューム無し（FS が無い = データも無い半端状態）
  のみ Format-Volume を再試行する安全な self-heal。
  (2) preview の shrink 重複排除が SourceDriveLetter のみで、Phase A・検証の letter+size
  キーとズレていた（同一レター異サイズの 2 行が preview に 1 件しか出ないのに実行は 2 回
  shrink）。preview を同一キーに統一（通常の 1 レター 1 行構成では出力不変）。
- modules/standard/autologon_config v1.0.0 → v1.1.0 (Fixed + Post-Apply Verification 追加:
  stale パスワード/ドメインでも Skipped になる冪等判定を修正, TM t-0019③): 冪等チェックが
  AutoAdminLogon + DefaultUserName + Count のみで、(1) CSV パスワード修正後の再実行が
  Skipped になり誤った旧 DefaultPassword のまま次回ブートの autologon が失敗 (2) 別構成が
  残した stale DefaultDomainName をローカルアカウント設定時に放置（STALEDOMAIN\user での
  ログオン試行になる）していた。冪等判定を 5 要素完全一致（AutoAdminLogon / User /
  **Password(-ceq)** / **Domain 整合（CSV 空 = レジストリも空）** / Count≥1）に強化し、
  一致時のみ Skipped + Verified=true。CSV Domain 空のとき DefaultDomainName を明示クリア。
  設定後の 5 要素読み返し検証を `-Verified` で返却（Partial/Success 両経路）。
- modules/standard/odt_config v1.0.0 → v1.1.0 (Fixed: インストール成功後の再実行が
  「既存 Office 検出」Error になる冪等性違反を修正, TM t-0019②): 事前チェック (f) が
  C2R Office の存在だけで abort していたため、本モジュール自身が入れた Office で再実行が
  恒久 Error だった。検出 ProductReleaseIds（実機確認: M365 Apps for Business =
  "O365BusinessRetail"）と、全有効エントリの ODT XML から収集した Product ID の union を
  セット比較: **完全一致 → Skipped + Verified=true** / 部分一致・余剰・XML パース不能 →
  従来どおり fail-closed Error（検出値と目標値の両方を明示）。検出側は ".<数字>" 版
  サフィックスを防御的に正規化（内部キー名 "O365BusinessRetail.16" の装飾クラス対策）。
  比較粒度は Product ID のみ（言語/チャネル差は対象外、コメントに明記）。
- modules/standard/domain_join v2.0.0 → v2.1.0 (Fixed + Post-Apply Verification 追加:
  参加済み再実行の偽 Error を修正, TM t-0019①): 参加済みチェックが無く、プロファイル再実行で
  `Add-Computer` が「既に参加済み」throw → 本物の参加失敗と区別不能な Error になっていた。
  Win32_ComputerSystem による冪等性チェックを DNS チェックより前に追加（参加済みならネットワーク
  不通でも即判定）: 対象ドメインと一致(-ieq) → Skipped + Verified=true / **別ドメイン参加済みは
  fail-closed の Error**（現在値と目標値を明示。CSV と実態の矛盾を operator に丸投げしない）。
  Join 成功後の読み返し検証（PartOfDomain + Domain 一致）を `-Verified` で返却。
- modules/standard/reg_hklm_config v1.1.0 → v1.1.1 / modules/standard/reg_hkcu_config
  v1.1.0 → v1.1.1 (Fixed: DWORD ≥ 0x80000000 が適用不能 + Default ハイブ unload 失敗の
  fail-open, TM t-0021):
  (1) 書込側の `[int]` キャストで DWORD ≥ 2^31（ポリシー頻出の 4294967295=0xFFFFFFFF 等）と
  Int32 超の QWORD が必ず throw = 恒久 Fail で設定を出荷できなかった。さらに**比較側**
  （Test-RegistryValueMatch）も `[long]$currentValue` 比較のため、0xFFFFFFFF は registry から
  Int32 の -1 として読み返されて恒久不一致 — 既に正しい値でも冪等チェック不発+検証が偽 FAIL
  だった。`ConvertTo-RegistryDWordValue` / `ConvertTo-RegistryQWordValue` ヘルパーを両モジュール
  に追加（10進 / 0x16進 / 負数リテラル受理、unsigned 域は BitConverter でビット等価の
  Int32/Int64 へ — .NET registry の DWORD=Int32 格納仕様に整合）し、書込 2 箇所と比較 2 箇所を
  置換。出荷コードの AST 抽出検証 14 アサーション全 PASS（境界値・読み返し照合・throw 系）。
  (2) reg_hkcu_config / reg_hkcu_delete の Default ハイブ unload が 2 回試行後の最終失敗でも
  Show-Error のみで Status=Success だった（ntuser.dat ロック残置は後続 sysprep CopyProfile /
  新規プロファイル作成を壊す）。`$hiveUnloadFailed` で summary を Fail+1 + MessageSuffix
  "(hive unload FAILED - ntuser.dat may remain locked)" に降格（config 側は Verified=false も強制）。
  正常系・リトライロジック・reg load 側の判定（元から健全）は不変。

## [3.5.0] - 2026-06-11

### Removed
- kernel/common.ps1 + kernel/ps1: deprecated な旧 Status Monitor を予定どおり撤去 (TM t-0008 /
  KERNEL_API.md §6 で 3.4.0 から削除予定宣言済み): `Show-MonitorFailureDialog` /
  `Start-StatusMonitor` / `Stop-StatusMonitor`（common.ps1 205 行）と
  `kernel/ps1/status_monitor.ps1` / `kernel/ps1/art_display.ps1`（参照元は status_monitor のみ、
  Art パネルは execution_toolbar に移植済み）を削除。Exit-Fabriq / Refabriq の呼び出しは
  `Remove-StatusFile`（status/pulse ファイル掃除）に置換。機能損失なし
  （3.4.0 から in-process Execution Toolbar が後継）。

### Changed
- kernel/main.ps1 起動バナー + kernel/common.ps1 HTML チェックリストフッターの版表記を
  ver2.1 → ver3.5 に同期 (TM t-0025): どちらも §I の同期対象外で 2 メジャー乖離していた。
  dev/check_version.ps1 に両者のパターン検索ベース検証を追加し再発防止
  （バナー/フッターは行番号が編集で動くため、既存の行番号方式でなく Select-String 方式）。
  Fabriq.exe (dev/launcher/Launcher.cs) の AssemblyVersion 2.1.0.0 は exe 再ビルドが
  必要なため本リリースでは見送り（次回ビルド機会に同期）。

### Security
- kernel/main.ps1: WU リブートループの AutoLogon 資格情報残置 2 経路を修正 (TM t-0011)。
  (1) `Register-FabriqRunOnce` 失敗時 — 直前に `Set-WindowsUpdateAutoLogon` が書いた平文
  `DefaultPassword` + `AutoLogonCount` をクリアせず return していた。
  (2) 再開ループ中の操作者キャンセル時 — 前回 reboot 前に WU が設定した資格情報が残置されていた。
  どちらも `Clear-WindowsUpdateAutoLogon` を通すよう修正。キャンセル経路は `LoopCount > 0`
  （= WU 自身が Set 済み）の場合のみクリアし、初回パスのキャンセルではレジストリに触れない
  （autologon_config が事前設定した正規 AutoLogon を壊さない）。成功・完了経路は不変。
- kernel/main.ps1 + apps/fabriq_operator/lib/session_form.ps1: resume 起動セッションからの
  NewSession でパスフレーズが無検証受理される fail-open を修正 (TM t-0010)。
  `$verifyTokenPath` が fresh-start 分岐内でのみ定義されていたため、resume 起動（DPAPI 復元成功）後の
  NewSession では session_form に空パスが渡り検証そのものがスキップされていた（誤パスフレーズ受理 →
  全 `ENC:` 復号失敗 → `ENC:` 生文字列が `SELECTED_*` に流入）。
  (1) `$verifyTokenPath` を Constants セクションへ移動し全経路で定義保証。
  (2) NewSession ハンドラ先頭にトークン存在ガード追加（欠損時はエラー表示で dashboard に戻る・非致命）。
  (3) session_form をトークン空/欠損 = 検証スキップから fail-closed（エラー表示で OK ブロック）に変更。
- modules/extended/history_destroyer v1.0.0 → v1.1.0 / modules/standard/file_delete
  v1.0.0 → v1.1.0 / modules/standard/profile_delete v1.0.0 → v1.1.0 /
  modules/standard/driver_config v1.0.1 → v1.1.0 (Security: 破壊的削除のパス検証ガード適用,
  TM t-0009, 各 `REQUIRES_KERNEL` 2.0.0 → 3.5.0):
  - history_destroyer / file_delete: CSV 由来 + 環境変数展開済みパスへの `Remove-Item -Recurse` が
    無ガードだった（`%USERPROFILE%` 1 個の typo でプロファイル全消し）。`Test-FabriqProtectedPath` を
    プレビュー表示と実行時の二重ゲートとして適用。ブロック行は Fail 計上（fail-closed）、出荷 CSV の
    全行（ワイルドカード行含む）は通過することを検証済み。
  - profile_delete: 空/不正 UserName で `Join-Path` が `C:\Users\` に潰れ、WMI 照合不一致 →
    孤児フォルダ経路で C:\Users 全体を再帰削除しうる穴を修正。`Test-FabriqSafePathComponent` +
    `C:\Users` 配下 strict containment でブロック（Fail 計上）。
  - driver_config (driver_export_config): CSV `model` 値が `Get-SafeModelName` を経由せず
    `..` 系でモジュール外へ脱出削除できた穴を修正。`Test-FabriqSafePathComponent` で検証
    （変換せず reject 方式 = 正当値はバイト同一で driver_import との命名整合維持）+
    削除前の driverDir 配下 containment assert を追加。
  - 全ガードは確認ゲートの外側に配置（AutoPilot 自動 Y でも有効）。

### Fixed
- dev ツール 3 点 (Fixed: 開発機保護と検査の fail-open 解消, TM t-0018):
  (1) dev/build_framework_patch.ps1 — `-PatchName` 無検証のまま `Remove-Item -Recurse` に
  到達し、`-PatchName "."` で `-OutDir`（既定: Desktop）自体を削除できた（2026-04-25 事故と
  同クラス / CLAUDE.md §8 違反）。単一パス成分検証（区切り・`.`/`..`・不正文字・末尾ドット/
  空白を拒否）+ 削除直前の OutDir 配下 containment assert を追加。
  (2) dev/check_version.ps1 — 検証対象ファイルの欠損が `[SKIP]` 扱いで exit 0（fail-open）
  だったのを `[FAIL]` + mismatches 計上に変更。
  (3) dev/check_ps1_encoding.ps1 — CP932 保存の .ps1 が UTF-8 デコードで U+FFFD 化し全検出
  レンジ外 = OK 判定になる盲点を `NON-UTF8` 分類（exit 1 対象）で解消。さらに CSV 検査
  セクションを新設: `CSV-JP-NO-BOM`（日本語 UTF-8 + BOM 無し = コンマ飲み込み列ズレの
  実害クラス、exit 1）/ `CSV-CP932`（許容 — `-Encoding Default` の両取り運用と整合）/
  `CSV-JP-LF`（WARN）。LF 改行のみだった軽微 5 CSV（network_profile_list /
  server_feature_list / firewall_rule・firewall_rule_make・temp_ipaddress の preset）も
  CRLF 正規化（挙動不変・VERSION 据置）。
- CSV エンコーディング修正 4 件 (Fixed: BOM 無し日本語 UTF-8 CSV の列ズレ実害, 実機テストで検出):
  power_config/power_list.csv（power_config v1.1.0 に同梱）/ file_delete/delete_list.csv
  (v1.1.0 → v1.1.1) / restore_point/restore_point_list.csv (v1.0.0 → v1.0.1) /
  spi_config/spi_list.csv (v1.0.0 → v1.0.1) に UTF-8 BOM を付与。
  BOM 無しだと `Import-Csv -Encoding Default`（CP932）が日本語セルを mojibake させるだけでなく、
  **特定の末尾バイト（例:「設定」の 0x9A）が直後のコンマを CP932 先行バイトとして飲み込み
  1 列ズレを起こす**（power_config で実害化: PowerMode に数値が入り、Hibernate_After_Battery に
  "SLEEP" が入って [int] キャストで Error）。データ内容は不変（BOM 3 バイトの前置のみ）。
  LF 改行のみの軽微違反 5 件は CSV エンコーディングチェッカー実装（TM t-0018）時に一括清掃予定。
- modules/standard/power_config v1.0.0 → v1.1.0 (Fixed: 失敗カウンタ不在による恒常 Success を
  最小限スコープで修正, TM t-0017): powercfg ネイティブ失敗が全経路で Success 計上され、
  最終 Status が常に Success だった（Verified=FAIL のみが防壁）。`$script:FailCount` を新設し、
  **決定的な失敗のみ**計上する設計: 8 つの /CHANGE サイト + /SETACTIVE に `$LASTEXITCODE`
  判定を追加、/S・/SETVALUEINDEX の既存判定と CSV 設定ミス（unknown plan/mode）に計上を追加。
  **ハードウェア依存の Win32 hr≠0 系（電源モードオーバーレイ・ボタン/Lid 書込）は意図して
  Warning 据え置き**（Modern Standby 非対応機・デスクトップ等で良性に失敗するため。
  Step 5.5 の Verified が防壁、根拠コメントをコード内に明文化）。最終判定: Fail>0 &&
  Change=0 → Error / Fail>0 → Partial / 既存の Skipped・Success 判定は不変。表示は既存バナー
  維持 + 失敗時のみ Failed 行追加。AutoPilot 運用への影響は profile 側の ErrorMode 指定で
  制御可能（ユーザー判断 2026-06-11: 段階導入、Win32 系の Fail 化は実機観測後に再判断）。
- modules/extended/history_destroyer v1.1.0 → v1.2.0 (Fixed: Invoke-Expression 排除と
  fail-open 群の修正, TM t-0016):
  (1) Command ActionType がコードベース唯一の CSV 文字列 Invoke-Expression で、失敗しても
  無条件 Success だった。`[scriptblock]::Create` + `$ErrorActionPreference='Stop'` 配下の
  呼び出しに変更（cmdlet エラーが throw 化 → per-item catch で Fail。出荷 WSUS/Office 行の
  行内 `-EA SilentlyContinue` は cmdlet 単位で優先されるため best-effort 意味論は保存）。
  (2) ClearRegistry がアクセス拒否を握り潰し常時 Success → クリア後の read-back（本体+全
  subkey の残存値数、`(default)` 除外）で残存 > 0 を Fail 化。
  (3) Clear-RecycleBinSafe が全ての非ゼロ HRESULT を「already empty」扱い → 0x8000FFFF
  （空時の既知戻り値）のみ許容、他は throw → Fail。
  (4) Clear-BrowserData が全ターゲットロック（0 件削除）でも Success → 全ロック = Fail
  （browser still running?）/ 部分ロック = Warning + Success。`$profile` 自動変数への代入も
  `$browserProfile` に改名（PSSA 警告解消）。
  (5) Explorer kill が確認前（Step 0）にあり、CSV 失敗 / 0 件 / キャンセルの早期 return が
  管理された再起動を通らなかった → 確認直後（Step 4.5）へ移動。早期 return は Explorer 無傷。
- modules/extended/log_uploader v1.1.0 → v1.1.1 + kernel/common.ps1 (Fixed: robocopy exit code
  無視による納品エビデンスのサイレント不完全を修正, TM t-0015):
  (1) log_uploader の robocopy 3 呼出（logs/・evidence/）が `$LASTEXITCODE` を読まず無条件
  Show-Success だったため、共有切断・ACL 拒否（exit≥8 = 1 件以上コピー失敗）でも
  「Upload complete」と報告されていた。`Invoke-UploadCopy` ヘルパーを新設し
  robocopy_config の実績マッピングを踏襲（≥8 = throw → 既存 per-destination catch が
  FAIL 計上 / 4-7 = 警告で続行 / 0-3 = 成功）。未使用の `$copyResult` を撤去。
  (2) kernel/common.ps1 :: Complete-ProfileExecution の Auto モード（Linear 自動 finalize）が
  log_uploader の ModuleResult を破棄しており、(1) を直しても最頻経路では失敗が履歴に
  残らなかった。非 Success 時のみ "Log Upload (auto)" として履歴・ExecutionResults に記録
  （Manual モードの "Log Upload (cl)" 記録と対称。Success 時は従来どおり記録なし＝既存挙動不変）。
  FlexProfile の [Complete] は元から Manual モードで記録済みのため (1) のみが効く。
- modules/standard/temp_ipaddress_config v1.0.0 → v1.0.1 (Fixed: DAD 重複検出時の偽 Success と
  PS5.1 非互換パラメータを修正, TM t-0014):
  (1) DAD リトライの `continue` が switch 内にあり（PowerShell の `continue` は switch を継続し
  enclosing while には効かない）、直後の無条件 `break` で選択ループを脱出 → `$selected=$null` の
  まま検証へ進み、最終的に Status=Success（Message は空値入り・Verified=false のみが手掛かり）で
  返っていた。重複 IP 検出 → ダイアログ再表示というこのモジュールの設計目的そのものが機能して
  いなかった。switch を if/elseif/else に書き換えて遷移を復旧し、ループ直後に `$selected=$null`
  防御ガード（Error 返却）を追加。
  (2) GW 疎通チェックの `Test-Connection -TimeoutSeconds` は PS5.1 に存在せず（PS6+）、binding
  エラーが try/catch に飲まれ恒久「ICMP-blocked かも」警告になっていた。パラメータを除去
  （5.1 既定の echo timeout 1000ms ≒ 元の意図どおり）。OK/エラー/キャンセル/Sticky 経路は不変。
  (3) DAD 待ちが固定 0.5s+1s（最大 1.5 秒）で、DAD 完了に 1〜3 秒+かかる環境（VM NIC 等）では
  正常な空き IP 選択でも「AddressState is Tentative」Error になっていた（実機テストで検出。
  IP 自体は直後に Preferred 化して使用可能になるため Error 報告と実態が乖離）。
  500ms 間隔・最大 5 秒のポーリングに置換。5 秒超過の Tentative（リンク断等の真の異常）のみ
  Error。既知の許容挙動として記録: Duplicate 検出時は DNS/GW のみ残り IP/サブネットが
  空の中途状態になりうる（DAD 検出には一旦の設定が構造上必須のため改修見送り・operator は
  ダイアログ再選択で次の IP を適用すれば上書きされる）。
- modules/standard/office_license_config v1.0.1 → v1.1.0 (Fixed + Post-Apply Verification 追加:
  OSPP exit code 偽 Success を修正, TM t-0013): office_license_install.ps1 が /inpkey の成否を
  cscript の exit code のみで判定していたが、OSPP.vbs は鍵登録エラー（例: 0xC004F050）を
  テキスト出力しつつ exit 0 で終わるため、失敗した鍵登録が「Product key registered」Success
  として記録されていた。exit=0 でも /dstatus を読み返し「Last 5 characters of installed
  product key」に投入キー末尾 5 字が存在することを成功条件に変更（不在時は 2 秒後に 1 回
  再クエリ）。読み返し結果を `-Verified` に集約（全 PASS=true / 不在あり=false / 適用 0 件=null）。
  office_license_auth.ps1 と同じ「exit code を信用しない」設計に統一。正常系の判定は不変
  （/dstatus 1〜2 回分の数秒が加算されるのみ）、キーのマスク方針（末尾 5 字のみ露出)も維持。
- modules/standard/windows_update v1.0.0 → v1.0.1 (Fixed: ダウンロード失敗のサイレント
  Success 化を修正, TM t-0012): ダウンロード結果判定が `ResultCode -ge 2` だったため、
  WUA が throw せず戻り値で返す OperationResultCode 4=Failed / 5=Aborted（USO 競合等で
  実地発生を確認済み）を「Downloaded」扱いし、該当更新が install フェーズから無音で脱落
  （IsDownloaded=false のためスキップ・fail 計上なし）。全ダウンロードが非 throw で失敗した
  場合は成功 0・失敗 0 で最終 Status=Success になっていた。
  (1) 判定を `-eq 2 -or -eq 3` に修正。(2) ダウンロード失敗（戻り値/throw 両方）を
  `FailedKBs` {KB; Title; HResult} + FailedCount に計上（スキーマ不変）。
  (3) 「All downloads failed」early-return を集計値ベースに修正（再スキャン反復 2 回目以降の
  失敗時に既インストール分が報告から消えていた）。成功経路（code 2/3）は不変、
  戻り値契約のフィールド構成不変（Invoke-WindowsUpdateLoop 側改修不要）。

### Added
- kernel/common.ps1: 破壊的削除ガード公開関数 2 本追加 (TM t-0009 / 公開 API MINOR・
  次リリースで 3.5.0 予定): `Test-FabriqProtectedPath`（保護ルート・親・浅階層・解決不能を
  ブロック、ワイルドカード leaf は親ディレクトリを検証 — PS5.1 の GetFullPath は `*`/`?` で
  throw するため）/ `Test-FabriqSafePathComponent`（単一パス成分の検証）。
  directory_cleaner の実績ある `Test-ForbiddenPath` ゲートの昇格版（directory_cleaner 本体は不変更）。
  `KERNEL_API.md` §1.6 新設 + §8 追記。新規テスト: `tests/kernel/PathGuards.tests.ps1`、
  `tests/kernel/Invoke-WindowsUpdateLoop.tests.ps1`（AutoLogon クリーンアップ）。
- kernel/main.ps1 :: Set-SelectedHostEnvironment (Added: 自己参照モード `__SELF__` /
  公開 API MINOR・次リリースで 3.5.0 予定): hostlist のセル値 `__SELF__` を入室時に実行中 PC の
  live 値へ**列文脈で解決**して `SELECTED_*` に流す。ホストリストに縛られないキッティング/端末調査や、
  エビデンスのファイル名に実 PC 名を使う用途。
  - 解決源は `Get-CurrentPCInfo`（既存・再利用）。OldPCName/NewPCName→ホスト名、Ethernet/Wifi の
    {IP,Subnet,Gateway}、DNS1-4 に対応。Pin/Printer は非対応（空＋警告）、解決不能（該当アダプタ無し・
    DNS スロット超過）も空＋警告（operator にあいまいさを丸投げしない）。
  - 解決は入室時（リスト選択＋パスフレーズ後）に1回・baked。`Save-ResumeState` が解決後の値を snapshot し
    resume は `Restore-HostEnvironment` で baked 値を復元するため、`__RESTART__` 跨ぎや以降の PC 名変更で
    再追従しない。`__SELF__` 未使用の hostlist は `Get-CurrentPCInfo` を呼ばず従来どおり（透過・回帰ゼロ）。
  - `ENC:` 透過復号とは相互排他・独立。`SELECTED_*` の契約（名前/型/有無）不変＝全モジュール透過・改修不要。
  - `kernel/csv/hostlist.csv` に AdminID=SELF のデフォルト `__SELF__` 行を追加（hostlist は overlay 除外の
    site-specific のため新規配備テンプレート）。`KERNEL_API.md` §3.1/§8 に追記。
  - `apps/fabriq_operator/lib/session_form.ps1`: host-picker を `__SELF__` 対応（グリッドは `__SELF__` セルを
    `(this PC)` プレースホルダ表示・SELF 行を現 PC として auto-select。Row.Tag の生行は保持するため Start 時の
    解決は不変）。敵対的レビューで検出した operator 向け表示/選択の改善（`SELECTED_*` 契約・解決経路に影響なし）。
  - `KERNEL_VERSION` は 3.4.1 据置（実昇格はリリース指示時）。新規テスト: `Set-SelectedHostEnvironment.tests.ps1`
    に `__SELF__` 10 ケース追加。
- modules/standard/reg_hkcu_config v1.0.0 → v1.1.0 / modules/standard/reg_hklm_config
  v1.0.0 → v1.1.0 (Added: key-only registry creation — 空 KeyName でキーのみ作成):
  CSV の KeyName 列が空（または空白のみ）の行を「値なしでキーだけ作成」するモードとして
  解釈する（`reg add "<key>" /f` 相当）。従来は空 KeyName が `New-ItemProperty -Name ""`
  で例外となり Failed 扱いだった (reg_hkcu では HKCU キーだけ副作用で作られ HIVE 未作成・
  検証失敗・プロファイル全体 Error に波及)。
  - 発火条件は `[string]::IsNullOrWhiteSpace(KeyName)` のみ。非空 KeyName（既定値慣習
    `@` を含む）は従来の value-mode を完全に踏襲（value-mode はバイト単位で不変・回帰ゼロ）。
  - 冪等: キー不在なら New-Item、存在すれば Skip。FORCE_OVERWRITE は値の上書き概念のため
    key-only には非適用（常に冪等）。
  - reg_hkcu は HKCU と Default プロファイルハイブ (HKU:\Hive) の両方にキーを作成。
    Post-Apply Verification は key-only 行を Test-Path で検証。
  - プレビュー(Step3)・適用・検証・Active Setup/Startup Batch 生成すべてに key-only 分岐。
    空 KeyName ＋ Value/Type が入っている矛盾行はプレビューで Show-Warning（Value を無視
    する旨を operator に明示。no-operator-judgment / no-silent-ambiguity 原則）。空白のみの
    KeyName は IsNullOrWhiteSpace で key-only 扱い（引用付き空白で value-mode に落ちて
    " " 名のゴミ値を黙って作る罠を回避）。
  - 公開 API は 2.0.0 のみ使用、両モジュール REQUIRES_KERNEL 2.0.0 据置、KERNEL_VERSION
    3.4.1 据置、KERNEL_API.md 影響なし。
- modules/extended/group_config v1.0.0 → v1.1.0 (Added: メンバー除去サブモジュール
  group_remove.ps1): 既存 group_config.ps1 (メンバー追加) の論理的逆操作として、同一の
  group_list.csv を共有してローカルグループからメンバーを除去するスクリプトを追加。
  module.csv に menu "Local Group Member Remove" (Order 16) を追加。
  - 冪等性を反転 (既に非メンバー = Skip)、グループ不在も Skip (除去対象なし=目的達成、
    [No Group] 表示)
  - 現ログオンユーザーの自己除去は warn-only (dry-run + 適用の両方で Show-Warning。
    Administrators からの自己除去は昇格セッション喪失を明示警告。ブロックはしない)
  - ヘルパー4関数は group_config.ps1 から複製 (fabriq は sibling .ps1 の dot-source 非採用)
  - 公開 API は 2.0.0 のみ使用、REQUIRES_KERNEL 2.0.0 据置
  - 付随: Guide.txt の環境変数誤記 SELECTED_SEGMENT → FABRIQ_SEGMENT を修正
- modules/standard/credential_config: 新規モジュール。Windows 資格情報マネージャー
  へ Generic / Domain Password / RDP (TERMSRV) の資格情報をネイティブ cmdkey で
  CSV 駆動一括登録する (current-user vault への kitting-session staging)。冪等
  (last-write-wins の無言上書き)、パスワードはログでマスク、CredType / 算出後 target /
  user / password の事前バリデーション (不正行は副作用前に全体 Error)、SYSTEM
  (S-1-5-18) 実行は dead vault 回避のため拒否。適用後検証は cmdkey がパスワードを
  読み返せず presence ベースだと false PASS になるため非実装 (`-Verified=$null`・
  検証除外リスト)。注意点 (per-user vault scope / `/pass:` の 4688・Sysmon 平文
  露出 / sysprep 順序 / 後始末) は Guide.txt に明記。VERSION 0.1.0 /
  REQUIRES_KERNEL 2.0.0 (公開 API への新規依存なし、KERNEL_VERSION 3.4.1 据置、
  KERNEL_API.md 影響なし)。

### Changed
- kernel/common.ps1 :: Invoke-SafeCommand / Invoke-SafeCommandAsync、kernel/main.ps1 ::
  Invoke-KittingScript (Changed: 結果契約を fail-open → fail-closed 化 / 内部実装のみ・
  公開 API §1〜§5 不変・PATCH 相当 / TM t-0005): モジュールが ModuleResult を返さずに
  正常完走した場合、従来は Status="Success" + "(legacy - unverified)" として成功扱いで
  履歴・HTML チェックリストに記録していたが、Status="Error" + "No ModuleResult returned
  (module result contract violation)" + Show-Warning に変更。壊れたモジュール（結果返却
  漏れ・契約非準拠の返却値）が静かな偽 Success として通過する地雷を除去する。
  - 正当経路はすべて不変: pipeline 捕捉 / `$global:_LastModuleResult`・`wrapper.LastResult`
    フォールバック / モジュール申告 Status のパススルー / async の Skip・Timeout
    （`$interrupted` 分岐が抽出を迂回するため本変更に不到達・専用文言の既存 Error のまま）/
    例外 catch 経路。
  - 全 78 モジュールにスクリプトレベルの無結果経路が無いことを静的検証済み（モジュール内の
    生 `return` 22 箇所はすべてヘルパー関数内・sysprep_config の `exit` は here-string 内の
    SetupComplete.cmd 用 CMD テキスト）。windows_update は Invoke-SafeCommand 非経由
    （main.ps1 の Invoke-WindowsUpdateLoop が直接起動し $null/hashtable を自前処理）のため
    影響なし。Invoke-KittingScript は現在呼び出し元ゼロのデッドコードだが、将来の復活時に
    fail-open が再発しないよう一貫性のため同時に fail-closed 化。
  - 新規テスト: `tests/kernel/Invoke-SafeCommand.tests.ps1`（fail-closed 4 / passthrough 6 /
    global fallback 1 / 例外 1 の計 12 ケース）。

### Removed
- kernel/common.ps1: 死荷重 10 関数を削除（内部実装のみ・公開 API §1〜§6 記載なし・
  PATCH 相当 / TM t-0004）: `Show-Progress` / `Parse-MenuSelection` / `Test-BatchInput` /
  `Show-ExecutionHistory` / `Clear-AllLogs` / `Clear-Evidence` / `Show-ProfileConfirmation` /
  `Write-KitLog` / `Save-RollbackInfo` / `Get-ModuleBasePath`（計 450 行・5232 → 4782 行）。
  - 由来（git 考古学で全件特定）: 6 本は af5b202（2026-04-16 GUI-only モード統一）で CUI
    メニュー層（Enter-HistoryMode 等）ごと呼び出し元が消えた置き忘れ。Get-ModuleBasePath /
    Save-RollbackInfo は初回コミットから孤児。Show-Progress は本体内では初回から孤児
    （fabriq_backuper は自前 vendored コピーを保持し分離済みのため無関係）。Write-KitLog は
    Save-RollbackInfo 削除に伴う連鎖孤児（唯一の呼び出し元が Save-RollbackInfo 内部）。
  - 安全検証: 全ファイル種・大文字小文字無視の全リポジトリ走査で参照ゼロ / 動的呼び出し
    （Invoke-Expression・scriptblock 生成・名前合成）経路ゼロ / 衛星 3 リポジトリ
    （backuper / checksheet / evidence_manager）参照ゼロ / テスト 204 件無影響（全パス維持）/
    連鎖孤児は Write-KitLog で打ち止めを確認（レベル 2 なし）。
  - Clear-AllLogs / Clear-Evidence は CUI 廃止以降 55 日間機能不在のまま運用実績があり、
    機能退役を追認（ユーザー裁定 A。復活させる場合は GUI への再配線が必要）。

### Fixed
- apps/fabriq_operator/lib/execution_toolbar.ps1: Execution Toolbar の
  PC Info Comparison パネルの 3 件のバグを修正 (当該パネル自体が
  [Unreleased] のため未リリース機能への畳み込み。kernel 公開 API §1〜§5
  影響なし、`Show-/Hide-/Update-ExecutionToolbar` シグネチャ不変、
  KERNEL_VERSION 3.4.1 据置)。`Get-CurrentPCInfo` は参照のみ・改変なし。
  - **B1 サブネット誤判定**: target サブネット (hostlist の `255.255.0.0`
    等のドット10進マスク) を `[int]::TryParse` で CIDR prefix 扱いしていたため
    parse=0 となり実 PrefixLength と永久に不一致 → 常に `[!!]`。current の
    PrefixLength を新ヘルパー `ConvertTo-SubnetMask` でドットマスクへ変換し
    マスク同士の文字列比較へ修正 (旧 status_monitor.ps1 + Get-CurrentPCInfo と
    同一挙動)。表示も `/16` 形式からドットマスクへ。境界 (prefix <=0 / >32 → '')
    ガード付き。
  - **B2 ゲートウェイ誤 [OK]**: `Get-NetRoute -DestinationPrefix '0.0.0.0/0'`
    のグローバルなゲートウェイ集合を Ethernet/Wi-Fi 両セクションで共用していたため、
    Ethernet リンクダウン時に稼働中 Wi-Fi の GW を借用して誤 `[OK]` を表示
    (IP は `[!!]` なのに GW だけ `[OK]` という矛盾)。GW を interface index 単位で
    取得 (`EthGateway`/`WifiGateway` スカラ) し IF 別のスカラ等値比較へ修正。
    down IF は IP・サブネット・GW すべて `[!!]` で整合。
  - **付随修正 (adversarial review で検出)**: アダプタ分類を `InterfaceAlias`
    (ロケール依存。日本語版 Windows の既定 Ethernet 接続名が英語 "Ethernet" に
    一致せず、Hyper-V "vEthernet (...)" には過剰一致) から `Get-NetAdapter
    -Physical` + `InterfaceDescription` (常に英語・物理アダプタ限定) ベースへ変更。
    これも旧 `Get-CurrentPCInfo` (kernel/common.ps1) の手法に準拠。
  - **B3 プリンタポート誤判定 (port)**: target の Port (hostlist は素の IP/値) を
    `Get-Printer.PortName` と完全一致比較していたが、`printer_driver_config` は
    Standard TCP/IP ポートを `IP_<値>` で作成する (printer_config.ps1) ため
    `"IP_192.168.0.1" -eq "192.168.0.1"` が常に false → 正しく登録済でも `(port) [!!]`。
    `($cp -eq $tpp) -or ((cp の先頭 IP_ を除去) -eq $tpp)` へ修正 (両辺 Trim 済、
    モジュールの自己検証 expected `IP_<Port>` を鏡写し)。当初検討した正規表現 IP 抽出案は
    adversarial review で部分文字列誤検知 (`IP_x-192.168.0.1-y` を誤 `[OK]`) が判明し撤去。
  - polling 周期 (hostname 1s / network 3s / printer 10s)、プリンタの名前+ドライバ照合、
    DNS 部分一致、PIN 行、レイアウト、TopMost は不変。
    検証: `ConvertTo-SubnetMask` 10/10 + port-match 15/15 + 実機 network-tier /
    Get-Printer snapshot smoke (例外なし、Eth を InterfaceDescription で正分類、
    実機プリンタ PortName `IP_192.168.0.x` を確認)。
- **JP-NO-BOM cleanup batch 1 (Tier 1: functional bug)** — `dev/check_ps1_encoding.ps1`
  (v3.4.1 で追加) の検出結果のうち、`-match` regex に Japanese を含む 3 ファイルに
  UTF-8 BOM を付与し、日本語版 Windows で broken だった機能を修復:
  - **modules/standard/evidence_config v1.7.0 → v1.7.1**
    (line 534: `net localgroup` 出力末尾の「コマンドは正常に完了しました。」を検知できず
    偽メンバーが evidence に混入する bug。kitting workflow の検証エビデンス integrity に
    直接影響していた可能性)
  - **modules/extended/server_feature_config v0.1.0 → v0.1.1**
    (line 257: `Install-WindowsFeature` 失敗時の「ソース ファイルを見つけることが
    できません」検知が非機能、payload-removed feature 時の sources/sxs ヒントが
    出ていなかった。HResult `0x800F081F` / `0x800F0954` の string match による
    部分救済はあった)
  - **modules/standard/windows_feature_config v0.1.0 → v0.1.1**
    (line 294: server_feature_config と同型の bug、Windows client SKU 側)
  - **共通パターン**: いずれも `$msg -match 'english|日本語'` 形式で、BOM 無し
    のため PowerShell 5.1 が Japanese 半分を CP932 mojibake として decode、
    結果として日本語版 Windows で発生する localized error message との照合に失敗。
    v3.4.1 で kernel/common.ps1 / printer_driver_install.ps1 を直したのと完全に
    同種の bug が module 群に残存していたものを発掘
  - **修正手段**: source code は 1 文字も変更せず、ファイル先頭に UTF-8 BOM (3 bytes)
    を付与のみ。kernel/common.ps1 と同じ「D 案」(機能修復優先、規約準拠は warning レベル
    で許容) を踏襲
  - **検証**: PowerShell AST parse 全 3 ファイル OK。`dev/check_ps1_encoding.ps1`
    の分類が JP-NO-BOM → JP+BOM (warning) に変化、JP-NO-BOM 残数は 8 → 5
  - **残課題**: Tier 2 (parser.tests.ps1 / ssid_config.ps1) と Tier 3 (comment-only:
    firewall_rule_export/import / interface.ps1) は実害が軽微または無いため、本コミット
    では据え置き。memory に「JP-NO-BOM cleanup 残作業」として記録

## [3.4.1] - 2026-05-26

### Removed
- **apps/fabriq_backuper を fabriq main repo から分離独立** (2026-05-21、
  fabriq_checksheet と同形の code-detached + runtime-data-hybrid satellite
  pattern を採用):
  - 分離先: `E:\fabriq_backuper\` (独立 git repo、初回 commit `2d5bb47`、
    分離時点 v0.13.0 継続)
  - 分離理由: backuper の release cycle を kernel / 他 app から独立させ、
    開発・配布・customer 配備それぞれを単純化するため
  - **本 repo から削除されたもの**:
    - `apps/fabriq_backuper/` ディレクトリ (27 files / 395 KB、code + data + lib + sections)
    - `Fabriq_BackUper.exe` (ルートの旧 launcher binary、`apps\fabriq_backuper\fabriq_backuper.ps1`
      を hardcode していたため新 layout では動作しない)
    - `dev/launcher/Launcher_BackUper.cs` (旧 launcher の C# source)
    - `dev/launcher/app_backuper.manifest` (旧 launcher の UAC マニフェスト)
    - `dev/launcher/build_backuper.ps1` (旧 launcher の csc.exe ビルド script)
    分離先 repo に最新版を持ち込み済 (path 調整 + 新 layout 向け再ビルド済 .exe を含む)。
  - **修正されたもの**:
    - `apps/fabriq_operator/lib/apps_dialog.ps1` L27: app discovery loop の
      exclusion list から `"fabriq_backuper"` を除去 (dead code 化のため cleanup、
      `fabriq_operator` / `fabriq_ios` の 2 件は維持)
    - `README.md` ディレクトリ構成: `Fabriq_BackUper.exe` 行 + `fabriq_backuper/`
      サブツリー記載 + `dev/launcher/` 説明を分離先 repo を反映した記述に更新
  - **保持されたもの** (絶対に触らない):
    - 過去の `apps/fabriq_backuper v0.x.y` CHANGELOG 履歴 (Phase 2.9 〜 2.13、計 60 件、
      開発文脈の historical record として永続化)
    - `dev/launcher/build.ps1` + `Launcher.cs` + `app.manifest` (= `Fabriq.exe` 用)
    - `dev/launcher/build_ios.ps1` + `Launcher_IOS.cs` + `app_ios.manifest` (= `Fabriq_IOS.exe` 用)
    - `dev/launcher/fabriq.ico` (3 launcher 共有)
  - **動作影響**: main fabriq への runtime / kernel API / module / profile への
    波及ゼロ (apps/fabriq_backuper は他 module から呼ばれていない leaf consumer
    だったため)。`run_tests.ps1` / `check_version.ps1` / `build_framework_patch.ps1`
    も backuper への参照無し、無修正で動作継続。
  - **backup/restore 機能の入手方法 (本日以降)**: `E:\fabriq_backuper\Fabriq_BackUper.exe`
    をダブルクリック (新 repo の独立 launcher、UAC 自動昇格、本 repo の
    kernel/csv/hostlist.csv + kernel/txt/passphrase_verify.txt を auto-discovery で読取)

### Added
- **dev/check_ps1_encoding.ps1** — `.ps1` ファイルの Japanese 含有 / UTF-8 BOM 有無を
  スキャンする規約チェッカーを新規追加。memory `feedback_scripts_english_only` (英語
  オンリー規約) と `feedback_ps1_utf8_bom` (Japanese 含む `.ps1` は BOM 必須) の運用を
  自動検出可能に。
  - **分類**: OK / BOM-ONLY (cosmetic) / JP+BOM (規約違反だが encoding-safe、warning) /
    JP-NO-BOM (規約違反 + encoding fragile、error)
  - **Lenient mode (既定)**: JP-NO-BOM のみ exit 1。JP+BOM は warning として可視化
    するが fail せず (legacy 4 件 + 今回追加の `kernel/common.ps1` を許容)
  - **メタ罠回避設計**: スクリプト自身のソースは ASCII-only。Unicode 範囲を
    `[char]0xXXXX` の codepoint composition で構築するため、checker 自身が
    検出対象の罠 (Japanese in BOM-less `.ps1`) を踏まない
  - **初回スキャン結果** (2026-05-26): 184 files / OK 164 / BOM-ONLY 7 /
    JP+BOM 4 (legacy) / JP-NO-BOM 9 (内 kernel/common.ps1 は本コミットで BOM 付与済、
    残 8 は将来修正候補)
  - **Usage**: `pwsh ./dev/check_ps1_encoding.ps1`、optional `-Root <path>`

- apps/fabriq_backuper v0.12.3 → v0.13.0 (Phase 2.13.0 / outlook_pop に IMAP account
  visibility scope を追加 — backup 列挙 + restore で human-readable 出力):
  Phase A 設計で意図的に inventory から除外していた IMAP account を、POP3 と並んで
  `items.profiles[].accounts[]` に列挙し、restore 側で `_account_settings.txt` /
  `RESTORE_INSTRUCTIONS.txt` に POP と同等の設定情報を表示するように拡張。Strategy B
  自動復元は Phase 2.12.x 以前から (raw .reg 全体 import 経路で) IMAP も対象だったが、
  operator 視点で「何が含まれているか」が見えなかった状態を解消。実装は backup +
  restore 両側、検証は実機 backup (POP+IMAP 混合構成、O365BusinessRetail、OLD-PC-03) を
  使用予定。
  - **backup.ps1**:
    - IMAP account を `items.profiles[].accounts[]` に `type='imap'` で列挙
    - IMAP entry shape: `imap` block (server / userName / port / useSSL / folderPath) +
      `smtp` block (POP と同形式) + `passwordStored.imap` (DPAPI 暗号化 IMAP password
      存在のみ記録、復号せず) + `pst` block は **省略** (OST は per-machine 暗号化のため
      migration 不可)
    - manifest counts schema 更新: `imapAccountSkipped` → `imapAccount` に rename
      (旧名は legacy backup 互換のため restore 側で fallback 検出する)、`profileWithImap`
      を新規追加
    - manifest `notes` から「Phase A skip」記述を削除、IMAP は OST 不携行 + server 再
      sync 前提である旨を新規追加
    - section result Summary `imapSkipped` → `imapAccountCount` rename
    - final log line `IMAP skipped` → `IMAP captured` 表現に更新
  - **restore.ps1**:
    - `Test-AccountImported` ヘルパーを `ServerValueName` パラメータで一般化、
      `POP3 Server` / `IMAP Server` 両方の verify に対応
    - Stage 2 (PST 配置) で `type == 'imap'` account は無条件 skip + Success (OST は
      初回 IMAP sync で auto-recreate される設計通り)
    - Stage 3/4 (Strategy B per-account verify) で account type に応じて
      `IMAP Server` / `POP3 Server` の expected value を切り替え
    - `New-OutlookAccountInfoText` に type 別 section 描画追加: IMAP は IMAP/SMTP
      server settings + folderPath + 「OST 非携行で初回 sync 時 server から再 download」
      注記、POP は従来通り
    - Manual setup procedure section: POP/IMAP どちらの wizard 経路でも使える表現に
      微修正 (Account type 選択時に確認、data file step は POP のみ)
    - Phase 2.12.3 で導入した `ImapPresent` 検知ロジックを、新 schema (manifest 内に
      `type='imap'` 発見) を primary に、`counts.imapAccountSkipped` (legacy) を
      fallback に更新
    - Stage 5a 成功 popup 文言を `POP=N  IMAP=M` 形式 (IMAP 有り時) に切替、title も
      `Outlook POP/IMAP - Restore Complete` に変更
    - Stage 5b 手動セットアップ popup の文言を `POP/IMAP` 両対応表現に微修正
  - **backward compat**: pre-2.13.0 backup (manifest に `imapAccountSkipped > 0` /
    IMAP entry 無し) で restore しても、Phase 2.12.3 の operator note は legacy
    fallback 経路で従来通り表示される
  - **既知の edge case** (今回 fix 範囲外): IMAP-only profile (POP account 無し) で
    Strategy B 成功時、target user の PST 配置ディレクトリが存在しないため
    `_account_settings.txt` 配置が skip される。実用上は POP+IMAP 混合 / POP-only が
    大多数なので影響軽微、必要なら次 phase で fallback location を実装
  - 影響範囲: app 内部のみ。kernel / modules 公開 API への影響なし

### Changed
- **modules/standard/printer_driver_config v1.1.0 → v1.1.1** (printer_driver_install.ps1
  の pnputil "already-exists" 判定を exit code 259 単独に縮約、規約違反の Japanese
  リテラルと未検証の English regex を撤去):
  v1.1.0 で多層防御として残していた `$pnpOutput -match 'already exists|既にシステムに存在'`
  を全削除し、検証済の `$pnpExitCode -eq 259` (ERROR_NO_MORE_ITEMS / Win32 標準定数 /
  locale 非依存) 単独に集約。Windows NT 4.0 以来 27 年安定している定数のため、単一層でも
  証拠強度として十分。
  - **撤去理由**:
    - `既にシステムに存在` (Japanese) — memory `feedback_scripts_english_only` の
      「.ps1 内 string literal は English only」規約違反
    - `already exists` (English) — 英語版 Windows での実機検証履歴なし。英語版 Windows
      は事業スコープ外 (B2B/B2G 日本語キッティング) で保険を残す business value もない
  - **dead code 除去**: regex 削除に伴い不要となった `$pnpResult | Out-String` →
    `$pnpOutput` 代入も併せて削除
  - **BOM**: 残置 (将来 Japanese が誤って紛れ込んだ際の defensive marker として保留、
    規約上は ASCII-only ファイルに BOM は不要だが害もないため温存)
  - **挙動への影響**: なし。v1.1.0 検証時 (POSXXX-J) と同じ Status=Success / Verified=PASS
    が継続する想定 (exit 259 経路は v1.1.0 から既に動作している)
  - **規約整合**: .ps1 内に Japanese 文字 0、ASCII-only 化完了
  - **影響範囲**: printer_driver_install.ps1 のみ。module 公開 API・他 module への波及ゼロ

### Fixed
- **kernel/common.ps1** に UTF-8 BOM を付与し、日本語版 Windows での
  `Clear-Logs` / `Clear-Evidence` の「ファイル使用中」検出を機能修復:
  本コミットで追加した `dev/check_ps1_encoding.ps1` のスキャンで発見した kernel 側の
  同種 bug。line 3229 / 3317 の `Remove-Item` catch block に
  `$_.Exception.Message -match 'used by another process|別のプロセス'` という regex が
  あったが、ファイルが BOM 無しで保存されていたため Windows PowerShell 5.1 が日本語
  リテラルを CP932 として誤デコード → 日本語版 Windows で発生する
  「別のプロセスが使用中のため、プロセスはファイルにアクセスできません」エラー
  メッセージとマッチせず、本来 `[SKIP] In use` 扱いになるべきケースが
  `[FAIL] Failed to delete` に分類されていた (致命傷ではないが UX ミスリード)。
  - **fix**: ファイル先頭に UTF-8 BOM (3 bytes) を付与。source code は 1 文字も変更せず
  - **挙動の改善**: 日本語版 Windows で `Remove-Item` 失敗時の「使用中」検出が
    initial 実装以来初めて正しく動作するようになった
  - **規約上の取り扱い**: 「Japanese を含む `.ps1` には BOM 必須」という memory
    `feedback_ps1_utf8_bom` の規約に沿った修正だが、「kernel/ に BOM 付き file が混入」
    という慣習破りでもある。checker の JP+BOM カテゴリで warning として可視化、
    将来的に Win32 HResult ベースの locale 非依存検出への置き換え (B 案) を残課題
  - **影響範囲**: kernel 公開 API への影響なし。技術的に BOM は PowerShell 5.1+ で
    透過処理されるため、`check_version.ps1` 等の line 番号ベース読み取りも無事
  - **KERNEL_VERSION**: ユーザー指示なしに昇格しない方針 (CLAUDE.md ルール J) のため
    [Unreleased] に記録し、リリース時に PATCH (3.4.0 → 3.4.1) として処理する想定

- **modules/standard/printer_driver_config v1.0.0 → v1.1.0** (Printer Drivers モジュールが
  DriverStore に pre-staged された OEM / Windows Update 由来のプリンタドライバを認識できず
  「ドライバ登録失敗」になっていた bug を修正、加えて 3 層の多層防御を実装):
  - **根本原因**: `printer_driver_install.ps1` が **UTF-8 BOM 無し**で保存されており、
    Windows PowerShell 5.1 が Japanese 含む正規表現リテラル `'既にシステムに存在'` を
    システム既定 CP932 として誤デコード → pnputil の `"既にシステムに存在します"` 出力との
    照合に失敗 → pnputil exit 259 (`ERROR_NO_MORE_ITEMS` = 既に store に有り、追加すべき
    新規なし) を hard failure と誤判定して早期 return → `Add-PrinterDriver` が一度も呼ばれず
    Spooler の `Get-PrinterDriver` 棚に橋渡しされない → 後続の `Register Printers` でも
    「ドライバが見つかりません」で連鎖失敗。実機 (POSXXX-J、RICOH IM C300 JPN RPCS) で
    完全な原因チェーンを確定済
  - **fix 1 (根治 / Phase 1)**: ファイルを UTF-8 BOM 付き (CRLF 維持) で保存し直し。
    project 規約 (memory `feedback_ps1_utf8_bom`) に照らした規約違反の是正
  - **fix 2 (多層防御 / locale 非依存 / Phase 2)**: pnputil exit code 259 を
    `$pnpAlreadyInStore = $alreadyExists -or ($pnpExitCode -eq 259)` で locale 非依存に
    "already in store" として success 経路に流すロジックを追加。BOM が将来再び失われても
    再発しない構造
  - **fix 3 (観測性 / Phase 3)**: pnputil 出力を `Write-Host -ForegroundColor Gray` →
    `Show-Warning` に変更。失敗時の pnputil 生メッセージが JSONL telemetry の `show.warning`
    として記録され、次の診断はコンソール画面取得不要で完結
  - **fix 4 (救済路 / pre-staged package 対応 / Phase 4)**: `Add-PrinterDriver -InfPath` で
    詰まった場合の `-Name` only フォールバックを追加 (2-strategy 構造)。Windows Update /
    OEM image で DriverStore に既に同名 package がありながら repository folder 名が
    当該 INF の basename と異なるケース (今回の Ricoh ケースに該当) を救う。これに伴い
    「storeDir not found」「store INF file not found」の 2 つの早期 return を撤廃、
    best-effort 解決 + fallback で機能を継続する設計に変更
  - **検証想定**: DriverStore に同名パッケージが pre-stage された target PC を
    `Remove-PrinterDriver` で B 棚クリア後に再現テスト (A 倉庫保持)。修正前は同じ
    "regex miss → Fail" 経路で失敗、修正後は Phase 2 で exit 259 検知 → Phase 4 で
    `-Name` fallback 成功 → Status=Success / Verified=PASS となる想定
  - **影響範囲**: 公開 API サーフェスへの影響なし (KERNEL_API.md / module.csv / CSV スキーマ /
    環境変数契約すべて不変)。kernel touched なし、他 module への波及ゼロ。
    REQUIRES_KERNEL は 2.0.0 据え置き (新規 kernel API 不要)

- apps/fabriq_backuper v0.12.2 → v0.12.3 (Phase 2.12.3 hotfix / same-version IMAP-present
  profile で POP 配信先が OST に auto-bind される ambiguity の operator 通知追加):
  v0.12.2 で 365 → 365 + IMAP の restore が起動エラー無しで通るようになった結果、新たに
  「POP account の `新しいメッセージを次の場所に配信します` が IMAP OST を指してしまう」
  ambiguity を実機検出。原因は Strategy B-light の T2 strip (`Delivery Store EntryID`
  削除) で POP の delivery binding が空になり、Outlook が profile open 時に default
  store を auto-pick する際、IMAP OST subkey の metadata (last-modified 等) が PST より
  新しいと判定されて OST が選ばれることがあるため。
  - **背景**: cross-version restore では T5 で OST subkey 丸ごと drop しているので候補が
    PST のみ → 自動的に PST 選択、顕在化しない。same-version restore では OST subkey を
    保持する設計のためこの ambiguity が残る (binary EntryID rewrite は Tier 1 PoC で
    破綻実証済、自動 rebind は技術的に非現実的)
  - **fix**: 自動化を諦めて operator 通知を強化。`New-OutlookAccountInfoText` に
    `ImapPresent` パラメータ追加、**same-version + IMAP-present の時のみ** 末尾に
    「POP delivery target check (IMAP-present profile)」セクションを追記。手順:
    Account Settings → Email tab → POP account → 配信先確認 → 必要なら Change Folder で
    PST Inbox 指定。cross-version 時は既存の cleanup section B-5 step で同じ手順が
    カバー済のため重複表示を抑止
  - **IMAP 検知ロジック**: backup の `manifest.counts.imapAccountSkipped` (Phase A 由来、
    IMAP account は inventory から除外しつつ件数だけ記録していたもの) を見て > 0 で判定。
    既存 backup 形式の活用、新規 backup フィールド追加なし
  - **Stage 5a 完了 popup**: same-version + IMAP-present の時に「IMAP account present
    in source profile」セクションを popup 末尾に追加、_account_settings.txt の該当
    セクション参照を誘導
  - **影響範囲**: app 内部のみ。POP-only profile / IMAP-absent profile では何も変わらない
    (`ImapPresent = $false` で section 非表示)

- apps/fabriq_backuper v0.12.1 → v0.12.2 (Phase 2.12.2 hotfix / same-version IMAP restore で
  Outlook が「データファイルを設定できません」と source-user 由来 OST path を訴える bug):
  Phase 2.12.1 で T5 (OST service-def subkey drop) を cross-version 限定にした結果、
  same-version では OST subkey をそのまま残す方針になったが、OST subkey 内には 001f6700
  以外にも source-user の OST path を含む値が複数あり (`001f6610` plain UTF-16LE path、
  `01020fff` PR_ENTRYID binary、`01020ffb` 関連 binary)、T4 が 001f6700 だけ rewrite して
  他を放置していたため Outlook が stale path を読んで「ファイルパスが無効」エラーになる
  bug を実機検出。simulator で v0.12.1 transform 出力を検査して原因確定 (`b04917cf...` OST
  subkey の 001f6610 が `C:\Users\y_suzuki\...` のまま残存等)。
  - **T4 拡張**: `001f6610` を path rewrite 対象に追加 (001f6700 と同形式の plain
    UTF-16LE path、binary offset table なしで安全に rewrite 可能)
  - **T6 (新規、same-version OST subkey 限定)**: `01020fff` (PR_ENTRYID) / `01020ffb`
    (関連 PR_RECORD_KEY 系) の binary 値を strip。これらは wrapped binary EntryID 内に
    source-user OST path を embed しており、内部 offset table 起因で安全な rewrite 不可
    (Phase 2.10.x Tier 1 PoC で実証済)。strip 後は Outlook が初回 open 時に surviving
    001f6700 / 001f6610 から PR_ENTRYID を auto-regenerate する想定
  - **副次効果なし**: T6 は OST subkey のみ対象 (PST subkey は対象外)、cross-version では
    T5 で subkey 丸ごと drop 済みなので T6 は skipped。同 version POP-only profile には
    OST subkey が存在しないため影響なし
  - **検証**: simulator で M365 same-version (16.0 → 16.0) + 2013 cross-version (15.0 → 16.0)
    両方の transform 出力を inspect、OST subkey 内 path 系値が全て target user に rewrite
    or strip されることを確認
  - 影響範囲: app 内部のみ。kernel / modules 公開 API への影響なし

- apps/fabriq_backuper v0.12.0 → v0.12.1 (Phase 2.12.1 hotfix / same-version IMAP restore で
  「フォルダーセットを開けません」profile load fail を修正):
  Phase 2.12.0 で導入した T5 (OST service-def subkey drop) が **same-version 365 → 365 IMAP**
  復元で profile loader を破綻させる bug を実機で検出。
  - **症状**: 365 + IMAP の backup を別 365 PC で restore → Outlook 起動時「Microsoft Outlook
    を起動できません. Outlook ウインドウを開けません. このフォルダーセットは開けません.
    予期しないエラーが発生しました」エラーで profile が開けない
  - **原因**: T5 で drop した OST service-def subkey の MAPIUID が、IMAP account の
    `Service UID` 値や MAPI section provider (`0a0d020000000000c000000000000046`) 等から
    binary level で参照されていた → drop 後に dangling reference が残る。
    Outlook 365 が **import された .reg の schema が自身と一致**すると判定すると strict
    検証モードに入り、dangling refs を検出して profile open fail。
    cross-version (2013 → 365) では schema 不一致を検出して lenient migration path に
    入るため dangling refs を tolerate していた、という非対称挙動が原因
  - **fix**: T5 を **cross-version 時のみ active** に gate。same-version restore では
    T5 inactive (OST service-def subkey をそのまま残す)、Outlook の通常 IMAP cross-PC
    挙動 (OST auto-recreate on first sync) に任せる方針。T1/T2/T3/T4 は always-on のまま
  - **副次効果なし**: cross-version 動線は変更なし (T5 は従来通り active)。same-version
    POP-only は元から T5 が無関係 (POP profile に OST subkey が存在しないため)
  - 影響範囲: app 内部のみ。kernel / modules 公開 API への影響なし

### Added
- apps/fabriq_backuper v0.11.2 → v0.12.0 (Phase 2.12.0 / outlook_pop restore に cross-version 対応 + IMAP cross-PC 対応):
  Phase 2.11.0 で導入した source/target Outlook installation 検知を **restore 動線の自動分岐**に
  初めて活用、2013 ↔ 2016/2019/365 間の cross-version 復元と、IMAP account の cross-PC
  復元 (per-machine 暗号化 OST の課題解決) を Strategy B-light の拡張として実装。実機 PoC
  (2013 → 365、Administrator → test ユーザ) で検証済。
  - **`Convert-RegFileToStrategyBLight` 拡張** (restore.ps1)、5 transforms に整理:
    - T1 version path rewrite (`\Office\<src>\Outlook\` → `\Office\<dst>\Outlook\`) —
      `SourceVersion ≠ TargetVersion` の時のみ適用、同 version 時は no-op
    - T2 POP binding strip (`Delivery Store EntryID` / `Delivery Folder EntryID`) —
      既存、scope を `\9375CFF0...\NNNNNNNN` 内に限定 (365 native service-def 保護)
    - **T3 IMAP binding strip** (`IMAP Store EID`) — 新規、IMAP account subkey 内のみ。
      Service UID / Preferences UID は **load-bearing なので絶対に触らない** (v3 PoC で
      profile loader 破損を実証済 — Account Settings 開かない / UAC 要求 / dialog 無反応)
    - T4 user-path rewrite (`001f6700` / `001f0433` UTF-16LE hex の username 部分) — 既存
    - **T5 OST service-def drop** — 新規、`001f6700` 値が `.ost` 拡張子で終わる subkey を
      丸ごと削除。Outlook が初回 IMAP sync 時に新規 OST を auto-create する経路を強制 (IMAP の
      normal cross-PC 挙動)
  - **動線自動分岐**: Stage 3 で `srcRegVer != tgtRegVer` 検出時に cross-version モード起動、
    検知のみで operator に追加判断を求めない (feedback_no_operator_judgment と整合)。
    16.0 → 15.0 方向は unvalidated、warning をログ出力したうえで transform は試行 (block しない)
  - **`New-OutlookAccountInfoText` 拡張**: `IsCrossVersion` / `CrossVersionDirection`
    パラメータ追加、cross-version 時のみ `_account_settings.txt` 末尾に「Cross-version
    restore cleanup steps」セクション (IMAP 検索フォルダー popup / Outlook.pst 整理 /
    password 入力 の 3 ステップ手順) を追記
  - **Stage 5a 成功 popup**: cross-version 成功時に追加の手動 cleanup 要点を popup 末尾に
    追記、詳細手順は `_account_settings.txt` を参照
  - **Summary 拡張**: `crossVersionTransform` (bool) と `crossVersionDirection` (string、
    例 "15.0 -> 16.0") を section result Summary に追加 (trace 用)
  - **同 version restore への副次効果**: B-light 本体が T3 + T5 で IMAP cross-PC 対応を獲得、
    365 → 365 等で source profile に IMAP account があった場合の OST binding 問題も同時解決
  - **PoC 過程の知見**: cross-version で完全自動化できない 2 ステップ (IMAP 検索フォルダー
    popup OK / Outlook.pst 整理) は Microsoft Outlook の inherent 挙動と判明、自動化を諦めて
    operator 手順として `_account_settings.txt` に明文化する設計選択を採用
  - 影響範囲: app 内部のみ。kernel / modules 公開 API への影響なし

- apps/fabriq_backuper v0.10.7 → v0.11.2 (Phase 2.11.0 / Outlook インストール版数検知の追加 — 検知のみ、分岐ロジックなし):
  source/target 双方の Outlook インストール状態を probe する診断機能を `outlook_pop`
  section の backup / restore に組み込み。`HKLM:\SOFTWARE\Microsoft\Office\<15.0|16.0>\
  Outlook\InstallRoot.Path` (+ `WOW6432Node` 変種) を probe し、`OUTLOOK.EXE` の実在で
  確定。registry version 15.0 = `Outlook 2013`、16.0 = `Outlook 2016/2019/365` の
  two-tier 分類 + ClickToRun Configuration の `ProductReleaseIds` / `OUTLOOK.EXE
  FileVersion` を補助情報として記録。**現状は検知 + ログ + manifest/Summary への
  記録のみ。restore 動線への分岐は将来 phase に持ち越し** (e.g., 2013 専用の PRF
  fallback path、family mismatch 時の追加 warning 等)。
  - **新規 helper** `Get-OutlookInstallInfo`: backup.ps1 / restore.ps1 双方に
    inline (同一実装)。返却 hashtable は `Installed` / `RegistryVersion` /
    `ProductFamily` / `InstallType` (`ClickToRun` or `MSI`) / `ProductReleaseIds` /
    `OutlookExePath` / `OutlookExeVersion` / `AllVersionsFound` (side-by-side 検出)
  - **backup.ps1**: profile walk 直前で probe、`Show-Info` で family / type /
    exeVersion をログ。manifest に **新フィールド** `installedOutlook` を追加
    (`installed` / `registryVersion` / `productFamily` / `installType` /
    `productReleaseIds` / `outlookExePath` / `outlookExeVersion` /
    `allVersionsFound`)。section Summary にも `installedFamily` / `installedType` /
    `installedExeVersion` を追加
  - **restore.ps1**: manifest 読み込み直後に **source 側情報** (`manifest.installedOutlook`、
    pre-2.11.0 backup なら "not recorded" 表示) と **target 側 probe 結果** を
    両方ログ。family mismatch 検出時は **warning として記録のみ** (動線分岐なし、
    現行 Strategy B-light で継続)。section Summary に `sourceOutlookFamily` /
    `targetOutlookFamily` / `targetOutlookType` / `targetOutlookExeVer` を追加
  - **後方互換**: 旧 manifest (`installedOutlook` 欠損) で restore しても
    "not recorded (pre-2.11.0 backup)" と表示するだけで動作不変
  - **0.11.0 → 0.11.1 hotfix**: backup.ps1 で `Get-OutlookInstallInfo` の
    呼び出しが function 定義より前にあり、PowerShell script の sequential
    execution で `用語 'Get-OutlookInstallInfo' は認識されません` が出る
    bug を pre-release (2013 PC での実機テスト) で検出。call site を Helpers
    ブロックの後ろ ("Walk profiles" 直前) に移動して解決。restore.ps1 側は
    全 helper が main flow より前にまとめて定義されており影響なし
  - **0.11.1 → 0.11.2 hotfix**: 2013 PC で `outlook_pop/manifest.json` の
    `accountName`/`email`/`pop3.server` 等の string 系 field が
    `"115 0 117 0 ..."` (UTF-16LE bytes の未 decode 形式) で記録される bug を
    実機で検出。原因は `Get-RegValueString` が `Get-RegValueRaw` 経由で
    REG_BINARY を受け取る際、Windows PowerShell 5.1 の function-return
    enumeration が `[byte[]]` を `[System.Object[]]` に変換し、`$v -is [byte[]]`
    チェックが false になっていた (16.0 hive は偶然 round-trip 成功)。fix:
    `Get-RegValueString` で `$RegKey.GetValue()` を inline 呼び出しに変更 +
    `[System.Array]` 経由の `[byte[]]` defensive coerce 追加。`Get-RegValueRaw`
    は password 存在 check (`$null -ne ...`) で利用継続のため保持
  - 影響範囲: app 内部のみ。kernel / modules 公開 API への影響なし

- apps/fabriq_backuper v0.10.6 → v0.10.7 (outlook_pop restore で target Outlook Files フォルダに `_account_settings.txt` を常時配置):
  Strategy B-light が成功して自動復元が通った場合でも、後で何らかの理由で手動再設定が
  必要になるケースに備え、**email + PST file + POP3/SMTP server 設定 + 簡易 manual
  setup procedure** を含む human-readable な reference ファイルを target user の
  Outlook Files フォルダ (PST と同じ場所) に常時書き出すように変更。
  - **新規 helper** `New-OutlookAccountInfoText`: 旧 Stage 5b の inline line-building
    ロジックを関数化、`StrategyBSucceeded` / `StrategyBAttempted` / `ProfileFilter`
    パラメータで header と内容を切替可能
  - **Stage 5b リファクタ**: aggregate dir の `RESTORE_INSTRUCTIONS.txt` 生成を
    上記関数呼び出しに置換 (内容同等、150 行のコード重複を解消)
  - **Stage 5.5 (新規)**: per-profile で target user の Outlook Files フォルダ
    (`<targetPstPath>` の親ディレクトリ) に `_account_settings.txt` を書き出し。
    Strategy B 成功 / A fallback 関係なく常時実行 (Strategy B 成功時は header に
    "auto-restored" 表示 + "reference copy" 注記)。leading underscore で Explorer
    の alphabetical sort で PST の上に来る
  - **Stage 5a popup 更新**: Strategy B 成功 popup の末尾に「Account settings
    saved as _account_settings.txt next to the PST」を追記、discoverability 向上
  - **Summary 拡張**: `targetSettingsFiles` field 追加 (書き出した settings file 一覧)
  - **語句変更**: manual procedure heading を `Operator step-by-step:` →
    `Manual setup procedure (only if needed):` に微調整 (auto-restore 成功時の
    reference 用途を反映)

### Changed
- apps/fabriq_backuper v0.10.5 → v0.10.6 (sections.csv で outlook_pop を default ON、Phase 2.10.x 完成に伴う本番昇格):
  Phase 2.10.3 (v0.10.5) で Strategy B-light による cross-PC 自動復元動線が確立、
  実機 round-trip 検証 (y_suzuki @ source → Administrator @ target, 365 → 2019
  cross-version) で「password + 1 再起動」運用可能と確認済のため、開発中扱いだった
  outlook_pop section を sections.csv で `Enabled=0` → `Enabled=1` に flip。
  - `outlook_pop` の Description も `Phase A backup-only` 表記から
    `POP3/SMTP account settings + PST mapping + Strategy B-light restore (Phase 2.10.3)`
    に更新
  - 既存 backup aggregate との後方互換性は維持 (manifest schema 変更なし、
    旧 v0.9.x 以前の backup でも Strategy A fallback で復元可能)
  - userdata section との restore 順序は CSV 内順序 (printer → userdata →
    outlook_pop) で確定、outlook_pop は userdata が PST を事前配置した状態で
    動作する前提

### Added
- apps/fabriq_backuper v0.10.4 → v0.10.5 (Phase 2.10.3 / outlook_pop restore に Strategy B-light pre-processing を実装、0x8004010F 自動解決):
  Phase 2.10.2 の Strategy B (素のままの reg import) は実機で送受信時に
  `0x8004010F` (`MAPI_E_NOT_FOUND`) が発生する制約があった。原因は POP account の
  `Delivery Store EntryID` 内に source PC で生成された store instance UID + path が
  binary で embedded されており、target PC の Outlook がこれを resolve できないため。
  Tier 1 (binary 内 path 部のみ byte 書換) は実機 PoC で失敗 (`1102022a` 等の blob は
  internal offset table を持つため path 伸長で構造破壊)、Tier 2 PoC で「特定 value
  strip + plain-string path のみ rewrite」方式 (= Strategy B-light) の有効性確認済。
  - **新規 helper** `Convert-RegFileToStrategyBLight`:
    - POP account 内の `Delivery Store EntryID` / `Delivery Folder EntryID` を **strip**
      (削除)。これにより Outlook 初回起動時 "PST link requires restart" を通知して
      自動 close、2 回目起動で active PST に正しく re-bind される
    - `001f6700` (`PR_PST_PATH`、message store provider subkey 内) と
      `001f0433` (sharing.xml path、general profile subkey 内) を source user 名
      → target user 名で **byte rewrite**。両 value は plain UTF-16 LE 文字列で
      offset table 無しのため byte 伸長安全
    - 巨大 binary blob (`1102022a`, `11020434`, `1102039b`, `01020409`, `01020fff`,
      `11026626` 等) は **据置** (touch 厳禁、internal offset 破壊リスク)。Outlook が
      初回起動後に truth value (`001f6700` + 実 PST) から regenerate する
  - **flow 変更** (Stage 3): reg import 経路を
    `source.reg → BL-transformed.reg → hive-prefix-rewritten.reg → reg.exe import`
    の 2 段 transform 構成に変更。temp file は両 stage で cleanup
  - **operator 動線変化**:
    - 旧 (v0.10.4): Outlook 起動 → password (期待値、実際は 0x8004010F)
    - 新 (v0.10.5): Outlook 起動 → "再起動が必要" 自動 close → Outlook 再起動 → password 入力 → 送受信 OK
    - 操作者の手順 step が 1 増えるが `feedback_no_operator_judgment` 原則は維持
      (画面指示通り再起動するだけ、判断要素ゼロ)
  - **完了 popup 文言更新**: 2-launch flow を明示、`Contacts are visible from launch`
    を補足
  - **manifest schema**: 変更なし (backup 側は素の reg のまま採取、transform は
    restore 時に施す)
  - **検証**: 2026-05-16 実機 PoC (y_suzuki @ source / Administrator @ target,
    365 → 2019 cross-version) で上記 flow + 送受信 + アドレス帳表示まで確認済
  - **新規 perProfile field**: `Summary.regProfilesImported` の各 detail に
    `blTransformed = $true/false` を追加 (将来のトラブルシュート用)

### Fixed
- apps/fabriq_backuper v0.10.3 → v0.10.4 (Phase 2.10.2 hotfix / `reg.exe import` stderr 起因の false-error 修正):
  実機 round-trip 検証 (`E:\test\outlookbktest\restorelog.txt`) で **reg import 自体は
  成功 (registry にデータ着地) しているのに section が `[ERROR]` 扱い** となる症状を
  確認。出力された message が "この操作を正しく終了しました。" という Japanese
  localized success message そのものだったため stream 経路を切り分け検証 (`e:/tmp/
  test_reg_import_stderr.ps1`) した結果、**`reg.exe import` は成功時の message を
  STDERR に出力**するという非対称仕様が判明。
  - **根本原因**: `& reg.exe import $RegPath 2>&1` の `2>&1` で stderr が PS error
    stream にマージ → fabriq engine が section に対して設定する
    `$ErrorActionPreference = 'Stop'` 環境下で ErrorRecord 検出 → 即 terminating
    error 化、本来 verify ステップに進むはずだった処理が手前で死んでいた
  - **修正**: `Invoke-RegImport` を `Start-Process -RedirectStandardOutput
    $tempOut -RedirectStandardError $tempErr` 方式に変更。stream を file 経由で
    完全分離捕捉、PS stream merging を回避。stdout / stderr を combine して
    diagnostic 用 Output 文字列を組み立てる
  - **対称性メモ**: backup 側の `reg.exe export` は実機検証で問題なし
    (success message が STDOUT) のため未修正。reg.exe コマンド内非対称が原因なので
    backup.ps1 は touch しない
  - **再検証**: 同 patch で round-trip し直して `strategy: 'B (reg-import)'` +
    completion popup `Outlook POP - Restore Complete` まで進むことを確認したい

### Added
- apps/fabriq_backuper v0.10.2 → v0.10.3 (Phase 2.10.2 / outlook_pop restore に Strategy B 自動 reg import を実装):
  Phase 2.10.1 で採取した profile registry hive (`profile_<name>.reg`) を target user
  の HKCU に自動 import する経路を restore.ps1 に統合。実機 PoC で実証された
  「reg import → PST 配置 → Outlook 起動 → password 入力のみ」の経路を fabriq から
  ワンクリックで再現できるようになった。
  - **新フロー (5 stage)**:
    - **Stage 1**: manifest.json 読み込み + planned accounts flatten
    - **Stage 2** (Strategy A/B 共通): PST を target user `Documents\<localized>\<email>.pst`
      に rename 配置 (idempotent、userdata section が事前配置済前提)
    - **Stage 3** (Strategy B 主動線): `items.regExports[]` 各 profile について
      - 1. `Get-RegFileSourceHive` で .reg の hive prefix を検出
        (`HKEY_CURRENT_USER` または `HKEY_USERS\<src_SID>`)
      - 2. `Resolve-HkcuRoot.RegExePath` で target hive prefix を取得
      - 3. `Convert-RegFileToTargetHive` で source/target prefix が異なれば
        .reg を temp file に書き換え (`[HKEY_*\...]` ヘッダ置換、UTF-16LE BOM 維持)
      - 4. `reg.exe import` で target hive に注入、temp file は cleanup
    - **Stage 4** (verification): `Test-AccountImported` で
      `HKCU\…\Profiles\<name>\9375CFF…\<NN>` の `POP3 Server` が manifest と
      一致するか確認、全 account verify pass で Strategy B 確定
    - **Stage 5a** (Strategy B 成功): MessageBox 「Outlook 起動 → password 入力のみ」
    - **Stage 5b** (Strategy A fallback): 既存の `RESTORE_INSTRUCTIONS.txt` 生成
      + notepad popup ロジックを温存 (操作者が wizard で手入力する経路)
  - **fallback gate** (Strategy A 行きを決める条件、いずれかで発火):
    - `items.regExports[]` が空または欠落 (2.10.0 以前の旧 backup)
    - `Resolve-HkcuRoot` が null/empty を返す
    - .reg の source hive prefix が検出不能
    - `reg.exe import` 非ゼロ終了
    - 任意 account の verify が NG
  - **未実装の判断停止点**:
    - .reg 内 binary 値の PST path 書き換え (Outlook の path forgiveness が
      PoC で確認済のため省略)
    - IMAP account の自動移行 (Phase 2.9.x で skip 設計、別 phase で検討)
    - Contacts (`CONTAB`) の post-import 可視性検証 (PoC で目視確認だが
      個別 verify は未実装、reg import 一括の副作用に乗せる)
  - **新規 helper 関数** (restore.ps1 内、 module-local):
    `Get-RegFileSourceHive`, `Convert-RegFileToTargetHive`, `Invoke-RegImport`,
    `Test-AccountImported`
  - **Summary 拡張**: `Summary.strategy` で B / A-fallback / A-no-regExports を
    明示、`Summary.regProfilesImported` で import 成功 profile 数を記録
  - **検証想定**: 1 PC round-trip (OLD-PC-02 y_suzuki backup → NEW PC Administrator
    restore) で `strategy: 'B (reg-import)'` が出ること + Outlook 起動 →
    password popup → 完了が実機確認できれば release 可

### Fixed
- apps/fabriq_backuper v0.10.1 → v0.10.2 (Phase 2.10.1 hotfix / `notes` 文字列の Japanese 由来 mojibake 修正):
  Phase 2.10.1 で追記した manifest `notes[2]` の string literal に Japanese 文字
  ("ファイル") を含めていたため、`.ps1` の encoding が cp932 解釈されて
  manifest.json 内で `"Outlook 繝輔ぃ繧､繝ｫ"` に化けていた (実機 backup 実行で確認)。
  - **修正**: notes 文字列を完全 English 化、localized folder 名は
    `items.profiles[].accounts[].pst.sourcePath` から restore 時に派生させる旨に
    書き換え。`feedback_scripts_english_only` ルール準拠
  - **影響範囲**: 表示用 notes フィールドのみ。reg export 本体や
    `items.regExports[]` のデータ取得は無影響 (実機テストで正常確認済)

### Added
- apps/fabriq_backuper v0.10.0 → v0.10.1 (Phase 2.10.1 / outlook_pop backup に profile registry hive export を追加 — Strategy B 基礎データ採取):
  ユーザ実機 PoC で「source の profile registry hive (`HKCU\…\Outlook\Profiles\<name>`)
  を `reg export` → target user の HKCU に `reg import` → PST を target の標準
  Documents\Outlook ファイル\ 配下に手動配置 → Outlook 起動でパスワード入力のみで
  完了」という Strategy B の実用性が確認された (cross-user s_suzuki → Administrator,
  cross-version 365 → 2019)。backup 側でその基礎データ (.reg ファイル) を採取する
  ステップを追加。
  - **新規動作** (`outlook_pop/backup.ps1`):
    - 既存の profile walk + manifest 生成に加えて、accounts.Count > 0 の各 profile
      について `reg.exe export "<RegExePath>\…\Profiles\<name>" profile_<name>.reg /y`
      を実行
    - `RegExePath` は `Resolve-HkcuRoot` から得るため cross-user backup
      (admin elevation + 別ユーザ hive) にも対応
    - profile 名は filesystem-safe にサニタイズ (`[\\/:\*\?"<>\|]` を `_` 置換)
    - 失敗時 (`reg.exe` 非ゼロ終了 or ファイル未生成) は warning 行追加のみ、
      section は通常通り Success を返す (Strategy A fallback が依然有効なため)
    - manifest の `items.regExports[]` に `{profileName, regFile, sourceKey,
      sizeBytes}` を記録 (Strategy B restore がこれを読んで `reg import` する)
  - **manifest schema 拡張** (`fabriq-outlook-pop-backup` schemaVersion=1):
    - `items.regExports[]` 追加 (additive、schemaVersion 据え置き)
    - `notes` から PRF 言及を削除し Strategy A / Strategy B の 2 行に置換
  - **未着手**: restore.ps1 (Phase 2.10.2 で `reg import` 経路を追加予定。Strategy
    A は fallback として残す。Contacts 可視性は実機検証で詰める)

### Changed
- apps/fabriq_backuper v0.9.10 → v0.10.0 (Phase 2.10.0 / outlook_pop restore を Strategy A に転換):
  Phase 2.9.2c-h で試行錯誤した PRF / `ImportPRF` registry / first-run 抑止 /
  Section 7 mapping / 自動検証 polling **すべての自動化試行を撤去**し、
  「PST 配置 + 操作者向け手順書 popup」のシンプル設計に転換。
  - **根拠**: Microsoft 公式 (plan-outlook-2016-deployment) で
    "PRF files don't work and are no longer needed in Outlook 2016 and
    later versions" と明文。試行 8 回 (Phase 2.9.2a-h) で全敗していた経緯と整合
  - **新 restore.ps1 動作**:
    - 各 POP account について PST が target に配置されているか確認
      (userdata section が事前配置済前提)
    - PST を `<email>.pst` に idempotent rename
      (operator wizard 時の path-collision-attach のため)
    - `<aggregate>/sections/outlook_pop/RESTORE_INSTRUCTIONS.txt` を生成
      (server / port / SSL / username / SMTP 設定 / PST パス + step-by-step)
    - MessageBox popup + notepad で instructions ファイルを自動表示
  - **削除した dead code**:
    - `Get-OutlookExePath` / `Stop-OutlookProcess`
    - `Format-PrfLine` / `New-PrfContent` (Section 1-7 全部)
    - `Get-OutlookSetupKeyPath` / `Set-OutlookFirstRunSuppress` /
      `Set-OutlookImportPrfRegistry` / `Clear-OutlookImportPrfRegistry`
    - `Get-PstPathsFromCurrentProfile` (自動検証 polling 用、不要に)
  - **operator workflow**: notepad で開く INSTRUCTIONS.txt を見ながら
    Outlook の Add Account wizard に server 設定を写し、"Existing Outlook
    Data File" として印字された PST path を選択、password 入力で完了。
    判断要素ゼロ (= feedback_no_operator_judgment 原則尊重)
  - **将来の Strategy B (profile registry hive export/import) PoC** は
    別途 1-2 時間で実機検証し、動けば次フェーズで実装する計画
    (memory: project_outlook_pop_automation_limits 参照)

### Changed
- apps/fabriq_backuper v0.9.9 → v0.9.10 (Phase 2.9.2h / 失敗時の状態保存 + 診断強化):
  Phase 2.9.2g (ImportPRF registry 経路) 実機検証で依然「Outlook 起動 →
  アカウント wizard 表示 (= ImportPRF が consumed されていない or PRF reject)」
  が再現。原因切り分けのため失敗時の証拠保全を全面強化。
  - **失敗時に registry / PRF を保持** (以前は cleanup していたので post-mortem
    inspection 不可だった)
    - `ImportPRF` registry 値はそのまま (engineer が manual Outlook 起動で
      live retry できる)
    - PRF file は `$env:TEMP` 元位置に残置 (registry が指すパス)
    - 同 PRF を `<aggregate>/sections/outlook_pop/debug/<profile>_<subKey>.prf`
      にコピー (archival)
  - **診断 log 強化** (`Set-OutlookImportPrfRegistry` 内):
    - 解決された Setup key path を log
    - `ImportPRF` 値 set 直後に read-back して値を確認、null なら warning
  - 失敗時 error message に **engineer 用 4 行 hint** を出力:
    - PRF live path / PRF archive path / ImportPRF registry path
    - 「Outlook 手動起動で live retry / regedit で registry inspect」 hint
  - `AccountResults` に `debugPrfCopy` / `importPrfRegistry` 追加

### Changed
- apps/fabriq_backuper v0.9.8 → v0.9.9 (Phase 2.9.2g / `/importprf` cmdline → `ImportPRF` registry 経路):
  Phase 2.9.2f で PRF 構造を完全化したが、実機での `outlook.exe /importprf
  <path>` 手動実行 (engineer による直接検証) で **「Outlook 起動するが import
  されない」が再現**。原因は別だった: Outlook 2016+ の **first-run wizard が
  PRF 処理を block** していた (Microsoft KB 0b0450b8 + robert365 確認)。
  cmdline `/importprf` ではなく **registry 経由** が モダン Outlook の正攻法。
  - **新規 helpers** (restore.ps1):
    - `Get-OutlookSetupKeyPath` — HKCU\\Office\\<ver>\\Outlook\\Setup を 16.0/15.0 探索
    - `Set-OutlookFirstRunSuppress` — first-run wizard / EULA を抑止:
      - `HKCU\\Software\\Policies\\Microsoft\\Office\\<ver>\\Common\\General\\OptInDisable=1`
      - `HKCU\\Software\\Microsoft\\Office\\<ver>\\Registration\\AcceptAllEulas=1`
    - `Set-OutlookImportPrfRegistry -PrfPath <path>` — FirstRun/First-Run flag を
      削除して `HKCU\\...\\Outlook\\Setup\\ImportPRF = <path>` (REG_SZ) を set。
      Outlook 起動時に自動消費される
    - `Clear-OutlookImportPrfRegistry` — verification 後 (success / failure 問わず)
      `ImportPRF` を削除、次回 operator 起動時に re-import 暴発を防ぐ
  - **invocation 変更**: `Start-Process outlook.exe /importprf <path>` →
    `Set-OutlookFirstRunSuppress` + `Set-OutlookImportPrfRegistry` +
    `Start-Process outlook.exe` (switch なし)
  - これで fresh user (キッティング後の初回 Outlook 起動) でも PRF 処理が
    動く想定

### Fixed
- apps/fabriq_backuper v0.9.7 → v0.9.8 (Phase 2.9.2f / PRF 構造修正: Section 7 追加 + canonical name):
  Phase 2.9.2e で保存できるようになった PRF を engineer (= user) が手動で
  `outlook.exe /importprf` 実行 → **「Outlook 起動するが import されない」を
  実機確認**。生成 PRF と Microsoft KB Q259957 の正規 sample を比較した
  結果、構造的に 2 件不足していた:
  - **Section 7 (Internet Account property mapping) 完全欠落**
    Microsoft 公式は「Section 6/7 は OCT 自動生成、編集禁止」と書いていたが
    生成すら無かった。Section 7 は OCT alias / canonical name と MAPI
    property ID の対応表で、Outlook 2016+ はこれが無いと Account section の
    値を解釈できず silently reject する
  - **Section 5 で OCT alias 名を使用** (`POP3UserName` / `POP3UseSSL` /
    `SMTPEmailAddress` ではなく `EmailAddress` 等)。canonical name
    (`POP3LogonName` / `POP3SSL` / `SMTPEmailAddress` etc.) に変更
  - **修正内容**:
    - Section 5 の key 名を全部 canonical 名に書き換え (9 件)
    - Section 7 を新規追加。KB Q259957 verbatim の property mapping
      (`AccountName=PT_STRING8,0x1235` 等 23 行) を埋め込み
    - Internet Account alias を email 直書きから ASCII-safe `PopAcct1`
      に変更 (`@` 等の special char が Section header 名として解決不能)
  - **memory 反映**: PRF の Section 6/7 必須性 + canonical vs OCT alias の
    使い分けは documented されていない罠だったので memory に残す予定

### Changed
- apps/fabriq_backuper v0.9.6 → v0.9.7 (Phase 2.9.2e / 失敗時 PRF 保存):
  Phase 2.9.2d 適用後の実機検証で「PRF import が profile/account を作って
  いない」という根本問題が見えてきた。原因切り分けには **生成された PRF
  ファイル本体の inspection が必須** だが、現状コードは success/failure
  関わらず PRF を即削除していた。
  - **失敗時のみ PRF 保存**: 検証 fail 時に PRF を
    `<aggregate>/sections/outlook_pop/debug/<profile>_<subKey>.prf` に
    移動。manifest と一緒に travel するので engineer がどこからでも inspection 可能
  - 成功時は従来通り削除
  - `AccountResults` に `preservedPrfPath` を追加。engineer escalation 時に
    そのまま渡せる
  - error message にも保存 path + manual retry hint を組込:
    "run outlook.exe once manually to dismiss [first-run dialogs], then retry"

### Fixed
- apps/fabriq_backuper v0.9.5 → v0.9.6 (Phase 2.9.2d / restore idempotent rename):
  Phase 2.9.2c で診断 log 強化後の再検証で「前回失敗 restore が rename だけ
  完了して残した `<email>.pst` ファイル」が次回 restore で collision 扱いに
  なり retry 不能だった問題を修正。
  - **idempotent rename**: `<email>.pst` が既に存在する場合、rename を skip
    して PRF import に進む (前回 partial success の resume として扱う)
  - 元名ファイル (`<original>.pst`) も並存している場合は **削除せず warning に
    記録** (操作者が後で engineer 判断で手動 cleanup 可能、destructive
    auto-delete は禁忌)
  - 効果: 1 回目失敗 → 2 回目以降 retry がスムーズに完走する。collision で
    詰む状態を解消

### Fixed
- apps/fabriq_backuper v0.9.4 → v0.9.5 (Phase 2.9.2c / restore 診断ログ + 検証 robust 化):
  Phase 2.9.2b の実機検証で restore が「上手くいかなかった」が console log に
  失敗情報が出ず "止まったように見える" 状態だった。3 件の改善で解消。
  - **診断ログ強化**: 全 fail branch に `Show-Error` 追加。silent warning
    array 蓄積だけだった箇所を console 可視化
  - **`OverwriteProfile=Append` → `Yes`**: fresh target (kitting setup) で
    "Outlook" プロファイル不在の状態でも import が profile を新規作成する
    よう変更。Append は existing profile への追加専用、不在時は no-op だった
  - **検証 polling 化**: 固定 15s sleep + 1 回チェックを **5s 刻みで最大 60s
    poll** に変更。Outlook 365 first-run は PRF 処理に 20-40s かかるので
    15s では足りなかった。早期確認できれば early-exit、タイムアウト時は最後の
    registry 状態を engineer-actionable diagnostic として `Show-Error` 出力
    (PRF 内容確認 / first-run dialog blocking / プロファイル登録状況の
    切り分け hint も同梱)

### Added
- apps/fabriq_backuper v0.9.3 → v0.9.4 (Phase 2.9.2b / outlook_pop restore 自動 mode):
  outlook_pop section の restore.ps1 を本実装。Phase A の backup-only stub から
  「PST を rename 配置 → pure POP3 PRF を /importprf → registry 検証」フロー
  に格上げ。`feedback_no_operator_judgment` 原則準拠で **operator 操作ゼロ**、
  失敗時は engineer-actionable diagnostic で fail loud。
  - **per-account restore flow**:
    - 1. manifest の `pst.sourcePath` 不在 → Failed (backup 段階で検出失敗の累計)
    - 2. cross-user rebase: source の user 部分を `TargetUserProfilePath` に
        置換 (例: `C:\Users\y_suzuki\Documents\Outlook ファイル\foo.pst` →
        `C:\Users\Administrator\Documents\Outlook ファイル\foo.pst`)
    - 3. userdata section が事前配置した PST を `Test-Path` で確認、無ければ Failed
    - 4. **`<email>.pst` に rename** (path-collision attach のため)
    - 5. `OUTLOOK.EXE` を Stop-Process
    - 6. pure POP3 PRF を `%TEMP%` に生成 (Service1 / DeliveryStoreNode 等の
        細工なし、`OverwriteProfile=Append`)
    - 7. `outlook.exe /importprf <prf>` 実行 + 15 秒 sleep + PRF 削除
    - 8. **自動検証**: profile を再 subkey walk して `001f6700` 値の中に
        rename 先 path が登録されているか確認 → 一致なら Success / 不一致なら
        Failed with diagnostic (registry 内の全 PST path も warning に記録)
  - **新規 helpers**:
    - `Get-OutlookExePath` — Office16 標準 install path 4 候補を探索
    - `Stop-OutlookProcess` — `Get-Process OUTLOOK | Stop-Process -Force` + 1.5s sleep
    - `Format-PrfLine` — null/empty 値を skip して `Key=Value` 行を返す
    - `New-PrfContent` — Microsoft canonical 7-section PRF を 1 account 分組立
    - `Get-PstPathsFromCurrentProfile` — backup 側と同じ subkey walk を target
      profile に対して実行、自動検証で使う
  - **operator 視点**: Per-entry checklist (Phase 2.7.8) で各 account 単位の
    InProgress → Done / Failed が表示される。判断要求は一切なし
  - **未実装 / 既知制約**:
    - PST 自動 attach 時の locale 対応 (`Outlook Files` vs `Outlook ファイル`)
      は source manifest の path 由来でそのまま target に再現するロジックなので、
      同言語環境 (キッティング業務の典型) では正しく動作
    - cross-locale 移行 (英 source → 日 target 等) は別途設計検討
      (memory: project_outlook_files_folder_localization)
    - password は PRF に含めない (Outlook 2016+ で deploy 不可確認済) →
      operator が Outlook 初回送受信時に手入力
    - 複数 PST profile + EntryID parser 失敗 case の robust 化は後回し

### Fixed
- apps/fabriq_backuper v0.9.2 → v0.9.3 (Phase 2.9.2a-v2 / PST 検出を subkey walk に切替):
  Phase 2.9.2a で実装した EIDMSW EntryID parser が **本番 Outlook 環境では
  動作しない** ことが実機で判明 (Microsoft 公開 spec は sample wrapped PST
  provider 用、production の PST provider は `MAPIUID + 2 nulls + "mspst.dll" +
  undocumented bytes + path` という別 format)。検出戦略を二段構えに変更。
  - **新規 helper**: `Get-PstPathsFromProfile -ProfileKeyPath <path>` —
    profile registry を recursive 走査して `001f6700` (REG_BINARY UTF-16LE)
    を持つ subkey をすべて列挙 → PST file paths のリストを返す。これは
    deterministic で EntryID format に依存しない
  - **検出戦略**:
    - profile に PST 1 つ → そのまま採用 (`detectionMethod: profile-subkey-walk`)
    - profile に PST 複数 → EntryID parser で disambiguate 試行、成功なら採用
      (`detectionMethod: entryid-parse-confirmed-by-walk`)、失敗なら fail loud
    - profile に PST 0 個 → EntryID parser 単独試行
      (`detectionMethod: entryid-parse-only`)、失敗なら fail loud
  - **manifest 拡張**: `pst.profileCandidates` (profile 内 PST 一覧) 追加。
    multi-PST 環境の engineer 解析用
  - **diagnostic 強化**: EntryID hex dump を 32 → 128 bytes に拡大。
    将来 production EntryID format を offline 解析する時の参考データ用
  - operator 視点は不変: 失敗 = engineer escalate、判断要求なし

### Added
- apps/fabriq_backuper v0.9.1 → v0.9.2 (Phase 2.9.2a / outlook_pop PST mapping detection):
  Backup 時に各 POP3 アカウントが使用している **PST file path を deterministic
  に検出** して manifest に記録するように拡張。Phase B (restore 自動化) の
  「PST を `<email>.pst` に rename して path-collision attach」設計の前提を
  実装したもの。
  - **新規 helper**: `Get-PstPathFromDeliveryStoreEntryId -EntryIdBytes <byte[]>`
    - POP アカウントの `Delivery Store EntryID` (REG_BINARY) を Microsoft
      公式の wrapped PST store provider EIDMS / EIDMSW format に従って parse
    - byte 21 が 0x00 なら EIDMSW (Unicode) / それ以外なら EIDMS (ASCII) と
      判別、それぞれ対応する null-terminator (0x00 / 0x00 0x00) まで読む
    - validation: 抽出パスが drive letter で始まり `.pst` で終わる場合のみ
      採用、それ以外は `$null` を返す
  - **manifest 拡張**: 各 account に `pst` ブロック追加
    - `sourcePath` / `sourceFileName` / `detectionMethod` /
      `detectionStatus` (`present` / `path-only` / `unavailable`) /
      `detectionReason`
  - **失敗時挙動**: parse 失敗時は section 全体は `Success` のまま、当該
    account のみ `pst: { sourcePath: null }` で記録 + warnings に EntryID
    先頭 32 bytes の hex dump を残す (engineer 解析用)。restore 側は
    sourcePath 不在の account を `Failed` で扱う
  - operator 視点: 何も求められない (失敗しても section 全体は Success、
    restore 段階で初めて該当 account 単位で fail / engineer escalate)。
    `feedback_no_operator_judgment` 原則準拠

### Fixed
- apps/fabriq_backuper v0.9.0 → v0.9.1 (Phase 2.9.0a / outlook_pop value 名修正 + SectionParam 配線):
  Phase 2.9.0 Phase A 実機テスト (`E:\test\outlook_pop\manifest.json`) で
  pop3.userName / smtp.userName / smtp.useAuth が null となっていた問題を修正。
  - 修正した registry value 名 (実機 Outlook 16.0 で動作確認):
    - `POP3 User Name` → **`POP3 User`**
    - `SMTP User Name` → **`SMTP User`**
    - `SMTP Use Sicily` → **`SMTP Use Auth`**
    - (`POP3 Use Sicily` は SPA 認証フラグとして正しいので維持)
  - backup_view.ps1: `outlook_pop` セクションへ `SourceUserProfilePath`
    SectionParam を渡すよう拡張。これまで printer/userdata のみだったため
    cross-user 時に sourceUser メタデータが null だった (今回はローカル
    admin = HKCU 同一ユーザだったので実害なし)
  - Phase A 実機検証ログ:
    - 1 POP アカウント (`user@example.jp` @ pop.example.jp:995 SSL) を
      正常採取
    - 同一プロファイル下の subKey 00000001/00000003 (POP3/IMAP どちらの
      Server 値も持たない、LDAP/AddressBook 等の補助 entry) は意図通り
      `otherSkipped` として除外

### Added
- apps/fabriq_backuper v0.8.0 → v0.9.0 (Phase 2.9.0 Phase A / Outlook POP アカウント backup):
  Outlook (classic 2016/2019/2021/365、registry version 16.0) の **POP3
  アカウント設定を registry から JSON manifest にダンプする** 新セクション
  `outlook_pop` を追加。**Phase A は backup のみ** (restore は次フェーズ)。
  - **新規セクション**:
    - `data/sections.csv` に `outlook_pop` 追加 (既定 Enabled=0、明示選択方式)
    - `lib/sections/outlook_pop/backup.ps1` (新規 ~250 行) — HKCU 配下の
      `Software\Microsoft\Office\16.0\Outlook\Profiles\<prof>\
      9375CFF0413111d3B88A00104B2A6676\<NN>` を walk、各 POP3 アカウントから:
        - 文字列値 (REG_BINARY UTF-16LE) → `[Text.Encoding]::Unicode.GetString` で decode + 末尾 null 除去
        - 数値 (REG_DWORD) → そのまま整数として取得
        - Account Name / Display Name / Email / POP3 Server,User,Port,SSL,Sicily / SMTP Server,User,Port,SSL,Sicily,AuthMethod を採取
      manifest schema: `fabriq-outlook-pop-backup` v1。`items.profiles[].accounts[]` 構造
    - `lib/sections/outlook_pop/restore.ps1` (Phase B 用 stub、`Status='Skipped'`)
  - **意図的な除外**:
    - Password (DPAPI per-user/per-machine 暗号化、cross-PC 復号不可) は **manifest に含めない**。
      ただし `passwordStored` boolean (POP3/SMTP それぞれ存在フラグ) は trace 目的で記録
    - IMAP アカウントは検出 + count するが backup 対象外 (Phase A スコープ外、IMAP Server 値で判定)
    - 新 Outlook (2024〜、クラウド設定) は対象外
  - **fabriq 既存パターン踏襲**:
    - `Resolve-HkcuRoot` で admin 昇格 / cross-user の HKCU redirect に対応
    - `SourceUserProfilePath` SectionParam (userdata セクションと同じ命名) で
      target user の registry 経路を選択可能
    - Outlook 16.0 が見つからなければ 15.0 (Outlook 2013) を fallback 検索
  - **Phase A 検証手順**: backup 実行 → `sections/outlook_pop/manifest.json` を
    確認 → 手書きで Microsoft canonical 7-section PRF を組み立て → 別 PC で
    `outlook.exe /importprf <path>` テスト → 動作確認できたら Phase B (restore
    自動化、PRF 動的生成 + Stop-Process OUTLOOK + importprf + cleanup) へ
  - **PRF 仕様調査結果** (CHANGELOG memo): 元 AI 提案にあった `[ServiceEGS]` /
    `ServiceName=MSEMS` は **Exchange 専用** で POP3 では使えない。POP3 は
    `[Service List]` に `ServiceN=Internet E-mail`、本体は `[AccountN]`
    セクション。また password を PRF に書く方式は **Outlook 2016+ では機能しない**
    (Slipstick / Microsoft KB Q259957 確認済)。Phase B 設計はこの正解情報に
    沿って実装する

### Added
- apps/fabriq_backuper v0.7.10 → v0.8.0 (Phase 2.8.0 / Folder/File Browse 時の env-var 自動変換):
  Add/Edit userdata エントリダイアログで [Folder...] / [File...] からパスを
  選択した際、選択 user のプロファイル配下なら **prefix を自動的に
  `%USERPROFILE%` / `%APPDATA%` / `%LOCALAPPDATA%` に書き戻して入力欄に
  反映**するように変更。CSV に絶対パスではなく env-var 形式で保存されるので、
  cross-user 移行や admin 昇格コンテキストでも portable に維持される。
  - 例:
    - `C:\Users\foo\Desktop` → `%USERPROFILE%\Desktop`
    - `C:\Users\foo\AppData\Roaming\Microsoft\Signatures` → `%APPDATA%\Microsoft\Signatures`
    - `C:\Users\foo\AppData\Local\Google\Chrome\User Data` → `%LOCALAPPDATA%\Google\Chrome\User Data`
    - `D:\Projects\myrepo` → 絶対パスのまま (どの env var とも一致しないため)
  - **新規ヘルパー** (user_selector.ps1): `ConvertTo-EnvVarPath
    -AbsolutePath <p> -UserProfilePath <profile>` — `Expand-PathWithUser`
    の逆操作。longest-prefix-first で `%APPDATA%` / `%LOCALAPPDATA%` /
    `%USERPROFILE%` の順に判定し、いずれにも該当しなければ絶対パスを返す。
    prefix 直後の文字が separator または終端の場合のみマッチ (誤マッチ防止)
  - **呼び出し側** (userdata_edit_dialog.ps1): Folder Browse と File Browse の
    OK 時に `ConvertTo-EnvVarPath` を通してから textbox に反映。`try/catch`
    で fallback (helper が見つからなくても元の動作に戻る)
  - 既存 entry を Edit するときも同じ。手動入力した絶対パスは変換対象外

### Fixed
- apps/fabriq_backuper v0.7.9 → v0.7.10 (Phase 2.7.10 / `$script:` スコープ解決問題):
  Phase 2.7.9 で Get-Command ゲートを撤去したが、streaming/checklist は依然
  反応せず。実機で popup は動くのに streaming は動かない、というユーザ報告から
  原因を `$script:` の dynamic 解決問題と特定。
  - 原因の核心: `Add-ProgressLog` などの関数は `$script:ProgressLogBox` を
    参照しているが、PowerShell の `$script:` は **関数を実行している現在の
    script コンテキスト** によって動的に切り替わる。section script を engine
    が `& $scriptPath` で起動すると、section は独自の script スコープを持つ
    ため、そこから呼ばれた `Add-ProgressLog` 内の `$script:ProgressLogBox`
    は **section のスコープに解決され、null** となっていた。popup は
    `Show-CompletionPopup` が `Invoke-BackupStart` (fabriq script スコープ
    の関数) から呼ばれるため `$script:MainForm` が正しく解決され動作していた、
    という非対称な挙動だった
  - 修正: UI コントロール参照のうち、section から呼ばれるパス上にある 2 個 -
    `$script:ProgressLogBox` → **`$global:Fbp_ProgressLogBox`** /
    `$script:ProgressEntriesGrid` → **`$global:Fbp_ProgressEntriesGrid`**
    に昇格。`Fbp_` prefix で global namespace の汚染を最小化
  - 副作用なし: New-ProgressView / Initialize-ProgressView / Add-ProgressLog /
    Initialize-ProgressEntries / Set-EntryStatus の全箇所を一括書き換え

### Fixed
- apps/fabriq_backuper v0.7.8 → v0.7.9 (Phase 2.7.9 / streaming/checklist 無反応バグ):
  Phase 2.7.4 で入れた robocopy streaming と Phase 2.7.8 で入れた per-entry
  チェックリストが、**実機で全く反応しなかった**問題を修正。
  - 原因: section script (`userdata/backup.ps1` / `userdata/restore.ps1`) を
    engine から `& $scriptPath` で呼んだ際、`Get-Command Add-ProgressLog
    -ErrorAction SilentlyContinue` が **親スコープにある dot-source 済み関数
    を検出できない** ケースがあり、`if` ゲートが常に偽となって Add-ProgressLog /
    Initialize-ProgressEntries / Set-EntryStatus がすべて no-op になっていた。
    `Test-AdminPrivilege` のような **直接呼び出し** は dynamic scope chain で
    解決できるが、`Get-Command` 経由の lookup は別経路を通る挙動
  - 修正: section 内の全 `if (Get-Command X -EA SilentlyContinue) { X ... }`
    パターンを **`try { X ... } catch { }`** に置換。直接呼び出しに変更し、
    console-only fallback の安全性は try/catch で確保
  - 影響: backup / restore とも、Phase 2.7.4 (streaming) と Phase 2.7.8
    (checklist) が **GUI 経由でようやく実際に動作**するようになる

### Added
- apps/fabriq_backuper v0.7.7 → v0.7.8 (Phase 2.7.8 / per-entry 進捗チェックリスト):
  Progress View に **エントリ単位の状態表示 grid** を追加。
  「Documents 終わった → Chrome User Data コピー中 → Desktop pending」が
  一目でわかるようになる。アプリ設定 entry が先に終われば、その時点で
  当該アプリの動作確認を始められるユースケース対応。
  - 新規ヘルパー (progress_view.ps1):
    - `Initialize-ProgressEntries -Entries @(@{Id=...; Label=...}, ...)`
      で planned エントリ一覧をチェックリストに展開
    - `Set-EntryStatus -Id <id> -Status <Pending|InProgress|Done|Partial|Failed|Skipped>`
      で個別エントリの状態を更新。マーカー (`[v] Done` 等) + 色 (Done=green,
      Failed=red, Partial=orange, Skipped=gray, InProgress=blue) を変更
    - DoEvents pump 内蔵で同期 UI スレッドでも即時反映
    - InProgress に変わった行は自動スクロール
  - レイアウト変更: Title (Y=14) → **Entry status grid** (Y=68, h=150) →
    **Detail log** (Y=248, h=362) → Done ボタン (Y=624)。既存の streaming
    log は縮小して併設
  - 呼び出し側 (`userdata/backup.ps1` / `userdata/restore.ps1`):
    planned 配列構築直後に `Initialize-ProgressEntries`、各エントリ処理開始時に
    `Set-EntryStatus -InProgress`、完了時に `Done` / `Partial` / `Failed` /
    `Skipped` のいずれか。`Get-Command` ガードで console 実行時の後方互換維持
  - Label の表示:
    - Backup: Description (空なら SourcePath)
    - Restore: manifest の sourcePath (Description は manifest に保存していない)

### Added
- apps/fabriq_backuper v0.7.6 → v0.7.7 (Phase 2.7.7 / userdata エントリ順並べ替え):
  Backup View の userdata grid に **[Up] / [Down] ボタン**を追加。選択行を
  上下に 1 つずつ移動でき、即時 CSV 保存 (.bak rotation) で永続化される。
  - 配置: editor 行内 Delete と Save changes の間
    (Add / Edit / Delete / Up / Down / Save changes の 6 ボタン構成)
  - 共有ヘルパー `Move-BackupEntry -Delta <-1|+1>` を追加し、Up/Down は
    1 行のラッパーで呼び出し
  - 並べ替え後、選択行のハイライトは移動先に追従
  - **重要**: バックアップ実行時の処理順 = userdata_list.csv の行順 →
    manifest.items.entries[] に焼き込まれる → restore はその順で実行。
    つまり CSV を並べ替えるだけで **次回 backup と その restore 両方** の
    順序が制御される (既存 backup の manifest 順は凍結のため変更不可)

### Changed
- apps/fabriq_backuper v0.7.5 → v0.7.6 (Phase 2.7.6 / robocopy multi-thread bump):
  `userdata/backup.ps1` と `userdata/restore.ps1` の robocopy 引数に
  **`/MT:16`** を追加 (既定 `/MT:8` → 16 に倍化)。
  - 期待効果: AppData / browser cache / Outlook signatures など極小ファイル
    大量系で +10〜20% のスループット改善
  - `/MT:32` (Microsoft MIGRATE 採用値) と比較して保守的に選択:
    HDD destination での seek storm リスクを避ける + log 行錯綜を抑える
  - 1Gbps LAN のワイヤ飽和は既に robocopy 既定で達成済みのため、
    本変更の主効果は **小ファイル系のレイテンシ隠蔽**
  - 大ファイル中心の workload では効果ほぼ無し (差なし)
  - 計測した結果さらに上げたい場合は `/MT:32` への昇格を検討 (1 行修正)

### Added
- apps/fabriq_backuper v0.7.4 → v0.7.5 (Phase 2.7.5 / 完了通知ポップアップ):
  バックアップ/リストア完了時に **MessageBox モーダル**で結果を表示するように。
  Progress View を凝視していなくても完了に気付けるよう改善。
  - **新規ヘルパー** (progress_view.ps1): `Show-CompletionPopup`
    (-Title / -Body / -Status)。Status により icon を出し分け:
    `Success` → Information, `Partial` → Warning, `Failed` → Error
  - Backup 完了 popup の本文: Status + Elapsed + Data size + Files/Dirs +
    Entries + Written to (AggregateDir)
  - Restore 完了 popup の本文: Status + Elapsed + Entries (success/skip/
    fail) + Restored from (AggregateDir)
  - 副次効果: MessageBox 出現時に OS 通知音 + タスクバー点滅が自動発生
    (ユーザが他作業中でも気付ける), `$script:MainForm.Activate()` でフォーム
    自体も foreground に持ち上げ

### Added
- apps/fabriq_backuper v0.7.3 → v0.7.4 (Phase 2.7.4 / 進行可視化 + Run summary):
  バックアップ/リストアが silent に見える問題と、所要時間 / データ量がわからない
  問題をまとめて解消。
  - **robocopy 出力の line-by-line streaming**: `userdata/backup.ps1` と
    `userdata/restore.ps1` の robocopy 呼び出しを stdout/stderr 一行ずつ
    `Add-ProgressLog` に転送する形に変更。8 行毎に
    `[System.Windows.Forms.Application]::DoEvents()` を pump し、同期 UI
    スレッドでも message queue が処理されて Progress View 上で **ファイル名が
    流れる**ようになる。実行コストは無視できる範囲、Runspace 化なし
  - **Run summary block**: backup_view / restore_view の Invoke-XxxStart
    で全体 stopwatch を取り、終了後に `Run summary:` ブロックを Progress
    View 末尾に追記:
    - Elapsed: 経過時間 (`5m 23s` / `1h 12m 45s` 形式)
    - Data size: 各 section の Summary.totalBytes を集計 (Format-Bytes で
      KB/MB/GB 単位)
    - Files / Dirs / Entries: 利用可能な集計値を表示
    - restore 側は totalBytes が無いので Entries (success/skip/fail) を表示
  - **新規ヘルパー** (progress_view.ps1): `Format-Bytes`, `Format-Duration`
  - backup.ps1 の entry_log.txt は streaming 経由でも書き続ける (artifact
    保持)、restore は元から log file 書き出しなしのため UI 転送のみ

### Fixed
- apps/fabriq_backuper v0.7.2 → v0.7.3 (Phase 2.7.3 / Documents 内ジャンクション追跡問題):
  `%USERPROFILE%\Documents` をバックアップすると、Pictures / Music / Videos
  などの**兄弟フォルダの中身が Documents バックアップ内に混入**し、リストア時
  には移行先の実 Pictures / Music / Videos に書き戻されるという混乱挙動を修正。
  - 原因: Windows の XP 互換 junction (`Documents\My Pictures` →
    `Pictures` 等) を robocopy `/E` が**既定で追跡**するため、recursion が
    NTFS reparse point 越しに兄弟フォルダへ「滲み出して」いた。
    target 側でも同じ junction が存在するため、`backup\data\My Pictures\foo.jpg`
    を target の `Documents\My Pictures\foo.jpg` に書きに行くと NTFS が
    透過的に `Pictures\foo.jpg` へ再ルーティング、これがユーザ体感の
    「Documents に入っていたのに Pictures に移った」現象になっていた
  - 修正: `userdata/backup.ps1` の robocopy 引数に **`/XJD`** (eXclude
    Junction Directories) を追加。本物のサブフォルダは対象外なので副作用なし。
    Documents 配下の `My Pictures`/`My Music`/`My Videos` だけでなく、
    AppData 系の悪名高い再帰 junction (`AppData\Local\Application Data` →
    `AppData\Local` 等) も同時に回避
  - `userdata/restore.ps1` にも `/XJD` を defense-in-depth として追加。
    新規 backup には対象 junction 既に無いので no-op、旧 backup
    (Pictures content が混入したもの) に対しては誤書き込みを防止
  - **注意**: 0.7.2 以前で取得した Documents バックアップは Pictures /
    Music / Videos の内容を含んでいる可能性があるため、本パッチ適用後に
    **再バックアップ推奨**

- apps/fabriq_backuper v0.7.1 → v0.7.2 (Phase 2.7.2 / Browse mode printer list 不可視):
  Browse for backup でバックアップフォルダを選択した後、printer 一覧が grid に
  表示されない問題を 2 件の原因に分解して修正。
  - **Bug A**: `Invoke-RestoreBrowse` で
    `$script:RestoreExplicitDir = $chosen` を先にセットし、その直後に
    `$script:RestoreTimestampCombo.SelectedIndex = -1` を呼んでいたが、combo
    が以前 index 0 だった (= ローカルバックアップが存在する) 場合、
    `SelectedIndexChanged` イベントが発火して **イベントハンドラ内で
    `RestoreExplicitDir = $null` が呼ばれ、直前にセットした値が消去** され、
    `Update-RestoreSelection` が grid を Rows.Clear() で空にしてしまっていた。
    順序を入れ替えて combo を先に -1 にしてから ExplicitDir をセットする形に
    変更。Start Restore 時に "Browse mode が忘れられている" 問題も同時に解消
  - **Bug B**: `Show-RestorePrinterListFromAggregate` に `try { ... } catch { }`
    の silent catch があり、JSON parse 失敗 / `$pm.items.printers` が null /
    その他の例外がすべて握り潰され、grid が空のまま原因がわからない状態に
    なっていた。silent catch を撤廃し、エラー内容を `RestoreManifestLabel` に
    表示するよう変更。さらに manifest が空のケース / printer 件数 (shown / hidden /
    total) もラベルに出すよう改善
- apps/fabriq_backuper v0.7.0 → v0.7.1 (Phase 2.7.1 hotfix / layout clipping):
  Phase 2.7 で form を 900px のまま据え置いたが、ユーザのディスプレイ可視領域
  (タスクバー控除後 ~800px) より大きく **[Start Backup] / [Start Restore] /
  [Done] ボタンが画面下端に隠れていた**。また Add userdata entry ダイアログが
  640px 幅で **[Include ACL (/COPYALL)] checkbox が右端で見切れ、環境変数の
  ヒスト文字列も "(reso..." で切れていた**。
  - main_form.ps1: form 900 → **780** に縮小
  - backup_view / restore_view / progress_view / mode_select_view: 全 view を
    新 form 高さに合わせて再レイアウト。printer grid 高さを縮小 (216→140 backup
    / 418→350 restore)、Y 位置をタイトな配置にシフト、Start/Done ボタンを Y=624 に移動
  - userdata_edit_dialog: dialog 640 → **720** に拡張。SourcePath textbox /
    Exclude / Description テキストボックスを 544px に拡張、Browse ボタンを
    右シフト、IncludeAcl チェックボックスをダイアログ内に収まる位置に調整、
    環境変数ヒント文字列を簡潔化 (1 行に収まる長さに)
  - 内部: backup_view.ps1 の PSScriptAnalyzer warning も同時に解消
    (`$null` を左辺へ、`$sender` を `$src` にリネーム)

### Added
- apps/fabriq_backuper v0.6.1 → v0.7.0 (Phase 2.7 / Userdata editor + per-user path resolution):
  Userdata エントリの本格 GUI 編集機能と、移行元/先で paths に使用するユーザを
  選択する仕組みを追加 (MINOR / 新規 UI 機能 + sections への後方互換オプション追加)。
  - **新規ヘルパー**:
    - `apps/fabriq_backuper/lib/ui/csv_io.ps1` — `Read-UserdataCsv` /
      `Save-UserdataCsv`。書き込み時に 1-gen `.bak` rotation で破壊編集から保護
    - `apps/fabriq_backuper/lib/ui/user_selector.ps1` — `Get-UserProfileList`
      (Win32_UserProfile, Special 除外), `Get-LoggedOnInteractiveProfilePath`
      (Resolve-HkcuRoot 経由で admin 昇格時の logged-on user を解決),
      `Get-DefaultProfileIndex` (logged-on > current process > 0),
      `Expand-PathWithUser` (case-insensitive 置換で
      `%USERPROFILE%`/`%APPDATA%`/`%LOCALAPPDATA%`/`%USERNAME%` を選択ユーザに合わせて展開)
    - `apps/fabriq_backuper/lib/ui/userdata_edit_dialog.ps1` — Add/Edit
      モーダル (`Show-UserdataEditDialog`)。SourcePath / Folder Browse /
      File Browse / Recurse / ExcludePattern / OnConflict (skip/overwrite/rename) /
      IncludeAcl / Description / Enabled の全項目を扱う
  - **Backup View 拡張**: User Data セクションを編集 UI に格上げ
    - 行ごとの [On] checkbox は **ephemeral** (この実行回限りの enable/disable)
    - [Add] / [Edit] / [Delete] ボタンは押下時に CSV 即時保存 (.bak 取得)
    - [Save changes] ボタンで [On] toggle 状態を `userdata_list.csv` に書き戻し
    - **[Source user] dropdown** (logged-on user 既定) で
      `%USERPROFILE%` 等の展開先を選択可能に。admin 昇格による env var ずれを解消
    - 行 double-click でも Edit dialog 起動
  - **Restore View 拡張**: **[Target user] dropdown** を追加。
    restore 側でも path resolution を別ユーザに向けられるよう拡張
    (cross-user migration)
  - **section logic 拡張** (後方互換 - SectionParams optional key):
    - `userdata/backup.ps1`: `SourceUserProfilePath` を受け取り、
      `Resolve-EntryPath` 内で `Expand-PathWithUser` を優先使用。
      省略時は従来の `[Environment]::ExpandEnvironmentVariables` 動作。
      manifest.json に `sourceUser` ブロックを追加 (trace/debug 用)
    - `userdata/restore.ps1`: `TargetUserProfilePath` を受け取り、
      manifest の `sourcePath` 再展開時に `Expand-PathWithUser` を優先使用。
      省略時は従来通り `[Environment]::ExpandEnvironmentVariables`
  - **3-tier 永続化セマンティクス** (toggle / immediate / explicit save) は
    操作者の意図を反映: バックアップ実行直前の「今回だけこれを除外」と
    CSV ベースラインの編集を明確に分離

### Fixed
- apps/fabriq_backuper v0.6.0 → v0.6.1 (Phase 2.6.1 hotfix / Start button cut-off):
  Phase 2.6 で form height を 660 → 820 に拡張したが、Backup/Restore/Progress
  view の Start ボタン (Y=718, height 44) が form content area (実効 730px)
  を超えて**画面外にはみ出していた**。Form height を 820 → **900** に拡張して
  Start ボタン + 下部マージンを確保。

### Changed
- apps/fabriq_backuper v0.5.2 → v0.6.0 (Phase 2.6 / GUI polish: layout + UNC dialog):
  実機 UI 検証で指摘された 2 件を修正 (MINOR / 新規 dialog 追加 + layout 一新)。
  - **Form size**: 760×660 → **960×820** (printer / userdata grid を贅沢に
    取れるサイズ)。背景の理由: 旧サイズでは "Select All" ボタンが描画上
    重なって消えかけて見えていた + userdata プレビューがほぼ無視できる
    高さしかなかった
  - **layout 一新**: Backup View で printer grid を高さ 270 に拡張、
    userdata grid を 180 に拡張、Start ボタンを右下にきれいに配置。
    ボタン幅も統一 (Select All 96 / None 80 / Refresh 96)。Restore View
    も同形で再配置 (printer grid 440 高さ)
  - **新規: `lib/ui/unc_connect_dialog.ps1`** + `Show-UncConnectDialog`:
    Windows 標準 FolderBrowserDialog で UNC を直接入力できない問題に対応。
    Backup View / Restore View 双方に [Connect UNC...] ボタンを追加し、
    押すと専用 WinForms モーダル (UNC Path / Username / Password / Connect)
    で資格情報入力を一括処理。`New-PSDrive -Credential` で一時マウント、
    疎通確認後に destination root box に貼り付け (Backup 側) または
    後続の [Browse for backup...] が UNC 配下を見られる状態に (Restore 側)
  - lint: `Append-ProgressLog` → `Add-ProgressLog` (PowerShell approved verb)

### Fixed
- apps/fabriq_backuper v0.5.1 → v0.5.2 (Phase 2.5 / duplicate console 解消):
  Fabriq_BackUper.exe を double-click すると **conhost ウィンドウが 2 つ表示**
  されていた (launcher 起源の conhost #1 + self-spawn 起源の conhost #2) のを
  修正。self-spawn の `Start-Process powershell.exe` に **`-NoNewWindow`**
  を追加し、子プロセスが親の console window を共有するように変更
  (process isolation は維持、console window だけ共有)。
  fabriq main と同じ UX (conhost 1 つ + WinForms 1 つ) になる。

### Changed
- apps/fabriq_backuper v0.5.0 → v0.5.1 (default OnConflict 変更):
  `apps/fabriq_backuper/data/userdata_list.csv` の OnConflict 既定値を
  `skip` → `overwrite` に変更。**Migration workflow で機能不全だった既定挙動を修正**。
  - 旧 (skip): target に Desktop / Documents が存在する場合（ほぼ常に存在）
    エントリ全体を skip → 何も復元されない、という非実用的挙動だった
  - 新 (overwrite): robocopy `/E` で **merge** 動作 — target unique
    ファイルは保護、同名ファイルは backup で上書き、backup unique は追加。
    キッティング新 PC で Desktop に既存 shortcut (Edge / OneDrive 等) が
    あっても残しつつ旧 PC の Desktop ファイルを取り込む期待挙動
  - 注意: "overwrite" は merge セマンティクス（/MIR ではない）。
    target unique ファイルを削除したい完全 mirror が必要なら将来 `mirror`
    モード追加（要件次第、現状未実装）
  - operator は引き続き CSV の OnConflict 列で per-entry に
    `skip` / `overwrite` / `rename` を選択可能

### Changed
- apps/fabriq_backuper v0.4.0 → v0.5.0 (Phase 2.4 / UNC destination + Browse restore):
  バックアップ先と復元ソースを **任意の場所 (UNC 含む)** に指定できるよう拡張。
  manifest.json は既に portable descriptor なので、別途 "展開バッチ素材" 生成は
  不要 — 「Browse でフォルダを指定 → FabriqBackUper が manifest を読んで restore」
  だけで Migration workflow が成立する設計。
  - 新規: `lib/ui/unc_helper.ps1` (Test-UncPath / Connect-UncWithCredentials /
    Resolve-UncAccess)。UNC 未認証時に Get-Credential プロンプト
    （Windows 標準）→ New-PSDrive で一時マウント
  - 修正: `lib/ui/backup_view.ps1` 冒頭に "Destination root" テキストボックス +
    [Browse...] ボタン。既定値は `apps/fabriq_backuper/Backup`、UNC で
    `\\server\share\backups` 等に変更可。Start 時に Resolve-UncAccess で
    疎通＋認証を確保してから engine 呼び出し
  - 修正: `lib/ui/restore_view.ps1` に [Browse for backup...] ボタン追加。
    任意フォルダの aggregate manifest を読んで restore plan を構築
    (Hostlist 駆動経路と切り替え可能)。printer リストも内部 manifest 駆動
  - 修正: `lib/engine.ps1`:
    - `Invoke-BackuperBackupCore` に `-DestinationRoot` 追加
    - `Invoke-BackuperRestoreCore` に `-ExplicitAggregateDir` 追加 +
      `-PickedTimestamp` を optional 化
  - 修正: `lib/sections/userdata/restore.ps1` で **sourcePath 再展開**
    （cross-user 対応）: env var を含むパスは target process context で
    再 expand。`%USERPROFILE%` 等が backup-time の suzuki でなく
    restore-time の tanaka に解決される。env var なしの絶対パスは
    resolvedPath にフォールバック
  - form size: 720×540 → **760×660**（destination root + Browse 等のフィールド
    追加分のスペース確保）
  - kernel 公開 API 影響なし、Min Kernel API = 2.0.0
  - 既存 modules への波及: ゼロ
  - 既知: future 候補として「展開先ユーザの選択 GUI」(admin 昇格時の
    env var resolution 問題対応) はメモリに記録、Phase 2.7 以降で対応予定

### Changed
- apps/fabriq_backuper v0.3.1 → v0.4.0 (Phase 2.3 / userdata section 内製化):
  printer に続いて **userdata セクションも内製化**。出力先が
  `Backup/<OldPCname>/<ts>/sections/userdata/` に統合され、printer と
  userdata の保存先不一致を解消。modules/extended/userdata_backup は
  引き続き touched せず並走運用継続。
  - `lib/sections/userdata/backup.ps1`: 既存 module 全機能を内製版に移植
    (robocopy /B + ACL + ExcludePattern + per-entry OnConflict)。
    CSV ソースを **FabriqBackUper-owned** `apps/fabriq_backuper/data/userdata_list.csv`
    に切替（modules 側 CSV はもう参照しない）。`$SectionParams.IncludeEntries`
    で per-entry filter 可能（Phase 2.2.2 GUI editor が活用予定）
  - `lib/sections/userdata/restore.ps1`: manifest 駆動の内製 restore。
    per-entry OnConflict (skip/overwrite/rename) を尊重。
    `$SectionParams.IncludeEntries` でフィルタ
  - 新規: `apps/fabriq_backuper/data/userdata_list.csv`
    (Documents / Desktop / Outlook signatures 等のサンプル付き default)
  - 修正: `lib/ui/backup_view.ps1` userdata プレビューの CSV 参照先を
    `apps/fabriq_backuper/data/userdata_list.csv` に切替
  - **既存 modules への波及**: ゼロ (modules/extended/userdata_backup 並走)
  - 移行注意: operator が modules 側 CSV で行っていたカスタマイズは
    自動移行されない。新規 deployment では FabriqBackUper-owned CSV を
    手動で編集する必要あり（Phase 2.2.2 で GUI 編集機能を提供予定）

### Fixed
- apps/fabriq_backuper v0.3.0 → v0.3.1 (Phase 2.2.1a hotfix):
  Phase 2.2.1 で engine が全 section に `-SectionParams` を渡すように変更したが、
  userdata セクション wrapper の param 宣言を忘れていたため、printer 完了後
  に userdata 実行で "パラメーター名 'SectionParams' に一致するパラメーターが
  見つかりません" でクラッシュしていた。userdata wrapper（backup/restore 両方）
  に `[hashtable]$SectionParams = @{}` を追加して accept できるよう修正
  （wrapper 自身は SectionParams を無視、Phase 2.3 内製化時に活用予定）。
  同時に lint 警告 `$null` 比較順序（`$x -eq $null` → `$null -eq $x`）も修正。

### Changed
- apps/fabriq_backuper v0.2.1 → v0.3.0 (Phase 2.2.1 / printer section 内製化):
  printer の backup/restore セクションを内製化し、GUI 上で **per-printer 選別**
  (checkbox) を可能化。modules/extended/printer_backup は touched せず並走継続。
  - `lib/sections/printer/backup.ps1`: 既存 module 全機能を内製版に移植
    (Get-Printer 列挙 / DEVMODE / hwconfig / payload export 全部入り)。
    `$SectionParams.IncludePrinters` でフィルタ。出力は
    `Backup/<OldPCname>/<ts>/sections/printer/` に統合
  - `lib/sections/printer/restore.ps1`: manifest 駆動の内製 restore。
    Spooler restart を挟んだ 2 pass 構造 / Color/duplex の explicit Set /
    HKLM hwconfig + HKCU DEVMODE (Resolve-HkcuRoot 経由) すべて踏襲。
    `$SectionParams.IncludePrinters` でフィルタ
  - `lib/engine.ps1`: `Invoke-SectionScript` / `Invoke-BackuperBackupCore` /
    `Invoke-BackuperRestoreCore` に **`SectionParams` / `SectionParamsBySection`**
    パラメータ追加。section ごとに任意の追加 param を hashtable で渡せる
  - `lib/ui/backup_view.ps1`: printer DataGridView (checkbox + Select All /
    None / Refresh)。**仮想プリンタ (Microsoft Print to PDF / OneNote /
    XPS / Fax / RDP redirect) は既定 uncheck**、それ以外は check。
    Start 時に checked 名のリストを `SectionParams.printer.IncludePrinters`
    として渡す
  - `lib/ui/restore_view.ps1`: timestamp 選択時に
    `sections/printer/manifest.json` を読んで printer DataGridView に
    populate (manifest 駆動)。RDP redirect は plan 段階で除外、仮想は
    既定 uncheck。同じ idiom で per-printer 選別
  - `lib/manifest_aggregator.ps1`: aggregate manifest に `manifestPath`
    フィールド追加 (internal section 用、`sections/<name>/manifest.json`
    relative path)。`externalOutputDir` も残置で後方互換
  - **userdata section は引き続き wrapper のまま** (Phase 2.3 で内製化予定)
  - kernel 公開 API 影響なし、Min Kernel API = 2.0.0
  - 既存 modules への波及: **ゼロ** (modules/extended/printer_backup 並走)

### Fixed
- apps/fabriq_backuper v0.2.0 → v0.2.1 (Phase 2.1c hotfix):
  Backup 実行時に "引数が空のコレクションであるため、パラメーター 'Warnings'
  にバインドできません" エラーで manifest 書き込みが失敗する不具合を修正。
  原因: `New-AggregateManifest` の `Warnings` パラメータが
  `[Parameter(Mandatory = $true)][array]` 宣言で空配列 `@()` の binding を
  拒否していた (PowerShell の Mandatory+array+empty 仕様)。
  Fix: `Mandatory = $true` を外し、デフォルト値 `@()` を設定する形に変更。
  console 経路でも同じ潜在 bug があったが今まで未実行で顕在化していなかった。

### Changed
- apps/fabriq_backuper v0.1.0 → v0.2.0 (Phase 2.1 / GUI 化):
  console UI を WinForms GUI に置き換え (tonebender 風の Mode Select →
  Backup/Restore View → Progress View の 4 view 構造)。fabriq_operator の
  CentreCOM-inspired light theme を satellite-app 独立原則に従い自前移植
  (`lib/ui/theme.ps1`)、`lib/ui/main_form.ps1` が view 切替と shared
  state を管理。
  - `lib/ui/theme.ps1`: 色定数 / フォント / スタイルヘルパー
    (New-StyledButton, Set-GridStyle, New-StyledLabel 等) を自前定義
    (fabriq_operator/lib/theme.ps1 からの直接コピー + 名前空間維持)
  - `lib/ui/main_form.ps1`: 720x540 Form、ヘッダ (ホスト指示) + 切替可能
    Content Panel、`Switch-View` / `Update-HostHeader` / `Start-FabriqBackuperGui`
  - `lib/ui/mode_select_view.ps1`: hostlist combo + Backup/Restore/Quit ボタン。
    `$env:SELECTED_OLD_PCNAME` 既セット時は自動継承
  - `lib/ui/backup_view.ps1`: section チェックボックス + userdata エントリ
    プレビュー DataGridView (Phase 2.1 は read-only) + Start。Phase 2.2 で
    ephemeral checkbox + Add Folder/File 編集機能を追加予定
  - `lib/ui/restore_view.ps1`: timestamp dropdown + manifest 要約表示 +
    section チェックボックス + Start
  - `lib/ui/progress_view.ps1`: monospace log + Done ボタン (Phase 2.1 は
    synchronous 実行のため完了後表示、Phase 2.2 で Runspace 化予定)
  - `lib/engine.ps1`: UI-agnostic core 関数 `Invoke-BackuperBackupCore` /
    `Invoke-BackuperRestoreCore` を追加 (param 受取式、prompt なし)。
    Legacy console orchestrator `Invoke-BackuperEngine` は fallback として
    保持
  - `fabriq_backuper.ps1`: console menu loop を `Start-FabriqBackuperGui`
    呼び出しに切替
  - **既知の Phase 2.1 限界** (Phase 2.2/2.3 で解決予定):
    1. 過去時点 restore は wrapped module 側で「最新」に依存 (Phase 2.3
       sections 内製化で根本解決)
    2. UI が backup/restore 実行中に freeze (synchronous 実行、Phase 2.2
       Runspace 化で解決)
    3. CSV エントリの GUI 編集は未対応 (Phase 2.2 で追加)
  - kernel 公開 API 影響なし、Min Kernel API = 2.0.0

### Added
- apps/fabriq_backuper (新規 satellite app v0.1.0 / Phase 1 PoC):
  Backup/Restore 専業 satellite として `apps/fabriq_backuper/` を新設。
  FabriqIOS と同型の self-spawning subprocess + kernel dot-source パターンで
  独立 entry を持つ。Operator-facing は `Fabriq_BackUper.exe`（fabriq root、
  56 KB の C# launcher）一系統に絞り、FabriqApps ダイアログからは除外。
  - **Entry**: `apps/fabriq_backuper/fabriq_backuper.ps1`（self-spawning,
    kernel/common.ps1 dot-source, defensive log suppression）
  - **Engine**: `lib/engine.ps1` が section 群を orchestrate。
    hostlist 読み取り（`Import-ModuleCsv` 経由で ENC: 自動復号）→
    host selector → section selector → 各 section 実行 → 集約 manifest
  - **Hostlist 結合**: `kernel/csv/hostlist.csv` を read-only 消費、
    `Test-MasterPassphrase` でパスフレーズ検証、`$global:FabriqMasterPassphrase`
    セット後 `Import-ModuleCsv` が自動復号。`$env:SELECTED_OLD_PCNAME` が
    既セットなら継承（fabriq 親 session から）、なければ console picker
  - **Section 契約** (Phase 1 plug-in interface):
    `lib/sections/<name>/{backup,restore}.ps1` が PSCustomObject (Status /
    ElapsedMs / Summary / Warnings / ExternalOutputDir / ExternalManifestPath)
    を return。Phase 1 では既存 `modules/extended/printer_backup` /
    `modules/extended/userdata_backup` を **薄く wrap**（modules touched なし）
  - **Aggregate manifest** (`fabriq-backuper-snapshot` schemaVersion=1):
    `Backup/<OldPCname>/<yyyy_MM_dd_HHmmss>/manifest.json` に各 section 個別
    manifest への pointer + summary を集約。printer_backup / userdata_backup の
    parallel manifest 構造を上位に統合する形
  - **Console UI** (Phase 1): main menu / section selector / timestamp picker /
    confirm prompt。Phase 3 で WinForms 化予定
  - **既存 modules への波及**: ゼロ（並走運用。Phase 4 で削除予定）
  - kernel 公開 API §1〜§5 のみ依存、Min Kernel API = 2.0.0
- dev/launcher/Launcher_BackUper.cs + app_backuper.manifest + build_backuper.ps1:
  Fabriq_BackUper.exe を csc.exe で生成する launcher 一式
  （Launcher_IOS と同型、UAC requireAdministrator、anycpu .NET Framework 4.x）
- apps/fabriq_operator/lib/apps_dialog.ps1: exclusion list に
  `fabriq_backuper` を追加（FabriqIOS と同様、独自 EXE 起動経路に揃える）

### Added
- modules/extended/userdata_backup (新規モジュール v0.1.0):
  任意のファイル / ディレクトリの portable backup + restore を担う
  試作モジュール。printer_backup と同じ backup フォルダ規約
  （`backup/<OldPCname>/<yyyy_MM_dd_HHmmss>/`）・hostlist 駆動・
  manifest 中心設計を踏襲し、将来の **backup モジュール統合**を見据えて
  manifest を parallel な構造で設計（manifestType=`fabriq-userdata-backup`
  schemaVersion=1）。
  - **Backup (`userdata_backup.ps1`)**: `userdata_backup_list.csv` の各
    enabled 行を 1 entry として robocopy で `entries/<NN>/data/` に複製。
    Per-entry 設定: `SourcePath` (環境変数展開対応) / `Recurse` (再帰 ON/OFF) /
    `ExcludePattern` (`;` 区切り、末尾 `/` で `/XD`、それ以外は `/XF`) /
    `OnConflict` (restore 時挙動) / `IncludeAcl` (`/COPYALL` opt-in)。
    robocopy `/B` backup mode でロックファイルにも対応。Post-Apply
    Verification は manifest 妥当性 + 必須ファイル存在 + 各 entry の
    data/ フォルダ存在を検証。
  - **Restore (`userdata_restore.ps1`)**: manifest を契約として読み込み、
    robocopy で逆方向に復元。ソース解決は **hostlist 駆動**
    (`$env:SELECTED_OLD_PCNAME` → backup/<その名前>/ → 最新 timestamp、
    `userdata_backup_config.csv` の `SourcePcName` / `BackupTimestamp` で
    override 可)。Per-entry `OnConflict`: skip (既存温存) / overwrite /
    rename (既存を `.bak_yyyyMMdd_HHmmss` に退避)。printer_restore と
    異なり osArch / osVersion は hard fail せず情報記録のみ (ファイル系は
    arch 独立)。
  - **将来統合計画への配慮**: manifest 構造を printer_backup と意図的に
    parallel に保ち、`manifestType` と `items` 内のキーだけがモジュール
    固有。3rd backup モジュール出現時 or 明示的統合タスク時に
    `kernel/common.ps1` への共通化を検討する想定 (現時点は premature
    abstraction を避けて scaffold 同形コピーで進める)。
  - kernel 公開 API §1〜§5 への影響なし、Min Kernel API = 2.0.0。

### Changed
- modules/extended/printer_backup v0.4.2 → v0.5.0:
  restore の source backup 解決を **hostlist 駆動**化 (MINOR / 後方互換)。
  - Why: backup 側が hostlist OldPCname でフォルダを切る運用に揃ったため、
    restore も「選択中ホストの OldPCname → backup/<その名前>/」で
    自動マッチさせるのが kitting workflow と整合的
  - 新解決順位:
    1. CSV `SourcePcName` (明示 override、テスト/特殊ケース向け)
    2. `$env:SELECTED_OLD_PCNAME` (hostlist 選択中のホスト)
    3. どちらも空 → **エラーで abort**（"select a host or set CSV"）
  - 旧 v0.4.x の「scan all PCs and pick newest by collectedAt」fallback は
    廃止。どの PC の backup を復元したか不明な事故を防ぐ
  - Plan display と Show-Info で resolution source を明示
    （`PcName=hostlist OldPCname, Timestamp=latest manifest.collectedAt` 等）
  - 公開 API への追加依存: `$env:SELECTED_OLD_PCNAME` (KERNEL_API.md §3.1
    既存、Min Kernel API = 2.0.0 のまま)
  - 既存 CSV-explicit ワークフローは override 経路として完全互換

- modules/extended/printer_backup v0.4.1 → v0.4.2:
  backup 出力フォルダの `<PCName>` 解決順序を `$env:COMPUTERNAME` から
  **`$env:SELECTED_OLD_PCNAME`（hostlist の OldPCname）優先、未設定時は
  `$env:COMPUTERNAME` フォールバック** に変更。
  - Why: kitting workflow では OldPCname が顧客視点のホスト identity
    で、バックアップフォルダもこちらで識別する方が運用上自然
    （Windows 上の現行 COMPUTERNAME はリネーム前後で揺れる可能性あり）
  - Backup Plan 表示と `_restore_notes.txt` にも両方の名前
    （PCName as folder / actual COMPUTERNAME）を表示し追跡可能化
  - manifest schema 変更なし（`computerName` フィールドが OldPCname
    ベースに切り替わるのみ。schemaVersion=1 内の解釈変更）
  - 既存 backup（旧 COMPUTERNAME ベース）の restore は不変

### Fixed
- modules/extended/printer_backup v0.4.0 → v0.4.1:
  Color / Trays が反映されない問題に対する restore 書き込み順序の最適化
  (PATCH / 内部実装変更、公開 API 影響なし)。
  - **症状**: Hardware config restore + Spooler restart 後に Canon
    iR-ADV のような driver で `DeviceOption01` REG_BINARY が部分リセット、
    DEVMODE 復元値も driver 再初期化で上書きされる現象を実機テストで観測
  - **原因の仮説**: pass 1 で DevModePerUser + PrinterDriverData を書いて
    から Spooler restart すると、restart 時の driver 再初期化が我々の
    binary 値を validation → 部分的に再生成してしまう
  - **対応**: Phase 4 を 2 pass に分割。
    1. pass 1: Set-PrintConfiguration (PrintTicket + explicit fields) +
       Set-PrinterProperty のみ
    2. Spooler 再起動 (HW config or DEVMODE が存在する場合のみ、+ 2 秒
       stabilize)
    3. pass 2: PrinterDriverData (HKLM) + DevModePerUser (HKCU) を**最後**
       に書く
  - これにより我々の binary 値が driver 再初期化後の "最後の書き手"
    となり、上書きされにくくなる。なお Canon driver 私的 DEVMODE 拡張は
    driver version 依存のため、本変更でも一部 vendor 固有設定（色モード
    詳細・フィニッシャ等）の cross-version 復元は本質的に困難（Microsoft
    PrintBRM も同じ制約を抱える領域）

### Added
- modules/extended/printer_backup v0.3.1 → v0.4.0:
  実機テストで報告された 2 つの残課題に対応 (MINOR / 後方互換)。
  - **Color 設定が driver default に戻る問題**:
    PrintTicketXML round-trip だけでは一部ドライバ（特に企業向け
    カラー複合機）が `DM_COLOR` を無視するため、PrintTicket 適用後に
    `Set-PrintConfiguration -Color/-Collate/-DuplexingMode/-PaperSize/
    -PaperSource/-PrintQuality` を**個別パラメータ**で明示再適用する
    fallback パスを追加。各 field は個別 try/catch で driver 非対応時
    も他 field の適用を阻害しない
  - **Installable options（トレイ・フィニッシャ）の欠落問題**:
    Add-Printer 直後はドライバ最小ハードウェア構成（カセット 1 のみ等）に
    リセットされる。これは per-user DEVMODE ではなく **HKLM 側の
    `Printers\<name>\PrinterDriverData`** に保存される vendor 固有
    REG_BINARY blob 群が原因。バックアップ時に当該サブキー全 value を
    type 付き JSON でダンプ、復元時に書き戻し → `Restart-Service Spooler`
    で適用する経路を追加。risk としてドライババージョン依存のため
    `RestoreHardwareConfig` 列で opt-in 制御（既定 1）
  - manifest.items.printers[] に `hwConfigFile` フィールド追加
    (additive / schemaVersion=1 内の後方互換変更)
  - CSV 列 `RestoreHardwareConfig` 追加（既定 1）

### Fixed
- modules/extended/printer_backup v0.3.0 → v0.3.1:
  per-user DEVMODE の HKCU アクセスを `Resolve-HkcuRoot` 経由に修正
  (PATCH / 内部実装変更、公開 API 影響なし)。
  - 元の実装は `HKCU:\Printers\DevModePerUser` を直接参照していたが、
    UAC 昇格時（別管理者アカウント）や SYSTEM コンテキスト実行時に
    `HKCU:` が **ログオン中ユーザではなく昇格元アカウント / SYSTEM** を
    指してしまい、backup は誤ったユーザの blob を採取、restore も
    誤ったユーザに書き戻す問題があった
  - reg_hkcu_config / desktop_icon_backup と同じ idiom（共通関数
    `Resolve-HkcuRoot` で HKU\<LoggedOnUserSid> に切り替え）を採用。
    Redirect 発生時は実行時に対象 SID を Show-Info で通知

### Added
- modules/extended/printer_backup v0.3.0:
  per-user DEVMODE のバックアップ/復元 + virtual printer 自動スキップ
  対応 (MINOR / 後方互換)。
  - **per-user DEVMODE 対応**: `HKCU:\Printers\DevModePerUser\<name>` の
    REG_BINARY blob を base64 で `printsettings/<safe>.devmode.b64` に
    保存し、復元時にそのまま書き戻す。これまで `Set-PrintConfiguration
    -PrintTicketXml` のみ実装していたが、これは spooler 側の既定値
    更新であり、アプリの**印刷ダイアログが参照する per-user blob は
    更新されない**。実機テストで「印刷設定が引き継がれない」現象が
    確認されたためこちらを正規ルートに追加。
  - **virtual printer 自動スキップ**: `SkipVirtualPrinters` 列 (既定 1)
    新設。Microsoft Print To PDF / XPS Document Writer / OneNote /
    Fax / OpenXPS など inbox 級の仮想プリンタを driver/port 名パターンで
    検出し plan 段階で除外。Win11 でも標準で同等品が存在するため
    cross-PC restore で再作成する価値が低いケースに対応。
  - manifest.items.printers[] に `devModeFile` フィールド追加
    (additive、schemaVersion=1 内の後方互換変更)。古い manifest を
    新 restore で読んでも `devModeFile=null` で従来どおり動作。
- modules/extended/printer_backup (新規統合モジュール v0.2.0):
  このPCのプリンタ環境（プリンタ、ポート、ドライバ、印刷設定）の
  **バックアップ + 復元**を担う統合モジュール。1 モジュール内に
  backup / restore の 2 スクリプトが同居し、`printer_backup_config.csv`
  を共有制御契約として読む構成（`desktop_icon_config` の backup/restore
  パターンを踏襲）。
  - **Backup (`printer_backup.ps1`)**: `backup/<ComputerName>/<yyyy_MM_dd_HHmmss>/`
    に manifest.json (schemaVersion=1, `fabriq-printer-backup`) 中心の
    portable バックアップを生成。ドライバ payload は
    `pnputil /export-driver` で oemNN.inf 単位に export、DriverName →
    oemNN.inf 逆引きマップを manifest に内包。Post-Apply Verification
    はファイル存在・サイズ・JSON 妥当性・件数一致で実施。
  - **Restore (`printer_restore.ps1`)**: 同一モジュール内の `backup/`
    配下から manifest を読み込み、drivers (pnputil + Add-PrinterDriver) /
    ports (type-aware Add-PrinterPort) / printers (Add-Printer +
    Set-Printer) / print settings (Set-PrintConfiguration -PrintTicketXml)
    / default printer の順で復元。osArch 不一致は hard fail、osVersion
    不一致は `StrictOsVersion=0` 既定で warning 降格（Win10→Win11 amd64
    移行を許容）。RDP redirect printer（`Remote Desktop Easy Print` /
    `TS\d+` ポート）と Local/WSD/Bonjour ポートは自動 skip。
    `ReuseInboxDrivers=1` 既定で Microsoft 供給ドライバの payload
    再注入を回避し Windows 内蔵を再利用。`OnConflict=skip|replace` で
    既存プリンタ衝突挙動を制御。Post-Apply Verification は
    Get-Printer の存在/DriverName/PortName 一致を全件検証。
  - 共有 CSV 列: `Enabled` / `IncludeDriverBinaries` /
    `IncludePrintSettings` / `SourcePcName` / `BackupTimestamp` /
    `StrictOsVersion` / `ReuseInboxDrivers` / `OnConflict` /
    `RestoreDefaultPrinter` / `Description`（10 列、各スクリプトは
    自分が利用する列のみ参照、他列は無視）。
  - kernel 公開 API §1〜§5 への影響なし、Min Kernel API = 2.0.0。

### Changed
- apps/fabriq_operator/lib/execution_toolbar.ps1 + kernel/main.ps1:
  Execution Toolbar に **ホスト情報ライブ照合パネル** を追加し、見た目を
  旧 Status Monitor (3.4.0 で retire) に忠実再現 (予想 PATCH /
  3.4.0 → 3.4.1)。kernel 公開 API §1〜§5 への影響なし。
  - ビジュアル: ダークテーマ (#1E1E1E) + cyan accent (#00C8C8) +
    Consolas monospace、`Fabriq - Status Monitor` native title bar
    (FormBorderStyle = FixedSingle、600×700、右上配置)、TableLayoutPanel
    2 段 (`PC Info Comparison` 60% / `Surkitinisme` 40%)、StatusStrip
    最下部に `Gyotaq` (cyan) / `Skip` (orange) + 状態 + email。
  - PC Info Comparison: kernel が push する target ホスト情報 +
    toolbar runspace 内の `Get-NetIPAddress` / `Get-NetRoute` /
    `Get-DnsClientServerAddress` / `Get-Printer` を tiered polling
    (Hostname 1s / Network・DNS 3s / Printer 10s) し、ID / PC Name /
    [Ethernet] / [Wi-Fi] / [DNS] / [Printers] セクションで current vs
    target を比較表示 (`[OK]` 緑 / `[!!]` 赤 / `[--]` 赤)。ホストリストに
    設定値がないフィールドは行ごと省略 (driven by SELECTED_* env vars)。
  - Surkitinisme art panel: 旧 Status Monitor の typing + glitch +
    flash effect を完全移植。`kernel/json/art_pulse.txt` /
    `kernel/json/status.json` / `kernel/txt/art_sentences.txt` /
    `kernel/txt/silence.flag` の polling は同じ disk file 契約で継続
    (kernel 側の Write-ArtPulse 等は不変)。render 周期は 100ms (10fps、
    旧 40ms から保守的に緩和。in-process なので UI スレッド共有、
    typing/cursor blink は十分滑らか)。
  - `Update-ExecutionToolbar` (§6 内部実装) に `-TargetHostInfo
    <hashtable>` パラメータ追加。既存呼び出しは引数省略で従来動作維持。
  - `Set-SelectedHostEnvironment` (kernel/main.ps1) で
    `Update-ExecutionToolbar -TargetHostInfo (Get-FabriqHostInfoFromEnv)`
    を呼び、`SELECTED_*` env-var を構造化 hashtable として push。
    toolbar 未起動時は no-op (Get-Command guard)。
  - `Show-ExecutionToolbar` 末尾でも同じ self-push を実施。kernel が
    `Set-SelectedHostEnvironment` (fresh-start) や Restore-HostEnvironment
    (resume) で SELECTED_* env vars を populate **した後に** toolbar を
    起動する経路 (kernel/main.ps1 line 1448 / 1305 → 1535) を救済する
    ため必須 (これ無しでは toolbar が "Waiting for host selection..."
    から動かない)。
  - `Get-FabriqHostInfoFromEnv` (新、§6 内部): `SELECTED_*` env vars
    から TargetHostInfo hashtable を構築する DRY ヘルパー。Set-Selected
    HostEnvironment と Show-ExecutionToolbar の両方から呼ばれる。
  - PC Info 描画は change-detect cache (`$script:lastPcInfoText`) で
    内容変化なし tick の RichTextBox 書き換えをスキップ。`Set-Colorized
    Text` は SuspendLayout/ResumeLayout/Refresh の三点セットで bulk
    edit を 1 paint にまとめる。


## [3.4.0] - 2026-05-13

### Changed
- kernel/main.ps1 + kernel/common.ps1 + apps/fabriq_operator/lib/execution_toolbar.ps1:
  Status Monitor 廃止 + Execution Toolbar 新設 (MINOR / 3.3.1 → 3.4.0)。
  詳細は kernel/KERNEL_API.md §8 3.4.0 セクション参照。実装は 4 サブステージ
  (4a〜4d) で段階的に投入し、各ステージで Pester 157/157 pass + 実機 smoke
  で検証。
  - Stage 4a: kernel/common.ps1 `Invoke-SafeCommandAsync` の poll loop に
    `[Application]::DoEvents()` を 16ms 間隔で注入 (sub-sleep ループで
    pollMs を内側分割、Skip 検出応答性も改善)。try/catch でヘッドレス
    環境耐性確保。
  - Stage 4b: apps/fabriq_operator/fabriq_operator.ps1 の lib dot-source
    リストに execution_toolbar.ps1 を追加。
  - Stage 4c: apps/fabriq_operator/lib/execution_toolbar.ps1 新設
    (dedicated STA Runspace ベース、WinForms TopMost ツールバー、
    Skip / Gyotaq ボタン、ヘッダドラッグ可)。
    kernel/main.ps1 への lifecycle wiring (Show / Update Running /
    Update Idle / Hide before __RESTART__ x 4 / Hide before Refabriq)。
    kernel/common.ps1 :: `Exit-Fabriq` に Hide-ExecutionToolbar 追加
    (Get-Command guard 付き、headless 耐性)。
  - Stage 4d: kernel/main.ps1 の `Start-StatusMonitor` 呼び出しを
    comment-out。`status_monitor.ps1` ファイル本体と
    `Start-StatusMonitor` / `Stop-StatusMonitor` 関数は 3.4.x 系で
    残置 (緊急 rollback 用、3.5.0 で削除予定)。
- kernel/KERNEL_API.md §6: `Start-StatusMonitor` / `Stop-StatusMonitor` に
  Deprecated 注記、`Show/Hide/Update-ExecutionToolbar` / `Save-Screenshot`
  を内部実装として追記。
- kernel/KERNEL_API.md §8: 3.4.0 release notes セクション追加。
  動機: recent な Windows Update / Defender / ASR ヒューリスティックが
  hidden child PowerShell process spawn をブロックするケースが増え、
  Status Monitor の Skip / Gyotaq surface が一部端末で失われていた。
  in-process Toolbar への移管で Defender / ASR の影響を受けない構成へ。

### Added
- profiles/easy_template: `easyprofile.csv` の列定義に `Segment` を追加し、
  `easyprofile.ps1` で行ごとの Segment 値を実行直前に
  `$env:FABRIQ_SEGMENT` へ export、`finally` ブロックで clear するように
  変更（`kernel/main.ps1:441-465` の Linear path と同じ env-var contract）。
  これにより EasyProfile からも Segment-aware モジュール
  （`reg_hklm_config` / `app_config` / `acl_config` / `test_harness_config`
  等）を `_list.csv` の Segment フィルタ付きで呼び分け可能。
  実装メモ: profile 級 CSV を `Import-ModuleCsv` で読むと、CSV 自身が
  `Segment` 列の strict-match で絞られてしまう（`kernel/common.ps1:1063-
  1080` の挙動。`_list.csv` 用途には正しいが Profile では行ごとに違う
  Segment を意図するため不整合）。これを避けるため CSV ロードを
  `Import-CsvSafe` + `Test-CsvColumns` + 手動 Enabled フィルタの組み合わせ
  に切り替え（Linear path `Resolve-ProfileModules` が `Import-Csv` を
  直接呼ぶのと同じ路線）。Segment 列を持たない既存 CSV は後方互換で
  そのまま動作（`$entry.PSObject.Properties.Name -contains 'Segment'`
  ガード）。事前表示および実行バナーには Linear/Flex 慣習に合わせて
  `[seg:<value>]` ラベルを併記。公開 API 不変、kernel `KERNEL_VERSION`
  据え置き 3.3.1。検証: 既定 CSV（全 Enabled=0）の早期 exit / Segment=値
  と Segment=空の 2 行同時実行による env-var set/clear 動作を
  `test_harness_config` 経由で smoke 確認済み（Segment filter が指定行
  にのみ適用され、次の Segment 空行には漏れないことを確認）。

## [3.3.1] - 2026-05-12

### Fixed
- kernel/common.ps1 :: `Invoke-SafeCommandAsync`: child runspace の
  inject hashtable に `$global:AutoConfirmMode` を追加（PATCH /
  3.3.0 → 3.3.1）。
  **症状**: 3.3.0 で DefaultAsync 既定 ON 化以降、FlexProfile の `[Run This]`
  ボタン（RunSingle 経路）でモジュールを実行すると、モジュール内
  `Confirm-ModuleExecution` の Y/N プロンプト（例: hkcu_config の
  「Apply the above registry changes?」、network_profile_config の
  「Apply the above network category changes?」など）が auto-confirm
  されず Read-Host へ落ちる regression。
  **原因**: kernel 3.1.0 で導入された公開グローバル `$global:AutoConfirmMode`
  （KERNEL_API.md §2 で宣言済）が `Invoke-SafeCommandAsync` の inject
  リストに含まれておらず、child runspace では common.ps1 init 既定値
  `$false` のまま。3.2.5 以前は RunSingle が sync 経路だったため
  同一スコープで読めて無症状だったが、3.3.0 で全モジュールが async
  経路に切り替わったことで dormant bug が発現。
  **影響範囲**: `Confirm-ModuleExecution` を呼ぶ全モジュール（108 件
  ヒット）の FlexProfile `[Run This]` 経由実行。`[Run Batch]` /
  `[Run: Group]` / Linear `[Execute Profile]` は `AutoPilotMode` が
  inject 済みのため無影響。
  **修正**: inject hashtable に `AutoConfirmMode = $global:AutoConfirmMode`
  を 1 行追加。公開 API 仕様（KERNEL_API.md §2）の遵守。

## [3.3.0] - 2026-05-12

### Changed
- kernel/common.ps1 + kernel/json/async_config.json: `__ASYNC__` マーカー
  挙動の後方互換な拡張（MINOR / 3.2.5 → 3.3.0）。
  `async_config.json` に新フィールド `DefaultAsync` を追加し、shipped
  default を `true` に設定。profile 内のマーカー有無に関わらず全モジュール
  が監視付き Runspace（`Invoke-SafeCommandAsync`）経路で実行されるように
  なる。`__ASYNC__` マーカー自体は idempotent ON-only no-op として
  後方互換保持。kill switch `Enabled=false` は引き続き優先で全モジュール
  を同期経路に降格させる。`DefaultAsync` フィールド欠損時のフォールバック
  は `false`（旧 config 互換）。
  動機: マーカーを profile に書き忘れた場合でも Status Monitor の Skip
  ボタン / timeout 強制中断という安全網が常時利用可能になる。疲弊した
  キッティング作業者の認知負荷軽減を目的とした defensive default。
  `kernel/KERNEL_API.md` §4.2 / §8 を同コミット内で更新済み。
- kernel/common.ps1 :: `Get-FabriqAsyncConfig`: 返却 PSCustomObject に
  `DefaultAsync` プロパティ追加。fallback default は `$false`（config
  欠損／パース失敗時に silent な async 化を防ぐ安全側挙動）。
- kernel/common.ps1 :: `Resolve-ProfileModules`: `$asyncMode` 初期値を
  `$false` ハードコードから `Get-FabriqAsyncConfig` の `DefaultAsync`
  AND `Enabled` の組み合わせから算出するように変更。
- tests/kernel/Resolve-ProfileModules.tests.ps1: `DefaultAsync` 既定 ON
  挙動と kill switch 優先性を検証する 3 ケース追加。

### Security
- modules/standard/robocopy_config v1.0.0 → v1.0.1 (PATCH):
  UNC 認証パスワード（AuthPass）を `net use` のコマンドライン引数経由
  から **stdin パイプ経由** に変更（A3 / T1-B robocopy）。閉じられる
  leak vector:
    - **`Win32_Process.CommandLine`**: net.exe lifetime 中の live
      snapshot。同 logon session の他プロセス（AV / EDR / sysmon /
      `Get-CimInstance Win32_Process` 経由）から password 文字列を
      取得可能だった。本変更で net.exe のコマンドライン引数から
      AuthPass が消えるため遮断
    - **Windows Security Log Event ID 4688**: site で
      `Audit Process Creation` + `IncludeCommandLine` が有効な場合
      （B2G の標準 audit 設定）、永続的にイベントログ記録 → SIEM 転送
      先まで到達する経路。本変更で 4688 にも password が記録されない
    - **PowerShell Module Logging**: site で有効化された場合、native
      command の引数も間接的に記録される実装。本変更で対象外
  実装詳細: L162 の `& net use $share "$pass" /user:U` を
  `"$pass" | & net use $share /user:U` に変更。net.exe は `/user:` 指定 +
  password 引数なしで prompt mode に入り、PowerShell の native command
  pipe からの 1 行を password として読む（標準 net.exe 挙動、Windows
  10/11 で安定）。SMB session 確立後 robocopy は OS の SMB credential
  cache 経由で UNC パスへ透過アクセス。cleanup (`& net use $share /delete
  /y`) は password 不要のため変更なし。
  検討済却下案:
    - PSDrive `-Persist` 化: drive letter mapping を新規導入する副作用
      が現状仕様（drive letter 不使用）と乖離するため見送り
    - `WNetAddConnection2W` P/Invoke: 最も architectural だが Add-Type
      C# block の複雑性大、stdin pipe で同等のセキュリティ効果が得られる
      ため不採用
  Guide.txt の UNC Authentication 節と L107「パスワードはコンソール/
  ログに一切出力されません」記載を、実装と整合する正確な表現に書き換え
  （PS Transcript / Win32_Process.CommandLine / 4688 / Module Logging
  の各経路について明示）。stdin pipe 化以前は L107 記載は
  Win32_Process.CommandLine 経由で実際には漏洩していた虚偽記載で、
  本変更で記載が事実と整合。
  公開 API 不変、`REQUIRES_KERNEL` 据え置き 2.0.0、CSV スキーマ /
  ModuleResult 契約 / 動作フロー operator 視点いずれも不変
- modules/standard/windows_license_config v1.0.0 → v1.0.1 (PATCH):
  Windows プロダクトキーの transcript 漏洩を抑止（A3 / T1-A、3 箇所）。
  共通 redact-map 経路（`Invoke-TelemetryRedact`）はキー値そのものを
  redact map に持たないため適用不能で、表示時マスクが正解。
    - L59 CSV 読み込み後の `Write-Host "  Key: $productKey"` を
      `Get-MaskedKey` 経由に変更。末尾 5 文字のみ可視化（dash 維持）、
      他 24 文字を `*` に置換（`*****-*****-*****-*****-XXXXX`）
    - L90 形式不正時の `Show-Error "Invalid key format: $productKey"`
      から生キー値を除去、形式テンプレ（`XXXXX-XXXXX-XXXXX-XXXXX-XXXXX`）
      のみ表示
    - L118 確認ダイアログ前の `Write-Host "New Key: $productKey ..."`
      を `Get-MaskedKey` 経由に変更
    - ローカルヘルパ `Get-MaskedKey` を script 先頭に追加
      （autologon_config L87-91 のマスク手法と同精神。`common.ps1` の
      `Invoke-TelemetryRedact` は redact-map 型で要件不一致のため独自）
    - 公開 API 不変、`REQUIRES_KERNEL` 据え置き 2.0.0
- modules/standard/office_license_config v1.0.0 → v1.0.1 (PATCH):
  Office プロダクトキーの transcript 漏洩を抑止（A3 / T1-A、2 箇所）。
    - L118 事前一覧表示の `Write-Host "    Key:  $($item.ProductKey)"`
      を `Get-MaskedKey` 経由に変更（windows_license と同マスク仕様）
    - L177 形式不正時の `Show-Skip "Invalid key format: $($item.ProductKey)"`
      から生キー値を除去、形式テンプレのみ表示
    - ローカルヘルパ `Get-MaskedKey` を script 先頭に追加（windows_license
      と同実装）
    - 公開 API 不変、`REQUIRES_KERNEL` 据え置き 2.0.0
- modules/standard/office_license_config/Guide.txt: Security Note 節を新設。
  `office_license_install.ps1` の `cscript OSPP.vbs /inpkey:KEY` が
  Win32_Process.CommandLine / 4688 audit / Module Logging に ProductKey を
  露出させる構造的制約を明記。Microsoft プラットフォーム制約 (OSPP.vbs
  positional 引数のみ、C2R では `OfficeSoftwareProtectionService` WMI
  provider 削除済) で fabriq 側に解がないため accept & document。
  B2G 厳格監査環境向けに Office Customization Tool / KMS-ADBA / 監査
  一時無効化等の代替運用を提示。`project_crypto_security_review.md`
  メモリの A3 T1-B office セクションへの参照を追加
- A3 (transcript 漏洩点検) close-out 整理:
    - **A3 T1-A** (license keys masking, windows / office): ✅ 完了
      (本コミット `[Unreleased]` 参照、commit 5500cc1)
    - **A3 T1-B robocopy** (`net use` AuthPass stdin pipe 化): ✅ 完了
      (commit 2a52eee)
    - **A3 T1-B office cscript** (`cscript /inpkey:KEY` 引数経由): ⚠️
      Microsoft プラットフォーム構造的制約で fabriq 側 unfixable、
      accept & document (Guide.txt Security Note 参照)。Microsoft の
      platform 改善通知があれば再評価
    - **A3 T2** (`Read-Host` manual 入力 echo, `windows_license_install.ps1:78`):
      ⏸ defer。SecureString 化は可能だが 25 文字 product key を
      asterisks 入力する UX 劣化。発火条件 (license_key.csv 不在 or
      Enabled キーゼロ) は fabriq 設計上の例外パスで real pain 低
    - **A3 T3** (catch エラーメッセージ経由漏洩, `Show-Error "...: $_"`):
      ⏸ defer。Add-Computer / Import-Certificate / netsh 等の
      Microsoft 由来 cmdlet error は password 非含有が empirical 慣例、
      理論上のみ。各エラーパスを実機 trigger して検証する運用工数の
      問題で、real pain surface 待ち
  A3 の core security gain は T1-A + T1-B robocopy で達成済。残り
  T1-B office / T2 / T3 は ROI 低 or 構造的制約のため defer。次の
  natural step は A4 (resume_state stale 検出設計議論)、A5 (Studio
  リリース同調)、B 群 (B2G trigger 待ち)。詳細は `project_crypto_security_review.md`
- commands/diag_crypto.ps1: 診断出力からの機密情報漏洩を 2 箇所削減
  （crypto/security review メモ A1 + A2、`project_crypto_security_review.md`）。
  本変更は出力整形のみで、診断機能（passphrase SET 判定、CSV ENC: 値スキャン、
  Unprotect-FabriqValue 経由の復号成否確認）は不変。
    - **A1** L16: `FabriqMasterPassphrase: SET (length=$($pp.Length))` から
      `(length=...)` サフィックスを削除。マスターパスフレーズ長は brute-force
      探索空間を絞る情報のため、PowerShell Transcript に残るのを避ける。
      NOT SET 判定行（L14）は不変
    - **A2** L52: ENC: 値の先頭 30 文字プレビュー出力を削除。fixed salt /
      決定論的 IV と組み合わさると暗号文ヘッダ部の同一性が攻撃材料に
      なり得るため。診断価値（どの列が失敗したか）保持のため列名
      （`Column '$($prop.Name)':`）は出力継続。直後の Decrypt OK / FAILED
      ライン（L57 / L60）は不変
- (framing correction) 前 commit 5500cc1 の A1+A2+A3-T1-A entries で
  「PS Transcript に password が記録される」と記述したが、これは部分的
  に不正確だった。正確な leak vector の整理:
    - A1+A2 (`commands/diag_crypto.ps1`) と A3-T1-A (license modules) の
      `Write-Host` / `Show-*` 経由は **Console output 経由で展開後の値
      が PS Transcript に記録される** 経路（PowerShell Transcript の
      output capture 機能による）。実際の漏洩経路で、修正は妥当
    - 一方 A3-T1-B (今回 robocopy) は PS Transcript ではなく
      Win32_Process.CommandLine と 4688 audit log が leak vector で、
      PS Transcript には source code 行が literal で記録されるのみ
      （変数参照 `$($item.AuthPass)` のまま、展開後の値は出ない）
    - 修正は両方とも妥当かつ価値あり。framing 上「PS Transcript への
      漏洩」と一括りで扱った前 commit のメッセージを精度訂正する記録
- 公開 API 不変（`KERNEL_API.md` §1〜§5 touched せず）。kernel/common.ps1
  も touched せず、Unprotect-FabriqValue / Import-ModuleCsv の挙動・
  シグネチャ完全一致

## [3.2.5] - 2026-05-10

### Added
- tests/: kernel ユニットテスト基盤（Pester v5+）の Phase 0 + Phase 1 着手。
  公開 API は不変、production code 1 行も touched せず、純粋に追加のみ。
    - `tests/_helpers/test_state.ps1`: `Get-FabriqRepoRoot` パス解決ヘルパ
      （Phase 2 で `Set-FabriqTestState` 等の script-scope 設定 helper を
      追加予定）
    - `tests/_helpers/test_csv.ps1`: `New-TestProfileCsv` /
      `Remove-TestProfileCsv` / `New-MockModule` の 3 ヘルパ。一時 Profile
      CSV は `Resolve-ProfileModules` の `Import-Csv -Encoding Default`
      に合わせ ASCII で書き出し、JP locale CP932 環境の BOM 誤読を回避
    - `tests/kernel/Resolve-ProfileModules.tests.ps1`: 6 Context / 14
      ケース。CHANGELOG 上の過去 regression（kernel 3.0.0 / 3.1.3 / 3.1.7
      / 3.2.0 / 2.1.0）を将来検出可能に。AutoPilot Enabled=0 ガード /
      WaitSec=N パース / `__ASYNC__` kill switch（`Get-FabriqAsyncConfig`
      mock 経由）/ Group 列の trim・欠損 fallback / Order int 紐付け
      + 昇順ソート / Sibling-row Segment 分離（PSObject.Copy 経由の
      source 不変性検証）/ `__RESTART__` `_IsRestart` flag /
      `__AUTO_to_<User>__` 展開 / 退役マーカー graceful degradation を
      pin。kernel touch ゼロ
    - `tests/kernel/New-BatchResult.tests.ps1`: 4 Context / 18 ケース。
      Status 自動判定 5x3 マトリクス全分岐 (Success only / Skip only /
      Fail only / Success+Skip / Success+Fail / Skip+Fail / 全部混在 /
      All-zero default branch) + Verified pass-through ($true / $false /
      $null + Partial と組み合わせ) + Message format ("Success: N, Skip:
      M, Fail: K" + MessageSuffix のスペース連結) + ModuleResult shape
      contract (`_IsModuleResult=$true`, `Timestamp` is DateTime,
      `Details` defaults to empty array)
    - `tests/kernel/Import-ModuleCsv.tests.ps1`: 4 Context / 14 ケース。
      Segment 厳密マッチ 5 ケース (列欠損 = フィルタ無効 / 空 vs 空 = 一致
      / 値 vs 同値 = 一致 / 値 vs 別値 = 不一致 / 両側 trim) + Segment
      whitespace-only 正規化 + `-FilterEnabled` Enabled=1 抽出 + 未指定時
      全件返却 + `-RequiredColumns` 必要列存在/欠落分岐 + caller-observable
      boundaries 4 ケース (filter eliminates all = `$null`、Segment filter
      eliminates all = `$null`、file 不存在 = `$null`、header-only 空ファ
      イル = `$null`)。最後の 4 ケースは「`Import-ModuleCsv` が内部的に
      `@()` を返すパスは PowerShell の scalar-unwrap で呼び出し側では
      `$null` に潰れる」という現行挙動を pin。これにより標準モジュール
      テンプレートの `if ($items.Count -eq 0)` 分岐が実質 dead code であ
      ることが明文化された (将来の kernel 改修で `,@()` 化する場合は本
      テストの reframe が必要、回帰検出のシグナル)
    - `tests/_helpers/test_csv.ps1`: `[AllowEmptyCollection()]` 化 +
      `-Rows` 既定値 `@()` で header-only fixture を許可
      (Import-ModuleCsv 空ファイル分岐のテストに必要)
    - `tests/_helpers/test_state.ps1` 拡張: `Set-FabriqTestState`
      ヘルパ追加 (`$script:ResumeStatePath` / `$script:SessionID` /
      `$script:HistoryPath` / `$script:StatusFilePath` を tests から
      override 可能に)。production code は不変、main.ps1 経由の
      Initialize-Session を経由しないテストでも production 既定の
      相対パス (CWD 根拠) で実状態を上書きしないよう隔離
    - `tests/kernel/ResumeState.tests.ps1` (Phase 2): 4 Context /
      15 ケース。`Save-ResumeState` / `Load-ResumeState` の on-disk
      JSON 形式契約と __RESTART__ 越え round-trip を pin。
        - **Linear (v1) 出力 4 ケース**: `schemaVersion` /
          `ExecutionMode` / `SelectedOrders` / `ModuleStates` 4 fields
          が **全て不在** であることを検証 (pre-FlexProfile v1 file との
          byte-compat) / 核心 fields (ProfilePath, ProfileName,
          ResumeAfterOrder, SessionID, AutoPilot 系, EvidenceBasePath)
          シリアライズ / CompletedModules を Order/MenuName/Status
          triple として記録 / ProfileStartTime は ISO 8601 "o" 形式
        - **Flex (v2) 出力 4 ケース** (kernel 3.1.0 導入): `-ExecutionMode
          Flex` で schemaVersion=2 + ExecutionMode='Flex' を emit /
          SelectedOrders 配列シリアライズ / ModuleStates hashtable を
          JSON object 化 (`'10' = @{Status='Success'; Verified=$true}`
          形式の round-trip) / v1 核心 fields も同時保持
        - **Round-trip 4 ケース**: v1 形式の Save → Load 完全回復 /
          v2 形式の Save → Load (schemaVersion / SelectedOrders /
          ModuleStates 全保持) / HostEnvironment スナップショットの
          値保存 (SELECTED_NEW_PCNAME を実 env で設定 → save → load
          → 復元値一致、テスト後に env 復元) / SELECTED_PRINTER_<N>_*
          (10 slots × 3 suffixes = 30 keys) の HostEnvironment 構造
          保証
        - **Load 境界 3 ケース**: ファイル不在で `$null` 返却 /
          壊れた JSON で `$null` 返却 (try/catch 経路) / pre-FlexProfile
          v1 ファイル (schemaVersion 不在) を error 無く読める
          (kernel 3.1.0 後方互換契約)
        - `Mock Write-KernelTelemetryEvent {}` で telemetry 副次副作用
          を抑止。`$global:AutoPilotMode` / `WaitSec` /
          `FabriqMasterPassphrase` / `FabriqEvidenceBasePath` を BeforeEach
          で初期化、tmp resume_state ファイルは BeforeEach で生成
          AfterEach で削除
    - `tests/kernel/New-ModuleResult.tests.ps1` (Phase 3): 5 Context /
      19 ケース。Phase 1b で `New-BatchResult` の wrapper をテスト済の
      foundation 契約 (`KERNEL_API.md` §1.3 / §5) を直接 pin。
        - **Status ValidateSet 6 ケース**: 5 つの正規 status (Success /
          Error / Cancelled / Skipped / Partial) を `-ForEach` で受理 +
          不正値での parameter-binding throw
        - **Defaults 3 ケース**: Message 既定 `''` / Details 既定 `@()`
          (`[System.Object[]]` 型) / Verified 既定 `$null` (`-eq $null`
          の identity 含む)
        - **Shape contract 3 ケース**: `_IsModuleResult=$true` /
          Timestamp が `[datetime]` / property 6 件ちょうど
          (`_IsModuleResult, Status, Message, Details, Verified,
          Timestamp`、それ以上もそれ以下もない契約)
        - **Verified Nullable[bool] pass-through 3 ケース**: $true /
          $false (Success Status と組み合わせ) / 明示的 $null
          (sysprep 等の verify 不能ケース)
        - **Details pass-through 2 ケース**: PSCustomObject 配列の
          verbatim 保存 / string 配列の保存
        - **`$global:_LastModuleResult` side-effect 2 ケース**:
          返却値と global の reference identity 一致 / 後続呼び出しでの
          上書き (FlexProfile AutoConfirmMode が pipeline 取りこぼし
          時に頼る fallback の存在を pin)
    - `tests/kernel/Confirm-Execution.tests.ps1` (Phase 3): 3 Describe
      / 14 ケース。AutoPilot (kernel 2.x 系) と AutoConfirmMode (kernel
      3.1.5 で導入、FlexProfile 単発 [Run] 用) の二段短絡契約
      (`KERNEL_API.md` §1.4 / §2) を pin。回帰のシグネチャは
      "AutoPilot 中に Y/N ダイアログが顔を出す" "Flex 単発 [Run] で
      Press-Enter が止まる" の 2 系統で、いずれも静的解析では検出
      不可能なため Read-Host モックで明示固定。
        - **Confirm-Execution AutoPilot 短絡 1 ケース** + **AutoConfirm
          短絡 2 ケース** (片側のみ true / 両 true): `Mock Read-Host
          { throw }` で「呼ばれていないこと」を意図明示し、`Should
          -Invoke -Times 0 -Exactly` で固定
        - **Confirm-Execution 対話 5 ケース**: Y / y / N / n の case
          insensitivity + invalid → '' → Y の loop 復帰 (Read-Host が
          3 回呼ばれること、最終 return が `$true` であることを同時
          検証)
        - **Wait-KeyPress 3 ケース**: AutoPilot=true で Read-Host 呼ば
          れず / AutoConfirm=true でも同じ / 両方 false で Read-Host
          が 1 回だけ
        - **Confirm-ModuleExecution 3 ケース**: AutoPilot 中は `$null`
          (proceed signal) / Y で `$null` / N で `Cancelled` の
          ModuleResult (Status / Message='User canceled' / `_IsModuleResult`
          marker) を返却
    - `tests/kernel/Set-SelectedHostEnvironment.tests.ps1` (Phase 4):
      4 Context / 16 ケース。Profile 実行の背骨である hostlist 行 →
      `SELECTED_*` env vars 47 個 (3 identity + 3 ethernet + 3 wifi +
      4 DNS + 1 PIN + 30 printer slots) のマッピング契約
      (`KERNEL_API.md` §3.1) と ENC: 復号 routing 契約 (§1.5) を pin。
      kernel/main.ps1 は top-level 起動 side effect (sleep suppression
      / GUI load / `exit 1` if no GUI) を持つため通常 dot-source 不可
      なので、新規 helper `Get-FabriqMainFunctionScriptBlock`
      (`tests/_helpers/test_state.ps1`) で
      `System.Management.Automation.Language.Parser::ParseFile` 経由
      に AST から `FunctionDefinitionAst` を抜き出し scriptblock 化、
      テスト側で `. $sb` して startup 副次副作用を持ち込まずに関数
      本体だけを inject する pattern を新規導入。
        - **Plain identity / network env mapping 5 ケース**:
          identity trio (AdminID → SELECTED_KANRI_NO + OldPCName +
          NewPCName) / Ethernet trio / Wifi trio / DNS 4 slots /
          Pin → SELECTED_PIN。CSV 列名 → env var 名の rename / swap
          regression をピンポイントで検出
        - **Printer slot enumeration 4 ケース**: slot 1 trio / slot 10
          trio (`for ($i = 1; $i -le 10; ...)` の off-by-one guard、
          `-lt 10` への退化が surface する) / 全 30 keys (1..10 ×
          NAME/DRIVER/PORT、cross-slot や cross-suffix の wiring エラー
          を sentinel 値経由で検出) / 欠損 slot 入力での no-throw
          (`Set-Item -Value $null -ErrorAction SilentlyContinue` の
          $null bind 黙殺で slot carryover 挙動が未仕様であることを
          コメントで明文化)
        - **Empty / null value handling 2 ケース**: 空文字列 input は
          decryption に進まず empty env (Mock Unprotect-FabriqValue
          throw で短絡を assert) / 列欠損 PSCustomObject input は
          BeNullOrEmpty で吸収 (PS 5.1 は `$env:X = $null` で unset
          / read-back $null、PS Core は '' に coerce する処理系差を
          test 側で許容)
        - **ENC: decryption routing 5 ケース** (Mock Unprotect-FabriqValue
          で algorithm 切り離し、本体は `Unprotect-FabriqValue.tests.ps1`
          で別途 pin 予定): plain pass-through (passphrase 設定済でも
          ENC: prefix 無しなら decrypt しない) / passphrase 未設定時の
          ENC: pass-through (anti-leak: パスフレーズ無いのに silent
          decrypt は禁) / passphrase 空白のみ時も pass-through
          (`IsNullOrWhiteSpace` guard) / 正規 path での invocation
          (passed-through passphrase の identity 確認 + 復号結果の env 反映)
          / 復号 throw 時の graceful fallback (raw ENC: 値が env に
          残り、catch 経路で Show-Warning が発火)
- dev/run_tests.ps1: Pester v5+ runner。`tests/` と
  `apps/fabriq_ios/tests/` を一括実行。Pester v5 未インストール環境で
  は明示エラー + `Install-Module` ヒント表示で exit 1（v3.4.0 の
  Windows 同梱版では v5 構文の `Should -Be` / `BeforeAll` が動かない
  ため、`-SkipPublisherCheck` 付きインストールが必須）
- README.md: `## テスト` 節を新設（前提 Pester v5+、実行コマンド、
  ディレクトリ構成）
- dev/framework_overlay_rules.json: `bundles.kernel.includePaths` に
  `tests/` を追加。Studio 経由の overlay で kernel bundle と一緒に
  tests/ も配信される（schema 不変、外部 tool 側コード改修不要 —
  JSON 動的読込みのため）
- kernel/KERNEL_API.md §9.2: kernel bundle 構成行に `tests/` を追記
  （overlay rules JSON の真実源と同期）
- CLAUDE.md ルール E（事前宣言）/ ルール F（実装サマリ）テンプレに
  「テスト影響」「テスト実行結果」項目を追加。kernel または
  modules/** を touched する作業では、関連テストの宣言・実行・
  結果報告を必須化

### Fixed
- `apps/fabriq_ios/tests/completer.tests.ps1`: Phase 8 fork (commit
  4ad817d) で hostlist / workerlist 結合を切った際に同期漏れしていた
  stale テスト 2 件を Phase 8 契約の negative assertion に書き換え。
    - `completes hostname candidates from hostlist` → `does not suggest
      hostlist entries after hostname verb (Phase 8 contract)`: `host `
      補完が NEW-PC-01 等の hostlist 項目を **含まない** ことと候補が
      空であることを pin
    - `completes ip address candidates with from-hostlist literal` →
      `does not surface from-hostlist literal after ip address (Phase 8
      contract)`: 廃止された `from-hostlist` literal が **再浮上しない**
      ことを pin
  Phase 8 で `Get-DynamicCompletion` の `hostname` / `ip.address`
  source case を削除した時点でこれらは事実上 dead test だったが、
  期待値が古いまま残って 2 件 fail を継続していた。Get-FabriqIosCompletion
  本体は改修なし、製品挙動は不変。Phase 1 で `__SHUTDOWN__` 退役
  マーカーを `[+] collects retired __SHUTDOWN__ marker as InvalidPath
  (graceful degradation, kernel 3.0.0)` として pin しているのと
  同じパターン。
- `kernel/KERNEL_API.md` L3 `**Current Kernel Version**` ヘッダの drift
  解消（3.2.2 → 3.2.4）。3.2.3 / 3.2.4 の 2 連続 PATCH 昇格時に sync 漏れ
  していたものを retroactive 修正。
- `README.md` モジュール数表記と一覧の整合化。実態と乖離していた箇所を
  一括補正:
    - L15 概要: 「70 種類超」→「76 種類」
    - L30 機能表: 「Standard 59 種、Extended 14 種、計 74 種以上」→
      「Standard 60 種、Extended 16 種、計 76 種」
    - L65 ディレクトリツリー: 「拡張モジュール群（14）」→「（16）」
    - L200 Standard モジュール一覧見出し: 「（59）」→「（60）」
    - L213 Standard System カテゴリに `windows_feature_config` を追記
      （v3.2.3 で新規追加されていたが README 反映漏れ）
    - L221 Extended モジュール一覧見出し: 「（14）」→「（16）」
    - L228 Extended System カテゴリに `server_feature_config` を追記
      （直近新規追加分）
    - L230 Extended ManualWorks カテゴリに `pianist` を追記（v1.6.0 で
      extended モジュール統合済だったが README 反映漏れ）
  bloatware_export 削除に伴う README sync は本エントリに統合。

### Changed
- CLAUDE.md ルール J step 3 の sync list に `kernel/KERNEL_API.md` L3 を
  追加（従来 3 箇所 → 4 箇所）。`KERNEL_API.md` L3 drift 観察を受けた
  恒久対策。`dev/check_version.ps1` も同 L3 ヘッダの drift 検出を追加し、
  リリース時の見落としを構造的に防止。
- modules/standard/{firewall_rule_config, firewall_rule_make_config,
  temp_ipaddress_config}: VERSION 0.1.0 → 1.0.0。2026-04-23 の baseline
  seed (`dev/seed_module_versions.ps1`) は idempotent で既存値保持の
  挙動だったため、上記 3 件は当時すでに 0.1.0 が打刻されていたことに
  より 1.0.0 baseline へ昇格漏れしていた。実装は production 安定運用
  実績ありで、CLAUDE.md ルール H 定義（`0.1.0` = 「開発中・未リリース」
  の目印 / `1.0.0` = baseline）に整合させる訂正。スクリプト本体は
  touched せず VERSION ファイル 1 行のみの変更。
  windows_feature_config / extended/server_feature_config は直近新規
  追加分で開発中扱いを継続するため `0.1.0` 据え置き。
- apps/bloatware_exporter: CSV スキーマを bloatware_remove v1.0.0 の
  5 列形式 (`Enabled, DisplayName, MatchPattern, Description, Segment`)
  に揃える。旧 12 列形式 (Publisher / DisplayVersion / Architecture /
  WindowsInstaller / QuietUninstallString / UninstallString / NoRemove /
  SystemComponent / InstallDate / RegistryKey) は bloatware_remove の
  動的レジストリルックアップ方式 (実行時に HKLM Uninstall ハイブから
  UninstallString 等を取得) 採用以降不要だったが、exporter Save が
  新形式 `bloatware_list.csv` を旧 12 列で全件上書きして破壊する
  unsafe な状態が放置されていたため整合化。`Add to CSV >>` 押下時に
  MatchPattern を `<DisplayName>*` で seed し wildcard 一括削除を
  デフォルト挙動に。Scan grid (上段 7 列スナップショット) は
  Publisher / NoRemove / SystemComponent の警告視認のため維持。
  load → append-with-dedup → 全件 save の操作モデルは不変

### Removed
- modules/standard/bloatware_export: 廃止。役割を
  apps/bloatware_exporter に統合 (機能重複)。profile 参照は皆無
  (3.2.4 までの全 profile で未使用、Order=99 / Enabled=0 の
  デフォルト無効モジュールだった) のため互換性影響なし。
  `apps/fabriq_ios/data/module_categories.json` の settings カテゴリ
  からも該当エントリを除去。README.md 側の Applications カテゴリ表記
  ・モジュール数の同期は下記 Fixed エントリで一括修正

## [3.2.4] - 2026-05-10

### Added
- kernel/common.ps1 + kernel/main.ps1 (PATCH): Verbose stream capture
  channel (`cmdlet.verbose` イベント) — **標準配備、デフォルト ON**。
  `kernel/json/verbose_capture.flag` を git tracked で同梱、起動時に
  presence をチェックして verbose capture を活性化。`Invoke-SafeCommand`
  がモジュール実行を `$VerbosePreference='Continue'` +
  `$PSDefaultParameterValues['*:Verbose']=$true` + `4>&1` redirect で
  wrap し、cmdlet の verbose ストリームを `cmdlet.verbose` 構造化
  イベントに変換してモジュール envelope に append。出力は local-only
  （log_uploader が `logs/telemetry/` を除外、顧客 PC 外へ流出しない）。
  顧客がオプトアウトしたい場合は flag 削除で無効化（escape hatch）。
    - 新規関数: `Enable-FabriqVerboseCapture` /
      `Disable-FabriqVerboseCapture`（いずれも内部実装、KERNEL_API.md §6
      範囲、PATCH 可）
    - 内部実装変更: `Invoke-SafeCommand` の `& $ScriptBlock` 呼び出しを
      flag 有効時のみ `4>&1 | ForEach-Object` でストリーム redirect 化。
      `VerboseRecord` 型の record だけフィルタして telemetry 行き、その他
      の output（ModuleResult 含む）は pass through。`$VerbosePreference`
      は finally で復元
    - 公開 API 不変: シグネチャ・戻り値・コンソール出力（Show-* の
      Write-Host 経路は 4>&1 の影響を受けない Information ストリーム）
      は不変
    - 取得対象: `Set-ItemProperty`, `Rename-Computer`, `Set-NetFirewallProfile`,
      `New-LocalUser` 等の組み込み cmdlet が標準で発行する "Performing
      the operation..." verbose 行。ユーザー定義関数は `Write-Verbose`
      呼び出しがある場合のみ捕捉、外部プロセス（winget / robocopy / dism）
      は対象外
    - redact: 既存 `New-TelemetryRedactMap` を再利用。verbose の `msg`
      フィールドが redact map 通過
    - **process restart 不要**（先行検討した Module Logging E1 trial は
      registry を mid-session に書き換えても既存ロード済みモジュールに
      反映されない致命的制約があり未採用 / 撤退。本機能は
      `$VerbosePreference` のランタイム評価により即時有効化される）
    - Phase 1 は Invoke-SafeCommand 同期パスのみ。`Invoke-SafeCommandAsync`
      の child runspace 内 redirect は Phase 2 で扱う
    - dev/TELEMETRY_INTERNAL.md §6.7 に schema・coverage・trade-off を
      明文化
- kernel/json/verbose_capture.flag (新規): 標準配備で verbose capture を
  活性化するためのフラグファイル（git tracked）。fabriq 配布物に常時
  含まれる。削除が opt-out の唯一の方法
- .gitignore: 旧 `/kernel/json/verbose_capture.flag` 除外エントリを撤去
  （上記方針変更により git tracked へ移行）

- kernel/common.ps1 + kernel/main.ps1 (PATCH 予定): Telemetry Layer の
  カバレッジ拡張（v3.2.3 で導入された AI 開発コーパス機構の機能追加。
  公開 API §1〜§5 不変、KERNEL_API.md 不変、`dev/TELEMETRY_INTERNAL.md`
  schemaVersion=1 内での後方互換追加）。
    - **(A) `csv.load` イベント追加**: `Import-ModuleCsv` の正常 return
      時に `{fileName, path, totalRows, returnedRows, filterEnabled,
      segment, columns}` を発行。CSV 値そのものは含まない構造メタのみ。
      AI が「reg_hklm_config が KeyPath=... の場合に失敗しがち」のような
      decision-trace パターンを追跡可能に
    - **(B) Profile 実行コンテキストの envelope.start 追加フィールド**:
      `Invoke-BatchExecution` (main.ps1) が `$global:_FabriqCurrentProfileContext`
      を per-module で立て、`Start-ModuleTelemetry` (common.ps1) が読み取って
      envelope.start に `profileName`, `profileOrder`, `executionMode`
      (Linear/Flex), `prevModuleName`, `prevModuleStatus` を追加。
      cross-module 依存検出（「IP 設定が Skipped の後で domain_join が
      失敗する」パターン）が AI から見えるように
    - **(C) `_meta.json` に host info 追加**: `Get-TelemetryHostInfo`
      (Win32_OperatingSystem + Win32_ComputerSystem from CIM、1 セッション
      1 回キャッシュ) で `os: {caption, version, build}`, `hardware:
      {manufacturer, model, ram_gb}`, `powershell` を記録。manufacturer /
      model はフリート単位の識別子（ThinkCentre / OptiPlex 等）で
      顧客個体ではないため hash 化せず raw で保存。PC モデル横断で
      "this hardware class has X-class issues" を AI が分析可能に
    - **(D) Kernel events channel `_kernel.jsonl` 新設**: 各セッション
      ルートに module envelope と並列の session-lifecycle イベント
      ファイル。新規 helper `Write-KernelTelemetryEvent` が以下イベントを
      発行:
        - `profile.start` / `profile.end`: `Invoke-BatchExecution`
          (main.ps1) entry/exit。outcome enum (`Success` / `WithErrors` /
          `Partial`) + per-status counts
        - `restart.invoked`: `Save-ResumeState` (common.ps1)。`__RESTART__`
          マーカーと FlexProfile [Restart Now] の両者を捕捉
          (resumeAfterOrder=-1 が後者の sentinel)
        - `resume.consumed`: `Load-ResumeState`。post-reboot session の
          先頭で発火
        - `finalize.start` / `finalize.end`: `Complete-ProfileExecution`
          (common.ps1) wrap。Auto / Manual モード別の HTML+log_uploader
          パイプライン計時
    - 内部実装関数 1 件追加: `_WriteTelemetryMeta` (`_meta.json` 書き込み
      ロジックを `Start-ModuleTelemetry` から抽出、Write-KernelTelemetryEvent
      も使う共通化)
    - **モジュール無変更**: 74 モジュール touched ゼロ。Import-ModuleCsv 経由
      で 73 モジュールが csv.load イベントを自動的に出力（副次的副作用）
- dev/TELEMETRY_INTERNAL.md (更新): §6 イベント仕様の追記
  (csv.load §6.2、kernel events channel §6.6 に profile.start/end /
  restart.invoked / resume.consumed / finalize.start/end 各イベントの
  schema を明文化)。`_meta.json` schema (§5) に host フィールドの仕様
  と redaction rationale を追加

## [3.2.3] - 2026-05-09

### Added
- kernel/common.ps1 (PATCH): Telemetry Layer 追加。AI 開発コーパス
  生成のためのモジュール内部挙動の構造化ログ機構。
    - `Show-Info` / `Show-Success` / `Show-Warning` / `Show-Error` /
      `Show-Skip` 5 関数に副次的副作用を追加（既存の戻り値 / 出力ストリーム
      / コンソール表示は不変）。各呼び出しが `logs/telemetry/{SessionID}/
      modules/{seq:0000}_{module}.jsonl` に show.* イベントとして
      append される
    - `Invoke-SafeCommand` / `Invoke-SafeCommandAsync` の entry / exit
      に envelope hook 追加（`Start-ModuleTelemetry` /
      `Complete-ModuleTelemetry`）。envelope.start / envelope.end
      イベント + 累積した `$Error` を error イベントとして flush
    - 新規関数: `Get-TelemetrySalt`, `New-TelemetryRedactMap`,
      `Invoke-TelemetryRedact`, `Write-TelemetryEvent`,
      `Start-ModuleTelemetry`, `Complete-ModuleTelemetry`,
      `_GetShowTag`, `_TrackShowEvent`, `_HashTelemetryValue`
    - プライバシ契約: `$env:SELECTED_*` / `FABRIQ_WORKER_NAME` /
      `COMPUTERNAME` / `$global:FabriqUniqueId` を salt 付き
      SHA-256 (12 hex) に hash 化、`SELECTED_PIN` は `[REDACTED]`
      固定。Salt は `kernel/json/telemetry_salt.txt` (256 bit、初回
      自動生成、site-specific、`.gitignore`)
    - 公開 API には未昇格。`KERNEL_API.md` 不変。設計は
      `dev/TELEMETRY_INTERNAL.md` (新規、非公開) に集約。
      schemaVersion=1 はファイル内フィールドで管理し、将来公開契約へ
      promote する場合に §11 新設で MINOR 昇格予定
    - 子 runspace（`__ASYNC__`）でも envelope 共有: 親が立てた
      `$global:_CurrentModuleTelemetry` を inject hashtable 経由で
      子に渡し、Show-* / ShowCounts は同じ hashtable を共有
    - **Scope 設計**: telemetry の内部状態変数 (`_TelemetryWriting`,
      `_TelemetrySalt`, `_TelemetrySaltDigest`, `_TelemetryModuleSeq`,
      `_TelemetryUtf8NoBom`) は `$global:` で保持。`$script:` だと
      Show-* が `& module.ps1` 内から呼ばれた瞬間にモジュール側の
      script scope（変数未定義）を参照してしまう PowerShell の
      動的 scope 仕様に対応するための設計判断（test_harness 検証で
      surfacing）
- dev/TELEMETRY_INTERNAL.md (新規): Telemetry 設計メモ。schemaVersion 1 の
  ファイル配置・redact 方針・JSONL イベント書式・実装サーフェス・
  reentrancy / 失敗隔離契約を明文化
- modules/extended/log_uploader v1.0.0 → v1.1.0 (MINOR):
  robocopy `logs/` 転送に `/XD logs\telemetry` 除外を追加。Telemetry
  は AI 開発専用の内部コーパスでありキッティング PC 外への持ち出し禁止
  契約（`dev/TELEMETRY_INTERNAL.md` §4）を実装で担保
- .gitignore: `kernel/json/telemetry_salt.txt` 追加（site-specific salt、
  環境ごとに自動生成、commit 禁止）

- modules/standard/sysprep_config v1.0.0 → v1.1.0 (MINOR):
  unattend.xml の generalize パス `Microsoft-Windows-PnpSysprep` 配下
  にハードコードされていた `DoNotCleanUpNonPresentDevices` /
  `PersistAllDeviceInstalls` を `unattend_list.csv` から制御可能に。
    - 新規 SettingName: `DoNotCleanUpNonPresentDevices`,
      `PersistAllDeviceInstalls` (Value: true / false)
    - 既存挙動の完全互換のため、行が無い場合・Enabled=0 の場合は
      他の SettingName と異なり「要素省略」ではなく「デフォルト true
      を出力」する非対称セマンティクスを採用 (v1.0.x の固定挙動を
      バイト一致で保持)。明示的に false にする場合は Enabled=1,
      Value=false を指定
    - テンプレートに `{{GENERALIZE_DRIVER_BLOCK}}` プレースホルダ追加
    - `unattend_list.csv` に 2 行 seed (どちらも Enabled=1, Value=true)
    - Guide.txt の `[対応 SettingName]` に新カテゴリ
      「generalize パス（ドライバ保持）」を追加し、非対称セマンティクス
      を明記
- kernel/common.ps1 + kernel/ps1/status_monitor.ps1 (PATCH): Status
  Monitor の起動診断ログと子側 defensive try/catch を全段に追加。
  端末によって Status Monitor が立ち上がってこない事象 (子プロセスが
  silently 即死) の根本原因特定が可能になった。
    - **親側 (`Start-StatusMonitor`)**: 子プロセス spawn 直後に 500ms
      sleep + `HasExited` 即死検知。即死時は ExitCode と診断ログ
      パスを Show-Warning で surface。`Test-Path $monitorScript`
      false で明示警告 (従来は無言で `$null` 返却)。`logs\status_monitor_<ts>.log`
      を 1 セッション 1 ファイル生成し、`-DiagLogPath` 引数で子に渡す
    - **子側 (`status_monitor.ps1`)**: `[string]$DiagLogPath = ""`
      param 追加。`Write-DiagLog` ヘルパ (`Add-Content` best-effort、
      throw しない設計) を導入し、起動チェーン全段にログを残す:
      DPIUtil Add-Type / SetProcessDPIAware / `Graphics.FromHwnd` の
      DpiX 取得 / `System.Windows.Forms` ロード / `Native.Win32`
      type 定義 / `NoActivateForm` Add-Type / Console hide /
      common.ps1 dot-source / Form 生成と配置 / `Application.Run`。
      失敗箇所は exit code 11-14 で識別 (System.Drawing / WinForms /
      common.ps1 / Application.Run)
    - **DpiX ゼロ・負値ガード**: `Graphics.FromHwnd([IntPtr]::Zero).DpiX`
      が病的に 0 や負を返す環境で Form Size が `(0,0)` になり「実行
      しているのに不可視」となる経路を遮断 (96 fallback、`dpiScale<=0`
      は 1.0 にクランプ)
    - **`NoActivateForm` Add-Type 失敗時の fallback**: 動的 C# コンパイル
      が AMSI ブロック / `csc.exe` パス問題 / `%TEMP%` 書込権限欠如等で
      失敗した場合に通常の `System.Windows.Forms.Form` および
      `System.Windows.Forms.StatusStrip` で代用。フォーカスを奪わない
      挙動 (`WS_EX_NOACTIVATE`) は失うが、**Form が画面に出る** ことを
      優先。`$script:useFallbackForm` flag で分岐し、失敗理由は
      診断ログに記録
    - **`Application.Run` を try/catch でラップ**: 例外時は
      `ScriptStackTrace` を診断ログに残して exit 14
    - **ウィンドウ存在ポーリングによる成否判定**: 当初は spawn 後
      `HasExited` の 500ms / 2 秒チェックで判定していたが、App Control
      配備済端末では子が 2 秒以内には死なず後段で死亡 / hung するケース
      があり取りこぼしが発生 (2026-05-09 NG 端末再現で確認)。判定の
      主シグナルを **「Fabriq タイトルのメインウィンドウが
      `$monitorProcess.MainWindowTitle` に現れたか」** に変更。最大
      4 秒間 200ms 間隔でポーリングし、(1) ウィンドウ検出 = 成功、
      (2) `HasExited` = 早期死亡、(3) timeout でウィンドウ無し =
      hung と分類 (hung の場合は orphan を防ぐため `Kill()`)。
      ウィンドウ検出時は poll を即座に抜けるため正常時の起動オーバー
      ヘッドは ~1 秒程度
    - **失敗時の WinForms `MessageBox.Show` 通知**: console の
      Show-Warning だけでは dashboard 表示直後に conhost が hide
      されて operator が見落とすため、`Show-MonitorFailureDialog`
      ヘルパで modal ダイアログを表示。`MessageBox` 自体も policy で
      ブロックされる可能性があるため try/catch で best-effort、失敗
      時は console warning のみが残る。OK ボタン押下まで kitting フロー
      は停止 = 「明示的にあきらめる」UX
    - 失敗分類:
        - **早期死亡 + ログ無し**: "host security policy is blocking
          the child PowerShell process (WDAC / AppLocker / Defender
          ASR / equivalent)"
        - **早期死亡 + ログあり**: "exited mid-startup", 最終ログ行
          を modal/console に表示
        - **window 未出現 + alive**: "no window within 4 seconds
          (likely hung)", 子プロセスを `Kill()` で終了
    - 挙動仕様の変更ゼロ (正常時): 既存 OK 端末では window 検出で
      poll を即座に抜けるため挙動・タイミング共に従来と同等。TopMost
      化や Form 位置クランプは見送り (Form が出ないケースに対しては
      Z-order 系の対処は効かないと判定)
    - 副作用: `logs\status_monitor_*.log` が 1 セッション 1 ファイル
      増える (各段ログのみ、数 KB〜十数 KB)。`Reset-FabriqState` の
      logs/*.log clear 対象に自動的に含まれる。失敗時の起動時間が
      最大 +4 秒 (poll timeout)、正常時は概ね +1 秒程度
    - 公開 API への影響なし (KERNEL_API.md §6 で Status Monitor の
      内部実装は PATCH 可と明示済み)、KERNEL_API.md 更新不要

### Fixed
- kernel/common.ps1 (PATCH): `$script:ArtPulseFilePath` /
  `$script:ArtPulseCounter` を `$global:` に変更。`$script:` の動的 scope
  仕様により `Write-ArtPulse` が `& module.ps1` 内から呼ばれた際に変数 null
  → `WriteAllText` 例外を silent 発生していた長期バグを修正。telemetry
  追加で初めて surfacing。修正後はカウンタが全 Show-* 呼び出しで正しく
  累積し、Status Monitor のアート pulse animation が一貫して反応する
  ようになる（pre-existing バグの副次的修正、公開 API 不変）

### Changed
- modules/standard/domain_join **2.0.0** (MAJOR): 失敗時の振る舞いを
  fabriq 標準 ErrorMode 機構へ完全集約。FlexProfile 導入後 (kernel 3.1.x
  以降)、本モジュール内部の無限リトライループは外側の AutoPilot ErrorMode
  分岐 (retry / skip / Show-AutoPilotErrorDialog) を dead path 化させる
  だけで FlexProfile dashboard への戻り契約も踏み越えていたため撤去。
    - `while ($true) { try {...} catch { Show-ErrorDialog; continue } }`
      ループを削除。`Add-Computer` 例外時は `New-ModuleResult Error` を
      即返却するよう変更。失敗時のリトライ・スキップ・ダイアログ提示は
      profile CSV `ErrorMode` 列および FlexProfile dashboard
      (`[Run]` 単発再実行 / Status バッジ視認) に委譲
    - 自前の WinForms `Show-ErrorDialog` 関数および「adminstop」文字列
      入力による中断 UX を撤去 (他モジュールに無いローカル方言、
      無人運用との相性も悪い)
    - `Add-Type System.Windows.Forms / System.Drawing` 不要化により削除
    - DNS 事前チェックを `Wait-NetworkReady` (kernel API、無限ループ)
      から `Test-Connection -Count 2 -Quiet` の bounded local probe に
      置き換え。不到達時は `New-ModuleResult Error -Message "DNS unreachable: <ip>"`
      を即返却し、FlexProfile dashboard の Status バッジで視認可能に
    - `domain.csv` スキーマ・`module.csv`・公開呼び出し契約は不変
      (profile 側参照ゼロ、外部呼び出し影響なし)
    - 推奨 profile 設定: 一過性 DNS 障害向けに `ErrorMode=retry` を併記
      (kernel 既定 AutoPilotMaxRetry=5)
    - Guide.txt も新挙動に合わせて改訂 (リトライダイアログ・adminstop
      記述削除、AutoPilot/FlexProfile 節を新設)

### Added
- modules/standard/evidence_config **1.7.0**: 新規 `evidence_list.csv` で
  各セクション (§01〜§31 + §8b、計 32 種) の取捨選択が可能に。default-on
  policy: CSV 不在 / 該当 Id 行不在 / Enabled 不正値はすべて「有効」扱い
  となり、CSV を編集しない限り従来通り全 32 セクションを収集する非破壊
  設計。無効化されたセクションは manifest.json で
  `status="Skipped"` / `reason="Disabled by configuration (evidence_list.csv)"`
  として記録され、外部 evidence consumer は intrinsic skip (Server-only /
  バッテリ非搭載 等) と区別可能。EVIDENCE_MANIFEST.md schemaVersion=1
  維持 (新 enum 値・新必須フィールドなし)。master log には
  `[Section XX] Title : Skipped (disabled by configuration)` が 1 行
  グレーで残る。preset.csv 新規追加で Studio 側 `Enabled` 列がドロップ
  ダウン編集 UI に。`Test-SectionEnabled` / `Write-DisabledSection` の 2
  ヘルパーをモジュール内に新設 (kernel 改修不要、`REQUIRES_KERNEL=2.0.0`
  維持)。
- modules/extended/server_feature_config 新規 **0.1.0**: Windows Server の
  役割・役割サービス・機能 (ServerManager `Install-WindowsFeature`) の
  インストールを CSV マニフェストから一括制御するモジュール。online
  (稼働中 Windows Server) のみを扱い、offline VHD / ConfigurationFilePath
  経路は scope 外。クライアント OS 用の windows_feature_config と pair。
    - 配置: `modules/extended/`。クライアント SKU では ServerManager 非搭載
      のため、ProductType=1 検出で Status=Skipped 返却 (混在フリート profile
      でも安全に通過)
    - CSV スキーマ: `Enabled` / `Name` / `IncludeAllSubFeature` /
      `IncludeManagementTools` / `Source` / `Description` / `Segment`
    - **`-IncludeManagementTools` 明示制御**: `Install-WindowsFeature` cmdlet
      は default では管理ツール非導入 (Server Manager GUI と挙動異)、CSV で
      明示的に 1 を指定する運用を推奨
    - `Source` 列は windows_feature_config と同形式の 5 形式受容: ドライブ
      レター絶対 / UNC / leading `/` モジュール相対 / leading `\` /
      separator なし。空欄は `-Source` 不渡し = ローカルストア + WU 経路
    - Step 3 dry-run で `Get-WindowsFeature` による InstallState 読み + Source
      事前解決を行い、`[INSTALL]` / `[ALREADY-INSTALLED]` /
      `[PENDING-RESTART]` / `[NEEDS SOURCE OR WU]` / `[NOT FOUND]` の
      5 マーカーで状態を可視化
    - Step 5.5 Post-Apply Verification: `Get-WindowsFeature` で InstallState
      読み戻し、`{Installed, InstallPending}` を PASS、それ以外を FAIL と
      して `-Verified` 付きで `New-BatchResult` を返却 (hostname_config /
      windows_feature_config と同じ pending=受理済み方針)
    - 再起動は profile 側 `__RESTART__` の責務。本モジュールは
      `Install-WindowsFeature` に `-Restart` を渡さず、`RestartNeeded=Yes`
      戻り値は `Show-Info` ログ + 集計サマリの `MessageSuffix` で通知
    - cmdlet 戻り値の `.Success=$false` も failure 扱いで集計 (cmdlet 自体は
      throw せず失敗を返すケースに対応)
    - source-not-found 系エラー (`0x800F081F` / `0x800F0954` /
      "source files could not be found") を検出して、Server ISO build 整合
      ヒントを表示 (英語 + 日本語両方の文言にマッチ)
    - preset.csv で `Name` 列を curated 32 機能 (役割 16 + 機能 8 + RSAT 8) +
      日本語ラベルでドロップダウン化、`Enabled` /
      `IncludeAllSubFeature` / `IncludeManagementTools` も列挙化。Studio 側で
      operator が機能名を暗記しなくても選択可能
    - 公開 API への影響なし、kernel 改修不要 (`REQUIRES_KERNEL=2.0.0`)
- modules/standard/windows_feature_config 新規 **0.1.0**: Windows Optional
  Features (DISM `*-WindowsOptionalFeature` 系) の有効化／無効化を CSV
  マニフェストから一括制御するモジュール。online (稼働中 OS) のみを
  扱い、offline WIM 注入は scope 外 (tonebender 側責務として分離)。
    - CSV スキーマ: `Enabled` / `Action` (Enable/Disable) / `FeatureName`
      / `IncludeAllSubFeatures` / `Source` / `LimitAccess` /
      `Description` / `Segment`
    - **NetFx3 (DisabledWithPayloadRemoved default) 対応**: `Source` 列で
      sxs パスを指定。`LimitAccess=1` (default) で WU フォールバック禁止
      (閉域安全側)、`LimitAccess=0` で WSUS / WU フォールバック許可
    - `Source` 列は **5 形式受容**: ドライブレター絶対 (`D:\sources\sxs`)
      / UNC (`\\nas\share\sxs`) / leading `/` モジュール相対
      (`/payload/dotnetfx35`) / leading `\` (`\payload\dotnetfx35`) /
      separator なし (`payload\dotnetfx35`)。空欄は `-Source` 不渡し =
      Windows Update 経路
    - **module 内 `payload/dotnetfx35/` を fabriq 標準 staging 先として
      推奨**。robocopy /E オーバーレイは site staging を保護
      (`framework_overlay_rules.json` 不変 / `KERNEL_API.md §9` 不変)
    - Step 3 dry-run で `Test-Path` + `*.cab` 存在チェックを行い、
      `[NEEDS SOURCE OR WU]` / `[BAD SOURCE]` / `[NOT FOUND]` /
      `[Current]` / `[APPLY]` / `[INVALID]` の 6 マーカーで状態を可視化
    - Step 5.5 Post-Apply Verification: `Get-WindowsOptionalFeature` で
      State 読み戻し。Enable は `{Enabled, EnablePending}`、Disable は
      `{Disabled, DisablePending, DisabledWithPayloadRemoved}` を PASS
      とし、`-Verified` 付きで `New-BatchResult` を返却 (hostname_config と
      同じ pending=受理済み方針)
    - 再起動は profile 側 `__RESTART__` の責務。本モジュールは常に
      `-NoRestart` を付与し、`RestartNeeded=True` 戻り値はログ表示のみ
    - Source 不存在 / payload removed + Source 空のとき DISM の
      `0x800F081F` / `0x800F0954` 系エラーを検出して、build 整合と
      WSUS バイパス (`RepairContentServerSource=2`) のヒントを表示
    - 公開 API への影響なし、kernel 改修不要 (`REQUIRES_KERNEL=2.0.0`)
- modules/extended/pianist 1.5.0 → **1.6.0**: Run 中の制御ボタン 3 種を追加
  (Stop / Pause / Speed)。既存の実行モデル (Run Phase = 全 Step を順次
  実行) はそのまま維持し、走行中に operator が介入できる手段を増やす。
    - **Stop**: 緊急停止。次の安全な境界 (Step 終了 / Wait 中 / WaitWin
      polling 中) で `Invoke-PianistPhase` の foreach を break。走行中の
      SendKeys / Open は完了させてから停止する (PowerShell からは中断
      不可のため意図的にこの仕様)。停止後の Phase は Auto=Error、log に
      "Stopped by operator before Step N/M" が残り、Manual 判定は通常
      通り operator が `[Phase Status...]` で記録
    - **Pause**: 一時停止/再開の toggle。走行中の Step / Wait が完了
      した時点で hold、もう一度押すと続きから再開。Pause 中は Auto
      バッジが "Paused" 表示 (orange) に切替 — 内部 enum (`Running`)
      は変えず、表示専用の上書き
    - **Speed**: 1.0x ⇔ 1.5x の toggle。`procedure.csv` の Wait 値・
      WaitWin の timeout・Step 後 Wait の 3 箇所に倍率を掛ける。
      `Invoke-PianistAppFocus` / `Invoke-PianistPaste` 内の固定
      settle delay (200-300ms) は機能上の最小値なので scale 対象外
    - 新設 `Wait-PianistResponsive`: blocking `Start-Sleep` を 50ms
      chunk + DoEvents + flag check に置換した chunked sleep。Stop/Pause
      flag が立っていない時の挙動は元の `Start-Sleep` と等価 (50ms
      granularity だけが差分、人間が知覚しない)
    - 新設 `Get-ScaledWaitMs`: `[int]([Math]::Round($Ms * $slowFactor))`
      の薄いラッパー。slowFactor=1.0 の時は no-op
    - 新設 `Update-RunControlButtons`: Stop/Pause は `$script:isRunning`
      の時だけ enable、Speed は常時 enable。Pause ボタンのテキスト/色は
      `pauseRequested` flag に応じて Pause(orange) ⇔ Resume(blue) を切替
    - `Set-AllControlsEnabled` のスコープを既存 5 ボタン (RunPhase /
      Screenshot / PhaseStatus / Prev / Next) に限定し、新 3 ボタンは
      独立した enable rule に分離。これにより「実行中は触らせない」現行
      モデルを維持しつつ、Stop/Pause だけは実行中に押せる
    - `Invoke-PianistPhase` 冒頭で stopRequested/pauseRequested を
      `$false` にリセット (前回 abort 時の flag が漏れないよう defensive)
    - `Invoke-PianistWaitWin`: polling ループ冒頭で stop/pause check、
      pause 中は timeout 消費しない (intuitive: pause 中の経過時間は
      operator の都合なのでカウントしない)
    - 新規モジュール状態: `$script:stopRequested` / `$script:pauseRequested`
      / `$script:slowFactor` (デフォルトはすべて no-op 値)
    - UI レイアウト: action button row (Y=492) の右側に 3 ボタンを追加
      (X=620 / X=740 / X=860、各 Anchor=Bottom,Left)。フォーム本体
      サイズ・既存ボタン位置は変更なし
    - mouse-only ポリシー厳守 (memory: feedback_pianist_mouse_only.md)、
      キーボード accel は持たせない
    - 既存 profile (procedure.csv / values.csv / instructions/) は
      バイト一致で動作。flag=false / slowFactor=1.0 のデフォルト経路は
      v1.5.0 と挙動同一
    - 公開 API への影響なし、kernel 改修不要
- modules/extended/pianist 1.4.0 → **1.5.0**: 「簡易 RPA + 手順書ハイブリッド」
  進化計画の **Phase C**。見本画像表示機能を追加し、3 タブ構成
  (Procedure / Samples / Values) が完成。
    - Phase view に **[Samples] タブ**を新設 (Procedure と Values の間)。
      タブ名は "Screenshots" を避けて **Samples** とすることで、author
      提供の見本画像と operator が撮るエビデンス (procedure.csv の
      Screenshot 列 / Capture-ScreenEvidence 出力) を意味的に分離
    - instructions/<PhaseID>.txt の `[Samples]` section に列挙された
      画像ファイルを `<profile>/screenshots/` から読み込み、サムネイル
      (300×220 のカード型 Panel、PictureBox + caption Label) を
      `FlowLayoutPanel` LeftToRight + WrapContents で並べる
    - サムネイルクリックで `Show-PianistImageViewer` を起動。
      `PictureBox.SizeMode=Zoom` で原寸ズーム表示、リサイズ可。
      **モードレス**で開くため、ビューワを開いたまま Pianist 本体の
      Run Phase / Phase 移動 / Copy Values 等が継続操作可能。
      `Owner = main form` 関係で main form の上に常時 float +
      Pianist 終了時に自動 close
    - 複数枚の見本画像を同時に開いて並べて参照する運用も可
    - 画像読込は `[System.IO.File]::ReadAllBytes` → `MemoryStream` →
      `Image.FromStream` 経由でファイルロックを残さない方式
    - 画像欠損時は `(missing) <filename>` placeholder + dim 色で表示
    - `[Samples]` セクションが空または無い場合は "no entries"
      ヒントメッセージで誘導
    - タブ見出し "Samples (N)" の N は当該 Phase の見本画像数
    - パネル更新時に古い PictureBox.Image を Dispose() してから Clear、
      ファイルハンドルリーク防止
    - `Show-PianistImageViewer` / `New-PianistScreenshotThumbnail` /
      `Update-PianistScreenshotsPanel` 新設
    - サンプル profile の screenshots/ 配下バイナリは非含 (各案件で
      画像を配置する想定)
    - **procedure.csv の `Screenshot` 列を撤去** (v1.0 設計で実装が
      間に合わず vestigial 化していた optional 列、コードからの参照
      ゼロ)。Phase 単位の見本画像参照は新設の `[Samples]` section に
      統一。サンプル profile 2 件の procedure.csv を 9 列 → 8 列へ
      更新。後方互換シムは設けないが、既存 profile に Screenshot 列
      が残っていても Pianist は無視するため runtime での実害なし
    - 公開 API への影響なし、kernel 改修不要
- modules/extended/pianist 1.3.0 → **1.4.0**: 「簡易 RPA + 手順書ハイブリッド」
  進化計画の **Phase B**。Pianist を業務手順書ビューア + 部分的 RPA
  ランナーへ進化させる主要刷新。
    - **instructions/<PhaseID>.txt の section marker** 導入:
      - `[RPA]` Run Phase で自動実行される操作の説明
      - `[Manual]` operator が目視 / クリック / 確認で実施する手順
      - `[Variables]` この Phase で Copy Values に出したい変数を明示宣言
        (procedure.csv の `$VarName` 自動抽出と union される)
      - `[Samples]` 見本画像参照 (parser のみ実装、表示は次版で)
      - 後方互換: marker のないプレーンテキストファイルは全文を Manual として表示
      - `[RPA]` が無い場合は procedure.csv の Step 一覧を fallback 表示
    - **Phase view を TabControl 化** ([Procedure] / [Values] の 2 タブ):
      - [Procedure] タブ: 上段 "RPA" (auto-executed by Run Phase) +
        下段 "Manual" (performed by operator) の 2 段組テキスト表示
      - [Values] タブ: Show-all トグル + Copy Values 行の inline 表示。
        v1.3.0 のモーダルダイアログを廃し、Phase view 内で完結
      - タブ見出し "Values (N)" の N は参照変数の数を反映
    - **アクションボタン行から `[Copy Values...]` を撤去**: Values タブが
      代替するため不要に
    - **Steps preview ListBox を撤去**: [RPA] section の operator 視点
      テキストが代替し、技術的な Step 列挙は不要に。Step 一覧の確認は
      [RPA] section 未記載時の fallback 表示として保持
    - **Show-PianistVariablesDialog 削除**: Values タブで完全代替
    - **`Parse-PianistInstructionFile` 新設**: section marker 対応の
      パーサ。lenient parsing (section marker 前の text は Manual に
      append、未知 section は無視)
    - **Get-PhaseReferencedVariables 拡張**: `[Variables]` section 由来
      の宣言と auto-discovered の union を返す
    - サンプル profile 2 件 (notepad / kintone) を新形式に移行
    - 公開 API への影響なし、kernel 改修不要
- modules/extended/pianist 1.2.0 → **1.3.0**: Copy Values ダイアログに
  **Show all values トグル**を追加（Phase A 拡張）。
    - ダイアログ上部の `[Show all values for this PC]` チェックボックス
      を ON にすると、procedure.csv で参照されていない values.csv 全列も
      含めて全変数を列挙
    - Step では使わないが「電話で読み上げる」「別アプリで paste したい」
      といった用途のコピペ専用変数も values.csv に列を追加するだけで
      ダイアログから取り出せる
    - Default OFF（既存挙動：Phase 参照変数のみ）
    - 副次修正: 2 行目以降の名前ラベルが描画されない問題を修正。原因は
      Label の AutoSize（default $true）と絶対座標 Panel の組合わせ。
      defensive な AutoSize=$false 指定でも一部環境で再現したため、
      ダイアログ内側を **FlowLayoutPanel + 行 Panel container 方式** に
      refactor（`New-PianistVariableRow` ヘルパ新設、各行を self-contained
      Panel として構築）。絶対 Y 座標管理を撤廃し、FlowLayoutPanel が
      自動 stack するので AutoSize / 描画タイミングの影響を受けない
    - `[Copy Values...]` ボタンは N=0 でも openable に変更（Show all
      使用のため）。プロファイルが values.csv に何も持たない場合のみ
      disabled
    - `Get-AllProfileVariables` / `Update-PianistVariablesPanel` 新設
- modules/extended/pianist 1.1.1 → **1.2.0**: 各 Phase に **Copy Values
  ダイアログ**を追加（Phase A: 「簡易 RPA + 手順書ハイブリッド」進化計画
  の第 1 段階）。
    - Phase view のアクションボタン行に `[Copy Values (N)...]` ボタンを
      新設。N は当該 Phase の procedure 行で参照されている `$VarName` の
      数（自動抽出、0 件なら disabled）
    - クリックで Copy Values ダイアログがモーダル表示。各変数行に変数名 +
      解決値（`ENC:` セルは透過復号済み平文）+ `[Copy]` ボタン
    - `[Copy]` 押下で `[System.Windows.Forms.Clipboard]::SetText()` に
      値を転送。operator は target アプリへそのまま paste できる
    - 変数の収集は procedure.csv の現 Phase 行の `Value` / `Note` 列から
      regex `\$([A-Za-z_][A-Za-z0-9_]*)` で抽出 → values.csv 由来の
      ValuesDict から解決
    - values.csv に存在しない変数は `(undefined - not in values.csv)`
      で表示し Copy ボタン disabled
    - `Get-PhaseReferencedVariables` / `Show-PianistVariablesDialog` 新設
    - 既存 profile / Studio / kernel API への影響なし
- modules/extended/pianist/ (new): **Pianist** v1.0.0 — autokey_template
  の進化版として GUI 設定作業を Profile 単位で実行する extended モジュール。
  業務アプリ等の GUI 操作が必須な設定作業を、Phase x Step マトリクスの
  procedure と Values / Shortcuts プールに分けて記述し、operator が
  Phase ごとにマウスクリックで実行・判定する。
    - **Profile 構造**: `profiles/<profile_name>/` 配下に
      `pianist.json` (メタデータ) / `procedure.csv` (Phase x Step) /
      `values.csv` ($VarName 展開・ENC: 対応) / `shortcuts.csv` /
      `instructions/<PhaseID>.txt` (Phase 手順テキスト) /
      `screenshots/` (Screenshot Step 用)
    - **アクション 10 種**: Open / WaitWin / AppFocus / Type / Key /
      Wait / Copy / Paste / Screenshot / Prompt
    - **Phase ヘッダー色分け 9 色**: Blue / Green / Yellow / Orange /
      Red / Purple / Cyan / Pink / Gray
    - **左右 `<`/`>` ナビゲーション**で Phase 間を行き来。最後の
      Phase で `>` が緑の `Done` ボタンに変化、押下で確認 → ModuleResult
      を return
    - **二軸ステータス**: Auto (Run Phase の自動結果) と Manual
      (operator が `[Phase Status...]` で記録した OK/Warning/Error/Skip)
      を独立して保持。Module 終了時に Manual を集計して
      Status (Success/Partial/Error) と Verified (true/false/null) を
      決定し `New-ModuleResult` で kernel に返却
    - **kernel 連携**: ModuleResult を return することで kernel runner が
      `Write-ExecutionHistory` を呼んで `logs/history/execution_history.csv`
      へ記録。SessionID / KanriNo / PCName / WorkerName が自動補完
      される。`Capture-ScreenEvidence` も kernel が前後で auto-capture。
      → 通常のモジュールと同じく HTML チェックリスト / evidence summary
        に Pianist 実行結果が並ぶ
    - **Win32 EnumWindows finder**: ダイアログウィンドウ (Run dialog や
      Notepad の Save As 等) を `Get-Process | Where MainWindowTitle`
      では検出できないため、P/Invoke で `EnumWindows` + `GetWindowTextW` +
      `SetForegroundWindow` を呼んで全トップレベルウィンドウを総当たり
      する `PianistWin32` クラスを実装
    - **UI ポリシー: マウス操作のみ**。キーボードショートカットは
      意図的に持たない。理由は SendKeys との混線防止 / Run 中 race 防止 /
      迷子キー対策 (memory: `feedback_pianist_mouse_only.md`)
    - **レイアウト**: `manual_kitting_assistant` 流の **絶対座標 +
      Anchor** で組む (Dock 入れ子レイアウトの Z-order 問題を回避)
    - **pianist_list.csv**: 利用可能 profile を `Enabled / ProfileName /
      Group / Description / Segment` で記述。Profile CSV 経由実行時は
      Segment フィルタで自動選択、単発実行時は operator が dropdown で
      選択
    - master passphrase は fabriq 本体と共有し、`Unprotect-FabriqValue`
      で values.csv の ENC: 値を透過復号
    - `instructions/<PhaseID>.txt` の改行は LF / CRLF / 混在いずれも
      WinForms TextBox 用に CRLF へ正規化
    - サンプル profile 同梱:
      - `notepad_memo_to_desktop/`: Win+R 相当の Run ダイアログ
        (`shell:::{2559a1f3-21d7-11d4-bdaf-00c04f60b9f0}`) -> notepad
        起動 -> メモ Paste -> Ctrl+S -> `%USERPROFILE%\Desktop\fabriq_memo.txt`
        へ保存 -> Alt+F4 終了 の 5 Phase 構成 (動作確認用)
      - `example_kintone_admin/`: Kintone 管理画面ログイン -> 初期パス
        ワード変更 -> テナント確認 -> ログアウト の 5 Phase 構成 (ひな形)

### Removed
- apps/pianist/ : v0.1.0 〜 v0.2.x の app 版を削除。release されない
  まま module 化に統合された (本 Unreleased 範囲内の作業)。理由:
    - app から `Write-ExecutionHistory` を呼ぶと PowerShell の動的
      `$script:` スコープ規則により kernel 側の `$script:HistoryPath`
      が解決されず履歴記録に失敗
    - SessionID / WorkerName / KanriNo 等のセッション情報が app scope
      からは見えず、自前で履歴行を組み立てる必要があり整合性が崩れる
    - WinForms event handler scope 内で `$PSScriptRoot` が null に
      なる挙動でパス解決が壊れる
    - エラーハンドリング (`Invoke-SafeCommand`) や evidence
      自動取得 (`Capture-ScreenEvidence`) を kernel から受けられない
  → 「実行に専念する operator-driven GUI」という性格は
    `manual_kitting_assistant` の延長線上であり、extended モジュール
    として配置するのが fabriq の設計哲学に整合。

### Changed
- kernel + apps/fabriq_operator: **`FrexProfile` → `FlexProfile` 改名**
  （コードネーム誤記訂正、由来は "Flexible Profile"）。後方互換は意図的に
  非対応（"後方互換は不要" との明示指示）。公開 API サーフェス（KERNEL_API.md
  §1〜§5）への影響はゼロ。touched は内部実装（§6）に区分される識別子・
  値・UI 文字列のみ:
    - apps/fabriq_operator/lib/`frex_dashboard.ps1` → `flex_dashboard.ps1`
      （ファイルリネーム、`fabriq_operator.ps1` の dot-source も追従）
    - 関数: `Show-FrexDashboard` → `Show-FlexDashboard`,
      `Invoke-FrexProfileLoop` → `Invoke-FlexProfileLoop`
    - 文字列値: dashboard 戻り `Action="FrexProfile"` → `"FlexProfile"`,
      `ValidateSet('Linear','Frex')` → `ValidateSet('Linear','Flex')`,
      `resume_state.json` の `ExecutionMode='Frex'` → `'Flex'`
    - 変数: `$isFrexResuming` / `$frexAutoContinue` / `$btnExecFrex` /
      `$frex` / `$frexState` / `$frexResolved` / `$frexRemaining` 等の
      内部ローカル変数すべて
    - UI: フォームタイトル "FrexProfile: ..." → "FlexProfile: ..."、
      Profiles タブのボタン "Execute (Frex)" → "Execute (Flex)"、
      MessageBox タイトル群、console 出力 "FrexProfile Resume Detected"
      等すべて
    - ドキュメント: README.md / KERNEL_API.md (§2 / §4 / §8 内の解説文)、
      modules/extended/pianist/Guide.txt の言及
  CHANGELOG の過去エントリ（kernel 3.1.0〜3.2.2 の "FrexProfile" 表記）は
  歴史記録としてそのまま保持（Keep a Changelog の精神に沿い、過去事実は
  改変しない）。
- modules/extended/pianist/pianist.ps1: 最後の Phase で `Done` ボタン
  のレイアウトが崩れる問題を修正。Anchor=Top,Right,Bottom のボタン
  に `Width=110` を直接代入しても anchor 計算が右側固定を優先して
  Width が反映されず 60px のままで、font 14pt bold の "Done" が
  "Don" / "e" に縦折れしていた。Width=60 を維持して font を 12pt
  bold に縮める方式に変更。テキストが 1 行に収まる。
- modules/extended/pianist/pianist.ps1: **Manual ステータスを設定
  しないと次の Phase へ進めない仕様**を追加。`Update-NavButtons`
  で current phase の `Manual` が `Unset` の間は `>` / `Done`
  ボタンを `Enabled = $false` に。Phase Status ダイアログを開いて
  OK / Warning / Error / Skip のいずれかを選ぶと unlock される。
  status row に hint label "Set Phase Status to advance" を追加し、
  operator にブロック理由を可視化。これで Phase スキップが事故で
  起きるのを防ぎ、毎 phase に operator 判定が確実に付く運用に。
  `<` (戻る) は manual に依存せず常に有効。
- modules/extended/pianist 1.0.0 → **1.1.0**: `values.csv` を **wide
  format** へ刷新（後方互換あり）。
    - 旧スキーマ (`Key,Value,Encrypted,Note`) から
      `NewPCName,<Var1>,<Var2>,...,<VarN>` の hostlist.csv 流横持ち
      に変更。1 行 = 1 ホスト、列 = 変数名で、案件ごとに必要な変数
      プールを Studio から自由に増減できる
    - `NewPCName='*'` (or 空欄) 行が全ホスト共通デフォルト。
      `$env:SELECTED_NEW_PCNAME` 一致行が列ごとに上書き、空セルは
      default 行へフォールバック
    - 暗号化は `ENC:<Base64>` インライン prefix に統一（`Encrypted`
      列は廃止）。fabriq 全体の暗号化規約 (hostlist.csv /
      `Unprotect-FabriqValue`) と整合
    - 列名は `[A-Za-z_][A-Za-z0-9_]*` のみ許可、`NewPCName` は予約
    - 旧 long format の values.csv も自動判別して読み込み可
      （`Build-PianistValuesDict` がヘッダーで分岐、Encrypted=1 の
      旧来挙動を bit-for-bit で保持）。新規 profile は wide format
      で書く
    - サンプル profile 2 件 (`notepad_memo_to_desktop` /
      `example_kintone_admin`) を新スキーマに移行
    - 公開 API への影響なし（kernel 側は `SELECTED_NEW_PCNAME` /
      `Unprotect-FabriqValue` / `$global:FabriqMasterPassphrase` の
      既存契約を消費するのみ）

### Fixed
- modules/extended/pianist 1.1.0 → **1.1.1**: `Invoke-PianistOpen` が
  引用符なしでスペースを含む実行ファイルパス（例: `C:\Program Files\
  Foo\bar.exe`）を渡されると、先頭スペースで split して `C:\Program`
  を起動しようとし失敗していた問題を修正。
    - 修正後は `Test-Path -LiteralPath $Value -PathType Leaf` で全体が
      実在ファイルを指す場合に full path として扱い、引用符なしのスペース
      入りパスを引数なしで起動できるようになった
    - 引用符付き（`"path" args` 形式）の解析も明示化（先頭 `"` から対応
      する閉じ `"` までを FilePath、残りを ArgumentList として剥がす）
    - **引用符なしパス + 引数あり** のケース（例:
      `C:\Program Files\app.exe /flag1`）は引き続き Windows 標準慣習
      どおり引用符必須（破壊的変更を避けるため意図的にスコープ外）
    - URL / `ms-settings:` / `shell:` 系の分岐は従来通り維持
    - 既存の `cmd /c start` フォールバックも維持（PATH 解決・環境変数
      展開の救済として）
    - Guide.txt の Open アクション節に引用符ルールを追記
    - 公開 API への影響なし、後方互換完全維持

### Fixed
- modules/standard/driver_config **1.0.0 → 1.0.1**: Windows Server 2022 上で
  `Export-WindowsDriver -Online` cmdlet が「SafeHandle を Null にすることは
  できません」エラーで失敗していた問題を修正。
    - 根本原因: DISM の PowerShell ラッパー (`Microsoft.Dism.Powershell`)
      が Server 2022 / 2025 SKU で online image の SafeHandle 取得に失敗する
      既知の不具合（Microsoft 側未修正）。Windows 10 / 11 / Server 2019 では
      再現しない
    - 修正方針: cmdlet を `dism.exe /online /export-driver
      /destination:"<path>"` の直接呼び出しに置換。両者は同一の `DismApi.dll`
      を経由するため出力フォルダ構造 (`oem<N>.inf_<arch>_<hash>/`) は
      byte-for-byte 等価。Windows 10 / 11 / Server 2019 環境でのリグレッション
      なし
    - エラー検知: `$LASTEXITCODE -ne 0` で throw、既存 try/catch に流入する
      既存パターンを維持。dism.exe 出力の最終非空行を例外メッセージに含めて
      ログ追跡性を確保。import 側 (`pnputil` 直叩き) と同じ native exe 直接
      呼び出しスタイルで揃った
    - import 側 (`driver_import_config.ps1`) は `pnputil /add-driver
      "<path>\*.inf" /subdirs /install` で `oem*.inf_*/` を再帰スキャン
      するため、出力構造が cmdlet 版と等価である本修正の影響をゼロで吸収
    - Guide.txt の「使用コマンド」「前提条件」「Post-Apply Verification」節を
      更新。Server 2022 互換性に関する注記を追記
    - 公開 API への影響なし、後方互換完全維持
- modules/standard/local_user_config **1.0.0 → 1.1.0**: Profile で
  Segment 別運用（例: `actio.csv` で Order=90 が `Segment=create`、
  Order=130 が `Segment=delete`）を行ったとき、`local_user_list.csv`
  に該当 Segment 行が無いと `Failed to load local_user_list.csv` で
  Error 終了していた問題を修正。
    - 根本原因: `Import-ModuleCsv` は Segment フィルタで 0 件になった
      場合 `@()` を返すが、PowerShell の collection auto-unwrap により
      呼び出し側スカラ変数では `$null` に縮退する。これを既存ロジック
      では「ファイル/列ロード失敗」と区別できず一律 Error 終了していた
    - 修正方針: `local_user_list.csv` のロードが `$null` でも、ファイル
      が存在すれば空集合として継続し、`local_user_host_list.csv` 側の
      合成結果で実行内容を決める。ファイル不在のみ Error 終了
    - 影響対象: `local_user_config.ps1` (Create) と
      `local_user_delete.ps1` (Delete) の両方
    - 副次効果: 「PC 固有単独モード」（base CSV を空にして host_list
      側だけで作成/削除する運用）が事実上有効化される。Guide.txt の
      動作モード節に第 3 モードとして追記
    - エラーステータス挙動の変化: 必須列タイポ等の本質的な CSV 破損は
      従来 Error 返却 → 修正後は kernel 側 `Show-Error` ログ出力のうえ
      Skipped 返却に降格。Profile の `ErrorMode=Stop` で停止していた
      ケースで停止しなくなる点に注意（コンソール/ログでは引き続き赤字
      で Error メッセージが表示される）
    - 公開 API への影響なし。kernel 側は無変更

### Notes
- `__PIANIST_to_<profile>__` マーカー追加は不要になった。Pianist は
  通常のモジュールとして Profile CSV の `ScriptPath` 列に
  `extended/pianist/pianist.ps1` を直接書けば呼べる。Segment 列で
  どの profile を実行するか指定する。

## [3.2.2] - 2026-05-02

### Changed
- apps/fabriq_operator/lib/frex_dashboard.ps1: Group 列の薄水色塗り
  （3.2.1 で導入）を撤去。Operator から「他の無着色列との対比で
  悪目立ちして気になる」フィードバックを受けての調整。Group 列は
  既定スタイル（無着色、太字でない）に戻し、ヘッダー "Group" +
  セル内のテキスト表示だけで identification を成立させる方針に。
  Status / Verified の badge 色だけが視覚アクセントとして残るので、
  全体の色数が減って情報の優先順位が明確化される副次効果も。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.2.1] - 2026-05-02

### Fixed
- apps/fabriq_operator/lib/frex_dashboard.ps1: Groups バー追加時に
  `[Complete]` ボタンが下端で見切れる問題を修正。3.2.0 のフォーム
  高さ計算式 `$formH = $footerY + 80 + 20` の `+20` がフォーム下部
  chrome（タイトルバー + 枠）に対して不足していた（元 layout は
  `+40` 相当）。`+40` に修正してフォーム下端に十分な余白を確保。
  Groups バー無しの profile も同じ式で 660 高（旧版と同一）に保たれる。

### Added
- apps/fabriq_operator/lib/frex_dashboard.ps1: Grid に **`Group` 列**
  を追加。各行が CSV Profile の `Group` 列値を表示し、operator が
  Groups バーボタンと grid 行の対応関係を一目で把握できる。空欄は
  「グループ無所属」を意味する。
    - 列位置: `[Checked][Order][Group][Module][Status][Verified][Run]`
      （Order 直後）。幅 90px、中央揃え、ReadOnly
    - `CellFormatting` ハンドラに新分岐を追加: Group 値が非空のセル
      には薄い水色 (`RGB(210,230,240)`) の背景塗り。Status / Verified
      の badge 色とは異なる中間色なので視覚的に競合しない
    - 空 Group のセルは default styling（塗りなし）で「ungrouped 行」
      が暗黙的に区別可能
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.2.0] - 2026-05-02

### Added
- kernel/KERNEL_API.md §4.1: Profile CSV スキーマに **任意列 `Group`**
  を追加（後方互換、列順末尾追加）。同一 `Group` 値の行群を
  FrexProfile dashboard の Groups バー上の `[Run: <Group>]` ボタンで
  1 クリック実行できる。空文字列 / 列欠落は「グループ無所属」を
  意味し、ボタン化されない。
- apps/fabriq_operator/lib/frex_dashboard.ps1: ヘッダー直下に
  **Groups バー**を新設。Profile に少なくとも 1 行 `Group` 値が
  ある場合のみ render（無ければ layout shift 無し）。各 Group ごとに
  `[Run: <Group>]` ボタンを配置（青アクセント色、太字）。クリックで
  当該 Group のモジュール群を即時 batch 実行（`RunGroup` action 経由）。
- kernel/main.ps1: `Invoke-FrexProfileLoop` に新 case `"RunGroup"`
  追加。`RunBatch` と同じ `Invoke-BatchExecution` パイプラインを
  共有（`-AutoPilot:$true` `-FinalizeOnComplete:$false`
  `-ExecutionMode 'Frex'`）、`SelectedOrders` の source が group
  filter になるだけ。完走後 `$pendingFinalize=$true` 設定。
- kernel/common.ps1: `Resolve-ProfileModules` が `Group` 列を読んで
  module オブジェクトに `_Group` プロパティを付与。3 か所
  （`__AUTO_to_<User>__` / 特殊マーカー / 通常モジュール）すべてに
  対応。Linear 経路は `_Group` を参照しないため挙動完全互換。

### Changed
- kernel/KERNEL_VERSION : 3.1.9 → **3.2.0**（**MINOR** bump、Profile CSV
  スキーマへの後方互換な任意列追加）。版表記同期: README.md L1
  `ver3.1` → `ver3.2`、kernel/common.ps1 L2 `v3.1.9` → `v3.2.0`、
  kernel/main.ps1 L3 `ver3.1` → `ver3.2`。
- kernel/KERNEL_API.md §8 に `### 3.2.0` エントリ追加（Group 列の
  契約、literal interpretation 仕様、Linear 不参照を明記）。

### Notes (literal-Group contract)
- Group 内に `__RESTART__` を含めることは可（reboot → resume →
  group の残りモジュールのみ実行）。
- Group 跨ぎの `__RESTART__`（Group 値が空 or 異なる）は当該 Group
  実行時に **skip** される。Operator が RESTART を group 実行に
  含めたい場合は明示的に Group 値を打つ必要がある。

### Existing flow compatibility
- Linear `[Execute Profile]` : 完全不変
- Frex `[Run Selected]` : 完全不変
- Frex 行ごと `[Run]` : 完全不変
- AutoPilot resume after `__RESTART__` : `SelectedOrders` 機構を共有、
  group 実行中に RESTART が発火しても resume は group の残り orders
  のみ自動継続
- 旧 fabriq が新 Profile CSV を読む : `Group` 列は header-driven
  Import-Csv で無視される（旧挙動維持）

## [3.1.9] - 2026-05-02

### Changed
- apps/fabriq_operator/lib/frex_dashboard.ps1: Status / Verified
  セルの視覚表現を **文字色** から **背景塗りつぶしバッジ** に
  変更。視認性を大幅に強化。
    - Success → 緑背景（`$script:bgAdd`）+ 白文字
    - Partial → 黄背景（`$script:stripeYellow`）+ 暗文字
    - Error   → 赤背景（`$script:bgDelete`）+ 白文字
    - Skipped / Cancelled → 中灰背景 + 白文字
    - Pending → 薄灰背景 + 暗灰文字
    - PASS / FAIL（Verified 列） → 緑 / 赤 + 白文字
  実装: `CellFormatting` ハンドラで `$e.CellStyle.BackColor` /
  `SelectionBackColor` / `ForeColor` / `SelectionForeColor` /
  `Font = $script:fontBold` を一括設定。`SelectionBackColor` を
  `BackColor` と同色にすることで行選択時もバッジが消えない。
  既存テーマ色（`$script:bgAdd` / `$script:bgDelete` /
  `$script:stripeYellow`）を再利用してテーマ整合性を維持。
  内部 dispatch / state map / per-Order tracking には影響なし、
  純粋に視覚改善。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.1.8] - 2026-05-02

### Changed
- apps/fabriq_operator/lib/frex_dashboard.ps1: 単発実行 UI を
  per-row `[Run]` ボタンに移行。各 module 行に `DataGridViewButtonColumn`
  で `[Run]` ボタンを配置し、クリックで該当 row の `RunSingle`
  action を即時 dispatch。footer の `[Run This: M]` ボタンを撤去
  （per-row 化により冗長）。
    - Grid 末尾に `RunBtn` 列追加（W=56、`UseColumnTextForButtonValue`）
    - `CellContentClick` ハンドラで列名 `RunBtn` の場合のみ
      `result.Action = "RunSingle"` をセットして form.Close()
    - 同 row の checkbox 列クリックは既存 `CellValueChanged` /
      `CurrentCellDirtyStateChanged` で処理されるため干渉なし
    - `[Run This: M]` ボタン関連コード（btnRunThis 宣言・Click
      ハンドラ・updateRunThisLabel scriptblock・SelectionChanged
      ハンドラ・初期同期呼び出し）を完全撤去
    - footer Row 1 のレイアウト調整: `[Run Selected (N)]` を
      W=160 → W=340 に拡張して空きを埋め、Row 2 の `[Complete]`
      (W=340) と視覚的に整合
- 内部挙動の互換性: per-row Run も legacy `[Run This]` も同じ
  `RunSingle` action を `Invoke-FrexProfileLoop` に渡す → 同じ
  `Invoke-BatchExecution` 呼び出しに帰着。AutoConfirmMode、
  per-Order tracking、PendingFinalize 状態管理など下層ロジックは
  全て unchanged。UI 層の入れ替えのみ。
- マーカー行（[RESTART] / [REEXPLORER]）も同様に per-row `[Run]`
  ボタンが押せる（Profile-internal RESTART を ad-hoc 実行する操作が
  直感的に）。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.1.7] - 2026-05-02

### Fixed
- apps/fabriq_operator/lib/frex_dashboard.ps1 + kernel/common.ps1
  (Export-HtmlChecklist): 同じ MenuName を持つ Profile 行が複数
  ある場合（例: `_test_harness.csv` の Order 80 と Order 110 が
  両方 `[seg:error_basic]`）、片方だけ実行すると未実行側にも
  実行側のステータスがミラーされる残バグを修正。
  3.1.3 で `Order` 列を一級識別子として導入したが、Order 一致
  ヒットが無いときの **MenuName fallback が候補の Order を見ず
  に flat に照合**していた。結果、未実行 row が兄弟 row の
  実行結果を流用してしまう状態だった。
  修正: state map / HTML checklist の MenuName fallback を
  STRICT 化。候補エントリの Order が
    (a) 0 = legacy / 非 Profile → 採用（旧 history.csv との互換）
    (b) row の Order と一致 → 採用（防御的）
    (c) 別の非ゼロ Order → **不採用**（兄弟 row のエントリと
        判断、自分は Pending のまま維持）
  これにより同名 MenuName の複数 row が真に独立した状態を
  持てる。Order 列を持たない旧 history.csv との互換性は維持。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.1.6] - 2026-05-02

### Fixed
- apps/fabriq_operator/lib/frex_dashboard.ps1: 初期状態（全 Pending /
  全 unchecked）で `[Complete]` ボタンが緑表示になり、operator が
  実行ゼロのまま finalize できる misleading な挙動を修正。
  根本原因: 3.1.4 のルール "Pending は checked のみカウント" が、
  「初期状態 = 全 unchecked = issue ゼロ = 緑 Complete」を許容して
  しまっていた。`Select All` 直後は警告に切り替わるが、押さずに
  Complete を押すと空の HTML チェックリストを finalize 可能だった。
  修正: `$updateCounters` と `btnComplete.Add_Click` の両方に
  `$hasExecuted` フラグ判定を追加（「Status が Pending 以外の行が
  1 つでもあるか」）。`$issueCount=0` でも `$hasExecuted=$false` の
  場合は黄色 "Complete (nothing executed)" を表示。確認ダイアログも
  "No modules have been executed in this session yet." を冒頭に
  含める。`$issueCount>0` と同時発生時は両方の警告を併記。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.1.5] - 2026-05-02

### Changed
- apps/fabriq_operator/lib/frex_dashboard.ps1 + kernel/main.ps1:
  FrexProfile の実行モデルを「実行 = 常に AutoPilot 挙動 / 完了 =
  常に手動」に simplify。AutoPilot toggle を撤去し、operator が
  AutoPilot か否か判断する余地を取り除いて、checkbox による
  module 選択だけで意思決定が完結する形に統一。
    - Dashboard footer の `[AutoPilot ☐]` checkbox を撤去
    - 代わりに `[Select All]` / `[Clear All]` の bulk-select 2 ボタン
      を追加。`[Select All]` は CSV `Enabled=1` 行のみ check（CSV
      作成者の opt-in 意図を尊重して `Enabled=0` 行は unchecked）、
      `[Clear All]` は全 uncheck
    - `[Run Selected]` は `result.AutoPilot = $true` を hardcode、
      `Invoke-FrexProfileLoop` の "RunBatch" ハンドラも
      `-AutoPilot:$true -FinalizeOnComplete:$false` を hardcode して
      条件分岐を撤去
    - Frex resume 実行ブロックの `-FinalizeOnComplete:$true` を
      `:$false` に変更。auto-continue 完走後は dashboard へ復帰
      （operator が `[Complete]` を押下するまで HTML / log_uploader
      は発火しない）
- WaitSec NumericUpDown は据え置き（常時 unattended 実行のため inter-
  module 待機制御として常時必要）。位置は X=255 へ移動

### Added
- apps/fabriq_operator/lib/frex_dashboard.ps1 + kernel/main.ps1:
  「PENDING FINALIZE」状態追跡 UI を追加。`[Run Selected]` /
  `[Run This]` / `[Mark as Pending]` 後 dashboard を再表示すると、
  ヘッダの "Last finalized" 行が **赤バッジ "PENDING FINALIZE"** に
  切り替わる。`[Complete]` 押下で解除されて元の "Last finalized:
  HH:MM:SS" 表示に戻る。
    - `Show-FrexDashboard` に `[bool]$PendingFinalize = $false`
      パラメータ追加
    - `Invoke-FrexProfileLoop` に `[bool]$InitialPendingFinalize =
      $false` パラメータ追加（Frex resume 入口から auto-continue
      経由で開く際に `$true` を渡して、operator が flagged 状態の
      dashboard で復帰するよう制御）
    - Frex dashboard の `[Back]` ボタン / X ボタンクローズ時に
      `$PendingFinalize=$true` の場合は確認ダイアログ表示。No で
      閉鎖キャンセル、Yes で操作続行（成果物未生成のまま離脱）
- 運用注意: 完了 phase が常に手動になるため、operator が
  `[Complete]` を押し忘れると HTML 未生成 / log_uploader 未発火の
  状態で離脱可能。pending badge と close 確認の 2 段階の UI 警告で
  認知支援を提供するが、最終的な press 動作は operator 責務。

KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.1.4] - 2026-05-02

### Fixed
- apps/fabriq_operator/lib/frex_dashboard.ps1: Frex dashboard の
  `[Complete]` ボタン警告判定が unchecked 行の Error / Partial を
  見落としていた問題を修正。原因: P11 で「default は全 uncheck」に
  変えた結果、AutoPilot 後の単発再実行で dashboard が再表示される
  と全行 unchecked → checked のみを issue 計数する旧ロジック
  （`if (-not $isChecked) { continue }`）が Error 行を全て無視 →
  ボタンが緑の "Complete" 表示になっていた（GUI 行と HTML には
  正しい Status が出ていたため、ボタンラベルだけ実態と齟齬）。
  修正: Error / Partial は **常にカウント**（実行結果の事実を
  uncheck で隠せない）、Pending は **checked 時のみカウント**
  （operator の "やる" 意思表示）に分離。Skipped / Cancelled は
  従来通り無視。`btnComplete.Add_Click` の確認ダイアログも同じ
  ルールで生成、ダイアログ文言を「checked rows」→「rows」に
  変更。AutoPilot を ON にすると bulk-check で Pending 行が
  追加カウントされて警告が出る挙動も同時に整合。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.1.3] - 2026-05-02

### Fixed
- kernel/main.ps1 + kernel/common.ps1: FrexProfile で単発実行
  （[Run This]）を行うと、その後の HTML チェックリスト / dashboard で
  他の Profile エントリが NotRun として表示される問題を修正。
  原因: `Invoke-BatchExecution` 先頭の `Clear-ExecutionResults` が
  `IsRestored=$true` 行のみ保護し、直前バッチで追加された
  非 IsRestored 行を wipe していた。`__RESTART__` を跨いだ Profile
  では「跨いだ前は session-start Restore で IsRestored 化された
  ため生存／跨いだ後は wipe される」非対称が発生。
  対処: `Invoke-BatchExecution` の `Clear-ExecutionResults` 直後に
  `Restore-ExecutionHistory -SessionIDFilter $script:SessionID` を
  呼んで現セッションの履歴を IsRestored 化、wipe を相殺。

### Added
- kernel/common.ps1: `execution_history.csv` に `Order` 列を追加
  （末尾追加、後方互換）。Profile CSV 行の `Order` を執行履歴の
  一級識別子として記録し、同名 MenuName の複数行を per-row で
  区別可能に。
    - `Write-ExecutionHistory` に `-Order [int]` パラメータ追加。
      0 = "Profile 行に紐付かない" (markers / ad-hoc / log uploader)、
      正整数 = Profile CSV 行の Order
    - `Add-ExecutionResult` に `-Order [int]` パラメータ追加、結果
      オブジェクトに保存
    - `Restore-ExecutionHistory` が `Order` 列を解釈して結果オブジェクトに
      復元。旧 CSV（`Order` 列なし）は Order=0 として扱う
    - `Save-ResumeState` の `CompletedModules` reshape に `Order`
      フィールド追加（resume 後の per-row 状態追跡継続性確保）
    - `Show-FrexDashboard` の state map を `(SessionID, Order)`
      タプル照合に切替。Order=0 のエントリは MenuName fallback
    - `Export-HtmlChecklist` の照合を Order ベースに切替、Order=0 は
      MenuName fallback。これにより同名 MenuName の複数 Profile
      行が異なる Status を表示可能（旧来は最終エントリで上書きされ
      まとめ表示されていた pre-existing issue を解消）
    - `Invoke-BatchExecution` の全 Add/Write 呼び出しサイト
      （`__RESTART__` / `__REEXPLORER__` / 通常モジュール）に
      `-Order $module.Order` を配線
    - `Invoke-FrexProfileLoop` の `[Restart Now]` / `[Mark as Pending]`
      ハンドラに `-Order` を配線
    - Linear / Frex resume bootstrap の `CompletedModules` 再生に
      `-Order` を配線

- kernel/common.ps1: `Restore-ExecutionHistory` に
  `-SessionIDFilter [string]` パラメータ追加。指定時は該当
  SessionID のエントリのみ pull、Limit 50 解除、Separator 行
  非生成、結果が 0 件の場合は明示的に空配列で `$script:ExecutionResults`
  を置換（cross-session の IsRestored 残骸を eviction）。
  既存呼び出しは引数省略で legacy 挙動維持（top 50 cross-session、
  Separator 付き）。

### Changed
- kernel/common.ps1: `execution_history.csv` のスキーマが拡張
  （`Order` 列追加）。外部 evidence consumer ツールは Import-Csv
  で読み込めば自動対応。列順依存があるツールのみ要追従（fabriq
  本体・fabriq_evidence_manager・fabriq_studio はいずれも header-driven
  読み込みのため影響なし）。
  KERNEL_API.md §6 内部実装、公開 API 影響なし、KERNEL_VERSION 影響なし。

## [3.1.2] - 2026-05-02

### Changed
- apps/fabriq_operator/lib/frex_dashboard.ps1: Frex dashboard の
  チェック状態既定値と AutoPilot トグル挙動を仕様変更:
    - **既定値**: 全モジュール unchecked（旧: CSV `Enabled` を反映）。
      Frex の哲学（"default mode = pick from blank"）と整合
    - **AutoPilot ON**: Enabled=1 の行のみ bulk-check（CSV 作成者の
      opt-in 意図を尊重して Enabled=0 行は unchecked のまま残す）
    - **AutoPilot OFF**: 副作用なし、現在のチェック状態を保持。
      "AutoPilot で全選択 → AutoPilot を外して通常実行" という
      bulk-select-only ワークフローを支援
  実装: 行追加時の初期 check を `$false` に固定、`row.Tag` に
  `IsCheckedDefault` フィールドを追加して AutoPilot bulk-check が
  CSV `Enabled` 値を参照可能に。`$chkAutoPilot.Add_CheckedChanged`
  ハンドラ新設で bulk-set を実装。`$frexState.BulkUpdating` flag で
  bulk 中の `CellValueChanged` 連発による `updateCounters` 過剰
  呼び出しを抑止（70 モジュール × N 連発の性能影響を防止）。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

## [3.1.1] - 2026-05-01

### Fixed
- apps/fabriq_operator/lib/frex_dashboard.ps1: Frex dashboard の
  チェックボックス列が編集不能だった問題を修正。`Set-GridStyle` が
  `$grid.ReadOnly = $true` を設定し、WinForms 仕様により per-column の
  `ReadOnly = $false` が無視されていた。`Set-GridStyle` 呼び出し直後に
  `$grid.ReadOnly = $false` でグリッドレベル設定を解除し、Order /
  Module / Status / Verified の各列を個別に `ReadOnly = $true` で
  ロックすることで checkbox 列のみ編集可能化。
- kernel/main.ps1: AutoPilot ON で `__RESTART__` マーカーを含む Frex
  バッチ実行が再起動後にダッシュボードへ戻ってしまい unattended
  契約が破られていた問題を修正。3.1.0 設計時に D5（`[Restart Now]`
  ボタン要件）を `__RESTART__` マーカー全般に過剰適用していた認識
  誤り。Frex resume を 3 経路に分岐:
    - AutoPilot=true + ResumeAfterOrder≥0（mid-batch __RESTART__）
      → countdown + auto-continue 実行（Linear 対称）
    - AutoPilot=false + ResumeAfterOrder≥0（manual mid-batch）
      → dashboard 復帰
    - ResumeAfterOrder=-1（`[Restart Now]` sentinel、任意の AutoPilot）
      → dashboard 復帰
  Auto-continue 経路は SelectedOrders ∩ (Order > ResumeAfterOrder) で
  残モジュールを構築し、`Invoke-BatchExecution -ExecutionMode 'Frex'
  -SelectedOrders ... -FinalizeOnComplete:$true` で完走させる。
  Wait-KeyPress + 完了メッセージは Linear 対称。

## [3.1.0] - 2026-05-01

### Added
- apps/fabriq_operator/lib/dashboard_form.ps1: Profiles タブに
  `[Execute (Frex)]` ボタンを追加（success-green アクセント色、
  `[View Details]` と `[Execute Profile]` の中間に配置）。
  クリックで `$result.Action = "FrexProfile"` を返却し main.ps1 が
  `Invoke-FrexProfileLoop` を起動。AutoPilot は FrexProfile dashboard
  側の checkbox（既定 OFF）が独立に制御するため、main dashboard の
  AutoPilot 設定は Frex 経路に伝播させない。`[View Details]` は
  W=110 → W=92 に縮小、X=378 → X=200 に左シフトしてレイアウト調整。
  `[Execute Profile]` は X=498/W=150 のまま不変（Linear 経路の
  operator muscle memory を保護）。これで P1〜P7 を貫く配線が
  完成し、operator が Profile を選んで `[Execute (Frex)]` を押す
  と FrexProfile dashboard が起動する。

- kernel/main.ps1: `Invoke-FrexProfileLoop` ヘルパー関数を新設。
  FrexProfile dashboard sub-loop を駆動する内部関数で、main loop の
  `"FrexProfile"` action と Frex resume bootstrap の両方から呼び出される
  単一の真実の源。dashboard が返す Action を以下に dispatch する:
  - `RunSingle`  → AutoConfirmMode ON で Invoke-BatchExecution 単発呼び出し
                   （`-FinalizeOnComplete:$false`、`-ExecutionMode 'Frex'`）
  - `RunBatch`   → Invoke-BatchExecution 複数呼び出し。AutoPilot ON 時は
                   finalize 自動発火（Linear 対称）、OFF 時は operator が
                   `[Complete]` で finalize
  - `Complete`   → Complete-ProfileExecution -Mode 'Manual'
  - `RestartNow` → 現在の checked subset と execution_history.csv 由来の
                   ModuleStates を schemaVersion=2 / ExecutionMode='Frex'
                   resume_state.json に保存 → Register-FabriqRunOnce →
                   Invoke-CountdownRestart。`ResumeAfterOrder=-1` sentinel
                   で「dashboard 復帰のみ、auto-continuation なし」を表現
  - `ResetState` → execution_history.csv に Status='Pending' 行追記で
                   特定 Order の状態を Pending に戻す
  - `Close`      → Remove-ResumeState で Frex resume state を消費して終了
- kernel/main.ps1: main loop switch に `"FrexProfile"` action ハンドラを
  追加（Invoke-FrexProfileLoop を呼ぶだけ）。P7 で main dashboard 側に
  ボタンが追加されるまでは dead code として安全待機
- kernel/main.ps1: 起動時 resume 検知ロジックに schemaVersion 分岐追加。
  schemaVersion>=2 + ExecutionMode='Frex' を `$isFrexResuming` として
  検出し、Linear の auto-resume countdown / Y-N プロンプトをスキップして
  常に dashboard 復帰経路へ進む。Linear resume execution block には
  `-and -not $isFrexResuming` ガードを追加して同時起動を排他化
- kernel/main.ps1: Frex resume execution block を追加（Initialize-
  ModuleSystem 後に Invoke-FrexProfileLoop を呼ぶ）。Linear resume
  execution block と並列構造で配置

### Fixed
- kernel/common.ps1: Export-HtmlChecklist の Status switch に明示的な
  `Pending` 分岐を追加。従来は default 分岐に落ちて `notRunTotal` が
  加算されず、HTML フッタの集計合計が `DefinedModules.Count` と
  食い違う pre-existing バグだった（Linear では Pending Status が
  通常生成されないため顕在化しなかったが、FrexProfile の `[Mark as
  Pending]` 操作で表面化）。修正後は Pending 行が `notRunTotal++` に
  寄与し overall 判定 "Incomplete" / Not Run chip / Pending ラベル
  表示が一貫。Linear 既存 HTML 出力には影響なし。
  KERNEL_API.md §6 内部実装、KERNEL_VERSION 影響なし。

### Changed
- kernel/main.ps1: Invoke-BatchExecution に FrexProfile 用の
  pass-through パラメータ 3 つ追加: `-ExecutionMode 'Linear'|'Frex'`,
  `-SelectedOrders int[]`, `-ModuleStates hashtable`。`__RESTART__`
  ハンドラ内の `Save-ResumeState` 呼び出しに透過的に渡される。
  Linear 既存呼び出しは省略時 v1 出力（byte-for-byte 互換）、Frex
  経由で渡されると schemaVersion=2 出力。KERNEL_API.md §6 内部実装、
  公開 API 影響なし、KERNEL_VERSION 影響なし。

- apps/fabriq_operator/lib/frex_dashboard.ps1: FrexProfile dashboard 形式の
  WinForms 新規追加。`Show-FrexDashboard` 関数 1 個を提供。
  - profile CSV を `Resolve-ProfileModules -IncludeDisabled` で全行
    取得（Enabled=0 含む）し、CSV 既定のチェック状態を初期表示
  - 状態列は `execution_history.csv` の現セッション ID フィルタ +
    オプション `$LastBatchResults` 上書きで構築（D2「履歴=真実の源」
    決定の実装）
  - 行ダブルクリック / `[Run This: N]` ボタンで個別実行、
    `[Run Selected (N)]` でチェック分一括、Order 昇順
  - `[Complete]` ボタンは常に押下可能。Error / Partial / Pending が
    checked 行に残ると "Complete with N issues"（黄）に切替、
    押下時に確認ダイアログ。確認後 main.ps1 が
    Complete-ProfileExecution を呼ぶ（P6/P7 で配線）
  - `[Restart Now]` ボタンは Profile 外から再起動を発火（D5 「いつでも
    実行できるリスタートマーカー」要件）。confirm dialog → main.ps1 が
    Save-ResumeState v2 + Register-FabriqRunOnce + Invoke-CountdownRestart
  - 行右クリック → "Mark as Pending (reset state)" で個別行のみ Pending
    リセット要求を返す
  - AutoPilot 既定 OFF（FrexProfile での約束）、WaitSec NumericUpDown
  - 戻り値 hashtable: `{ Action, SelectedOrders, TargetOrder, AutoPilot,
    AutoPilotWaitSec, ResetTargetOrder }`。Action は
    `RunSingle` / `RunBatch` / `Complete` / `RestartNow` / `ResetState` / `Close`
  - 本フェーズでは何も実行 dispatch しない（intent を返却するだけ）。
    実行配線と Frex resume 検知は P6 で main.ps1 に追加予定
- apps/fabriq_operator/fabriq_operator.ps1: lib dot-source に
  frex_dashboard.ps1 を追加（fabriq_operator GUI ロード時に自動展開）

- kernel/common.ps1: Save-ResumeState に schemaVersion=2 書き出し対応
  を追加。新 optional パラメータ `-ExecutionMode 'Linear'|'Frex'`、
  `-SelectedOrders int[]`、`-ModuleStates hashtable` を追加し、
  `-ExecutionMode 'Frex'` のときのみ `schemaVersion` / `ExecutionMode` /
  `SelectedOrders` / `ModuleStates` の v2 拡張フィールドを JSON に
  書き出す。Linear 既存呼び出しは新パラメータを渡さないため出力は
  pre-P4 の v1 と byte-for-byte 互換。Load-ResumeState は P4 では
  不変（v1 / v2 両方が ConvertFrom-Json でそのまま読める。Frex resume
  分岐は P6 で main.ps1 に追加予定）。
  P4 単独では v2 を書き出す呼び出し元が無いため実ファイル生成は
  発生しない（純粋に capability の追加）。
  KERNEL_API.md §6 内部実装、公開 API 影響なし、KERNEL_VERSION 影響なし。
  互換性 stance: アップグレード方向のみ互換（旧 fabriq が v2 ファイルを
  読むときは未知 schemaVersion を検知せず v1 として処理 → 副作用は
  実害なし。逆ダウングレードは未保証）。

- kernel/common.ps1: `$script:LastBatchResults` 配列を新設。
  Invoke-BatchExecution が完走 / cancel / mid-throw のどの経路でも
  finally 経由で publish される per-module 結果スナップショット。
  各エントリは hashtable `{ Order, MenuName, Status, Verified, Message }`。
  FrexProfile dashboard が `execution_history.csv` の SessionID
  全 import を回避して直前 1 バッチの差分だけを即座に拾うための
  揮発チャンネル。`Reset-FabriqState` でクリア。
  KERNEL_API.md §6 内部実装に該当、公開 API 影響なし。

### Changed
- kernel/main.ps1: Invoke-BatchExecution の `$completedResults` を
  hashtable 拡張（Order / Verified / Message を追加）。Save-ResumeState
  は射影で {MenuName, Status} のみシリアライズするため `resume_state.json`
  形式は不変。`__REEXPLORER__` ハンドラの結果記録を try/catch の実結果
  に修正（従来は失敗時も "Success" がハードコードされていた pre-existing
  バグ。resume 表示の Status 文字列のみが影響、ロジックには無影響）。
  `$completedResults` の宣言を try ブロック前に移動して finally から
  参照可能に。挙動互換、KERNEL_VERSION 影響なし。

- kernel/main.ps1: Invoke-BatchExecution に `[bool]$FinalizeOnComplete`
  パラメータを追加（既定 `$true`）。`$true` 時のみループ完走後に
  `Complete-ProfileExecution` を発火させる。Linear 既存呼び出しは
  既定値で従来挙動を維持（呼び出し側無修正）。FrexProfile バッチ
  / 個別実行は `:$false` を渡して finalize を operator 主導の
  `[Complete]` ボタンに委譲する。`__RESTART__` 早期抜けには影響なし
  （resume 時の二脚目で改めて評価される）。
  switch ではなく [bool] を採用してデフォルト $true を許容
  （PSAvoidDefaultValueSwitchParameter 回避、既存 `:$false` 構文は
  両方の型で互換）。KERNEL_API.md §6 内部実装。
  公開 API 影響なし、KERNEL_VERSION 影響なし。

- kernel/common.ps1 + kernel/main.ps1: post-profile pipeline（execution
  history エクスポート → HTML チェックリスト生成 → log_uploader →
  view_report 起動）を `Complete-ProfileExecution` 関数に集約。
  従来 `Invoke-BatchExecution` 末尾と main.ps1 の `RegenerateChecklist`
  action にコピーペーストで重複していた実装を 1 関数に統合し、
  - `-Mode 'Auto'`   = Linear AutoPilot 完走（silent upload / viewer 後）
  - `-Mode 'Manual'` = `[cl]` 再生成（"Log Upload (cl)" 履歴記録 / viewer 前）
  の二経路を ValidateSet で明示。挙動は両経路とも byte-for-byte 互換。
  単一の真実の源を確保することで、FrexProfile `[Complete]` ボタン
  (P5/P7) が同じ関数を呼ぶだけで finalize できる。
  KERNEL_API.md §6 内部実装。公開 API 影響なし、KERNEL_VERSION 影響なし。

### Added
- kernel/common.ps1: `$global:AutoConfirmMode` フラグ導入。
  Confirm-Execution / Wait-KeyPress に短絡条件を追加し、Y/N プロンプトと
  Press-Enter 待機をスキップする AutoPilot のサブセット動作を提供。
  AutoPilot の他の副作用（inter-module wait、ErrorMode 分岐、
  Show-AutoPilotErrorDialog、ErrorMode retry loop）は発火しない。
  FrexProfile の個別モジュール実行で「ボタンクリック1回で実行」を
  実現するための土台。AutoPilot と同時 ON の場合は AutoPilot 表示が
  優先（防御的、実用上両立しない設計）。
  KERNEL_API.md §2 への正式記載は FrexProfile 機能群完成時に MINOR
  bump と同時に行う方針のため、現時点では文書化保留。
  KERNEL_VERSION 影響なし。

- kernel/common.ps1: Resolve-ProfileModules に `-IncludeDisabled` switch
  を追加。指定時は `Enabled=0` 行も返却対象に含め、各エントリへ
  `_IsCheckedDefault` プロパティ（CSV `Enabled` 値の bool 反映）を
  付与する。Linear 経路は switch 省略で完全互換（フィールド非付与）。
  `__AUTOPILOT__` / `__ASYNC__` マーカーの作用は `Enabled=1` 必須に
  内部で縛り、無効化マーカーが global state を flip することを防ぐ。
  FrexProfile dashboard が CSV 既定のチェック状態を再現するための
  土台。Resolve-ProfileModules は KERNEL_API.md §6 の内部実装の
  ため公開 API への影響なし、KERNEL_VERSION 影響なし。
  （FrexProfile 機能の Phase 1 / 全体は完成時に MINOR で集約 bump
  予定）

- modules/standard/evidence_config: 5 new sections covering inventory
  items that PCView (a legacy 2011 inventory tool) captured but fabriq
  evidence previously did not, raising audit-pack completeness:
    - §27 Environment Variables (CSV) — Machine + User scopes,
      27_EnvironmentVariables.csv. Process scope intentionally excluded
      as volatile (depends on running shell, not system state).
    - §28 Startup Items (CSV) — 28_StartupItems.csv with a Source
      column. Win32_StartupCommand is captured in full (Run / RunOnce /
      Startup folder, PCView-compatible). ScheduledTask is filtered to
      logon-triggered, non-Disabled, non-`\Microsoft\Windows\*` entries
      to keep the CSV evidence-relevant.
    - §29 Memory Slots (CSV) — 29_MemorySlots.csv per-slot detail from
      Win32_PhysicalMemory (BankLabel / DeviceLocator / Capacity_GB /
      Speed_MHz / Manufacturer / PartNumber / SerialNumber / FormFactor
      / SMBIOSMemoryType / DataWidth / TotalWidth) with FormFactor and
      SMBIOSMemoryType numeric codes translated to strings.
    - §29b Memory Array Summary (CSV) — 29b_MemoryArraySummary.csv from
      Win32_PhysicalMemoryArray (MaxCapacity_GB / MemoryDevices /
      MemoryErrorCorrection). Split mirrors §8b Disks/Partitions
      convention. Sub-collection failure marks §29 Partial without
      failing the whole section.
    - §30 PnP Devices (CSV) — 30_PnpDevices.csv from `Get-PnpDevice`
      without `-PresentOnly` (past-connected devices retained for audit
      traceability). DriverVersion / DriverDate are queried per-instance
      via `Get-PnpDeviceProperty`; per-device query failures fall back
      to blank cells without failing the section.
    - §31 Hardware Identifiers (TXT) — 31_HardwareIdentifiers.txt
      aggregating Win32_ComputerSystem / Win32_ComputerSystemProduct /
      Win32_BaseBoard / Win32_SystemEnclosure. ChassisTypes numeric
      codes translated to strings. Complements §10 (PC serial) and §23
      (BIOS / TPM) without duplication.
  evidence_config 1.5.0 -> 1.6.0 (MINOR, backward-compatible additions).
  manifest schemaVersion stays at 1 per kernel/EVIDENCE_MANIFEST.md §4.2
  ("new section addition is OK within schemaVersion=1"). Section IDs
  27 / 28 / 29 / 29b / 30 / 31 are new, evidence_manager will fall back
  to UnknownSection raw display until its KnownSections dictionary
  catches up (separate task; no fabriq-side blocker).

### Fixed
- apps/fabriq_ios/ inline `?` no longer hides the alphabetically-first
  candidate. The chord handler in lib/completer.ps1 wrote candidate
  rows starting from the input row's current cursor column, then
  called InvokePrompt() which redrew prompt+buffer at PSReadLine's
  _initialY = the input row, overwriting whatever the first Write-Host
  had appended. With six Group enums for `(config-mod)# set Enabled 1
  Group ?`, only Backup Operators..Users were visible; Administrators
  silently vanished even though Tab returned all six (Tab handler
  already had a leading sacrificial Write-Host "" that the ? handler
  was missing). The empty-list "(no candidates)" message was hidden
  by the same mechanism.

  Fix: emit the same sacrificial blank line at the start of the ?
  candidate emission so candidates land on rows below the input row
  and survive the InvokePrompt redraw. Orphan-tail blanking math is
  unchanged: $tailY (captured after all writes) shifts down by one
  to match, and $extra = $prevRows - $rowsWritten only depends on the
  relative diff, which both presses share. VERSION 0.3.4 -> 0.3.5
  (PATCH, visual fix in the same family as 0.3.2-0.3.4 inline ?
  refinements; covers visual subtlety #1 from the file-level comment
  block which was documented but never implemented).

- apps/fabriq_ios/ inline `?` no longer leaves merged garbage
  candidates from previous presses ("Passwordperators" =
  new "Password" overlaid on stale "Operators...something"). Two
  underlying causes:
  
  (a) Per-row overlap: each `?` press writes its candidates to the
      same row range as the previous press because PSReadLine's
      _initialY does not move. A new short candidate landing on a
      row that previously held a longer one left the trailing
      characters of the old visible after the new.
      Fix: pad every help row to full window width so leftover
      trailing chars are blanked.
  
  (b) Per-list tail: rows beyond the new list's length still held
      old candidates that were never overwritten, producing a
      stale tail underneath.
      Fix: track the previous press's row count and explicitly
      blank any orphan tail rows. Reset the count when the input
      row changes (user submitted a command and a fresh prompt
      sits on a new row), since rows below now hold unrelated
      console output we must not overwrite.
  
  Also disabled PSReadLine prediction (PredictionSource None) in
  Initialize-FabriqIos. Default since PSReadLine 2.2 is InlineView,
  which renders history-based suggestions in the same screen area
  used by our manual candidate rows. Subprocess-scoped so the
  parent shell's prediction setting is not affected. Wrapped in
  try/catch for PSReadLine < 2.1 compatibility.
  
  Replaces the 0.3.3 single-row clear which addressed the wrong
  failure mode. VERSION 0.3.3 -> 0.3.4 (PATCH, visual refinement).

### Fixed (superseded)
- apps/fabriq_ios/ inline `?` no longer leaves the original prompt
  row visible above the candidate list. The previous fix preserved
  the buffer correctly, but each `?` press painted the new
  prompt+buffer below the help via InvokePrompt while leaving the
  REPL's manually-rendered prompt row (from [Console]::Write before
  ReadLine) intact, producing a stale duplicate row above the help
  on every redraw ("？で描画されなおすたびに前の表示と重なる").
  
  PSReadLine's InvokePrompt re-anchors _initialY at the post-help
  cursor row but does not erase rows above it, since they were
  written outside PSReadLine's own input-area tracking. The `?`
  chord handler now SetCursorPosition + space-fills the current
  input row before writing candidates, so the help and the
  re-rendered prompt below stack cleanly with nothing left over.
  
  Single-row clear only - multi-row wrapped buffers still leave
  the upper wrap rows as visual artifact (PSReadLine state stays
  correct, just cosmetic). Acceptable for fabriq_ios since most
  commands fit on one line; revisit if long quoted values become
  common. Tab handler unchanged (user has not reported the same
  artifact for Tab; same pattern would apply if needed).
  
  VERSION 0.3.2 -> 0.3.3 (PATCH, visual-only refinement of the
  Cisco-style `?` introduced in 0.3.2).

### Changed
- apps/fabriq_ios/ inline `?` now preserves the buffer in Cisco IOS
  fashion. Previously, pressing `?` after typing something
  (`(config)# host?`) showed candidates but then redrew an empty
  prompt - the user had to retype the partial command. Now the
  buffer is restored after the candidate list, so editing
  continues from where it left off:
  
    (config)# host?
      hostname
    (config)# host_      <- cursor here, ready to keep typing
  
  Implementation: the `?` chord handler in lib/completer.ps1 now
  branches on buffer contents. Non-empty buffer takes the same
  inline path as Tab (Write-Host candidates + InvokePrompt, which
  preserves the input line by design). Empty buffer still defers
  to the REPL via AcceptLine because the full mode-level help can
  run 30+ lines and would push the prompt out of InvokePrompt's
  redraw window. The original "重なる" overlap problem from the
  earlier inline attempt was caused by Show-FabriqIosHelp's
  long-form output, not by InvokePrompt itself - candidate lists
  are short enough that the issue does not recur.
  
  REPL pending-help branch in fabriq_ios.ps1 simplified
  accordingly: the non-empty-buffer arm is dead code under the new
  handler and was removed. VERSION 0.3.1 -> 0.3.2 (PATCH: UX
  refinement, no API change). Smoke tests unchanged - PSReadLine
  chord behaviour is not exercised in the smoke suite (requires a
  real terminal); manual verification only.

### Fixed
- apps/fabriq_ios/ ModuleConfig `set` / `add` Tab completion no
  longer goes silent past the first column. Previously
  Get-FabriqIosCompletion routed any 2+ token prefix into the
  fixed-arity sub-vocabulary path (designed for `show running-config`
  style verbs), so `set Enabled <Tab>`, `set Enabled 1 <Tab>`,
  `set Enabled 1 Type REG_<Tab>` etc. all returned no candidates.
  
  Added Get-SetAddPositionalCompletion: a dedicated branch for
  set / add that decides candidate kind by position parity. Even
  args after the verb -> next token is a column (filtered to
  hide already-named columns, case-insensitive). Odd -> next is
  an enum value for the column at TokensBefore[-1], pulled from
  ConfigModuleSchema.Enums (preset.csv). Columns without preset
  enums silently return zero candidates rather than erroring.
  
  Behaviour matches Cisco IOS chained-arg completion within a
  single `set` command and removes the friction of having to
  re-check `show` for each subsequent column. The named
  `set <col> <val> [<col> <val>...]` syntax is preserved as-is;
  no parser change.
  
  VERSION 0.3.0 -> 0.3.1 (PATCH: completion engine completing
  cases that were always intended to work). 18 new assertions
  added to tests/_phase7_smoke.ps1 covering enum-value position,
  prefix narrowing, used-column filtering (case-insensitive),
  multi-pair chains (3 pairs deep), add-verb parity with set,
  and enum-less columns. All phase smokes pass: 339/339.

### Added
- apps/fabriq_ios/ Phase 9b: JSON object-form entries for
  multi-script / multi-CSV modules. data/module_categories.json
  schemaVersion 1 now accepts each `modules[]` item as either a
  string (implicit defaults: dir=name, script=name.ps1, csv
  auto-detected via *_list.csv glob) OR an object with explicit
  overrides: `{ name, dir?, script?, csv?, label? }`. This lets a
  single underlying module directory expose multiple logical
  entries with their own prompts and CSVs - the joke shell now
  surfaces operations that string form cannot represent.
  
  Nine object-form entries added across 4 modules:
    settings: local_user_create (-> local_user_config\local_user_config.ps1
              + local_user_list.csv), sysprep_main / sysprep_unattend /
              sysprep_setupcomplete (all -> sysprep_config\sysprep_config.ps1
              with sysprep_list / unattend_list / setupcomplete_list CSVs)
    cleanup : local_user_delete (-> local_user_config\local_user_delete.ps1,
              shares local_user_list.csv with create), destroy_history
              (-> history_destroyer\history_destroyer.ps1 + destroy_list.csv),
              destroy_ssid (-> history_destroyer\history_destroyer.ps1
              + ssid_list.csv)
    install : printer_driver_install (-> printer_driver_config\
              printer_driver_install.ps1), printer_register
              (-> printer_driver_config\printer_config.ps1 + printer_list.csv)
  
  This silently fixes two bugs from Phase 9a's string-only model:
  (1) `printer_driver_config` had no `printer_driver_config.ps1`
  so the verb never resolved to anything; (2) `local_user_delete.ps1`
  was completely unreachable from the shell.
  
  NEW lib/commands/categories.ps1: Resolve-ModuleEntry normalises
  both string and object forms into a uniform hashtable
  { Name; Dir; Script; Csv; Label; Category }. The exclusion list
  in lib/commands/module.ps1 still takes precedence.
  Find-ModuleEntryAcrossCategories searches every category when
  the dispatch path knows the name but not the category.
  Get-FabriqIosEntryName is the private accessor for the display
  name regardless of entry shape.
  
  lib/commands/module.ps1 updated: Find-ModulePath gained an
  optional -CategoryId so it honours per-entry Dir / Script
  overrides when scoped (and falls back to cross-category search
  otherwise). Get-ModuleCsvSchema gained matching -CategoryId
  and now returns ScriptPath in the result so downstream callers
  do not need a second Find-ModulePath round-trip. When an explicit
  csv override is declared but the file is missing on disk, schema
  is reported as unavailable (no silent substitution). String-form
  entries continue to auto-detect via *_list.csv glob.
  
  Enter-CategoryConfigMode now passes $cat.id to both Find-ModulePath
  and Get-ModuleCsvSchema so the right entry is resolved when the
  same name might exist across categories. Invoke-ModuleEphemeralRun
  reads $schema.ScriptPath instead of recomputing the path.
  
  VERSION bumped 0.2.0 -> 0.3.0 (MINOR: schema extension is a
  backward-compatible addition - all existing string entries
  continue to work unchanged). tests/_phase9b_smoke.ps1 NEW
  (82 assertions, all PASS) covers Resolve-ModuleEntry for both
  shapes, override resolution, cross-category search, dispatcher
  routing of object-form entries, prefix completion narrowing,
  and wrong-category rejection. tests/_phase9_smoke.ps1 updated
  to reflect new entry counts (cleanup 7->9, install 11->12).
  All phase smokes pass: 3=26, 4=17, 5=32, 6=41, 7=49, 9=74,
  9b=82 -> 321/321.

- apps/fabriq_ios/ Phase 9a: category-driven verb dispatch.
  Single (config-mod)# universe replaced with five
  category-specific verbs in (config)#:
    `module <name>`   -> (config-mod)#       settings (43 modules)
    `cleanup <name>`  -> (config-clean)#     cleanup (7 modules)
    `copy <name>`     -> (config-copy)#      copy (2 modules)
    `install <name>`  -> (config-install)#   install (11 modules)
    `script <name>`   -> (config-script)#    scripting (5 modules)
  Inside any of these the same `set <col> <val> [<col> <val>...]`
  / `add` / `show` / `exit` / `end` commands work - only the
  prompt suffix and the candidate module list change.
  
  NEW data/module_categories.json (schemaVersion 1): the single
  source of truth for the category-to-modules mapping. Each
  category declares `id`, `verb`, `promptSuffix`, `intro`, and a
  `modules[]` list. To reclassify or to remove "modules that don't
  work well via CLI", edit this file - no PowerShell change needed.
  
  NEW lib/commands/categories.ps1: JSON loader (cached) +
  Get-FabriqIosCategoryByVerb / Get-FabriqIosCategoryById /
  Get-CategoryModuleCompletion / Test-ModuleInCategory. The
  exclusion list in lib/commands/module.ps1 still takes precedence
  (modules listed in JSON but globally excluded are silently
  filtered out).
  
  ShellState gained CurrentCategoryId. lib/prompt.ps1 reads it
  from the bound state and looks up the matching promptSuffix on
  every render, so each (config-mod)/(config-clean)/(config-copy)/
  etc. mode shows the right prompt out of the box.
  
  GlobalConfig vocabulary expanded from
  ('hostname','interface','module','exit','end','help','?')
  to add 'cleanup','copy','install','script'. Each verb routes
  through Invoke-VerbModeEntry -> Enter-CategoryConfigMode, which
  validates the verb-to-category mapping AND that the supplied
  module name is listed under that category. Wrong-category
  invocations (e.g. `cleanup reg_hklm_config`) are rejected before
  any module-side work happens.
  
  G option (immediate strict): the `module` verb no longer accepts
  modules outside the settings category - this is a deliberate
  Phase 9 break. To run a cleanup module use `cleanup <name>`,
  not `module <name>`. Phase 6 / 7 tests updated accordingly
  (Enter-ModuleConfigMode renamed to Enter-CategoryConfigMode
  with -Verb parameter; "not found" wording for category mismatch
  changed to "is not in the '<category>' category").
  
  data/help_text.csv updated with 4 new GlobalConfig entries
  (cleanup / copy / install / script). VERSION bumped 0.1.0 -> 0.2.0
  (Phase 9 is a feature MINOR addition over the standalone Phase 8
  fork). tests/_phase9_smoke.ps1 NEW (69 assertions, all PASS)
  covers JSON loading, verb-to-category lookup, per-category
  filtering, mode entry per verb, prompt suffix variation,
  wrong-category rejection, parser abbreviations
  (cl/co/ins/s -> cleanup/copy/install/script).
  
  All five other phase smokes still pass:
  Phase 3=26, 4=17, 5=32, 6=41, 7=49, 9=69 -> 234/234.

- Fabriq_IOS.exe (NEW, top-level): standalone launcher for the
  fabriq_ios sub-project. Mirrors the Fabriq.exe pattern - tiny C#
  wrapper (dev/launcher/Launcher_IOS.cs + app_ios.manifest +
  build_ios.ps1), auto-elevates via UAC, runs `conhost.exe
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File
  apps\fabriq_ios\fabriq_ios.ps1` from the fabriq root. Reuses
  fabriq.ico. AssemblyVersion 0.1.0.0 mirroring fabriq_ios's own
  SemVer line. ~56 KB binary.
- apps/fabriq_ios/VERSION (NEW): independent SemVer for the joke
  shell sub-project (initial 0.1.0). Decoupled from kernel
  version. show version / show running-config now read this.

### Changed
- apps/fabriq_ios/: Phase 8 fork - established as a standalone
  sub-project. The fabriq_operator launch path is removed (the
  `[Fabriq IOS]` Quick Actions button is gone, FabriqApps dialog
  excludes fabriq_ios from auto-discovery), and the joke shell
  now boots only via Fabriq_IOS.exe at the fabriq root. The
  development tree stays at apps/fabriq_ios/ (same repo) but
  hostlist / workerlist / profile / fabriq-logging coupling is
  severed:
    - lib/parser.ps1 show subvocabularies dropped `host` and
      `hosts`. UserExec.show is now @('version','manifesto');
      PrivilegedExec.show is @('version','running-config',
      'profiles','modules','evidence','manifesto'). `show profiles`
      and `show evidence` are read-only informational displays
      (no execution / no writing).
    - lib/commands/show.ps1: removed Show-FabriqIosHost and
      Show-FabriqIosHosts. Show-FabriqIosVersion / -RunningConfig
      now use a new Get-FabriqIosVersion helper that reads
      apps/fabriq_ios/VERSION. show running-config dropped the
      `session worker <name>` line (workerlist coupling) and the
      `version <kernel>` line is now `version <fabriq_ios>`.
    - lib/commands/hostname.ps1: simplified Invoke-HostnameSelection
      (no hostlist lookup). Takes the name as a positional ad-hoc
      value, sets SELECTED_NEW_PCNAME directly with adhoc
      OldPCName / KanriNo when no host is bound, runs
      hostname_config. Get-HostnameCompletionFromHostlist removed.
    - lib/commands/ip_address.ps1: Invoke-IpAddressFromHostlist
      and Get-IpAddressCompletionFromHostlist removed. The only
      surviving form is the Phase-8-extended positional
      `ip address <ip> <mask> [<gw> [<dns1> [<dns2>]]]`.
    - lib/modes/interface_config.ps1: dropped the `ip address
      from-hostlist` branch and updated usage hint.
    - lib/completer.ps1: dropped `hostname` and `ip.address`
      Get-DynamicCompletion sources.
    - lib/dispatch.ps1: dropped Set-FabriqIosHostEnvironment,
      Find-HostlistRowByNewName, and the duplicate
      ConvertFrom-SubnetMaskToPrefix (canonical copy stays in
      lib/commands/ip_address.ps1). dispatch.ps1 now hosts only
      Invoke-FabriqIosModule.
  fabriq_ios.ps1 startup additionally shadows the fabriq logging
  functions (Initialize-ExecutionHistory / Write-ExecutionHistory /
  Add-ExecutionResult / Capture-ScreenEvidence /
  Initialize-EvidenceBasePath / etc.) at global scope with no-ops,
  so any module that accidentally calls them is silently dropped
  (defence in depth - the current dispatch path never calls them).
  Reads apps/fabriq_ios/VERSION into $script:FabriqIosVersion.
- apps/fabriq_operator/lib/dashboard_form.ps1: Quick Actions
  rearranged after [Fabriq IOS] removal. Front row now hosts
  [Open CSV Editor] / [Windows Update] / [Refabriq]; second row
  [System Launcher] / [And More...].
- apps/fabriq_operator/lib/apps_dialog.ps1: auto-discovery now
  also excludes fabriq_ios alongside fabriq_operator.
- apps/fabriq_operator/lib/dashboard_form.ps1: renamed
  Populate-ModuleGrid -> Update-ModuleGrid (PSScriptAnalyzer
  warning PSUseApprovedVerbs - "Populate" is unapproved, "Update"
  is approved).
- tests/_phase3_smoke.ps1, _phase4_smoke.ps1, _phase5_smoke.ps1:
  removed assertions for deleted hostlist-coupled functions and
  show subcommands. Phase 4 smoke rewritten to cover the
  ad-hoc hostname / 6-arg ip address forms.

- apps/fabriq_ios/: `(config-if)# ip address` extended to accept up
  to 5 positional args, allowing fully ad-hoc IP configuration
  without requiring a host to be bound. Previous form
  `<ip> <mask>` (Gateway / DNS still inherited from the bound host)
  remains. New trailing arguments are all optional:
    ip address from-hostlist                              (existing)
    ip address <ip> <mask>                                (existing)
    ip address <ip> <mask> <gw>                           (NEW)
    ip address <ip> <mask> <gw> <dns1>                    (NEW)
    ip address <ip> <mask> <gw> <dns1> <dns2>             (NEW)
  Invoke-IpAddressManual extended to accept Gateway / Dns1 / Dns2
  parameters and to seed an `(adhoc)` SELECTED_NEW_PCNAME identity
  (with $env:COMPUTERNAME for OldPCName, '0' for KanriNo) when no
  host is bound, so ipaddress_config still has display data even
  without prior `(config)# hostname <NewName>`. All env-var
  mutations remain saved/restored in finally. Use case: setting a
  freshly-thought-up IP that does not correspond to any hostlist
  row.

### Added
- apps/fabriq_ios/: Phase 7 implementation - ModuleConfig
  (config-mod)# mode for ephemeral module configuration. Cisco IOS
  semantics: `(config)# module <name>` enters (config-mod)#, and
  inside the mode `set <col1> <val1> <col2> <val2> ...` (or `add`
  alias) IMMEDIATELY runs the module with a single ephemeral row
  built from the column/value pairs. The existing <module>_list.csv
  on disk is NEVER touched - only an in-memory PSCustomObject is
  fed to the module via a path-matched override of
  Import-ModuleCsv (`Set-Item Function:Global:Import-ModuleCsv`
  with closure-captured ephemeral row + filename, restored in
  finally). Reads of unrelated CSVs (e.g. hostlist.csv) pass
  through to the real implementation.
  
  New file: lib/modes/module_config.ps1 (mode dispatcher).
  lib/commands/module.ps1 expanded with Get-ModuleCsvSchema
  (auto-discovers <prefix>_list.csv via glob - the naming convention
  drops the action suffix, e.g. reg_hklm_config -> reg_hklm_list.csv,
  app_config -> app_list.csv), Enter-ModuleConfigMode (validates
  module + schema before mode entry), Show-ModuleConfigSchema
  (Cisco-ish schema dump with preset.csv enum hints in [val|val]
  brackets), and Invoke-ModuleEphemeralRun (the override + dispatch
  + result-to-syslog mapping). lib/shell_state.ps1 gained
  ConfigModuleName / ConfigModuleSchema fields and the new
  GlobalConfig <-> ModuleConfig transition; lib/prompt.ps1 emits
  `fabriq(config-mod)#` for the new mode; lib/parser.ps1 vocabulary
  for ModuleConfig is set/add/show/exit/end/help/?;
  lib/completer.ps1 routes `set`/`add` Tab completion to the
  bound module's column names; data/help_text.csv adds 7 rows.
  
  Phase 6 immediate-run via `(config)# module <name>` is
  intentionally retired - the same verb now enters config-mod for
  ephemeral configuration. Modules without *_list.csv (e.g.
  evidence_config) cannot be ephemeral-configured and are rejected
  at mode entry. ENC: encrypted columns: not supported for set/add
  in v0.2 (would require Protect-FabriqValue public-API promotion);
  documented limitation. Default behaviour: Enabled column auto-
  defaults to '1' so most modules don't filter the ephemeral row
  out; FilterEnabled is honoured by the override; Segment is
  intentionally ignored (ephemeral intent overrides segment scoping).
  
  Internal API coupling: still just Invoke-FabriqIosModule +
  ModuleResult contract, plus the well-known PowerShell function-
  shadowing pattern (`Set-Item Function:Global:`). No KERNEL_API
  surface change. tests/_phase7_smoke.ps1 NEW (49 assertions, all
  PASS) covers schema lookup, mode transitions, vocab/prompt,
  pair-parsing reject paths, parser abbreviations (sh/se/a/ex/en),
  Tab completion delegating to schema, and the override mechanics
  (target-CSV intercepted, unrelated CSV passes through, restore
  on exit). Real module-execution leg validated manually on a
  test machine (not part of automated smoke).

  tests/_phase6_smoke.ps1 updated for new mode-entry semantics
  (40 assertions, all PASS).

### Changed
- apps/fabriq_ios/: `show running-config` body replaced with live
  `ipconfig /all` output. The previous artificial dump (constructed
  from SELECTED_* env vars at the moment of invocation) deviated
  from reality whenever the operator had not yet committed the
  selected host's settings to the OS, so its Cisco-style fidelity
  came at the cost of accuracy. New behaviour: keep the Cisco-style
  preamble (Building configuration... / Current configuration : ...
  / version / banner motd / Surkittinist comment) and footer
  (session worker / end), but emit ipconfig /all output verbatim
  between them. ipconfig is invoked directly (no PowerShell capture)
  so the console encoding handles locale-dependent text without
  mojibake on JP Windows. Code comment acknowledges the deliberate
  deviation from Cisco semantics (where running-config shows
  definitions, not runtime state) - joke aesthetic in the wrappers,
  honest body.

### Added
- apps/fabriq_operator/lib/quickactions_dialog.ps1 (NEW): "And More"
  sub-dialog (DataGridView pattern, mirrors apps_dialog.ps1 styling)
  with 4 entries that map onto existing main.ps1 switch cases:
    - Restart PC           -> Action="Restart"
    - Export History       -> Action="HistoryExport"
    - Regenerate Checklist -> Action="RegenerateChecklist"
    - FabriqApps           -> Action="AppsMode"
  Returns @{Action; AppName} which the dashboard form propagates
  upward as its own $result, so no new main.ps1 handlers are
  required for the items inside the dialog.
- apps/fabriq_operator/lib/dashboard_form.ps1: Settings tab Quick
  Actions section reorganised. Front row now hosts five high-frequency
  shortcuts plus a single "And More..." entry point:
    Row 1: [Open CSV Editor] [Windows Update]   [Fabriq IOS]
    Row 2: [Refabriq]        [System Launcher]  [And More...]
  Removed buttons (now under And More): Export History, Regenerate
  Checklist, Restart PC, FabriqApps. New direct button [Fabriq IOS]
  emits Action="LaunchApp" with AppName="fabriq_ios" (generic shortcut
  pattern, reusable for future direct-app buttons). $result hashtable
  gained AppName field. Visible-comment list of Action tokens updated.
- kernel/main.ps1: new switch case "LaunchApp" mirrors the in-process
  invocation pattern of "AppsMode" but bypasses Show-AppsDialog by
  resolving apps/<AppName>/<AppName>.ps1 directly from
  $guiSelection.AppName. Self-spawn logic inside the launched app
  (e.g. fabriq_ios.ps1's $env:FABRIQ_IOS_SUBPROCESS guard) still
  enforces subprocess isolation so the dashboard process is never
  contaminated. Internal-only change (KERNEL_API.md surface unchanged);
  PATCH-class influence on kernel/main.ps1, version-file bump deferred
  until next release instruction.
- apps/fabriq_ios/: Phase 6 implementation - `module <name>` command
  in GlobalConfig (`fabriq(config)#`) for single-module execution
  (profile execution intentionally not implemented per scope
  decision). New file lib/commands/module.ps1 hosts
  `Get-ModuleCompletionFromFilesystem` (auto-discovers
  modules/standard and modules/extended via the `<dir>/<dir>.ps1`
  convention, cached for the session), `Find-ModulePath` (standard
  -> extended fallback), and `Invoke-ModuleByName` (passphrase
  staging, dispatch via Phase 4's Invoke-FabriqIosModule, severity-
  mapped MODULE syslog). Parser vocabulary
  ('hostname','interface','module','exit','end','help','?'),
  completer dynamic source `'module'`, GlobalConfig dispatcher
  branch, help_text.csv row, and 5 new MODULE syslog templates
  (success / partial / skipped / cancelled / error) added to
  syslog_messages.csv. Excluded from listing / dispatch (6
  modules):
    - windows_update     (GUI-button-only, no module.csv)
    - test_error_module / test_harness_config (test scaffolding)
    - fabriq_app_launcher (recursive launcher)
    - hostname_config    (covered by `(config)# hostname <name>`)
    - ipaddress_config   (covered by `(config-if)# ip address ...`)
  Internal API coupling unchanged (still just Invoke-FabriqIosModule
  + ModuleResult contract). Tests/_phase6_smoke.ps1 (36 assertions,
  all PASS) covers vocab / discovery / exclusion enforcement /
  parser abbreviation (`mod` -> `module`) / dispatcher reject paths
  / completion filtering. Actual module execution validated by
  manual test on a target machine.

### Fixed
- apps/fabriq_ios/: prompt did not update on entry to Global Config
  / Interface Config modes - `fabriq(config)#` and
  `fabriq(config-if)#` never appeared, with the prompt freezing on
  the prior `#`. The expected prompt only flashed momentarily when
  the user pressed `?` (because the `?` handler ends with
  `[...PSConsoleReadLine]::InvokePrompt()` which forces a re-invoke
  of the prompt function). Root cause: PSConsoleReadLine.ReadLine()
  does NOT invoke the global `prompt` function when called
  programmatically - prompt rendering is normally the PowerShell
  Console host's responsibility, and our subprocess REPL bypasses
  the host's main loop entirely. The `Set-Item Function:\global:prompt`
  override therefore only mattered for InvokePrompt() calls inside
  PSReadLine key handlers, which is why the prompt only refreshed
  on Tab/`?` press. UserExec / PrivilegedExec branches happened to
  appear correctly because Read-Host -AsSecureString during
  `enable` re-engaged the host UI subsystem and incidentally
  rendered the next prompt; pure dispatch paths (configure
  terminal, interface, end) never triggered that side-effect.
  Fix: render the prompt explicitly with [Console]::Write inside
  the REPL loop just before each PSConsoleReadLine.ReadLine() call.
  Kept the global prompt function so Tab/`?` handlers'
  InvokePrompt() still re-renders with the correct mode.
- apps/fabriq_ios/: `?` help handler still overlapped help output
  with the redrawn prompt+buffer even after switching to
  `[Console]::WriteLine` + Out.Flush - InvokePrompt's anchor /
  buffer-redraw step proved unreliable in our custom REPL setup
  (where the prompt is rendered manually before each ReadLine,
  not by the host). Replaced the in-handler InvokePrompt approach
  entirely: the `?` handler now captures the current buffer text
  into `$global:_FabriqIosPendingHelpRequest` /
  `$global:_FabriqIosPendingHelpBuffer` and calls AcceptLine so
  ReadLine returns immediately. The REPL loop in fabriq_ios.ps1
  detects the pending-help flag, prints the help block via the
  same Write-Host path that `show modules` uses (which the user
  has confirmed renders cleanly), and `continue`s to the next loop
  iteration. The next iteration's manual `[Console]::Write` of the
  prompt then naturally lands below the help, matching Cisco IOS
  layout. Side effect: the typed buffer is cleared after `?`
  (Cisco preserves it), but the original line is submitted via
  AcceptLine so PSReadLine adds it to history - the user can recall
  with Up arrow if they want to continue editing.
- apps/fabriq_ios/: `show running-config` layout deviated from
  Cisco IOS in three places: (1) the `Current configuration : ! Surkittinist artefact`
  header concatenated the byte-count line with a comment instead of
  putting the comment on its own `!` line; (2) `ip default-gateway`
  and `ip name-server` were emitted *inside* the `interface` block
  with one space of indentation, but in real Cisco IOS those are
  global config commands and belong at the top level; (3) multiple
  DNS servers shared a single space-delimited `ip name-server` line
  rather than one server per line. Also `manifesto-banner ^C ...`
  was a fabricated banner type - real Cisco IOS only has motd /
  login / exec / incoming / slip-ppp. Refactored
  Show-FabriqIosRunningConfig to assemble the body as a list,
  compute the byte count via UTF8.GetByteCount, render
  `Current configuration : <N> bytes` followed by the body verbatim,
  switch to `banner motd ^C ... ^C` (real Cisco syntax with
  Surkittinist body preserved), and emit ip default-gateway /
  ip name-server at the top level with one server per line. Smoke
  test updated: `manifesto-banner` regex -> `banner motd`.
  inserted *all* candidates space-joined (e.g. typing `hostname `
  + Tab inserted "NEW-PC-01 NEW-PC-02 NEW-PC-03 " in one go) instead
  of extending to the common prefix Cisco-style. Cause: the Tab
  handler wrapped Get-FabriqIosCompletion's output with `@(...)`
  while the function returns `,$arr` (1-element wrapping). The
  outer `@(...)` therefore yielded a 1-element array containing the
  inner candidate array, so `$candidates.Count -eq 1` was true,
  the single-candidate branch fired, and `$candidates[0] + ' '`
  coerced the inner array to a `$OFS`-joined string before
  inserting. Removed the @() wrap on the two
  `$candidates = Get-FabriqIosCompletion ...` call sites in
  completer.ps1 (Tab and ? handlers). Common-prefix extension and
  list-display behaviour now match Cisco IOS: first Tab extends to
  the longest unique prefix; a second Tab when no extension is
  possible shows the candidate list and re-prompts.
- apps/fabriq_ios/: shared shell-state container moved from
  `$script:FabriqIosShellState` to `$global:_FabriqIosShellState`
  so the prompt scriptblock and Tab/`?` handlers observe the same
  hashtable across the dot-source boundary between fabriq_ios.ps1
  and lib/completer.ps1. (Prerequisite for the prompt fix above;
  alone this was insufficient because of the deeper PSReadLine
  invocation issue.)

### Added
- apps/fabriq_ios/: NEW joke shell (Cisco IOS-style overlay).
  Phase 1 skeleton: directory layout + function signatures + data
  CSVs (syslog_messages / help_text / version_banner). Self-spawning
  subprocess isolation (`$env:FABRIQ_IOS_SUBPROCESS` sentinel +
  `Start-Process powershell.exe -NoProfile -File ... -Wait`)
  prevents PSReadLine handler / env var / global state leakage when
  launched in-process via fabriq_operator's [FabriqApps] dialog
  (`& $appResult.AppPath` at kernel/main.ps1:1340). Auto-discovered
  by apps_dialog.ps1 -- no CSV registration required. Implementation
  bodies stubbed with `throw 'Not implemented: ...'`; Pester tests
  are `-Skip` placeholders. Future mutation phase will couple to
  KERNEL_API.md §6 internal symbols (`Invoke-BatchExecution`,
  `Initialize-ModuleSystem`, `Resolve-ProfileModules`,
  `Test-MasterPassphrase`); coupling acknowledged in app README.
  Kernel / KERNEL_API.md / KERNEL_VERSION / modules unchanged.
- apps/fabriq_ios/: Phase 5 implementation (PSReadLine completion -
  v0.1 acceptance criteria complete):
    - lib/completer.ps1: full implementation. `Get-FabriqIosCompletion`
      is a pure function (cursor position -> candidate string array)
      driven by Get-FabriqIosCommandVocabulary +
      Get-FabriqIosSubVocabulary + Get-DynamicCompletion (which
      dispatches to hostlist / NetAdapter / IP completion sources).
      `Get-CommonPrefix` enables progressive Tab completion. Tab
      handler: single candidate -> insert + space; multiple
      candidates with shared prefix -> extend to common prefix; no
      shared prefix -> list candidates and re-render prompt.
      `?` handler: empty buffer -> mode help; non-empty buffer ->
      contextual candidates list; both then re-render prompt.
    - fabriq_ios.ps1: `Initialize-FabriqIos` now imports PSReadLine
      and throws if unavailable. `Start-FabriqIosShell` switches
      from `Read-Host` (which bypasses PSReadLine in PS 5.1) to
      `[Microsoft.PowerShell.PSConsoleReadLine]::ReadLine($host.Runspace,
      $ExecutionContext)` and overrides `global:prompt` to render
      the mode-aware Cisco-style prompt. Subprocess isolation
      ensures the prompt override and PSReadLine handlers vanish
      with the child process.
    - tests/completer.tests.ps1: un-Skipped, real Pester assertions
      for command vocabulary / prefix filter / subcommand expansion
      / dynamic sources / Get-CommonPrefix.
    - tests/_phase5_smoke.ps1 (NEW): 28-assertion smoke covering
      every completion path; PSReadLine integration is verified
      manually in interactive REPL.
  SPEC v0.1 acceptance criteria checklist now fully met. Phase 4's
  `Get-*Completion*` purely-data helpers are now wired into the
  Tab and `?` keys.
- apps/fabriq_ios/: Phase 4 implementation (mutation - real
  hostname / IP address dispatch through fabriq modules):
    - lib/dispatch.ps1 (NEW): minimal local dispatcher
      `Invoke-FabriqIosModule` reproduces just enough of
      kernel/main.ps1's Invoke-KittingScript to run a single module
      script and capture its ModuleResult (we cannot dot-source
      main.ps1 because that would launch a second fabriq_operator
      GUI inside the isolated subprocess). Also hosts
      `Set-FabriqIosHostEnvironment` (mirror of main.ps1's
      Set-SelectedHostEnvironment, plaintext-only since
      Import-ModuleCsv has already decrypted ENC: cells),
      `Find-HostlistRowByNewName`, and `ConvertFrom-SubnetMaskToPrefix`.
    - lib/commands/hostname.ps1: Invoke-HostnameSelection looks up
      the hostlist row by NewPCName, sets SELECTED_* env vars,
      runs modules/standard/hostname_config/hostname_config.ps1
      via Invoke-FabriqIosModule, emits HOSTNAME/success +
      HOSTNAME/reboot_required syslog on success or HOSTNAME/refused
      on Error/missing-row. Get-HostnameCompletionFromHostlist
      returns NewPCName values (used by Phase 5 PSReadLine wiring).
    - lib/commands/ip_address.ps1: Invoke-IpAddressFromHostlist
      runs modules/standard/ipaddress_config/ipaddress_config.ps1
      against the currently bound SELECTED_* host context and emits
      the three-line whispered/gateway/dns syslog on success.
      Invoke-IpAddressManual overrides SELECTED_ETH_IP/SUBNET with
      operator-supplied values for the duration of the call (env
      restore in finally). Get-IpAddressCompletionFromHostlist
      returns the literal 'from-hostlist' shortcut plus the bound
      Ethernet/WiFi IPs.
    - lib/commands/interface.ps1: Get-InterfaceCompletionFromAdapters
      enumerates Get-NetAdapter -Physical (active) InterfaceAlias
      values; Japanese aliases are preserved.
    - lib/modes/global_config.ps1: hostname stub replaced with
      Invoke-HostnameSelection.
    - lib/modes/interface_config.ps1: ip address stub replaced with
      Invoke-IpAddressFromHostlist (2 args) / Invoke-IpAddressManual
      (3 args) routing.
    - fabriq_ios.ps1: sets `$global:AutoPilotMode = $true` and
      `$global:AutoPilotWaitSec = 0` so module-level
      Confirm-ModuleExecution / Wait-KeyPress prompts auto-yes -
      the act of typing the command in the REPL is the
      confirmation, matching Cisco IOS UX. Adds lib/dispatch.ps1
      to the dot-source list.
  Internal API coupling expanded (KERNEL_API.md §6, accepted): the
  ModuleResult contract (§5), `$global:_LastModuleResult` fallback,
  `$global:AutoPilotMode` / `$global:AutoPilotWaitSec` flags, and
  the Invoke-KittingScript dispatch pattern (locally re-implemented).
  Evidence capture and execution-history writes are intentionally
  NOT performed by fabriq_ios v0.1 - the joke shell stays out of
  the audit trail. Documented as a v0.2 candidate.
- apps/fabriq_ios/: Phase 3 implementation (REPL + read-only show
  commands, no mutating kernel calls):
    - fabriq_ios.ps1: real `Start-FabriqIosShell` REPL loop with
      mode-aware prompt, '?'/'help' fast-path, error display,
      try/catch around dispatchers. `Show-FabriqIosHelp` reads
      data/help_text.csv (cached).
    - lib/modes/{user_exec,privileged_exec,global_config,interface_config}.ps1:
      mode dispatchers wired to Invoke-Enable/Invoke-Disable,
      Invoke-ShowCommand, Set-ShellMode, and stub markers for
      Phase 4 mutation commands (hostname/ip address).
    - lib/commands/show.ps1: implemented Invoke-ShowCommand router
      and 8 show commands (version/host/hosts/profiles/modules/
      evidence/manifesto/running-config). 'show running-config'
      emits Cisco-style '!' commented dump from SELECTED_*
      environment variables; 'show manifesto' emits a poetic syslog
      and points to the operator dashboard for the GUI manifesto
      (kernel/ps1/manifesto.ps1 is a WinForms viewer, unsuitable
      for the terminal). 'show hosts' uses Import-ModuleCsv with
      $global:FabriqMasterPassphrase set/restored around the call
      so ENC: cells decrypt only when the passphrase is set.
    - lib/commands/enable_disable.ps1: Invoke-Enable validates via
      Test-MasterPassphrase against
      kernel/txt/passphrase_verify.txt; on success it stores the
      plaintext in State.Passphrase and transitions to
      PrivilegedExec with a poetic seance_begins syslog. Failure
      emits passphrase_refused and stays in UserExec.
    - lib/commands/interface.ps1: Set-FabriqIosCurrentInterface
      stores alias and transitions to InterfaceConfig with an
      INTERFACE/opened syslog.
    - data/help_text.csv: added rows for help/? in every mode (now
      23 rows covering all 4 mode vocabularies).
  Internal API usage (KERNEL_API.md §6, accepted coupling):
  Test-MasterPassphrase, Import-ModuleCsv, Show-Info / Show-Warning
  (transitively via Import-ModuleCsv).
  Phase 3 explicitly does NOT mutate any system state - hostname /
  ip address / reload commands are stubbed with '% Phase 3 stub:'
  messages or performative-only behaviour.
  Kernel / KERNEL_API.md / KERNEL_VERSION / modules unchanged.
- apps/fabriq_ios/: Phase 2 implementation (pure-logic layer, no
  kernel calls yet):
    - shell_state.ps1: Set-ShellMode with mode-transition table
      (UserExec/PrivilegedExec/GlobalConfig/InterfaceConfig).
    - parser.ps1: tokenization (quoted-arg + Japanese-alias aware),
      Cisco-style prefix-uniqueness expansion (e.g. 'conf t' ->
      'configure terminal', 'sh ru' -> 'show running-config'),
      exact-match precedence to disambiguate 'host' vs 'hosts'.
      Helpers: Get-FabriqIosCommandVocabulary,
      Get-FabriqIosSubVocabulary, Resolve-Token.
    - prompt.ps1: 4-mode prompt builder.
    - syslog.ps1: Cisco-format timestamp ('*Apr 29 14:23:01.234',
      locale-independent month abbreviation), CSV template lookup
      with caching, placeholder substitution, severity-based
      coloring. Refactored to expose `Format-FabriqIosSyslogLine`
      pure function for testability.
  Added Pester suites: shell_state.tests.ps1, prompt.tests.ps1,
  syslog.tests.ps1; un-Skipped parser.tests.ps1.
  Kernel / KERNEL_API.md / KERNEL_VERSION / modules unchanged.
- .gitignore に例外行を追加: `!/Fabriq.exe`、
  `!/modules/standard/printer_driver_config/tools/7z.exe`、
  `!/modules/standard/printer_driver_config/tools/7z.dll`。
  従来 `*.exe` / `*.dll` で全除外していた 3 つの同梱バイナリを
  リポジトリ管理対象に昇格（クローンだけで printer_driver_config が
  動作可能に、Fabriq ランチャーも GitHub 経由で配布可能に）
- Fabriq.exe をリポジトリで管理開始（自社ランチャー、ソースは
  dev/launcher/Launcher.cs。標準 System.* のみ依存で第三者
  ライブラリなし）
- modules/standard/printer_driver_config/tools/7z.exe と 7z.dll を
  リポジトリで管理開始（7-Zip 25.01 (x64) 同梱、SHA-256 は
  THIRD_PARTY_NOTICES.md に明記）
- THIRD_PARTY_NOTICES.md（リポジトリ root に新規）: サードパーティ
  同梱物のアトリビューション・ライセンス概要を一元化。現状は 7-Zip
  25.01 (x64) のみ（modules/standard/printer_driver_config/tools/
  配下の 7z.exe / 7z.dll）。同梱バイナリの SHA-256・公式 URL・
  ソースコード入手先・unRAR 制限を明記
- LICENSES/LGPL-2.1.txt（新規）: GNU LGPL v2.1 全文（FSF 公式から
  取得した verbatim コピー）。LGPL v2.1 第 1-2 条が要求する
  「ライセンスのコピーの同梱」義務に対応
- LICENSES/7-Zip-license.txt（新規）: 7-Zip 公式 license.txt の
  verbatim コピー（GNU LGPL / BSD 3-clause / BSD 2-clause / unRAR
  制限の組み合わせを明文化した一次ライセンス文書）
- modules/standard/printer_driver_config/tools/README-license.txt
  （新規）: バイナリ配置場所での attribution。tools/ を切り出して
  別ロケーションに持ち出した場合に表示が伴走するための副次表示
- README.md「サードパーティ同梱物」節（新規）: ルート
  THIRD_PARTY_NOTICES.md への入口リンクを追加
- dev/verify_comments_only.ps1: 新規追加。.ps1 ファイルの変更が
  「コメントのみ」であることを PowerShell parser の AST トークン
  比較で機械的に証明するための検証ツール。日本語コメントを英語に
  一掃する作業の安全装置として導入。Mode 1（任意 2 パス比較）と
  Mode 2（working tree vs git HEAD 比較）をサポート

### Changed
- modules/standard/printer_driver_config/Guide.txt: tools/ 配下の
  7z.exe / 7z.dll が同梱済みである旨に書き換え（従来は「ユーザーが
  配置」と記述されていたが実態と乖離）。差し替え時の更新箇所
  （README-license.txt と THIRD_PARTY_NOTICES.md のバージョン・
  SHA-256）も明示
- dev/template/_template_script.ps1: コメントを日本語から英語へ
  全面置換（41 行）。新規モジュールの種ファイルなので最優先で
  整理。dev/verify_comments_only.ps1 と sed-based code-strip diff
  の二系統で「コードトークン不変・コメントのみ変更」を確認済み
- kernel/common.ps1: コメントを日本語から英語へ全面置換（29 行の
  単行コメント + 4 ブロック分の Comment-Based Help 記述）。
  Comment-Based Help の `.SYNOPSIS` / `.DESCRIPTION` / `.PARAMETER`
  等の dot-keyword は不変保持。runtime に必要な日本語ロケール
  エラー検出文字列（`'used by another process|別のプロセス'`）は
  機能コードのため残置。AST verifier PASS（13606 トークン一致）
- kernel/main.ps1: コメントを日本語から英語へ全面置換（6 行）。
  sed-based code-strip diff: IDENTICAL（block コメントなし）
- modules/extended/manual_kitting_assistant: コメントを日本語から
  英語へ全面置換（48 行）。Phase 3 着手 1 ファイル目。
  C# here-string（@'...'@）内部の `//` コメントと UI 用文字列
  リテラル（ボタンラベル、MessageBox メッセージ等）は機能コード
  のため不変保持。sed code-strip diff: IDENTICAL
- modules/extended/history_destroyer: コメントを日本語から英語へ
  全面置換（47 行）。sed code-strip diff: IDENTICAL
- modules/standard/sysprep_config: コメントを日本語から英語へ全面
  置換（47 行）。sed code-strip diff: IDENTICAL
- modules/standard/bitlocker_config/bitlocker_await: コメントを
  日本語から英語へ全面置換（27 行）。sed code-strip diff: IDENTICAL
- modules/standard/driver_config/driver_import_config: コメントを
  日本語から英語へ全面置換（22 行）。sed code-strip diff: IDENTICAL
- modules/extended/script_looper: コメントを日本語から英語へ全面
  置換（20 行）。sed code-strip diff: IDENTICAL
- Phase 3 batch 2-4 (16 ファイル): odt_install / odt_download /
  local_user_setup / driver_export_config / restore_point /
  generic_process_runner / bitlocker_disable / taskbar_config /
  spi_config / process_killer / kernel/ps1/status_monitor /
  export_app_associations / default_app_config / browser_addon_config /
  ssid_config / log_uploader のコメントを日本語から英語へ翻訳。
  string literal 内の機能コード（UI text / 正規表現マッチ /
  Write-Log メッセージ / 技術エビデンス byte 列）は不変保持。
  Phase 3 全 22 ファイル完了
- 残存日本語ファイル 10 件はすべて機能コード扱い（不変保持）:
  ssid_config / common.ps1 / evidence_config / printer_driver_install /
  odt_install / odt_download / local_user_setup /
  manual_kitting_assistant / firewall_rule_import /
  firewall_rule_export。それぞれ regex match パターン、UI 文字列
  リテラル、Write-Log メッセージ、または UTF-8/CP932 mojibake の
  技術エビデンスとしての日本語であり、コメントのみ変更ポリシーの
  対象外
- Phase 3 全体で計 ~440 行のコメントを翻訳。Phase 1 (template) +
  Phase 2 (kernel/common + main) + Phase 3 (modules/apps) で
  日本語コメント残ゼロ達成（`feedback_scripts_english_only.md`
  ポリシー準拠）

## [3.0.0] - 2026-04-29

### Removed (BREAKING)
- kernel: 特殊マーカー 4 種を削除: `__SHUTDOWN__` / `__PAUSE__` /
  `__STOPLOG__` / `__STARTLOG__`
  - 公開 API surface の破壊的変更（KERNEL_API.md §4.2）。次期 MAJOR
    （3.0.0 候補）に向けた整理
  - 削除理由: 実運用での参照ゼロまたは唯一の使用箇所も廃止済み
    （`__SHUTDOWN__` は profiles/Master_Pre01.csv のみ使用 → 同時削除）。
    fabriq_studio のマーカーパレットでも既に除外されており、UX 上は
    事実上 deprecated だった
  - kernel/main.ps1: 4 つのハンドラブロック（約 75 行）削除
  - kernel/common.ps1: `$specialMarkers` ハッシュから 4 エントリ削除
    （6 → 2）、`Show-BatchConfirmation` の `$isSpecial` 検出を 6 フラグ
    から 2 フラグに簡素化
  - kernel/KERNEL_API.md: §4.2 表から 4 エントリ削除、§8 に
    [Unreleased] セクション追加（次期 MAJOR 候補の破壊的変更を記録）
  - profiles/Master_Pre01.csv: `__SHUTDOWN__` 行を削除（driver_export
    のみの 1 行プロファイルに変更）
  - kernel/common.ps1: `Invoke-CountdownShutdown` 関数（15 行）削除。
    `__SHUTDOWN__` の唯一の呼び出し元だったためデッドコード化。
    KERNEL_API.md §6 内部 API 一覧からも除去
  - 互換性: 削除済みマーカーを含む旧プロファイルは `$invalidPaths` 経由
    で「module not found」warning に降格、kernel はクラッシュせず他
    モジュールの実行を継続する（graceful degradation）

### Removed
- modules/extended/edge_config: 削除（Edge プロファイルの robocopy /MIR
  バックアップ/復元。プロファイル参照ゼロ・コード依存ゼロを確認の上、
  現場固有度が高すぎるためフレームワークから除去）
- modules/extended/heif_config: 削除（HEIF/HEVC AppxBundle 同梱モジュール。
  プロファイル参照ゼロ・コード依存ゼロを確認の上、使用頻度が低すぎる
  ためフレームワークから除去。約 27MB の同梱バイナリも除去）
- apps/99_old/: 削除（autokey_recipe_editor / digital_gyotaq_editor /
  profile_editor / registry_collection_app の退役 GUI アプリ群。
  target_apps.csv からの参照ゼロを確認）
- kernel/csv/categories.csv: heif_config 削除に伴い孤児化した
  `Media Codec,120` 行を除去
- README.md: Extended 一覧から edge_config / heif_config 行と
  `Media Codec` カテゴリを除去。モジュール数 73 → 71、Extended 16 → 14
  に更新

### Changed
- modules/standard/fabriq_app_launcher: Guide.txt の記載例を退役 GUI
  アプリ（autokey_recipe_editor / digital_gyotaq_editor）から現存する
  apps/ 配下のもの（winget_gui / storeapp_editor / local_user_setup）に
  差し替え
- modules/standard/evidence_config: VERSION 1.4.0 → **1.5.0**
  - **§22 Office License を 4 段構成に拡張**（22a C2R / 22b OSPP /
    22c vNext per-user / 22d 自動解釈）。M365 subscription 環境で
    OSPP が誤って "NOTIFICATIONS / 0xC004F009 Grace expired" を
    返す既知挙動に対し、vNext per-user license file を権威ある情報源
    として併走させ、納品物に正しい LICENSED 判定を出せるようにした
  - **新規ファイル: `22_OfficeVnextLicenses.csv`**（manifest files[] に
    追加）
    - `C:\Users\*\AppData\Local\Microsoft\Office\Licenses\<Category>\
      <NumericFilename>` 全プロファイル横断走査
    - UTF-16LE → 外側 JSON → Base64 内側 JSON のデコード経路を実装
      （`Read-VnextLicenseFile` ヘルパ関数）
    - 列: UserProfile / Category / LicenseFile / LicenseType /
           ProductReleaseId / Status / IsTrial / Beneficiary /
           LicenseId / Acid / TenantId / UserId / HardwareIdBound /
           NotBefore / NotAfter / ParseStatus
    - 秘密鍵 / Signature 生 / RenewalToken 生は **出力しない**
      （HardwareIdBound は (present) フラグのみ）
  - **subscription SKU 自動検出**（`Test-OfficeSubscriptionSku`）:
    `O365*Retail` / `M365*Retail` / `O365EduCloudRetail` /
    `OneNoteFreeRetail` パターン
  - **manifest §22 status の解釈ロジック更新**:
    - subscription 検出 + Provisioned vNext あり → **Success**
    - subscription 検出 + vNext 0 件 → **Partial**
      （reason="M365 subscription installed but no Provisioned vNext
      license found (end-user sign-in pending)"）
    - VL/買い切り + OSPP Grace/Notifications → **Failed**
      （reason に検出された ProductReleaseIds 含む）
    - VL/買い切り + OSPP Licensed → **Success**
    - Office 未インストール → **Success**（既存挙動、テキストのみ）
  - 既存の 22a / 22b 出力は完全に保持。subscription 環境でも OSPP raw
    出力を残すことで audit 監査人が両系統を確認できる
  - kernel 不変、KERNEL_API §10 不変、REQUIRES_KERNEL 不変
    （`[System.Text.Encoding]::Unicode` / `[Convert]::FromBase64String` /
    `ConvertFrom-Json` は .NET / PowerShell 標準）

### Added
- modules/standard/evidence_config: VERSION 1.3.0 → **1.4.0**
  - **§23 Security Baseline** 新規追加（`23_SecurityBaseline.txt`）
    - TPM (`Get-Tpm`)、Secure Boot (`Confirm-SecureBootUEFI`)、
      VBS / HVCI / Credential Guard (`Win32_DeviceGuard`)、
      LSA Protection (`RunAsPPL` / `RunAsPPLBoot`)、
      BIOS / Firmware (`Win32_BIOS`) を統合
    - 各 probe は inner try/catch で個別退避し、1 つの失敗が
      section 全体を落とさない設計（取得できたものだけ記録）
  - **§24 Group Policy Report** 新規追加（`24_GroupPolicy.html` +
    `24_GroupPolicySummary.txt`）
    - `gpresult /h` の HTML 生成（コンピュータ側 + ユーザー側 RSoP）
    - サマリ TXT に HTML サイズ・ドメイン参加状態・実行ユーザーを記録
    - 実行ユーザー側 RSoP は kitting プロファイルユーザー視点である
      ことを Guide.txt に明記
    - **`gpresult /h` の 127 文字パス制限** を回避するため、`$env:TEMP`
      に短いランダム名で出力した後 Move-Item で本来の evidence パスへ
      移動する 2 段階処理を採用（evidence ディレクトリ名 = timestamp +
      PC名 + UUID で容易に 127 文字を超えるため）
  - **§25 Certificates** 新規追加（`25_Certificates.csv`）
    - LocalMachine\My / LocalMachine\Root / LocalMachine\CA /
      CurrentUser\My の 4 ストアを Store 列で統合した単一 CSV
    - 列: Store / Subject / Issuer / Thumbprint / NotBefore / NotAfter /
      HasPrivateKey / EnhancedKeyUsageList / FriendlyName / SerialNumber
    - 秘密鍵そのものは決して出力せず、HasPrivateKey フラグのみ記録
  - **§26 Battery Report** 新規追加（`26_BatteryReport.html`）
    - `powercfg /batteryreport` の HTML 生成
    - 受入検査の初期バッテリ容量証跡用
    - バッテリ非搭載（`Win32_Battery` 0 件）時は **Skipped**
      （reason="No battery present"）
  - manifest.json の sectionCount: 23 → **27** に増加
  - kernel/EVIDENCE_MANIFEST.md schemaVersion=1 内での後方互換な
    section 追加。kernel 不変、KERNEL_API §10 不変、REQUIRES_KERNEL
    不変（2.0.0 baseline のまま）
  - Min Kernel API: 2.0.0（baseline）。新規依存は Windows / PowerShell
    標準 cmdlet のみ（Get-Tpm / Confirm-SecureBootUEFI / gpresult /
    powercfg / Get-ChildItem Cert:）

## [2.2.2] - 2026-04-25

### Added
- kernel: **§10 Evidence Manifest 公開契約**を新設
  ([kernel/EVIDENCE_MANIFEST.md](kernel/EVIDENCE_MANIFEST.md), schemaVersion=1)
  - `evidence_config` v1.3.0 以降が `pc_information/<dir>/manifest.json` を
    出力。各セクションの `{ id, title, files, status, reason, elapsedMs }` +
    `summary` を機械可読形式で記録
  - 外部 evidence consumer ツール（fabriq_evidence_manager 等）が
    前方互換にパースするための正式契約
  - status enum: Success / Skipped / Failed / Partial の 4 値
  - manifest 不在の旧 evidence は外部ツール側でファイル列挙ベースに
    フォールバックする責任を明記（後方互換）
  - 公開 API §10 として KERNEL_API.md に追加（schemaVersion 1 を真実源とし、
    破壊的変更時は schemaVersion 昇格、後方互換な追加は schemaVersion=1 内で許容）
- modules/standard/evidence_config: VERSION 1.2.0 → **1.3.0**
  - 各セクションに Id を付与し、Section オブジェクト
    `{ id, title, files, status, reason, elapsedMs }` を逐次 `$script:ManifestSections`
    に蓄積
  - 完了時に `Write-EvidenceManifest` で manifest.json を atomic 書き出し
    （既存 manifest は manifest.json.bak に 1 世代 rotate）
  - 新ヘルパー関数: `Add-SectionFile`（ファイル登録）/
    `Close-Section`（セクション完了 + manifest 追加）/ `Write-EvidenceManifest`
  - `Start-Section` に `-Id` 引数追加、Stopwatch + ファイル列追跡を内部実装
  - §7 Printers が「プリンタ未インストール」のとき Skipped として記録
  - §14 Server 機能が Client OS で実行されたとき Skipped として記録
  - §18 Defender が利用不可（3rd-party AV 等）のとき Skipped として記録
  - §10 Serial が canonical 不可のとき Failed として記録
  - 既存の console ログ・CSV・テキスト出力・`New-BatchResult` 集計には影響なし
- kernel: KERNEL_VERSION 2.2.1 → **2.2.2**（§10 公開 API 追加に伴う MINOR 昇格）

## [2.2.1] - 2026-04-25

### Changed
- kernel/main.ps1 + kernel/common.ps1: Profile 経過時間トラッキングを
  `ElapsedSeconds` 累積方式から **`ProfileStartTime` 絶対時刻方式** に
  簡素化。**`__RESTART__` を含む profile 実行で表示される elapsed time
  が実 wall clock と一致するように修正**
  - 旧方式: 各 cycle で `(now - batchStart) + PriorElapsedSeconds` を
    再帰的に累積し resume_state.json に running sum として保存。
    結果として `Invoke-CountdownRestart` カウントダウン + Windows reboot
    + autologin + fabriq 起動再初期化（合計 1 restart あたり 1〜5 分）
    が **計測対象から漏れる** → 表示 elapsed が実時間より短い
  - 新方式: 最初の `Invoke-BatchExecution` 開始時刻を `ProfileStartTime`
    として保存し、終端で `(Get-Date) - $ProfileStartTime` の単純減算で
    elapsed を求める。reboot 中の経過時間が自然に含まれる。多段 restart
    でも累積誤差なし（純粋な timestamp 算術）
  - 後方互換: `Save-ResumeState` の param `-ElapsedSeconds` を
    `-ProfileStartTime` に置換。resume_state.json schema は
    `ElapsedSeconds: <double>` から `ProfileStartTime: <ISO 8601 string>`
    に変更。旧フォーマット（`ElapsedSeconds` のみ）の resume_state.json
    を読んだ場合は warning を出して resume 後の経過のみ計測（kitting
    flow 自体は完走）。fabriq update / rollback の in-flight 遷移を
    防御
  - 影響範囲: 内部実装変更のみ、公開 API（KERNEL_API.md §1〜§5）不変。
    `Save-ResumeState` は §6 内部実装。`resume_state.json` も §6 内部
    artifact で外部 consumer 契約なし。モジュール側への波及ゼロ
  - 修正規模: 削除 ~10 行、追加 ~20 行（fallback warning 含む）。
    純粋に簡素化方向

### Added
- modules/standard/temp_ipaddress_config: **NEW** モジュール。
  顧客現場で本番 IP がまだ旧 PC で使用中の状況に、CSV プールから未使用
  IP を自動検出して NIC に付与する一時 IP 割当モジュール。
  VERSION=`0.1.0`、REQUIRES_KERNEL=`2.0.0`（Min Kernel API = 2.0.0、
  KERNEL_API §1〜§5 baseline のみ使用）
  - Order=11、Network カテゴリ
  - 11 列 CSV: Enabled / IPAddress / SubnetPrefix / Gateway / DNS1 / DNS2 /
    DNS3 / AdapterPattern（`ipv6_config` 同方式の wildcard）/ Description /
    Segment
  - GUI ベース作業者選択（probe ベースの自動選択は採用せず）:
    - **理由**: probe（ICMP/ARP）は送信元 IP が必要で、真新しい kitting
      PC（IP 未取得）では一切機能しない。また切断中 PC が後で再接続する
      collision は probe では原理的に検出不能。これらの制約を honest に
      受け入れ、作業者の状況把握 + 口頭調整 + Windows DAD を組み合わせる
      設計とした
    - **WinForms ダイアログ**: AutoPilot mode に関わらず必ず modal 表示。
      pool 一覧（IP / Prefix / Gateway / Description / Status）を表示、
      [CURRENT] / [DUPLICATE] マーカーで状況提示。作業者が選択して [Assign]
    - **Sticky**: 現 NIC IP が pool 内なら GUI で初期選択（Enter で keep
      可能、別 IP 選択で reassignment）
    - **DAD 検証**: assignment 後 500ms 待機して `Get-NetIPAddress` の
      AddressState を確認。Duplicate なら roll back + GUI を再表示して
      当該 IP を gray-out した [DUPLICATE] マーカーで除外、作業者が別 IP
      を選び直し（無限ループ可能、cancel で中止）
  - NIC 解決: 全行で同じ AdapterPattern を要求（v1）。`-like` で 1 NIC に
    一意解決できなければ Error
  - subnet 整合性チェック: NIC が pool と異なる subnet の場合、警告を
    GUI ヘッダにも表示（probe しないので致命ではないが、作業者への情報）
  - Post-Apply Verification: PrefixLength / AddressState=Preferred /
    DefaultGateway route / DNS server list / Gateway L3 ping
  - 既知の制約（Guide.txt に明記）: 切断中 PC との collision は本モジュール
    では検出不能。出荷前検査（Status Monitor 監視）で最終チェックする運用
  - 既存 `ipaddress_config`（本番 IP、SELECTED_ETH_IP env var 経由）とは
    排他。Profile で切替（一時運用フェーズ → 本番切替フェーズ）

### Added
- modules/standard/firewall_rule_make_config: **NEW** モジュール。
  CSV 定義から個別の Windows ファイアウォール rule を `New-NetFirewallRule`
  で作成。VERSION=`0.1.0`、REQUIRES_KERNEL=`2.0.0`（Min Kernel API = 2.0.0、
  KERNEL_API §1〜§5 baseline のみ使用）
  - Order=43、Security カテゴリ
  - 24 列 CSV: 必須 4（Enabled/DisplayName/Direction/Action）+ ID 1
    （Name、optional）+ 推奨 5（RuleEnabled/Profile/Protocol/LocalPort/
    RemoteAddress）+ ネットワーク詳細 6（Description/Group/RemotePort/
    LocalAddress/IcmpType/EdgeTraversalPolicy）+ 対象 4（Program/Service/
    InterfaceType/InterfaceAlias）+ セキュリティ 3 SDDL（LocalUser/
    RemoteUser/RemoteMachine）+ fabriq 標準の Segment
  - multi-value セパレータは `;`（CSV 標準 `,` との衝突回避）。
    例: `Profile=Domain;Private`、`LocalPort=80;443`
  - 冪等性: Name 指定時は Name で、未指定なら DisplayName で既存チェック
    → ある場合 SKIP（更新せず、操作者が手動削除して再実行する運用）
  - 行レベル validation: Direction / Action / Profile / Protocol / Port 形式 /
    RuleEnabled / EdgeTraversalPolicy / InterfaceType を pre-apply で
    チェック。不正行は Fail カウントに加算し他の行は継続（部分成功を許容）。
    Program パス不在は warn のみ
  - splat hash パターンで `New-NetFirewallRule` を呼出（空セルは parameter
    自体を渡さず cmdlet 既定値を採用）
  - Post-Apply Verification: 作成 rule を `Get-NetFirewallRule -Name`
    （GUID 一致）で読み戻し、Name（指定時）/ Direction / Action / Enabled /
    Profile / EdgeTraversalPolicy（指定時）を比較（Profile は集合として
    順序非依存）。InterfaceType / InterfaceAlias / *User / RemoteMachine は
    別 Filter cmdlet 経由のため v1 では verification 対象外
  - 三層責務分離: `firewall_config`（profile on/off） /
    `firewall_rule_config`（全体 backup/restore） /
    `firewall_rule_make_config`（個別 rule 作成）。Profile での順序
    （Import → Maker → firewall_config）を Guide.txt に明記

### Added
- modules/standard/firewall_rule_config: **NEW** モジュール。Windows
  ファイアウォール全体（rule + profile 状態 + logging 設定 + IPsec）を
  `.wfw` 形式で丸ごとバックアップ／復元する 2 スクリプト構成。
  `VERSION=0.1.0`、`REQUIRES_KERNEL=2.0.0`（Min Kernel API = 2.0.0、
  KERNEL_API §1〜§5 baseline のみ使用）
  - `firewall_rule_export.ps1`（Order=41）: `netsh advfirewall export` で
    `policy.wfw` を採取。透明性のため監査用サイドカー
    （`rules_show.txt` / `rules.json` / `profiles.json` / `manifest.txt`）
    を併産。保存先は module-local `backup/<yyyyMMdd_HHmmss>/`、CSV の
    `DestinationPath` を指定すれば任意のパスに変更可能
  - `firewall_rule_import.ps1`（Order=42）: `netsh advfirewall import` で
    全ポリシー復元（破壊的）。CSV の `IAcknowledgeReplace=1` 必須の
    暴発防止ゲート。`manifest.txt` 同梱時は OS 版・期待 rule 数を読んで
    現在環境と比較し、相違時に警告
  - `firewall_rule_export` が成功するたび、`firewall_rule_list.csv` の
    末尾に対応する Import 行を自動追加（`Enabled=0` /
    `IAcknowledgeReplace=0` 固定で暴発防止）。`SourcePath` は backup/
    配下なら相対形式（`<ts>/policy.wfw`）、外部 destination 指定時は
    絶対パス。`Segment` は元 Export 行から継承。CSV エンコーディング
    （UTF-8 BOM / ANSI）と末尾改行状態を既存ファイルから検出して
    保持。Excel ファイルロック等で追記失敗時は warn のみで Export
    自体は success のまま継続
  - 両スクリプトで netsh.exe の stdout 取り込み時に
    `Invoke-NetshCapture` ヘルパーを使用。.NET `ProcessStartInfo` で
    `StandardOutputEncoding=UTF-8` を設定して netsh の redirected
    stdout を直接デコード（経験的検証: Win10/11 上で netsh は redirected
    stdout に UTF-8 で書き出す。raw byte で `E8 A6 8F E5 89 87 E5 90 8D`
    = "規則名" を確認）。PS 5.1 `& exe 2>&1` 取り込みが
    `[Console]::OutputEncoding=932` で UTF-8 バイト列を CP932 として
    誤デコードし mojibake（`規則名:` → `隕丞援蜷・`）になる問題を、
    `[Console]` 状態を変更しない side-effect-free な方法で回避。
    （`evidence_config.ps1` の `Invoke-CScriptCapture` は cscript 用の
    OEM デコードで、netsh とは異なる stdout encoding を持つため別実装）
  - `firewall_rule_import` の SourcePath 解決規則:
    (1) 絶対パス（drive letter / UNC）はそのまま使用、
    (2) 相対パスは `<module>\backup\` 配下を基準に解決、
    (3) 解決後がディレクトリの場合 `policy.wfw` を自動付与。
    プレビューに CSV 記述値と (resolved) 絶対パスの両方を表示
  - Post-Apply Verification（Name-set 包含方式）:
    - Export: `policy.wfw` 存在 + サイズ > 1KB + `rule_names.txt` 存在 +
      行数 == 記録 rule 数。**現在の `Get-NetFirewallRule` count との
      比較は意図的に外している**（Windows の background 動的変動 -
      mpssvc / AppX / GPO による rule の add/remove - で誤 fail を出す
      ため）
    - Export 成果物に `rule_names.txt` を追加（1 行 1 個の rule Name、
      Name-set 検証用 sidecar）
    - Import: `rule_names.txt` がある場合、記録 Name 集合が import 後の
      `Get-NetFirewallRule` 集合に **包含** されているかで判定（after が
      expected の superset であれば PASS）。dynamic rule が追加されても
      影響を受けず、特定 rule の欠損を直接検出。欠損があれば最大 5 個まで
      Name を表示
    - Import: `rule_names.txt` 不在の旧 backup では従来の count 一致
      検証に fallback（後方互換）。verify ログに方式 `[name-set ...]` /
      `[count-only ...]` / `[weak ...]` を表示
  - 既存 `firewall_config`（profile レベル on/off）とは責務分離。Profile
    で併用する場合の順序ルール（Import → firewall_config）を Guide.txt
    に明記
  - 動機: 大規模案件で複雑な firewall ルールを base image から複製する
    必要が生じた際、`*-NetFirewallRule` cmdlet で per-rule に再構築する
    アプローチは Filter オブジェクト群の往復で取りこぼしを起こすため、
    netsh の `.wfw` 形式（rule + profile + logging + IPsec を一括復元）
    を真実源として採用

## [2.2.0] - 2026-04-23

### Added
- modules/standard/evidence_config: Section 10「PC Serial Number」を
  多重ソース収集型に拡張（`1.1.1` → `1.2.0`、MINOR / 後方互換な機能追加）
  - 動機: 2400 台規模の案件で `Win32_BIOS.SerialNumber` が空を返す機器が
    ~2 台程度出現（SMBIOS Type 0 未投入 / Type 1 のみ投入の OEM ケース）。
    また OEM 出荷前焼き込み漏れで `"Default string"` が返る機器も散見
  - 実装: Phase 1 で全ソースを独立 try/catch で取得 → Phase 2 で canonical
    を優先順位で選定 → Phase 3 で全ソースを txt に記録
  - 収集ソース:
      a. `Win32_BIOS.SerialNumber`（canonical 優先 1、従来唯一のソース）
      b. `Win32_ComputerSystemProduct.IdentifyingNumber`（canonical 優先 2）
      c. `Win32_SystemEnclosure.SerialNumber`（canonical 優先 3）
      d. `Win32_BaseBoard.SerialNumber`（記録のみ、母板 SN は canonical 候補外）
      e. `HKLM:\HARDWARE\DESCRIPTION\System\BIOS\SystemSerialNumber`
         （canonical 優先 4、最終 fallback）
      f. `Win32_ComputerSystemProduct.UUID`（参考 ID、SN ではない）
  - 無効値拒否リスト拡張: 従来 `"Default string"` 等に加え `"Not Applicable"`
    / `"Not Specified"` / `"OEM"` / `"Chassis Serial Number"` / 全桁ゼロ /
    全桁ドット・ハイフン・空白を追加
  - 出力仕様: 1 行目 = canonical SN（従来互換の grep 位置）、
    その下に全ソースの値と `[VALID, MATCH]` / `[VALID, DIFFERENT]` /
    `[INVALID: <reason>]` / `[QUERY FAILED: <reason>]` タグ、
    末尾に選定ポリシー
  - Section 成否: canonical が 1 件でも決定できれば success、全滅時のみ fail
  - `Get-HardwareUniqueId`（kernel 側・出力フォルダ名に使う UID）は今回
    未変更（既に MAC fallback があり欠番化しないため）。必要になったら
    別コミットで拡張
- dev/seed_module_versions.ps1: 全モジュールへの VERSION/REQUIRES_KERNEL
  baseline 一斉 seed スクリプト（idempotent）
- **全 71 モジュールに `VERSION=1.0.0` と `REQUIRES_KERNEL=2.0.0` を
  baseline として配備**（142 ファイル新規作成）。既存の
  `evidence_config/VERSION=1.1.1` と `odt_config/VERSION=1.0.0` は
  履歴保持のため書き換えず
  - 動機: fabriq_studio の「update from template」機能の実機検証中に、
    両側 VERSION 欠損モジュールが SKIP 扱いとなり、現実には差分がある
    のに studio が overlay を取りこぼす問題が発見された
  - 解決: 一斉 seed で全モジュールに VERSION を行き渡らせ、`KERNEL_API.md
    § 9.4` の「template あり/target 欠損 = UPDATE（lazy seed）」パターン
    を全モジュールで機能させる
  - `CLAUDE.md` ルール H / J を baseline seed 済み前提に更新。lazy seed
    方針を「個別 touched 時の打刻」から「baseline + 以降の SemVer bump」
    に切り替え（歴史的経緯セクションで lazy seed 方針からの移行を記録）

### Added
- dev/framework_overlay_rules.json: **NEW** フレームワーク更新ルールの
  マニフェスト（schemaVersion 1）。`dev/build_framework_patch.ps1` と
  外部更新ツール（fabriq_studio 等）が共通で consume する単一真実源
  - `excludeDirsTopLevel` / `excludeDirsRecursive` / `excludeFilesKernelLevel`
    / `moduleCsvWhitelist` を列挙
  - `bundles.kernel` / `bundles.module` で version 単位を定義
    - kernel bundle は `kernel/`, `apps/`, `commands/`, `dev/`, および
      トップレベル framework ファイルを包含（`VERSION` ファイルを持たない
      apps/commands/dev は kernel バンドルに束ねる判断）
    - module bundle は各モジュール独立に `modules/<type>/<name>/VERSION`
      で管理
  - `profiles/` 配下は `excludeDirsRecursive` に含まれ、**更新時に丸ごと
    保護**（`Master_*.csv` / `_test_harness*.csv` / `sysprep.csv` /
    `easy_template/` も対象）。プロファイル書式のアップデートが発生
    しても既存を絶対優先の方針
- kernel/KERNEL_API.md: **§ 9「更新・オーバーレイ契約（外部ツール向け
  公開契約）」を新設**。外部更新ツールが依存できる公開契約を明文化
  - 9.1 マニフェスト JSON の位置付け、9.2 bundle 定義、9.3 site-specific
    絶対保護、9.4 SemVer 比較セマンティクス（4 状態）、9.5
    REQUIRES_KERNEL 事前チェック、9.6 新/欠損モジュールの扱い、9.7
    更新前の安全チェック、9.8 schemaVersion 後方互換
  - 本セクション追加は **公開 API サーフェスへの追加**のため、
    次回リリース時に KERNEL_VERSION の MINOR 昇格（2.1.0 → 2.2.0）
    が必要（現時点では [Unreleased] 扱いで `KERNEL_VERSION` は据え置き）

### Changed
- dev/build_framework_patch.ps1: マニフェスト消費型にリファクタ。
  除外ルールのハードコードを廃し、`dev/framework_overlay_rules.json`
  を読み込む方式に変更（外部ツールとルール同期を保証）
  - 挙動変更: `profiles/` 全体を recursive 除外（従来は
    `Custom Plan.csv` 1 ファイルのみ除外）。`Master_*.csv` /
    `_test_harness*.csv` / `sysprep.csv` / `easy_template/` は
    framework patch に含まれなくなる（上記 9.3 の方針と整合）
  - 手順を 4 ステップから 5 ステップに再編（Step 2 = 再帰ディレクトリ
    除外、Step 3 = kernel 個別ファイル除外）
  - PATCH_README.md の「Excluded」セクションに profiles 保護方針を追記

### Changed
- apps/fabriq_operator/lib/session_form.ps1: Target Host Grid に検索
  フィルタ + 列ソートを追加（大規模案件でのターゲット選択を改善）
  - 検索対象列: `AdminID` と `NewPCName` のみ（大文字小文字無視の
    部分一致）。`OldPCName` / `EthernetIP` / `Pin` は意図的に対象外
    （Pin は機密性、他は操作者が覚えている可能性が低いため）
  - ヒット件数表示（`{visible} / {total}`）を右側ラベルに表示
  - Host Grid / Worker Grid ともに全列で `SortMode = Automatic` を明示
    （列ヘッダクリックで昇順/降順切替）
  - 検索欄 UX:
      - Esc で検索欄クリア
      - Enter で passphrase 欄へフォーカス移動
      - 文字入力中にエラーメッセージも自動クリア
  - 実装方針: DataGridView.Rows.Clear() + 再ポピュレート時に選択ホスト
    参照が壊れないよう、各行の `.Tag` プロパティにソースの PSCustomObject
    を格納。Start Session ハンドラは `$HostList[$index]` ではなく
    `$hostGrid.SelectedRows[0].Tag` から解決（sort + filter 状態に非依存）
  - 自動検出ヒント（`* Auto-detected: ...`）の挙動は従来通り維持。
    検索を空に戻した際は自動検出ホストを再選択
  - フォーム高 600 → 630 px に拡張（検索行の +30px 分）

### Added
- dev/build_framework_patch.ps1: 現行 fabriq ツリーから設定用 CSV と
  ランタイム成果物を除外した「フレームワーク全面アップデート用パッチ」
  を任意のディレクトリに生成する再利用可能スクリプト
  - パラメータ: `-OutDir`（デフォルト: Desktop）, `-PatchName`（省略時:
    `fabriq_patch_{日付}_kernel-v{KERNEL_VERSION}`）, `-Purpose`
    （PATCH_README.md への追記用自由文、省略可）
  - 除外ルール: 既存 `make_fabriq_patch.ps1`（Desktop 上の kernel-v2.1.0
    リリース用の一回限りスクリプト）の方針をそのまま踏襲
      - `modules/` 配下の全 CSV から `module.csv` / `preset.csv` のみ保持
      - `kernel/csv/hostlist.csv` / `workers.csv` / `log_destinations.csv`
      - ランタイム成果物（`kernel/json/*.json`, `art_pulse.txt`,
        `skip_request.flag`, `passphrase_verify.txt`, `silence.flag`）
      - `profiles/Custom Plan.csv`
      - `.git/`, `.claude/`, `evidence/`, `logs/`
  - PATCH_README.md を自動生成（`$kernelVersion` / `$PatchName` /
    `$Purpose` を埋め込み）
  - 用途: `powershell.exe -File .\dev\build_framework_patch.ps1` 単体で
    実行可能。Claude がリクエストを受けてそのまま実行する運用を想定
- modules/standard/evidence_config: Section 21「Windows License / Activation
  Status」および Section 22「Office License / Activation Status」を追加。
  ライセンス認証状況のエビデンス取得を強化
  - Section 21（`21_WindowsLicense.txt`）:
      a. `SoftwareLicensingProduct`（CIM）: 製品別 LicenseStatus /
         PartialProductKey / ProductKeyChannel / KMS Machine
      b. `SoftwareLicensingService`（CIM）: ClientMachineID、マシン全体の
         KMS 設定
      c. `slmgr /dlv` の raw 出力（Installation ID 含む診断情報）
  - Section 22（`22_OfficeLicense.txt`）:
      a. Click-to-Run レジストリ（`HKLM\SOFTWARE\Microsoft\Office\ClickToRun\
         Configuration` の ProductReleaseIds / VersionToReport /
         UpdateChannel / Platform など）
      b. OSPP.vbs 自動検出（`office_license_auth.ps1` と同一候補パスを
         流用）+ `cscript OSPP.vbs /dstatus` の raw 出力
      - OSPP.vbs 不在時は C2R レジストリのみ記録
  - PS 5.1 の CP932 キャプチャ問題回避のため、cscript 呼び出しは
    Section 16（WiFi Profiles）と同じ `cmd /c "chcp 65001 && ..."` パターン
    を採用
  - `modules/standard/evidence_config/VERSION` を `1.0.0` → `1.1.0` に昇格
    （MINOR / エビデンス収集項目の後方互換な追加）。`REQUIRES_KERNEL` は
    `2.0.0` のまま（新規公開 API 依存なし）
- modules/standard/evidence_config: Section 20「System TEMP Text-Log Backup」
  を追加。C:\Windows\Temp 直下の `.log` / `.txt` ファイルを `20_TempBackup\`
  に非再帰でバックアップするセーフティネット
  - 目的: ODT / ドライバ / インストーラ系の原本ログを非常時調査用に保持
  - ロック中ファイルは静的スキップ、サイズ上限なし、サブディレクトリ非対象
  - touched 初回のため `modules/standard/evidence_config/VERSION`（`1.0.0`）
    と `REQUIRES_KERNEL`（`2.0.0`）を打刻（ルール H/J）

### Fixed
- modules/standard/evidence_config: Section 21「Windows License」および
  Section 22「Office License」の raw 出力で日本語が文字化けする不具合
  を修正（`modules/standard/evidence_config/VERSION` を `1.1.0` →
  `1.1.1` に昇格、PATCH）
  - 原因: cscript は WScript.Echo 出力時に親 cmd の `chcp 65001` を
    尊重せず、JP ロケールでは OEM コードページ（CP932）のバイト列を
    吐く。これを UTF-8 として取り込んだ結果、U+FFFD 置換文字に化けて
    いた（Section 16 の netsh は chcp を尊重するため問題なし）
  - 修正方針: cscript 安全呼び出しヘルパー `Invoke-CScriptCapture` を
    追加し、`System.Diagnostics.Process` で stdout をリダイレクト、
    `StandardOutputEncoding` にカルチャの OEM コードページを指定して
    .NET 側に正しくデコードさせる。内部的には UTF-16 の .NET 文字列と
    なるため、後続の `Out-File -Encoding UTF8` で正しい UTF-8 が書かれる
  - `cscript //U` で UTF-16LE redirected stdout にする案も検討したが、
    現行 Windows 実機検証で //U が 0 バイト出力となるケースがあり採用
    せず。OEM コードページデコード方式はロケール透過で堅牢
  - slmgr /dlv と OSPP /dstatus の両方に適用
- kernel/common.ps1: `Export-HtmlChecklist` の HTML レポートで「Target PC
  (New)」「Hardware ID」メタカードと `<title>` タグ内の PC 名が空で出力
  される不具合を修正
  - 原因: `$pcName` / `$uid` の解決が `$global:FabriqEvidenceBasePath`
    未設定時の fallback ファイル名分岐内でしか行われておらず、通常運用
    （セッション初期化後は FabriqEvidenceBasePath が必ずセットされる）
    では両変数が未定義のまま HTML テンプレートに埋め込まれていた
  - 修正: `$pcName` / `$uid` の解決を if/else 分岐の外側に移動し、どちら
    の分岐でも HTML 本文で参照できるようにした
- modules/standard/odt_config: ODT セットアップログの収集パターンが現行
  setup.exe の出力形式と一致しておらず、エビデンスが常に 0 件だった
  - 収集フィルタを `SetupExe(*.log)` から `$env:COMPUTERNAME-*.log` +
    エントリ開始時刻以降の LastWriteTime に変更。ODT が実際に書き出す
    `{COMPUTERNAME}-{yyyyMMdd}-{HHmm}[a-z].log` 命名を捕捉
  - 1 エントリで複数ログが生成されるケースに対応（`-First 1` を廃止し
    該当全件をコピー）
  - 保存先を共通バケット `.\evidence\odt_log\` に統一（セッション毎の
    `FabriqEvidenceBasePath` 配下への分散配置を廃止）
  - ファイル名衝突対策としてセッションタグ（`{ts}_{PCName}_{Serial}`）
    をプレフィクスに付与。工場出荷ホスト名・クローン環境での上書き損失
    を防止
  - touched 初回のため `modules/standard/odt_config/VERSION`（`1.0.0`）と
    `REQUIRES_KERNEL`（`2.0.0`）を打刻（ルール H/J）

### Added
- compat tracking (Layer 1): モジュール touched 時の API 依存スキャン運用を
  開始。将来の中央コンパチマトリクス（Layer 3）の元データを段階的に蓄積
  - `kernel/KERNEL_API.md`: §8「API Version History」を追加（各公開 API
    の導入バージョン追跡、Min Kernel API 判定用）
  - `CLAUDE.md`: ルール I（モジュール touched 時の API 依存スキャン必須）、
    ルール J（`REQUIRES_KERNEL` ファイル lazy seed 運用）、Layer 3 の将来
    実装計画を追加
  - `dev/template/REQUIRES_KERNEL` 新規（初期値 `2.0.0`、新規モジュール用）

### Notes
- 既存 73 モジュールには `REQUIRES_KERNEL` を一斉配布しない。Claude が
  touched した時点から lazy に打刻していく（既存環境への影響ゼロを維持）
- Layer 3（`kernel/MODULE_COMPAT.md` の自動生成）は現時点では未実装。
  Layer 2 データ（`REQUIRES_KERNEL`）が貯まってから `dev/build_compat_matrix.ps1`
  として実装する想定
- 本変更は公開 API には影響しないため `KERNEL_VERSION` は据え置き

## [2.1.0] - 2026-04-23

### Added
- async execution: `__ASYNC__` マーカー以降のモジュールを子 Runspace で実行
  し、ハング時に Status Monitor の **Skip** ボタンで強制中断可能に
  - `kernel/common.ps1`: `Invoke-SafeCommandAsync`, `Get-FabriqAsyncConfig`
    を追加（既存 `Invoke-SafeCommand` は無変更）
  - `kernel/common.ps1`: `Resolve-ProfileModules` に `__ASYNC__` マーカー
    認識と `_IsAsync` フラグ付与を追加
  - `kernel/main.ps1`: `Invoke-BatchExecution` に async/sync 分岐を追加
  - `kernel/ps1/status_monitor.ps1`: Skip ボタン追加（`skip_request.flag`
    を書き出して async ポーリングループに通知）
  - `kernel/json/async_config.json` 新規（`Enabled` / `DefaultTimeoutSec`
    / `PollIntervalMs` / `SkipFlagPath`）
  - `profiles/_test_harness_async.csv` 新規（Phase 1 動作検証用）
  - `modules/standard/test_harness_config/test_harness_list.csv`:
    `hang_sim` / `async_ok` セグメント追加
  - `kernel/KERNEL_API.md`: 特殊マーカー表に `__ASYNC__` を追加
  - `README.md`: 特殊マーカー表に `__ASYNC__` を追加

### Changed
- バージョン管理をカーネル API とモジュール独立の 2 軸に再設計
  - 新規: `kernel/KERNEL_VERSION`（カーネル API 真のソース、初期値 `2.0.0`）
  - 新規: `kernel/KERNEL_API.md`（公開 API サーフェスの明文化）
  - 新規: `dev/template/VERSION`（新規モジュール用、初期値 `0.1.0`）
  - 廃止: ルート直下の `VERSION` ファイル（「全体版」概念の廃止）
  - `CLAUDE.md`: バージョン管理ルールを全面改訂（実装前宣言ルール E、
    実装サマリ報告ルール F、`KERNEL_API.md` 同期ルール G、モジュール
    `VERSION` 運用ルール H を追加）
  - `dev/check_version.ps1`: `KERNEL_VERSION` 基準に切り替え
  - `README.md` L1 / `kernel/common.ps1` L2 / `kernel/main.ps1` L3 /
    `main.ps1` 起動表示 / HTML チェックリストフッター を `2.0` に同期
- `kernel/KERNEL_VERSION`: `2.0.0` → `2.1.0`（MINOR、`__ASYNC__` マーカー
  追加による公開 API の後方互換な拡張）
- ヘッダ版表記を `2.0` → `2.1` に同期（README L1 / common.ps1 L2 /
  main.ps1 L3 / main.ps1 起動表示 / HTML チェックリストフッター）

### Notes
- `KERNEL_VERSION=2.0.0` は現行カーネルの状態を遡及的に formal SemVer
  の出発点として定義した値。過去の `VERSION=2.2.0` は「全体ディストリ版」
  という別概念だったため単純な規格合わせではなく、意味論的に新しい系列
- ランタイムでのモジュール互換性チェックは導入しない（誤判定で現場が
  止まるリスクを避けるため）。代わりに Claude が実装前後で
  `KERNEL_API.md` を参照して手動で整合性を担保する
- async 実装は既存の同期実行経路を無変更に保つ opt-in 方式。`__ASYNC__`
  マーカーを含まないプロファイルの挙動は完全に従来通り。モジュール
  全 73 件は untouched で互換性は保持される
- `async_config.json` の `Enabled: false` で Kill switch として機能し、
  `__ASYNC__` マーカーは silent ignore され全モジュールが同期実行される
- Skip / Timeout による強制中断は `$ps.Stop()` を使うため、モジュールの
  `try/finally` の実行は保証されない（レジストリ/ファイル書き込み途中の
  中断はシステム状態不整合の可能性あり）。実行履歴には警告文言が残る

## [2.2.0] - 2026-04-22

### Added
- `VERSION` ファイルをルート直下に追加（単一の真実のソース）
- `CHANGELOG.md` を新設（Keep a Changelog 形式）
- `dev/check_version.ps1` を追加（版番号整合性チェックスクリプト）
- `CLAUDE.md` に「バージョン管理ルール」セクションを追加

### Changed
- `README.md` / `kernel/common.ps1` / `kernel/main.ps1` の版番号表記を `2.2.0` に統一
  （従来 README と main.ps1 が `ver2.1`、common.ps1 が `v2.2` で不整合）

### Notes
- 本バージョンは過去コミット（Git 237 件）をまとめた初回タグ基準点。
  以降、機能追加・変更は必ず `[Unreleased]` へ追記し、リリース時に本形式で昇格する。
