# Fabriq Kernel Public API

**Current Kernel Version**: `3.9.0`（`kernel/KERNEL_VERSION` を真のソースとする。CLAUDE.md ルール J step 3 で sync 対象）

このドキュメントで「公開 API」として宣言されている要素のみが、モジュールから依存してよいカーネル機能です。ここに記載されていない `common.ps1` 関数・グローバル変数・内部状態ファイルは**内部実装**であり、PATCH バージョンでも予告なく変更される可能性があります。

公開 API の追加・削除・シグネチャ変更は **必ず `KERNEL_VERSION` の昇格（MINOR 以上）と同コミット内で** 本ドキュメントに反映します（CLAUDE.md ルール G）。

---

## 1. 公開関数（モジュールから呼び出し可）

### 1.1 表示・通知
| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Show-Info` | `-Message <string>` | 情報表示（シアン） |
| `Show-Success` | `-Message <string>` | 成功表示（グリーン） |
| `Show-Warning` | `-Message <string>` | 警告表示（イエロー） |
| `Show-Error` | `-Message <string>` | エラー表示（レッド） |
| `Show-Skip` | `-Message <string>` | スキップ表示（グレー） |
| `Show-Separator` | なし | 区切り線表示 |
| `Show-CategorySeparator` | `-Name <string>` | カテゴリ区切り表示 |

### 1.2 CSV 読み込み
| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Import-ModuleCsv` | `-Path <string> [-FilterEnabled] [-RequiredColumns <string[]>] [-Segment <string>]` | モジュール用 CSV を透過復号・列検証・Segment フィルタ付きで読み込む。**読込前に `Resolve-ModuleDataPath` を適用**（since 3.7.0） |
| `Resolve-ModuleDataPath` | `-Path <string> [-ForWrite]`（string 返却、since 3.7.0） | **プロファイル別データオーバーレイ**の解決。`$env:FABRIQ_PROFILE_DATA_DIR`（プロファイルデータフォルダ = PDF）が有効なら `<repo>\modules\<tier>\<module>\<rel>` を `<PDF>\modules\<module>\<rel>` に写像し、そこに**ファイルまたはディレクトリ**が存在すればそれを返す（ディレクトリ対応は since 3.7.0 の同版内追加）。無ければ入力パスを返す（フォールバック）。コンテキスト無し・モジュール外パス・PDF 配下のパスは恒等写像。`<rel>` が空（モジュールルート自体）の場合はディレクトリとしてのみ写像する。`Import-ModuleCsv` 以外で CSV パスを組み立てて `Test-Path` する箇所・資材フォルダを解決する箇所はモジュール側で本関数を通すこと。**`-ForWrite`**（書き込み先の解決）を付けた場合は**存在判定なしで常に PDF 側パス**を返す（書く先は一意なのでフォールバックの概念が無い）。**ディレクトリは作成しない** — 生成は呼出側の書き込みロジックが行う（解決しただけで空フォルダが生えると、後続の読み解決が「PDF にフォルダあり」に化けるため）。コンテキスト無し・モジュール外パス（操作者が明示した絶対パス等）は `-ForWrite` でも恒等写像 |
| `Get-ModuleDataFiles` | `-Directory <string> -Filter <string>`（`FileInfo[]` を Name 昇順で返却、since 3.7.0） | 複数 CSV の**列挙**をオーバーレイ対応で行う。PDF 側の当該モジュールフォルダに `Filter` 一致が 1 件以上あれば**そちらのみ**を返す（本体側との合成はしない = モジュール単位 all-or-nothing）。一致ゼロ／フォルダ無しは本体側を列挙してフォールバック（`Show-Warning`）。コンテキスト無しは本体側を無表示で列挙。呼出側は PS 5.1 の単一要素 unroll を避けるため `@(...)` で受けること。0 件時の扱い（多くは Error）は呼出側の既存ロジックのまま |

**契約**: `Segment` 列を持つ CSV は `$env:FABRIQ_SEGMENT` で厳密一致フィルタされる（空 vs 空もマッチ）。

**オーバーレイ契約（since 3.7.0、dev/PROFILE_DATA_OVERLAY_PLAN.md §4 が正）**: プロファイル `profiles/<name>.csv` に併設フォルダ `profiles/<name>/` があるとき、プロファイル実行中（`Invoke-BatchExecution` の間、Linear / Flex / resume 二段目とも）は `FABRIQ_PROFILE_DATA_DIR` がそのフォルダを指し、モジュール CSV は PDF 側が優先される。**Profile-First 原則**: 本体側 CSV へのフォールバックは非推奨の救済措置であり、コンテキスト有効時のフォールバックは毎回（1 バッチ 1 ファイル 1 回）`Show-Warning` で可視化される。コンテキスト無し（メニュー単発実行・PDF の無いプロファイル）は従来と完全同一の動作。解決対象は CSV（ファイル単位）と資材フォルダ・列挙（**フォルダ／モジュール単位 all-or-nothing** — PDF 側にフォルダがあれば空でも採用し、本体側のファイルで補完はしない）。**書き込み系（backup / export）はコンテキスト有効時は PDF 側**（`-ForWrite`）。backup → restore の対が PDF 内で閉じ、ある案件の捕捉物が別案件に混ざらない。restore / import 側は**通常の読み解決**（PDF 優先・欠落時は本体側へ `Show-Warning` 付きフォールバック — フォールバックを Error 化する strict mode は不採用裁定）。読み書きが同一フォルダで閉じる族（startlayout / sysprep source + taskbar / printer INF 展開）は解決後フォルダを読み書き共用する承認済み例外。`__RESTART__` 跨ぎは resume_state の `ProfileDataDir` で再起動後にフォルダの存在を fail-closed 検証する（欠落時は残モジュールを実行しない）。採用元は csv.load テレメトリの `resolvedFrom`（`profile` / `module` / `none`）と HTML チェックリストの `Data Set` に記録される。

**戻り値契約**: 真のロード失敗（ファイル不在・空ファイル・`-RequiredColumns` 欠落）は **`$null`** を返す。正常ロードだがフィルタ（`-FilterEnabled` で有効行ゼロ／Segment 不一致）で対象ゼロの場合は **空配列（`Count` 0、`$null` ではない）** を返す（`return ,@()` で呼出側のスカラ代入時に `$null` へ unroll されないよう保持）。よって呼出側は `if ($null -eq $items) { Error } elseif ($items.Count -eq 0) { Skipped }` で「ロード失敗」と「対象ゼロ＝Skip」を区別できる。**行が 1 件以上の場合も常に配列で返す**（`return ,@($allItems)`。単一行 CSV がスカラーに unroll されると PS 5.1 では `.Count` が `$null` になり、`.Count -gt 0` 型の門番が偽陰性を起こすため。修正前のカーネルではこの unroll が起きる — 呼出側で防御する場合は `@($items).Count` を使う）。

### 1.3 結果返却
| 関数 | シグネチャ | 用途 |
|---|---|---|
| `New-ModuleResult` | `-Status <Success/Error/Cancelled/Skipped/Partial> -Message <string> [-Details <array>] [-Verified <Nullable[bool]>]` | モジュール結果オブジェクト生成 |
| `New-BatchResult` | `-Success <int> -Skip <int> -Fail <int> [-Title <string>] [-MessageSuffix <string>] [-Verified <Nullable[bool]>]` | 集計表示 + Status 自動判定で `New-ModuleResult` を返却 |
| `Confirm-ModuleExecution` | `[-Message <string>]` | 実行前 Y/N 確認。`N` で `Cancelled` の ModuleResult を返却。AutoPilot 中は自動 Y |

**`Verified` セマンティクス（規約・2026-07-02 明文化）**: `Verified` は **scoped Verified** — 「そのモジュールが今回の実行で適用（または適用済み確認）した範囲について、読み返し検証が着地したか」を証言する。行レベルの失敗は `Status`（`Partial`/`Error`）が運ぶため、**`Fail>0` と `Verified=$true` は共存し得る**（= 実行できた分は着地した、の意）。consumer（チェックリスト・`__GATE__`・Evidence 突合）は `Status` と `Verified` を必ず併読すること（`__GATE__` は両方を見る）。個別ルール:

- **検証を 1 件も実施していない実行で `$true` を返すことは禁止** — 検証対象ゼロ（全行 invalid・対象不在等）は `$null`（検証未実施）を返す。
- モジュール契約上のターゲットが**検証不能な形で欠落**した場合（例: 設定対象アダプタ不在）は、黙って検証分母から落とさず `$false` 側に計上することを推奨（fail-closed）。
- `$false` = 読み返し不一致が 1 件以上。`$null` = 検証未実施／技術的に検証不能（CLAUDE.md §6 の免除）。

### 1.4 ユーザー確認・待機
| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Confirm-Execution` | `[-Message <string>]` | Y/N 確認（bool 返却）。AutoPilot 中は自動 Y |
| `Wait-KeyPress` | `[-Message <string>]` | キー入力待ち。AutoPilot 中はスキップ |
| `Wait-NetworkReady` | `[-Target <string>] [-RetryIntervalSec <int>] [-PingCount <int>]` | ネットワーク到達待ち |

### 1.5 権限・環境
| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Test-AdminPrivilege` | なし（bool 返却） | 管理者権限判定 |
| `Unprotect-FabriqValue` | `-EncryptedValue <string> -Passphrase <string>` | `ENC:` 値の復号（`Import-ModuleCsv` で自動適用されるため通常不要） |

### 1.6 破壊的削除ガード（since 3.5.0）
| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Test-FabriqProtectedPath` | `-Path <string>`（`{IsSafe; Reason; NormalizedPath}` 返却） | 再帰削除対象パスの検証。保護ルート（C:\Users 等）・保護ルートの親・3 セグメント未満・解決不能パスを `IsSafe=$false` でブロック。**device/拡張長（`\\?\`・`\\.\`）・UNC（`\\host\share`、管理共有 `c$` 含む）・非ドライブレター形のパスも fail-closed でブロック**（GetFullPath はこれらのプレフィクスを保持しドライブレター形の保護ルート一覧を回避するため。`/` は事前に `\` へ正規化して変種も捕捉）。leaf がワイルドカード（`*`/`?`）の場合は親ディレクトリを検証（PS5.1 の GetFullPath はワイルドカードで throw するため。device/UNC 判定は純文字列でワイルドカード安全）。字句検証のみ（junction/symlink・8.3短縮名は解決せず GetFullPath 任せ） |
| `Test-FabriqSafePathComponent` | `-Value <string>`（bool 返却） | 固定ベース配下に Join-Path される単一パス成分の検証。空/空白・`.`/`..`・区切り文字・ワイルドカード等の不正ファイル名文字・末尾ドット/空白を拒否 |

**契約**: CSV 由来のパスに対する `Remove-Item -Recurse` 等の再帰削除（CLAUDE.md §8）の前には、これらのガード（または同等の containment 検証）を確認ゲートの**外側**（AutoPilot 自動 Y でも有効な位置）に置くこと。ブロック行は Fail として計上する（fail-closed）。

### 1.7 ユーザー環境・レジストリ実体解決

| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Expand-UserEnvironmentVariables` | `-Value <string>`（string 返却） | `%VAR%` 展開。昇格実行時も `%USERPROFILE%` / `%LOCALAPPDATA%` / `%APPDATA%` を**ログオン中ユーザー**の実パスへ解決してから残りを標準展開する |
| `Resolve-HkcuRoot` | なし（`{PsDrivePath; RegExePath; Label; Redirected; SID}` 返却） | HKCU の実体解決。昇格実行時はログオン中ユーザーの `HKU:\<SID>` を指すパス組を返す（hive 未ロード時は警告の上 `HKCU:` へフォールバック、`Redirected=$false`） |

### 1.8 システム状態・ハードウェア

| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Get-HardwareUniqueId` | なし（string 返却） | ハードウェア一意 ID（BIOS SN → 物理 NIC MAC → `"UNKNOWN"` の優先順）。ファイル名安全形にサニタイズ済み。通常は `$global:FabriqUniqueId`（§2）を先に読み、空の時のフォールバックとして呼ぶ |
| `Wait-SystemReady` | `[-MaxWaitSec <int>=120] [-RequiredServices <string[]>] [-NetworkTarget <string>] [-CheckIntervalSec <int>=5]` | 必須サービス起動（+ 任意でネットワーク到達）待ち。**タイムアウトしても必ず戻る**（ハング防止、再起動直後の実行向け） |

### 1.9 遅延ユーザーセットアップ配備（Active Setup / Startup トリガ）

| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Register-FabriqActiveSetup` | `-GUID <string> -Description <string> -ScriptName <string> -ScriptLines <string[]>`（bool 返却） | スクリプトを `C:\ProgramData\fabriq` へ配備し Active Setup キーを登録（**新規作成ユーザー**の初回ログオンごとに per-user 適用） |
| `Deploy-FabriqUserSetupLauncher` | なし（bool 返却） | ランチャ `fabriq_user_setup.ps1`（`C:\ProgramData\fabriq\apply_*.ps1` を一括実行 → Explorer 再起動 → done flag）を配備。冪等（上書き） |
| `Deploy-FabriqStartupTrigger` | なし（bool 返却） | Default プロファイルの Startup フォルダに起動トリガ `.cmd` を配備。冪等（上書き） |

**契約**: Launcher + Trigger のペア配備に加え、モジュール側が自分の `apply_<name>.ps1` を `C:\ProgramData\fabriq` へ置く分業構造（実例: `reg_hkcu_config` / `spi_config` / `startup_command_config`）。

### 1.10 セッション制御・その他

| 関数 | シグネチャ | 用途 |
|---|---|---|
| `Invoke-CountdownRestart` | `[-Seconds <int>=5]`（**戻らない**） | カウントダウン表示後 `Restart-Computer -Force`。呼び出し後に制御が戻らない前提で使う（後続処理を書かない） |
| `Invoke-CountdownSignout` | `[-Seconds <int>=7]`（**戻らない**） | カウントダウン表示後サインアウト（`ExitWindowsEx`）。transcript を閉じてから実行する |
| `Clear-FabriqResumeState` | なし（bool 返却、since 3.8.0） | 再開用の `kernel/json/resume_state.json`（DPAPI で保護したパスフレーズ / PIN を含む）を削除し、消えたことを確かめる。消えた、またはもともと無いときだけ `$true`。確認できなければ理由を表示して `$false`（例外は投げない）。実行後にこの PC で再開してはいけないモジュール（Sysprep など）が、最後の操作の直前に呼ぶ。`$false` のときは先へ進まないこと。呼んだあとは `__RESTART__` からの再開ができなくなる |
| `Remove-ZoneIdentifier` | `-Path <string>` | Mark of the Web（`Zone.Identifier` ADS）除去。ファイル単体／ディレクトリ木の両対応、best-effort（エラーは黙殺） |
| `Capture-ScreenEvidence` | `-ModuleName <string> [-Status <string>]` | プライマリ画面の PNG を evidence の `auto_capture/` へ保存。kernel の自動撮影と同一関数で、モジュールから任意タイミングの追加撮影に使える。`SetProcessDPIAware` を呼ぶため**プロセスの DPI モードが不可逆に変わる**点に注意 |

> **§1.7〜§1.10 の由来**: 2026-07-02 の API サーフェス監査で、モジュールから実使用されているにもかかわらず未宣言だった関数群を**追認宣言**したもの。全関数が 2.0.0 baseline（2026-04-23）以前から存在するため §8 上は 2.0.0 扱いであり、既存モジュールの `REQUIRES_KERNEL` に影響しない。

### 1.11 UI ユーティリティ（since 3.7.0）

| 関数 | シグネチャ | 用途 |
|---|---|---|
| `New-UiFont` | `-Family <string> -Pt <double> [-Style <string>="Regular"]`（`System.Drawing.Font` 返却） | **DPI モード中立**な WinForms フォント生成。pt を 96dpi 等価 px（pt×4/3）へ換算し `GraphicsUnit.Pixel` で固定する。本プロセスはモジュール初回実行時の `Capture-ScreenEvidence`（`SetProcessDPIAware`）で**不可逆に DPI-aware 化**するため、以後 pt フォントで生成した UI は 125%/150% 環境で膨張して崩れる — GUI を持つモジュールはフォント生成に本関数を使うこと（非対応フェーズではピクセル一致・aware 化後も不変）。`Style` は `Regular`/`Bold`/`Italic` 等の `FontStyle` 名。例外: 自前の DPI スケーリングを持つ UI（execution_toolbar）は対象外 |

---

## 2. 公開グローバル変数（モジュールから読み取り可）

| 変数 | 型 | 用途 |
|---|---|---|
| `$global:FabriqMasterPassphrase` | `string` | マスターパスフレーズ（`Unprotect-FabriqValue` に渡す際などに使用） |
| `$global:AutoPilotMode` | `bool` | AutoPilot 実行中か |
| `$global:AutoPilotWaitSec` | `int` | AutoPilot モジュール間ウェイト秒 |
| `$global:AutoConfirmMode` | `bool` | FlexProfile 単発実行中か（`Confirm-Execution` / `Wait-KeyPress` を短絡。AutoPilot のサブセット動作） |
| `$global:FabriqEvidenceBasePath` | `string` | エビデンス保存先ベースパス（サブディレクトリを作る基点） |
| `$global:FabriqUniqueId` | `string` | ハードウェア一意 ID（`Get-HardwareUniqueId` の結果を kernel 起動時に bake した値）。モジュールは `if ($global:FabriqUniqueId) { ... } else { Get-HardwareUniqueId }` のフォールバック読みを推奨（kernel 外での単体実行耐性） |

**書き込み**: 公開 API として書き込み可能なグローバル変数は `$global:_LastModuleResult`（`New-ModuleResult` 内部で自動更新）のみ。それ以外は読み取り専用。

---

## 3. 公開環境変数（モジュールから参照可）

### 3.1 選択ホスト情報（Set-SelectedHostEnvironment が設定）
- `SELECTED_KANRI_NO` / `SELECTED_OLD_PCNAME` / `SELECTED_NEW_PCNAME`
- `SELECTED_ETH_IP` / `SELECTED_ETH_SUBNET` / `SELECTED_ETH_GATEWAY`
- `SELECTED_WIFI_IP` / `SELECTED_WIFI_SUBNET` / `SELECTED_WIFI_GATEWAY`
- `SELECTED_DNS1` / `SELECTED_DNS2` / `SELECTED_DNS3` / `SELECTED_DNS4`
- `SELECTED_PIN`
- `SELECTED_PRINTER_<N>_NAME` / `SELECTED_PRINTER_<N>_DRIVER` / `SELECTED_PRINTER_<N>_PORT`（N=1..10）
- `SELECTED_HOST_GROUP`（since 3.9.0）— hostlist の任意列 `HostGroup` の値そのまま。PC が持つ名前を `;` で区切ったもの。`ENC:` と `__SELF__` は解釈しない。列がないときと空欄のときは、どちらも未設定（この 2 つの区別はカーネル内部の `FABRIQ_HOST_GROUP_COLUMN` が持つ。モジュールから依存しないこと）

**自己参照トークン `__SELF__`（since 3.5.0）**: hostlist のセル値が `__SELF__` の場合、`Set-SelectedHostEnvironment` がそのセルを入室時に実行中 PC の live 値へ**列文脈で解決**して対応する `SELECTED_*` に流す（OldPCName/NewPCName→ホスト名、EthernetIP→現 Ethernet IP 等）。解決は入室時（リスト選択＋パスフレーズ後）に**1回だけ**行われ、解決後の具体値が `SELECTED_*` に baked される（resume はこの baked 値を復元するため `__RESTART__` 跨ぎや以降の PC 名変更で**再追従しない**）。対応列は OldPCName/NewPCName・Ethernet{IP,Subnet,Gateway}・Wifi{IP,Subnet,Gateway}・DNS1-4。Pin/Printer は非対応（`__SELF__` を置くと空＋警告）。解決不能（該当アダプタ無し・DNS スロット超過等）も空＋警告。`SELECTED_*` の名前/型/有無の契約は不変＝モジュールは解決済みの値を読むだけでトークンを意識しない。

### 3.2 プロファイル実行パラメータ
- `FABRIQ_SEGMENT` — `Import-ModuleCsv` の Segment フィルタ対象値
- `FABRIQ_AUTOLOGON_USER` — `__AUTO_to_<User>__` マーカーで渡される User 名（autologon_config 専用）。kernel は値を解釈せずそのまま渡す（`autologon_config` 側が `[HOSTUSER]` を「選択ホスト用のローカルユーザー」として解釈する。`[` `]` はローカルアカウント名に使えない文字なので実ユーザー名と衝突しない）
- `FABRIQ_WORKER_NAME` — 選択中の作業者名
- `FABRIQ_EVIDENCE_BASE` — エビデンスベースパス（`$global:FabriqEvidenceBasePath` と同値）
- `FABRIQ_PROFILE_DATA_DIR` — 実行中プロファイルのデータフォルダ（PDF）の絶対パス（since 3.7.0）。`Invoke-BatchExecution` がバッチ開始時に設定し終了時に必ず解除する。未設定 = オーバーレイ無効。モジュールは通常 `Resolve-ModuleDataPath` 経由で利用し、直接参照は「PDF の有無で表示を変える」程度に留める

---

## 4. Profile CSV スキーマ（モジュール開発者向け契約）

### 4.1 必須・任意列
| 列 | 必須 | 用途 |
|---|---|---|
| `Order` | 必須 | 整数・昇順実行 |
| `ScriptPath` | 必須 | `{standard,extended}/<module>/<script>.ps1` 形式 or 特殊マーカー |
| `Enabled` | 必須 | `1` = 実行 / `0` = スキップ |
| `Description` | 任意 | 表示・メモ |
| `Segment` | 任意 | `Import-ModuleCsv` の Segment フィルタ値として渡される |
| `ErrorMode` | 任意 | AutoPilot 時のエラー処理（空 / `skip` / `retry`） |
| `Group` | 任意 | FlexProfile dashboard の Groups バーボタンに集約される名前。空文字列はグループ無所属。同一 Group 値の行群を `[Run: <Group>]` ボタンの 1 クリックで `Invoke-BatchExecution` できる。同一 Group 内の Order 順序は保たれる |
| `HostGroup` | 任意（**since kernel 3.9.0**） | 行を動かす PC を絞る名前。1 行に 1 つ。空は全台。選択ホストの `HostGroup`（`;` 区切り）に同じ名前があれば動かし、なければ動かさない。比較は前後の空白を除いた `OrdinalIgnoreCase`。モジュールの行と `__AUTO_to_<User>__` の行に書ける |

**`HostGroup` の契約**:
- 対象でない行は `Invoke-BatchExecution` が動かさず `Skipped` と記録する。FlexProfile では選べず、HTML チェックリストでは `N/A` とし、件数と判定に入れない。ただし実行結果（`Success` / `Error` / `Partial` / `Cancelled`、または `Verified=False`）が記録済みの行は、その結果を出して数える
- 次のどれかに当たるプロファイルは始めない（`Enabled=0` の行も調べる）: 値があるのに、選択ホストに `HostGroup` 列がない（3.8.0 以前のカーネルが書いた再開の記録も同じ扱い） / 値に `;` がある / `__RESTART__`・`__REEXPLORER__`・`__GATE__`・`__AUTOPILOT__`・`__ASYNC__` の行に値がある
- `MenuName` には出さない
- 3.8.0 以前のカーネルは列を無視し、全行を全台で動かす。この列を使うプロファイルを配る側が、カーネルの版を確かめること

### 4.2 特殊マーカー
| マーカー | 動作 |
|---|---|
| `__AUTOPILOT__` | 以降を AutoPilot 化（`Description` に `WaitSec=N`） |
| `__ASYNC__` | 以降のモジュールを監視付き Runspace で実行（Skip ボタン / timeout で強制中断可能、since kernel 2.1.0）。**since kernel 3.3.0**: `async_config.json` の `DefaultAsync=true`（shipped default）時はマーカー有無に関わらず全モジュールが async 化されるため、本マーカーは idempotent な ON-only no-op として扱われる（後方互換）。マーカーで明示的に async 化したい場合や `DefaultAsync=false` 環境への portable な profile を作る場合は引き続き有効 |
| `__RESTART__` | Windows 再起動 + RunOnce 経由で再開 |
| `__REEXPLORER__` | Explorer 再起動 |
| `__GATE__` | 前進バリア（**since kernel 3.6.0**）。直前ゲート〜本マーカの窓に `Error`/`Partial` または **Post-Apply Verification 失敗（`Verified=False`）** のモジュールが残る間、本マーカ以降の Order の実行を `Invoke-BatchExecution` が拒否する（動的評価）。FlexProfile では該当行をグレーアウト。窓が解消すると解除。`Verified=$null`（検証非対応）/`Pending`（未実行）はブロックしない（失敗を防ぐが省略は防がない） |
| `__AUTO_to_<User>__` | `autologon_config` に User 指定で呼び出し。**since kernel 3.7.0**: 本行の `Segment` 列も通常行と同様に `_Segment` → `FABRIQ_SEGMENT` として伝播する（従来は黙って無視。マーカー先のモジュールが読む CSV に Segment を効かせるため）。`User` の値は kernel では解釈しない。**since kernel 3.8.0**: 設定は一回限りで、使用後の次の fabriq 起動時、または Complete のときに kernel が消す（未使用でも Complete で消える）。Complete 後の再起動で自動サインインさせる用途には使えない |

---

## 5. ModuleResult 契約

モジュールは実行後、**pipeline 経由で** `New-ModuleResult` または `New-BatchResult` を返却する。

### 5.1 フィールド
| フィールド | 型 | 意味 |
|---|---|---|
| `_IsModuleResult` | `bool` | 識別マーカー（常に `$true`） |
| `Status` | `string` | `Success` / `Error` / `Cancelled` / `Skipped` / `Partial` |
| `Message` | `string` | 結果メッセージ |
| `Details` | `array` | 任意の詳細情報 |
| `Verified` | `Nullable[bool]` | Post-Apply Verification 結果（未実施は `$null`） |
| `Timestamp` | `DateTime` | 生成日時 |

### 5.2 呼び出しパターン
```powershell
return (New-ModuleResult -Status "Success" -Message "Done" -Verified $true)
return (New-BatchResult -Success 3 -Skip 1 -Fail 0 -Title "Foo Results" -Verified $true)
```

---

## 6. 内部実装（非 API、PATCH で変更される可能性あり）

以下はカーネル内部実装であり、モジュールから依存してはいけません。変更しても `KERNEL_VERSION` は PATCH 昇格のみです。

- `Invoke-SafeCommand` / `Invoke-SafeCommandAsync` / `Invoke-BatchExecution` / `Invoke-KittingScript`
- `Resolve-ProfileModules` / `Initialize-ModuleSystem` / `Build-CategoryMenu` / `Load-Profiles`
- `Save-ResumeState` / `Load-ResumeState` / `Remove-ResumeState` / `Restore-HostEnvironment`
- `Register-FabriqRunOnce`（`Invoke-CountdownRestart` は 2026-07-02 に §1.10 で公開宣言へ移動）
- 環境変数 `FABRIQ_LAUNCH_SIGNAL`（ランチャー → `kernel/main.ps1` / `fabriq_ios.ps1`。起動の合図に使う名前付きイベントの名前。スクリプトが先頭で読んで消すため、モジュールからは見えない）
- `Write-ExecutionHistory` / `Initialize-ExecutionHistory` / `Restore-ExecutionHistory` / `Export-ExecutionHistory` / `Export-HtmlChecklist`
- `Initialize-EvidenceBasePath`（`Capture-ScreenEvidence` は 2026-07-02 に §1.10 で公開宣言へ移動）
- `Write-StatusFile` / `Remove-StatusFile`
- `Show-ExecutionToolbar` / `Hide-ExecutionToolbar` / `Update-ExecutionToolbar` **(since 3.4.0)**: in-process 浮遊ツールバー (Skip / Gyotaq) のライフサイクル。実装は `apps/fabriq_operator/lib/execution_toolbar.ps1` の dedicated STA Runspace。kernel/main.ps1 が batch / 各モジュール開始 / 完了 / __RESTART__ / exit でこれらを呼ぶ。
- `Save-Screenshot` (since 3.4.0、公開化なし): 任意タイミングで `evidence/gyotaku/` に PNG 保存。Execution Toolbar の `[Gyotaq]` ボタンが呼ぶ。
- `Get-PhysicalScreenBounds`（撮影矩形の取得。Win32 `GetSystemMetrics(SM_CXSCREEN/SM_CYSCREEN)` を毎回読むため現在の DPI モードに追随する。WinForms の `Screen` はモニタ情報をプロセス静的にキャッシュし、CenterScreen フォームの表示だけで DPI 非対応時の論理サイズが固定される — `SetProcessDPIAware` 後もその値を返し続けキャプチャが左上に切れるため、`Capture-ScreenEvidence` / `Save-Screenshot` は `Screen.Bounds` を使わない）
- `Protect-PassphraseForResume` / `Unprotect-PassphraseFromResume`
- `Register-FabriqSecret` / `Get-FabriqMaskedText` / `Clear-FabriqSecrets`（秘密値レジストリ。`Import-ModuleCsv` の ENC: 復号値・マスターパスフレーズ・PIN を自動登録し、`Show-*` / telemetry / 実行履歴の 3 sink で `***` マスク。モジュールからの直接呼び出しは不要 — 透過動作）
- `Clear-FabriqAutoLogon`（一回限りの自動サインインの後片付け。`autologon_config` が Winlogon キーに書く印の値 `FabriqAutoLogon` があるときだけ消す） / `Remove-WinlogonAutoLogon`（印を見ずに消して読み戻す共通部。Windows Update のループも使う）
- `Test-MasterPassphrase` / `Add-ExecutionResult` / `Clear-ExecutionResults` / `Show-ExecutionSummary`
- `Get-FabriqModulesRoot` / `Get-FabriqProfileDataDir` / `Set-FabriqProfileDataContext` / `Clear-FabriqProfileDataContext` / `Test-FabriqResumeDataDir` / `Get-FabriqOverlayCandidate` / `Write-FabriqDataResolution` / `Get-FabriqDataOrigin`（プロファイル別データオーバーレイの内部機構 — コンテキスト導出・写像・採用元表示・テレメトリ分類。モジュールが依存してよい公開面は §1.2 の `Resolve-ModuleDataPath` / `Get-ModuleDataFiles` と §3.2 の `FABRIQ_PROFILE_DATA_DIR` のみ）
- 状態ファイル: `kernel/json/resume_state.json`, `status.json`, `session.json`, `art_pulse.txt`, `async_config.json`, `skip_request.flag`
- オーケストレータ経由で設定される仕組み（`__ASYNC__` の Runspace 実装等）
- Execution Toolbar の UI 構成・ボタン配置
- HTML チェックリストのテンプレート

---

## 7. 変更時の運用

| 変更種別 | KERNEL_VERSION 影響 | KERNEL_API.md 更新 | 既存モジュール影響 |
|---|---|---|---|
| 公開 API の削除・シグネチャ破壊変更・フィールド削除 | **MAJOR** | 必須 | **全件監査必須** |
| 公開 API の追加（関数・マーカー・任意引数・列・環境変数） | **MINOR** | 必須 | なし（opt-in） |
| 内部実装のみの修正 | **PATCH** | 不要 | なし |
| ドキュメント・コメントのみ | 変更なし | 不要 | なし |

詳細運用は `CLAUDE.md` の「バージョン管理ルール」セクションを参照。

---

## 8. API Version History

モジュールの `REQUIRES_KERNEL` 判定（CLAUDE.md ルール I）用の導入バージョン追跡表。各公開 API がどの `KERNEL_VERSION` で利用可能になったかを記録します。

### 2.0.0（baseline）

formal SemVer の出発点。以下すべて利用可能:

- **§1 公開関数**: `Show-Info`, `Show-Success`, `Show-Warning`, `Show-Error`, `Show-Skip`, `Show-Separator`, `Show-CategorySeparator`, `Import-ModuleCsv`, `New-ModuleResult`, `New-BatchResult`, `Confirm-ModuleExecution`, `Confirm-Execution`, `Wait-KeyPress`, `Wait-NetworkReady`, `Test-AdminPrivilege`, `Unprotect-FabriqValue`
  - 追認宣言分（2026-07-02、§1.7〜§1.10 参照。いずれも 2.0.0 以前から存在・モジュール実使用あり）: `Expand-UserEnvironmentVariables`, `Resolve-HkcuRoot`, `Get-HardwareUniqueId`, `Wait-SystemReady`, `Register-FabriqActiveSetup`, `Deploy-FabriqUserSetupLauncher`, `Deploy-FabriqStartupTrigger`, `Invoke-CountdownRestart`, `Invoke-CountdownSignout`, `Remove-ZoneIdentifier`, `Capture-ScreenEvidence`
- **§2 公開グローバル**: `$global:FabriqMasterPassphrase`, `$global:AutoPilotMode`, `$global:AutoPilotWaitSec`, `$global:FabriqEvidenceBasePath`
  - 追認宣言分（2026-07-02）: `$global:FabriqUniqueId`（読取）, `$global:_LastModuleResult`（`New-ModuleResult` 経由の自動書込。§2 本文では宣言済みだった baseline 表への追記）
- **§3 公開環境変数**: `SELECTED_*` 全般, `SELECTED_PRINTER_<N>_*`, `FABRIQ_SEGMENT`, `FABRIQ_AUTOLOGON_USER`, `FABRIQ_WORKER_NAME`, `FABRIQ_EVIDENCE_BASE`
- **§4 Profile CSV スキーマ**: 列（`Order`, `ScriptPath`, `Enabled`, `Description`, `Segment`, `ErrorMode`）、特殊マーカー（`__AUTOPILOT__`, `__RESTART__`, `__REEXPLORER__`, `__AUTO_to_<User>__`）。
  ※ 2.0.0 baseline には `__SHUTDOWN__` / `__PAUSE__` / `__STOPLOG__` / `__STARTLOG__` も含まれていたが、**3.0.0 で削除**（下記 3.0.0 参照）
- **§5 ModuleResult 契約**: 全フィールド（`Status`, `Message`, `Details`, `Verified`, `Timestamp`, `_IsModuleResult`）

### 2.1.0

- **§4 特殊マーカーに `__ASYNC__` 追加**（プロファイル内で利用するのみ。モジュールスクリプト側から呼び出す API ではないため、`__ASYNC__` を使うプロファイル作者のみこの版を要求する）

### 2.2.0

- **§9「更新・オーバーレイ契約（外部ツール向け公開契約）」新設**
  - `dev/framework_overlay_rules.json`（schemaVersion 1）を単一真実源として明文化
  - bundle 定義（kernel / module）、除外ルール、SemVer 比較セマンティクス、`REQUIRES_KERNEL` 事前チェック、schemaVersion 後方互換を公開契約として固定
  - 本契約は外部更新ツール（fabriq_studio 等）が consume する前提。モジュールスクリプト側の公開 API（§1〜§5）には影響なし。`__ASYNC__` と同様、この版を要求するのは本契約を使う外部ツール側のみ
- **モジュール `VERSION` / `REQUIRES_KERNEL` の baseline 一斉 seed 済み**（本体モジュール 73 件すべてに配備）。ルール H/J が lazy seed から baseline seed 運用へ移行

### 2.2.2

- **§10「Evidence Manifest 契約（外部 evidence consumer 向け公開契約）」新設**
  - `kernel/EVIDENCE_MANIFEST.md`（schemaVersion 1）を単一真実源として明文化
  - `evidence_config` モジュール v1.3.0 以降が `pc_information/<dir>/manifest.json` を出力
  - manifest schema（schemaVersion / sections / status enum / summary 等)、status セマンティクス、前方互換ルールを公開契約として固定
  - 本契約は外部 evidence consumer ツール（fabriq_evidence_manager 等）が consume する前提。モジュールスクリプト側の公開 API（§1〜§5）には影響なし。この版を要求するのは本契約を使うツール側のみ

### 3.0.0

- **§4.2 特殊マーカー 4 種を削除（破壊的変更 / MAJOR）**: `__SHUTDOWN__` / `__PAUSE__` / `__STOPLOG__` / `__STARTLOG__`
  - 削除理由: 実運用での参照ゼロ（`__PAUSE__` / `__STOPLOG__` / `__STARTLOG__`）または唯一の使用箇所も廃止済み（`__SHUTDOWN__`）。fabriq_studio のマーカーパレットでも既に除外されており、UX 上は事実上 deprecated だった
  - 既存プロファイル互換: 削除後のマーカーを含む旧プロファイルは `Resolve-ProfileModules` の `$invalidPaths` 経由で「module not found」warning として降格、kernel はクラッシュせず他モジュールの実行を継続する（graceful degradation）
  - 残存特殊マーカー: `__AUTOPILOT__` / `__ASYNC__` / `__RESTART__` / `__REEXPLORER__` / `__AUTO_to_<User>__` の 5 種
- §6 内部 API 一覧から `Invoke-CountdownShutdown` を削除（`__SHUTDOWN__` 削除に伴うデッドコード除去）

### 3.1.0

- **§2 公開グローバル変数に `$global:AutoConfirmMode` 追加**
  - FlexProfile dashboard の単発実行（`[Run This]`）で `Confirm-Execution` /
    `Wait-KeyPress` を短絡し、Y/N プロンプトと Press-Enter 待機をスキップする
    flag。AutoPilot のサブセット動作で、AutoPilot の inter-module wait /
    ErrorMode 分岐 / `Show-AutoPilotErrorDialog` は発火しない
  - 通常モジュールスクリプトは本グローバルを参照しない（fabriq 本体が
    FlexProfile sub-loop 内でのみ立てる、モジュールから見れば読み取り
    専用 flag）。本値を読むモジュールスクリプトを書く場合のみこの版を要求する
- FlexProfile 機能群の追加: profile CSV を state-aware に部分実行できる
  GUI（`apps/fabriq_operator/lib/flex_dashboard.ps1`）と関連 sub-loop。
  公開 API としてはモジュール側に影響なし — Profile CSV スキーマも特殊
  マーカーも不変。Linear `Execute Profile` 経路は並走運用で従来通り（FlexProfile
  安定後に Linear 撤去予定）
- 内部実装整理:
  - `resume_state.json` に optional `schemaVersion=2` フィールドを追加
    （FlexProfile resume が `SelectedOrders` / `ModuleStates` を保持）。
    Linear が書いた v1 ファイルは引き続き読み書き両方で動作（後方互換）
  - `Complete-ProfileExecution` 関数で post-profile pipeline を集約
    （`Invoke-BatchExecution` 末尾と `[cl]` 再生成の重複を解消）
  - `Invoke-FlexProfileLoop` ヘルパーで FlexProfile sub-loop を一元化
    （main loop "FlexProfile" action と Flex resume bootstrap の単一の
    真実の源）

### 3.2.0

- **§4.1 Profile CSV スキーマに任意列 `Group` 追加（後方互換 / MINOR）**
  - 同一 `Group` 値の行群を FlexProfile dashboard の Groups バー上の
    `[Run: <Group>]` ボタンで一括実行できる。実行は AutoPilot 挙動 +
    `-FinalizeOnComplete:$false`（既存 Flex ルール踏襲、完了フェーズは
    operator が `[Complete]` で手動）
  - 列は **末尾追加**（CSV ツールの列順依存リスクを最小化）。空文字列
    または列自体の欠落は「グループ無所属」を意味する
  - Linear `[Execute Profile]` は本列を参照しない（旧来挙動維持、
    Linear から見れば `_Group` 属性が module オブジェクトに増えるだけで
    無害）
  - Group 内に `__RESTART__` を含めることは可。Group 跨ぎ間の
    `__RESTART__`（Group 値が異なる）は当該 Group 実行時には skip
    される（**literal interpretation**：Group 列が batch を厳密に
    決定する契約）。Operator が RESTART を含めたい場合は明示的に
    Group 値を打つ
- §6 内部実装に Invoke-FlexProfileLoop の "RunGroup" action / Show-
  FlexDashboard の Groups バー UI / `_Group` モジュール属性を追加
  （いずれもモジュール側からは不可視）

### 3.4.0

- **Status Monitor 廃止と Execution Toolbar への役割移管（MINOR）**
  - 旧 Status Monitor (`kernel/ps1/status_monitor.ps1`、別プロセスの
    PowerShell として `Start-Process powershell.exe -WindowStyle Hidden`
    で起動されていた) は、recent な Windows Update / Defender / ASR
    ヒューリスティックでブロックされるケースが増えたため retire
  - 代替として in-process な **Execution Toolbar**
    (`apps/fabriq_operator/lib/execution_toolbar.ps1`) を新設。
    dedicated STA Runspace 上で WinForms メッセージループを回すため、
    kernel main thread がモーダル ShowDialog や Read-Host 中でも
    常時応答 (drag / Skip / Gyotaq)
  - §6 内部実装の追加: `Show-ExecutionToolbar` /
    `Hide-ExecutionToolbar` / `Update-ExecutionToolbar` / `Save-Screenshot`
  - §6 内部実装の Deprecated: `Start-StatusMonitor` / `Stop-StatusMonitor`
    (関数本体と `kernel/ps1/status_monitor.ps1` は 3.4.x 系で残置、
    3.5.0 で削除予定)
  - `kernel/common.ps1` :: `Invoke-SafeCommandAsync` の poll loop に
    `[System.Windows.Forms.Application]::DoEvents()` を 16ms 間隔で注入
    (toolbar の応答性確保)。ヘッドレス環境耐性のため try/catch ガード付き
  - kernel 公開 API §1〜§5 への影響なし。モジュールスクリプト視点では
    Capture-ScreenEvidence の自動撮影は不変
  - **本変更を要求する状況**: 旧 Status Monitor の UI 構成や
    Start-StatusMonitor / Stop-StatusMonitor を直接呼んでいた外部
    ツールがある場合のみ、この版を要求。標準的なモジュールスクリプト
    側からは要求不要

### 3.3.0

- **§4.2 `__ASYNC__` マーカー意味論を後方互換に拡張（MINOR）**
  - `async_config.json` に新フィールド `DefaultAsync` を追加。
    shipped default は `true` で、profile 内の `__ASYNC__` マーカーの
    有無に関わらず全モジュールが監視付き Runspace 経路で実行される
  - `__ASYNC__` マーカー自体は idempotent な ON-only no-op として
    後方互換保持（既存 profile は無変更で動作）
  - kill switch `async_config.json.Enabled=false` は引き続き優先
    （`DefaultAsync=true` であっても全モジュールが同期経路に降格）
  - `DefaultAsync` フィールドが欠損／旧 config を使用する環境では
    `Get-FabriqAsyncConfig` が `false` にフォールバックし、従来通り
    マーカー必須の挙動を維持する（環境差分での silent な挙動変化を回避）
  - 本変更を要求するのは "profile に `__ASYNC__` を書かなくても
    async が効くことを前提とした profile" を配布する場合のみ。
    マーカーを明示的に置く profile は引き続き 2.1.0 で動作可能

### 3.5.0

- **§3.1 に自己参照トークン `__SELF__` 追加（後方互換 / MINOR）**
  - hostlist のセル値 `__SELF__` を `Set-SelectedHostEnvironment` が入室時に実行中 PC の live 値（`Get-CurrentPCInfo`）へ列文脈で解決し `SELECTED_*` に流す
  - 解決は入室時に1回・baked。resume は baked 値を復元するため `__RESTART__` 跨ぎや PC 名変更で再追従しない
  - 対応列: OldPCName/NewPCName・Ethernet/Wifi の {IP,Subnet,Gateway}・DNS1-4。非対応列（Pin/Printer）や解決不能は空＋警告
  - `SELECTED_*` の契約（名前/型/有無）は不変＝モジュール透過。本トークンを使う hostlist を配布する場合のみこの版を要求
- **§1.6 破壊的削除ガード 2 関数追加（後方互換 / MINOR）**: `Test-FabriqProtectedPath` / `Test-FabriqSafePathComponent`
  - directory_cleaner の実績ある `Test-ForbiddenPath` ゲートを common.ps1 へ昇格し、ワイルドカード leaf 対応（親ディレクトリ検証）を追加したもの。CLAUDE.md §8（再帰削除前のパス検証ガード必須）をコードで強制する共通部品
  - 利用モジュール（history_destroyer / file_delete / profile_delete / driver_config）はこの版を要求（`REQUIRES_KERNEL` 3.5.0）。既存モジュールの挙動・他の公開 API への影響なし
- **§6 deprecated 撤去（内部 / API 影響なし）**: 3.4.0 で deprecated 宣言済みの旧 Status Monitor（`Show-MonitorFailureDialog` / `Start-StatusMonitor` / `Stop-StatusMonitor`、`kernel/ps1/status_monitor.ps1`、`kernel/ps1/art_display.ps1`）を予定どおり削除。後継は in-process Execution Toolbar（3.4.0〜）で機能損失なし
  - ※ `KERNEL_VERSION` 実ファイルの昇格はリリース指示時（現行 `3.4.1` 据置・本節は `[Unreleased]`）

### 3.8.0

- **§1.10 `Clear-FabriqResumeState` 追加（後方互換 / MINOR）**: `resume_state.json` を削除し、消えたことを
  確かめて bool で返す。内部実装の `Remove-ResumeState`（失敗を見逃す）はモジュールから呼ばないこと。
  `sysprep_config` が本版を要求（`REQUIRES_KERNEL` 3.8.0）。古いカーネルでは、`sysprep_config` は何も配置せずに
  Error で止まる
- **§4.2 `__AUTO_to_<User>__` は一回限り（MINOR）**: 使い終わった自動サインインの設定（平文パスワードを含む）を fabriq が消す。
  プロファイルの最後に置き、Complete 後の再起動でサインインさせる使い方はできなくなる。カーネルと
  `autologon_config`（1.3.0 以降）の両方が必要（`REQUIRES_KERNEL` は不変）

### 3.9.0

- **§4.1 Profile CSV と hostlist.csv に任意列 `HostGroup` 追加 + §3.1 `SELECTED_HOST_GROUP` 追加（後方互換 / MINOR）**:
  プロファイルの行を、選んだ PC が持つ名前で絞る。列のない CSV は従来と同じ動き。
  モジュール側の対応は不要（`REQUIRES_KERNEL` は不変）

### 3.7.0

- **§4.2 `__AUTO_to_<User>__` 行の `Segment` 伝播（後方互換 / MINOR）**: `Resolve-ProfileModules` が
  AUTO 行にも `_Segment` を付与し、`Invoke-BatchExecution` が `FABRIQ_SEGMENT` に流すようになった
  （通常行と同じ扱い。従来は AUTO 行の `Segment` 列が黙って無視されていた）。表示名にも `[seg:<値>]` が付く。
  用途は `autologon_config` の `__AUTO_to_[HOSTUSER]__`（`local_user_host_list.csv` を Segment で絞る）。
  既存プロファイルへの影響は「AUTO 行に `Segment` を書いていた場合に `autologon_list.csv` へもフィルタが
  掛かるようになる」点のみ（従来その記述は無効だったため実質ゼロ）。`autologon_config` が本版を要求
  （`REQUIRES_KERNEL` 3.7.0）
  - ※ `KERNEL_VERSION` 実ファイルの昇格はリリース指示時（現行 `3.6.2` 据置・本節は `[Unreleased]`）


- **§1.11 UI ユーティリティ `New-UiFont` 追加（後方互換 / MINOR）**: DPI モード中立な WinForms
  フォント生成（pt→96dpi 等価 px + `GraphicsUnit.Pixel` 固定）。プロセスがモジュール初回実行時の
  `Capture-ScreenEvidence` で不可逆に DPI-aware 化する構造下で、125%/150% 環境の UI 崩れを防ぐ
  （fabriq_checksheet 実証方式の移植）。GUI を持つモジュール（pianist / manual_kitting_assistant /
  temp_ipaddress_config / printer_delete）が本版を要求（`REQUIRES_KERNEL` 3.7.0）
  - ※ `KERNEL_VERSION` 実ファイルの昇格はリリース指示時（現行 `3.6.2` 据置・本節は `[Unreleased]`）

- **§1.2 `Resolve-ModuleDataPath` 追加 + §3.2 `FABRIQ_PROFILE_DATA_DIR` 追加（後方互換 / MINOR）**:
  プロファイル別データオーバーレイ Phase 1（dev/PROFILE_DATA_OVERLAY_PLAN.md / TM t-0095）。
  `profiles/<name>/` を PDF として `Import-ModuleCsv` の読込前に解決（88 ファイル/100 呼出を
  無改修で吸収）。コンテキスト無しは恒等写像＝従来動作と完全同一。resume_state.json に
  `ProfileDataDir` を追加（v1 追加フィールド、再起動後の fail-closed 検証用）。
  `Test-Path` 前置きを持つ 8 モジュール（firewall_config / firewall_rule_config /
  local_user_config / office_license_config / printer_delete / printer_driver_config /
  windows_license_config / history_destroyer）が本関数を呼ぶため `REQUIRES_KERNEL` 3.7.0
  - ※ `KERNEL_VERSION` 実ファイルの昇格はリリース指示時（現行 `3.6.2` 据置・本節は `[Unreleased]`）

- **§1.2 `Get-ModuleDataFiles` 追加 + `Resolve-ModuleDataPath` のディレクトリ対応（後方互換 / MINOR）**:
  プロファイル別データオーバーレイ Phase 2（同計画書 §12）。資材フォルダ（driver/ certs/ xml/ file/
  source/ INF/ prompt/ 等）を**フォルダ単位 all-or-nothing** で解決し、`reg_hklm` / `reg_hkcu` 系の
  複数 CSV 列挙を**モジュール単位 all-or-nothing** で解決する。ディレクトリ対応は「PDF 側にフォルダが
  存在する」ときだけ効くため、コンテキスト無し・PDF にフォルダ無しは Phase 1 と同一の恒等写像。
  併せて csv.load テレメトリの `resolvedFrom` 判定を「パスが変化したか」から「最終パスが PDF 配下か」に
  是正し（`Get-ModuleDataFiles` 経由で得た PDF 側パスが `module` と誤記録されるのを防止）、
  HTML チェックリストの Meta に `Data Set`（PDF 名 / `(module defaults)`）を追加（§4.3 の採用元記録）
  - ※ `KERNEL_VERSION` 実ファイルの昇格はリリース指示時（現行 `3.6.2` 据置・本節は `[Unreleased]`）

- **§1.2 `Resolve-ModuleDataPath -ForWrite` 追加（後方互換 / MINOR）**: プロファイル別データ
  オーバーレイ Phase 3（同計画書 §13）。backup / export の**書き込み先**を PDF 側に寄せ、
  backup → restore の対を PDF 内で閉じる。`-ForWrite` は存在判定なしで PDF 側パスを返し、
  **ディレクトリは作成しない**（解決の副作用で空フォルダが生えると後続の読み解決が変わるため。
  6 モジュールの書き側は全て自前でディレクトリを生成済み）。表示は `-> profile (X) [write]` と
  向きで読みと区別し、dedup キーも独立（同一バッチ内の読み行を潰さない）。
  backup/restore 6 対（acl_config / reg_template / firewall_rule_config / desktop_icon_config /
  driver_config / default_app_config）が本スイッチを使うため `REQUIRES_KERNEL` 3.7.0
  - ※ `KERNEL_VERSION` 実ファイルの昇格はリリース指示時（現行 `3.6.2` 据置・本節は `[Unreleased]`）

### 3.6.0

- **§4 特殊マーカーに `__GATE__` 追加（後方互換 / MINOR）**: 前進バリア（TM t-0073）
  - `Invoke-BatchExecution` が、直前ゲート〜当該 `__GATE__` の窓に `Error`/`Partial` または **Post-Apply Verification 失敗（`Verified=False`）** を持つモジュールがある間、当該マーカ以降の `Order` の実行を拒否する（admission control）。判定は各モジュール実行直前に live な状態（当該 run の蓄積 + session history）で動的に行うため、フォワード実行中に発生した失敗もゲートで止まる。`Success`（かつ `Verified` が `True`/`$null`）/`Skipped`/`Cancelled`/`Pending` はブロックしない。`Verified=False` は「適用は成功扱いだが読み返し検証が不一致＝設定が効いていない」を意味し、下流依存を守る趣旨からブロック対象に含む
  - ブロックされたモジュールは未実行（`Pending`）のまま据え置き、`ModuleResult` 契約は不変（新ステータス無し）。`__GATE__` を含まない既存 profile は挙動完全不変
  - FlexProfile dashboard は同じ判定で該当行をグレーアウト（チェックボックス + Run 無効化・`Log` は有効）。enforcement の権威は kernel 側で、UI はその反映
  - 内部ヘルパ `Get-FabriqGateBarrier`（common.ps1）を新設。最初の未充足ゲートの `Order` を返す純関数（kernel と bundled fabriq_operator が consume、外部契約ではない）
  - 本マーカを使う profile を配布する場合のみこの版を要求（`__RESTART__` 等と同様、profile 作者向け）
  - ※ `KERNEL_VERSION` 実ファイルの昇格はリリース指示時（現行 `3.5.0` 据置・本節は `[Unreleased]`）

### 判定ルール

モジュールの `Min Kernel API` は、そのモジュールが使用している公開 API の「導入バージョンの最大値」。

例:
- `Show-Info` + `Import-ModuleCsv` + `New-ModuleResult` のみ使用 → Min Kernel API = **2.0.0**
- 上記に加えて 2.2.0 で追加される新 API を使用 → Min Kernel API = **2.2.0**

プロファイル側（特殊マーカー）の依存はモジュールの `REQUIRES_KERNEL` には含めない（マーカーは kernel が解釈するため、モジュールスクリプト単体の動作には影響しない）。

---

## 9. 更新・オーバーレイ契約（外部ツール向け公開契約）

fabriq 本体の再配布・in-place 更新（site-specific データを保持したままフレームワーク側だけ差し替える）を行う **外部ツール**（代表: fabriq_studio、および `dev/build_framework_patch.ps1`）が依存する契約を本節で明文化します。

### 9.1 真実の源: `dev/framework_overlay_rules.json`

更新ルールは本 JSON に集約されます。schemaVersion 付き。外部ツールは必ずこのファイルを読んでルールを解釈してください。フィールド仕様は JSON 内 `description` および以下。

| キー | 型 | 意味 |
|---|---|---|
| `schemaVersion` | int | マニフェストのスキーマ版。現行 `1`。破壊的変更時に 2 へ |
| `excludeDirsTopLevel` | string[] | robocopy レベルで除外するトップレベルディレクトリ（`.git`, `.claude`, `evidence`, `logs`） |
| `excludeDirsRecursive` | string[] | 再帰的に丸ごと除外するディレクトリ（`profiles` が該当）。**overlay 対象から常時外す** |
| `excludeFilesKernelLevel` | string[] | カーネル配下の個別除外ファイル（`hostlist.csv` / `workers.csv` / `log_destinations.csv` / runtime artifact 全般 / `passphrase_verify.txt` 等） |
| `moduleCsvWhitelist` | string[] | `modules/` 配下の CSV のうち framework 扱いとするホワイトリスト（`module.csv`, `preset.csv` のみ） |
| `bundles.kernel` | object | カーネル bundle の定義（version source + include paths） |
| `bundles.module` | object | モジュール bundle の定義（パターン） |

### 9.2 Bundle 定義

| Bundle | Version ファイル | 対象パス |
|---|---|---|
| **kernel** | `kernel/KERNEL_VERSION` | `kernel/`, `apps/`, `commands/`, `dev/`, `tests/`, `Fabriq.exe`, `README.md`, `CHANGELOG.md`, `CLAUDE.md`, `LICENSE` |
| **module:\<name\>** | `modules/{std,ext}/<name>/VERSION` | `modules/{std,ext}/<name>/`（ただし `moduleCsvWhitelist` 以外の CSV は除く） |

`apps/` / `commands/` / `dev/` は個別 `VERSION` を持たず、kernel bundle と同期して動きます。

### 9.3 site-specific の絶対保護

以下は **更新時に絶対に上書きしない**：

- `profiles/` 配下全ファイル（`Master_*.csv`, `Custom Plan.csv`, `sysprep.csv`, `_test_harness*.csv`, `easy_template/` 等すべて。プロファイル書式のアップデートが入っても既存を優先）
- `excludeFilesKernelLevel` に列挙された kernel 配下ファイル
- `modules/**/*.csv` のうち `moduleCsvWhitelist` 以外のもの（`_list.csv` ファミリ、`office_key.csv`, `license_key.csv`, `domain.csv` 等）
- ランタイム成果物（`kernel/json/*.json`, `art_pulse.txt`, `skip_request.flag`, `passphrase_verify.txt`, `silence.flag` 等）

### 9.4 SemVer 比較セマンティクス

bundle 単位でバージョンを比較：

| template VERSION | target VERSION | 期待動作 |
|---|---|---|
| `1.2.0` | `1.1.0` | **UPDATE**（overlay 実行） |
| `1.2.0` | `1.2.0` | SKIP（同版） |
| `1.2.0` | `1.3.0` | SKIP（target 側が新しい。ツールによっては警告表示推奨） |
| `1.2.0` | VERSION ファイル欠損 | UPDATE（target を lazy seed） |
| なし | `1.0.0` | SKIP（template 側に VERSION 未打刻） |
| なし | なし | SKIP |

バージョン文字列は `^(\d+)\.(\d+)\.(\d+)$` 形式。pre-release / build metadata は現行不使用。

### 9.5 `REQUIRES_KERNEL` 事前チェック

モジュール bundle を overlay する前に、template 側のそのモジュールの `REQUIRES_KERNEL` と target 側の現行 `kernel/KERNEL_VERSION` を比較：

- `REQUIRES_KERNEL > 現行 kernel` の場合、**先に kernel bundle を overlay する** か、当該モジュール更新を block してユーザに kernel 更新を促す
- この順序を守らないと、新モジュールが古いカーネルの未提供 API を呼んで実行時エラーになる

### 9.6 新モジュール / 欠損モジュールの扱い

- **template にあり target にないモジュール**: overlay で追加（`_list.csv` は copied されない。operator が Fabriq Studio で設定 CSV を新規作成）
- **target にあり template にないモジュール**: site-custom モジュールと見なし **保持**（touched しない）

### 9.7 更新前の安全チェック（推奨）

外部更新ツールが overlay 実行前に必ず確認すべき状態：

| チェック | 目的 |
|---|---|
| `Fabriq.exe` プロセスが実行中でないこと | ファイルロック回避 |
| `kernel/json/resume_state.json` 不在 | キッティング中断中の更新を避ける |
| target の `kernel/KERNEL_VERSION` と全 module の `REQUIRES_KERNEL` の整合 | 更新後のランタイム互換性保証 |
| target フォルダのバックアップ取得 | ロールバック経路確保 |

### 9.8 schemaVersion の後方互換

`dev/framework_overlay_rules.json` の `schemaVersion` フィールドが将来 `2` 等に上がった場合、外部ツールは未対応バージョンを検知したら**処理を拒否して明示エラー**を返す責任があります（黙って部分動作しない）。現行 `1` のスキーマは下位互換を維持する形で進化させる方針。

---

## 10. Evidence Manifest 契約（外部 evidence consumer 向け公開契約）

`evidence_config` モジュールが収集後に出力する `manifest.json` を、外部 evidence consumer ツール（代表: `fabriq_evidence_manager`）が前方互換に消費するための契約を本節で明文化します。

### 10.1 真実の源: `kernel/EVIDENCE_MANIFEST.md`

manifest スキーマ・status セマンティクス・前方互換ルールはすべて `kernel/EVIDENCE_MANIFEST.md` に集約されます。schemaVersion 付き。外部ツールは必ず本ドキュメントを参照して manifest を解釈してください。

### 10.2 配置

```
{evidenceBaseDir}/pc_information/{collectionDir}/manifest.json
```

1 evidence_config 実行 = 1 manifest.json。再実行時は `manifest.json.bak` に rotate（1 世代保持）。

### 10.3 schemaVersion=1 の必須フィールド

| フィールド | 型 | 用途 |
|---|---|---|
| `schemaVersion` | int | 現行 `1`、破壊的変更時に `2` |
| `manifestType` | string | 固定 `"fabriq-evidence-manifest"` |
| `evidenceConfigVersion` | string | manifest を書いた evidence_config モジュールの SemVer |
| `fabriqKernelVersion` | string | manifest 書き込み時点の `kernel/KERNEL_VERSION` |
| `collectedAt` | string (ISO 8601) | 収集開始日時 |
| `computerName` / `hardwareUniqueId` / `selectedNewPcName` | string | PC 識別 3 点組 |
| `sections[]` | array | `{ id, title, files, status, reason, elapsedMs }` |
| `summary` | object | `{ sectionCount, successCount, skippedCount, failedCount, partialCount }` |

### 10.4 status enum

`Success` / `Skipped` / `Failed` / `Partial` の 4 値。詳細は `EVIDENCE_MANIFEST.md` §3.3。

### 10.5 schemaVersion 後方互換

- 未知 major 版を検知した外部ツールは **legacy mode（manifest 無視 + ファイル列挙）にフォールバック** すること。silent な部分動作は禁止
- 未知 section ID は **raw 表示**してクラッシュさせない
- 未知 status 値は **Failed 扱い** で安全側に倒す
- フィールド追加（後方互換）は schemaVersion=1 内で許容、削除・改名・型変更は schemaVersion 昇格を伴う

### 10.6 manifest 不在の旧 evidence

manifest.json 不在の旧形式 evidence（kernel 2.2.1 以前 / evidence_config 1.2.0 以前で収集されたもの）も外部ツールはサポートし続けることが期待されます。manifest が無ければファイル列挙ベースで動作する従来挙動を維持してください。

### 10.7 詳細仕様

完全なスキーマ、サンプル、ディレクトリ表現（`files[]` の `/` 末尾規則）、Partial の使い方等は `kernel/EVIDENCE_MANIFEST.md` を参照。

---

## 11. 変更履歴

公開 API の追加・変更は同一コミット内で本ドキュメントに反映され、`KERNEL_VERSION` の昇格と同期します（CLAUDE.md ルール G）。詳細は `CHANGELOG.md` を参照。
