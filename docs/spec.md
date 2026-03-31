# AMAT派遣アプリ 統合仕様書（暫定版）

- ステータス: 暫定（今後頻繁に更新予定）
- 最終更新日: 2026-03-31
- 管理方針: 本仕様書（本リポジトリ）を正とし、更新は原則PRで反映する（軽微な誤字修正等は直接コミットも可）

---

## 1. 基本方針・システム構成

- **個別アプリ運用**: 災害（イベント）は同時に複数発生しうるため、運用を分離する。1災害につき、1つのGoogleスプレッドシート、1つのAppSheetアプリ、1つのGoogleフォームを作成する。
- **アクセス権限とアカウント**: 病院側のログインは「1チームにつき1つのGmail」を使用し、災害を跨いで使い回す。派遣チームが自病院に到着（撤収完了）した時点で、事務局が撤収完了日を入力し、当該アプリの許可ユーザーからチーム用Gmailを削除する。
- **ドライブフォルダ運用**: Googleドライブに親フォルダを固定で用意し、発災の都度その配下に「災害フォルダ」を作成してフォームとスプレッドシートを格納する。
- 災害フォルダの命名規則: YYYYMMDD_災害名
  YYYYMMDD: 発災日（例: 20260330）
  災害名: 災害の名称（例: 台風12号、最大30文字）
- 注意: 災害名には日本語、英数字、一部記号（-や_）のみ使用可能（英数字、記号は半角のみ）。全角文字が含まれている場合、エラーをスローし、ユーザーに修正を促す。エラーが発生した場合、ポップアップで通知し、該当セルを赤色にハイライトする。
  例: 20260330_台風12号

- GASスクリプト案：GitHubで管理
  function initializeSettingsSheet() {
    const sheetName = 'Settings';
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    try {
      let sheet = spreadsheet.getSheetByName(sheetName);
      if (!sheet) {
        sheet = spreadsheet.insertSheet(sheetName);
      }
      const data = [
        ['parent_folder_id', '1a2b3c4d5e6f'],
        ['event_folder_name', '20260330_台風12号'],
        ['default_event_date', '2026/03/30']
      ];
      sheet.clear();
      sheet.getRange(1, 1, data.length, 2).setValues(data);
    } catch (error) {
      Logger.log(`Error initializing Settings sheet: ${error.message}`);
      SpreadsheetApp.getUi().alert(`エラー: Settingsシートの初期化中に問題が発生しました。\n${error.message}`);
      throw new Error('Settingsシートの初期化中にエラーが発生しました。');
    }
  }

---

## 2. データモデル・シート構成（スプレッドシート）

### 2.1 Settings（設定シート）

- GASが参照する運用設定（固定の親フォルダID、災害フォルダ名等）を事務局が管理するためのシート。A列をキー（snake_case、英数字のみ）、B列を値（型: 文字列、数値、日付など）とする。

- 必須キー例:
  parent_folder_id: 親フォルダID（文字列）
  event_folder_name: 災害フォルダ名（文字列）
  default_event_date: デフォルト発災日（日付）

- 未入力の場合、以下のデフォルト値を使用する:
  parent_folder_id: 空文字列（エラーをスローし、処理を中断）
  event_folder_name: 空文字列（エラーをスローし、処理を中断）
  default_event_date: 空文字列（エラーをスローし、処理を中断）

- 設定例:
  キー	値	用途
  parent_folder_id	1a2b3c4d5e6f	Google Driveの親フォルダID、parent_folder_idは、Google Driveの親フォルダを指定するために使用されます。このフォルダの配下に災害フォルダが作成されます。
  event_folder_name	20260330_台風12号	災害フォルダの名前
  default_event_date	2026/03/30	デフォルトの発災日（未入力時に使用）

- バリデーションルール:
  エラーを検知した場合、該当セルを赤色にハイライトし、エラーメッセージをポップアップで表示する。
  parent_folder_id: Google DriveフォルダID形式（英数字のみ、長さ12～64文字）。
  エラー例: 「フォルダIDが無効です: 文字数が不足しています」
  event_folder_name: YYYYMMDD_災害名形式。
  エラー例: 「フォルダ名が無効です: フォーマットが不正です」
  default_event_date: YYYY/MM/DD形式の日付。
  エラー例: 「日付が無効です: YYYY/MM/DD形式で入力してください」

- エラー時の対応:
  parent_folder_idが空の場合: 「親フォルダIDが未設定です」というエラーメッセージを表示し、処理を中断。
  event_folder_nameが空の場合: 「災害フォルダ名が未設定です」というエラーメッセージを表示し、処理を中断。
  default_event_dateが空の場合: 「デフォルト発災日が未設定です」というエラーメッセージを表示し、処理を中断。

- エラー時の処理フロー:
  エラーを検知した場合、該当セルを赤色にハイライトし、エラーメッセージをポップアップで表示する。
  - エラー例:
    parent_folder_id: 「フォルダIDが無効です: 文字数が不足しています」
    event_folder_name: 「フォルダ名が無効です: フォーマットが不正です」
    default_event_date: 「日付が無効です: YYYY/MM/DD形式で入力してください」

- GASスクリプト案:GitHubで管理
  function highlightErrorCell(sheet, row, column, message) {
    const range = sheet.getRange(row, column);
    range.setBackground('red');
    SpreadsheetApp.getUi().alert(`エラー: ${message}`);
  }
    

### 2.2 Event（災害情報マスタ）

- アプリ内に単一行で存在し、当該災害のメタ情報（表示名、採番用短縮名、発災日、撤収完了日など）を管理する。
  event_id: UUID形式（自動生成）
  short_name: 災害名の短縮形（例: 台風12号 → T12）
  start_date: 発災日（YYYY/MM/DD形式）
  end_date: 撤収完了日（YYYY/MM/DD形式、任意）

### 2.3 HospitalMaster テーブル
- 目的
  病院に関する基本情報を管理する。

- スキーマ
  列名	データ型	説明
  HospitalID	VARCHAR	病院の一意識別子 (例: HOSP-001)
  HospitalName	TEXT	病院名
  Address	TEXT	病院の住所
  Phone	VARCHAR	病院の代表電話番号
  CreatedAt	DATETIME	レコード作成日時
  UpdatedAt	DATETIME	レコード更新日時
- データ例
  HospitalID	HospitalName	Address	Phone	CreatedAt	UpdatedAt
  HOSP-001	Tokyo General	Tokyo, Japan	03-1234-5678	2026-03-01 10:00:00	2026-03-15 12:00:00
  HOSP-002	Osaka Medical	Osaka, Japan	06-9876-5432	2026-03-02 11:00:00	2026-03-16 13:00:00

### 2.4 Teams テーブル
- 目的
  病院内のチーム情報を管理し、各チームがどの病院に属しているかを明確にする。

- スキーマ
  列名	データ型	説明
  TeamID	VARCHAR	チームの一意識別子 (例: TEAM-001)
  HospitalID	VARCHAR	紐づく病院の識別子 (HospitalMaster.HospitalID)
  TeamName	TEXT	チーム名
  ContactName	TEXT	チームの連絡担当者名
  ContactPhone	VARCHAR	チームの連絡先電話番号
  CreatedAt	DATETIME	レコード作成日時
  UpdatedAt	DATETIME	レコード更新日時

- データ例
  TeamID	HospitalID	TeamName	ContactName	ContactPhone	CreatedAt	UpdatedAt
  TEAM-001	HOSP-001	Emergency Unit	John Doe	03-1111-2222	2026-03-01 10:30:00	2026-03-15 12:30:00
  TEAM-002	HOSP-001	Surgery Unit	Jane Smith	03-3333-4444	2026-03-01 11:00:00	2026-03-15 13:00:00
  TEAM-003	HOSP-002	Cardiology	Alice Brown	06-5555-6666	2026-03-02 11:30:00	2026-03-16 13:30:00

### 2.5 Persons（個人マスタ）

- 同一人物を災害・チームを跨いで一意に識別・追跡するためのマスタ。
- 主要列: person_id（UUID）、氏名、氏名_正規化、性別（男/女）、生年月日（Date/任意）、携帯TEL、メールアドレス、AMAT資格有無（有/無/不明）、AMAT資格番号。

### 2.6 MemberDeployments（隊員出動割当）

- 「今回の災害における、1人の隊員の、1チームへの所属」を表す（現在どのチームとして出動しているかを表現）。
- 主要列: 隊員出動ID（UUID）、回答ID、行ID（Hospitals参照）、person_id、No.（必須）、職種、職種その他、性別、氏名（原文）、生年月日（原文）、要確認フラグ、要確認理由。

### 2.7 InviteCodes（招待コード管理）

- チーム（Hospitals行ID）単位で事務局が手動発行する。
- 仕様: 6桁の数字。有効期限なし、入力失敗制限なし。初回ログイン時の紐付け成功時点で自動失効（is_active=FALSE）となる。重複はスプレッドシートの条件付き書式で検知する。

### 2.8 Bindings（ログインメール紐付け）

- ログイン用のチームGmailアドレスと、Hospitals（統合）の行IDを紐付ける。1チームにつき最大1件で上書き更新される。

### 2.9 ChronoLog（クロノロ・活動状況 統合）

- 本部の情報やり取りと、救護班の活動記録を1つのテーブルに統合し、種別とビューで出し分ける。
- 主要列: event_id、記録作成時刻（編集不可）、発生時刻、主体種別（本部/救護班）、主体ID（本部名/班名）、記録種別（情報連絡/活動/移動/その他）、発、受、連絡手段、内容、現在地（Location型）、目的地（任意）、対象病院（Hospitals参照）。
- 閲覧制限の拡張用列: 将来的な機能拡張に備え、「公開範囲」「閲覧許可主体ID」列を保持する（現時点では全ユーザーが全件閲覧可能）。

### 2.10 Users（ユーザーマスタ）

- 事務局が管理。AppSheet内で `USEREMAIL()` をキーとして所属病院を引き当て、「マイクロノロ」等の絞り込みに利用する。

---

## 3. フォームおよび隊員名簿Excelの仕様

### 3.1 Googleフォーム（一次回答）

- 1災害につき1つの専用フォームを作成する。回答は「フォームの回答」シートに追記される。
- フォーム列（日本語固定）:
  - タイムスタンプ
  - 病院名
  - 連絡担当者氏名
  - 部署・役職
  - TEL
  - メールアドレス
  - チーム名
  - 隊員名簿（Excelファイル）
  - 取込状況
  - 取込時間
  - 取込メッセージ
  - コピー先ファイルID
  - コピー先ファイル名
  - コピー先フォルダID
  - 回答ID（UUID）

### 3.2 隊員名簿Excel（アップロードファイル）

- 形式: `.xlsx` のみ許容。名簿上部の特定セルから「DSST用アドレス」を読み取る。
- 職種リスト（固定マスタ）:
  - 医師、保健師、助産師、看護師、薬剤師、診療放射線技師、臨床検査技師、臨床工学技士、理学療法士、作業療法士、言語聴覚士、管理栄養士、視能訓練士、救急救命士、その他。
- 入力規則:
  - 「職種=その他」の場合のみ「職種その他」が必須。
  - 生年月日は `YYYY/MM/DD` 優先で、空欄や文字列「調整中」も許容する。

---

## 4. GAS自動取込・データ処理仕様

### 4.1 駆動方式とトランザクション

- 自動駆動: フォーム送信トリガー（`onFormSubmit`）でGASを自動実行する。
- 再取込（Staging方式）: 事務局がExcelを直接修正してメニューから再実行可能。対象の「回答ID」をキーとして、同一テーブル内で「新規生成→成功後に旧データ削除」の疑似トランザクションを行う。
- ファイルコピー: 災害フォルダ配下の「隊員名簿」フォルダへExcelをコピーして保管する。

### 4.2 同一人物判定（Persons解決）と例外処理

- 照合キー: 正規化（空白除去等）した「氏名」＋日付のみに丸めた「生年月日」。
- 要確認対応: 複数候補がヒットした場合や、氏名が「調整中」の場合は自動紐付けせず、`MemberDeployments.person_id` を空欄のまま登録し、要確認フラグ=TRUE とする。
- 後日、事務局がスプレッドシート上で `person_id` を手動入力し、要確認を解消する。

### 4.3 バリデーションとメッセージ（NG / WARN）

- NG（取込失敗）: 氏名が空欄の隊員行が存在する場合や、職種・職種その他の入力ルール違反。当該回答の取込を全体として失敗させる。
- WARN（取込継続）: 生年月日の変換不能、性別（男/女以外）、連絡先の形式不正は警告として取込を継続する。
- 取込メッセージ: 成功時・失敗時・警告時ともに「No. や原因となった値」など行を特定できる情報を固定フォーマットで「フォームの回答」シートに書き込む。

### 4.4 隊員構成の自動生成

- `MemberDeployments` を集計し、`Hospitals.隊員構成` に `合計N（男x・女y・調整中z）` の形式で文字列を自動生成する。`person_id` 未確定や性別不明は「調整中」に合算する。

---

## 5. アプリ画面（AppSheet）構成

- 基本として、データは共通テーブルを中心に置き、スライスとダッシュボードを用いて役割別に画面を構築する。
- 共通（または役割別）の主要画面:
  - **AMAT出動状況**: 隊（Team）単位のステータス（出動待機、派遣待機、派遣中、撤収）を表示し、クリックで隊の構成、さらに本部権限であれば隊員詳細へとドリルダウンする。
  - **クロノロ / 病院活動状況**: `ChronoLog` のスライス。記録種別（情報連絡／活動）やグループ（病院毎／日毎）でビューを分ける。
  - **マイクロノロ / マイ活動状況**: `USEREMAIL()` に紐づく所属施設で絞り込んだ `ChronoLog` の一覧。
  - その他の画面（活動方針、指揮系統図、コンタクトリスト、宿泊管理、事務局専用ファイル等）は、今後の追加開発にて対応予定。