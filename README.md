<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# TermAddIn_LxiRaw - LAN（LXI）SCPI Raw Socket 通信エクステンション

👉 [← TermAddIn 統合本体に戻る](https://github.com/Monaca-App/TermAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-TermAddIn%20Extension-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Released-brightgreen.svg)]()

## 📖 概要

**TermAddIn_LxiRaw** は、Excel 総合通信アドイン **TermAddIn** 上で動作する **LAN（LXI）計測器向け SCPI Raw Socket 通信専用エクステンション（`TermAnalysis.LxiRaw`）** です。

NI-VISA や Keysight IO Libraries、Bonjour などの外部ドライバ・ランタイムを一切インストールすることなく、Windows 標準の TCP ソケット（既定ポート `5025`）だけでデジタルマルチメータ（DMM）、オシロスコープ、直流電源、電子負荷、スペクトラムアナライザ等の LAN 対応計測器を Excel ワークシート上から直接自動制御できます。

VBA マクロを一切記述することなく、 **標準の `.xlsx`（マクロ無効ブック）形式のまま SCPI コマンド送受信・測定値のセル自動展開・IEEE 488.2 バイナリブロック波形取得** を最小コストで実現します。

> [!NOTE]
> **利用前提およびライセンス体系**  
> 本エクステンションは [TermAddIn 本体](https://github.com/Monaca-App/TermAddIn) 上で動作する選択購入型の独立エクステンションとして提供しています。  
> ライセンスは **`TermAddIn_LxiRaw` 個別ライセンス（一括 ¥32,000 / 月額 ¥3,000 / 週額 ¥1,000・税別）** です（ライセンス未配置時は 10 分間の期間限定試用モードで動作します）。

---

## ✨ 主な機能・特徴

1. **外部 VISA ドライバ・Bonjour 一切不要（完全 Pure C# / .NET 標準完結）**
   * NI-VISA やベンダー製 IO ライブラリの導入・バージョン競合を完全に排除し、`.NET Framework 4.8` 標準機能のみで安定稼働します。
2. **SCPI Raw Socket（TCP 5025 等）によるシンプル・高速な計測器制御**
   * 送信ターミネータ切替（既定 `LF` / `CRLF` / `CR` / `NONE`）、タイムアウト付き改行終端読取、単独受信（`LxiRaw_Receive`）＋共通受信ワークバッファ連携（`Set_Data`）により、SCPI 機器から非 SCPI 独自プロトコル機器まで柔軟に制御できます。
3. **IEEE 488.2 バイナリブロック解析（オシロ波形・画面キャプチャ取得）**
   * 共通基盤 `TermAnalysis.Lxi.Core`（無償同梱）の `Ieee4882BlockParser` により、Definite Length Block（`#<d><len><data>`）および Indefinite Length Block（`#0<data>\n`）を厳密に読み切ってファイル保存または HEX 文字列格納できます。
4. **IPv4 / IPv6 デュアルスタック ＆ 共通基盤 `TermAnalysis.Lxi.Core` 標準同梱**
   * 統一されたプロパティ画面（`UcLxiProperties`）で IPv4 / IPv6 アドレス（`::1`, `[fe80::1%eth0]` 等）およびホスト名を設定でき、共通基盤 `TermAnalysis.Lxi.Core` のセッション管理・探索ライブラリが標準同梱されています。
5. **生成 AI プロンプトによる CSV コマンド自動生成 ＆ `TermEmulator` 仮想スレーブ連携**
   * [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) と同様、計測器の仕様書 PDF から機器コマンド定義 CSV（ミニシーケンス）を自動生成する **生成 AI プロンプト（`*_prompt.md`）** に加え、実機なしで即動作する **サンプル CSV（`*.csv`）・実行ボタン付き Excel サンプルブック（`*.xlsx`・ActiveX 非依存）・TermEmulator 用プロファイル（`*.temu.xml`）の 4 点セット（全 6 機種）** を標準同梱しています。 **[TermEmulator](https://github.com/Monaca-App/TermEmulator)** の `LxiRaw` 仮想スレーブ（`TermAddIn_LxiRaw.License` 相互共用）および **[c2c](https://github.com/Monaca-App/c2c)** の TCP モニターにより、実機なしで基本 SCPI 通信を検証できます。

---

## 🖥️ GUI 画面の構成と操作方法

TermAddIn メイン画面の **[通信モード(M)]** で **LXI Raw Socket (SCPI 5025)** を選択し、 **[通信ポート(C)] ➔ [プロパティ(P)]** を開くと、本エクステンション専用の **「LXI Raw」タブ** が表示されます。

![TermAddIn_LxiRaw 通信設定画面](./Manual/LxiRaw/images/term_properties_lxiraw.svg)

* **SCPI Raw Socket 接続設定**: 計測器のホスト／IP アドレス（IPv4 / IPv6 対応）、ポート番号（既定 `5025`）、IP 優先モード、サブアドレス／ドメイン、およびタイムアウト（既定 `5000` ms）を設定します（終端デリミタ `LF` / `CRLF` は `LxiRaw_Mode` コマンドで指定）。
* **仮想計測器検証**: `TermEmulator` の LXI Raw 仮想計測器へ `127.0.0.1:5025`（または `[::1]:5025`）で接続し、実機なしで SCPI 自動計測をテストできます。
* **詳細マニュアル**: 各設定項目の詳細および TermEmulator 仮想機器連携手順は、 **[LxiRaw アドイン取扱説明書](./Manual/LxiRaw/LxiRaw取扱説明書.Md)** を参照してください。

---

## 🔌 提供コマンド一覧（`LxiRaw_*`）

※ SCPI 固有の命令（`*OPC?` 完了待機や `SYST:ERR?` チェック等）は [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) と同様に CSV マクロスクリプト（ミニシーケンス）側で柔軟に構成する言語非依存設計です。

| コマンド名 | 主な役割・用途 |
| :--- | :--- |
| **`LxiRaw_Open`** | ライセンス検証後、指定 IP アドレス・TCP ポート（既定 `5025`）へ接続 |
| **`LxiRaw_Close`** | 接続中の SCPI Raw Socket セッションを正常切断・解放 |
| **`LxiRaw_Mode`** | タイムアウト時間・送信改行コード（`LF` / `CRLF`）等を動的変更 |
| **`LxiRaw_Send`** | コマンド文字列を送信（変数展開対応・応答待機なし） |
| **`LxiRaw_Receive`** | 送信を伴わず 1 メッセージ受信し、結果セルおよび共通受信ワークバッファへ格納 |
| **`LxiRaw_Query`** | コマンド送信＋応答受信を一括実行し、結果セル・共通ワークバッファ・指定変数へ格納 |
| **`LxiRaw_ReadBlock`** | IEEE 488.2 バイナリブロック（波形データ・スクリーンショット等）を受信・ファイル保存 |
| **`LxiRaw_Clear`** | デバイスクリア（`*CLS`）を送出し、機器の入出力状態・エラーキューを初期化 |

---

## 📦 同梱サンプル資材（`Sample/LxiRaw/`）

実機なしで即座に動作確認できる **4 点セット（Shift-JIS CSV マクロ・実行ボタン付き Excel ブック（ActiveX 非依存）・TermEmulator プロファイル・AI 自動生成プロンプト）** を全 6 機種分、および生成手順をまとめた指示書を **`Sample/LxiRaw/`** に同梱しています（インストール時は `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\TermAddIn\LXI\LxiRaw\` へ配置されます）。

| 対象機種 | サンプルマクロ（CSV） | Excel サンプルブック | TermEmulator プロファイル | AI 自動生成プロンプト |
| :--- | :--- | :--- | :--- | :--- |
| **Hioki IM3536** （LCR メータ） | [`Hioki_IM3536.csv`](./Sample/LxiRaw/Hioki_IM3536.csv) | [`Hioki_IM3536.xlsx`](./Sample/LxiRaw/Hioki_IM3536.xlsx) | [`Hioki_IM3536.temu.xml`](./Sample/LxiRaw/Hioki_IM3536.temu.xml) | [`Hioki_IM3536_prompt.md`](./Sample/LxiRaw/Hioki_IM3536_prompt.md) |
| **Keithley DMM6500** （6.5 桁 DMM） | [`Keithley_DMM6500.csv`](./Sample/LxiRaw/Keithley_DMM6500.csv) | [`Keithley_DMM6500.xlsx`](./Sample/LxiRaw/Keithley_DMM6500.xlsx) | [`Keithley_DMM6500.temu.xml`](./Sample/LxiRaw/Keithley_DMM6500.temu.xml) | [`Keithley_DMM6500_prompt.md`](./Sample/LxiRaw/Keithley_DMM6500_prompt.md) |
| **Keysight 34461A** （Truevolt DMM） | [`Keysight_34461A.csv`](./Sample/LxiRaw/Keysight_34461A.csv) | [`Keysight_34461A.xlsx`](./Sample/LxiRaw/Keysight_34461A.xlsx) | [`Keysight_34461A.temu.xml`](./Sample/LxiRaw/Keysight_34461A.temu.xml) | [`Keysight_34461A_prompt.md`](./Sample/LxiRaw/Keysight_34461A_prompt.md) |
| **菊水電子 PMX-A** （直流安定化電源） | [`Kiku_PMX.csv`](./Sample/LxiRaw/Kiku_PMX.csv) | [`Kiku_PMX.xlsx`](./Sample/LxiRaw/Kiku_PMX.xlsx) | [`Kiku_PMX.temu.xml`](./Sample/LxiRaw/Kiku_PMX.temu.xml) | [`Kiku_PMX_prompt.md`](./Sample/LxiRaw/Kiku_PMX_prompt.md) |
| **R&S FSVA3000** （スペクトラムアナライザ） | [`RS_FSVA.csv`](./Sample/LxiRaw/RS_FSVA.csv) | [`RS_FSVA.xlsx`](./Sample/LxiRaw/RS_FSVA.xlsx) | [`RS_FSVA.temu.xml`](./Sample/LxiRaw/RS_FSVA.temu.xml) | [`RS_FSVA_prompt.md`](./Sample/LxiRaw/RS_FSVA_prompt.md) |
| **横河計測 WT310E** （デジタルパワーメータ） | [`Yoko_WT310E.csv`](./Sample/LxiRaw/Yoko_WT310E.csv) | [`Yoko_WT310E.xlsx`](./Sample/LxiRaw/Yoko_WT310E.xlsx) | [`Yoko_WT310E.temu.xml`](./Sample/LxiRaw/Yoko_WT310E.temu.xml) | [`Yoko_WT310E_prompt.md`](./Sample/LxiRaw/Yoko_WT310E_prompt.md) |

* **AI 自動生成共通指示書**: [`Sample/LxiRaw/指示書.txt`](./Sample/LxiRaw/指示書.txt)

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須アドイン** | [TermAddIn](https://github.com/Monaca-App/TermAddIn) (Excel VSTO アドイン) |
| **ランタイム** | .NET Framework 4.8 / Visual Studio 2010 Tools for Office Runtime（※ NI-VISA / Bonjour 不要） |
| **インターフェース** | Ethernet (TCP/IP / IPv4・IPv6 デュアルスタック対応、Auto-IP 直結対応) |
| **対応プロトコル** | SCPI Raw Socket (TCP `5025` 等)、mDNS (UDP `5353`)、LXI XML Identification (HTTP / HTTPS) |

---

## 🔗 LAN（LXI 規格）独立エクステンション・ラインナップ

必要な機能だけを選択購入・個別導入できる 6 つの独立エクステンションで構成されます（共通基盤 `TermAnalysis.Lxi.Core` は各拡張へ無償同梱）。

| カテゴリ | エクステンション | 主な対象プロトコル・用途 | 価格（税別・一括） | ページ |
| :---: | :--- | :--- | :---: | :---: |
| **基本通信 ①** | **`TermAddIn_LxiRaw`** *(本ページ)* | SCPI Raw Socket (`5025`) ＋ バイナリブロック転送 | ¥32,000 | 本ページ |
| **基本通信 ②** | **`TermAddIn_LxiVxi11`** | VXI-11 (ONC RPC / `111`) ＋ 帯域外 STB・Clear・Trigger・Lock | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiVxi11) |
| **基本通信 ③** | **`TermAddIn_LxiHiSlip`** | HiSLIP (`4880` / 2ch) ＋ LXI 1.6 TLS 2.0 高速波形転送 | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiHiSlip) |
| **LXI 拡張 ①** | **`TermAddIn_LxiEvent`** | LXI Event Messaging (UDP `5044`) ＆ Event Logs | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiEvent) |
| **LXI 拡張 ②** | **`TermAddIn_LxiSync`** | IEEE 1588 PTPv2 時刻同期監視 ＆ Wired Trigger Bus (WTB) | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiSync) |
| **運用拡張 ③** | **`TermAddIn_LxiMulti`** | 複数 LXI 計測器の同時セッション・エイリアス管理・並列クエリ | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiMulti) |

---

## 🚀 インストール・セットアップ手順

<a href="https://github.com/Monaca-App/TermAddIn_LxiRaw/raw/main/Setup/TermAddIn_LxiRaw_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`TermAddIn_LxiRaw_Setup.zip`](https://github.com/Monaca-App/TermAddIn_LxiRaw/raw/main/Setup/TermAddIn_LxiRaw_Setup.zip)）が直接ダウンロードされます。展開後、`TermAnalysis.LxiRaw\setup.exe`（または `TermAnalysis.LxiRaw.Setup.msi`）を実行してください。

> [!IMPORTANT]
> **導入前提**  
> 本エクステンションを利用するには、事前に **[TermAddIn 本体](https://github.com/Monaca-App/TermAddIn)** （`Term.Setup` および `TermAddIn.Setup`）をインストールしておく必要があります。

### 配布アーカイブ（本リポジトリ `Setup/` 配下）

* **アーカイブ**: [`Setup/TermAddIn_LxiRaw_Setup.zip`](https://github.com/Monaca-App/TermAddIn_LxiRaw/raw/main/Setup/TermAddIn_LxiRaw_Setup.zip)（収録内容: `TermAnalysis.LxiRaw/setup.exe`, `TermAnalysis.LxiRaw/TermAnalysis.LxiRaw.Setup.msi`）

### 導入ステップ

1. **Microsoft Excel** および **Term** をすべて終了します。
2. ダウンロードした **`TermAddIn_LxiRaw_Setup.zip`** を展開し、 **`TermAnalysis.LxiRaw/`** フォルダ内の **`setup.exe`** （または **`TermAnalysis.LxiRaw.Setup.msi`** ）を実行します。
   * ※ 管理者権限（UAC 承認）が必要です。Windows SmartScreen の警告が表示された場合は、「詳細情報」→「実行」をクリックして続行してください。
   * ※ 拡張 DLL は共通インストール先（`C:\Program Files (x86)\Monaca_App_Store\Monaca Common\`）へ配置され、サンプル資材が `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\TermAddIn\LXI\LxiRaw\` へ導入されます。
3. インストール完了後、Excel（または `Term.exe`）を起動し、メイン画面の **`[通信モード]`** メニューから **`LXI Raw Socket`** が選択できることを確認します。

### アンインストール手順
* Windows の「設定」>「アプリ」>「インストールされているアプリ」（または「コントロールパネル」の「プログラムと機能」）から **`Monaca TermAnalysis.LxiRaw`** を選択してアンインストールしてください。

---

## 💳 ライセンス・購入プラン（TermAddIn_LxiRaw）

> [!NOTE]
> **試用動作およびオンライン決済について**  
> ライセンス未配置・無効時は、Excel アドイン（`TermAddIn`）・`Term.exe` 単体起動ともに 10 分間の期間限定版として動作します（10 分超過後は未保有機能のみスルー／ロック）。  
> 用途や利用期間に合わせて、一括購入（買い切り）またはサブスクリプション（月額・週額）からお選びいただけます。メールアドレスの誤入力によるライセンス不着を防ぐため、 **事前のメールアドレス確認** を行った上で、 **Stripe** による安全なオンライン決済へご案内いたします（表記価格はすべて税別です）。

| プラン | 価格（税別） | お支払い・お申込み |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥32,000** | [👉 一括購入手続きへ](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=lxiraw) |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。中長期のプロジェクトにおすすめです。 | **¥3,000** / 月 | [👉 月額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=lxiraw) |
| **週額サブスクリプション**<br>週単位で手軽に利用できるプランです。短期評価や単発テストにおすすめです。 | **¥1,000** / 週 | [👉 週額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=lxiraw) |

* ※ **ライセンスファイル名**: `TermAddIn_LxiRaw.License`
* ※ **推奨配置先**: `%USERPROFILE%\Desktop\Monaca\License\TermAddIn_LxiRaw.License`（または `%USERPROFILE%\Desktop\Monaca\TermAddIn_LxiRaw.License`、`TermEmulator` 対応仮想スレーブと相互共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ。ご購入前の `whoami` 確認手順は [TermAddIn 本体 README](https://github.com/Monaca-App/TermAddIn) をご参照ください）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **親プロジェクト**: [TermAddIn](https://github.com/Monaca-App/TermAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: 不具合報告や機能要望は、GitHub の Issue までお気軽にお寄せください。
