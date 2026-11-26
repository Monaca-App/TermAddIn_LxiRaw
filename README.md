<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# TermAddIn_LxiRaw - LAN（LXI）SCPI Raw Socket 通信エクステンション

👉 [← TermAddIn 統合本体に戻る](https://github.com/Monaca-App/TermAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-TermAddIn%20Extension-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Planning%20(Phase%201)-yellow.svg)]()

## 📖 概要

**TermAddIn_LxiRaw** は、Excel 総合通信アドイン **TermAddIn** 上で動作する **LAN（LXI）計測器向け SCPI Raw Socket 通信専用エクステンション（`TermAnalysis.LxiRaw`）** です。

NI-VISA や Keysight IO Libraries、Bonjour などの外部ドライバ・ランタイムを一切インストールすることなく、Windows 標準の TCP ソケット（既定ポート `5025`）だけでデジタルマルチメータ（DMM）、オシロスコープ、直流電源、電子負荷、スペクトラムアナライザ等の LAN 対応計測器を Excel ワークシート上から直接自動制御できます。

VBA マクロを一切記述することなく、 **標準の `.xlsx`（マクロ無効ブック）形式のまま SCPI コマンド送受信・測定値のセル自動展開・IEEE 488.2 バイナリブロック波形取得** を最小コストで実現します。

> [!NOTE]
> **提供ステータスおよび利用前提（企画中・Phase 1 リリース予定）**  
> 本エクステンションは現在 **企画・設計段階（Phase 1 実装予定）** であり、[TermAddIn 本体](https://github.com/Monaca-App/TermAddIn) 上で動作する選択購入型の独立エクステンションとして提供予定です。  
> 予定価格は **`TermAddIn_LxiRaw` 個別ライセンス（一括 ¥32,000 / 月額 ¥3,000 / 週額 ¥1,000・税別・予定）** を想定しています（ライセンス未配置時は 10 分間の期間限定試用モードで動作予定）。

---

## ✨ 主な機能・特徴

1. **外部 VISA ドライバ・Bonjour 一切不要（完全 Pure C# / .NET 標準完結）**
   * NI-VISA やベンダー製 IO ライブラリの導入・バージョン競合を完全に排除し、`.NET Framework 4.8` 標準機能のみで安定稼働します。
2. **SCPI Raw Socket（TCP 5025 等）によるシンプル・高速な計測器制御**
   * 送信ターミネータ切替（既定 `LF` / 任意 `CRLF`）、タイムアウト付き改行終端読取、単独受信（`LxiRaw_Receive`）＋共通受信ワークバッファ連携（`Set_Data`）により、SCPI 機器から非 SCPI 独自プロトコル機器まで柔軟に制御できます。
3. **IEEE 488.2 バイナリブロック解析（オシロ波形・画面キャプチャ取得）**
   * 共通基盤 `TermAnalysis.Lxi.Core`（無償同梱）の `Ieee4882BlockParser` により、Definite Length Block（`#<d><len><data>`）および Indefinite Length Block（`#0<data>\n`）を厳密に読み切ってファイル保存できます。
4. **LAN 機器自動発見（mDNS）＆ LXI XML 識別 ＆ Web UI 起動を標準同梱**
   * プロパティ画面から mDNS / DNS-SD（UDP `5353`）による LAN 内計測器の自動スキャン、LXI XML Identification（`http(s)://<ip>/lxi/identification`）によるメーカー・型番・シリアル取得、および機器内蔵 Web UI のブラウザ起動を標準利用できます。
5. **生成 AI プロンプトによる CSV コマンド自動生成 ＆ `TermEmulator` 仮想スレーブ連携**
   * [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) と同様、計測器の仕様書 PDF から機器コマンド定義 CSV（ミニシーケンス）を自動生成する **生成 AI プロンプト** を標準同梱予定です。また **[TermEmulator](https://github.com/Monaca-App/TermEmulator)** の `LxiRaw` 仮想スレーブ（`TermAddIn_LxiRaw.License` 相互共用）および **[c2c](https://github.com/Monaca-App/c2c)** の TCP モニターにより、実機なしで E2E 検証できます。

---

## 🔌 提供予定コマンド一覧（`LxiRaw_*`）

※ SCPI 固有の命令（`*OPC?` 完了待機や `SYST:ERR?` チェック等）は [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) と同様に CSV マクロスクリプト（ミニシーケンス）側で柔軟に構成する言語非依存設計です。

| コマンド名 | 主な役割・用途 |
| :--- | :--- |
| **`LxiRaw_Open`** | ライセンス検証後、指定 IP アドレス・TCP ポート（既定 `5025`）へ接続 |
| **`LxiRaw_Close`** | 接続中の SCPI Raw Socket セッションを正常切断・解放 |
| **`LxiRaw_Mode`** | タイムアウト時間・送信改行コード（`LF` / `CRLF`）等を動的変更 |
| **`LxiRaw_Send`** | コマンド文字列を非同期送信（変数展開対応・応答待機なし） |
| **`LxiRaw_Receive`** | 送信を伴わず 1 メッセージ受信し、結果セルおよび共通受信ワークバッファへ格納 |
| **`LxiRaw_Query`** | コマンド送信＋応答受信を一括実行し、結果セル・共通ワークバッファ・指定変数へ格納 |
| **`LxiRaw_ReadBlock`** | IEEE 488.2 バイナリブロック（波形データ・スクリーンショット等）を受信・ファイル保存 |
| **`LxiRaw_Clear`** | デバイスクリア（`*CLS`）を送出し、機器の入出力状態・エラーキューを初期化 |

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

| カテゴリ | エクステンション | 主な対象プロトコル・用途 | 予定価格（税別・一括） | ページ |
| :---: | :--- | :--- | :---: | :---: |
| **基本通信 ①** | **`TermAddIn_LxiRaw`** *(本ページ)* | SCPI Raw Socket (`5025`) ＋ バイナリブロック転送 | ¥32,000 | 本ページ |
| **基本通信 ②** | **`TermAddIn_LxiVxi11`** | VXI-11 (ONC RPC / `111`) ＋ 帯域外 STB・Clear・Trigger・Lock | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiVxi11) |
| **基本通信 ③** | **`TermAddIn_LxiHiSlip`** | HiSLIP (`4880` / 2ch) ＋ LXI 1.6 TLS 2.0 高速波形転送 | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiHiSlip) |
| **LXI 拡張 ①** | **`TermAddIn_LxiEvent`** | LXI Event Messaging (UDP `5044` / TCP) ＆ Event Logs | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiEvent) |
| **LXI 拡張 ②** | **`TermAddIn_LxiSync`** | IEEE 1588 PTPv2 時刻同期監視 ＆ Wired Trigger Bus (WTB) | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiSync) |
| **運用拡張 ③** | **`TermAddIn_LxiMulti`** | 複数 LXI 計測器の同時セッション・エイリアス管理・並列クエリ | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiMulti) |

---

## 💳 ライセンス・予定価格プラン（TermAddIn_LxiRaw）

> [!NOTE]
> **リリース準備中（予定価格）**  
> 本エクステンションは Phase 1 として開発予定です。以下は設計検討段階の予定価格（税別）であり、正式リリース時にインストーラーおよびオンライン決済リンクを公開します。

| プラン | 予定価格（税別） | ステータス |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥32,000** | 準備中（Phase 1 予定） |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。 | **¥3,000** / 月 | 準備中（Phase 1 予定） |
| **週額サブスクリプション**<br>短期評価や単発テスト向けのプランです。 | **¥1,000** / 週 | 準備中（Phase 1 予定） |

* ※ **ライセンスファイル名（予定）**: `TermAddIn_LxiRaw.License`
* ※ **配置先**: `%USERPROFILE%\Desktop\Monaca\TermAddIn_LxiRaw.License`（`TermEmulator` 対応仮想スレーブと相互共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **親プロジェクト**: [TermAddIn](https://github.com/Monaca-App/TermAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: 不具合報告や機能要望は、GitHub の Issue までお気軽にお寄せください。
