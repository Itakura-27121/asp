<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.12.1 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 取引設定マスタ
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 基本設定、取引設定情報の項目追加 by田原
'*              : Rev 21.10.27 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 23.4.20   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.1.17   V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'*              : Rev 24.02.21  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'*              : Rev 25.12.1   V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 高柳
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_default.asp"-->
<%
SESSION("PROCID") = "tmfd90"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If


Call asInitialize_Default()


'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|●kensakuAjax_registLayer.asp
'　|　新規登録レイヤのajax処理
'　|
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
'　|
'　|●kensakuAjax_insert.asp
'　|　登録処理時のajax処理
'　|
'　|●kensakuAjax_preview.asp
'　|　帳票出力処理時のajax処理
'　|
'　|●pop_pdf.asp
'　|　PDF画面を表示
'　|
'　|●kensakuAjax_sample.asp
'　|　サンプルコード片のファイル(Exe実行/ダウンロード)
'　|
'　================================================================
'
'
'ファイル説明（画面非依存）
'　================================================================
'　|
'　|●default.asp
'　|　初期呼び出しファイル
'　|
'　|●default.css
'　|　プログラム固有CSSファイル
'　|
'　|●default.js
'　|　プログラム固有JSファイル
'　|
'　|●default_const.asp
'　|　定数定義ファイル
'　|
'　|●default_dim.asp
'　|　変数定義ファイル
'　|
'　|●default_dispatcher.asp
'　|　振り分け処理ASP
'　|
'　|●default_framework.asp
'　|　フレームワーク処理ASP。原則編集禁止
'　|
'　|●default_vbsfunction.asp
'　|　VBScript関数定義ファイル
'　|
'　|●include_ajax.asp
'　|　ajax呼び出し受付asp用の一括INCLUDEファイル
'　|
'　|●include_default.asp
'　|　default.aspのための一括INCLUDEファイル
'　|
'　================================================================
%>
