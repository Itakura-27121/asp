<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.10.31 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「納品/返品明細書」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 17.10.4 企業食材名称を M_企業食材 から取得するように修正 by 松尾
'*              : Rev 19.7.11 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 PHP機能からへの遷移に対応 by 鈴木
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 23.6.8   V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*              : Rev 23.7.26  【保守対応】納品/返品明細書 タイムアウトエラー対応(help-9895) by 末永
'*              : Rev 24.3.5  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.10.31  V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr140/include_default.asp"-->
<%
'下の"tsr140"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tsr140"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
    apstrProgramKey = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_NORMAL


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
'　|●kensakuAjax_preview.asp
'　|　帳票出力処理時のajax処理
'　|
'　|●pop_pdf.asp
'　|　PDF画面を表示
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
