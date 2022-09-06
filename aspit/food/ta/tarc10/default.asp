<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.7.7 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「時間別客層売上」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************************
%>
<!--#INCLUDE FILE="../tarc10/include_default.asp"-->
<%
'下の"tarc10"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tarc10"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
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
