<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.3.9 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「売上速報」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.8.4  店舗ログイン時かつ速報データ存在しない場合も明細が表示されるよう修正 by 森川
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)ランクAB_No.30 by 川上
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb60/include_default.asp"-->
<%
'下の"tafb60"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tafb60"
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
