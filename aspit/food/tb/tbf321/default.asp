<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.11.16 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「違算人件費チェック/再計算」・初期アクセスファイル(ジーログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_default.asp"-->
<%
'下の"tbf321"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tbf321"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_SEE


Call asInitialize_Default()


'ファイル説明（画面非依存）
'　================================================================
'　|
'　|●default.asp
'　|　初期呼び出しファイル
'　|
'　================================================================
%>
