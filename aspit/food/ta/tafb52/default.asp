<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.2.4 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「取消レシート照会」・初期アクセスファイル(ＦＣザー)
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb50/include_default.asp"-->
<%
SESSION("PROCID") = "tafb52"
If agblnDebugMode Then
	agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	agstrLogName = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_SER


Call asInitialize_Default()


'　============================================================================
'　|フォルダ説明・ファイル説明は通常ログイン用のdefault.aspを参照してください
'　============================================================================
%>
