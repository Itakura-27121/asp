<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.1.20 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「営業日報入力」・初期アクセスファイル(ＳＶＲ)
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb30/include_default.asp"-->
<%
SESSION("PROCID") = "TAFB33"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_SVR


Call asInitialize_Default()


'　============================================================================
'　|フォルダ説明・ファイル説明は通常ログイン用のdefault.aspを参照してください
'　============================================================================
%>
