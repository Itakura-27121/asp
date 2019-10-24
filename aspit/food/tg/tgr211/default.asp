<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev YY.M.D default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「機能名」・初期アクセスファイル(ＦＣジー)
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
<!--#INCLUDE FILE="../tgr210/include_default.asp"-->
<%
SESSION("PROCID") = "tgr211"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_SEE


Call asInitialize_Default()


'　============================================================================
'　|フォルダ説明・ファイル説明は通常ログイン用のdefault.aspを参照してください
'　============================================================================
%>
