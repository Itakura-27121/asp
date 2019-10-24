<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev YY.M.D default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸記入表」・初期アクセスファイル(ＦＣジー)
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
%>
<!--#INCLUDE FILE="../tgr190/include_default.asp"-->
<%
SESSION("PROCID") = "tgr191"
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
