<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.2.4 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸入力」・初期アクセスファイル(ＦＣジー)
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_025 棚卸改善１次 新規作成 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf200/include_default.asp"-->
<%
SESSION("PROCID") = "tgf201"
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
