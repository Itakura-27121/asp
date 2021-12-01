<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.1 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「発注状況一覧」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 18.5.21 No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../thf100/include_default.asp"-->
<%
SESSION("PROCID") = "THF10p"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL

Call asInitialize_Default()

%>
