<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../include.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  モジュール名	: meisai_ipad.asp
'*  版数			: 001
'*  機能概要		: 明細画面を作成(ipad用)
'*  備考			:
'*  更新履歴		: 2011/03/17 Ver 001 新規作成 by 鈴木
'*          		: Rev 19.10.25 No.19_035  ios12,android9対応(s-978) by 小川
'************************************************************************
	Dim apSearchTenpo_Result
	
	'店舗一覧取得
	apSearchTenpo_Result = afSearchTenpo_GetTenpoList()
	Select Case apSearchTenpo_Result
		Case SQL_DATA_NONE
			Call asSearchTenpo_MessageHtml(0)
		Case SQL_DATA_DEL
			Call asSearchTenpo_MessageHtml(1)
		Case SQL_NG
			Call asSearchTenpo_MessageHtml(2)	
		Case Else
			Call asSearchTenpo_MeisaiHtml()
	End Select
%>


<%
Sub asSearchTenpo_MeisaiHtml()
'************************************************************************
'*  関数名		: Sub asSearchTenpo_MeisaiHtml()
'*  版数		: 001
'*  機能概要	: 明細HTMLを出力
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
</head>
<body>
	
<table align="center" class="tbl_radius tbl_shadow tbl_border" width="500px">
<tr class="cell_header">
	<td width="25%">コード</td>
	<td width="*">名称</td>
</tr>
<%For xIdx = 0 To UBound(apSearchTenpo_TenpoTbl, 2)%>
<tr class="cell_field">
	<td><a href="javascript:cfSearchTenpo_Select('<%= apSearchTenpo_TenpoTbl(2, xIdx)%>');"><%= apSearchTenpo_TenpoTbl(0, xIdx)%></a></td>
	<td><a href="javascript:cfSearchTenpo_Select('<%= apSearchTenpo_TenpoTbl(2, xIdx)%>');"><%= apSearchTenpo_TenpoTbl(1, xIdx)%></a></td>
</tr>
<%Next%>
</table>
	
<table align="center" width="500px%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (apSearchTenpo_Result = BUTTON_BOTH) Or (apSearchTenpo_Result = BUTTON_BACK) Then%>
		<input type="button" style="width:130px;height:35px;" value="前のデータ" onclick="cfSearchTenpo_BeginSearch(2, <%= apSearchTenpo_StartNum%>);">
		<%ElseIf (apSearchTenpo_Result = BUTTON_NEXT) Then%>
		<input type="button" style="width:130px;height:35px;" value="前のデータ" disabled>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (apSearchTenpo_Result = BUTTON_BOTH) Or (apSearchTenpo_Result = BUTTON_NEXT) Then%>
		<input type="button" style="width:130px;height:35px;" value="次のデータ" onclick="cfSearchTenpo_BeginSearch(1, <%= apSearchTenpo_StartNum%>);">
		<%ElseIf (apSearchTenpo_Result = BUTTON_BACK) Then%>
		<input type="button" style="width:130px;height:35px;" value="次のデータ" disabled>
		<%End If%>
	</td>
<tr>
<table>

</body>
</html>
<%
End Sub
%>

<%
Sub asSearchTenpo_MessageHtml(xMsgCode)
'************************************************************************
'*  関数名		: Sub asSearchTenpo_MessageHtml()
'*  版数		: 001
'*  機能概要	: メッセージ表示HTMLを出力
'*  引数		: xMsgCode ： メッセージコード
'*  備考		:
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xMsg
	
	Select Case xMsgCode
		Case 0
			xMsg = "検索データはありませんでした"
		Case 1
			xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case 2
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
</head>
<body>
<table align="center" width="100%">
<tr>
	<td align="center"><font color="red"><%= xMsg%><font></td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>
