<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  モジュール名	: meisai_ipad.asp
'*  版数			: 001
'*  機能概要		: 明細画面を作成(ipad用)
'*  備考			:
'*  更新履歴	    : 2012/10/22 新規作成 by tamura
'*                  : 2022/7/7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'************************************************************************
	Dim apSearchShiiresaki_Result
	
	'店舗一覧取得
	apSearchShiiresaki_Result = afSearchShiiresaki_GetShiiresakiList()
	Select Case apSearchShiiresaki_Result
		Case SQL_DATA_NONE
			Call asSearchShiiresaki_MessageHtml(0)
		Case SQL_DATA_DEL
			Call asSearchShiiresaki_MessageHtml(1)
		Case SQL_NG
			Call asSearchShiiresaki_MessageHtml(2)	
		Case Else
			Call asSearchShiiresaki_MeisaiHtml()
	End Select
%>


<%
Sub asSearchShiiresaki_MeisaiHtml()
'************************************************************************
'*  関数名		: Sub asSearchShiiresaki_MeisaiHtml()
'*  版数		: 001
'*  機能概要	: 明細HTMLを出力
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2012/10/22 新規作成 by tamura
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
<%For xIdx = 0 To UBound(apSearchShiiresaki_ShiresakiTbl, 2)%>
<tr class="cell_field">
	<td><a href="javascript:cfSearchShiiresaki_Select('<%= apSearchShiiresaki_ShiresakiTbl(2, xIdx)%>');"><%= apSearchShiiresaki_ShiresakiTbl(0, xIdx)%></a></td>
	<td><a href="javascript:cfSearchShiiresaki_Select('<%= apSearchShiiresaki_ShiresakiTbl(2, xIdx)%>');"><%= apSearchShiiresaki_ShiresakiTbl(1, xIdx)%></a></td>
</tr>
<%Next%>
</table>
	
<table align="center" width="500px%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (apSearchShiiresaki_Result = BUTTON_BOTH) Or (apSearchShiiresaki_Result = BUTTON_BACK) Then%>
		<input type="button" style="width:130px;height:35px;" value="前のデータ" onclick="cfSearchShiiresaki_BeginSearch(2, <%= apSearchShiiresaki_StartNum%>);">
		<%ElseIf (apSearchShiiresaki_Result = BUTTON_NEXT) Then%>
		<input type="button" style="width:130px;height:35px;" value="前のデータ" disabled>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (apSearchShiiresaki_Result = BUTTON_BOTH) Or (apSearchShiiresaki_Result = BUTTON_NEXT) Then%>
		<input type="button" style="width:130px;height:35px;" value="次のデータ" onclick="cfSearchShiiresaki_BeginSearch(1, <%= apSearchShiiresaki_StartNum%>);">
		<%ElseIf (apSearchShiiresaki_Result = BUTTON_BACK) Then%>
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
Sub asSearchShiiresaki_MessageHtml(xMsgCode)
'************************************************************************
'*  関数名		: Sub asSearchShiiresaki_MessageHtml()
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
