<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: テーブルのリストを作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/06/22 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

function asSubmit(pjNo)
{
	frmMeisai.action="meisai.asp?hidNo=" + pjNo;
	frmMeisai.submit();
}

//-->
</script>

<%
Dim agstrTblData()		'ﾃｰﾌﾞﾙ名
	
	'メイン
	call asMain

	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(0)
		exit sub
	end if
	
	'リスト表示テーブル取得
	if not(afSetTableList) then exit sub

	call asEditHTML()
	call cfCloseDataBase
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/21Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx

'HTML作成
%>
<body>
	<table WIDTH="220px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
	bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
	<tr height="20px">
		<td width="100%" align="center" bgcolor="<% = GD_TABLE_TITLE %>" >
			<font color="white">業務名称</font></td></tr>
<%
	'結果表示
	for xIdx=0 to ubound(agstrTblData,2)
%>
	<tr height="20px" bgcolor="<% = GD_TABLE_FIELD %>">
		<td width="100%" align="left" colspan="2">&nbsp;
			<a href="javascript:asSubmit(<%= agstrTblData(0,xIdx) %>)"><%= agstrTblData(1,xIdx) %></a></td></tr>
<%
	next		
%>
		
	</tr></form>
	</table>
</body>
</html>

<%
end sub
%>


<%
function afSetTableList()
'************************************************************************
'*  関数名　　: afSetTableList
'*  版数　　　: 001
'*  機能概要　: ﾃｰﾌﾞﾙｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/20 Ver 001 版数を001とする  by 山村
'*            : 2007/03/20 Ver 7.3.20 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xSql
Dim xTemp

	afSetTableList = false
	
	xSql = " SELECT"
	xSql = xSql & " ﾃｰﾌﾞﾙ番号"
	xSql = xSql & ",正式名称"
	xSql = xSql & " FROM D_請求ﾀﾞｳﾝﾛｰﾄﾞ管理"
	xSql = xSql & " ORDER BY ﾃｰﾌﾞﾙ番号"
	'検索データの取得
	select case cfMkArraySearchData(xSql,xTemp,agstrTblData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf070")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case else
		
	end select
	
	afSetTableList = true
	
end function
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 0
		xMsg = "データベースの接続に失敗しました<br>システム担当者にご連絡ください"
	case 1
		xMsg = "ダウンロードできるテーブルがありません<br>システム担当者にご連絡ください"
	case 99
		xMsg = "SQLでエラーになりました<br>エラー内容：" & err.Description
	end select
%>
<body onload="frmCommand.submit();">
	<table width="100%" height="100%">
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=xMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>

