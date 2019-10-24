<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/19 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//メニュー部門データ選択時に業態CDをコマンド画面のフォーム(hidKigyoCd)に送る
function DataSendToCommand()
{
var apintKigyoCd;
	apintKigyoCd=document.frmChoose.selKigyoList.value;
	parent.fraCommand.document.frmKensaku.hidKigyoCd.value=apintKigyoCd;
}
function afLoadCommand()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}
//-->
</script>


<%
'変数宣言
Dim agintError						'エラー処理コード
Dim agstrKigyoMTbl()				'検索結果格納ﾃｰﾌﾞﾙ
Dim agintCnt						'検索結果件数

call asMain()
%>

<%
Sub asMain

	'セッションチェック
	if not cfSessionChk then exit sub

	'検索条件の企業データ取得
	if afGetKigyo = false then
		call asErrorHTML
		exit sub
	end if
	
	call asHyoujiHTML()
	
End Sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/19 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGetKigyo = false
	
	'M_企業選択からデータ取得
'	xStr = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 " & _
'		   "FROM M_企業仕入先 INNER JOIN M_企業 ON " & _
'		   "M_企業仕入先.企業CD = M_企業.企業CD " & _ 
'		   "WHERE M_企業仕入先.仕入先CD = " & Session("wk_ComCD") & _
'		   " ORDER BY M_企業仕入先.企業CD"
	xStr = "SELECT M_企業選択.企業CD,M_企業.企業略称 " & _
		   "FROM M_企業 INNER JOIN M_企業選択 ON " & _
		   "M_企業.企業CD=M_企業選択.企業CD " & _
		   "WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & _
		   " ORDER BY M_企業選択.企業CD"

	select case cfMkArraySearchData(xStr,agintCnt,agstrKigyoMTbl,True)
	case SQL_NG
	'エラー
		agintError="99"
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError="1"
		exit function
	end select
	
	afGetKigyo = true
End function
%>

<%
Sub asHyoujiHTML()
'************************************************************************
'*  関数名　　: Sub asHyoujiHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIndx		'ｲﾝﾃﾞｯｸｽ
%>

	<!--HTML本文開始-->
	<body onload="afLoadCommand();">
	<form action="" method="POST" name="frmChoose">
	<!--検索条件ヘッダ-->
	<table align="center" WIDTH="315px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">企業</font></td>
		</tr>
	</table>

	<!--検索条件-->
	<table align="center" WIDTH="315px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<!--仕入先データ-->
		<td NOWRAP WIDTH="80px"align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font  color="white">企業名</font>
		</td>
		<td NOWRAP align="center" WIDTH="225px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="KigyoList" name="selKigyoList" style="width:225px" ALIGN="center" onchange="DataSendToCommand()">
			<%
			call csMakeList(agstrKigyoMTbl,0,1,agstrKigyoMTbl(0,0),false,agintCnt)
			%>
			</select>
		</td>
	</tr>
	</table>
	</form>
	</body>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/19 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>