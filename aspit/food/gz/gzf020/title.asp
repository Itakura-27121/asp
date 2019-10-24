<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*	ファイル名	: title.asp
'*	版数			: 001
'*  機能概要		: タイトル画面を表示
'*  備考			:
'*  更新履歴		: 2003/03/05 Ver 001 版数を001とする  by 不老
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
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
var Win;
function asWindowClose()
{
	if (Win!=null){
		Win.close();
	}
}

function asSubmit()
{
	parent.fraList.document.frmList.hidPhase.value=0;
	parent.fraList.document.frmList.hidRcdNumber.value=0;
	parent.fraList.document.frmList.hidKensakuHoukou.value=0;
	parent.fraList.document.frmList.submit();
}
//出力用aspをオープンする
function asOpenWin(apstrCtl){
	
	Win = window.open('','winShireDepyo','Width=789,Height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes');
	Win.moveTo(0,0);
	apstrCtl.submit();	
}
//-->
</script>

<%

Dim agintError		'ｴﾗｰｺｰﾄﾞ

	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	on error resume next
	
%>

	<body onload="" onunload="asWindowClose();">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td NOWRAP valign="top" width="200px">
				<!--タイトル画像-->
				<img SRC="images/uriagekoushinsyori.gif" WIDTH="180" HEIGHT="40">
			</td>
		</tr>
		</table>
			<!--ログイン情報-->
		<table width=* height="30px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="60px" height="12px" nowrap>
				<font color="white">USER</font>
			</td>
			<td colspan="3" NOWRAP bgcolor="<% = PURCHASE_TABLE_FIELD %>" height="12px">
				<% = Session("LogonID") %>
			</td>
		</tr>
		</table>
	</body>

	<form name="frmList" action="list.asp" target="fraList">
		<input type=hidden name=hidPhase value=0>
		<input type=hidden name=hidKoushinCnt value=0>
		<input type=hidden name=hidRcdNumber value=0>
		<input type=hidden name=selKensu value="10">
	</form> 
	</html>
<%	
	
	if err<>0 then
		agintError="99"
		call asErrorHTML
	end if
	
end sub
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
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 山村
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