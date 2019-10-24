<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 配送基本マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 大谷
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				 : 2001/04/25 Ver 003 選択条件を追加　by 林田
'************************************************************************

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

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
function KensakuKaishi()
{
	parent.fraList.document.frmSearch.submit();
	parent.fraUpdate.location.href="../null.asp";	
	
}
function asSetCookie(apintKensu)
{
	csSetCookie("DefaultKensu",apintKensu);
}

function asSetHTML()
{
	if (frmSearch.selKigyo.value=="NOSELECT"){
		selectField.innerHTML="&nbsp;";}
	else{
		selectField.innerHTML = "<INPUT type='radio' name='chkSel' value='2' >地区"
							  + "<INPUT type='radio' name='chkSel' value='3' >店舗"
							  + "<INPUT type='radio' name='chkSel' value='4' checked>全て";}
}
-->
</script>
</head>

<%

	call csSetCookie
	
	Dim aglngGyoshaCd			'引継仕入先ｺｰﾄﾞ
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintHyoujiKensu		'表示件数
	Dim agstrKigyoMTbl()		'企業ﾃﾞｰﾀ格納用配列
	Dim agintError				'ｴﾗｰ処理ｺｰﾄﾞ
	
	'メイン
	call Main

Sub Main()
	Dim apintIndx
	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngGyoshaCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")
	agintHyoujiKensu = Request("selKensu")

	'検索条件の企業データ取得
	if afGetKigyo = false then
'		call asErrorHTML
		exit sub
	end if

%>
	<body onload="parent.fraList.document.frmSearch.action='meisai.asp';
				  parent.fraList.document.frmSearch.submit();
				  parent.fraUpdate.location.href='../null.asp';">
	<center>
	<form method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">

	<p>
	<table>
	<tr>
	<td>
		<table WIDTH="310px" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
				bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
				bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<%	'検索結果表示件数%>
			<tr>
				<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" name="selKensu" style="WIDTH:45px" onchange="asSetCookie(frmSearch.selKensu.value);">
			<%	
					for apintIndx=5 to 25 step 5
						if apintIndx=cint(agintHyoujiKensu) then
			%>
							<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
			<%
						else
			%>
							<option value="<%=apintIndx%>"><%=apintIndx%></option>
			<%
						end if
					next
			%>
					</select>
					<font color=black>件</font>
				</td>
			</tr>
<%
	'企業名 
		call asSet_Kigyo
%>
			<tr height="26px">
				<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">選択</font>
				</td>
				<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="selectField">&nbsp;
					<!--<INPUT type="radio" name="chkTiku" value="1" >地区
					<INPUT type="radio" name="chkTiku" value="2" >店舗
					<INPUT type="radio" name="chkTiku" value="3" >全て-->
				</td>
			</tr>
		</table>
	</td>
	<td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
			<tr>
				<input type="button" value="入力リセット" 
					style="WIDTH: 80px" id="reset1" name="resClear" onclick="Javascript:reset();asSetHTML();">
			</tr>
		</table>
	</td>
	</tr>
	</table>	

	<input type="hidden" name="hidGyoshaCd" value="<%=aglngGyoshaCd%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidSentaku">

	</form>
	</center>
	</body>
	</html>
<%
end sub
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
'*  更新履歴　: 2001/04/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintCnt	'検索件数

	afGetKigyo = false
	
	'M_企業選択からデータ取得
	xStr = "SELECT M_企業選択.企業CD,M_企業.企業略称 " & _
		   "FROM M_企業 INNER JOIN M_企業選択 ON " & _
		   "M_企業.企業CD=M_企業選択.企業CD " & _
		   "WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & _
		   " ORDER BY M_企業選択.企業CD"
		   
	select case cfMkArraySearchData(xStr,apintCnt,agstrKigyoMTbl,True)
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
Sub asSet_Kigyo()
'************************************************************************
'*  関数名　　: Sub asSet_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/25 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apintIndx		'ｲﾝﾃﾞｯｸｽ
%>
<tr>
	<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
	<font color="white">企業名</font>
	</td>
	<td NOWRAP WIDTH="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select size="1" id="selKigyo" name="selKigyo" style="WIDTH:100%" onchange="asSetHTML();">
			<option value="NOSELECT">選択無し</option>
		<%
		for apintIndx=0 to ubound(agstrKigyoMTbl,2)  
		%>
			<option value="<% = agstrKigyoMTbl(0,apintIndx) %>"><%=agstrKigyoMTbl(1,apintIndx)%></option>
		<%		
		next
		%>
		</select>
</tr>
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
'*  更新履歴　: 2001/04/25 Ver 001 版数を001とする  by 林田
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



