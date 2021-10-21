<%@ Language=VBScript %>
<%
'************************************************************************
'*  ファイル名  : koushin.asp
'*  機能概要    : テーブルのデータの修正
'*  備考        :
'*  更新履歴    : 2001/01/22 Ver 001 版数を001とする  by 山村
'*              : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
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
</head>


<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//データ更新(テーブル)
function afTableKoushin()
{
var apintEigyoCd 

	if (document.frmSyusei.selEigyoCd.value=="NOSELECT"){
		apintEigyoCd="";}
	else{
		apintEigyoCd=document.frmSyusei.selEigyoCd.value;}
		
	//parent.fraList.divEigyoCd<%= Request("hidIndx") %>.innerText=' ' + apintEigyoCd; 
	parent.fraList.frmSend.hidEigyoCd<%= Request("hidIndx") %>.value=apintEigyoCd; 
	parent.fraList.divEigyoNm<%= Request("hidIndx") %>.innerText=' ' + document.frmSyusei.hidEigyoNm.value; 
	parent.fraList.frmSend.hidEigyoNm<%= Request("hidIndx") %>.value=document.frmSyusei.hidEigyoNm.value; 
	//明細部のページを削除
	parent.fraMeisai.location.href="koushin.asp?nullpage=1";		
}
//営業所名セット
function afDataSet()
{
	if (frmSyusei.selEigyoCd.value=='NOSELECT'){
		document.frmSyusei.hidEigyoNm.value = "";}
	else{
		document.frmSyusei.hidEigyoNm.value = document.frmSyusei.selEigyoCd[frmSyusei.selEigyoCd.selectedIndex].text;
		}
}

//-->
</script>

<%
Dim agstrEigyoData()	'検索データ格納配列
Dim agintEigyoCnt		'検索データ件数
Dim agblnResultFlg		'検索結果
Dim agintError			'エラーコード

call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
		
	if Request("nullpage")="" then 
		xStr="SELECT 営業所CD,営業所略称 FROM M_仕入先営業所 WHERE 仕入先CD=" & Session("wk_ComCD")
		'検索データの取得
		agblnResultFlg = cfMkArraySearchData(xStr,agintEigyoCnt,agstrEigyoData,True)
				
		if agblnResultFlg = SQL_NG then
			'Dbエラー時処理
			agintError="99"
			call asErrorHTML
			exit sub
		end if
	
'		call csSetComboData(agstrEigyoData,agintEigyoCnt,1,"divEigyoNm","frmSyusei.selEigyoCd","frmSyusei.hidEigyoNm")
		call MakeHTML
	end if
	
	%>
	</html>
	<%
End Sub

Sub MakeHTML()
%>
	<body onload="afDataSet();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<table WIDTH="660px" height="23px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr align="center" height="20px">
			<td width="75px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
			<td width="225px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font></td>
			<td width="300px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名</font></td>
			<td width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">更新</font></td>
		</tr>
		<tr height="27px" align="center">
			<form action="koushin.asp" target="fraMeisai" method="post" name="frmSyusei" onsubmit="return false">
				<td noWrap width="75px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">&nbsp;<% = Request("hidTenpoCd") %>
					<input type="hidden" name="hidTenpoCd" value="<%= Request("hidTenpoCd") %>">
					<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd")%>">
				</td>
				<td noWrap width="225px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">&nbsp;<% = Request("hidTenpoNm") %>
					<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>">
				</td>
				<td noWrap width="300px" bgcolor=<% = MASTER_TABLE_FIELD %>>
					<select  size="1" id="EigyoCdList" name="selEigyoCd" style="HEIGHT: 22px; WIDTH: 300px;" onchange="afDataSet();">
					<%
					call csMakeList(agstrEigyoData,0,1,Request("hidEigyoCd"),true,agintEigyoCnt)
					%>
				</select>
					<input type="hidden" name="hidEigyoNm" value="<% = Request("hidEigyoNm") %>">
				</td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="60px" align="center">
					<input type="button" value="更新" name="btnUpd" style="HEIGHT: 22px; WIDTH: 40px" onclick="afTableKoushin();">
					<input type="hidden" name="hidIndx" value="<% = Request("hidIndx") %>">
				</td>
			</form>
		</tr>  
		</table>
	</body>
<%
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
'*  更新履歴　: 2001/01/19 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		parent.location.href = "error.asp?errorCd=<% = agintError %>";

	}
	//-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>