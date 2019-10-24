<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2001/05/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xTemp
Dim xTmpAry()
Dim xCtlCommand

	xCtlCommand = "OFF"

	xSql = " SELECT *"
	xSql = xSql & " FROM MNT_ﾎﾞﾀﾝ制御"
	xSql = xSql & " WHERE 企業区分 = " & Session("Wk_ComType")
	xSql = xSql & " AND 企業CD = " & Session("Wk_ComCd")
	xSql = xSql & " AND 業者食材一覧 = 1"

	select case cfMkArraySearchData(xSql,xTemp,xTmpAry,true)
	case SQL_SUCCESS
		xCtlCommand = "ON"
	'エラー
	case SQL_DATA_NONE
	'検索データ無し
	end select

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function imgKoushin1()
{
document.imgKoushin.src="../images/koushinjikko_on.gif";
}
function imgKoushin2()
{
document.imgKoushin.src="../images/koushinjikko.gif";
}
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
function imgClose1()
{
document.imgClose.src="../images/tojiru_on.gif";
}
function imgClose2()
{
document.imgClose.src="../images/tojiru.gif";
}
function imgDownLoad1()
{
document.imgDownLoad.src="../images/download_on.gif";
}
function imgDownLoad2()
{
document.imgDownLoad.src="../images/download.gif";
}
function imgUpLoad1()
{
document.imgUpLoad.src="../images/upload_on.gif";
}
function imgUpLoad2()
{
document.imgUpLoad.src="../images/upload.gif";
}
function imgKakunin1()
{
document.imgKakunin.src="../images/ikkatukakunin_on2.gif";
}
function imgKakunin2()
{
document.imgKakunin.src="../images/ikkatukakunin2.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "業者食材一覧" %>
	return true;
}
<%
	call csFuncChkDate
%>
//検索
function asSearch()
{
	if (parent.fraSearch.document.frmSearch.hidDate.value!='//'){
		if (csFuncChkDate(parent.fraSearch.document.frmSearch.selYear,parent.fraSearch.document.frmSearch.selMonth,parent.fraSearch.document.frmSearch.selDay)==false){
			return;}}
	parent.fraSearch.frmSearch.submit();		
}

function asUpdate()
{
	if(parent.fraList.asChkUpdSel()){
		if (confirm("更新します、よろしいですか？")){
			parent.fraList.frmChgPage.hidKousinFlg.value=2;
			parent.fraList.frmChgPage.action="list.asp"
			parent.fraList.frmChgPage.submit();
		}
	}
}
//一括確認
function IkkatuKakunin(){
	if (confirm("企業側の情報(単価等)で業者側の情報(単価等)を上書き更新しますがよろしいですか？")){
		parent.fraList.location.href="list.asp?hidKousinFlg=3";}
}

function asDownLoad()
{
	parent.fraList.frmChgPage.DownLoadFlg.value=1;
	parent.fraList.frmChgPage.action="list.asp"
	parent.fraList.frmChgPage.submit();
	parent.fraList.frmChgPage.action="javascript:void(0)"
	parent.fraList.frmChgPage.DownLoadFlg.value=0
}
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
<%
	if Request("hidCommandPhase")<>"3" then
%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asSearch();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

	<%	'HTML文作成
		select case Request("hidCommandPhase")
		case "1"
		'検索後表示
			%>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
				<img SRC="../images/koushinjikko.gif" name="imgKoushin" alt="更新" onclick="asUpdate();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ダウンロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
				<img SRC="../images/download.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="asDownLoad();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<%
		case "2"
		'初期表示
			%>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
				<img SRC="../images/koushinjikko_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td></tr>
			<!--ダウンロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
				<img SRC="../images/download.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="asDownLoad();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<%
		case else
		'初期表示
			%>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
				<img SRC="../images/koushinjikko_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td></tr>
			<!--ダウンロードボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
				<img SRC="../images/download_disable.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ不可" WIDTH="90" HEIGHT="18"></td></tr>
			<%
		end select
		'if cint(Session("ComType"))=1 then %>			
			<!--アップロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<%	'end if %>	
	<%  if xCtlCommand = "ON" then %>
			<!--一括確認(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKakunin1()" onMouseOut="imgKakunin2()">
				<img SRC="../images/ikkatukakunin2.gif" name="imgKakunin" alt="企業情報で上書更新" onclick="IkkatuKakunin();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<%	end if	%>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
		<!--ｱｯﾌﾟﾛｰﾄﾞ-->
		<form action="list.asp?DownLoadFlg=2" method="POST" name="frmUpLoad" target="fraList"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>	
   <%
   else
   %>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgClose1()" onMouseOut="imgClose2()">
				<img SRC="../images/tojiru.gif" name="imgClose" alt="閉じる" onclick="top.window.close();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
	<%
	end if
	%>
	</table>

</body>
</html>

