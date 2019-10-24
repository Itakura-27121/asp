<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/06 Ver 001 版数を001とする  by 林田
'*　　　　　　　　: 2011/01/06 Rev 11.1.6 一括承認ﾎﾞﾀﾝ押下後制御追加 by 神田
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理

//全件検索
function afZenKensakuimg1()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgZenKensaku.disabled == false){
		document.imgZenKensaku.src="images/zenkenkensaku_on.gif";
	}
//document.imgZenKensaku.src="images/zenkenkensaku_on.gif";
// upd-end 2005/09/16 by H.Abe
}
function afZenKensakuimg2()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgZenKensaku.disabled == false){
		document.imgZenKensaku.src="images/zenkenkensaku.gif";
	}
//document.imgZenKensaku.src="images/zenkenkensaku.gif";
// upd-end 2005/09/16 by H.Abe
}

//新規分検索
function afSinkiKensakuimg1()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgSinkiKensaku.disabled == false){
		document.imgSinkiKensaku.src="images/shinkibunkensaku_on.gif";
	}
//document.imgSinkiKensaku.src="images/shinkibunkensaku_on.gif";
// upd-end 2005/09/16 by H.Abe
}
function afSinkiKensakuimg2()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgSinkiKensaku.disabled == false){
		document.imgSinkiKensaku.src="images/shinkibunkensaku.gif";
	}
//document.imgSinkiKensaku.src="images/shinkibunkensaku.gif";
// upd-end 2005/09/16 by H.Abe
}

//更新分検索
function afKousinKensakuimg1()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgKousinKensaku.disabled == false){
		document.imgKousinKensaku.src="images/koushinbunkensaku_on.gif";
	}
//document.imgKousinKensaku.src="images/koushinbunkensaku_on.gif";
// upd-end 2005/09/16 by H.Abe
}
function afKousinKensakuimg2()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgKousinKensaku.disabled == false){
		document.imgKousinKensaku.src="images/koushinbunkensaku.gif";
	}
//document.imgKousinKensaku.src="images/koushinbunkensaku.gif";
// upd-end 2005/09/16 by H.Abe
}

//未更新分検索
function afMiKousinKensakuimg1()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgMiKousinKensaku.disabled == false){
		document.imgMiKousinKensaku.src="images/misyoribun_on.gif";
	}
// document.imgMiKousinKensaku.src="images/misyoribun_on.gif";
// upd-end 2005/09/16 by H.Abe
}
function afMiKousinKensakuimg2()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgMiKousinKensaku.disabled == false){
		document.imgMiKousinKensaku.src="images/misyoribun.gif";
	}
//document.imgMiKousinKensaku.src="images/misyoribun.gif";
// upd-end 2005/09/16 by H.Abe
}

//一括承認
function afIkkatsuSyoninimg1()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgIkkatsuSyonin.disabled == false){
		document.imgIkkatsuSyonin.src="../images/ikkatusyonin_on.gif";
	}
//document.imgIkkatsuSyonin.src="../images/ikkatusyonin_on.gif";
// upd-end 2005/09/16 by H.Abe
}
function afIkkatsuSyoninimg2()
{
// upd-sta 2005/09/16 by H.Abe
	if(document.imgIkkatsuSyonin.disabled == false){
		document.imgIkkatsuSyonin.src="../images/ikkatusyonin.gif";
	}
//document.imgIkkatsuSyonin.src="../images/ikkatusyonin.gif";
// upd-end 2005/09/16 by H.Abe
}

//メニューへ戻る
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}

//トップに戻る
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}

//エラーチェック
//対象日チェック(検索ボタン押下時)
function afErrChk()
{
	//妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.TaishoFrom_Year", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Month", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Day" %>
			     
	<% csChkDate "parent.fraList.document.frmSearch.TaishoTo_Year", _
			     "parent.fraList.document.frmSearch.TaishoTo_Month", _
			     "parent.fraList.document.frmSearch.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "parent.fraList.document.frmSearch.TaishoFrom_Year", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Month", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Day", _
					 "parent.fraList.document.frmSearch.TaishoTo_Year", _
					 "parent.fraList.document.frmSearch.TaishoTo_Month", _
					 "parent.fraList.document.frmSearch.TaishoTo_Day" %>

// chg sta Rev 11.1.6
// add-sta 2005/09/16 by H.Abe
/*	document.imgZenKensaku.disabled = true;
	document.imgZenKensaku.src = "images/zenkenkensaku_disable.gif";
	document.imgSinkiKensaku.disabled = true;
	document.imgSinkiKensaku.src = "images/shinkibunkensaku_disable.gif";
	document.imgKousinKensaku.disabled = true;
	document.imgKousinKensaku.src = "images/koushinbunkensaku_disable.gif";
	document.imgMiKousinKensaku.disabled = true;
	document.imgMiKousinKensaku.src = "images/misyoribun_disable.gif";
	document.imgIkkatsuSyonin.disabled = true;
	document.imgIkkatsuSyonin.src = "../images/ikkatusyonin_disable.gif";
*/
// add-end 2005/09/16 by H.Abe
	//ﾎﾞﾀﾝ使用不可
	asjBtnDisabled();
	//Cookie保存
	parent.fraList.asjSetKensuCookie(parent.fraList.frmSearch.selHyoujiKensuList.value);
// chg end Rev 11.1.6

	return true;
}

//add sta Rev 11.1.6
//ﾎﾞﾀﾝ使用不可
function asjBtnDisabled(){

	document.imgZenKensaku.disabled = true;
	document.imgZenKensaku.src = "images/zenkenkensaku_disable.gif";
	document.imgSinkiKensaku.disabled = true;
	document.imgSinkiKensaku.src = "images/shinkibunkensaku_disable.gif";
	document.imgKousinKensaku.disabled = true;
	document.imgKousinKensaku.src = "images/koushinbunkensaku_disable.gif";
	document.imgMiKousinKensaku.disabled = true;
	document.imgMiKousinKensaku.src = "images/misyoribun_disable.gif";
	document.imgIkkatsuSyonin.disabled = true;
	document.imgIkkatsuSyonin.src = "../images/ikkatusyonin_disable.gif";
}

//明細画面ﾎﾞﾀﾝ使用不可
function asjMeisaiBtnDisabled(){

	parent.fraMeisai.frmKousin.btnChecked_All.disabled = true;	
	parent.fraMeisai.frmKousin.btnChecked_None.disabled = true;
	if (parent.fraMeisai.frmKousin.btnBefore){
		parent.fraMeisai.frmKousin.btnBefore.disabled = true;}
	if (parent.fraMeisai.frmKousin.btnAfter){
		parent.fraMeisai.frmKousin.btnAfter.disabled = true;}
	parent.fraMeisai.frmKousin.btnUp.disabled = true;
}
//add end Rev 11.1.6

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "食材承認一覧" %>
	return true;
}

//一括承認の確認メッセージ
function afIkkatsuMsg()
{
	if (confirm("一括して承認します、よろしいですか？")==false){
		return false;
	}
	return true;
}

-->
</script>

<body onunload="parent.fraList.asjSetKensuCookie(parent.fraList.frmSearch.selHyoujiKensuList.value);">
	<center>
	<!--コマンドボタン-->
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr><!--全件検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afZenKensakuimg1()" 
													  onMouseOut="afZenKensakuimg2()">
				<img SRC="images/zenkenkensaku.gif" name="imgZenKensaku" alt="全件検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=1;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--新規分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afSinkiKensakuimg1()" 
													  onMouseOut="afSinkiKensakuimg2()">
				<img SRC="images/shinkibunkensaku.gif" name="imgSinkiKensaku" alt="新規分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=2;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--更新分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afKousinKensakuimg1()" 
													  onMouseOut="afKousinKensakuimg2()">
				<img SRC="images/koushinbunkensaku.gif" name="imgKousinKensaku" alt="更新分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=3;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--未更新分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afMiKousinKensakuimg1()" 
													  onMouseOut="afMiKousinKensakuimg2()">
				<img SRC="images/misyoribun.gif" name="imgMiKousinKensaku" alt="未処理分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=4;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
<%	if Request("hidCommandPhase")=1 then	%>
			<tr>
				<!--一括承認ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afIkkatsuSyoninimg1()" 
													  onMouseOut="afIkkatsuSyoninimg2()">
				<img SRC="../images/ikkatusyonin.gif" name="imgIkkatsuSyonin" alt="一括承認" 
													   onclick="if(afIkkatsuMsg())
																{asjBtnDisabled();asjMeisaiBtnDisabled();
																parent.fraMeisai.document.frmKousin.hidIkkatu.value=1;
																parent.fraMeisai.document.frmKousin.submit();}"
																border="0" WIDTH="90" HEIGHT="18"></a></td>
<%	else	%>
			<tr>
				<!--一括承認ボタン(使用可)-->
				<td NOWRAP ALIGN="center">
				<img SRC="../images/ikkatusyonin_disable.gif" name="imgIkkatsuSyonin" alt="一括承認"
																border="0" WIDTH="90" HEIGHT="18"></td>
<%	end if	%>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afMenuimg1()" 
													  onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afTopimg1()" 
													  onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			</form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
			</form>
		</table></center>


</body>
</html>

