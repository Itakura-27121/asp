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
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 志藤
'*  更新履歴	  : 2003/11/14 Ver 002 検索2重押下防止  by 山村
'*  更新履歴      : 2007/05/31 Ver 7.5.30 発注入力摘要文言追加対応  by 飯塚
'*  更新履歴      : 2007/08/06 Rev 7.8.6 発注済検索機能変更対応 by 安倍
'*              　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
Dim apTitleNm

	if Request("hidDispPhase")="2" then
		apTitleNm = "食材別発注入力"
	else
		apTitleNm = "発注入力"
	end if
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgKoushinzumiKensaku1() {
	if(imgKoushinzumiKensaku.disabled == false) {
		document.imgKoushinzumiKensaku.src = "../images/hacchuzumi_on.gif";
	}
}
function imgKoushinzumiKensaku2() {
	if(imgKoushinzumiKensaku.disabled == false) {
		document.imgKoushinzumiKensaku.src = "../images/hacchuzumi.gif";
	}
}
function imgHacchuzumiKensaku1(){
	if (imgHacchuzumiKensaku.disabled==false){
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi_on.gif";}
}
function imgHacchuzumiKensaku2(){
	if (imgHacchuzumiKensaku.disabled==false){
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi.gif";}
}
function imgJidoukeisanhanei1(){
	if (imgJidoukeisanhanei.disabled==false){
		document.imgJidoukeisanhanei.src="images/jidoukeisanhanei_on.gif";}
}
function imgJidoukeisanhanei2(){
	if (imgJidoukeisanhanei.disabled==false){
		document.imgJidoukeisanhanei.src="images/jidoukeisanhanei.gif";}
}
function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgJokyoichiran1(){
	document.imgJokyoichiran.src="images/hacchujokyoichiran_on.gif";}
function imgJokyoichiran2(){
	document.imgJokyoichiran.src="images/hacchujokyoichiran.gif";}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";}
function imgTop2(){
	document.imgTop.src="../images/top.gif";}
function imgJokenshitei1(){
	document.imgJokenshitei.src="images/jokenshiteigamen_on.gif";}
function imgJokenshitei2(){
	document.imgJokenshitei.src="images/jokenshiteigamen.gif";}
	
//プログラム終了確認
function afAskEnd()
{
	//未更新確認
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新されていないデータがあります。発注入力を続けますか？")==true){
			return false;
		}
		return true;
	}
	<% csAskEnd apTitleNm %>
	return true;
}
//検索開始
function KensakuKaishi(xWhich)
{
	if (parent.fraKensaku.frmKensaku.selHBunrui.value==""){
		alert("発注分類が選択されていません");
		return false;
	}
	if (parent.fraKensaku.frmKensaku.hidKamokuCd.value!=0){
		if (confirm("科目 【" + parent.fraKensaku.frmKensaku.hidKamokuNm.value + "】 が指定されていますが、よろしいですか？")==false){
			return false;
		}
	}
	
	//食材名検索SQLチェック
	<% csChkSQL "parent.fraKensaku.frmKensaku.txtSyokuzaiName" %>
	
	var xPhase = "<% = Request("hidCommandPhase") %>";
	parent.fraKensaku.document.frmKensaku.hidZumiKensaku.value = xWhich;
	
	if (xPhase != "1" || xWhich == 2){
		if(xPhase != "" && xWhich == 2) {
			if(confirm("更新されていないデータは破棄されます。発注入力を続けますか？") == true) {
				return false;
			}
			// 初回検索モードに強制変更
			parent.fraKensaku.document.frmKensaku.hidWkTime.value = "";
			parent.fraMeisai.document.frmKoushin.hidPhase.value="";
		}
		//待ち画面ウインドウ表示
		showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
		parent.fraKensaku.document.frmKensaku.submit();
		//DISABLED設定
		DisabledSet();
	}else{
		if (parent.fraMeisai.ChkKoushin()){
			parent.fraMeisai.document.frmKoushin.hidPhase.value=3;
			parent.fraMeisai.document.frmKoushin.hidSearchPhase.value=1;
			//待ち画面ウインドウ表示
			showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
			parent.fraMeisai.document.frmKoushin.action=parent.fraMeisai.document.frmKoushin.frmName.value;
			parent.fraMeisai.document.frmKoushin.submit();
			//DISABLED設定
			DisabledSet();
		}
	}
}
//DISABLED設定
function DisabledSet(){
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushinzumiKensaku.disabled=true;
	document.imgKoushinzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgHacchuzumiKensaku.disabled=true;
	document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/koushin_disable.gif";
	<%if request("hidAutokbn") <> "0" then%>
	document.imgJidoukeisanhanei.disabled=true;
	document.imgJidoukeisanhanei.src="images/jidoukeisanhanei_disable.gif";
	<%end if%>
}
//データ更新開始
function KoushinKaishi()
{
	parent.fraTitle.HacchuHyoji.innerHTML ='';
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	parent.fraMeisai.document.frmKoushin.action=parent.fraMeisai.document.frmKoushin.frmName.value;
	parent.fraMeisai.document.frmKoushin.submit();
	//DISABLED設定
	DisabledSet();
}
//自動計算反映開始
function JidouKeisanHaneiKaishi()
{	
	if (confirm("自動計算分を発注量に反映させます。\nよろしいですか？\n（入力済データには反映されません）")==false){
		return false;
	}
	parent.fraMeisai.document.frmKoushin.hidPhase.value=8;
	parent.fraMeisai.document.frmKoushin.hidSearchPhase.value=1;
	parent.fraMeisai.document.frmKoushin.hidPageHoukou.value=1;
	parent.fraMeisai.document.frmKoushin.hidRecNum.value=parent.fraMeisai.document.frmKoushin.selKensu.value * (parent.fraMeisai.document.frmKoushin.selPage.value - 2);
	//待ち画面ウインドウ表示
	showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
	parent.fraMeisai.document.frmKoushin.action=parent.fraMeisai.document.frmKoushin.frmName.value;
	parent.fraMeisai.document.frmKoushin.submit();
	//DISABLED設定
	DisabledSet();
	return true;
}
//未更新確認
function AskNoKoushin()
{
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
	}
	return true;
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<%If Request("hidSyokiHyoji")="0" Then%>
	<!--検索ボタン(使用不可)-->
	<tr><td align="center" NOWRAP>
		<img SRC="../images/kensakukaishi_disable.gif" name="imgKensaku" alt="検索不可" border="0" WIDTH="90" HEIGHT="18"></td></tr>
	<!-- 更新済検索ボタン -->
	<tr><td align="center" nowrap>
		<img src="../images/hacchuzumi_disable.gif" name="imgKoushinzumiKensaku" alt="更新済検索不可" border="0" width="90px" height="18px"></td></tr>
	<!--発注済検索ボタン(使用不可)-->
<%	' 機能を使用不可としているため、非表示にしています %>
	<tr style="visibility:hidden;"><td align="center" NOWRAP>
		<img SRC="../images/hacchuzumi_disable.gif" name="imgHacchuzumiKensaku" alt="発注済検索不可"  border="0" WIDTH="0" HEIGHT="0"></td></tr>
	<!--更新ボタン(使用不可)-->
	<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td></tr>

	<%Else%>
	<!--検索ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi(0);" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!-- 更新済検索ボタン(使用可) -->
	<tr><td align="center" nowrap>
		<a href="#" target="_self" onMouseOver="imgKoushinzumiKensaku1();" onMouseOut="imgKoushinzumiKensaku2();">
		<img src="../images/hacchuzumi.gif" name="imgKoushinzumiKensaku" alt="更新済検索" onclick="KensakuKaishi(2);" border="0" width="90px" height="18px"></a></td></tr>
	<!--発注済検索ボタン(使用可)-->
<%	' 機能を使用不可としているため、非表示にしています %>
	<tr style="visibility:hidden;"><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgHacchuzumiKensaku1()" onMouseOut="imgHacchuzumiKensaku2()">
		<img SRC="../images/hacchuzumi.gif" name="imgHacchuzumiKensaku" alt="発注済検索" onclick="KensakuKaishi(1);" border="0" WIDTH="0" HEIGHT="0"></a></td></tr>
	
		<%'検索後表示%>
	<%if request("hidAutokbn") <> "0" then%>
		<%If Request("hidCommandPhase") = "1" and request("hidJidouHattyuNoPhase") <> "1" Then%>
		<!--自動計算反映ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgJidoukeisanhanei1()" onMouseOut="imgJidoukeisanhanei2()">
			<img SRC="images/jidoukeisanhanei.gif" name="imgJidoukeisanhanei" alt="自動計算反映" onclick="if(parent.fraMeisai.ChkKoushin()){JidouKeisanHaneiKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<%else%>
		<!--自動計算反映ボタン(使用不可)-->
		<tr><td align="center" NOWRAP>
			<img SRC="images/jidoukeisanhanei_disable.gif" name="imgJidoukeisanhanei" alt="自動計算反映不可" WIDTH="90" HEIGHT="18"></td></tr>
		<%end if%>
	<%end if%>
	<input type="hidden" name="test" value="<%=request("hidJidouHattyuNoPhase")%>">
	<%If Request("hidCommandPhase") = "1" Then%>
		<%'検索後表示%>
	<!--更新ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="if(parent.fraMeisai.ChkKoushin()){KoushinKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<%Else%>
	<!--更新ボタン(使用不可)-->
	<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td></tr>
	<%End If%>
	
	<%End If%>
	<%If Request("hidDispPhase") <> "2" Then%>
	<!--発注状況一覧ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgJokyoichiran1()" onMouseOut="imgJokyoichiran2()">
		<img SRC="images/hacchujokyoichiran.gif" name="imgJokyoichiran" alt="発注状況一覧" onclick="if(afAskEnd()){parent.fraKensaku.document.frmHacchujokyo.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<%End If%>
	<!--発注条件設定ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgJokenshitei1()" onMouseOut="imgJokenshitei2()">
		<img SRC="images/jokenshiteigamen.gif" name="imgJokenshitei" alt="発注条件設定" onclick="if(afAskEnd()){frmHacchuShitei.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾒﾆｭｰに戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

		<!--発注条件設定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
		<form action="wait.asp" method="POST" name="frmWait" target="WaitWindow"></form>
	</table>
</body>
</html>
