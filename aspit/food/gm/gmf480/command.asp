<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/09 Ver 001 版数を001とする  by 中本
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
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
//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function imgKensaku1()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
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
    if (afIsEnabled(document.imgUpLoad)){
        document.imgUpLoad.src="../images/upload_on.gif";}
}
function imgUpLoad2()
{
    if (afIsEnabled(document.imgUpLoad)){
        document.imgUpLoad.src="../images/upload.gif";}
}
function afShinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function afShinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "企業食材一覧" %>
	return true;
}
//大分類CD&仕入先CD選択チェック
function afChkCd()
{
	if (parent.fraSearch.document.frmSearch.selDaibunruiList.value==""){
		alert ("大分類を選択してください")
		parent.fraList.document.frmSearch.selDaibunruiList.focus();
		return false;
	}	
	if (parent.fraSearch.document.frmSearch.selShiiresakiList.value==""){
		alert ("仕入先を選択してください")
		parent.fraList.document.frmSearch.selShiiresakiList.focus();
		return false;
	}
	
	parent.fraCommand.imgKensaku.disabled=true;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	
	return true;
	
	
}

var SubWin_Input;
function afOpenKSTWindow(xKigyo,xCD,xFlg)
{

	SubWin_Input = window.open("default_input.asp?hidKigyoCd=" + xKigyo +
				"&hidFlg=" + xFlg + 
				"&hidSyokuzaiCD=" + xCD
				,"SubWin_Input"
				,",width=789,height=545,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes");
}
function afWindowChk()
{
	if (SubWin_Input!=null){
	if (SubWin_Input.closed){
	}else{
		SubWin_Input.close();
	}}
	return true;
}
function asOnClickKensaku() {
    if (afIsEnabled(document.imgKensaku)) {
        parent.fraTitle.asCloseWin();
        afWindowChk();
        if(afChkCd()){
            imgKensaku.setAttribute("disabled", true);
            imgKensaku.src="../images/kensakukaishi_disable.gif";
            parent.fraSearch.frmSearch.submit();
        }
    }
}
function asOnClickUpLoad() {
    if (afIsEnabled(document.imgUpLoad)) {
        imgUpLoad.setAttribute("disabled", true);
        imgUpLoad.src="../images/upload_disable.gif";
        frmUpLoad.submit();
    }
}
-->
</script>
</head>

<!--検索-->
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnClickKensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%		'HTML文作成
		select case Request("hidCommandPhase")
		case "1"%>
			<!--ダウンロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
				<img SRC="../images/download.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" 
				     onclick="parent.fraList.frmChgPage.DownLoadFlg.value='1';parent.fraList.frmChgPage.hidKensakuHoukou.value='000';parent.fraList.frmChgPage.submit();parent.fraList.frmChgPage.DownLoadFlg.value=0" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%		case else%>			
			<!--ダウンロードボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
				<img SRC="../images/download_disable.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ不可" WIDTH="90" HEIGHT="18"></td></tr>
<%		end select
		'if cint(Session("ComType"))=1 then %>			
			<!--アップロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="asOnClickUpLoad();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<%	'end if %>
			<!--企業食材登録ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img SRC="../images/touroku.gif" name="shinkiimg" alt="企業食材登録" onclick="parent.fraTitle.asCloseWin();afOpenKSTWindow(<%=Session("wk_ComCD")%>,'',0);" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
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
	</table>

</body>
</html>

