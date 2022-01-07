<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　: command.asp
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/27 Ver 001 版数を001とする by 神田
'*  更新履歴　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
//検索
function asKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)){document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function asKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)){document.imgKensaku.src="../images/kensakukaishi.gif";}
}
//未確定入庫検索
function asMikakuteiImg1()
{
    if (afIsEnabled(document.imgMikakutei)){document.imgMikakutei.src="images/mikakutei_on.gif";}
}
function asMikakuteiImg2()
{
    if (afIsEnabled(document.imgMikakutei)){document.imgMikakutei.src="images/mikakutei.gif";}
}
//更新
function asKoushinImg1()
{
    if (afIsEnabled(document.imgKoushin)){document.imgKoushin.src="../images/koushin_on.gif";}
}
function asKoushinimg2()
{
    if (afIsEnabled(document.imgKoushin)){document.imgKoushin.src="../images/koushin.gif";}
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

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "食材入出庫入力" %>
	return true;
}

//検索処理
function asKensaku()
{
    if (afIsEnabled(document.imgKensaku)) {
        if (parent.fraKensaku.afInputCheck(0)) {
            asPreview();
        }
    }
}

//未確定入庫検索処理
function asMikakutei()
{
    if (afIsEnabled(document.imgMikakutei)) {
        if (parent.fraKensaku.afInputCheck(1)) {
            asPreview();
        }
    }
}

//明細表示
function asPreview()
{
	asSetKensakuDisable(true);
	asSetMikakuteiDisable(true);
	asSetKoushinDisable(true);
	//Cookieｾｯﾄ
	parent.fraKensaku.asSetCookie();
	//ｻﾌﾞｳｨﾝﾄﾞｳClose
	parent.fraKensaku.asCloseSubWindow();
	if (parent.fraMeisai.frmMeisai){
		parent.fraMeisai.asCloseWindow();
	}
	parent.fraKensaku.frmKensaku.submit();
}

//更新処理
function asUpdate()
{
    if (afIsEnabled(document.imgKoushin)) {
        if (parent.fraMeisai.afChkKoushin()) {
            asSetKensakuDisable(true);
            asSetMikakuteiDisable(true);
            asSetKoushinDisable(true);
            //ｻﾌﾞｳｨﾝﾄﾞｳClose
            parent.fraKensaku.asCloseSubWindow();
            parent.fraMeisai.asCloseWindow();

            parent.fraMeisai.frmMeisai.hidPhase.value=3;
            parent.fraMeisai.frmMeisai.submit();
        }
    }
}

//画像disabled制御
//検索ﾎﾞﾀﾝ
function asSetKensakuDisable(vFlg){

	if (vFlg == true){
	    document.imgKensaku.setAttribute("disabled", true);
		document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	}else{
	    document.imgKensaku.removeAttribute("disabled");
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
//未確定検索ﾎﾞﾀﾝ
function asSetMikakuteiDisable(vFlg){

	if (vFlg == true){
	    document.imgMikakutei.setAttribute("disabled", true);
		document.imgMikakutei.src="images/mikakutei_disable.gif";
	}else{
	    document.imgMikakutei.removeAttribute("disabled");
		document.imgMikakutei.src="images/mikakutei.gif";
	}
}
//更新ﾎﾞﾀﾝ
function asSetKoushinDisable(vFlg){

	if (vFlg == true){
	    document.imgKoushin.setAttribute("disabled", true);
		document.imgKoushin.src="../images/koushin_disable.gif";
	}else{
	    document.imgKoushin.removeAttribute("disabled");
		document.imgKoushin.src="../images/koushin.gif";
	}
}
-->
</script>
</head>

<body>
	<table border="0" cellspacing="0" cellpadding="0" height="100%" width="100%">
		<tr><td nowrap valign="middle" align="center">
		<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="asKensakuimg1()" onMouseOut="asKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
				onclick="asKensaku();" border="0" width="90" height="18"></td></a>
			</tr>
 			<tr>
				<!--更新ボタン(使用不可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="asKoushinImg1()" onMouseOut="asKoushinimg2()">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="更新" disabled
				onclick="asUpdate();" border="0" width="90" height="18"></a></td>
			</tr>
 			<tr>
				<!--未確定入庫検索ボタン(使用可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="asMikakuteiImg1()" onMouseOut="asMikakuteiImg2()">
				<img src="images/mikakutei.gif" name="imgMikakutei" alt="未確定入庫検索" 
				onclick="asMikakutei();" border="0" width="90" height="18"></a></td>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){document.frmMenu.submit();}" border="0" width="90" height="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){document.frmLogin.submit();}" border="0" width="90" height="18"></td></a>
			</tr>
		</table>
		</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>
</body>
</html>

