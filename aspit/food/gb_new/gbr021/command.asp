<%@ Language=VBScript %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
    history.forward();
//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/preview.gif";
	}
}
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "勤怠一覧表" %>
	return true;
}
function afChk()
{

return true;
}
function afPreview()
{
    if (afIsEnabled(document.imgKensaku)) {
        if(parent.list.afSearch()){
            //ins-sta Rev 5.3.25 by nishimura ２重クリック防止
            imgKensaku.setAttribute("disabled", true);
            imgKensaku.src="../images/preview_disable.gif";
            //ins-end Rev 5.3.25
            parent.list.asjSetCookie();
            parent.list.frmSearch.action='../gbr020/keisai.asp?hidPage=' + csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
            parent.list.frmSearch.submit();
        }
    }
}
-->
</script>
</head>

<%
call csGetCookie	'クッキー取得関数の呼び出し
'2006/06/13 Ver 6.6.5 by T.Yoshimura----BEGIN
call csSetCookie	'クッキー取得関数の呼び出し
'2006/06/13 Ver 6.6.5 by T.Yoshimura----END
%>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="90%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="afPreview();" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	</table>
	</td></tr>


		<!--明細表示-->
		<!--<form action="" method="POST" name="frmKeisai" target="main" onsubmit="return false">
		<!--<input type="hidden" name="hidKigyoCd">		<!--検索画面での企業CDからvalueが設定-->
		<!--<input type="hidden" name="hidYearFrom">	<!--検索画面での支払予定日（From）からvalueが設定-->
		<!--<input type="hidden" name="hidMonthFrom">	<!--検索画面での支払予定日（From）からvalueが設定-->
		<!--<input type="hidden" name="hidDayFrom">		<!--検索画面での支払予定日（From）からvalueが設定-->
		<!--<input type="hidden" name="hidYearTo">		<!--検索画面での支払予定日（To）からvalueが設定-->
		<!--<input type="hidden" name="hidMonthTo">		<!--検索画面での支払予定日（To）からvalueが設定-->
		<!--<input type="hidden" name="hidDayTo">		<!--検索画面での支払予定日（To）からvalueが設定-->
		<!--/form>-->
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>

</BODY>
</HTML>
