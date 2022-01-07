<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/04/08 Ver 001 FC対応用にgbf010を元に新規作成 by 後藤
'*　　　　　　    : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//検索ボタン押下時データ処理
function afKensaku_Chk()
{
    if (afIsEnabled(document.imgKensaku)) {
        if (afNengetuChk()==false){return};
        //FC対応 2005/04/08 by goto -------s

        var xTmp = parent.fraList.frmSearch.hidTenpoList.value;
        xTmp = xTmp.substring(9,12);

        parent.fraList.afSetTenpo();
	
        imgKensaku.setAttribute("disabled", true);
        imgKensaku.src="../images/kensakukaishi_disable.gif";

        parent.fraList.frmSearch.action="../gbf010/meisai.asp";
        parent.fraList.frmSearch.target="fraMeisai";
        parent.fraList.frmSearch.submit();
        parent.fraList.frmSearch.action="../gbf010/update.asp";
        parent.fraList.frmSearch.target="fraUpdate";
        parent.fraList.frmSearch.submit();
        //FC対応 2005/04/08 by goto -------e
    }
}
		
//年月チェック
function afNengetuChk()
{
	//var xYear = parent.fraList.document.frmSearch.Nengetu_Year.value;
	//var xMonth = parent.fraList.document.frmSearch.Nengetu_Month.value;
	//var xDate;
	//var xSysYear = parent.fraList.document.frmSearch.hidSysYear.value;
	//var xSysMonth = parent.fraList.document.frmSearch.hidSysMonth.value;
	//var xSysDate;
	
	//月のフォーマット
	//xDate = xYear;
	//xDate = xDate + "/" + xMonth;
	//システム月のフォーマット
	//xSysDate = xSysYear;
	//xSysDate = xSysDate + "/" + xSysMonth;
	
	//大小比較
/*	if (xDate > xSysDate){
		alert("未来日付は入力できません");
		parent.fraList.document.frmSearch.hidYear.focus();
		return false;
	}	
	if (xDate <= parent.fraList.document.frmSearch.hidShimeMonth.value){
		alert("勤怠締済のデータは入力できません");
		parent.fraList.document.frmSearch.hidYear.focus();
		return false;
	}	*/
	return true; 
}

//コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi.gif";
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
	<% csAskEnd "応援入力" %>
	return true;
}
-->
</script>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
					onclick="afKensaku_Chk();" 
					border="0" width="90px" height="18px"></td></a></tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a></tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a></tr>
		</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>

</body>
</html>