<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/06 Ver 001 版数を001とする  by 林田
'*				  : 2001/04/02 Ver 002 初期画面表示の変更　by 山村
'*                : Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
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
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<script type="text/javascript">
<!--

//コマンドボタン動作処理

//検索
function afKensakuimg1()
{
    if (!document.imgKensaku.disabled) {
        document.imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function afKensakuimg2()
{
    if (!document.imgKensaku.disabled) {
        document.imgKensaku.src="../images/kensakukaishi.gif";
    }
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
	<% csChkDate "parent.fraList.document.frmSearch.Hattyu_Year", _
			     "parent.fraList.document.frmSearch.Hattyu_Month", _
			     "parent.fraList.document.frmSearch.Hattyu_Day" %>
			     
	return true;
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "発注状況照会" %>
	return true;
}

//検索実行
function asjExecuteSearch() {
    if(afErrChk()){
        //クッキー保存
	    parent.fraList.asjSaveCookieData();

        //ボタン無効化
        asjDisableCommand();

        //検索実行
        parent.fraList.document.frmSearch.submit();
    }
}

//ボタン無効化
function asjDisableCommand() {
    asjChangeDisableCommand(true);
}

//ボタン有効化
function asjEnableCommand() {
    asjChangeDisableCommand(false);
}

//ボタン有効・無効制御
function asjChangeDisableCommand(jFlag) {
    document.getElementById('imgKensaku').disabled = jFlag;

    if (jFlag) {
        document.getElementById('imgKensaku').src = "../images/kensakukaishi_disable.gif";
    }else{
        document.getElementById('imgKensaku').src = "../images/kensakukaishi.gif";
    }
}
-->
</script>
<!-- 2001/04/02 by 山村
<body>　start-->
<body onload="asjExecuteSearch();">
<!-- 2001/04/02 end -->
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height=80px>
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="110px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afKensakuimg1()" 
													  onMouseOut="afKensakuimg2()">
				<img id="imgKensaku" SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
													   onclick="asjExecuteSearch();" 
													   border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</TD></TR>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</TABLE>

</body>
</html>

