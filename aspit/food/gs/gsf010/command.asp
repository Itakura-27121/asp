<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/20 Ver 001 版数を001とする  by 志藤
'*                : Rev 22.1.6 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim i				'カウンタ
	Dim xChikuData()	'検索結果データ
	Dim xTotalData		'検索データ総数

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) 
{
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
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
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "入荷予定照会" %>
	return true;
}

var subWin;
function asCloseSubwin()
{
	if (parent.fraList.subWin==null){
		return true;
	}
	if (parent.fraList.subWin.closed){
		return true;
	}else{
		parent.fraList.subWin.close();
	}
}
function asOnClickSearch()
{
    
    if(parent.fraList.afTaishobiChk()){
        if (afIsEnabled(document.imgKensaku)) {
            
            asDisableButtons();
            asCloseSubwin();
            parent.fraList.document.frmSearch.submit();
        }
    }
    
}
//検索ボタン有効化
function asEnableButtons()
{
    imgKensaku.removeAttribute("disabled");
    imgKensaku.src="../images/kensakukaishi.gif";
}
//検索ボタン無効化
function asDisableButtons()
{
    imgKensaku.setAttribute("disabled", true);
    imgKensaku.src="../images/kensakukaishi_disable.gif";
}
//-->
</script>

</head>
<body onunload="asCloseSubwin();">

	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height=100%>
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  width=100% BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnClickSearch()" border="0" WIDTH="90" HEIGHT="18"></td></a>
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

	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	</TABLE>
</body>
</html>

