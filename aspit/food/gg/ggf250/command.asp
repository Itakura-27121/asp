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
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/10/29 Ver 3.10.29 新規作成  by 山村
'*  　　　　　　　: 2004/10/29 Ver 3.10.29 新規作成  by 山村
'*　　　    　　　: 2008/09/08 Rev.8.9.8 棚卸単位機能対応/閉店店舗対応 by M.Iiduka
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//コマンドボタン動作処理
function imgDownLoad1()
{
	if(imgDownLoad.disabled==false){
		document.imgDownLoad.src="../images/download_on.gif";
	}
}
function imgDownLoad2()
{
	if(imgDownLoad.disabled==false){
		document.imgDownLoad.src="../images/download.gif";
	}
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
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "棚卸記入用データダウンロード" %>
	return true;
}

function afCheck()
{
    //編集中の場合、編集内容を破棄するか確認
    if(parent.fraMeisai.frmKensaku.selHacchu.value=='NOSELECT'){
        if (confirm("発注分類が選択されていませんが、よろしいですか？")==false){
            return false;
        }
    }
	return true;
}

//ダウンロードボタン使用不可
function afDisabled()
{
	imgDownLoad.disabled=true;
	imgDownLoad.src="../images/download_disable.gif";
}
//ダウンロードボタン使用不可解除
function afDisabled_Off()
{
	imgDownLoad.disabled=false;
	imgDownLoad.src="../images/download.gif";
}

//-->
</script>

<body>

	<table  height="100%" width="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr ALIGN="center"><td>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<!--ダウンロードボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
			<img SRC="../images/download.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="if(afCheck()){parent.fraMeisai.frmKensaku.submit();afDisabled();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table></td></tr>
		
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	</table>	

</body>
</html>
