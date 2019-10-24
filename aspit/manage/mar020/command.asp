<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞ部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
%>




<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//コマンドボタン動作処理
function imgTouroku1()
{
document.imgTouroku.src="images/Touroku_on.gif";
}
function imgTouroku2()
{
document.imgTouroku.src="images/Touroku.gif";
}
function imghakko1()
{
document.imghakko.src="images/hakko_on.gif";
}
function imghakko2()
{
document.imghakko.src="images/hakko.gif";
}
function imgkensakukaishi1()
{
document.imgkensakukaishi.src="images/kensakukaishi_on.gif";
}
function imgkensakukaishi2()
{
document.imgkensakukaishi.src="images/kensakukaishi.gif";
}
function imgKensaku1()
{
document.imgKensaku.src="images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="images/kensakukaishi.gif";
}
function imgMenu1()
{
document.imgMenu.src="images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="images/menu.gif";
}
function imgTop1()
{
document.imgTop.src="images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "オブジェクト管理（履歴）" %>
	return true;
}
var Win;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}
function afFrmInfo(xFlg)
{

	if (xFlg == 0){
	//発行
		Win = window.open("","RptFrame","width=789,height=545,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		parent.fraKensaku.document.frmKensaku.action = "crw.asp"
		parent.fraKensaku.document.frmKensaku.target = "RptFrame"
		parent.fraKensaku.document.frmKensaku.submit();
	}
	else{
	//検索
		parent.fraKensaku.document.frmKensaku.action = "meisai.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();
	}

}

	//新規用画面を開く
	function asOpenUpdWindow(){	
		//RptWinは第3ｳｲﾝﾄﾞｳの名前
		Win = window.open("","updWindow","width=789,height=400,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		frmShinki.submit();
	}


-->
</script>
</head>
<body onUnload="asWindowChk();">
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgkensakukaishi1()" onMouseOut="imgkensakukaishi2()">
		<img SRC="images/kensakukaishi.gif" name="imgkensakukaishi" alt="検索" onclick="if(parent.fraKensaku.afTaishobiChk()){afFrmInfo(1);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--プレビューボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imghakko1()" onMouseOut="imghakko2()">
		<img SRC="images/hakko.gif" name="imghakko" alt="プレビュー" onclick="if(parent.fraKensaku.afTaishobiChk()){afFrmInfo(0);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--新規登録ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgTouroku1()" onMouseOut="imgTouroku2()">
		<img SRC="images/Touroku.gif" name="imgTouroku" alt="新規登録" onclick="asOpenUpdWindow();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>
	
	<!--新規登録-->
	<form action="meisai.asp" method="POST" name="frmShinki" target="updWindow">
		<input type="hidden" name="hidPhase" value="2">
	</form>
		
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../food/menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	<form action="kensaku.asp" name="frmKensaku" target="fraKensaku">
	</form>
	</table>	


</body>
</html>
