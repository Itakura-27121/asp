<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 中本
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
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
function afKoushinimg1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function afKoushinimg2()
{
document.imgKoushin.src="../images/koushin.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "仕入先カレンダー" %>
	return true;
}

//日付妥当性チェック
function asChkDate()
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
	return true;
}

//検索開始
function KensakuKaishi()
{
	parent.fraCommand.document.frmSend.hidUserId.value = parent.fraList.document.frmSearch.hidUserId.value;
	parent.fraCommand.document.frmSend.hidShiiresakiCd.value = parent.fraList.document.frmSearch.hidShiiresakiCd.value;
	parent.fraCommand.document.frmSend.submit();
	parent.fraList.document.frmSearch.submit();
}
//データ更新開始
function KoushinKaishi()
{
	parent.fraCommand.document.frmSend.hidUserId.value = parent.fraList.document.frmSearch.hidUserId.value;
	parent.fraCommand.document.frmSend.hidShiiresakiCd.value = parent.fraList.document.frmSearch.hidShiiresakiCd.value;
	parent.fraList.document.frmSearch.submit();
	parent.fraCommand.document.frmSend.submit();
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

-->
</script>

</head>
<body onunload="asCloseSubwin();">
	<TABLE ALIGN="center" BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="100%">
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if(asChkDate()){KensakuKaishi();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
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
	</TABLE>

<!--入力部へ-->
<form action="nyuryoku.asp" method="POST" name="frmSend" target="fraUpdate">
	<input type="hidden" name="hidUserId">  <!--検索画面での仕入先CDからvalueが設定-->
	<input type="hidden" name="hidShiiresakiCd">  <!--検索画面での仕入先CDからvalueが設定-->
	<input type="hidden" name="hidPhase" value=0>
</form>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>

