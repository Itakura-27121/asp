<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　:2001/03/05 Ver 001 版数を001とする  by白石
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim i				'カウンタ
	Dim xChikuData()	'検索結果データ

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">
<script Language="JavaScript">
<!--
//発注日妥当チェック(検索ボタン押下時)
function HattyubiChk()
{
	//支払予定日(From,To)妥当チェック
	<% csChkDate "parent.fraKensaku.document.frmSearch.DataFrom_Year", _
			     "parent.fraKensaku.document.frmSearch.DataFrom_Month", _
			     "parent.fraKensaku.document.frmSearch.DataFrom_Day" %>
			     
	<% csChkDate "parent.fraKensaku.document.frmSearch.DataTo_Year", _
			     "parent.fraKensaku.document.frmSearch.DataTo_Month", _
			     "parent.fraKensaku.document.frmSearch.DataTo_Day" %>
			     
	//支払予定日(From,To)大小比較チェック
	<% csDatecompare "parent.fraKensaku.document.frmSearch.DataFrom_Year", _
					 "parent.fraKensaku.document.frmSearch.DataFrom_Month", _
					 "parent.fraKensaku.document.frmSearch.DataFrom_Day", _
					 "parent.fraKensaku.document.frmSearch.DataTo_Year", _
					 "parent.fraKensaku.document.frmSearch.DataTo_Month", _
					 "parent.fraKensaku.document.frmSearch.DataTo_Day" %>
					 

	return true;
}
//確認ASPのデータを取得
function asGetdataFromKenskau()
{
//	年月日ＦＲＯＭ
    document.frmInfo.hidFromNen.value = parent.fraKensaku.document.frmSearch.DataFrom_Year.value;
    document.frmInfo.hidFromTuki.value = parent.fraKensaku.document.frmSearch.DataFrom_Month.value;
    document.frmInfo.hidFromHi.value = parent.fraKensaku.document.frmSearch.DataFrom_Day.value;
//  年月日ＴＯ 
    document.frmInfo.hidToNen.value = parent.fraKensaku.document.frmSearch.DataTo_Year.value;
    document.frmInfo.hidToTuki.value = parent.fraKensaku.document.frmSearch.DataTo_Month.value;
    document.frmInfo.hidToHi.value = parent.fraKensaku.document.frmSearch.DataTo_Day.value;
//  仕入先
    document.frmInfo.hidSiireSaki.value = parent.fraKensaku.document.frmSearch.DataSiire.value;
//  処理分類
    document.frmInfo.hidBunrui.value = parent.fraKensaku.document.frmSearch.DataBunrui.value;
//  エラーのみ？
	if (parent.fraKensaku.document.frmSearch.DataErrSel.checked == true) 
		document.frmInfo.hidErrSel.value = 1
	else
		document.frmInfo.hidErrSel.value = 0	
}   



//コマンドボタン動作処理
function kensakuimg1()
{
document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function kensakuimg2()
{
document.kensakuimg.src="../images/kensakukaishi.gif";
}
function menuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
document.topimg.src="../images/top.gif";
}
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "データ送受信管理" %>
	return true;
}
-->
</script>
</head>

<body>
	<!--コマンドボタン-->
	<table  width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<TR align="center"><td>
	<center>
	<table  width="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
			 onclick="asGetdataFromKenskau();if(HattyubiChk()){frmInfo.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る"  
			onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</TD></TR>
	</TABLE>
	</TD></TR>

<form action="meisai.asp" method="POST" name="frmInfo" target="fraMeisai">
    <input type="hidden" name="hidFromNen">
    <input type="hidden" name="hidFromTuki">
    <input type="hidden" name="hidFromHi">
    <input type="hidden" name="hidToNen">
    <input type="hidden" name="hidToTuki">
    <input type="hidden" name="hidToHi">
    <input type="hidden" name="hidSiireSaki">
    <input type="hidden" name="hidBunrui">
    <input type="hidden" name="hidErrSel">
	<input type="hidden" name="hidKensakuHoukou" value="0">	<!-- 検索方向（０：初期表示）-->
	<input type="hidden" name="hidRcdNumber" value="0">		<!-- 表示先頭位置		    -->
</form>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
	</TABLE></center>
</body>
</html>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>

