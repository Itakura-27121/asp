<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2007/01/23 Rev 7.1.19 FCザー対応 by 香山
'*              : Rev 20.8.26  No.152 PHPバージョンアップ（s-1065） POPUP起動対応 by 鈴木
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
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
	<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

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
function afKensakuimg1()
{
	if (afIsEnabled(document.imgKensaku)) {
		imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (afIsEnabled(document.imgKensaku)) {
		imgKensaku.src="../images/kensakukaishi.gif";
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

//閉じる
function ajOnClose()
{
    document.imgReturn.src="../images/tojiru_on.gif";
}
function ajOutClose()
{
    document.imgReturn.src="../images/tojiru.gif";
}


//エラーチェック
//対象日チェック(検索ボタン押下時)
function afErrChk()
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

//検索実行
function afKensakuSubmit()
{
	//クッキー保存
	parent.fraList.asSetDispCnt(parent.fraList.document.frmSearch.selHyoujiKensuList.value);
	//金額表示区分(表示されている時のみ)
	if (parent.fraList.document.frmSearch.hidTenpoFlg.value == 3 && parent.fraList.document.frmSearch.hidFCKbunFlg.value == 1){
		parent.fraList.asSetDispRadio();
	}
	imgKensaku.src="../images/kensakukaishi_disable.gif";
	imgKensaku.setAttribute("disabled", true);
	parent.fraList.document.frmSearch.submit();
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "買掛照合" %>
	return true;
}
-->
</script>

<body>

	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height=80px>
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="110px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
														onMouseOver="afKensakuimg1()" 
														onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
														onclick="if(afErrChk()){afKensakuSubmit();}" 
														border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<% If Request("hdnParFlg") <> "1" Then %>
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
			<% Else %>
			<tr>
				<!--閉じるボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="ajOnClose()" onMouseOut="ajOutClose()">
				<img SRC="../images/tojiru.gif" name="imgReturn" alt="閉じる" 
				onclick="if(askEnd()){top.window.close();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<% End If %>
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

