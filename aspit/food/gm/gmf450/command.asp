<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/04/04 Ver 001 版数を001とする  by 林田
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
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理

//全件検索
function afZenKensakuimg1()
{
document.imgZenKensaku.src="images/zenkenkensaku_on.gif";
}
function afZenKensakuimg2()
{
document.imgZenKensaku.src="images/zenkenkensaku.gif";
}


//処理済分検索
function afSyoriZumiimg1()
{
document.imgKousinKensaku.src="images/syorizumibun_on.gif";
}
function afSyoriZumiimg2()
{
document.imgKousinKensaku.src="images/syorizumibun.gif";
}

//未更新分検索
function afMiKousinKensakuimg1()
{
document.imgMiKousinKensaku.src="images/misyoribun_on.gif";
}
function afMiKousinKensakuimg2()
{
document.imgMiKousinKensaku.src="images/misyoribun.gif";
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

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "企業食材マスタ更新一覧" %>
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
				<!--全件検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afZenKensakuimg1()" 
													  onMouseOut="afZenKensakuimg2()">
				<img SRC="images/zenkenkensaku.gif" name="imgZenKensaku" alt="全件検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=1;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></td></a>
			  </td>
			</tr>
			<tr>
				<!--処理済分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afSyoriZumiimg1()" 
													  onMouseOut="afSyoriZumiimg2()">
				<img SRC="images/syorizumibun.gif" name="imgKousinKensaku" alt="処理済分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=2;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
				<!--未更新分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afMiKousinKensakuimg1()" 
													  onMouseOut="afMiKousinKensakuimg2()">
				<img SRC="images/misyoribun.gif" name="imgMiKousinKensaku" alt="未処理分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=3;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afMenuimg1()" 
													  onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afTopimg1()" 
													  onMouseOut="afTopimg2()">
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

