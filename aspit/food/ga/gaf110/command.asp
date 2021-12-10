<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンドフレームを表示
'*  備考        :
'*  更新履歴    : 2001/09/20 Ver 001 版数を001とする  by 宮城
'*              : 2009/10/02 Rev 9.10.2 入力制御対応、閉店店舗非表示対応 by 大庭
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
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
function koushinimg1()
{
	if (afIsEnabled(document.koushinimg)) {
		document.koushinimg.src="../images/koushin_on.gif";
	}
}
function koushinimg2()
{
	if (afIsEnabled(document.koushinimg)) {
		document.koushinimg.src="../images/koushin.gif";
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
function imgMenu3()
{
document.imgUrinyu.src="../images/modoru_on.gif";
}
function imgMenu4()
{
document.imgUrinyu.src="../images/modoru.gif";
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
	<% csAskEnd "売上日報入力" %>
	return true;
}
function afkensaku()
{
	//二重クリック防止
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.koushinimg.setAttribute("disabled", true);
	document.koushinimg.src="../images/koushin_disable.gif";	
	parent.fraKensaku.frmKensaku.action='meisai.asp?hidstr=1&hidPhase=0&hidstart=<%=Request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	parent.fraKensaku.frmKensaku.submit();
}

-->
</script>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
	'初期表示
	%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
 		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
						onclick="if(parent.fraKensaku.afTaisyobiChk()){afkensaku();}" 
						border="0" width="90" height="18"></a></td></tr>
		<tr>
		<%if Request("hidCommandPhase")=1 then%>
			<!--更新ボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
			<img src="../images/koushin.gif" name="koushinimg" alt="更新"
				onclick="if(parent.fraMeisai.afKoushin_Chk()){parent.fraMeisai.frmMeisai.submit();}" border="0" width="90" height="18"></td></a>	
		<%else%>
			<!--更新ボタン(使用不可)-->
			<td nowrap align="center">
			<img src="../images/koushin_disable.gif" name="koushinimg" alt="更新不可" border="0" width="90" height="18"></td></a>
		<%end if%>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<%if Request("hidstart")="0" then%>
			<td align="center" NOWRAP>
				<a href="command.asp?hidstart=0&hidCommandPhase=<%=Request("hidCommandPhase")%>" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
						onclick="if(afAskEnd()){frmMenu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%else%>
			<td align="center" NOWRAP>
				<a href="command.asp?hidstart=1&hidCommandPhase=<%=Request("hidCommandPhase")%>&nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="imgMenu3()" onMouseOut="imgMenu4()">
					<img SRC="../images/modoru.gif" name="imgUrinyu" alt="売上入力に戻る" 
						onclick="if(afAskEnd()){frmUrinyu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%end if%>
		</tr>
		
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp?hidstart=<%=Request("hidstart")%>&hidCommandPhase=<%=Request("hidCommandPhase")%>&nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
						onclick="if(afAskEnd()){frmTop.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	<%
%>

	</td>
	</tr>
	


	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<form action="../gaf100/default.asp?hidstr=1&nextjyoken=<%=request("nextjyoken")%>" method="POST" name="frmUrinyu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	
	</table>	

</body>
</html>
