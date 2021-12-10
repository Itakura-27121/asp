<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンドフレームを表示
'*  備考        :
'*  更新履歴    : 2001/09/27 Ver 001 版数を001とする  by 宮城
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<SCRIPT Language="JavaScript">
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
    document.koushinimg.src="../images/koushin_on.gif";
}
function koushinimg2()
{
    document.koushinimg.src="../images/koushin.gif";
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
function imgUriage1()
{
    document.imgMenu.src="";
}
function imgUriage2()
{
    document.imgMenu.src="";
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
	<% csAskEnd "売上時間別入力" %>
	return true;
}
function asOnclickKensaku() {
    document.imgKensaku.setAttribute("disabled", true);
    document.imgKensaku.src="../images/kensakukaishi_disable.gif";
    if (parent.fraKensaku.afTaisyobiChk() == true) {
        afkensaku();
    } else {
        document.imgKensaku.removeAttribute("disabled");
        document.imgKensaku.src="../images/kensakukaishi.gif";
    }

}
function afkensaku()
{
	parent.fraKensaku.frmKensaku.action='meisai.asp?hidstr=1&hidPhase=0&hidstart=<%=Request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	parent.fraKensaku.frmKensaku.submit();
}

//-->
</SCRIPT>
<%	
	Call csGetCookie	'クッキー取得関数の呼び出し
%>
</HEAD>
<BODY>
<TABLE height="100%" width="100%">
<TR>
	<TD valign="middle" ALIGN="center">
		<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
 		<TR>
			<!--プレビューボタン(使用可)-->
			<TD nowrap align="center">
				<A href="command.asp?hidstart=<%=Request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<IMG src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
					     onclick="asOnclickKensaku()" 
					     border="0" width="90" height="18"></A></TD>
		</TR>
		<TR>
			
			<TD nowrap align="center">
				<%If CStr(Request("hidCommandPhase")) = "1" Then%>
				<!--更新ボタン(使用可)-->
				<A href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
					<IMG src="../images/koushin.gif" name="koushinimg" alt="更新"
					     onclick="if(parent.fraMeisai.afKoushin_Chk()){parent.fraMeisai.frmMeisai.submit();}" border="0" width="90" height="18"></TD></A>	
				<%Else%>
				<!--更新ボタン(使用不可)-->
				<IMG src="../images/koushin_disable.gif" name="koushinimg" alt="更新不可" border="0" width="90" height="18"></TD></A>
				<%End If%>
		</TR>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<TR>
			<TD align="center" NOWRAP>
				<%If Request("hidstart")="0" Then%>
				<A href="command.asp?hidstart=0&hidCommandPhase=<%=Request("hidCommandPhase")%>" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<IMG SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
						onclick="if(afAskEnd()){frmMenu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></A></TD>
				<%Else%>
				<A href="command.asp?hidstart=1&hidCommandPhase=<%=Request("hidCommandPhase")%>&nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="imgMenu3()" onMouseOut="imgMenu4()">
					<IMG SRC="../images/modoru.gif" name="imgUrinyu" alt="売上入力に戻る" 
						onclick="if(afAskEnd()){frmUrinyu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></A></TD>
				<%End If%>
		</TR>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<TR>
			<TD align="center" NOWRAP>
				<A href="command.asp?hidstart=<%=Request("hidstart")%>&hidCommandPhase=<%=Request("hidCommandPhase")%>&nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<IMG src="../images/top.gif" name="imgTop" alt="topに戻る" 
					     onclick="if(afAskEnd()){frmTop.submit();}" 
					     border="0" WIDTH="90" HEIGHT="18"></A></TD>
		</TR>
		</TABLE>
	</TD>
</TR>
</TABLE>	


<!--ﾒﾆｭｰ画面に戻る-->
<FORM action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</FORM>
<FORM action="../gaf100/default.asp?hidstr=1&nextjyoken=<%=request("nextjyoken")%>" method="POST" name="frmUrinyu" target="_parent">
</FORM>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<FORM action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</FORM>
	

</BODY>
</HTML>
