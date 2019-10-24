<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: 
'*  更新履歴　	  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*　　　　　　　　: 2010/07/12 Rev 10.7.12 検索ﾎﾞﾀﾝ2重ｸﾘｯｸ防止　by 神田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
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
function afCloseimg1()
{
document.imgClose.src="../images/tojiru_on.gif";
}
function afCloseimg2()
{
document.imgClose.src="../images/tojiru.gif";
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "商品情報条件設定" %>
	return true;
}
//検索実行
function afKensaku()
{
	parent.fraKensaku.frmSearch.submit()
}
//検索ﾎﾞﾀﾝ2重ｸﾘｯｸ防止
function asjKensakuBtnDisabled(jMode)
{
	if (jMode == 'true'){	
		parent.fraCommand.imgKensaku.disabled = true;
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	}else{
		parent.fraCommand.imgKensaku.disabled = false;
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
//確認して閉じる(照会画面偏移時)
function afClose()
{	
	if(window.confirm('閉じてもよろしいですか？')){
		top.window.close();
	}
}
//-->
</script>
</head>
<body>
	<table class="tblCommand" width="100%" height="100%">
<%'■通常処理■%>
<%if Request("hidShokaiflg")="" then%>
		<tr>
			<td nowrap>
				<!--コマンドボタン-->
				<table class="tblCommand" border="0" cellspacing="0" cellpadding="0">
					<!--検索ボタン(使用可)-->
					<tr>
						<td nowrap align="center">
							<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asjKensakuBtnDisabled('true');afKensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>					
					<!--ﾒﾆｭｰに戻るボタン(使用可)-->
					<tr>
						<td nowrap align="center">
							<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()"><img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr><!--ﾒﾆｭｰ画面に戻る-->
					<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
					<tr>
						<td nowrap align="center">
							<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()"><img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr><!--ﾛｸﾞｲﾝID入力画面に戻る-->
				</table>
			</td>
		</tr>
	</table>
	<form action="../../../food/menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	
	
	<input type="hidden" name="hidsample">
	
	</form>
<%'■照会画面から偏移時処理■%>
<%else%>
		<tr>
			<td nowrap>
				<!--コマンドボタン-->
				<table class="tblCommand">
					<!--閉じるボタン(使用可)-->
					<tr>
						<td nowrap align="center">
							<a href="#" target="_self" onMouseOver="afCloseimg1()" onMouseOut="afCloseimg2()"><img src="../images/tojiru.gif" name="imgClose" alt="閉じる" onclick="afClose();" border="0" width="90" height="18"></a></td></tr>					
				</table>
			</td>
		</tr>
	</table>
<%end if%>
</body>
</html>