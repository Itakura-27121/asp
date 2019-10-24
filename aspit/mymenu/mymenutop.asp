<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : mymenutop.asp
'*  機能概要　　　: マイメニュー設定（上フレーム）
'*  備考　　　　　:
'*  更新履歴　    : 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<%
	
	'■ 変数宣言
	Dim apHonbuTousei            '1：本部統制機能を使う
	Dim apWkTime
	Dim apTouseiKbn
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">

<script Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();


var subWinMyMenuBase
function asjSubWinOpen()
{
	asjSubWinClose();
	
	var url
	var option
	var xValue
	
	if (frmMyMenuTop.rdoTaisyo[0].checked){xValue=1}
	if (frmMyMenuTop.rdoTaisyo[1].checked){xValue=2}
	if (frmMyMenuTop.rdoTaisyo[2].checked){xValue=3}

	url = 'mymenubase.asp?rdoTaisyo='+ xValue
	option = 'width=520,height=500,top=200,left=280,'
	option = option + 'toolbar=no,menubar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWinMyMenuBase = window.open(url,'subWinMyMenuBase',option);
}
function asjSubWinClose()
{
	if (subWinMyMenuBase!=null){
		subWinMyMenuBase.close();
	}
}
//-->
</script>
</head>

<%	
	'メイン処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	
	'ﾜｰｸに使用する作成時間を取得する
	apWkTime = trim(request("hidWkTime"))
	
	'1：本部統制機能を使う 0：使わない
	apHonbuTousei=trim(request("hidHonbuTousei"))
	
	'1：マイメニュー　2:本部統制メニュー(本部ユーザ用) 3:本部統制メニュー(店舗ユーザ用)
	apTouseiKbn=trim(request("hidTouseiKbn"))
		
	'HTML作成
	Call asEditHTML
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	Dim xIdx			'ループカウンタ
	
%>
<body onload="frmMyMenuTop.submit();" onunload="asjSubWinClose()">
    
<table cellspacing="0" cellpadding="0" border="0">
<tr>
	<td><img src="../Image/header/mymenu-t.gif" width="776" height="55"></td>
</tr>
</table>
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px">
<tr>
	<td width="10px"></td>
	<td align="left" valign="top" width="150px"> 
		<form name="frmTop" action="../../<%= PORTAL_TOP_URL%>" method="post" target="_parent">
			<input type="image" src="../Image/button/top-go.gif" width="85" height="27">
		</form>
	</td>
	<td align="right" valign="bottom" colspan="2">
		<img width="85" height="27" name="btnToukou" src="../Image/button/touroku.gif" ALT="登録" onclick="parent.fraBottom.afClkTouroku();" style="cursor: pointer"><br>
		<img width="85" height="27" name="btnToukou" src="../Image/button/delete.gif" ALT="削除" onclick="parent.fraBottom.afClkDelete();" style="cursor: pointer">		
	</td>
</tr>
</table>
<form name="frmMyMenuTop" action="mymenulist.asp" method="post" target="fraBottom" onsubmit="return false;">
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px">
<%if apHonbuTousei = "1" then%>
<tr height="25px">
	<td width="10px"></td>
	<td colspan="3" valign="top">
		<img src="../Image/midashi/setteitaisyo.gif" alt="設定対象" WIDTH="73" HEIGHT="17">

		<%select case apTouseiKbn%>
		<%case "2"%>
		<input type="radio" name="rdoTaisyo" value="1" onclick="afkChangeTouseiKbn(true);">マイメニュー
		<input type="radio" name="rdoTaisyo" value="2" onclick="afkChangeTouseiKbn(false);" checked>本部統制メニュー（本部ユーザ用）
		<input type="radio" name="rdoTaisyo" value="3" onclick="afkChangeTouseiKbn(false);">本部統制メニュー（店舗ユーザ用）
		<%case "3"%>
		<input type="radio" name="rdoTaisyo" value="1" onclick="afkChangeTouseiKbn(true);">マイメニュー
		<input type="radio" name="rdoTaisyo" value="2" onclick="afkChangeTouseiKbn(false);">本部統制メニュー（本部ユーザ用）
		<input type="radio" name="rdoTaisyo" value="3" onclick="afkChangeTouseiKbn(false);" checked>本部統制メニュー（店舗ユーザ用）
		<%case else %>
		<input type="radio" name="rdoTaisyo" value="1" onclick="afkChangeTouseiKbn(true);" checked>マイメニュー
		<input type="radio" name="rdoTaisyo" value="2" onclick="afkChangeTouseiKbn(false);">本部統制メニュー（本部ユーザ用）
		<input type="radio" name="rdoTaisyo" value="3" onclick="afkChangeTouseiKbn(false);">本部統制メニュー（店舗ユーザ用）
		<%end select%>


	</td>
</tr>
<%else%>
		<input type="hidden" name="rdoTaisyo" value="1">
<%end if%>
<tr width="770px">
	<td width="10px"></td>
	<td align="left" width="350px">
		<img src="../Image/midashi/menulist.gif" alt="使用可能メニュー一覧" WIDTH="73" HEIGHT="17">
	</td>
	<td align="left" width="150px">
		<img src="../Image/midashi/mymenusettei.gif" alt="マイメニュー設定" WIDTH="73" HEIGHT="17">
	</td>	
	<td align="right">
		&nbsp;
		<%if apHonbuTousei = "1" then%>
		<input type="button" name="btnSelectBase" value="マイメニューベース選択" onclick="asjSubWinOpen()">
		<%end if%>
	</td>
</tr>
</table>
<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
<input type="hidden" name="hidBaseTenpo">
<input type="hidden" name="hidBaseUser">
<input type="hidden" name="hidBaseFlg">
</form>
</body>
</html>
<script Language="JavaScript">
<!--
<%select case apTouseiKbn%>
<%case "2","3"%>
<%case else %>
	<%if apHonbuTousei = "1" then%>
		frmMyMenuTop.btnSelectBase.disabled=true;
	<%end if%>
<%end select%>

//設定対象ラジオ選択変更時
function afkChangeTouseiKbn(vBln){
	frmMyMenuTop.hidWkTime.value="";
	frmMyMenuTop.submit();
	frmMyMenuTop.btnSelectBase.disabled=vBln;

}

-->
</script>
<%
End Sub
%>

<%
Sub asMessageHTML(pResuleCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoKekka()
{
	top.location.href = "kekka.asp?resultCd=<% = pResuleCd %>";
}
-->
</script>
<body OnLoad="GotoKekka();">
</body>
</html>
<%
End Sub
%>