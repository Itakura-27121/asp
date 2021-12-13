<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2003/09/19 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6&32 by 吉村
'************************************************************************

Dim agintFlg
Dim aaa
	'店舗区分設定
	agintFlg = SESSION("WK_COMTYPE")	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//プレビューボタン押下時データ処理
function afPreview_Chk()
{

	if(!parent.fraList.afPreview_Chk()) {
		return false;
	}

	if (afShiireChk()==false){return false};
	return true;
}		
//仕入日チェック
function afShiireChk()
{
	//仕入日(From,To)妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.ShiireFrom_Year", _
			     "parent.fraList.document.frmSearch.ShiireFrom_Month", _
			     "parent.fraList.document.frmSearch.ShiireFrom_Day" %>
			     
	<% csChkDate "parent.fraList.document.frmSearch.ShiireTo_Year", _
			     "parent.fraList.document.frmSearch.ShiireTo_Month", _
			     "parent.fraList.document.frmSearch.ShiireTo_Day" %>
			     
	//仕入日(From,To)大小比較チェック
	<% csDatecompare "parent.fraList.document.frmSearch.ShiireFrom_Year", _
					 "parent.fraList.document.frmSearch.ShiireFrom_Month", _
					 "parent.fraList.document.frmSearch.ShiireFrom_Day", _
					 "parent.fraList.document.frmSearch.ShiireTo_Year", _
					 "parent.fraList.document.frmSearch.ShiireTo_Month", _
					 "parent.fraList.document.frmSearch.ShiireTo_Day" %>
					 
	return true;
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afPreviewimg1()
{
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview_on.gif";
	}
}
function afPreviewimg2()
{
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview.gif";
	}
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

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "食材別仕入表(食材単位)" %>
	return true;
}
<%
Dim i
%>
function afPreview()
{
	imgPreview.setAttribute("disabled", true);
	document.imgPreview.src="../images/preview_disable.gif";
	
	//明細単位
	for (apIdx = 0; apIdx < parent.fraList.document.frmSearch.radMeisai.length; apIdx++) {
		if (parent.fraList.document.frmSearch.radMeisai[apIdx].checked==true) {
			asSetCookie(1,parent.fraList.document.frmSearch.radMeisai[apIdx].value);
		}
	}
<%
	If agintFlg = 3 Then
%>
	//集計区分
	if (frmMenu.hidFCZeeCnt.value > 0) {
		<%For i=0 To 1%>
		if (parent.fraList.document.frmSearch.radShukeiKubn[<%=i%>].checked==true) {
			asSetCookie(2,<%=i%>);
		}
		<%Next%>
	}
<%
	End If
	If agintFlg = 3 Or agintFlg = 5 Then
%>
	//金額表示区分
	if (frmMenu.hidFCKubnFlg.value!=0) {
		<%For i=0 To 1%>
		if (parent.fraList.document.frmSearch.radKingakuHyojiKubn[<%=i%>].checked==true) {
			asSetCookie(3,<%=i%>);
		}
		<%Next%>
	}
<%
	End If
%>
	parent.fraList.document.frmSearch.submit();
}

//ｸｯｷｰに保存
function asSetCookie(xKubn,xIntValue)
{
	switch(xKubn) {
	  case 1:
		//明細単位
		csSetCookie("DefaultMeisai",xIntValue);
		break;
	  case 2:
		//集計区分
		csSetCookie("DefaultShukeiKubn",xIntValue);
		break;
	  case 3:
		//金額表示区分
		csSetCookie("DefaultKingakuKubn",xIntValue);
		break;
	}
}

//-->
</script>
<% 
	call csSetCookie	'クッキーに設定
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
			<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" onclick="if(afPreview_Chk()){afPreview()}" border="0" width="90" height="18"></td></a></tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a></tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a></tr>
		</table></td></tr>
		
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
		<input type="hidden" name="hidFCKubnFlg">
		<input type="hidden" name="hidFCZeeCnt">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>

</body>
</html>
