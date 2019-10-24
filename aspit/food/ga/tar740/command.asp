<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	    : command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴　　	: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'*  　　　　		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function asjPreviewimg1()
{
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview_on.gif";}
}
function afjPreviewimg2()
{
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview.gif";}
}
function asjImgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function asjImgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function asjImgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function asjImgTop2()
{
document.imgTop.src="../images/top.gif";
}

//プログラム終了確認
function afjAskEnd()
{
	<% csAskEnd "売上分類別集計表" %>
	return true;
}

//プレビューボタン押下時処理
function afjPreview(apEditFlg)
{
	//入力チェック
	if(parent.fraKensaku.asjNyuryokuChk()== false){return false;}
	
	//二重クリック防止
	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";	
	
	//クッキー保存
	parent.fraKensaku.asjSetCookie();
	
	parent.fraKensaku.frmKensaku.action='../TAR740/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.submit();
}

//-->
</script>
<% 
	'クッキー取得関数の呼び出し
	call csGetCookie
	call csSetCookie
%>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成　	%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--プレビューボタン(使用可)-->
 		<tr>
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="asjPreviewimg1()" onMouseOut="afjPreviewimg2()">
					<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" 
						onclick="afjPreview();" border="0" width="90" height="18"></a></td></tr>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="asjImgMenu1()" onMouseOut="asjImgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
						onclick="if(afjAskEnd()){frmMenu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="asjImgTop1()" onMouseOut="asjImgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
						onclick="if(afjAskEnd()){frmTop.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<% End If %>

	</table>
	<%
%>

	</td>
	</tr>


	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>	

</body>
</html>
