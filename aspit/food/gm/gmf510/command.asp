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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/22 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2006/02/06 Ver 002 勤怠集計DL対応  by toho大森
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//コマンドボタン動作処理
function imgDownLoad1(){document.imgDownLoad.src="../images/download_on.gif";}
function imgDownLoad2(){document.imgDownLoad.src="../images/download.gif";}
function menuimg1(){document.menuimg.src="../images/menu_on.gif";}
function menuimg2(){document.menuimg.src="../images/menu.gif";}
function topimg1(){document.topimg.src="../images/top_on.gif";}
function topimg2(){document.topimg.src="../images/top.gif";}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "ダウンロード" %>
	return true;
}

function asSearch()
{
var xIdx;
var xLoop=parent.fraMeisai.frmDownLoad.hidKoumokusu.value;
var xFlg=0;
	if (parent.fraList.frmMeisai.hidPhase.value==2 && parent.fraList.frmMeisai.hidGetuKbn.value==0){
		for (xIdx=0; xIdx<2; xIdx++){
			if (csFuncChkDate(parent.fraMeisai.document.frmDownLoad.selYear[xIdx],parent.fraMeisai.document.frmDownLoad.selMonth[xIdx],parent.fraMeisai.document.frmDownLoad.selDay[xIdx])==false){
				return;};
		}
	}
	xIdx=0;
	while (xIdx<xLoop)
	{
		if (parent.fraMeisai.frmDownLoad.chkField[xIdx].checked==true){
			xFlg=1;}
		xIdx++;
	}
	
	if ((parent.fraMeisai.frmDownLoad.hidCombo.value==0)==false){
		if ((parent.fraMeisai.frmDownLoad.hidCombo.value==2)==false){
			//コンボ区分4(集計コンボのみ使用)の場合は各集計項目名称出力チェックボックス非表示 → 追加
			if ((parent.fraMeisai.frmDownLoad.hidCombo.value==4)==false){
				if (parent.fraMeisai.frmDownLoad.chkTiku.checked==true||parent.fraMeisai.frmDownLoad.chkGyo.checked==true||parent.fraMeisai.frmDownLoad.chkTenpo.checked==true){
					if (xFlg==0){xFlg=2;};
				}
			}
		}
	}
	
	if (xFlg==1){
		parent.fraMeisai.frmDownLoad.submit();}
	else{
		if (xFlg==2){
			alert("この選択項目だけではダウンロードできません");}
		else{
			alert("項目を選択して下さい");}
	}
}
<%
	call csFuncChkDate
%>
//-->
</script>
</head>

<body>

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
<%	'HTML文作成
	if Request("hidCommandPhase")="1" then	%>
		<!--ダウンロードボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
			<img SRC="../images/download.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="asSearch();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%	else	%>
		<!--ダウンロードボタン(使用不可)-->
		<tr><td align="center" NOWRAP>
			<img SRC="../images/download_disable.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ不可" WIDTH="90" HEIGHT="18"></td></tr>
<%	end if	%>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</table>
	
</body>
</html>

