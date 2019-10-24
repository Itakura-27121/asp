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
'*  機能概要　　　: レシピマスタの第三コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/21 Ver 001 版数を001とする  by 林田
'*				 : 2001/05/18 Ver 002 分類の選択無し追加 by 山村
'************************************************************************
Dim xOnload

	if Request("hidOpenPhase")<>"" then
		xOnload="parent.fraList.frmSearch.submit();"
	end if

%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理

//検索
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}

//選択実行
function afJikkoimg1(){
	if (imgJikko.disabled==false){
		imgJikko.src="../images/sentakujikko_on.gif";}
}
function afJikkoimg2()
{
	if (imgJikko.disabled==false){
		imgJikko.src="../images/sentakujikko.gif";}
}

//閉じる
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}

function ajJikko(){
	parent.fraMeisai.frmSyokuzai.hidKousinPhase.value=1;
	parent.fraMeisai.frmSyokuzai.submit();
}
//***********エラーチェック*************/
function afErrChk()
{
	parent.fraList.asSetCookie()
	return true;
}
/**************************************/

// -->
</script>
<body onload="<%=xOnload%>">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="80px">
		<tr><td NOWRAP>
		<!--コマンドボタン-->
		<table width="110px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afKensakuimg1()" 
													  onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.submit();}" 
													   border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
<%	if Request("hidOpenPhase")="" then	%>
				<tr>
				    <!--選択実行ボタン(使用可)-->
					<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afJikkoimg1();" onMouseOut="afJikkoimg2();">
					<img SRC="../images/sentakujikko_disable.gif" name="imgJikko" alt="選択実行" onclick="ajJikko();" disabled
						border="0" WIDTH="90" HEIGHT="18"></td></a>
				</tr>
<%	end if	%>
			<tr>
			    <!--閉じるボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="commandsyokuzai.asp" target="_self" onMouseOver="afTojiruimg1();" onMouseOut="afTojiruimg2();">
				<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="frmTojiru.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</td></tr>
	</table>


<!--閉じる-->
<form action="Javascript:window.close();" method="POST" name="frmTojiru" target="_parent" onsubmit="return false">
</form>

</body>
</html>
