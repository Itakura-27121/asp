<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2010/08/26 Ver 001 版数を001とする  by 神田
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
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//ｺﾏﾝﾄﾞﾎﾞﾀﾝ動作処理
function asjkensakuimg1(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";}
}
function asjkensakuimg2(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi.gif";}
}
function asjTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function asjTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}

-->
</script>
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr><td NOWRAP valign=center>
		<!--コマンドボタン-->
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
				<tr>
					<!--検索ボタン(使用可)-->
					<td nowrap align="center">
						<a href="#" target="_self" onMouseOver="asjkensakuimg1()" onMouseOut="asjkensakuimg2()">
						<img src="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
							onclick="parent.fraKensaku.document.frmSearch.submit();" border="0" width="90" height="18">
						</a>
					</td>
				</tr>				
				<tr>
				    <!--閉じるボタン(使用可)-->
					<td NOWRAP ALIGN="center">
						<a href="#" target="_self" onMouseOver="asjTojiruimg1()" onMouseOut="asjTojiruimg2()">
						<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" 
							onclick="frmTojiru.submit();" border="0" WIDTH="90" HEIGHT="18">
						</a>
					</td>
				</tr>
			</table>
		</td></tr>
		<!--閉じる-->
		<form action="Javascript:window.close();" method="POST" name="frmTojiru" target="_parent" onsubmit="return false">
		</form>
	</table>
</body>
</html>

