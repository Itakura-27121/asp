<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : comment_command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../../images/koushin_on.gif";}
}
	
function imgKoushin2(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../../images/koushin.gif";}
}

function afTojiruimg1()
{
	document.tojiruimg.src="../../images/tojiru_on.gif";
}
function afTojiruimg2()
{
	document.tojiruimg.src="../../images/tojiru.gif";
}
function afKoushinDisableControl(xFlg)
{
	if(xFlg == false){
		document.imgKoushin.disabled=false;
		document.imgKoushin.src="../../images/koushin.gif";
	}else{
		document.imgKoushin.disabled=true;
		document.imgKoushin.src="../../images/koushin_disable.gif";
	}
}
//プログラム終了確認
function afAskHattyuCommentEnd(){
	var meisaiGyo
	var index
	var changeFlg
	
	changeFlg = 0;
	
	if (parent.fraMeisai != undefined){
		if (parent.fraMeisai.frmMeisai != undefined){		
			if (parent.fraMeisai.frmMeisai.hidMeisaiGyosu != undefined){
	
				meisaiGyo = parent.fraMeisai.frmMeisai.hidMeisaiGyosu.value
	
				for (index = 0; index < meisaiGyo; index++) {
					
					if(parent.fraMeisai.frmMeisai.elements["hidChangeFlg" + index].value == 1){
						changeFlg = 1;
						break;
					}
				}
				if (changeFlg == 1){
					if (confirm("今回編集内容が破棄されますが、よろしいですか？")==false){
						return false;
					}
				}
			}
		}
	}
	
	return true;
}
//-->
</script>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">
<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="comment_command.asp#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../../images/koushin.gif" name="imgKoushin" alt="更新" onclick="if (parent.fraMeisai.ChkKoushin(0)){parent.fraMeisai.frmMeisai.hidPhase.value=9;parent.fraMeisai.frmMeisai.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--閉じるボタン(使用可)-->
		<tr>
			<td NOWRAP align="center">
				<a href="comment_command.asp#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
				<img SRC="../../images/tojiru.gif" name="tojiruimg" alt="閉じる" onclick="if(afAskHattyuCommentEnd()){parent.close();}" border="0" WIDTH="90" HEIGHT="18">
				</a>
			</td>
		</tr>
	</table>
	</td>
	</tr>
	</table>

</body>
</html>
