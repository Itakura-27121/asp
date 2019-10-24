<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : command_koguchi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/15 Ver 001 版数を001とする  by 高木
'*                : 2011/06/18 Ver 002 レスポンス改善＆発注入数追加   by 土井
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function shinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function shinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
}
function tojiruimg1()
{
document.tojiruimg.src="../images/tojiru_on.gif";
}
function tojiruimg2()
{
document.tojiruimg.src="../images/tojiru.gif";
}
//Rev 11.6.18 add 親ｳｨﾝﾄﾞｳ存在確認有無
function win_closed(winVar) {
      var ua = navigator.userAgent
      if (!!winVar)
          if ((ua.indexOf('Gecko')!=-1 || ua.indexOf('MSIE 4')!=-1)
               && ua.indexOf('Win')!=-1) 
               return winVar.closed
          else return typeof winVar.document != 'object'
      else return true
}

-->
</script>
</head>
<body>
	<table  height="100%" width="100%">
	<tr><td valign=middle ALIGN="center">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" >
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="shinkiimg1()" onMouseOut="shinkiimg2()">
			<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="shinki.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--閉じるボタン(使用可)-->
			<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="tojiruimg1()" onMouseOut="tojiruimg2()">
			<img SRC="../images/tojiru.gif" name="tojiruimg" alt="閉じる" border="0" WIDTH="90" HEIGHT="18"
				onclick="if(win_closed(parent.window.opener)){top.window.close();}
						else{parent.window.opener.parent.fraKensaku.document.frmKensaku1.submit();
						 parent.window.opener.parent.fraCommand.location.href='command.asp';
						 parent.window.opener.parent.fraMeisai.location.href='../null.asp';
						 top.window.close();}"></a></td>
		</tr>
	</table>
	</td>
	</tr>
	<!--新規登録-->
	<form action="meisai_koguchi.asp" method="POST" name="shinki" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="2">
	</form>
	</table>
</body>
</html>
