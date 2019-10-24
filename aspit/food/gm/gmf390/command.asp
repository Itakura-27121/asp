<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 大谷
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
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function returnimg1()
{
document.imgReturn.src="../images/tojiru_on.gif";
}
function returnimg2()
{
document.imgReturn.src="../images/tojiru.gif";
}


//検索開始
function KensakuKaishi()
{
	parent.fraList.document.frmSearch.submit();
	
	parent.fraCommand.document.frmSend.hidGyoshaCd.value = parent.fraList.document.frmSearch.hidGyoshaCd.value;
	parent.fraCommand.document.frmSend.hidKigyoCd.value = parent.fraList.document.frmSearch.hidKigyoCd.value;

	frmSend.submit();
	
}
-->
</script>

</head>
<body>
	<TABLE ALIGN="center" BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="100%">
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--閉じるボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="returnimg1()" onMouseOut="returnimg2()">
			<img SRC="../images/tojiru.gif" name="imgReturn" alt="閉じる"  
			onclick="top.window.close();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</TD></TR>
	</TABLE>

<!--入力部へ-->
<form action="nyuryoku.asp" method="POST" name="frmSend" target="fraUpdate">
	<input type="hidden" name="hidGyoshaCd">		<!--業者CD-->
	<input type="hidden" name="hidKigyoCd">			<!--企業CD-->
	<input type="hidden" name="hidIndex" value=0>	<!--インデックス-->
	<input type="hidden" name="hidUpdPhase0" value=0><!--フェイズ-->
	<input type="hidden" name="hidRecCnt" value=-1>	<!--表示件数-->
</form>


</body>
</html>

