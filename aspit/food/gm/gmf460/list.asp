<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 仕入先営業所設定マスタの検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/04/25 Ver 001 版数を001とする  by 林田
'*              : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
</head>

<%
Dim agintKigyoCd		'企業コード
Dim agintShiireCd		'仕入先コード
	
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'企業コードのセット
	agintKigyoCd = Request("hidKigyoCd")
	'仕入先コードのセット
	agintShiireCd = Session("wk_ComCD")
	
	select case Request("hidPhase")
	case 0
		'明細表示
		call asListHTML
	case 1
		'確認画面
		call asKakuninHTML
	case 2
		'確認から戻ってきた画面
		call asReturnHTML
	case 3
		'更新後の画面
		call asKoushinHTML
	end select
%>

	<script Language="JavaScript">
	<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

	//検索画面初期時のコマンド画面、明細画面の変更処理
	function CommandRedraw()
	{
		parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
	}
	//検索実行後のコマンド画面の変更処理(検索データ有り)
	function CommandRedrawOK()
	{
		parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	}
	//検索実行後のコマンド画面の変更処理(検索データ無し)
	function CommandRedrawNone()
	{
		parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
	}
	//更新ボタン使用不可解除
	function CommandKoushin()
	{
	    parent.fraCommand.imgKoushin.removeAttribute("disabled");
	    parent.fraCommand.imgKoushin.src = "../images/koushin.gif";
	}

//-->
</script>
<%
End sub
%>

<%
Sub asListHTML()
'************************************************************************
'*  関数名		: asListHTML() 
'*  版数			: 001
'*  機能概要		: 一覧表示時のHTML文作成
'*  引数			: 無し
'*  戻り値		: 無し
'*  備考			:
'*  更新履歴		: 2001/01/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIndx		'ｲﾝﾃﾞｯｸｽ
	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr = "SELECT 店舗CD, 店舗名称," & _
		   "(SELECT 営業所CD FROM M_仕入先営業所設定 " & _
		   "WHERE M_仕入先営業所設定.企業CD=M_店舗.企業CD AND " & _
		   "M_仕入先営業所設定.店舗CD=M_店舗.店舗CD AND " & _
		   "M_仕入先営業所設定.仕入先CD = " & agintShiireCd & ") AS 営業所CD, " & _
		   "(SELECT 営業所略称 FROM M_仕入先営業所 " & _
		   "WHERE M_仕入先営業所.営業所CD= " & _
		   "(SELECT 営業所CD FROM M_仕入先営業所設定 " & _
		   "WHERE M_仕入先営業所設定.企業CD=M_店舗.企業CD AND " & _
		   "M_仕入先営業所設定.店舗CD=M_店舗.店舗CD AND " & _
		   "M_仕入先営業所設定.仕入先CD = " & agintShiireCd & ") " & _
		   "AND M_仕入先営業所.仕入先CD = " & agintShiireCd & ") AS 営業所名称 " & _
		   "FROM M_店舗 WHERE 企業CD=" & agintKigyoCd
	objRS.Open xStr,objConn

	if objRS.EOF then
		'M_店舗にデータがない場合の処理
		%>
		<body onload="CommandRedrawNone();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>店舗マスタに必要なデータが存在しません</strong></font>
		<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd") %>">	
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'HTML作成
		%>
		<body onload="CommandRedrawOK();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		
		<form action="list.asp" target="fraList" method="post" name="frmSend" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="<%= Request("hidPhase") %>">
		<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd") %>">
		<table WIDTH="660px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr align="center">
		    <td width="75px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		    <td width="225px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font></td>
	<!--	    <td width="75px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td> -->
		    <td width="360px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名</font></td>
		 <%
		 
		 apintIndx=0
		 Do
		 %>
		  <tr height ="20px">
		    <td noWrap width="75px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
		    <A href="javascript:document.frmSyusei.hidTenpoCd.value=frmSend.hidTenpoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidTenpoNm.value=frmSend.hidTenpoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoCd.value=frmSend.hidEigyoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoNm.value=frmSend.hidEigyoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidIndx.value='<% = apintIndx %>';
		     document.frmSyusei.hidKigyoCd.value='<% = Request("hidKigyoCd") %>';
		     frmSyusei.submit();"><% = objRS("店舗CD") %></A>
		    <input type="hidden" name="hidTenpoCd<% = apintIndx %>" value="<% = objRS("店舗CD") %>"></td>
		    <td noWrap width="225px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
		    <A href="javascript:document.frmSyusei.hidTenpoCd.value=frmSend.hidTenpoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidTenpoNm.value=frmSend.hidTenpoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoCd.value=frmSend.hidEigyoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoNm.value=frmSend.hidEigyoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidIndx.value='<% = apintIndx %>';
		     document.frmSyusei.hidKigyoCd.value='<% = Request("hidKigyoCd") %>';
		     frmSyusei.submit();"><% = cfSetSpace(objRS("店舗名称")) %></a>
		    <input type="hidden" name="hidTenpoNm<% = apintIndx %>" value="<% = objRS("店舗名称") %>"></td> 
		    </td>
		<!--    <td noWrap width="75px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
		    <div id="divEigyoCd<% = apintIndx %>"><% = cfSetSpace(objRS("営業所CD")) %></div>
		    <input type="hidden" name="hidEigyoCd<% = apintIndx %>" value="<% = objRS("営業所CD") %>"></td> -->
		    <td noWrap width="360px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
		    <div id="divEigyoNm<% = apintIndx %>" style="white-space: pre">&nbsp;<%= cfSetSpace(objRS("営業所名称")) %></div>
		    <input type="hidden" name="hidEigyoNm<% = apintIndx %>" value="<% = objRS("営業所名称") %>">
		    <input type="hidden" name="hidEigyoCd<% = apintIndx %>" value="<% = objRS("営業所CD") %>"></td> 
		    </tr>  
		  <%
			objRS.MoveNext 
			apintIndx=apintIndx+1
		  Loop until objRS.EOF
		  %>  
		<input type="hidden" name="hidMax" value="<% = apintIndx-1 %>">
		</table>
		</form>
		
		<form action="koushin.asp" target="fraMeisai" method="post" name="frmSyusei" >
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidTenpoNm">
		<input type="hidden" name="hidEigyoCd">
		<input type="hidden" name="hidEigyoNm">
		<input type="hidden" name="hidIndx">
		<input type="hidden" name="hidKigyoCd">
		</form>
		</body>
		</html>

		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asKakuninHTML()
'************************************************************************
'*  関数名		: asKakuninHTML() 
'*  機能概要		: 確認画面のHTML文作成
'*  引数			: 無し
'*  戻り値		: 無し
'*  備考			:
'*  更新履歴		: 2001/01/24 Ver 001 版数を001とする  by 山村
'*  　　　　		: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apintIndx		'ｲﾝﾃﾞｯｸｽ
Dim apintMax		'データ件数

	'データベース接続
	call cfConnectDatabase
	
	apintMax=clng(Request("hidMax"))		'表示件数
	
	xStr = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & agintKigyoCd
	
	objRS.Open xStr,objConn
%>	
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
<%
	
	if objRS.EOF then
		'データがすでに削除さている時の処理
		%>
		<body onload="CommandKoushin();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red" size="4"><strong>企業CD「<% = agintKigyoCd %>」は、他のユーザにより<br>
		データが削除されてます</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
	'HTML作成
		%>
		<body onload="CommandRedrawOK();frmSend.btnKakunin.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		
		<form action="list.asp" target="fraList" method="post" name="frmSend" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd") %>">
		<input type="hidden" name="hidPhase" value="<%= Request("hidPhase") %>">
		<input type="hidden" name="hidMax" value="<%= apintMax %>">
		<table WIDTH="662px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

		<table WIDTH="662px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr align="center">
		    <td width="73px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業コード</font></td>
		    <td align="right" width="77px" height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%= Request("hidKigyoCd") %></td>
		    <td width="75px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名</font></td>
		    <td align="left" width="435px" height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=objRS("企業略称")%></td>
		  </tr></table><br>
		<font color="red">以下の内容を更新しますか？
		<table WIDTH="660px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr align="center">
		    <td width="75px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		    <td width="225px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font></td>
		    <td width="75px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td>
		    <td width="285px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名</font></td>
		   </tr>
		 <%
		 
		 apintIndx=0
		 Do until apintIndx > apintMax
		 %>
		  <tr height ="20px">
		    <td noWrap width="75px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">&nbsp;<%= Request("hidTenpoCd" & apintIndx) %>
		    <input type="hidden" name="hidTenpoCd<% = apintIndx %>" value="<%= Request("hidTenpoCd" & apintIndx) %>"></td>
		    <td noWrap width="225px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= Request("hidTenpoNm" & apintIndx) %>
		    <input type="hidden" name="hidTenpoNm<% = apintIndx %>" value="<%= Request("hidTenpoNm" & apintIndx) %>"></td> 
		    </td>
		    <td noWrap width="75px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= Request("hidEigyoCd" & apintIndx) %>
		    <input type="hidden" name="hidEigyoCd<% = apintIndx %>" value="<%= Request("hidEigyoCd" & apintIndx) %>"></td>
		    <td noWrap width="285px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= Request("hidEigyoNm" & apintIndx) %>
		    <input type="hidden" name="hidEigyoNm<% = apintIndx %>" value="<%= Request("hidEigyoNm" & apintIndx) %>"></td> 
		    </tr>  
		  <%
			apintIndx=apintIndx+1
		  Loop 
		  %>  
		</table>
			<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmSend.hidPhase.value=3;frmSend.submit();CommandRedraw();" id="button1" name="btnKakunin">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn" onclick="frmSend.hidPhase.value=2;frmSend.submit();">
		</form>

		
		</body>
		</html>

		<%
	end if
	'データベース接続解除
	call cfCloseDatabase

End sub
%>

<%
Sub asReturnHTML()
'************************************************************************
'*  関数名		: asReturnHTML() 
'*  版数			: 001
'*  機能概要		: 確認画面から戻ってきた画面のHTML文作成
'*  引数			: 無し
'*  戻り値		: 無し
'*  備考			:
'*  更新履歴		: 2001/01/24 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIndx		'ｲﾝﾃﾞｯｸｽ
Dim apintMax		'データ件数

	apintMax=clng(Request("hidMax"))		'表示件数	
%>	
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
<%
	
	'HTML作成
		%>
		<body onload="CommandRedrawOK();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		
		<form action="list.asp" target="fraList" method="post" name="frmSend" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd") %>">
		<input type="hidden" name="hidPhase" value="<%= Request("hidPhase") %>">
		<table WIDTH="660px"  ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr align="center" height="20px">
		    <td width="75px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		    <td width="225px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font></td>
	<!--	    <td width="75px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td> -->
		    <td width="360px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名</font></td>
		   </tr>
		 <%
		 
		 apintIndx=0
		 Do until apintIndx > apintMax
		 %>
		  <tr height ="20px">
		    <td noWrap width="75px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
		    <A href="javascript:document.frmSyusei.hidTenpoCd.value=frmSend.hidTenpoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidTenpoNm.value=frmSend.hidTenpoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoCd.value=frmSend.hidEigyoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoNm.value=frmSend.hidEigyoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidIndx.value='<% = apintIndx %>';
		     document.frmSyusei.hidKigyoCd.value='<% = Request("hidKigyoCd") %>';
		     frmSyusei.submit();"><% = Request("hidTenpoCd" & apintIndx) %></A>
		    <input type="hidden" name="hidTenpoCd<% = apintIndx %>" value="<% = Request("hidTenpoCd" & apintIndx) %>"></td>
		    <td noWrap width="225px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
		    <A href="javascript:document.frmSyusei.hidTenpoCd.value=frmSend.hidTenpoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidTenpoNm.value=frmSend.hidTenpoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoCd.value=frmSend.hidEigyoCd<% = apintIndx %>.value;
		     document.frmSyusei.hidEigyoNm.value=frmSend.hidEigyoNm<% = apintIndx %>.value;
		     document.frmSyusei.hidIndx.value='<% = apintIndx %>';
		     document.frmSyusei.hidKigyoCd.value='<% = Request("hidKigyoCd") %>';
		     frmSyusei.submit();"><% = cfSetSpace(Request("hidTenpoNm" & apintIndx)) %></a>
		    <input type="hidden" name="hidTenpoNm<% = apintIndx %>" value="<% = Request("hidTenpoNm" & apintIndx) %>"></td> 
		    </td>
		    
		<!--    <td noWrap width="75px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
		    <div id="divEigyoCd<% = apintIndx %>">&nbsp;<% = Request("hidEigyoCd" & apintIndx) %></div>
		    <input type="hidden" name="hidEigyoCd<% = apintIndx %>" value="<% = Request("hidEigyoCd" & apintIndx) %>"></td> -->
		    <td noWrap width="360px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
		    <div id="divEigyoNm<% = apintIndx %>">&nbsp;<%= Request("hidEigyoNm" & apintIndx) %></div>
		    <input type="hidden" name="hidEigyoNm<% = apintIndx %>" value="<% = Request("hidEigyoNm" & apintIndx) %>">
		    <input type="hidden" name="hidEigyoCd<% = apintIndx %>" value="<% = Request("hidEigyoCd" & apintIndx) %>"></td> 
		    </tr>  
		  <%
			apintIndx=apintIndx+1
		  Loop 
		  %>  
		<input type="hidden" name="hidMax" value="<%= apintMax %>">

		</table>
		</form>
		<form action="koushin.asp" target="fraMeisai" method="post" name="frmSyusei" onsubmit="return false">
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidTenpoNm">
		<input type="hidden" name="hidEigyoCd">
		<input type="hidden" name="hidEigyoNm">
		<input type="hidden" name="hidIndx">
		<input type="hidden" name="hidKigyoCd">
		</form>
		
		</body>
		</html>

		<%
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2001/04/20 Ver 002 更新後、ﾛｸﾞをはくように変更  by 林田
'************************************************************************
Dim xTemp			
Dim apintKigyoCd	'企業CD
Dim apintIndx		'ｲﾝﾃﾞｯｸｽ
Dim apintShiireCd	'仕入先コード
Dim apintMax		'データ件数
Dim apintEigyoCd	'営業所CD
Dim apintTenpoCd	'店舗CD
Dim apintUserId		'ﾕｰｻﾞｰID
Dim aplngRecCnt		'更新件数
dim apintError		'ｴﾗｰﾌﾗｸﾞ	by yamamura 2001/06/13

	on error resume next

	apintKigyoCd=Request("hidKigyoCd")		'企業コード
	apintMax=clng(Request("hidMax"))		'表示件数
	apintShiireCd=Session("wk_ComCD")		'仕入先CDセット
	apintUserId=Session("LogonID")			'ﾕｰｻﾞｰID
	
	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & apintKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データベース接続
	call cfConnectDatabase
	
	'対象データの削除
	objConn.BeginTrans
	xStr ="DELETE FROM M_仕入先営業所設定 WHERE 企業CD=" & apintKigyoCd & " AND 仕入先CD=" & apintShiireCd

	'************* 変更 -S- Hayashida **************
	objConn.execute xStr,aplngRecCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			apintError=err.number
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		End If

	'************* 変更 -E- Hayashida **************

	'データの更新
	apintIndx=0
	Do until apintIndx>apintMax
		apintTenpoCd=Request("hidTenpoCd" & apintIndx)
		if Request("hidEigyoCd" & apintIndx)<>"" then
			apintEigyoCd=Request("hidEigyoCd" & apintIndx)
			xStr= "INSERT INTO M_仕入先営業所設定 (企業CD,仕入先CD,店舗CD,営業所CD,ﾕｰｻﾞID,更新日付) " & _
				  "VALUES(" & apintKigyoCd & "," & apintShiireCd & "," & apintTenpoCd & _
			      "," & apintEigyoCd & ",'" & apintUserId & "','" & cfSetDatetime & "')"

		'************* 変更 -S- Hayashida **************
			aplngRecCnt = 0
			objConn.execute xStr,aplngRecCnt

			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				apintError=err.number
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			End If

		'************* 変更 -E- Hayashida **************

		end if
		apintIndx=apintIndx+1
	loop
%>	
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
<%
		
	if apintError=0 then
		'エラー無し
		objConn.CommitTrans
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>更新が終了しました</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'エラー有り
		objConn.RollbackTrans
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red"><strong>更新に失敗しました<br></strong></font>
		</center>
		</td></tr></table>
		<%
	end if
	call cfCloseDatabase

End sub
%>