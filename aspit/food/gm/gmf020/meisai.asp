<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/01/10 Ver 001 ?A???d001?A??E?e  by ?c??
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

Const NAME_MAXLENGTH = "50"		'???I?I?t?B?[???h?T?C?Y

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%

	'メイン
	call asMain
	
sub asMain()

	Dim apintPhase			'フェイズ
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
'	call cfConnectDatabase
	
	'フェイズ設定
	apintPhase = Request("hidPhase")
	
	select Case apintPhase
	Case 0
	'明細表示
		call asMeisaiHTML
	Case 1
	'更新キャンセル時表示
		call asCancelKoushinHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時表示
		call asCancelTourokuHTML	
	Case 4
	'複写登録
		call asCopyTourokuHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//更新データチェック
function afChkKakunin()
{
	//組織上位名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtSoshikiJyouiNm","組織上位名称" %>
	//組織上位名称文字数チェック
	<% csChkLength "document.frmKakunin.txtSoshikiJyouiNm",20 %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//組織上位CDブランクチェック
	<% csIsBlank "document.frmKakunin.txtSoshikiJyouiCd","組織上位コード" %>
	//組織上位CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.txtSoshikiJyouiCd" %>
	//組織上位CD数値チェック
	<% csIsCode "document.frmKakunin.txtSoshikiJyouiCd" %>
	//組織上位名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtSoshikiJyouiNm","組織上位名称" %>
	//組織上位名称文字数チェック
	<% csChkLength "document.frmKakunin.txtSoshikiJyouiNm",20 %>
	return true;
}
//-->
</script>
</head>
<%
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apstrEnable
	'HTML作成
	call asHTML_HEADDER
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="select 組織上位CD,組織上位名称 from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJyouiCd")
	
	objRS.Open xStr,objConn
	
	call asHTML_HEADDER
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red" size="4"><strong>組織上位コード「<% = Request("hidSoshikiJyouiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'HTML作成
		%>
		<body onload="frmKakunin.txtSoshikiJyouiNm.focus();">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table width="345px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("組織上位CD") %></label>
				<input type="hidden" name="txtSoshikiJyouiCd" value="<% = objRS("組織上位CD") %>"></td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
		    <td nowrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtSoshikiJyouiNm" value="<% = objRS("組織上位名称") %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
		</table>
		<p>
		<table align="center" border="0" cellspacing="0" cellpadding="2" width="340px">
		  <td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
				if (afChkKakunin()){frmKakunin.submit();}" id="btnKoushin"></td>
		  <td align="center">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
		  <td align="center">
			<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmMeisai.submit();" id="button2" name="btnCopyAdd"></td>
		</table>
		</form>
	<!--複写登録-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="4">
		<input type="hidden" name="hidSoshikiJyouiCd" value="<% = objRS("組織上位CD") %>">  
	</form>		
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	Dim apintRecCont	'更新レコード件数
	
on error resume next

	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & Session("WK_ComCD")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="select 組織上位CD,組織上位名称,ユーザID,更新日付 from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJyouiCd")
	
	objRS.Open xStr,objConn,3,3
	
	call asHTML_HEADDER
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red" size="4"><strong>組織上位コード「<% = Request("hidSoshikiJyouiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'データ更新
'		objRS("組織上位名称") = Request("hidSoshikiJyouiNm")
'		objRS("ユーザID") = Session("LogonID") 
'		objRS("更新日付") = cfSetDatetime() 
'		objRS.Update 

		xStr = "UPDATE M_組織上位 SET "
		xStr = xStr & "組織上位名称 = '" & Request("hidSoshikiJyouiNm") & "',"
		xStr = xStr & "ユーザID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJyouiCd")

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if

	end if
	
	call cfCloseDatabase
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	'HTML作成
	call asHTML_HEADDER
	
	%>
	<body onload="frmKakunin.txtSoshikiJyouiCd.focus();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="345px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
	    <td nowrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSoshikiJyouiCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
	    <td nowrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSoshikiJyouiNm" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td nowrap align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
			if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	Dim apintRecCont	'更新レコード件数

on error resume next

	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & Session("WK_ComCD")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'SQL文作成
	xStr ="select 組織上位CD,組織上位名称 from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJyouiCd")
	
	objRS.Open xStr,objConn,3,3
	call asHTML_HEADDER
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red" size="4"><strong>組織上位コード「<% = Request("hidSoshikiJyouiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'データ削除
'		objRS.Delete

		'SQL文作成
		xStr ="delete from M_組織上位"
		xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJyouiCd")

		'データ削除
		objConn.execute xStr,apintRecCont
			
		if err<>0 then
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(5)
		end if

	end if
	
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	Dim apintRecCont	'更新レコード件数
on error resume next

	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & Session("WK_ComCD")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 組織上位CD from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJyouiCd")
	
	objRS.Open xStr,objConn
	call asHTML_HEADDER
		
	if objRS.EOF = false then
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red" size="4"><strong>組織上位コード「<% = Request("hidSoshikiJyouiCd") %>」は登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="txtSoshikiJyouiCd" value="<% = Request("hidSoshikiJyouiCd") %>">
		<input type="hidden" name="txtSoshikiJyouiNm" value="<% = Request("hidSoshikiJyouiNm") %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
		
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	
'	xStr ="select 企業CD,組織上位CD,組織上位名称,ユーザID,更新日付 from M_組織上位"
	
'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = Session("WK_ComCD")
'	objRS("組織上位CD") = Request("hidSoshikiJyouiCd")
'	objRS("組織上位名称") = Request("hidSoshikiJyouiNm")
'	objRS("ユーザID") = Session("LogonID") 
'	objRS("更新日付") = cfSetDateTime() 
'	objRS.Update

	xStr = "INSERT INTO M_組織上位 ("
	xStr = xStr & "企業CD,組織上位CD,組織上位名称,ユーザID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("WK_ComCD") & "," 
	xStr = xStr & Request("hidSoshikiJyouiCd") & ","
	xStr = xStr & "'" & Request("hidSoshikiJyouiNm") & "',"
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if

	call cfCloseDatabase
	
End sub
%>

<%
Sub asCopyTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asCopyTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 複写登録表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrTemp		'検索結果格納変数
	
	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & Session("WK_ComCD")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="select 組織上位CD,組織上位名称 from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJyouiCd")
	
	objRS.Open xStr,objConn,3,3
	
	call asHTML_HEADDER
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red" size="4"><strong>組織上位コード「<% = Request("hidSoshikiJyouiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'HTML作成
		%>
		<body onload="frmKakunin.txtSoshikiJyouiCd.focus();">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%"><tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table width="345px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtSoshikiJyouiCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4" value="<% = objRS("組織上位CD") %>">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
		    <td nowrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtSoshikiJyouiNm" value="<% = objRS("組織上位名称") %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
		</table>
		<p>
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		  <td nowrap align="center">
			<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
				if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
		  <td nowrap align="center">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
		</table>
		</form>
		</td></tr></table>
		</body>
		</html>
	<%
	end if
	
	call cfCloseDatabase
End sub
%>

<%
Sub asCancelKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asCancelKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	'HTML作成
Dim apstrEnable

	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

	'HTML作成
	call asHTML_HEADDER
	
	%>
	<body onload="frmKakunin.txtSoshikiJyouiNm.focus();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="345px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSoshikiJyouiCd") %></label>
			<input type="hidden" name="txtSoshikiJyouiCd" value="<% = Request("hidSoshikiJyouiCd") %>">
		</td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
	    <td nowrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSoshikiJyouiNm" value="<% = Request("hidSoshikiJyouiNm") %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td>
		<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
			if (afChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
	  <td>
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
	  <td>
		<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmMeisai.submit();" id="button2" name="btnCopyAdd"></td>
	</table>
	</form>
	<!--複写登録-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="4">
		<input type="hidden" name="hidSoshikiJyouiCd" value="<% = Request("hidSoshikiJyouiCd") %>">  
	</form>		
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asCancelTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asCancelTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	call asHTML_HEADDER
	'HTML作成
	%>
	<body onload="frmKakunin.txtSoshikiJyouiCd.focus();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="345px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
	    <td nowrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSoshikiJyouiCd" style="text-align:right" value="<% = Request("hidSoshikiJyouiCd") %>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
	    <td nowrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSoshikiJyouiNm" value="<% = Request("hidSoshikiJyouiNm") %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td nowrap align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
			if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td nowrap align="center">
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
