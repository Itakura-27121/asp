<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2000/12/15 Ver 001 ?A???d001?A??E?e  by ???{
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

Const NAME_MAXLENGTH = "20"		'???I?I?t?B?[???h?T?C?Y

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
	Dim agstrJouiData()		'検索結果データ
	Dim aglngTotalData		'検索データ総数
	Dim agintResultFlg		'検索結果


	'メイン
	call Main
	
sub Main()

	Dim apintPhase			'ﾌｪｰｽﾞ

	'セッションチェック
	if not cfSessionChk then exit sub
	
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
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrEnable
	Dim apstrJouiNm		'組織上位名称
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
<%
	'M_組織上位M存在チェック
	xStr ="select 組織上位名称 From M_組織上位"
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  

	if cfGetSearchData(xStr,apstrJouiNm,true) <> SQL_SUCCESS then
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>組織上位コード「<% = Request("hidSoshikiJouiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
		exit sub
	end if	

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="select 組織上位CD,組織下位CD, 組織下位名称 From M_組織下位"
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  
	xStr = xStr & " and 組織下位CD = " & Request("hidSoshikiKaiCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>組織下位コード「<% = Request("hidSoshikiKaiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'HTML作成
		%>
		<body OnLoad="frmKakunin.txtSoshikiKaiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table WIDTH="345px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
		    <td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("組織上位CD") %></label>
		    <input type="hidden" name="hidSoshikiJouiCd" value="<% = objRS("組織上位CD") %>"></td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
		    <td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrJouiNm %></label>
		    <input type="hidden" name="hidSoshikiJouiNm" value="<% = apstrJouiNm %>"></td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位コード</font></td>
		    <td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("組織下位CD") %></label>
		    <input type="hidden" name="hidSoshikiKaiCd" value="<% = objRS("組織下位CD") %>"></td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
		    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiNm" value="<% = objRS("組織下位名称") %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
		  <td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
					 	if (afChkKakunin()){frmKakunin.submit();}" id="btnKoushin"></td>
		  <td align="center">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
		  <td align="center">
			<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="btnDelete" <% = apstrEnable %>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmMeisai.submit();" id="button2" name="btnCopyAdd"></td>
		</table>
		</form>
	<!--複写登録-->
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="4">
			<input type="hidden" name="hidSoshikiJouiCd" value="<% = objRS("組織上位CD") %>">  
			<input type="hidden" name="hidSoshikiKaiCd" value="<% = objRS("組織下位CD") %>">  
		</form>		

		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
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
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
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
	'M_組織上位存在チェック
	xStr ="select 組織上位CD From M_組織上位 "
	xStr = xStr & "where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = "  & Request("hidSoshikiJouiCd")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
<%

	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select 組織下位名称,ﾕｰｻﾞID,更新日付 From M_組織下位"
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  & " and 組織下位CD = " & Request("hidSoshikiKaiCd")

	objRS.Open xStr,objConn,3,3
		
	if objRS.EOF then
		'データがすでに削除さている時の処理
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red" size="4"><strong>組織下位コード「<% = Request("hidSoshikiKaiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'データ更新
'		objRS("組織下位名称") = Request("hidSoshikiKaiNm")
'		objRS("ﾕｰｻﾞID") = Session("LogonID")
'		objRS("更新日付") = cfSetDatetime() 
'		objRS.Update 
		'HTML作成
		xStr = "UPDATE M_組織下位 SET "
		xStr = xStr & "組織下位名称 = '" & Request("hidSoshikiKaiNm") & "',"
		xStr = xStr & "ユーザID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  & " and 組織下位CD = " & Request("hidSoshikiKaiCd")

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
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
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
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
<%
'HTML作成

	'M_組織上位検索
	'SQL文
	xStr = "select 組織上位CD,組織上位名称 From M_組織上位 where 企業CD = " & Session("WK_ComCD") 
	xStr = xStr & " order by 組織上位CD"

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrJouiData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		call asNullHTML_JouiM
		exit sub
	case SQL_NG
	'Dbエラー時処理
		'検索データ総数設定
		call asErrorHTML_JouiM
		exit sub
	end select
%>
	<body OnLoad="frmKakunin.selJouiCdList.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
	<td NOWRAP align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table WIDTH="345px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
<%
		'検索データ総数設定
		call asEditHTML_Meisai_JouiM("")
%>
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位コード</font></td>
	    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
	    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiNm" maxlength="20" style="HEIGHT: 22px; WIDTH: 200px">
	    <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
	  <td NOWRAP align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
				 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td NOWRAP align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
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
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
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
	'M_組織上位存在チェック
	xStr ="select 組織上位CD From M_組織上位 "
	xStr = xStr & "where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = "  & Request("hidSoshikiJouiCd")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
<%

	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select 組織下位CD,組織下位名称 From M_組織下位"
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  & " and 組織下位CD = " & Request("hidSoshikiKaiCd")

	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red" size="4"><strong>組織下位コード「<% = Request("hidSoshikiKaiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'データ削除
'		objRS.Delete

		'SQL文作成
		xStr ="delete from M_組織下位"
		xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  & " and 組織下位CD = " & Request("hidSoshikiKaiCd")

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
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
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
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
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
	'M_組織上位存在チェック
	xStr ="select 組織上位CD From M_組織上位 "
	xStr = xStr & "where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
<%

	'データベース接続
	call cfConnectDatabase

	'データ重複チェック
	xStr ="select 組織下位CD From M_組織下位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  & " and 組織下位CD = " & Request("hidSoshikiKaiCd")

	objRS.Open xStr,objConn

	if objRS.EOF=false then
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red" size="4"><strong>組織下位コード「<% = Request("hidSoshikiKaiCd") %>」は登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidSoshikiJouiCd" value="<% = Request("selJouiCdList") %>">
		<input type="hidden" name="hidSoshikiKaiCd" value="<% = Request("hidSoshikiKaiCd") %>">
		<input type="hidden" name="hidSoshikiKaiNm" value="<% = Request("hidSoshikiKaiNm") %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
		objRS.Close
		Set objRS = Nothing
		objConn.Close
		Set objConn = Nothing
		exit sub
	end if
	
	objRS.Close
	
'	xStr ="select 企業CD,組織上位CD,組織下位CD,組織下位名称,ﾕｰｻﾞID,更新日付 From M_組織下位"

'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = Session("WK_ComCD")
'	objRS("組織上位CD") = Request("hidSoshikiJouiCd")
'	objRS("組織下位CD") = Request("hidSoshikiKaiCd")
'	objRS("組織下位名称") = Request("hidSoshikiKaiNm")
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS("更新日付") = cfSetDateTime() 
'	objRS.Update

	xStr = "INSERT INTO M_組織下位 ("
	xStr = xStr & "企業CD,組織上位CD,組織下位CD,組織下位名称,ユーザID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("WK_ComCD") & "," 
	xStr = xStr & Request("hidSoshikiJouiCd") & ","
	xStr = xStr & Request("hidSoshikiKaiCd") & ","
	xStr = xStr & "'" & Request("hidSoshikiKaiNm") & "',"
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


	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
	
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
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngJouiCd		'組織上位コード
	Dim apstrJouiNm 	'組織上位名称
	Dim aplngKaiCd		'組織下位コード
	Dim apstrKaiNm		'組織下位名称
	
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
<%

	'M_組織上位M存在チェック
	xStr ="select 組織上位名称 From M_組織上位"
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  
	
	if cfGetSearchData(xStr,apstrJouiNm,true) <> SQL_SUCCESS then
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>組織上位コード「<% = Request("hidSoshikiJouiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
		exit sub
	end if	

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="select 組織上位CD,組織下位CD,組織下位名称 From M_組織下位"
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  & " and 組織下位CD = " & Request("hidSoshikiKaiCd")

	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red" size="4"><strong>組織下位コード「<% = Request("hidSoshikiKaiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		aplngJouiCd = objRS("組織上位CD")
		aplngKaiCd = objRS("組織下位CD")
		apstrKaiNm = objRS("組織下位名称")

		objRS.Close
		Set objRS = Nothing
		objConn.Close
		Set objConn = Nothing

		'組織上位検索
		'SQL文
		xStr = "select 組織上位CD,組織上位名称 From M_組織上位 where 企業CD = " & Session("WK_ComCD") 
		xStr = xStr & " order by 組織上位CD"

		erase agstrJouiData
			
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrJouiData,True)
			
		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			'検索データ総数設定
			call asNullHTML_JouiM
		case SQL_NG
		'Dbエラー時処理
			'検索データ総数設定
			call asErrorHTML_JouiM
		end select

		%>
		<body OnLoad="frmKakunin.selJouiCdList.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table WIDTH="345px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
		<%
			'HTML文作成
			'検索データ総数設定
			call asEditHTML_Meisai_JouiM(aplngJouiCd)
		%>
		  <tr>
		    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位コード</font></td>
		    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4" value="<% = aplngKaiCd %>"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
		    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiNm" maxlength="20" style="HEIGHT: 22px; WIDTH: 200px" value="<% = apstrKaiNm %>">
		    <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
		  <td NOWRAP align="center">
			<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
					 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
		  <td NOWRAP align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
		</table>
		</form>
		</td></tr></table>
		</body>
		</html>
		<%
		end if
	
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
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************
dim apstrEnable
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

	'HTML作成
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
	<body OnLoad="frmKakunin.txtSoshikiKaiNm.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
	<td NOWRAP align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table WIDTH="345px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSoshikiJouiCd") %></label>
	    <input type="hidden" name="hidSoshikiJouiCd" value="<% = Request("hidSoshikiJouiCd") %>"></td></tr>

	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSoshikiJouiNm") %></label>
	    <input type="hidden" name="hidSoshikiJouiNm" value="<% = Request("hidSoshikiJouiNm") %>"></td></tr>

	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位コード</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSoshikiKaiCd") %></label>
	    <input type="hidden" name="hidSoshikiKaiCd" value="<% = Request("hidSoshikiKaiCd") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
	    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiNm" maxlength="20" value="<% = Request("hidSoshikiKaiNm") %>" style="HEIGHT: 22px; WIDTH: 200px"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
	  <td>
		<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
				 if (afChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
	  <td>
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
	  <td>
		<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="btnDelete" <% = apstrEnable %>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmMeisai.submit();" id="button2" name="btnCopyAdd"></td>
	</table>
	</form>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="4">
			<input type="hidden" name="hidSoshikiJouiCd" value="<% = Request("hidSoshikiJouiCd") %>">  
			<input type="hidden" name="hidSoshikiKaiCd" value="<% = Request("hidSoshikiKaiCd") %>">  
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
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************

'HTML作成
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

	</head>
<%

	'組織上位検索
	'SQL文
	xStr = "select 組織上位CD,組織上位名称 From M_組織上位 where 企業CD = " & Session("WK_ComCD") 
	xStr = xStr & " order by 組織上位CD"

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrJouiData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		call asNullHTML_JouiM
	case SQL_NG
	'Dbエラー時処理
		'検索データ総数設定
		call asErrorHTML_JouiM
	end select

	%>
	<body OnLoad="frmKakunin.selJouiCdList.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
	<td NOWRAP align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table WIDTH="345px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
<%
		'検索データ総数設定
		call asEditHTML_Meisai_JouiM(Request("hidSoshikiJouiCd"))
%>
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位コード</font></td>
	    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiCd" style="text-align:right" value="<% = Request("hidSoshikiKaiCd") %>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
	    <td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtSoshikiKaiNm" maxlength="20" value="<% = Request("hidSoshikiKaiNm") %>" style="HEIGHT: 22px; WIDTH: 200px"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
	  <td NOWRAP align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
				 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td NOWRAP align="center">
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
Sub asEditHTML_Meisai_JouiM(aplngJouiCd)
'************************************************************************
'*  関数名　　: Sub asEditHTML_Meisai_JouiM() 
'*  版数　　　: 001
'*  機能概要　: 組織上位CD表示HTML文作成
'*  引数　　　: aplngJouiCd (IN) 複写登録時、デフォルト表示する組織上位コード
'*  　　　　　: xSelectedIdx (OUT) デフォルト表示する組織上位コードのListIndex
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	Dim aplngIdx	'ループカウンタ
	
	'検索結果データ表示
	%>
	
	<p>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<%
	aplngIdx = 0
	%>
	<td noWrap width="245px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select size="1" id="JouiCdList" name="selJouiCdList" style="HEIGHT: 22px; WIDTH: 200px">
	<%
	'デフォルト表示の指定が有るとき
	if aplngJouiCd <> "" then
		Do until aplngIdx > ubound(agstrJouiData,2) 
			if clng(aplngJouiCd) = clng(agstrJouiData(0,aplngIdx)) then
				%>
				<option value="<% = agstrJouiData(0,aplngIdx) %>" selected><% = agstrJouiData(1,aplngIdx) %></option>
				<%
			else
				%>
				<option value="<% = agstrJouiData(0,aplngIdx) %>"><% = agstrJouiData(1,aplngIdx) %></option>
				<%
			end if
			aplngIdx = aplngIdx + 1
		loop
	else
		Do until aplngIdx > ubound(agstrJouiData,2) 
			%>
			<option value="<% = agstrJouiData(0,aplngIdx) %>"><% = agstrJouiData(1,aplngIdx) %></option>
			<%
			aplngIdx = aplngIdx + 1
		loop	
	end if	
	%>
		</select>
	</td>
	<%
end sub
%>

<%
Sub asNullHTML_JouiM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_JouiM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function JouiM_NONE_HTML()
	{
		parent.location.href="jouimdata_none.asp?xMsg=組織上位マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="JouiM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_JouiM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_JouiM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function JouiM_ERROR_HTML()
	{
		parent.location.href="jouimdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="JouiM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
%>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//更新データチェック
function afChkKakunin()
{
	//組織下位名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtSoshikiKaiNm","組織下位名称" %>
	//組織下位名称文字数チェック
	<% csChkLength "document.frmKakunin.txtSoshikiKaiNm",NAME_MAXLENGTH %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//組織下位CDブランクチェック
	<% csIsBlank "document.frmKakunin.txtSoshikiKaiCd","組織下位コード" %>
	//組織下位CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.txtSoshikiKaiCd" %>
	//組織下位CD数値チェック
	<% csIsCode "document.frmKakunin.txtSoshikiKaiCd" %>
	//組織下位名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtSoshikiKaiNm","組織下位名称" %>
	//組織下位名称文字数チェック
	<% csChkLength "document.frmKakunin.txtSoshikiKaiNm",NAME_MAXLENGTH %>
	return true;
}
-->
</script>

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
