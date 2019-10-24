<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/01/10 Ver 001 ?A???d001?A??E?e  by ?R?o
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

	Dim agintIndx 			'カウンタ
	Dim agstrDaibunruiData()	'検索結果データ
	Dim agintTotalData		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
	Dim aglngRecCnt			'更新件数

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintDaibunruiCd		'大分類CD
	Dim agintTyuBunruiCd		'中分類CD
	Dim agstrDaibunruiNm		'大分類名称
	Dim agstrTyuBunruiNm		'中分類名称
	
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintDaibunruiCd = Request("hidDaibunruiCd")	'大分類CD
	agintTyuBunruiCd = Request("hidTyuBunruiCd")	'中分類CD
	agstrDaibunruiNm = Request("hidDaibunruiNm")	'大分類名称
	agstrTyuBunruiNm = Request("hidTyuBunruiNm")	'中分類名称
	
	'フェイズ設定
	apintPhase = Request("hidPhase")

	select Case apintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		call asShinkiHTML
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
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 山本
'************************************************************************

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>

	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	//更新データチェック
	function ChkKakunin()
	{
		//中分類名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidTyuBunruiNm","中分類名称" %>
		//中分類名称文字数チェック
		<% csChkLength "document.frmKakunin.hidTyuBunruiNm",NAME_MAXLENGTH %>
		return true;
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//中分類CDブランクチェック
		<% csIsBlank "document.frmKakunin.txtTyuBunruiCd","中分類コード" %>
		//中分類CDを全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtTyuBunruiCd" %>
		//中分類CD数値チェック
		<% csIsCode "document.frmKakunin.txtTyuBunruiCd" %>
		if (ChkKakunin()==false){return false}
		return true;
	}
	//-->
	</script>
<%
end Sub
%>

<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 山本
'************************************************************************
dim xTemp

on error resume next

	'M_大分類存在チェック
	xStr ="SELECT 大分類CD FROM M_大分類 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
		
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT M_大分類.大分類CD, M_大分類.大分類名称, M_中分類.中分類CD, M_中分類.中分類名称"
	xStr = xStr & " FROM M_中分類,M_大分類 "
	xStr = xStr & " WHERE M_中分類.大分類CD = M_大分類.大分類CD AND M_中分類.企業CD = M_大分類.企業CD " 
	xStr = xStr & " AND M_中分類.企業CD = " & aglngKigyoCd & " AND M_中分類.大分類CD = " & Request("hidDaibunruiCd")  & " AND M_中分類.中分類CD = " & Request("hidTyuBunruiCd")

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(1)
		else
			agstrDaibunruiNm = objRS("大分類名称")
			agintDaibunruiCd = objRS("大分類CD") 
			agintTyuBunruiCd = objRS("中分類CD")
			agstrTyuBunruiNm = objRS("中分類名称")
	
			call asMeisaiHTML
		end if
	end if
	

	'データベース接続解除
	call cfCloseDatabase
end sub
%>
	
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'*　　　　　　: 2001/02/28 Ver 002 複写登録ﾎﾞﾀﾝ追加 by 山本
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

	'HTML作成
	call asHTML_HEADDER
	%>
	<body onLoad="frmKakunin.hidTyuBunruiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintDaibunruiCd %></label>
						<input type="hidden" name="hidDaibunruiCd" value="<% = agintDaibunruiCd %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrDaibunruiNm %></label>
						<input type="hidden" name="hidDaibunruiNm" value="<% = agstrDaibunruiNm %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintTyuBunruiCd %></label>
						<input type="hidden" name="hidTyuBunruiCd" value="<% = agintTyuBunruiCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					   <input name="hidTyuBunruiNm" value="<% = agstrTyuBunruiNm %>" style="HEIGHT: 22px; WIDTH: 160px">
					   <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
				<tr>
					<td align="center">
						<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
					<td align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td>
					<td align="center">
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 新規登録/複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
'HTML作成

	'M_大分類検索
	'SQL文
	xStr = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " ORDER BY 大分類CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintTotalData,agstrDaibunruiData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(5)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	call asHTML_HEADDER

%>
	<body OnLoad="frmKakunin.selDaibunruiCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">大分類名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selDaibunruiCd" style="WIDTH:160px">
<%
					call csMakeList(agstrDaibunruiData,0,1,agintDaibunruiCd,false,agintTotalData)
%>
						</select>
						<input type="hidden" name="hidDaibunruiNm" value="<%= agstrDaibunruiNM %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類コード</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtTyuBunruiCd" style="text-align:right" value="<%=agintTyuBunruiCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTyuBunruiNm" style="HEIGHT: 22px; WIDTH: 160px" value="<%=agstrTyuBunruiNm%>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;frmKakunin.hidDaibunruiNm.value=frmKakunin.selDaibunruiCd[frmKakunin.selDaibunruiCd.selectedIndex].text;if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
					    <input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td></tr>
				</table>
			</form></td></tr>
		</table>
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'************************************************************************
	dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_大分類存在チェック
	xStr ="SELECT 大分類CD FROM M_大分類 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 大分類CD = "  & agintDaibunruiCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT 中分類名称,ﾕｰｻﾞID,更新日付 FROM M_中分類"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 大分類CD = " & agintDaibunruiCd  & " AND 中分類CD = " & agintTyuBunruiCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(1)	
		else
'************* 変更 -S- Hayashida **************
			'objRS("中分類名称") = agstrTyuBunruiNm
			'objRS("ﾕｰｻﾞID") = Session("LogonID")
			'objRS("更新日付") = cfSetDatetime() 
			'objRS.Update 

			'データ更新
			xStr ="UPDATE M_中分類 SET" & _ 
			      " 中分類名称='" & agstrTyuBunruiNm & "'" & _
 			      ",更新日付='" & cfSetdatetime() & "'" & _
 			      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
 				  " WHERE 企業CD=" & aglngKigyoCd & _
 				  " AND 大分類CD=" & agintDaibunruiCd & _
				  " AND 中分類CD=" & agintTyuBunruiCd
				  		
			objConn.execute xStr,aglngRecCnt

			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(4)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(94)
			End If

'************* 変更 -E- Hayashida **************
		end if
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 002
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'************************************************************************

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="DELETE FROM M_中分類 WHERE 企業CD = " & aglngKigyoCd & " AND 大分類CD = " & agintDaibunruiCd & " AND 中分類CD = " & agintTyuBunruiCd

	'データ削除
	objConn.execute xStr,aglngRecCnt
	
'************* 変更 -S- Hayashida **************

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(3)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
	End If

'************* 変更 -E- Hayashida **************
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_大分類存在チェック
	xStr ="SELECT 大分類CD FROM M_大分類 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 大分類CD = "  & agintDaibunruiCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'データ重複チェック
	xStr ="SELECT 中分類CD FROM M_中分類" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 大分類CD = " & agintDaibunruiCd  & " AND 中分類CD = " & agintTyuBunruiCd

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(6)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	objRS.Close
	
'************* 変更 -S- Hayashida **************
'	xStr ="SELECT 企業CD,大分類CD,中分類CD,中分類名称,ﾕｰｻﾞID,更新日付 FROM M_中分類"

'	objRS.Open xStr,objConn,3,3
	
'	if err<>0 then
'		call asDisplayMsg(9)
'	else	
		'データ登録
'		objRS.AddNew 
'		objRS("企業CD") = aglngKigyoCd
'		objRS("大分類CD") = agintDaibunruiCd
'		objRS("中分類CD") = agintTyuBunruiCd
'		objRS("中分類名称") = agstrTyuBunruiNm
'		objRS("ﾕｰｻﾞID") = Session("LogonID")
'		objRS("更新日付") = cfSetDatetime() 
'		objRS.Update
'		call asDisplayMsg(4)
'	end if

		'データ登録
		xStr ="INSERT INTO M_中分類 (" & _
		      " 企業CD" & _
		      ",大分類CD" & _
		      ",中分類CD" & _
		      ",中分類名称" & _
		      ",更新日付" & _
		      ",ﾕｰｻﾞID" & _
			   ") VALUES (" & _
			   "" & aglngKigyoCd & _
			   "," & agintDaibunruiCd & _
			   "," & agintTyuBunruiCd & _
			   ",'" & agstrTyuBunruiNm & "'" & _
			   ",'" & cfSetdatetime() & "'" & _
			   ",'" & Session("LogonID") & "')"

		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(2)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
		End If

'************* 変更 -E- Hayashida **************

	'データベース接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山本
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "中分類コード「" & agintTyuBunruiCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "大分類マスタが登録されていません"
	case 6
		apstrMsg = "中分類コード「" & agintTyuBunruiCd & "」は登録済みです"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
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
<%
	if apintMsgCd=6 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidTyuBunruiCd" value="<% = agintTyuBunruiCd %>">
					<input type="hidden" name="hidDaibunruiCd" value="<% = agintDaibunruiCd %>">
					<input type="hidden" name="hidTyuBunruiNm" value="<% = agstrTyuBunruiNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

