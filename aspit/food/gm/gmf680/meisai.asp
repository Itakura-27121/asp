<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

Const NAME_MAXLENGTH = "20"	'名称の最大桁数

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%

	Dim agintIndx 			'カウンタ
	Dim agstrKamokuData()	'検索結果データ
	Dim agintTotalData		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
	Dim aglngRecCnt			'更新件数

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintKamokuCd		'科目CD
	Dim agintHojyoKamokuCd	'補助科目CD
	Dim agstrKamokuNm		'科目名称
	Dim agstrHojyoKamokuNm	'補助科目名称
'--Del Hayashida 2002/04/01 -S-
'	Dim agstrNyuuryokuKbn	'入力区分
'--Del Hayashida 2002/04/01 -E-
	
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintKamokuCd = Request("hidKamokuCd")				'科目CD
	agintHojyoKamokuCd = Request("hidHojyoKamokuCd")	'補助科目CD
	agstrKamokuNm = Request("hidKamokuNm")				'科目名称
	agstrHojyoKamokuNm = Request("hidHojyoKamokuNm")	'補助科目名称
'--Del Hayashida 2002/04/01 -S-
'	agstrNyuuryokuKbn = Request("hidNyuuryokuKbn") 		'入力区分
'	if agstrNyuuryokuKbn = "" then
'	    agstrNyuuryokuKbn = "0"
'	end if
'--Del Hayashida 2002/04/01 -E-
	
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

Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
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
		//補助科目名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidHojyoKamokuNm","補助科目名称" %>
		//補助科目名称文字数チェック
		<% csChkLength "document.frmKakunin.hidHojyoKamokuNm",NAME_MAXLENGTH %>
		return true;
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//補助科目CDブランクチェック
		<% csIsBlank "document.frmKakunin.txtHojyoKamokuCd","補助科目コード" %>
		//補助科目CDを全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtHojyoKamokuCd" %>
		//補助科目CD数値チェック
		<% csIsCode "document.frmKakunin.txtHojyoKamokuCd" %>
		if (ChkKakunin()==false){return false}
		return true;
	}
	//-->
	</script>
<%
end Sub

Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim xTemp

on error resume next

	'M_科目存在チェック
	xStr ="SELECT 科目CD FROM M_科目"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 経費区分 = 1"
	xStr = xStr & " AND 集計区分 = 0"
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(8)
		exit sub
	end if
		
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
'--Del Hayashida 2002/04/01 -S-
'	xStr = "SELECT M_科目.科目CD, M_科目.科目名称, M_補助科目.補助科目CD"
'	xStr = xStr & ", M_補助科目.補助科目名称,M_補助科目.入力区分"
'	xStr = xStr & " FROM M_補助科目,M_科目 "
'	xStr = xStr & " WHERE M_補助科目.科目CD = M_科目.科目CD AND M_補助科目.企業CD = M_科目.企業CD " 
'	xStr = xStr & " AND M_補助科目.企業CD = " & aglngKigyoCd
'	xStr = xStr & " AND M_補助科目.科目CD = " & Request("hidKamokuCd")
'	xStr = xStr & " AND M_補助科目.補助科目CD = " & Request("hidHojyoKamokuCd")
'--Del Hayashida 2002/04/01 -E-

	xStr = "SELECT M_科目.科目CD, M_科目.科目名称, M_補助科目.補助科目CD"
	xStr = xStr & ", M_補助科目.補助科目名称"
	xStr = xStr & " FROM M_補助科目,M_科目 "
	xStr = xStr & " WHERE M_補助科目.科目CD = M_科目.科目CD AND M_補助科目.企業CD = M_科目.企業CD " 
	xStr = xStr & " AND M_補助科目.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND M_補助科目.科目CD = " & Request("hidKamokuCd")
	xStr = xStr & " AND M_補助科目.補助科目CD = " & Request("hidHojyoKamokuCd")

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(1)
		else
			agstrKamokuNm = objRS("科目名称")
			agintKamokuCd = objRS("科目CD") 
			agintHojyoKamokuCd = objRS("補助科目CD")
			agstrHojyoKamokuNm = objRS("補助科目名称")
'--Del Hayashida 2002/04/01 -S-
'			agstrNyuuryokuKbn = objRS("入力区分")
'--Del Hayashida 2002/04/01 -E-
			call asMeisaiHTML
		end if
	end if
	

	'データベース接続解除
	call cfCloseDatabase
end sub

Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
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
	<body onLoad="frmKakunin.hidHojyoKamokuNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintKamokuCd %></label>
						<input type="hidden" name="hidKamokuCd" value="<% = agintKamokuCd %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrKamokuNm %></label>
						<input type="hidden" name="hidKamokuNm" value="<% = agstrKamokuNm %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintHojyoKamokuCd %></label>
						<input type="hidden" name="hidHojyoKamokuCd" value="<% = agintHojyoKamokuCd %>"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					    <input name="hidHojyoKamokuNm" value="<% = agstrHojyoKamokuNm %>" style="HEIGHT: 22px; WIDTH: 160px">
					    <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
<!--Del Hayashida 2002/04/01 -S-
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入力区分</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="hidNyuuryokuKbn" style="WIDTH:60px">-->

<%
'	if agstrNyuuryokuKbn = "0" then
%>							
<!--
							<option value="0" selected>店舗</option>
							<option value="1">本部</option>-->
<%
'	else
%>							
<!--							<option value="0">店舗</option>
							<option value="1" selected>本部</option>-->
<%
'	end if
%>							
<!--						</select></td></tr>
Del Hayashida 2002/04/01 -E- -->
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

Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 新規登録/複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
'HTML作成

	'M_科目検索
	'SQL文
	xStr = "SELECT 科目CD,科目名称 FROM M_科目"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 経費区分 = 1"
	xStr = xStr & " AND 集計区分 = 0"
	xStr = xStr & " ORDER BY 科目CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintTotalData,agstrKamokuData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(8)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	call asHTML_HEADDER

%>
	<body OnLoad="frmKakunin.selKamokuCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">科目名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selKamokuCd" style="WIDTH:160px">
<%
					call csMakeList(agstrKamokuData,0,1,agintKamokuCd,false,agintTotalData)
%>
						</select>
						<input type="hidden" name="hidKamokuNm" value="<%= agstrKamokuNM %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目コード</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtHojyoKamokuCd" style="text-align:right" value="<%=agintHojyoKamokuCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidHojyoKamokuNm" style="HEIGHT: 22px; WIDTH: 160px" value="<%=agstrHojyoKamokuNm%>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
<!--Del Hayashida 2002/04/01 -S-
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入力区分</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="hidNyuuryokuKbn" style="WIDTH:60px">
<%
'	if agstrNyuuryokuKbn = "0" then
%>							
							<option value="0" selected>店舗</option>
							<option value="1">本部</option>
<%
'	else
%>							
							<option value="0">店舗</option>
							<option value="1" selected>本部</option>
<%
'	end if
%>							
						</select></td></tr>    
Del Hayashida 2002/04/01 -E- -->
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;frmKakunin.hidKamokuNm.value=frmKakunin.selKamokuCd[frmKakunin.selKamokuCd.selectedIndex].text;if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
					    <input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>
	<%
End sub

Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(7)
		exit sub
	end if
	'M_科目存在チェック
	xStr ="SELECT 科目CD FROM M_科目 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 経費区分 = 1"
	xStr = xStr & " AND 集計区分 = 0"
	xStr = xStr & " AND 科目CD = "  & agintKamokuCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(8)
		exit sub
	end if

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT 補助科目CD FROM M_補助科目"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 科目CD = " & agintKamokuCd  & " AND 補助科目CD = " & agintHojyoKamokuCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(1)	
		else
			'データ更新
'--Del Hayashida 2002/04/01 -S-
'			xStr ="UPDATE M_補助科目 SET" & _ 
'			      " 補助科目名称='" & agstrHojyoKamokuNm & "'" & _
'			      ",入力区分=" & agstrNyuuryokuKbn & _
'			      ",更新日付='" & cfSetdatetime() & "'" & _
'			      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
' 				  " WHERE 企業CD=" & aglngKigyoCd & _
' 				  " AND 科目CD=" & agintKamokuCd & _
'				  " AND 補助科目CD=" & agintHojyoKamokuCd
'--Del Hayashida 2002/04/01 -E-

			xStr ="UPDATE M_補助科目 SET" & _ 
			      " 補助科目名称='" & agstrHojyoKamokuNm & "'" & _
 			      ",更新日付='" & cfSetdatetime() & "'" & _
 			      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
 				  " WHERE 企業CD=" & aglngKigyoCd & _
 				  " AND 科目CD=" & agintKamokuCd & _
				  " AND 補助科目CD=" & agintHojyoKamokuCd
				  		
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
		end if
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub

Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 002
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="DELETE FROM M_補助科目 WHERE 企業CD = " & aglngKigyoCd & " AND 科目CD = " & agintKamokuCd & " AND 補助科目CD = " & agintHojyoKamokuCd

	'データ削除
	objConn.execute xStr,aglngRecCnt
	
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(3)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
	End If
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub

Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(7)
		exit sub
	end if
	'M_科目存在チェック
	xStr ="SELECT 科目CD FROM M_科目 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 経費区分 = 1"
	xStr = xStr & " AND 集計区分 = 0"
	xStr = xStr & " AND 科目CD = "  & agintKamokuCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(8)
		exit sub
	end if

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'データ重複チェック
	xStr ="SELECT 補助科目CD FROM M_補助科目" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 科目CD = " & agintKamokuCd  & " AND 補助科目CD = " & agintHojyoKamokuCd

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
	
	'データ登録
'--Del Hayashida 2002/04/01 -S-
'	xStr ="INSERT INTO M_補助科目 (" & _
'	      " 企業CD" & _
'	      ",科目CD" & _
'	      ",補助科目CD" & _
'	      ",補助科目名称" & _
'	      ",入力区分" & _
'	      ",更新日付" & _
'	      ",ﾕｰｻﾞID" & _
'		  ") VALUES (" & _
'		  "" & aglngKigyoCd & _
'		  "," & agintKamokuCd & _
'		  "," & agintHojyoKamokuCd & _
'		  ",'" & agstrHojyoKamokuNm & "'" & _
'		  "," & agstrNyuuryokuKbn & _
'		  ",'" & cfSetdatetime() & "'" & _
'		  ",'" & Session("LogonID") & "')"
'--Del Hayashida 2002/04/01 -E-

	xStr ="INSERT INTO M_補助科目 (" & _
	      " 企業CD" & _
	      ",科目CD" & _
	      ",補助科目CD" & _
	      ",補助科目名称" & _
	      ",更新日付" & _
	      ",ﾕｰｻﾞID" & _
		  ") VALUES (" & _
		  "" & aglngKigyoCd & _
		  "," & agintKamokuCd & _
		  "," & agintHojyoKamokuCd & _
		  ",'" & agstrHojyoKamokuNm & "'" & _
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

	'データベース接続解除
	call cfCloseDatabase
	
End sub

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "補助科目コード「" & agintHojyoKamokuCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "科目マスタが登録されていません"
	case 6
		apstrMsg = "補助科目コード「" & agintHojyoKamokuCd & "」は登録済みです"
	case 7
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザによりデータが削除されています"
	case 8
		apstrMsg = "科目コード「" & agintKamokuCd & "」は、他のユーザによりデータが削除されています"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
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
					<input type="hidden" name="hidHojyoKamokuCd" value="<% = agintHojyoKamokuCd %>">
					<input type="hidden" name="hidKamokuCd" value="<% = agintKamokuCd %>">
					<input type="hidden" name="hidHojyoKamokuNm" value="<% = agstrHojyoKamokuNm %>">
<!--					<input type="hidden" name="hidNyuuryokuKbn" value="<% = agstrNyuuryokuKbn %>">-->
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

