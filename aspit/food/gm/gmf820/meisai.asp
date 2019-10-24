<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: I_区分の明細登録画面を作成
'*  備考　　　　　:
'*  ?X?V???d?@?@?@: 2002/01/09 Ver 001 版数を001とする  by 宮城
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
	Dim agstrSyubetuData()	'検索結果データ
	Dim agintTotalData		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
	Dim aglngRecCnt			'更新件数

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintSyubetuCd		'種別
	Dim agintCd		'CD
	Dim agstrSyubetuNm		'種別名称
	Dim agstrNm		'名称
	
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintSyubetuCd = Request("hidSyubetuCd")	'種別
	agintCd = Request("hidCd")	'CD
	agstrSyubetuNm = Request("hidSyubetuNm")	'種別名称
	agstrNm = Request("hidNm")	'名称
	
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
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 宮城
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
		//名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidNm","名称" %>
		//名称文字数チェック
		<% csChkLength "document.frmKakunin.hidNm",NAME_MAXLENGTH %>
		return true;
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//CDブランクチェック
		<% csIsBlank "document.frmKakunin.txtCd","コード" %>
		//CDを全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtCd" %>
		//CD数値チェック
		<% csIsCode "document.frmKakunin.txtCd" %>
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
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
dim xTemp

on error resume next

	'存在チェック
	xStr ="SELECT 種別 FROM I_区分 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		'Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		call asDisplayMsg(1)
		exit sub
	end if
		
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT 種別,CD,名称"
	xStr = xStr & " FROM I_区分 "
	xStr = xStr & " WHERE " 
	xStr = xStr & " 企業CD = " & aglngKigyoCd & " AND 種別 = " & Request("hidSyubetuCd")  & " AND CD = " & Request("hidCd")

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(1)
		else
			agintSyubetuCd = objRS("種別") 
			agintCd = objRS("CD")
			agstrNm = objRS("名称")
			
			select case agintSyubetuCd
			case 0
				agstrSyubetuNm = "記念日"
			end select
			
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 宮城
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
	<body onLoad="frmKakunin.hidNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">種別</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintSyubetuCd %></label>
						<input type="hidden" name="hidSyubetuCd" value="<% = agintSyubetuCd %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">種別名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrSyubetuNm %></label>
						<input type="hidden" name="hidSyubetuNm" value="<% = agstrSyubetuNm %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintCd %></label>
						<input type="hidden" name="hidCd" value="<% = agintCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					   <input name="hidNm" value="<% = agstrNm %>" style="HEIGHT: 22px; WIDTH: 160px">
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apTemp
'HTML作成

	redim preserve agstrSyubetuData(1,0)
	agintTotalData = 1
	
	agstrSyubetuData(0,0) = 0
	agstrSyubetuData(1,0) = "記念日"
		
	call asHTML_HEADDER

%>
	<body OnLoad="frmKakunin.selSyubetuCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">種別名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selSyubetuCd" style="WIDTH:160px">
<%
					call csMakeList(agstrSyubetuData,0,1,agintSyubetuCd,false,agintTotalData)
%>
						</select>
						<input type="hidden" name="hidSyubetuNm" value="<%= agstrSyubetuNM %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtCd" style="text-align:right" value="<%=agintCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidNm" style="HEIGHT: 22px; WIDTH: 160px" value="<%=agstrNm%>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;frmKakunin.hidSyubetuNm.value=frmKakunin.selSyubetuCd[frmKakunin.selSyubetuCd.selectedIndex].text;if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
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
'*  機能概要　: データ更新時
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
	dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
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
	xStr ="SELECT 名称 FROM I_区分 "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 種別 = " & agintSyubetuCd  & " AND CD = " & agintCd
	
	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(1)	
		else

			'データ更新
			xStr ="UPDATE I_区分 SET" & _ 
			      " 名称='" & agstrNm & "'" & _
 				  " WHERE 企業CD=" & aglngKigyoCd & _
 				  " AND 種別=" & agintSyubetuCd & _
				  " AND CD=" & agintCd
				  		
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
'*  機能概要　: データ削除時
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 宮城
'************************************************************************

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="DELETE FROM I_区分 WHERE 企業CD = " & aglngKigyoCd & " AND 種別 = " & agintSyubetuCd & " AND CD = " & agintCd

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
'*  機能概要　: データ登録時
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
	dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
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
	xStr ="SELECT CD FROM I_区分 " 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 種別 = " & agintSyubetuCd  & " AND CD = " & agintCd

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
		xStr ="INSERT INTO I_区分 (" & _
		      " 企業CD" & _
		      ",種別" & _
		      ",CD" & _
		      ",名称" & _
			   ") VALUES (" & _
			   "" & aglngKigyoCd & _
			   "," & agintSyubetuCd & _
			   "," & agintCd & _
			   ",'" & agstrNm & "')"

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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "コード「" & agintCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 6
		apstrMsg = "コード「" & agintCd & "」は登録済みです"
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
					<input type="hidden" name="hidCd" value="<% = agintCd %>">
					<input type="hidden" name="hidSyubetuCd" value="<% = agintSyubetuCd %>">
					<input type="hidden" name="hidNm" value="<% = agstrNm %>">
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

