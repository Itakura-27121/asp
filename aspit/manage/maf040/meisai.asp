<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->

<%
	Dim aglngObjectCnt			'オブジェクトデータ数
	Dim aglngRecNum				'先頭データナンバー
	Dim agstrObjectKbnNm_top	'現ページ先頭オブジェクト区分・名(複合キーなのでコンカチ)
	Dim agstrObjectKbnNm_bottom	'現ページ最終オブジェクト区分・名(複合キーなのでコンカチ)
	Dim agstrProgramKbn			'プログラム区分
	Dim agstrProgramId			'プログラムID
	Dim aglngUserCd				'ユーザID
	Dim agstrObjectKbn			'オブジェクト区分：絞込み画面の選択値
	Dim agstrObjectNm			'オブジェクト名　：絞込み画面の入力値
	Dim agstrObjectSentaku		'選択　　　　　　：絞込み画面の選択値
	
	'メイン
	call asMain
	
Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub
	agstrObjectKbn = Request("hidObjectKbn")
	agstrObjectNm = Request("hidObjectNm")
	agstrObjectSentaku = Request("hidObjectSentaku")
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</head>
	<%
	apstrPhase = Request("hidPhase")			'フェイズ設定
	agstrProgramKbn = Request("hidProgramKbn")	'プログラム区分
	agstrProgramId = Request("hidProgramId")	'プログラムID
	aglngUserCd = Session("LogonID")			'ユーザID
	
	SELECT Case apstrPhase
	Case 0
	'オブジェクト表示
		call asMeisaiHTML
	Case 1
	'更新終了
		call asKoushinEndHTML
	Case 2
	'更新して次のページを表示
		call asKoushinMeisaiHTML
	End SELECT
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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apstrObjectTbl()
Dim apstrResult

	'SQL文作成
	select case agstrObjectSentaku
	case 0,1
		xStr ="SELECT ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名,ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
		if agstrObjectSentaku = 1 then
			'「選択」が選ばれている場合
			xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 IN "
		else
			'「未選択」が選ばれている場合
			xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 NOT IN "
		end if
		xStr = xStr & "(SELECT ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄﾌﾟﾛｸﾞﾗﾑﾘﾝｸ "
		xStr = xStr & " WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
		xStr = xStr & " AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "') "

		if Isnull(agstrObjectKbn)=false AND agstrObjectKbn <> "" then
			xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
			if Isnull(agstrObjectNm)=false AND agstrObjectNm <> "" then
				xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 LIKE '%" & agstrObjectNm & "%' "
			end if
		else
			if Isnull(agstrObjectNm)=false AND agstrObjectNm <> "" then
				xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 LIKE '%" & agstrObjectNm & "%' "
			end if
		end if
	case 9
		'「全て」が選ばれている場合
		xStr ="SELECT ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名,ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
		if Isnull(agstrObjectKbn)=false AND agstrObjectKbn <> "" then
			xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
			if Isnull(agstrObjectNm)=false AND agstrObjectNm <> "" then
				xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 LIKE '%" & agstrObjectNm & "%' "
			end if
		else
			if Isnull(agstrObjectNm)=false AND agstrObjectNm <> "" then
				xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ名 LIKE '%" & agstrObjectNm & "%' "
			end if
		end if
	end select
	xStr = xStr & "ORDER BY ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名" 

	'オブジェクトデータ取得
	aglngRecNum = Request("hidRecNum")
	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),15,aglngRecNum,aglngObjectCnt,apstrObjectTbl,true)
	
	SELECT case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>オブジェクトマスタにデータが存在しません<br></strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	case SQL_NG
		'エラー
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	case else
		'オブジェクト表示
		call asMeisaiMakeHTML(apstrObjectTbl,apstrResult)
	end SELECT
End sub
%>

<%
Sub asMeisaiMakeHTML(apstrObjectTbl(),apstrResult)
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apstrChkTbl()
Dim apstrTemp			
Dim aplngRcdCnt
Dim apstrProgramNm
Dim i
Dim j
Dim apstrChkFlg

	'プログラム名取得且つプログラムマスタ内データ存在チェック
	xStr = "SELECT ﾌﾟﾛｸﾞﾗﾑ名 FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "'"
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"
	if cfGetSearchData(xStr,apstrProgramNm,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorSELECT.asp?errorCd=2")
		exit sub
	end if
	
	'現ページの先頭オブジェクト区分・名称と最終オブジェクト区分・名称を取得
	agstrObjectKbnNm_top = apstrObjectTbl(0,0)
	agstrObjectKbnNm_bottom = apstrObjectTbl(0,ubound(apstrObjectTbl,2))
	
	'選択済オブジェクト区分・名称取得
	xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名,更新区分 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄﾌﾟﾛｸﾞﾗﾑﾘﾝｸ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "' "
	xStr = xStr & "ORDER BY ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名"

	SELECT case cfMkArraySearchData(xStr,apstrTemp,apstrChkTbl,true)
	case SQL_SUCCESS
		'選択チェック有り
		%>
		<body>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidProgramKbn" value=<% = agstrProgramKbn %>>
		<input type="hidden" name="hidProgramId" value=<% = agstrProgramId %>>
		<input type="hidden" name="hidObjectCnt" value=<% = aglngObjectCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrObjectTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidTop" value="<% = agstrObjectKbnNm_top %>">
		<input type="hidden" name="hidBottom" value="<% = agstrObjectKbnNm_bottom %>">
		<input type="hidden" name="hidObjectKbn" value="<% = agstrObjectKbn %>"> 
		<input type="hidden" name="hidObjectNm" value="<% = agstrObjectNm %>"> 
		<input type="hidden" name="hidObjectSentaku" value="<% = agstrObjectSentaku %>"> 
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%" align="center">
		<tr align="center"><td NOWRAP align="center" valign=top>
		<!-- プログラム名表示 -->
		<table WIDTH="400px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">プログラム区分</font></td>
		<td width="60px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = agstrProgramKbn %></td>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">プログラムID</font></td>
		<td width="120px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = agstrProgramId %></td>
		</tr>
		<tr>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">プログラム名</font></td>
		<td width="290px" colspan=3 bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrProgramNm %></td>
		</tr>
		</table>
		
		<%
		SELECT case apstrResult
		case BUTTON_NONE
			%>
			<input type="hidden" name="hidPageHoukou" value="0">
			<!-- ボタン表示(ボタン全使用不可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<tr>
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<%
		case BUTTON_NEXT
			%>
			<input type="hidden" name="hidPageHoukou" value="1">
			<!-- ボタン表示(前へボタン使用不可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<tr>
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1"></td>
			<%
		case BUTTON_BACK
			%>
			<input type="hidden" name="hidPageHoukou" value="2">
			<!-- ボタン表示(次へボタン使用不可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<%
		case BUTTON_BOTH
			%>
			<input type="hidden" name="hidPageHoukou">
			<!-- ボタン表示(ボタン全使用可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=2;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=2;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=1;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=1;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<%
		end SELECT
		%>
		<tr>
		  <td>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
			onclick="frmKoushin.hidPhase.value=1;frmKoushin.submit();" id="button1" name="button1"></td>
		  <td>
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 85px" id="reset1" name="reset1"></td>
		  <td>
			<input type="button" value="全選択" style="HEIGHT: 25px; WIDTH: 85px" 
			onclick="zensentaku();" id="button2" name="button2"></td>
		  <td>
			<input type="button" value="選択解除" style="HEIGHT: 25px; WIDTH: 85px" 
			onclick="zensentaku_off();" id="button2" name="button2"></td>
		</tr>
		</table>
		<!-- オブジェクトマスタ表示 -->
		<table WIDTH="400px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr align=center>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">オブジェクト区分</font></td>
		<td width="220px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">オブジェクト名</font></td>
		<td width="40px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択</font></td>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">データ更新区分</font></td>
		</tr>
		<%
		for i=0 to ubound(apstrObjectTbl,2)
			%>
			<tr>
			<td width="80px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %> align=right><% = left(apstrObjectTbl(0,i),instr(1,apstrObjectTbl(0,i)," ") - 1) %></td>
			<td width="220px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrObjectTbl(1,i) %></td>
			<td width="40px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
			<%
			'すでにオブジェクト選択マスタに登録されているかをチェック
			apstrChkFlg = false		'チェックフラグ初期化
			for j=0 to ubound(apstrChkTbl,2)
				if apstrObjectTbl(0,i) = apstrChkTbl(0,j) then
				'データ存在(チェックを入れる)
					%>
					<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrObjectTbl(0,i) %>" checked 
					onclick="if (document.frmKoushin.chkSentaku<% = i %>.checked == false)
					{document.frmKoushin.chkKoushin<% = i %>.checked = false;}"></td>
					<td width="80px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
					<%if cstr(apstrChkTbl(1,j)) = "0" then%>
						<INPUT type="checkbox" name=chkKoushin<% = i %> value=1 
						onclick="if (document.frmKoushin.chkSentaku<% = i %>.checked == false)
						{document.frmKoushin.chkSentaku<% = i %>.checked = true;}"></td>
					<%else%>
						<INPUT type="checkbox" name=chkKoushin<% = i %> value=1 checked 
						onclick="if (document.frmKoushin.chkSentaku<% = i %>.checked == false)
						{document.frmKoushin.chkSentaku<% = i %>.checked = true;}"></td>
					<%end if%>
					</tr>
					<%
					apstrChkFlg = true
					exit for
				end if
			next
			if apstrChkFlg = false then
				'データ無し(チェックを入れない)
				%>
				<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrObjectTbl(0,i) %>" 
				onclick="if (document.frmKoushin.chkSentaku<% = i %>.checked == false)
				{document.frmKoushin.chkKoushin<% = i %>.checked = false;}"></td>
				<td width="80px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
				<INPUT type="checkbox" name=chkKoushin<% = i %> value=1 
				onclick="if (document.frmKoushin.chkSentaku<% = i %>.checked == false)
				{document.frmKoushin.chkSentaku<% = i %>.checked = true;}"></td>
				</tr>
				<%
			end if
		next
		%> 
		</table>
		</form>
		</td></tr></table>
		<%
	case SQL_DATA_NONE
		'選択チェック無し
		%>
		<body>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidProgramKbn" value=<% = agstrProgramKbn %>>
		<input type="hidden" name="hidProgramId" value=<% = agstrProgramId %>>
		<input type="hidden" name="hidObjectCnt" value=<% = aglngObjectCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrObjectTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidTop" value="<% = agstrObjectKbnNm_top %>">
		<input type="hidden" name="hidBottom" value="<% = agstrObjectKbnNm_bottom %>">
		<input type="hidden" name="hidObjectKbn" value="<% = agstrObjectKbn %>"> 
		<input type="hidden" name="hidObjectNm" value="<% = agstrObjectNm %>"> 
		<input type="hidden" name="hidObjectSentaku" value="<% = agstrObjectSentaku %>"> 
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center" valign=top>
		<!-- プログラム名表示 -->
		<table WIDTH="400px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %> align=center><font color="white">プログラム区分</font></td>
		<td width="60px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = agstrProgramKbn %></td>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %> align=center><font color="white">プログラムID</font></td>
		<td width="120px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = agstrProgramId %></td>
		</tr>
		<tr>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %> align=center><font color="white">プログラム名</font></td>
		<td width="290px" colspan=3 bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrProgramNm %></td>
		</tr>
		</table>
		
		<%
		SELECT case apstrResult
		case BUTTON_NONE
			%>
			<input type="hidden" name="hidPageHoukou" value="0">
			<!-- ボタン表示(ボタン全使用不可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<tr>
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<%
		case BUTTON_NEXT
			%>
			<input type="hidden" name="hidPageHoukou" value="1">
			<!-- ボタン表示(前へボタン使用不可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<tr>
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1"></td>
			<%
		case BUTTON_BACK
			%>
			<input type="hidden" name="hidPageHoukou" value="2">
			<!-- ボタン表示(次へボタン使用不可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.submit();" id="button1" name="button1" disabled></td>
			<%
		case BUTTON_BOTH
			%>
			<input type="hidden" name="hidPageHoukou">
			<!-- ボタン表示(ボタン全使用可) -->
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
			<td>
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=2;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=2;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=1;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<td>
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=1;
				frmKoushin.submit();" id="button1" name="button1"></td>
			<%
		end SELECT
		%>
		<tr>
		  <td>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 85px" 
			onclick="frmKoushin.hidPhase.value=1;frmKoushin.submit();" id="button1" name="button1"></td>
		  <td>
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 85px" id="reset1" name="reset1"></td>
		  <td>
			<input type="button" value="全選択" style="HEIGHT: 25px; WIDTH: 85px" 
			onclick="zensentaku();" id="button2" name="button2"></td>
		  <td>
			<input type="button" value="選択解除" style="HEIGHT: 25px; WIDTH: 85px" 
			onclick="zensentaku_off();" id="button2" name="button2"></td>
		</tr>
		</table>
		<!-- オブジェクトマスタ表示 -->
		<table WIDTH="400px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr align=center>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">オブジェクト区分</font></td>
		<td width="220px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">オブジェクト名</font></td>
		<td width="40px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択</font></td>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">データ更新区分</font></td>
		</tr>
		<%
		for i=0 to ubound(apstrObjectTbl,2)
			%>
			<tr>
			<td width="80px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %> align=right><% = left(apstrObjectTbl(0,i),instr(1,apstrObjectTbl(0,i)," ") - 1) %></td>
			<td width="220px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrObjectTbl(1,i) %></td>
			<td width="40px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
			<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrObjectTbl(0,i) %>" 
			onclick="if (document.frmKoushin.chkSentaku<% = i %>.checked == false)
			{document.frmKoushin.chkKoushin<% = i %>.checked = false;}"></td>
			<td width="80px" height=18px bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
			<INPUT type="checkbox" name=chkKoushin<% = i %> value=1 
			onclick="if (document.frmKoushin.chkSentaku<% = i %>.checked == false)
			{document.frmKoushin.chkSentaku<% = i %>.checked = true;}"></td>
			</tr>
			<%
		next
		%> 
		</table>
		</form>
		</td></tr></table>
		<%
	case SQL_NG
		'エラー
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		</center>
		</td></tr></table>
		<%
	end SELECT
	%>
	<script Language="JavaScript">
	<!--
	//全選択
	function zensentaku()
	{
	for (i=0; i<<% = ubound(apstrObjectTbl,2) + 1%>; i++) document.frmKoushin.elements["chkSentaku"+i].checked = true;
	}
	//全選択解除
	function zensentaku_off()
	{
	for (i=0; i<<% = ubound(apstrObjectTbl,2) + 1%>; i++) document.frmKoushin.elements["chkSentaku"+i].checked = false;
	for (i=0; i<<% = ubound(apstrObjectTbl,2) + 1%>; i++) document.frmKoushin.elements["chkKoushin"+i].checked = false;
	}
	-->
	</script>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asKoushinEndHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinEndHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新後のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
dim apstrTemp
dim apstrChkNm			'当該明細の選択チェックボックスのname：オブジェクト区分・名称の合成値
dim apstrChkObjectKbn	'選択チェックボックスのVALUE：オブジェクト区分
dim apstrChkObjectNm	'選択チェックボックスのVALUE：オブジェクト名称
dim apstrChkNm2			'当該明細の更新区分チェックボックスのname
dim aplngChkKoushin		'更新区分チェックボックスのVALUE：0または1
dim i
dim aplngRecCnt		'更新件数

	on error resume next
	
	'プログラムマスタ内データ存在チェック
	xStr = "SELECT ﾌﾟﾛｸﾞﾗﾑ名 FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "'"
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorSELECT.asp?errorCd=2")
		exit sub
	end if
	
	if cfConnectDatabase = false then	'DB接続
		exit sub
	end if
	
	objConn.BeginTrans
	
	'オブジェクトプログラム選択マスタのデータ削除
	xStr = "Delete FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄﾌﾟﾛｸﾞﾗﾑﾘﾝｸ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 >= '" & Request("hidTop") & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 <= '" & Request("hidBottom") & "'"

	objConn.execute xStr,aplngRecCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If

	'オブジェクトプログラム選択マスタにデータ登録
	for i=0 to Request("hidDataCnt")
		apstrChkNm = "chkSentaku" & i

		'更新区分チェックボックス値
		apstrChkNm2 = "chkKoushin" & i
		aplngChkKoushin = cint(Request(apstrChkNm2))

		if Request(apstrChkNm) <> "" then
			'オブジェクトマスタのデータ存在確認
			xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
			xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 = '" &  Request(apstrChkNm) & "'"
			if cfGetSearchData(xStr,apstrTemp,false) = SQL_SUCCESS then
				'apstrChkNmにはオブジェクト区分・名称のコンカチ値が格納されているので分割
				apstrChkObjectKbn = left(Request(apstrChkNm),instr(1,Request(apstrChkNm)," ") -1)
				apstrChkObjectNm = mid(Request(apstrChkNm),instr(1,Request(apstrChkNm)," ") + 1)

				'登録
				xStr = "INSERT INTO MANAGE_ｵﾌﾞｼﾞｪｸﾄﾌﾟﾛｸﾞﾗﾑﾘﾝｸ("
				xStr = xStr & "ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名,ﾌﾟﾛｸﾞﾗﾑ区分, "
				xStr = xStr & "ﾌﾟﾛｸﾞﾗﾑID,更新区分,更新日付) VALUES('"
				xStr = xStr & apstrChkObjectKbn & "','" & apstrChkObjectNm & "','"
				xStr = xStr & agstrProgramKbn & "','" & agstrProgramId & "',"
				xStr = xStr & aplngChkKoushin & ",'" & cfSetDatetime & "')"

				aplngRecCnt = 0
				objConn.execute xStr,aplngRecCnt
				If ERR.NUMBER = 0 Then
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Else
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				End If

			end if
		end if
	next
	
	'エラーチェック
	if err=0 then
		'エラー無し
		objConn.CommitTrans
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red" size="4"><strong>更新が終了しました</strong></font></center>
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
		<font color="red" size="4"><strong>更新に失敗しました<br></strong></font>
		</center>
		</td></tr></table>
		<%
	end if
	call cfCloseDatabase
End sub
%>

<%
Sub asKoushinMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新をして次のページのHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
dim apstrTemp
dim apstrChkNm			'当該明細の選択チェックボックスのname：オブジェクト区分・名称の合成値
dim apstrChkObjectKbn	'選択チェックボックスのVALUE：オブジェクト区分
dim apstrChkObjectNm	'選択チェックボックスのVALUE：オブジェクト名称
dim apstrChkNm2			'当該明細の更新区分チェックボックスのname
dim aplngChkKoushin		'更新区分チェックボックスのVALUE：0または1
dim i
dim aplngRecCnt		'更新件数

	on error resume next
	
	'プログラムマスタ内データ存在チェック
	xStr = "SELECT ﾌﾟﾛｸﾞﾗﾑ名 FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "'"
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorSELECT.asp?errorCd=2")
		exit sub
	end if
	
	if cfConnectDatabase = false then	'DB接続
		exit sub
	end if
	
	objConn.BeginTrans
	
	'オブジェクトプログラム選択マスタのデータ削除
	xStr = "Delete FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄﾌﾟﾛｸﾞﾗﾑﾘﾝｸ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 >= '" & Request("hidTop") & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 <= '" & Request("hidBottom") & "'"

	objConn.execute xStr,aplngRecCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If

	'オブジェクトプログラム選択マスタにデータ登録
	for i=0 to Request("hidDataCnt")
		apstrChkNm = "chkSentaku" & i

		'更新区分チェックボックス値
		apstrChkNm2 = "chkKoushin" & i
		aplngChkKoushin = cint(Request(apstrChkNm2))

		if Request(apstrChkNm) <> "" then
			'オブジェクトマスタのデータ存在確認
			xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
			xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分+' '+ｵﾌﾞｼﾞｪｸﾄ名 = '" &  Request(apstrChkNm) & "'"
			if cfGetSearchData(xStr,apstrTemp,false) = SQL_SUCCESS then
				'apstrChkNmにはオブジェクト区分・名称のコンカチ値が格納されているので分割
				apstrChkObjectKbn = left(Request(apstrChkNm),instr(1,Request(apstrChkNm)," ") -1)
				apstrChkObjectNm = mid(Request(apstrChkNm),instr(1,Request(apstrChkNm)," ") + 1)

				'登録
				xStr = "INSERT INTO MANAGE_ｵﾌﾞｼﾞｪｸﾄﾌﾟﾛｸﾞﾗﾑﾘﾝｸ("
				xStr = xStr & "ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名,ﾌﾟﾛｸﾞﾗﾑ区分, "
				xStr = xStr & "ﾌﾟﾛｸﾞﾗﾑID,更新区分,更新日付) VALUES('"
				xStr = xStr & apstrChkObjectKbn & "','" & apstrChkObjectNm & "','"
				xStr = xStr & agstrProgramKbn & "','" & agstrProgramId & "',"
				xStr = xStr & aplngChkKoushin & ",'" & cfSetDatetime & "')"

				aplngRecCnt = 0
				objConn.execute xStr,aplngRecCnt

				If ERR.NUMBER = 0 Then
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Else
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			End If

			end if
		end if
	next
	
	'エラーチェック
	if err=0 then
		'エラー無し
		objConn.CommitTrans
	else
		'エラー有り
		objConn.RollbackTrans
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" size="4"><strong>更新に失敗しました<br></strong></font>
		</center>
		</td></tr></table>
		<%
	end if
	call cfCloseDatabase
	
	'オブジェクト表示
	call asMeisaiHTML
End sub
%>