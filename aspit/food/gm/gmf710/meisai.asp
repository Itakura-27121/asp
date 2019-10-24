<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
	Dim aglngSyainCnt			'社員データ数
	Dim aglngRecNum				'先頭データナンバー
	Dim aglngSyainCd_top		'現ページ先頭社員CD
	Dim aglngSyainCd_bottom		'現ページ最終社員CD
	Dim aglngKigyoCd			'企業CD
	Dim aglngTenpoCd			'店舗CD
	Dim aglngUserCd				'ユーザID
	Dim agstrSyainCdFrom
	Dim agstrSyainCdTo
	Dim agstrSyainKana
	Dim agstrPhase
	Dim agstrNow
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	agstrSyainCdFrom = Request("hidSyainCdFrom")
	agstrSyainCdTo = Request("hidSyainCdTo")
	agstrSyainKana = Request("hidSyainKana")

	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</head>
	<%
	agstrPhase = Request("hidPhase")					'フェイズ設定
	aglngKigyoCd = Session("wk_ComCd")					'企業CD
	aglngTenpoCd = Request("hidTenpoCd")				'店舗CD
	aglngUserCd = Session("LogonID")					'ユーザID
	agstrNow = Request("hidNow")						'システム日付
	select Case agstrPhase
	Case 0
	'社員表示
		call asMeisaiHTML
	Case 1,2
	'更新終了,更新して次のページを表示
		call asKoushinEndHTML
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
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrSyainTbl()
Dim apstrResult

	'SQL文作成
	if agstrNow = "" then
		agstrNow = left(cfSetDatetime,10)
	end if
	aglngRecNum = Request("hidRecNum")
	if Isnull(agstrSyainCdFrom)=false and agstrSyainCdFrom <> "" then
		xStr ="select 社員CD,氏名 from M_社員 "
		xStr = xStr & "where 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "and 社員CD >= " & agstrSyainCdFrom & " "
		xStr = xStr & "and 社員CD <= " & agstrSyainCdTo & " "
	else
		xStr ="select 社員CD,氏名 from M_社員 "
		xStr = xStr & "where 企業CD = " & aglngKigyoCd & " "
	end if
	if Isnull(agstrSyainKana)=false and agstrSyainKana <> "" then
		xStr = xStr & " and 氏名 like '%" & agstrSyainKana & "%' "
	end if
	xStr = xStr & "and 入社年月日 <= '" & agstrNow & "' "
	xStr = xStr & "and 退社年月日 > '" & agstrNow & "' "
	xStr = xStr & "and (case when 新店舗開始日 <= '" & agstrNow & "' then 新店舗CD "
	xStr = xStr & "when 新店舗開始日 > '" & agstrNow & "' then 店舗CD "
	xStr = xStr & "end) = " & aglngTenpoCd & " "
	xStr = xStr & "order by 社員CD" 

	'社員データ取得
	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),15,aglngRecNum,aglngSyainCnt,apstrSyainTbl,true)
	
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red"><strong>対象社員が存在しませんでした<br></strong></font>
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
		<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	case else
		'仕入先表示
		call asMeisaiMakeHTML(apstrSyainTbl,apstrResult)
	end select
End sub
%>

<%
Sub asMeisaiMakeHTML(apstrSyainTbl(),apstrResult)
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrChkTbl()
Dim apstrTemp			
Dim aplngRcdCnt
Dim i
Dim j
Dim apstrChkFlg
	
	'現ページの先頭社員CDと最終社員CDを取得
	aglngSyainCd_top = apstrSyainTbl(0,0)
	aglngSyainCd_bottom = apstrSyainTbl(0,ubound(apstrSyainTbl,2))
	
	'選択済社員CD取得
	xStr = "select 担当者CD from M_受付担当者 where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "and 店舗CD = " & aglngTenpoCd & " order by 担当者CD" 
	select case cfMkArraySearchData(xStr,apstrTemp,apstrChkTbl,true)
	case SQL_SUCCESS
		'選択チェック有り
		%>
		<body>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidTenpoCd" value=<% = aglngTenpoCd %>>
		<input type="hidden" name="hidTenpoNm" value=<% = Request("hidTenpoNm") %>>
		<input type="hidden" name="hidSyainCnt" value=<% = aglngSyainCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrSyainTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidTop" value="<% = aglngSyainCd_top %>">
		<input type="hidden" name="hidBottom" value="<% = aglngSyainCd_bottom %>">
		<input type="hidden" name="hidSyainCdFrom" value="<% = agstrSyainCdFrom %>"> 
		<input type="hidden" name="hidSyainCdTo" value="<% = agstrSyainCdTo %>">  
		<input type="hidden" name="hidSyainKana" value="<% = agstrSyainKana %>"> 
		<input type="hidden" name="hidNow" value="<% = agstrNow %>">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%" align="center">
		<tr align="center"><td NOWRAP align="center" valign=top>
		<!-- 店舗表示 -->
		<table WIDTH="350px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗コード</font></td>
		<td width="270px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = aglngTenpoCd %></td>
		</tr>
		<tr>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗名称</font></td>
		<td width="270px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = Request("hidTenpoNm") %></td>
		</tr>
		</table>
		
		<%
		select case apstrResult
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
		end select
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
		<!-- 社員テーブル表示 -->
		<table WIDTH="340px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr align=center>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">社員コード</font></td>
		<td width="220px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">氏名</font></td>
		<td width="40px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択</font></td>
		</tr>
		<%
		for i=0 to ubound(apstrSyainTbl,2)
			%>
			<tr>
			<td width="80px" bgcolor=<% = MASTER_TABLE_FIELD %> align=right><% = apstrSyainTbl(0,i) %></td>
			<td width="220px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrSyainTbl(1,i) %></td>
			<td width="40px" bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
			<%
			'すでに受付担当者マスタに登録されているかをチェック
			apstrChkFlg = false		'チェックフラグ初期化
			for j=0 to ubound(apstrChkTbl,2)
				if clng(apstrSyainTbl(0,i)) = clng(apstrChkTbl(0,j)) then
				'データ存在(チェックを入れる)
					%>
					<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrSyainTbl(0,i) %>" checked></td>
					</tr>
					<%
					apstrChkFlg = true
					exit for
				end if
			next
			if apstrChkFlg = false then
				'データ無し(チェックを入れない)
				%>
				<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrSyainTbl(0,i) %>"></td>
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
		<input type="hidden" name="hidTenpoCd" value=<% = aglngTenpoCd %>>
		<input type="hidden" name="hidTenpoNm" value=<% = Request("hidTenpoNm") %>>
		<input type="hidden" name="hidSyainCnt" value=<% = aglngSyainCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrSyainTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidTop" value="<% = aglngSyainCd_top %>">
		<input type="hidden" name="hidBottom" value="<% = aglngSyainCd_bottom %>">
		<input type="hidden" name="hidSyainCdFrom" value="<% = agstrSyainCdFrom %>"> 
		<input type="hidden" name="hidSyainCdTo" value="<% = agstrSyainCdTo %>">  
		<input type="hidden" name="hidSyainKana" value="<% = agstrSyainKana %>"> 
		<input type="hidden" name="hidNow" value="<% = agstrNow %>">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center" valign=top>
		<!-- 企業略称表示 -->
		<table WIDTH="350px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %> align=center><font color="white">店舗コード</font></td>
		<td width="270px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = aglngTenpoCd %></td>
		</tr>
		<tr>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %> align=center><font color="white">店舗名称</font></td>
		<td width="270px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = Request("hidTenpoNm") %></td>
		</tr>
		</table>
		
		<%
		select case apstrResult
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
		end select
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
		<!-- 社員テーブル表示 -->
		<table WIDTH="340px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr align=center>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">社員コード</font></td>
		<td width="220px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">氏名</font></td>
		<td width="40px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択</font></td>
		</tr>
		<%
		for i=0 to ubound(apstrSyainTbl,2)
			%>
			<tr>
			<td width="80px" bgcolor=<% = MASTER_TABLE_FIELD %> align=right><% = apstrSyainTbl(0,i) %></td>
			<td width="220px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrSyainTbl(1,i) %></td>
			<td width="40px" bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
			<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrSyainTbl(0,i) %>"></td>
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
		<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		</center>
		</td></tr></table>
		<%
	end select
	%>
	<script Language="JavaScript">
	<!--
	//全選択
	function zensentaku()
	{
	for (i=0; i<<% = ubound(apstrSyainTbl,2) + 1%>; i++) document.frmKoushin.elements["chkSentaku"+i].checked = true;
	}
	//全選択解除
	function zensentaku_off()
	{
	for (i=0; i<<% = ubound(apstrSyainTbl,2) + 1 %>; i++) document.frmKoushin.elements["chkSentaku"+i].checked = false;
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
'*  版数　　　: 002
'*  機能概要　: 更新後のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apstrTemp
dim apstrChkNm
dim i
dim aplngRecCnt		'更新
dim ErrorFlg

	on error resume next
	
	if cfConnectDatabase = false then	'DB接続
		exit sub
	end if
	
	objConn.BeginTrans
	
	'受付担当者マスタのデータ削除
	xStr = "Delete from M_受付担当者 where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "and 店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "and 担当者CD >= " & Request("hidTop") & " and 担当者CD <= " & Request("hidBottom") 
	objConn.execute xStr,aplngRecCnt
	
	ErrorFlg = false
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		ErrorFlg = true
	End If

	'受付担当者マスタにデータ登録
	for i=0 to Request("hidDataCnt")
		apstrChkNm = "chkSentaku" & i
		if Request(apstrChkNm) <> "" then
			'社員マスタのデータ存在確認
			xStr = "select 氏名 from M_社員 where 企業CD = " & aglngKigyoCd & " "
			xStr = xStr & "and 社員CD = " &  Request(apstrChkNm) & " "
			xStr = xStr & "and 入社年月日 <= '" & agstrNow & "' "
			xStr = xStr & "and 退社年月日 > '" & agstrNow & "' "
			xStr = xStr & "and (case when 新店舗開始日 <= '" & agstrNow & "' then 新店舗CD "
			xStr = xStr & "when 新店舗開始日 > '" & agstrNow & "' then 店舗CD "
			xStr = xStr & "end) = " & aglngTenpoCd
			if cfGetSearchData(xStr,apstrTemp,false) = SQL_SUCCESS then
				'登録
				xStr = "Insert into M_受付担当者(企業CD,店舗CD,担当者CD,氏名,更新日付,ﾕｰｻﾞID) values(" & aglngKigyoCd
				xStr = xStr & "," & aglngTenpoCd & "," & Request(apstrChkNm) & ",'" & apstrTemp & "','" & cfSetDatetime & "','" & aglngUserCd & "')"
				aplngRecCnt = 0
				objConn.execute xStr,aplngRecCnt
		
				If ERR.NUMBER = 0 Then
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Else
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					ErrorFlg = true
				End If
			end if
		end if
	next
	
	'エラーチェック
	if ErrorFlg = false then
		'エラー無し
		objConn.CommitTrans
		if cstr(agstrPhase) = "1" then
			%>
			<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
			<td NOWRAP align="center">
			<center><font color="red"><strong>更新が終了しました</strong></font></center>
			</td></tr></table>
			</body>
			</html>
			<%
		end if
	else
		'エラー有り
		objConn.RollbackTrans
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red" ><strong>更新に失敗しました<br></strong></font>
		</center>
		</td></tr></table>
		<%
	end if
	call cfCloseDatabase
	
	if cstr(agstrPhase) = "2" then
		'社員表示
		call asMeisaiHTML
	end if
End sub
%>
