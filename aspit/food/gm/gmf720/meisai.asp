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
	Dim aglngMenuCnt			'メニューデータ数
	Dim aglngRecNum				'先頭データナンバー
	Dim aglngMenuCd_top			'現ページ先頭メニューCD
	Dim aglngMenuCd_bottom		'現ページ最終メニューCD
	Dim aglngKigyoCd			'企業CD
	Dim aglngTenpoCd			'店舗CD
	Dim aglngGyotaiCd			'業態CD
	Dim aglngUserCd				'ユーザID
	Dim agstrMenuCdFrom
	Dim agstrMenuCdTo
	Dim agstrMenuKana
	Dim agstrPhase
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	agstrMenuCdFrom = Request("hidMenuCdFrom")
	agstrMenuCdTo = Request("hidMenuCdTo")
	agstrMenuKana = Request("hidMenuKana")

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
	aglngGyotaiCd = Request("hidGyotaiCd")				'業態CD
	aglngUserCd = Session("LogonID")					'ユーザID
	select Case agstrPhase
	Case 0
	'メニュー表示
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
'*          　: 2012/05/28 Rev 12.5.28 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apstrMenuTbl()
Dim apstrResult

	'業態CD取得
	xStr ="SELECT 業態CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & aglngTenpoCd
	select case cfGetSearchData(xStr,aglngGyotaiCd,True)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red"><strong>店舗マスタにデータが存在しませんでした<br></strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
		exit sub
	end select
	
	'SQL文作成
	aglngRecNum = Request("hidRecNum")

	xStr ="select ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD from M_店舗ﾒﾆｭｰ "
	xStr = xStr & "where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "and 業態CD = " & aglngGyotaiCd & " "
	xStr = xStr & "and 店舗CD = " & aglngTenpoCd & " "
	if agstrMenuCdFrom <> "" then
		xStr = xStr & "and ﾒﾆｭｰCD >= '" & agstrMenuCdFrom & "' "
	end if
	if agstrMenuCdTo <> "" then
		xStr = xStr & "and ﾒﾆｭｰCD <= '" & agstrMenuCdTo & "' "
	end if

	if Isnull(agstrMenuKana)=false and agstrMenuKana <> "" then
		xStr = xStr & " and ﾒﾆｭｰ名称 like '%" & agstrMenuKana & "%' "
	end if
	xStr = xStr & "order by ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD" 

	'メニューデータ取得
	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),15,aglngRecNum,aglngMenuCnt,apstrMenuTbl,true)
	
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red"><strong>対象メニューが存在しませんでした<br></strong></font>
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
		call asMeisaiMakeHTML(apstrMenuTbl,apstrResult)
	end select
End sub
%>

<%
Sub asMeisaiMakeHTML(apstrMenuTbl(),apstrResult)
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'*          　: 2012/05/28 Rev 12.5.28 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apstrChkTbl()
Dim apstrTemp			
Dim aplngRcdCnt
Dim i
Dim j
Dim apstrChkFlg
	
	'現ページの先頭メニューCDと最終メニューCDを取得
	aglngMenuCd_top = apstrMenuTbl(0,0)
	aglngMenuCd_bottom = apstrMenuTbl(0,ubound(apstrMenuTbl,2))
	
	'選択済メニューCD取得
	xStr = "select ﾒﾆｭｰCD,ﾒﾆｭｰ部門CD from M_予約ﾒﾆｭｰ where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "and 店舗CD = " & aglngTenpoCd & " order by ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD" 
	select case cfMkArraySearchData(xStr,apstrTemp,apstrChkTbl,true)
	case SQL_SUCCESS
		'選択チェック有り
		%>
		<body>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidTenpoCd" value=<% = aglngTenpoCd %>>
		<input type="hidden" name="hidTenpoNm" value=<% = Request("hidTenpoNm") %>>
		<input type="hidden" name="hidMenuCnt" value=<% = aglngMenuCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrMenuTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidTop" value="<% = aglngMenuCd_top %>">
		<input type="hidden" name="hidBottom" value="<% = aglngMenuCd_bottom %>">
		<input type="hidden" name="hidMenuCdFrom" value="<% = agstrMenuCdFrom %>"> 
		<input type="hidden" name="hidMenuCdTo" value="<% = agstrMenuCdTo %>">  
		<input type="hidden" name="hidMenuKana" value="<% = agstrMenuKana %>"> 
		<input type="hidden" name="hidGyotaiCd" value="<% = aglngGyotaiCd %>">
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
		<!-- メニューテーブル表示 -->
		<table WIDTH="400px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr align=center>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">メニューコード</font></td>
		<td width="220px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">名称</font></td>
		<td width="40px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択</font></td>
		</tr>
		<%
		for i=0 to ubound(apstrMenuTbl,2)
			%>
			<tr>
			<input type="hidden" name="hidMenuBumonCd<% = i %>" value=<% = apstrMenuTbl(2,i) %>>
			<td width="110px" bgcolor=<% = MASTER_TABLE_FIELD %> align=right><% = apstrMenuTbl(0,i) %></td>
			<td width="220px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrMenuTbl(1,i) %></td>
			<td width="40px" bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
			<input type="hidden" name="hidDelMenu" value=<% = apstrMenuTbl(0,i) %>>
			<%
			'すでに予約メニューマスタに登録されているかをチェック
			apstrChkFlg = false		'チェックフラグ初期化
			for j=0 to ubound(apstrChkTbl,2)
				if trim(apstrMenuTbl(0,i)) = trim(apstrChkTbl(0,j)) and clng(apstrMenuTbl(2,i)) = clng(apstrChkTbl(1,j)) then
				'データ存在(チェックを入れる)
					%>
					<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrMenuTbl(0,i) %>" checked></td>
					</tr>
					<%
					apstrChkFlg = true
					exit for
				end if
			next
			if apstrChkFlg = false then
				'データ無し(チェックを入れない)
				%>
				<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrMenuTbl(0,i) %>"></td>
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
		<input type="hidden" name="hidMenuCnt" value=<% = aglngMenuCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrMenuTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidTop" value="<% = aglngMenuCd_top %>">
		<input type="hidden" name="hidBottom" value="<% = aglngMenuCd_bottom %>">
		<input type="hidden" name="hidMenuCdFrom" value="<% = agstrMenuCdFrom %>"> 
		<input type="hidden" name="hidMenuCdTo" value="<% = agstrMenuCdTo %>">  
		<input type="hidden" name="hidMenuKana" value="<% = agstrMenuKana %>"> 
		<input type="hidden" name="hidGyotaiCd" value="<% = aglngGyotaiCd %>">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center" valign=top>
		<!-- 店舗略称表示 -->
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
		<!-- メニューテーブル表示 -->
		<table WIDTH="400px" height=22px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr align=center>
		<td width="110px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">メニューコード</font></td>
		<td width="220px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">名称</font></td>
		<td width="40px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択</font></td>
		</tr>
		<%
		for i=0 to ubound(apstrMenuTbl,2)
			%>
			<tr>
			<input type="hidden" name="hidMenuBumonCd<% = i %>" value=<% = apstrMenuTbl(2,i) %>>
			<td width="110px" bgcolor=<% = MASTER_TABLE_FIELD %> align=right><% = apstrMenuTbl(0,i) %></td>
			<td width="220px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrMenuTbl(1,i) %></td>
			<td width="40px" bgcolor=<% = MASTER_TABLE_FIELD %> align=center>
			<INPUT type="checkbox" name=chkSentaku<% = i %> value="<% = apstrMenuTbl(0,i) %>"></td>
			<input type="hidden" name="hidDelMenu" value=<% = apstrMenuTbl(0,i) %>>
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
	for (i=0; i<<% = ubound(apstrMenuTbl,2) + 1%>; i++) document.frmKoushin.elements["chkSentaku"+i].checked = true;
	}
	//全選択解除
	function zensentaku_off()
	{
	for (i=0; i<<% = ubound(apstrMenuTbl,2) + 1 %>; i++) document.frmKoushin.elements["chkSentaku"+i].checked = false;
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
'*          　: 2012/05/28 Rev 12.5.28 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
dim apstrTemp
dim apstrChkNm
dim apstrChkBumonNm
dim i
dim aplngRecCnt		'更新
dim ErrorFlg
dim xDelMenuHairetu
dim xDelMenu
dim xIdx

	on error resume next
	
	if cfConnectDatabase = false then	'DB接続
		exit sub
	end if
	
	xDelMenuHairetu = Split(Request("hidDelMenu"),",")
	for xIdx=0 to ubound(xDelMenuHairetu)
		if xIdx<>0 then
			xDelMenu = xDelMenu & ",'" & trim(xDelMenuHairetu(xIdx)) & "'"
		else
			xDelMenu = "'" & trim(xDelMenuHairetu(xIdx)) & "'"
		end if
	next
	
	objConn.BeginTrans
	
	'予約メニューマスタのデータ削除
	xStr = "Delete from M_予約ﾒﾆｭｰ where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "and 店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "and ﾒﾆｭｰCD IN (" & xDelMenu & ")"
'	xStr = xStr & "and ﾒﾆｭｰCD >= " & Request("hidTop") & " and ﾒﾆｭｰCD <= " & Request("hidBottom") 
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

	'予約メニューマスタにデータ登録
	for i=0 to Request("hidDataCnt")
		apstrChkNm = "chkSentaku" & i
		apstrChkBumonNm = "hidMenuBumonCd" & i
		if Request(apstrChkNm) <> "" then
			'メニューマスタのデータ存在確認
			xStr = "select ﾒﾆｭｰ名称 from M_店舗ﾒﾆｭｰ where 企業CD = " & aglngKigyoCd & " "
			xStr = xStr & "and 店舗CD = " &  aglngTenpoCd & " "
			xStr = xStr & "and 業態CD = " &  aglngGyotaiCd & " "
			xStr = xStr & "and ﾒﾆｭｰ部門CD = " & Request(apstrChkBumonNm) & " "
			xStr = xStr & "and ﾒﾆｭｰCD = '" &  Request(apstrChkNm) & "'"
			if cfGetSearchData(xStr,apstrTemp,false) = SQL_SUCCESS then
				'登録
				xStr = "Insert into M_予約ﾒﾆｭｰ(企業CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,更新日付,ﾕｰｻﾞID) values(" & aglngKigyoCd
				xStr = xStr & "," & aglngTenpoCd & "," & Request(apstrChkBumonNm) & ",'" & Request(apstrChkNm) & "','" & cfSetDatetime & "','" & aglngUserCd & "')"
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
		'メニュー表示
		call asMeisaiHTML
	end if
End sub
%>
