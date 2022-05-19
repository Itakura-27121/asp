<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="ghf320common.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_alert.asp
'*  更新履歴	: 001
'*  機能概要	: 明細画面（アラート検索用）
'*  備考		:
'*  更新履歴	: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'*  更新履歴	: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*              : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ZAIKO_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
</head>

<%
Dim agstrSessionID				'ｾｯｼｮﾝID
Dim agstrUserID					'ﾕｰｻﾞｰID
Dim agstrDateTime				'作成日時
Dim agstrPrcID					'プログラムID
Dim aglngLoginKigyoCd			'ログイン企業コード
Dim aglngLoginTenpoEigyosyoCd	'ログイン店舗営業所コード

'アラート検索画面の引継ぎ項目
Dim aglngSelectHyojiKensu		'選択表示件数
Dim aglngSelectSiiresakiCd		'選択仕入先コード
Dim aglngSelectEigyosyoCd		'選択営業所コード
Dim aglngSelectKigyoCd			'選択企業コード
Dim aglngSelectDaibunruiCd		'選択大分類コード
Dim aglngSelectSyokuzaiCd		'選択食材コード
Dim aglngSelectSyokuzaiCdJoken	'選択食材コード条件
Dim agstrSelectSyokuzaiName		'選択食材名称
Dim agstrSelectKikanFrom		'選択集計期間From
Dim agstrSelectKikanTo			'選択集計期間To
Dim aglngSelectOutputRdo		'選択出力条件ﾗｼﾞｵﾎﾞﾀﾝ
Dim aglngSelectOutputChk1		'選択出力条件ﾁｪｯｸﾎﾞｯｸｽ1
Dim aglngSelectOutputChk2		'選択出力条件ﾁｪｯｸﾎﾞｯｸｽ2
Dim aglngYear
Dim aglngMonth
Dim aglngDay
'ｱﾗｰﾄ条件
Dim aglngSelectAlertJoken		'アラート条件(0:出荷可能期限 1:賞味期限)
Dim agstrgSelectPerYMD			'％指定年月日
Dim aglngSelectPerFrom			'％指定From
Dim aglngSelectPerTo			'％指定To
Dim aglngSelectAlertKikanFrom	'アラート期間指定From
Dim aglngSelectAlertKikanTo		'アラート期間指定To
Dim aglngSelectHyojiTani		'表示単位

Dim agvalAlertSyokuzaiZaikoDataTbl()	'対象食材ﾃﾞｰﾀ
Dim agintAlertSyokuzaiZaikoDataCnt		'食材件数
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintError			'エラーコード

	Call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim bRun
Dim xKansiTime

	bRun = false
		
	'セッションチェック
	if not cfSessionChk then exit sub

	'セッション値セット
	agstrPrcID = Session("PROCID")
	agstrSessionID = Session.SessionID
	agstrUserID	= Session("LogonID")
	aglngLoginKigyoCd = Session("wk_ComCD")	
	aglngLoginTenpoEigyosyoCd   = Session("Wk_BrcCd")
		
	'Satus表示
	apcntStatus=20
	Call csSetPGSTATUS_H()

	'各変数に検索画面の選択値をセット
	Call asSetRequestData()
	
	'検索開始レコード位置設定
	agintRcdNum = clng(Request("hidRcdNumber"))
	
	'データベース接続
	If Not cfConnectDatabase Then
		Exit Sub
	End If

	'Satus表示
	Call csSetPGSTATUS_Bar(1)

	If Request("hidUpFlg") = "" Then
		xKansiTime = cfSetDateTime()
		'操作監視履歴(検索開始)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteLog(false, xKansiTime)
			bRun = true
		End If

		'ワークテーブル作成
		If Not afCreateWorkTbl() Then
			'データベース接続解除
			Call cfCloseDatabase
			Exit Sub
		End If

		'操作監視履歴(検索終了)
		If bRun = true and PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(false, xKansiTime)
		End If
	End If
		
	'Satus表示
	Call csSetPGSTATUS_Bar(2)

	'データ取得
	If Not afGetData() Then
	    'データベース接続解除
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'Satus表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'HTML表示
	Call asMakeHTML

    'データベース接続解除
	Call cfCloseDatabase

End Sub
%>	

<%
Sub asSetRequestData()
'************************************************************************
'*  関数名　　: sub asSetRequestData() 
'*  版数　　　: 001
'*  機能概要　: 検索時のリクエスト値セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************

	agstrDateTime = Request("hidSessionDateTime")
	aglngSelectHyojiKensu = Request("selKensu")
	aglngSelectSiiresakiCd = Request("selSiiresaki")
	aglngSelectEigyosyoCd = Request("selEigyosyo")
	aglngSelectKigyoCd = Request("selKigyo")
	aglngSelectDaibunruiCd = Request("selDaibunrui")
	aglngSelectSyokuzaiCd = Request("txtSyokuzaiCd")
	aglngSelectSyokuzaiCdJoken = Request("selSyokuzaiCd")
	agstrSelectSyokuzaiName = Request("txtSyokuzai")
	agstrSelectKikanFrom = Request("selBase_Year") & "/" & right("0" & Request("selBase_Month"),2)& "/" & right("0" & Request("selBase_Day"),2)
	agstrSelectKikanTo = "9999/99/99"
	aglngSelectOutputRdo = Request("rdoHyojiZaiko")
	aglngSelectOutputChk1 = Request("chkKanriKikangai")
	aglngSelectOutputChk2 = Request("chkTokubaihin")
	if Request("selBase_Year") = "" then
		aglngYear = Request("hidYear_From")	
		aglngMonth = Request("hidMonth_From")	
		aglngDay = Request("hidDay_From")	
	else
		aglngYear = Request("selBase_Year")	
		aglngMonth = Request("selBase_Month")	
		aglngDay = Request("selBase_Day")		
	end if

	'アラート条件
	aglngSelectAlertJoken = Request("rdoJokenSelect")
	if Request("selPer_Year") = "" then
		agstrgSelectPerYMD = ""
	else
		agstrgSelectPerYMD = Request("selPer_Year") & "/" & right("0" & Request("selPer_Month"),2)& "/" & right("0" & Request("selPer_Day"),2)
	end if
	aglngSelectPerFrom = Request("txtPercentFrom")
	aglngSelectPerTo = Request("txtPercentTo")
	if Request("selSyukeiY_From") = "" then
		aglngSelectAlertKikanFrom = "0000/00/00"
	else
		aglngSelectAlertKikanFrom = Request("selSyukeiY_From") & "/" & right("0" & Request("selSyukeiM_From"),2)& "/" & right("0" & Request("selSyukeiD_From"),2)
	end if
	if Request("selSyukeiY_To") = "" then
		aglngSelectAlertKikanTo = "9999/99/99"
	else
		aglngSelectAlertKikanTo = Request("selSyukeiY_To") & "/" & right("0" & Request("selSyukeiM_To"),2)& "/" & right("0" & Request("selSyukeiD_To"),2)
	end if
	aglngSelectHyojiTani = Request("rdoHyojiTani")

End Sub
%>

<%
Function afCreateWorkTbl()
'************************************************************************
'*  関数名　　: function afCreateWorkTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xSql			'SQL文
Dim xResult			'結果
Dim aplngRecCnt		'件数
Dim xTblName		'処理対象テーブル名
Dim i

on error resume next

	afCreateWorkTbl = False
	
	'ワークテーブル削除
	xTblName = "WH_卸在庫照会_ｱﾗｰﾄ検索"
	if not afDeleteWorkTbl(xTblName) then exit function
		
	'対象食材を取得
	'SQL生成
	xSql = afSelectAlertZaikoSyokaiWorkSql()
	'検索データの取得
	xResult = cfMkArraySearchData(xSql, agintAlertSyokuzaiZaikoDataCnt, agvalAlertSyokuzaiZaikoDataTbl, false)
	select case xResult
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afCreateWorkTbl(meisai_alert.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
			Call asDisplayMsg(1)
			exit function
		case SQL_SUCCESS
	end select

	'ｱﾗｰﾄ条件に合った入出庫明細情報をInsert&Update	
	for i = 0 to ubound(agvalAlertSyokuzaiZaikoDataTbl, 2)
		aplngRecCnt = 0
		xSql = ""
		if i = 0 then
			xSql = afInsertAlertZaikoSyokaiWorkSql(i)
		else
''			if agvalAlertSyokuzaiZaikoDataTbl(10,i) = "2" and cstr(agvalAlertSyokuzaiZaikoDataTbl(3,i)) = cstr(aglngSelectKigyoCd) then
''				'食材単位でかつ選択企業コードと抽出企業コードが一致する場合
''				xSql = afInsertAlertZaikoSyokaiWorkSql(i)
''			elseif agvalAlertSyokuzaiZaikoDataTbl(10,i) = "2" and cstr(agvalAlertSyokuzaiZaikoDataTbl(3,i)) = "0" and cstr(agvalAlertSyokuzaiZaikoDataTbl(2,i)) <> cstr(agvalAlertSyokuzaiZaikoDataTbl(2,i-1)) then
''				'食材単位でかつ選択企業コードと抽出企業コードが一致せず、前回食材コードとも一致しない場合
''				xSql = afInsertAlertZaikoSyokaiWorkSql(i)
			if agvalAlertSyokuzaiZaikoDataTbl(10,i) = "2" and cstr(agvalAlertSyokuzaiZaikoDataTbl(5,i)) <> cstr(agvalAlertSyokuzaiZaikoDataTbl(5,i-1)) then
				'食材単位 かつ 業者食材CD <> 前回の食材CD の場合、ﾚｺｰﾄﾞ作成
				xSql = afInsertAlertZaikoSyokaiWorkSql(i)
			elseif agvalAlertSyokuzaiZaikoDataTbl(10,i) <> "2" then
				'食材単位でない場合、ﾚｺｰﾄﾞ作成
				xSql = afInsertAlertZaikoSyokaiWorkSql(i) 
			end if
		end if
		if xSql <> "" then
			objConn.execute xSql, aplngRecCnt
			if err.number <> 0 then
				call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_alert.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
				Call asDisplayMsg(99)
				exit function
			end if
		end if

		if aplngRecCnt > 0 then
			'SQL生成
			xSql = afUpdateAlertZaikoSuryoSql(i)
			'SQL実行
			objConn.execute xSql, aplngRecCnt
			if err.number <> 0 then
				call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_alert.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
				Call asDisplayMsg(99)
				exit function
			end if
		end if
	next	

	afCreateWorkTbl = True
	
End Function
%>

<%
Function afGetData
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: ワークデータ取得処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xSql	'SQL文

	afGetData = False

	'SQL生成
	xSql = afSelectAlertZaikoSyokaiWorkSql2()
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql, Request("hidKensakuHoukou"), aglngSelectHyojiKensu, agintRcdNum, agintAlertSyokuzaiZaikoDataCnt, agvalAlertSyokuzaiZaikoDataTbl,false)
	select case agintResultFlg
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
			Call asDisplayMsg(1)
			exit function
		case SQL_SUCCESS
	end select
	afGetData = True
	
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx
Dim eigyosyoKey
Dim syokuzaiKey
Dim xColspan
Dim xColspan2
Dim xFieldColor
Dim xSubFieldColor
Dim xHrefSyokuzai
Dim xRironFontColor
Dim xShoumiKigenText

	'javascript書出
	call asJavascript()

	'改ページボタン表示判別
	select case agintResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
	xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1 & ");'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1 & ");'>"
	end select
	
	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
		xColspan = 7
		xColspan2 = 4
	else
		xColspan = 6
		xColspan2 = 3
	end if
	eigyosyoKey = -100
	syokuzaiKey = "0"
		
'HTML作成
%>
<body onload="" onunload="">
<center>
<form action="meisai_alert.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!-- 件数表示 -->
	<table align="center">
	<tr height="21px">
		<td nowrap align="right" width="250px" valign="bottom"><%=xButtonBack%></td>
		<td nowrap width="260px" valign="bottom">
		<table align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>" width="100%">
		<tr height="21px">
		<td nowrap align="center" width="100%" border="1">
			<font color="white">件数：</font>
			<font color="white"><strong><% = agintAlertSyokuzaiZaikoDataCnt %></strong></font>
			<font color="white">件（</font>
			<select name="selPage" style="width: 45px" onchange="MovePage(this.value,<%=ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1%>);">
			<%for xIdx=1 to (clng(agintAlertSyokuzaiZaikoDataCnt)+clng(aglngSelectHyojiKensu)-1)\clng(aglngSelectHyojiKensu)
				if xIdx = clng(agintRcdNum)/clng(aglngSelectHyojiKensu)+1 then
					%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
				else
					%><option value="<%=xIdx%>"><%=xIdx%></option><%
				end if
			next%></select>
			<font color="white">/ <% = (clng(agintAlertSyokuzaiZaikoDataCnt)+clng(aglngSelectHyojiKensu)-1)\clng(aglngSelectHyojiKensu) %>ページ）</font>
		</td></tr>
		</table>
		</td>
			<input type="hidden" name="hidOldKensu">
		<td nowrap align="left" width="80px" valign="bottom"><%=xButtonNext%></td>
		<td nowrap align="right">
			<table border="0" cellspacing="0" cellpadding="0"><tr>
			<td width="60px"><table align="left"><tr><td width='50px' height='18px' bgcolor="<%=ZAIKO_ERR_COLOR%>">&nbsp;</td></tr></table></td>
			<td nowrap align="left" style="font-weight:bold;">：条件残数が警告数以下の食材です。</td>
			</tr><tr>
			<td width="60px" style="font-weight:bold;"><font color="red">文字色赤</font></td>
			<td nowrap align="left" style="font-weight:bold;">：基点日前日までに入庫未確定数が存在します。</td>
			</tr>
		</tr>
		</tr>
		</table>
		</td>
	</tr>
	</table>
	
	<!-- ヘッダ項目表示 -->
	<table align="center" width="100%" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=ZAIKO_TABLE_BORDERCOLOR%>" bordercolordark="<%=ZAIKO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ZAIKO_TABLE_BORDERCOLORLIGHT%>">
	<tr height="22px">
	<%	if cstr(SESSION("wk_ComType")) = CON_SIIRE then	%>
		<td nowrap width="*" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">企業名称</font></td>
	<%	end if	%>
		<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">食材コード</font></td>
		<td nowrap width="*"     align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">食材名称</font></td>
		<td nowrap width="*"     align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">規格</font></td>
		<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">前日理論在庫数</font></td>
		<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">条件残数</font></td>
		<td nowrap width="50px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">単位</font></td>
	</tr>
	<%	if aglngSelectHyojiTani = "1" then	'アラート条件での明細単位の場合表示	%>
	<tr height="22px">
		<td align="left" bgcolor="<%=ZAIKO_TABLE_TITLE%>" colspan="<%=xColspan2%>">&nbsp;</td>
		<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">賞味期限</font></td>
		<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">残数</font></td>
		<td nowrap width="50px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">&nbsp;</font></td>
	</tr>
	<%	end if	%>
<! --件数分Loop -->
<%	for xIdx = 0 to ubound(agvalAlertSyokuzaiZaikoDataTbl,2)%>
	<!-- 営業所名を表示 -->
	<%	if cint(eigyosyoKey) <> cint(agvalAlertSyokuzaiZaikoDataTbl(1, xIdx)) then	%>
	<tr height="22px">
		<%	if cint(agvalAlertSyokuzaiZaikoDataTbl(1, xIdx)) = -1 then	%>
		<td align="left" bgcolor="<%=ZAIKO_TABLE_SUBFIELD2%>" colspan="<%=xColspan%>">
		<font color="white"><strong>&nbsp;<%=agvalAlertSyokuzaiZaikoDataTbl(2, xIdx)%></strong></font>		
		<%	else	%>
		<td align="left" bgcolor="<%=ZAIKO_TABLE_SUBFIELD%>" colspan="<%=xColspan%>">
		<font color="white"><strong>&nbsp;<%=agvalAlertSyokuzaiZaikoDataTbl(1, xIdx)%>：<%=agvalAlertSyokuzaiZaikoDataTbl(2, xIdx)%></strong></font>
		<%	end if	%>
		</td>	
	</tr>
	<%	end if	%>
	<!-- 食材情報を表示 -->
	<%	'FieldColorの設定
		If aglngSelectHyojiTani = "1" Then
		'アラート条件での明細単位の場合表示
			If Ccur(agvalAlertSyokuzaiZaikoDataTbl(12, xIdx)) <= Ccur(agvalAlertSyokuzaiZaikoDataTbl(18, xIdx)) Then
				'賞味期限残数<=警告数の場合、項目色を変更
				xFieldColor = ZAIKO_TABLE_FIELD
				xSubFieldColor = ZAIKO_ERR_COLOR
			Else
				xFieldColor = ZAIKO_TABLE_FIELD
				xSubFieldColor = "Ivory"
			End If
		Else
		'食材単位
			If Ccur(agvalAlertSyokuzaiZaikoDataTbl(9, xIdx)) <= Ccur(agvalAlertSyokuzaiZaikoDataTbl(18, xIdx)) Then
				'条件総残数<=警告数の場合、項目色を変更
				xFieldColor = ZAIKO_ERR_COLOR
			Else
				xFieldColor = ZAIKO_TABLE_FIELD
			End If
		End If
		'理論残FontColorの設定
		If Cstr(agvalAlertSyokuzaiZaikoDataTbl(19, xIdx)) = "0" Then
			xRironFontColor = "black"
		Else
			xRironFontColor = "red"
		End If
		
		'賞味期限ﾃｷｽﾄの設定
		If Cstr(Trim(agvalAlertSyokuzaiZaikoDataTbl(11, xIdx))) = "9999/99/99" Then
			xShoumiKigenText = ""
		Else
			xShoumiKigenText = agvalAlertSyokuzaiZaikoDataTbl(11, xIdx)
		End If
		
		if (cstr(syokuzaiKey) & cstr(eigyosyoKey)) <> (cstr(agvalAlertSyokuzaiZaikoDataTbl(3, xIdx)) & cstr(agvalAlertSyokuzaiZaikoDataTbl(5, xIdx)) & cstr(agvalAlertSyokuzaiZaikoDataTbl(1, xIdx))) then

		xHrefSyokuzai = "<a href='javascript:asNyusyukkoMeisai(" & agvalAlertSyokuzaiZaikoDataTbl(0, xIdx) & "," & _
						agvalAlertSyokuzaiZaikoDataTbl(1, xIdx) & ",""" & agvalAlertSyokuzaiZaikoDataTbl(2, xIdx) & """," & _
						agvalAlertSyokuzaiZaikoDataTbl(3, xIdx) & ",""" & agvalAlertSyokuzaiZaikoDataTbl(4, xIdx) & """,""" & _
						agvalAlertSyokuzaiZaikoDataTbl(5, xIdx) & """,""" & agvalAlertSyokuzaiZaikoDataTbl(6, xIdx) & """,""" & _
						agvalAlertSyokuzaiZaikoDataTbl(7, xIdx) & """,""" & agvalAlertSyokuzaiZaikoDataTbl(10, xIdx) & """," & _
						agvalAlertSyokuzaiZaikoDataTbl(15, xIdx) & ",""" & _
						agvalAlertSyokuzaiZaikoDataTbl(16, xIdx) & """,""" & agvalAlertSyokuzaiZaikoDataTbl(17, xIdx) & """);'>"
	%>
	<tr height="22px">
	<%	if cstr(SESSION("wk_ComType")) = CON_SIIRE then	%>
		<!-- 企業名称 -->
		<td align="left"   bgcolor="<%=xFieldColor%>">&nbsp;<%=agvalAlertSyokuzaiZaikoDataTbl(4, xIdx)%></td>	
		<!-- 食材コード -->
		<td align="right"  bgcolor="<%=xFieldColor%>">&nbsp;<%=xHrefSyokuzai%><%=agvalAlertSyokuzaiZaikoDataTbl(5, xIdx)%></a></td>	
		<!-- 食材名称 -->
		<td align="left"   bgcolor="<%=xFieldColor%>">&nbsp;<%=xHrefSyokuzai%><%=agvalAlertSyokuzaiZaikoDataTbl(6, xIdx)%></a></td>	
	<%	else	%>
		<!-- 食材コード -->
		<td align="right"  bgcolor="<%=xFieldColor%>">&nbsp;<%=xHrefSyokuzai%><%=agvalAlertSyokuzaiZaikoDataTbl(16, xIdx)%></a></td>	
		<!-- 食材名称 -->
		<td align="left"   bgcolor="<%=xFieldColor%>">&nbsp;<%=xHrefSyokuzai%><%=agvalAlertSyokuzaiZaikoDataTbl(17, xIdx)%></a></td>	
	<%	end if	%>
		<!-- 規格 -->
		<td align="left"   bgcolor="<%=xFieldColor%>">&nbsp;<%=agvalAlertSyokuzaiZaikoDataTbl(7, xIdx)%></td>	
		<!-- 前日理論在庫数 -->
		<td align="right"  bgcolor="<%=xFieldColor%>"><font color="<%=xRironFontColor%>">&nbsp;<%=formatnumber(agvalAlertSyokuzaiZaikoDataTbl(8, xIdx),3,true,false,true)%></font></td>	
		<!-- 条件残数 -->
		<td align="right"  bgcolor="<%=xFieldColor%>">&nbsp;<%=formatnumber(agvalAlertSyokuzaiZaikoDataTbl(9, xIdx),3,true,false,true)%></td>	
		<!-- 単位 -->
		<td align="center" bgcolor="<%=xFieldColor%>">&nbsp;<%=agvalAlertSyokuzaiZaikoDataTbl(10, xIdx)%></td>	
	</tr>
	<%	end if	%>
	<%	if aglngSelectHyojiTani = "1" then	'アラート条件での明細単位の場合表示	%>
	<tr height="22px">
		<td align="left"   bgcolor="<%=xSubFieldColor%>" colspan="<%=xColspan2%>">&nbsp;</td>
		<!-- 賞味期限 -->
		<td align="center" bgcolor="<%=xSubFieldColor%>">&nbsp;<%=xShoumiKigenText%></td>
		<!-- 残数 -->
		<td align="right"  bgcolor="<%=xSubFieldColor%>">&nbsp;<%=formatnumber(agvalAlertSyokuzaiZaikoDataTbl(12, xIdx),3,true,false,true)%></td>
		<td align="center" bgcolor="<%=xSubFieldColor%>">&nbsp;</td>
	</tr>
	<%	end if	%>
	<%	
	'ブレイクキーをセット
	eigyosyoKey = agvalAlertSyokuzaiZaikoDataTbl(1, xIdx)														'営業所ｺｰﾄﾞ
	syokuzaiKey = cstr(agvalAlertSyokuzaiZaikoDataTbl(3, xIdx)) & cstr(agvalAlertSyokuzaiZaikoDataTbl(5, xIdx))	'企業ｺｰﾄﾞ&業者食材ｺｰﾄﾞ
	%>
<%	next	%>
	<!--次前ボタン押下時の引継項目-->	
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=agstrDateTime%>">
		<input type="hidden" name="rdoHyojiZaiko" value="<%=aglngSelectOutputRdo%>">
		<input type="hidden" name="hidUpFlg" value="0">
		<input type="hidden" name="selKensu" value="<%=aglngSelectHyojiKensu%>">			
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="hidDispKensu" value="<%=ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1%>">
		<input type="hidden" name="hidUpdPhase" value="0">
		<input type="hidden" name="hidIndex">
		<input type="hidden" name="selYear_From" value="<%=aglngYear%>">	
		<input type="hidden" name="selMonth_From" value="<%=aglngMonth%>">	
		<input type="hidden" name="selDay_From" value="<%=aglngDay%>">
		<input type="hidden" name="rdoHyojiTani" value="<%=Request("rdoHyojiTani")%>">
		<input type="hidden" name="hidYear_From" value="<%=aglngYear%>">	
		<input type="hidden" name="hidMonth_From" value="<%=aglngMonth%>">	
		<input type="hidden" name="hidDay_From" value="<%=aglngDay%>">
	</table>
</form>

<!-- 食材単位の入出庫明細画面への引継ぎ項目 -->
<form action="default_alert.asp"  target="_top" method="POST" name="frmNyusyukkoMeisai">
	<input type="hidden" name="hidDefaultHyojiFlg" value="0">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSessionDateTime" value="<%=agstrDateTime%>">
	<input type="hidden" name="rdoHyojiZaiko" value="<%=aglngSelectOutputRdo%>">
	<input type="hidden" name="rdoHyojiTani" value="<%=Request("rdoHyojiTani")%>">
	<input type="hidden" name="hidYear_From" value="<%=aglngYear%>">	
	<input type="hidden" name="hidMonth_From" value="<%=aglngMonth%>">	
	<input type="hidden" name="hidDay_From" value="<%=aglngDay%>">
	<input type="hidden" name="selKensu" value="<%=aglngSelectHyojiKensu%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidDispKensu" value="<%=ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1%>">
	<input type="hidden" name="hidUpdPhase" value="0">
	<input type="hidden" name="hidSiiresakiCd">	
	<input type="hidden" name="hidEigyosyoCd">	
	<input type="hidden" name="hidEigyosyoNm">	
	<input type="hidden" name="hidKigyoCd">	
	<input type="hidden" name="hidKigyoNm">	
	<input type="hidden" name="hidSyokuzaiCd">	
	<input type="hidden" name="hidSyokuzaiNm">	
	<input type="hidden" name="hidKigyoSyokuzaiCd">	
	<input type="hidden" name="hidKigyoSyokuzaiNm">	
	<input type="hidden" name="hidKikaku">	
	<input type="hidden" name="hidTani">	
	<input type="hidden" name="hidIrisu">
</form>

</center>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
//-->
</script>

<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名    : asDisplayMsg()
'*  版数      : 001
'*  機能概要  : メッセージ表示HTML文作成
'*  引数      : apintMsgCd:メッセージCD
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim apstrMsg
	
	select case apintMsgCd
		case 1
			apstrMsg = "検索データはありませんでした"
		case 10
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

	'Satus表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<!-- HTML作成 -->
<body>
	<table width="100%" height="100%">
	<tr align="center" ><td align=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr>
	</table>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
//-->
</script>

<%
End Sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
    
    call cfFormatNumber
    call csGetCookie	 'クッキー取得関数の呼び出し

%>

<script language="JavaScript">
<!--

<%  call csFuncIsNumeric2
    call csFuncToHankaku
    call csFuncChkDate()   %>
    
    history.forward();

//ページボタン押下時
function MovePage(xNum)
{
var xNumber;
    frmMeisai.action='meisai_alert.asp'
    frmMeisai.target='fraMeisai'
	xNumber=frmMeisai.hidRcdNumber.value;
	frmMeisai.hidRcdNumber.value=<%=aglngSelectHyojiKensu%> * (xNum - 2);
	if(afNextUpdateMsg(1,<%=ubound(agvalAlertSyokuzaiZaikoDataTbl,2)+1%>)==false){
		frmMeisai.selPage.value=frmMeisdai.hidOldKensu.value;
		frmMeisai.hidRcdNumber.value=xNumber;
		return true;
	}
}


//ページボタン押下時の更新フラグのセット
function afNextUpdateMsg(jFlg,jCnt)
{
    frmMeisai.action='meisai_alert.asp'
    frmMeisai.target='fraMeisai'
	frmMeisai.hidKensakuHoukou.value=jFlg;
	if(frmMeisai.hidUpdPhase.value==1){
		frmMeisai.hidUpFlg.value=1;}
	//２重クリック防止
	parent.fraCommand.afDisable();
	frmMeisai.submit();
	return;
}


//食材単位の入出庫明細を開く
function asNyusyukkoMeisai(xSiireCd,xEigyoCd,xEigyoNm,xKigyoCd,xKigyoNm,xSyokuCd,xSyokuNm,xKikaku,xTani,xIrisu,xKigyoSyokuzaiCd,xKigyoSyokuzaiNm)
{
	//引継ぎ項目をセット
	frmNyusyukkoMeisai.hidSiiresakiCd.value = xSiireCd;
	frmNyusyukkoMeisai.hidEigyosyoCd.value = xEigyoCd;
	frmNyusyukkoMeisai.hidEigyosyoNm.value = xEigyoNm;
	frmNyusyukkoMeisai.hidKigyoCd.value = xKigyoCd;
	frmNyusyukkoMeisai.hidKigyoNm.value = xKigyoNm;
	frmNyusyukkoMeisai.hidSyokuzaiCd.value = xSyokuCd;
	frmNyusyukkoMeisai.hidSyokuzaiNm.value = xSyokuNm;
	frmNyusyukkoMeisai.hidKikaku.value = xKikaku;
	frmNyusyukkoMeisai.hidTani.value = xTani;
	frmNyusyukkoMeisai.hidIrisu.value = xIrisu;
	frmNyusyukkoMeisai.hidKigyoSyokuzaiCd.value = xKigyoSyokuzaiCd;
	frmNyusyukkoMeisai.hidKigyoSyokuzaiNm.value = xKigyoSyokuzaiNm;
	frmNyusyukkoMeisai.submit();
}

//-->
</script>

<%
end sub
%>
