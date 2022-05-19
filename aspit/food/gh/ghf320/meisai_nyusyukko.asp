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
<!--#INCLUDE FILE="ghf320common2.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_nyusyukko.asp
'*  更新履歴	: 001
'*  機能概要	: 入出庫明細画面
'*  備考		:
'*  更新履歴	: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'*  更新履歴    : 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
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

'初期明細画面の引継ぎ項目
Dim aglngSiiresakiCd			'仕入先コード
Dim aglngEigyosyoCd				'営業所コード
Dim aglngKigyoCd				'企業コード
Dim agstrSyokuzaiCd				'食材コード
Dim aglngIrisu					'入数
Dim aglZaikoKanriTani			'在庫管理単位

'入出庫明細検索画面の引継ぎ項目
Dim agstrNyusyukkoFrom			'選択入出庫日From
Dim agstrNyusyukkoTo			'選択入出庫日To
Dim agstrSyomikigenFrom			'選択賞味期限From
Dim agstrSyomikigenTo			'選択賞味期限To
Dim agstrLotNoFrom				'選択ロット番号From
Dim agstrLotNoTo				'選択ロット番号To
Dim agstrNyusyukkoKubun			'選択入出庫区分
Dim agintHyojiTani				'選択表示単位

Dim agvalNyusyukkoDataTbl()	'対象食材ﾃﾞｰﾀ
Dim agintNyusyukkoDataCnt	'食材件数
Dim agintResultFlg			'検索結果フラグ
Dim agintError				'エラーコード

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

	'セッションチェック
	if not cfSessionChk then exit sub

	agstrPrcID = Session("PROCID")
	agstrSessionID = Session.SessionID
	agstrUserID	= Session("LogonID")
	aglngLoginKigyoCd = Session("wk_ComCD")	
	aglngLoginTenpoEigyosyoCd   = Session("Wk_BrcCd")
		
	'各変数に検索画面の選択値をセット	
	Call asSetRequestData()

	'データベース接続
	If Not cfConnectDatabase Then
		Exit Sub
	End If

	'Satus表示
	apcntStatus=20
	Call csSetPGSTATUS_H()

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
	Call asEditHTML
	Call asEditHTML2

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

	'各変数に検索画面の選択値をセット	
	agstrDateTime		= Request("hidSessionDateTime")
	aglngSiiresakiCd	= Request("hidSiiresakiCd")
	aglngEigyosyoCd		= Request("hidEigyosyoCd")
	aglngKigyoCd		= Request("hidKigyoCd")
	agstrSyokuzaiCd		= Request("hidSyokuzaiCd")
	aglngIrisu			= Request("hidIrisu")
	aglZaikoKanriTani	= Request("hidZaikoTani")
	if Request("selYear_From1") = "" then
		'照会画面からの遷移時
		agstrNyusyukkoFrom	= Request("hidYear_From") & "/" & right("0" & Request("hidMonth_From"),2)& "/" & right("0" & Request("hidDay_From"),2)
		agstrNyusyukkoTo	= "9999/99/99"
		agstrSyomikigenFrom	= "0000/00/00"
		agstrSyomikigenTo	= "9999/99/99"
		agstrLotNoFrom		= ""
		agstrLotNoTo		= ""
		agstrNyusyukkoKubun = ""
		agintHyojiTani		= "1"
		
	else
		'検索ボタン押下時
		agstrNyusyukkoFrom	= Request("selYear_From1") & "/" & right("0" & Request("selMonth_From1"),2)& "/" & right("0" & Request("selDay_From1"),2)
		if Request("selYear_To1") = "" then
			agstrNyusyukkoTo	= "9999/99/99"
		else
			agstrNyusyukkoTo	= Request("selYear_To1") & "/" & right("0" & Request("selMonth_To1"),2)& "/" & right("0" & Request("selDay_To1"),2)
		end if
		if Request("selYear_From2") = "" then
			agstrSyomikigenFrom	= "0000/00/00"
		else
			agstrSyomikigenFrom	= Request("selYear_From2") & "/" & right("0" & Request("selMonth_From2"),2)& "/" & right("0" & Request("selDay_From2"),2)
		end if
		if Request("selYear_To2") = "" then
			agstrSyomikigenTo	= "9999/99/99"
		else
			agstrSyomikigenTo	= Request("selYear_To2") & "/" & right("0" & Request("selMonth_To2"),2)& "/" & right("0" & Request("selDay_To2"),2)
		end if
		agstrLotNoFrom		= Request("txtLotNoFrom")
		agstrLotNoTo		= Request("txtLotNoTo")
		agstrNyusyukkoKubun = Request("selNyusyukkoKubun")
		agintHyojiTani		= Request("rdoHyojiTani")
	
	end if
	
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
Dim xDataCnt		'引当予定データ数
Dim xDataTbl()		'引当予定データ格納
Dim i
Dim j
Dim xIdx

	afCreateWorkTbl = False
	
on error resume next

	'----------------------------------------------------------------
	'ワークテーブル削除
	'----------------------------------------------------------------
	xTblName = "WH_卸在庫照会_入出庫明細"
	if not afDeleteWorkTbl(xTblName) then exit function
	xTblName = "WH_卸在庫照会_出荷予定引当明細"
	if not afDeleteWorkTbl(xTblName) then exit function
	
	'トランザクション開始	
	objConn.BeginTrans

	'****************************************************************
	'明細単位の場合
	'****************************************************************
	if agintHyojiTani = "0" then
		'-------------------------------------
		'理論在庫レコードをワークに登録
		'-------------------------------------
		xSql = afInsertRironZaikoWorkSql()
		objConn.execute xSql, aplngRecCnt
		if err.number <> 0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		end if
		
		'-------------------------------------
		'From日以降の入出庫明細データをワークに登録
		'-------------------------------------
		xSql = afInsertNyusyukkoMeisaiWorkSql()
		objConn.execute xSql, aplngRecCnt
		if err.number <> 0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		end if

		'-------------------------------------
		'From日以降の出荷予定データをワークに登録
		'-------------------------------------
		'各テーブルから出荷予定数量を登録
		xSql = afGetSyukkaYoteiDataSql()
		objConn.execute xSql, aplngRecCnt
		if err.number <> 0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		end if
		'納品日単位で出庫予定数量を登録
		xSql = afInsertSyukkaYoteiSql()
		objConn.execute xSql, aplngRecCnt
		if err.number <> 0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		end if

	end if

	'****************************************************************
	'賞味期限単位の場合
	'****************************************************************
	if agintHyojiTani = "1" then
		'----------------------------------------------------------------
		'賞味期限単位の在庫有りデータを取得しワークに登録
		'----------------------------------------------------------------
		xSql = afInsertSyomikigenZaikoWorkSql()
		objConn.execute xSql, aplngRecCnt
		if err.number <> 0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		end if
		xSql = afSelectNyusyukkoWorkSql()
		xResult = cfMkArraySearchData(xSql, agintNyusyukkoDataCnt, agvalNyusyukkoDataTbl, false)
		select case xResult
			case SQL_NG
				objConn.RollbackTrans
				Call csOutputLogTxt(Err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asDisplayMsg(99)
				exit function
			case SQL_DATA_NONE
				objConn.RollbackTrans
				Call asDisplayMsg(1)
				exit function
			case SQL_SUCCESS
		end select
	
		'在庫データをUpdate	
		for i = 0 to ubound(agvalNyusyukkoDataTbl, 2)
			xSql = afUpdateSyomikigenNyusyukkoSuryoSql(i)
			objConn.execute xSql, aplngRecCnt
			if err.number <> 0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
				Call asDisplayMsg(99)
				exit function
			end if
		next
		xSql = afSelectNyusyukkoWorkSql()
		xResult = cfMkArraySearchData(xSql, agintNyusyukkoDataCnt, agvalNyusyukkoDataTbl, false)
		select case xResult
			case SQL_NG
				objConn.RollbackTrans
				Call csOutputLogTxt(Err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asDisplayMsg(99)
				exit function
			case SQL_SUCCESS
		end select

		'----------------------------------------------------------------
		'出荷引当予定データ取得し、仮引当処理を実施
		'----------------------------------------------------------------
		'SQL生成
		xSql = afSelectHikiateYoteiSql()
		'SQL実行
		objConn.execute xSql, aplngRecCnt
		if err.number <> 0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		end if
	
		'SQL生成
		xSql = afSelectHikiateYoteiWorkSql()
		'検索データの取得
		xResult = cfMkArraySearchData(xSql, xDataCnt, xDataTbl, false)
		select case xResult
			case SQL_NG
				objConn.RollbackTrans
				Call csOutputLogTxt(Err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asDisplayMsg(99)
				exit function
			case SQL_DATA_NONE
				'コミット
				objConn.CommitTrans
				afCreateWorkTbl = True
				exit function
			case SQL_SUCCESS
		end select
	
		'仮引当処理実施
		Dim xRironSu		'理論在庫数
		Dim xHikiateKanoSu	'引当可能数
		Dim xHikiateZan		'引当残数
		Dim xHikiateSu		'引当数
		'まず賞味期限ごとの引当可能数を算出し、理論残 = 引当可能数にセットする
		For xIdx = 0 To Ubound(agvalNyusyukkoDataTbl,2)
			'引当可能数 = 理論残 + 入庫数 + 入庫予定数 + 入庫未確定数 + 出庫数 + 出庫予定数
			agvalNyusyukkoDataTbl(10,xIdx) = agvalNyusyukkoDataTbl(10,xIdx) _
			                                 + agvalNyusyukkoDataTbl(11,xIdx) _
			                                 + agvalNyusyukkoDataTbl(12,xIdx) _
			                                 + agvalNyusyukkoDataTbl(16,xIdx) _
			                                 - agvalNyusyukkoDataTbl(13,xIdx) _
			                                 - agvalNyusyukkoDataTbl(14,xIdx)
		Next
		for i = 0 to ubound(xDataTbl,2)
			xHikiateZan = xDataTbl(1,i)
			for j = 0 to ubound(agvalNyusyukkoDataTbl, 2)
				'引当残数 <= 0 の場合、処理抜ける
				if xHikiateZan <= 0 then exit for
				'明細ごとの引当可能数をセット
				xHikiateKanoSu = agvalNyusyukkoDataTbl(10,j)
				'引当残数>0 かつ 納品日<=出荷可能期限 かつ 引当可能数量 > 0 の場合、仮引当する
				if xHikiateZan > 0 and xDataTbl(0,i) <= agvalNyusyukkoDataTbl(15, j) and xHikiateKanoSu > 0 then
					If xHikiateZan > xHikiateKanoSu Then
					'引当残が引当可能数より多い場合
						xHikiateSu     = xHikiateKanoSu
					Else
						xHikiateSu     = xHikiateZan
					End If
					'引当残数を計算
					xHikiateZan = xHikiateZan - xHikiateSu
					'引当可能数を計算して更新
					agvalNyusyukkoDataTbl(10,j) = xHikiateKanoSu - xHikiateSu
					
					'今回引当数を出庫予定数に+Update
					xSql = afUpdateNyusyukkoHikiateYoteiSuryoSql(xHikiateSu, j)
					objConn.execute xSql, aplngRecCnt
					if err.number <> 0 then
						objConn.RollbackTrans
						call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
						Call asDisplayMsg(99)
						exit function
					end if
				end if
			next
			'引当数がまだ残っている場合は、最終ﾚｺｰﾄﾞの出荷予定数にプラスする
			if xHikiateZan > 0 then
				xSql = afUpdateNyusyukkoHikiateYoteiSuryoSql(xHikiateZan, ubound(agvalNyusyukkoDataTbl, 2))
				objConn.execute xSql, aplngRecCnt
				if err.number <> 0 then
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_nyusyukko.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
					Call asDisplayMsg(99)
					exit function
				end if
			end if
		next	
	end if

	'コミット
	objConn.CommitTrans

	afCreateWorkTbl = True
	
End Function
%>

<%
Function afGetData()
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
Dim xTbl
Dim xCnt

	afGetData = False
			   
	'SQL生成
	xSql = afSelectNyusyukkoWorkSql()
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xSql, agintNyusyukkoDataCnt, agvalNyusyukkoDataTbl, false)
	select case agintResultFlg
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetData(meisai_nyusyukko.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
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
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
%>
<body onload="" onunload="">
<center>
<!--前画面選択情報表示-->
<table align="center" width="850px" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=ZAIKO_TABLE_BORDERCOLOR%>" bordercolordark="<%=ZAIKO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ZAIKO_TABLE_BORDERCOLORLIGHT%>">
<tr height="22px">
	<td nowrap width="150px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">営業所名称</font></td>
<%	if cstr(SESSION("wk_ComType")) = CON_SIIRE then	%>
	<td nowrap width="150px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">企業名称</font></td>
<%	end if	%>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">食材コード</font></td>
	<td nowrap width="300px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">食材名称</font></td>
	<td nowrap width="150px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">規格</font></td>
</tr>
<tr height="22px">
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidEigyosyoNm")%></td>	
<%	if cstr(SESSION("wk_ComType")) = CON_SIIRE then	%>
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidKigyoNm")%></td>	
	<td align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidSyokuzaiCd")%></td>	
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidSyokuzaiNm")%></td>	
<%	else	%>
	<td align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidKigyoSyokuzaiCd")%></td>	
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidKigyoSyokuzaiNm")%></td>	
<%	end if	%>
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidKikaku")%></td>	
</tr>
</table>
<hr>
<br>
<%
End Sub
%>

<%
Sub asEditHTML2()
'************************************************************************
'*  関数名　　: Sub asEditHTML2() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xIdx
Dim xIndex
Dim xNyusyukkoKubun
Dim xRironSu
Dim xNyukoSu
Dim xNyukoYoteiSu
Dim xMikakuteiSu
Dim xSyukkoSu
Dim xSyukkoYoteiSu
Dim xHrefSyukkoSu
Dim xFieldColor
Dim xShoumiKigenText

	'javascript書出
	call asJavascript()

'HTML作成
%>
<!--入出庫明細情報表示-->
<div align="center" style="max-height:calc(100% - 2px);overflow-y:auto;">
<table align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=ZAIKO_TABLE_BORDERCOLOR%>" bordercolordark="<%=ZAIKO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ZAIKO_TABLE_BORDERCOLORLIGHT%>">
<tr height="22px">
	<td nowrap width="35px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">No</font></td>
	<td nowrap width="80px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">理論在庫数</font></td>
	<td nowrap width="160px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">ロット番号</font></td>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入出庫日付</font></td>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">賞味期限</font></td>
	<td nowrap width="90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入庫数</font></td>
	<td nowrap width="90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入庫予定数</font></td>
	<td nowrap width="90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入庫未確定数</font></td>
	<td nowrap width="90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">出庫確定数</font></td>
	<td nowrap width="90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">出庫予定数</font></td>
	<td nowrap width="50px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">単位</font></td>
	<td nowrap width="120px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入出庫区分</font></td>
</tr>
<%
'計の各値をリセット
xRironSu = 0
xNyukoSu = 0
xNyukoYoteiSu = 0
xMikakuteiSu = 0
xSyukkoSu = 0
xSyukkoYoteiSu = 0
'件数分ループ
for xIdx = 0 to ubound(agvalNyusyukkoDataTbl,2)
	if agvalNyusyukkoDataTbl(7, xIdx) = "N" then
		select case cstr(agvalNyusyukkoDataTbl(8, xIdx))
		case "0"
			xNyusyukkoKubun = "通常入庫"
		case "1"
			xNyusyukkoKubun = "引当変更入庫"
		case "2"
			xNyusyukkoKubun = "返品入庫"
		case "9"
			xNyusyukkoKubun = "その他入庫"
		case else
			xNyusyukkoKubun = "－"
		end select
	else
		select case cstr(agvalNyusyukkoDataTbl(8, xIdx))
		case "0"
			xNyusyukkoKubun = "自動引当出庫"
		case "1"
			xNyusyukkoKubun = "引当変更出庫"
		case "2"
			xNyusyukkoKubun = "メーカー返品"
		case "3"
			xNyusyukkoKubun = "廃棄"
		case "4"
			xNyusyukkoKubun = "帳残調整"
		case "9"
			xNyusyukkoKubun = "その他出庫"
		case "30"
			xNyusyukkoKubun = "（出荷予定）"
		case "99"
			xNyusyukkoKubun = "（前日理論在庫）"
		case else
			xNyusyukkoKubun = "－"
		end select
	end if

	'FieldColorの設定
	if agintHyojiTani = "0" and xIdx = 0 then
		xFieldColor = "LightYellow"
	else
		xFieldColor = ZAIKO_TABLE_FIELD
	end if
	
	'表示用賞味期限の設定
	If Cstr(agvalNyusyukkoDataTbl(5, xIdx)) = "9999/99/99" Then
		xShoumiKigenText = "賞味期限無し"
	Else
		xShoumiKigenText = agvalNyusyukkoDataTbl(5, xIdx)
	End If

	'出庫数のリンクセット(理論在庫数,ﾛｯﾄNO,入出庫日,賞味期限,入庫数,入庫予定数,出庫確定数,出庫予定数,入出庫区分,計ﾌﾗｸﾞ)
	if agintHyojiTani = "0" and xIdx = 0 then
		xHrefSyukkoSu = ""
	else
		xHrefSyukkoSu = "<a href='javascript:asSyukkaMeisai(" & _
						agvalNyusyukkoDataTbl(10, xIdx) & "," & _
						"""" & agvalNyusyukkoDataTbl(6, xIdx) & """," & _
						"""" & agvalNyusyukkoDataTbl(4, xIdx) & """," & _
						"""" & agvalNyusyukkoDataTbl(5, xIdx) & """," & _
						agvalNyusyukkoDataTbl(11, xIdx) & "," & _
						agvalNyusyukkoDataTbl(12, xIdx) & "," & _
						agvalNyusyukkoDataTbl(13, xIdx) & "," & _
						agvalNyusyukkoDataTbl(14, xIdx) & "," & _
						agvalNyusyukkoDataTbl(16, xIdx) & "," & _
						"""" & xNyusyukkoKubun & """,0);'>"
	end if
	
	'計表示用
	if xIdx = 0 or agintHyojiTani = "1" then
		xRironSU = agvalNyusyukkoDataTbl(10, xIdx)
	else
		xRironSU = xRironSU + agvalNyusyukkoDataTbl(11, xIdx-1) + agvalNyusyukkoDataTbl(12, xIdx-1) + agvalNyusyukkoDataTbl(16, xIdx-1) - agvalNyusyukkoDataTbl(13, xIdx-1) - agvalNyusyukkoDataTbl(14, xIdx-1)
	end if
	xNyukoSu = xNyukoSu + agvalNyusyukkoDataTbl(11, xIdx)
	xNyukoYoteiSu = xNyukoYoteiSu + agvalNyusyukkoDataTbl(12, xIdx)
	xMikakuteiSu = xMikakuteiSu + agvalNyusyukkoDataTbl(16, xIdx)
	xSyukkoSu = xSyukkoSu + agvalNyusyukkoDataTbl(13, xIdx)
	xSyukkoYoteiSu = xSyukkoYoteiSu + agvalNyusyukkoDataTbl(14, xIdx)
%>

<tr height="22px">
	<!-- No -->
	<td nowrap width="35px"  align="center" bgcolor="<%=xFieldColor%>"><%=xIdx+1%></font></td>
	<!-- 理論在庫数 -->
	<td nowrap width="80px"  align="right"  bgcolor="<%=xFieldColor%>"><%=formatnumber(xRironSU,3,true,false,true)%></td>
	<!-- ロット番号 -->
	<td nowrap width="160px" align="left"   bgcolor="<%=xFieldColor%>">&nbsp;<%=agvalNyusyukkoDataTbl(6, xIdx)%></td>
	<!-- 入出庫日付 -->
	<td nowrap width="100px" align="center" bgcolor="<%=xFieldColor%>">&nbsp;<%=agvalNyusyukkoDataTbl(4, xIdx)%>&nbsp;</td>
	<!-- 賞味期限 -->
	<td nowrap width="100px" align="center" bgcolor="<%=xFieldColor%>">&nbsp;<%=xHrefSyukkoSu%><%=xShoumiKigenText%></a>&nbsp;</td>
	<!-- 入庫数 -->
	<td nowrap width="90px"  align="right"  bgcolor="<%=xFieldColor%>"><%= afSetFormatNumber(agvalNyusyukkoDataTbl(11, xIdx)) %></td>
	<!-- 入庫予定数 -->
	<td nowrap width="90px"  align="right"  bgcolor="<%=xFieldColor%>"><%=afSetFormatNumber(agvalNyusyukkoDataTbl(12, xIdx))%></td>
	<!-- 入庫未確定数 -->
	<td nowrap width="90px"  align="right"  bgcolor="<%=xFieldColor%>"><%=afSetFormatNumber(agvalNyusyukkoDataTbl(16, xIdx))%></td>
	<!-- 出庫確定数 -->
	<td nowrap width="90px"  align="right"  bgcolor="<%=xFieldColor%>"><%=afSetFormatNumber(agvalNyusyukkoDataTbl(13, xIdx))%></td>
	<!-- 出庫予定数 -->
	<td nowrap width="90px"  align="right"  bgcolor="<%=xFieldColor%>"><%=afSetFormatNumber(agvalNyusyukkoDataTbl(14, xIdx))%></td>
	<!-- 単位 -->
	<td nowrap width="50px"  align="center" bgcolor="<%=xFieldColor%>"><%=Request("hidTani")%></td>
	<!-- 入出庫区分 -->
	<td nowrap width="120px" align="left"   bgcolor="<%=xFieldColor%>">&nbsp;<%=xNyusyukkoKubun%></td>
</tr>
<%
	'計用の理論在庫数
	if xIdx = ubound(agvalNyusyukkoDataTbl,2) then
		if agintHyojiTani = "0" then
		'明細単位
			xRironSU = xRironSU + agvalNyusyukkoDataTbl(11, xIdx) + agvalNyusyukkoDataTbl(12, xIdx) + agvalNyusyukkoDataTbl(16, xIdx) - agvalNyusyukkoDataTbl(13, xIdx) - agvalNyusyukkoDataTbl(14, xIdx)	
		else
		'賞味期限単位
			xRironSU = 0
			For xIndex = 0 To Ubound(agvalNyusyukkoDataTbl,2)
				xRironSU = xRironSU + agvalNyusyukkoDataTbl(10, xIndex)
			Next
		end if
	end if
next
	'出庫数のリンクセット(理論在庫数,ﾛｯﾄNO,入出庫日,賞味期限,入庫数,入庫予定数,出庫確定数,出庫予定数,入出庫区分,計ﾌﾗｸﾞ)
	xHrefSyukkoSu = "<a href='javascript:asSyukkaMeisai(" & xRironSU & ", ""－"", ""－"",""－""," & _
					xNyukoSu & "," & xNyukoYoteiSu & "," & xSyukkoSu & "," & xSyukkoYoteiSu & "," & xMikakuteiSu & ",""－"",1);'>"
%>
<tr height="22px">
	<td nowrap width="35px"  align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>">計</font></td>
	<td nowrap width="80px"  align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=formatnumber(xRironSu,3,true,false,true)%></td>
	<td nowrap width="160px" align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>">&nbsp;</td>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>">&nbsp;</td>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>">&nbsp;</td>
	<td nowrap width="90px"  align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=formatnumber(xNyukoSu,3,true,false,true)%></td>
	<td nowrap width="90px"  align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=formatnumber(xNyukoYoteiSu,3,true,false,true)%></td>
	<td nowrap width="90px"  align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=formatnumber(xMikakuteiSu,3,true,false,true)%></td>
	<td nowrap width="90px"  align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=xHrefSyukkoSu%><%=formatnumber(xSyukkoSu,3,true,false,true)%></a></td>
	<td nowrap width="90px"  align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=xHrefSyukkoSu%><%=formatnumber(xSyukkoYoteiSu,3,true,false,true)%></a></td>
	<td nowrap width="50px"  align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=Request("hidTani")%></td>
	<td nowrap width="120px" align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>">&nbsp;</td>
</tr>
</table>
</div>
</td></tr></table>
<!-- 検索ボタン押下時の引継ぎ項目 -->
<form action="meisai_nyusyukko.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!-- 引継ぎ項目 -->
	<input type="hidden" name="hidDefaultHyojiFlg" value="0">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
	<input type="hidden" name="hidSiiresakiCd" value="<%=Request("hidSiiresakiCd")%>">	
	<input type="hidden" name="hidEigyosyoCd" value="<%=Request("hidEigyosyoCd")%>">	
	<input type="hidden" name="hidEigyosyoNm" value="<%=Request("hidEigyosyoNm")%>">	
	<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">	
	<input type="hidden" name="hidKigyoNm" value="<%=Request("hidKigyoNm")%>">	
	<input type="hidden" name="hidSyokuzaiCd" value="<%=Request("hidSyokuzaiCd")%>">	
	<input type="hidden" name="hidSyokuzaiNm" value="<%=Request("hidSyokuzaiNm")%>">	
	<input type="hidden" name="hidKikaku" value="<%=Request("hidKikaku")%>">	
	<input type="hidden" name="hidTani" value="<%=Request("hidTani")%>">	
	<input type="hidden" name="hidIrisu" value="<%=Request("hidIrisu")%>">
	<input type="hidden" name="hidZaikoTani" value="<%=Request("hidZaikoTani")%>">
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">	
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">		
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidDispKensu" value="<%=Request("hidDispKensu")%>">
	<input type="hidden" name="hidYear_From" value="<%=Request("hidYear_From")%>">
	<input type="hidden" name="hidMonth_From" value="<%=Request("hidMonth_From")%>">
	<input type="hidden" name="hidDay_From" value="<%=Request("hidDay_From")%>">
	<input type="hidden" name="hidUpdPhase" value="0">
	<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
	<input type="hidden" name="hidAlertKubun" value="<%=Request("hidAlertKubun")%>">
	<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">	
	<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">	
</form>

<!-- 出荷確定、予定明細画面への引継ぎ項目 -->
<%	if Request("hidAlertKubun") = "" then	%>
<form action="default.asp"  target="_top" method="POST" name="frmSyukkaMeisai">
<%	else	%>
<form action="default_alert.asp"  target="_top" method="POST" name="frmSyukkaMeisai">
<%	end if	%>
	<input type="hidden" name="hidDefaultHyojiFlg" value="1">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSessionDateTime" value="<%=agstrDateTime%>">
	<input type="hidden" name="hidYear_From" value="<%=Request("hidYear_From")%>">	
	<input type="hidden" name="hidMonth_From" value="<%=Request("hidMonth_From")%>">	
	<input type="hidden" name="hidDay_From" value="<%=Request("hidDay_From")%>">
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">			
	<input type="hidden" name="hidSiiresakiCd" value="<%=Request("hidSiiresakiCd")%>">	
	<input type="hidden" name="hidEigyosyoCd" value="<%=Request("hidEigyosyoCd")%>">	
	<input type="hidden" name="hidEigyosyoNm" value="<%=Request("hidEigyosyoNm")%>">	
	<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">	
	<input type="hidden" name="hidKigyoNm" value="<%=Request("hidKigyoNm")%>">	
	<input type="hidden" name="hidSyokuzaiCd" value="<%=Request("hidSyokuzaiCd")%>">	
	<input type="hidden" name="hidSyokuzaiNm" value="<%=Request("hidSyokuzaiNm")%>">	
	<input type="hidden" name="hidKikaku" value="<%=Request("hidKikaku")%>">	
	<input type="hidden" name="hidTani" value="<%=Request("hidTani")%>">	
	<input type="hidden" name="hidIrisu" value="<%=Request("hidIrisu")%>">
	<input type="hidden" name="hidZaikoTani" value="<%=Request("hidZaikoTani")%>">
	<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
	<input type="hidden" name="rdoHyojiTani" value="<%=Request("rdoHyojiTani")%>">
	<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">	
	<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">	
	<input type="hidden" name="hidRironZaikoSu">
	<input type="hidden" name="hidLotNo">
	<input type="hidden" name="hidNyusyukkobi">
	<input type="hidden" name="hidSyomikigen">
	<input type="hidden" name="hidNyukoSu">
	<input type="hidden" name="hidNyukoYoteiSu">
	<input type="hidden" name="hidSyukkoSu">
	<input type="hidden" name="hidSyukkoYoteiSu">
	<input type="hidden" name="hidMikakuteiSu">
	<input type="hidden" name="hidNSKubun">
	<input type="hidden" name="hidKeiFlg">
	<input type="hidden" name="hidSelNyushukkoFrom" value="<%=agstrNyusyukkoFrom%>">
	<input type="hidden" name="hidSelNyushukkoTo"   value="<%=agstrNyusyukkoTo%>">
</form>

</center>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.document.imgModoru.removeAttribute("disabled");
	parent.fraCommand.document.imgModoru.src="../images/playback.gif";
//-->
</script>

<%
End Sub
%>

<%
Function afSetFormatNumber(vValue)
'************************************************************************
'*  関数名　　: Function afSetFormatNumber()
'*  版数　　　: 001
'*  機能概要　: 数値のﾌｫｰﾏｯﾄ(0→空白,0以外→数値のﾌｫｰﾏｯﾄを行う)
'*  引数　　　: vValue
'*  戻り値　　: ﾌｫｰﾏｯﾄ後文字列
'*  備考　　　: 
'*  更新履歴　: 2011/06/15 Rev 11.6.15 新規作成  by 神田
'************************************************************************
Dim xReturnValue

	If Trim(Cstr(vValue)) = "0" Then
		xReturnValue = "&nbsp;"
	Else
		xReturnValue = formatnumber(vValue,3,true,false,true)
	End If

	afSetFormatNumber = xReturnValue

End Function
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
	
	call asEditHTML
%>
<!-- HTML作成 -->
	<table width="100%" height="80%">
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
	parent.fraCommand.document.imgModoru.removeAttribute("disabled");
	parent.fraCommand.document.imgModoru.src="../images/playback.gif";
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
    
    history.forward();


//出荷予定･確定数量の明細画面を開く
function asSyukkaMeisai(xZaikoSu,xLotNo,xNSDate,xSyomikigen,xNyukoSu,xNyukoYoteiSu,xSyukkoSu,xSyukkoYoteiSu,xMikakuteiSu,xNSKubun,xKei)
{
	//引継ぎ項目をセット
	frmSyukkaMeisai.hidRironZaikoSu.value = xZaikoSu;
	frmSyukkaMeisai.hidLotNo.value	= xLotNo;
	frmSyukkaMeisai.hidNyusyukkobi.value = xNSDate;
	frmSyukkaMeisai.hidSyomikigen.value = xSyomikigen;
	frmSyukkaMeisai.hidNyukoSu.value = xNyukoSu;
	frmSyukkaMeisai.hidNyukoYoteiSu.value = xNyukoYoteiSu;
	frmSyukkaMeisai.hidSyukkoSu.value = xSyukkoSu;
	frmSyukkaMeisai.hidSyukkoYoteiSu.value = xSyukkoYoteiSu;
	frmSyukkaMeisai.hidMikakuteiSu.value = xMikakuteiSu;
	frmSyukkaMeisai.hidNSKubun.value = xNSKubun;
	frmSyukkaMeisai.hidKeiFlg.value	= xKei;
	frmSyukkaMeisai.submit();
}

//-->
</script>

<%
end sub
%>
