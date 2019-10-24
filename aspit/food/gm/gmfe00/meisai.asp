<%@ Language=VBScript %> <% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  版数            : 001
'*  機能概要        : 検索処理実行/検索結果一覧表示
'*  備考            :
'*  更新履歴        : 2006/12/26 Rev6.12.27 新規作成 by 安倍
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック作成支援</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	Dim aglngScreenPhase				' 処理フェーズ(1:検索実行 2:検索処理終了 9:検索エラー 10:検索処理中)
	Dim agstrSessionId
	Dim agstrSakuseiJikan
	Dim aglngResultCd			' 処理ｽﾃｰﾀｽ(0:未処理 1:処理中 2:処理済 9:エラー終了)
	Dim aglngKigyoCd
	Dim aglngShienJyouken		' 支援条件(0:入出庫実績 1:入出庫実績(理論在庫>0) 2:ﾚｼﾋﾟ登録食材 3:食材出数予測)
	Dim agstrKikanFrom			' 期間From
	Dim agstrKikanTo			' 期間To
	Dim aglngMenuKubun			' ﾒﾆｭｰ区分(0:業態 1:店舗)
	Dim agstrMenuGroup			' ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択値
	Dim agstrMenuBumon			' (店舗)ﾒﾆｭｰ部門選択値
	Dim agstrMenuBunrui1		' ﾒﾆｭｰ分類1選択値
	Dim agstrMenuBunrui2		' ﾒﾆｭｰ分類2選択値
	Dim agstrMenuCdFrom			' ﾒﾆｭｰｺｰﾄﾞFrom
	Dim agstrMenuCdTo			' ﾒﾆｭｰｺｰﾄﾞTo
	Dim agstrMenuNm				' ﾒﾆｭｰ名称
	Dim agstrBumon				' 部門
	Dim agstrShiiresaki			' 仕入先
	Dim agstrSyokuzaiDaibunrui	' 食材大分類
	Dim agstrSyokuzaiTyubunrui	' 食材中分類
	Dim aglngKensakuJyouken		' 検索条件(0:業態 1:店舗)
	Dim aglngKeyCd				' 業態CD or 店舗CD
	Dim aglngHattyuBunruiCd		' 発注分類CD
	Dim aglngHyoujiKensu		' 表示件数
	Dim aglngKensakuHoukou
	Dim aglngRcdNum				' 
	Dim agstrResultFlg
	Dim aglngMeisaiCnt

	Dim agstrOrderbook()
	Dim aglngOrderbookCnt

	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim apCnt

	' セッションチェック
	If Not cfSessionChk Then Exit Sub

	aglngScreenPhase = Request("hidScreenPhase")
	agstrSessionId = Session.SessionId
	agstrSakuseiJikan = Request("hidSakuseiJikan")
	If agstrSakuseiJikan = "" Then
		agstrSakuseiJikan = cfSetDatetime()
	End If
	aglngKigyoCd = Session("wk_ComCd")

	' 支援条件から検索条件までの検索条件選択値を取得
	aglngShienJyouken = Request("hidShienJyouken")
	agstrKikanFrom = Request("hidKikanFrom")
	agstrKikanTo = Request("hidKikanTo")
	aglngMenuKubun = Request("hidMenuKubun")
	If aglngMenuKubun = "" Then
		' 入出庫実績のときはﾒﾆｭｰ区分の値が入ってこないのでデフォルト値設定
		aglngMenuKubun = 0
	End If
	agstrMenuGroup = Request("hidMenuGroup")
	agstrMenuBumon = Request("hidMenuBumon")
	agstrMenuBunrui1 = Request("hidMenuBunrui1")
	agstrMenuBunrui2 = Request("hidMenuBunrui2")
	agstrMenuCdFrom = Request("hidMenuCdFrom")
	agstrMenuCdTo = Request("hidMenuCdTo")
	agstrMenuNm = Request("hidMenuNm")
	agstrBumon = Request("hidBumon")
	agstrShiiresaki = Request("hidShiiresaki")
	agstrSyokuzaiDaibunrui = Request("hidSyokuzaiDaibunrui")
	agstrSyokuzaiTyubunrui = Request("hidSyokuzaiTyubunrui")
	aglngKensakuJyouken = Request("hidKensakuJyouken")
	aglngKeyCd = Request("hidKeyCd")
	aglngHattyuBunruiCd = Request("hidHattyuBunruiCd")
	aglngHyoujiKensu = Request("selHyoujiKensu")
	aglngKensakuHoukou = Request("hidKensakuHoukou")
	aglngOrderbookCnt = Request("hidOrderbookCnt")
	aglngMeisaiCnt = Request("hidMeisaiCnt")
	If aglngMeisaiCnt = "" Then aglngMeisaiCnt = -1

	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.Number, Err.Description, "Error", "gmfe00")
		Exit Sub
	End If

	Select Case CStr(aglngScreenPhase)
		Case "1"		' 検索処理
			' 検索処理中メッセージ表示
			Call afProgress()
			' Exe起動(検索処理実行)
			If afRunExe = False Then
				' 起動失敗
				Exit Sub
			End If
		Case "2", "4"		' 検索処理終了 or 詳細画面閉じる時
			' チェックがされている発注分類を更新
			If CStr(aglngScreenPhase) = "2" Then
				If afUpdateWkOrderbook = False Then
					Exit Sub
				End If
			End If
			' 作成されたオーダブックの情報を取得
			If afGetOrderbook = False Then
				Exit Sub
			End If
			Call asEditHTML()
		Case "3"		' ｵｰﾀﾞﾌﾞｯｸ反映
			' チェックがされている発注分類を更新
			If afUpdateWkOrderbook = False Then
				Exit Sub
			End If

			' 操作監視履歴テーブルに開始を記録
			call cfSrchWriteLog(false, cfSetDatetime())

			objConn.BeginTrans
			' ワークからOBに反映
			apCnt = afUpdateOrderbook
			Select Case CLng(apCnt)
				Case apCnt < 0
					objConn.RollbackTrans
					' 操作監視履歴テーブルに終了を記録
					Exit Sub
				Case 0
					' 処理対象無し
					objConn.RollbackTrans
					' 操作監視履歴テーブルに終了を記録
					Exit Sub
			End Select

			objConn.CommitTrans
			' 操作監視履歴テーブルに終了を記録
			Call cfSrchWriteEndLog(false, cfSetDatetime())

			' 作成されたオーダブックの情報を取得
			If afGetOrderbook = False Then
				Exit Sub
			End If
			Call asEditHTML()

		Case "9"		' 検索処理エラー終了
			Call asEditHTML(99)
		Case "10"
			' 検索処理中チェック
			If afExeCheck = True Then
				' 処理中
				Call afProgress()
			Else
				Select Case CStr(aglngResultCd)
					Case "2"
						' 作成されたオーダブックの情報を取得
						If afGetOrderbook = False Then
							Exit Sub
						End If
						Call asEditHTML()
					Case "9"
						Call asErrorHTML(1)
					Case Else
						Call asErrorHTML(99)
				End Select
			End If
		Case Else		' その他エラー
			Call asEditHTML(99)
	End Select

	Call cfCloseDatabase()
	Exit Sub
End Sub
%>
<%
Function afRunExe()
'************************************************************************
'*  関数名      : Function afRunExe
'*  版数        : 001
'*  機能概要    : EXE処理実行
'*  引数        : 無し
'*  戻り値      : True:起動成功 False:失敗
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xWshShell
	afRunExe = False

	' WM_ｵｰﾀﾞﾌﾞｯｸ作成支援監視テーブルにレコードを登録
	If afInsertWk = False Then
		Exit Function
	End If

''	' Exeをキック
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run SERVER_EXEPATH & "gmpe00.exe " & ASPIT_TYPE & agstrSakuseiJikan & agstrSessionId
	Set xWshShell = Nothing

	afRunExe = True
	Exit Function
End Function
%>
<%
Function afInsertWk()
'************************************************************************
'*  関数名      : Function afInsertWk
'*  版数        : 001
'*  機能概要    : WM_ｵｰﾀﾞﾌﾞｯｸ作成支援監視テーブルに監視用レコードを登録
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xArray
	Dim xCount
	Dim xMenuQuery
	Dim xSyokuzaiQuery

	afInsertWk = False
	On Error Resume Next

	' 条件_ﾒﾆｭｰに登録する文字列を作成
	If CLng(aglngShienJyouken) > 1 Then
		' ﾒﾆｭｰｸﾞﾙｰﾌﾟ
		If CLng(Left(agstrMenuGroup, 4)) = 0 Then
			' 選択なしが選択されているのでﾒﾆｭｰｸﾞﾙｰﾌﾟは0
			xMenuQuery = "0"
		Else
			' 選択されたﾒﾆｭｰｸﾞﾙｰﾌﾟの数を取得
			xArray = Split(agstrMenuGroup, ",")
			xCount = UBound(xArray) + 1
			xMenuQuery = CStr(xCount) & "," & agstrMenuGroup
		End If

		' ﾒﾆｭｰ部門(or 店舗ﾒﾆｭｰ部門)
		If CLng(Left(agstrMenuBumon, 4)) = 0 Then
			' 選択なしが選択されているのでﾒﾆｭｰ部門に0を設定
			xMenuQuery = xMenuQuery & ",0"
		Else
			' 選択されたﾒﾆｭｰ部門の数を取得
			xArray = Split(agstrMenuBumon, ",")
			xCount = UBound(xArray) + 1
			xMenuQuery = xMenuQuery & "," & CStr(xCount) & "," & agstrMenuBumon
		End If

		' ﾒﾆｭｰ分類1
		If CLng(Left(agstrMenuBunrui1, 4)) = 0 Then
			' 選択なしが選択されているのでﾒﾆｭｰ分類1に0を設定
			xMenuQuery = xMenuQuery & ",0"
		Else
			' 選択されたﾒﾆｭｰ分類1の数を取得
			xArray = Split(agstrMenuBunrui1, ",")
			xCount = UBound(xArray) + 1
			xMenuQuery = xMenuQuery & "," & CStr(xCount) & "," & agstrMenuBunrui1
		End If

		' ﾒﾆｭｰ分類2
		If CLng(Left(agstrMenuBunrui2, 4)) = 0 Then
			' 選択なしが選択されているのでﾒﾆｭｰ分類2に0を設定
			xMenuQuery = xMenuQuery & ",0"
		Else
			' 選択されたﾒﾆｭｰ分類2の数を取得
			xArray = Split(agstrMenuBunrui2, ",")
			xCount = UBound(xArray) + 1
			xMenuQuery = xMenuQuery & "," & CStr(xCount) & "," & agstrMenuBunrui2
		End If
		' ﾒﾆｭｰCDFrom, To
		xMenuQuery = xMenuQuery & "," & agstrMenuCdFrom & "," & agstrMenuCdTo
		' ﾒﾆｭｰ名称
		xMenuQuery = xMenuQuery & "," & agstrMenuNm
	Else
		xMenuQuery = ""
	End If

	' 条件_食材に登録する文字列を作成
	If CLng(Left(agstrSyokuzaiDaibunrui, 4)) = 0 Then
		' 選択なしが選択されているので食材大分類は0
		xSyokuzaiQuery = "0"
	Else
		' 選択された食材大分類の数を取得
		xArray = Split(agstrSyokuzaiDaibunrui, ",")
		xCount = UBound(xArray) + 1
		xSyokuzaiQuery = CStr(xCount) & "," & agstrSyokuzaiDaibunrui
	End If
	If CLng(Left(agstrSyokuzaiTyubunrui, 4)) = 0 Then
		' 選択なしが選択されているので食材中分類は0
		xSyokuzaiQuery = xSyokuzaiQuery & ",0"
	Else
		' 選択された食材中分類の数を取得
		xArray = Split(agstrSyokuzaiTyubunrui, ",")
		xCount = UBound(xArray) + 1
		xSyokuzaiQuery = xSyokuzaiQuery & "," & CStr(xCount) & "," & agstrSyokuzaiTyubunrui
	End If

	xSql = "insert into WM_ｵｰﾀﾞﾌﾞｯｸ作成支援監視( "
	xSql = xSql & " SESSIONID, 作成日時, 企業CD "
	xSql = xSql & ", KEY区分, KEYCD, 発注分類CD, 作成支援条件区分 "
	xSql = xSql & ", 条件_期間, 条件_ﾒﾆｭｰ区分, 条件_ﾒﾆｭｰ "
	xSql = xSql & ", 条件_部門, 条件_仕入先, 条件_食材, 処理ｽﾃｰﾀｽ "
	xSql = xSql & ") values ( "
	xSql = xSql & " '" & agstrSessionId & "', '" & agstrSakuseiJikan & "' ," & aglngKigyoCd
	xSql = xSql & ", " & aglngKensakuJyouken & ", " & aglngKeyCd & ", " & aglngHattyuBunruiCd & ", " & aglngShienJyouken
	xSql = xSql & ", '" & agstrKikanFrom & agstrKikanTo & "', " & aglngMenuKubun & ", '" & xMenuQuery & "' "
	xSql = xSql & ", '" & agstrBumon & "', '" & agstrShiiresaki & "', '" & xSyokuzaiQuery & "', 0) "

	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
		Call asErrorHTML(1)
		Exit Function
	End If

	afInsertWk = True

	Exit Function
End Function
%>
<%
Function afExeCheck()
'************************************************************************
'*  関数名      : Function afExeCheck
'*  版数        : 001
'*  機能概要    : EXE処理状態監視
'*  引数        : 無し
'*  戻り値      : True:処理中 False:処理終了
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xResult

	afExeCheck = False

	xSql = "select 処理ｽﾃｰﾀｽ from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援監視 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' "
	xSql = xSql & " and 作成日時 = '" & agstrSakuseiJikan & "' "

	Select Case cfGetSearchData(xSql, xResult, false)
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	aglngResultCd = xResult
	Select Case xResult
		Case "1"		' 処理中
		Case Else		' 処理中以外
			Exit Function
	End Select

	afExeCheck = True
	Exit Function
End Function
%>
<%
Function afGetOrderbook()
'************************************************************************
'*  関数名      : Function afGetOrderbook
'*  版数        : 001
'*  機能概要    : オーダブック情報取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/10 Rev6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetOrderbook = False

''	xSql = "select SESSIONID, 作成日時, 企業CD, KEY区分, KEYCD, KEY名称, 発注分類CD, 発注分類名称"
''	xSql = xSql & ", count(企業食材CD) as 登録件数, 反映区分 "
''	xSql = xSql & " from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
''	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
''	xSql = xSql & " and 選択 = 1 "
''	xSql = xSql & " group by SESSIONID, 作成日時, 企業CD, KEY区分, KEYCD, KEY名称, 発注分類CD, 発注分類名称, 反映区分"
''	xSql = xSql & " order by KEYCD, 発注分類CD "
	xSql = "select WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.SESSIONID, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.作成日時, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.企業CD "
	xSql = xSql & ", WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEY区分, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEYCD, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEY名称 "
	xSql = xSql & ", WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.発注分類CD, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.発注分類名称 "
	xSql = xSql & ", isnull(DMY.登録件数, 0), WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.反映区分, sum(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.現選択) "
	xSql = xSql & " from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 left join ( "
	xSql = xSql & " select SESSIONID, 作成日時, 企業CD, KEY区分, KEYCD, KEY名称, 発注分類CD, 発注分類名称, count(企業食材CD) as 登録件数, 反映区分 "
	xSql = xSql & " from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' and 選択 = 1 "
	xSql = xSql & " group by SESSIONID, 作成日時, 企業CD, KEY区分, KEYCD, KEY名称, 発注分類CD, 発注分類名称, 反映区分 "
	xSql = xSql & ") as DMY on "
	xSql = xSql & " WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.SESSIONID = DMY.SESSIONID and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.作成日時 = DMY.作成日時 "
	xSql = xSql & " and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.企業CD = DMY.企業CD and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEYCD = DMY.KEYCD "
	xSql = xSql & " and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEY名称 = DMY.KEY名称 and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.発注分類CD = DMY.発注分類CD "
	xSql = xSql & " and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.発注分類名称 = DMY.発注分類名称 and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.反映区分 = DMY.反映区分 "
	xSql = xSql & " where WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.SESSIONID = '" & agstrSessionId & "' and WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " group by WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.SESSIONID, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.作成日時, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.企業CD "
	xSql = xSql & ", WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEY区分, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEYCD, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEY名称 "
	xSql = xSql & ", WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.発注分類CD, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.発注分類名称, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.反映区分, DMY.登録件数 "
	xSql = xSql & " order by WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEYCD, WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.発注分類CD "

	' 検索開始レコード位置を取得
	aglngRcdNum = Request("hidRcdNum")
	If aglngRcdNum = "" Or IsNull(aglngRcdNum) Then
		aglngRcdNum = 0
	End If

	agstrResultFlg = cfMkSearchTbl(xSql, CInt(aglngKensakuHoukou), CInt(aglngHyoujiKensu), aglngRcdNum, aglngOrderbookCnt, agstrOrderbook, false)
	Select Case agstrResultFlg
		Case SQL_DATA_NONE
			Call asErrorHTML(2)
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
		Case Else
	End Select

	afGetOrderbook = True
	Exit Function
End Function
%>
<%
Function afUpdateWkOrderbook()
'************************************************************************
'*  関数名      : Function afUpdateWkOrderbook
'*  版数        : 001
'*  機能概要    : 選択されている発注分類に反映区分を設定
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/14 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xKubun
	afUpdateWkOrderbook = False
	On Error Resume Next

	' 選択されている発注分類に反映区分=1を設定
	For xIdx = 0 To aglngMeisaiCnt
		If Trim(CStr(Request("chkSentaku" & xIdx))) = "on" Then
			xKubun = 1
		Else
			xKubun = 0
		End If
		xSql = "update WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 set "
''		xSql = xSql & " 反映区分 = " & xKubun
		xSql = xSql & " 反映区分 = (case when " & xKubun & " = 0 then "
		xSql = xSql & " case when 反映区分 > 1 then 反映区分 - 2 else 反映区分 end "
		xSql = xSql & " else case when 反映区分 < 2 then 反映区分 + 2 else 反映区分 end "
		xSql = xSql & " end ) "
		xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
		xSql = xSql & " and 企業CD = " & aglngKigyoCd
		xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & Trim(CStr(Request("hidGyotaiTenpoCd" & xIdx)))
		xSql = xSql & " and 発注分類CD = " & Trim(CStr(Request("hidHattyuBunruiCd" & xIdx)))

		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
		End If
	Next

	afUpdateWkOrderbook = True
	Exit Function
End Function
%>
<%
Function afUpdateOrderbook()
'************************************************************************
'*  関数名      : Function afUpdateOrderbook
'*  版数        : 001
'*  機能概要    : 選択されている発注分類を更新
'*  引数        : 無し
'*  戻り値      : > 0:正常, == 0:処理対象無し, < 0:異常
'*  備考        :
'*  更新履歴    : 2007/01/14 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx

	afUpdateOrderbook = -1
	On Error Resume Next

	' 処理対象となる発注分類を取得
	xSql = "select 企業CD, KEY区分, KEYCD, 発注分類CD "
	xSql = xSql & " from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and 反映区分 > 1 "
	xSql = xSql & " group by 企業CD, KEY区分, KEYCD, 発注分類CD "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_DATA_NONE
			' 処理対象なし
			Call csOutputLogTxt(Err.Number, Err.Description & ":[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(4)
			afUpdateOrderbook = 0
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ":[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	For xIdx = 0 To xTempCnt - 1
		If CLng(xTemp(1, xIdx)) = 0 Then
			If afUpdateGyotaiOrderbook(xTemp(2, xIdx), xTemp(3, xIdx)) = False Then
				Exit Function
			End If
		Else
			If afUpdateTenpoOrderbook(xTemp(2, xIdx), xTemp(3, xIdx)) = False Then
				Exit Function
			End If
		End If
	Next

	afUpdateOrderbook = xTempCnt
	Exit Function
End Function
%>
<%
Function afUpdateGyotaiOrderbook(apKeyCd, apBunruiCd)
'************************************************************************
'*  関数名      : Function afUpdateGyotaiOrderbook
'*  版数        : 001
'*  機能概要    : 業態ｵｰﾀﾞﾌﾞｯｸ登録処理
'*  引数        : apKeyCd;業態CD　apBunruiCd:発注分類CD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx

	On Error Resume Next
	afUpdateGyotaiOrderbook = False

	' 対象ｵｰﾀﾞﾌﾞｯｸを削除
	xSql = "delete from M_業態ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and 業態CD = " & apKeyCd
	xSql = xSql & " and 発注分類CD = " & apBunruiCd
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	' 削除されたｵｰﾀﾞﾌﾞｯｸを再作成
	xSql = "select 企業食材CD, 優先順位 from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = 0 and KEYCD = " & apKeyCd & " and 発注分類CD = " & apBunruiCd
	xSql = xSql & " and 選択 = 1 "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS
			For xIdx = 0 To xTempCnt - 1
				' 対象ｵｰﾀﾞﾌﾞｯｸを登録
				xSql = "insert into M_業態ｵｰﾀﾞﾌﾞｯｸ ( "
				xSql = xSql & " 企業CD, 業態CD, 発注分類CD "
				xSql = xSql & ", 食材CD, 優先順位 "
				xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
				xSql = xSql & ") values ( "
				xSql = xSql & aglngKigyoCd & ", " & apKeyCd & ", " & apBunruiCd
				xSql = xSql & ", '" & xTemp(0, xIdx) & "', " & xTemp(1, xIdx)
				xSql = xSql & ", '" & Session("LogonID") & "', '" & cfSetDatetime() & "') ":
				objConn.Execute xSql
				If Err <> 0 Then
					Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
					Exit Function
				End If
			Next
		Case SQL_DATA_NONE
			' つき合わせた結果選択状態になっている食材は1件もない
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
	End Select

	' ワークテーブルに反映を設定
	xSql = "update WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 set "
''	xSql = xSql & " 反映区分 = 2 "
	xSql = xSql & " 反映区分 = (case when (反映区分 = 0) or (反映区分 = 2) then 反映区分 + 1 else 反映区分 end) "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = 0 and KEYCD = " & apKeyCd & " and 発注分類CD = " & apBunruiCd
''	xSql = xSql & " and 選択 = 1 "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	afUpdateGyotaiOrderbook = True
End Function
%>
<%
Function afUpdateTenpoOrderbook(apKeyCd, apBunruiCd)
'************************************************************************
'*  関数名      : Function afUpdateTenpoOrderbook
'*  版数        : 001
'*  機能概要    : ｵｰﾀﾞﾌﾞｯｸ登録処理
'*  引数        : apKeyCd;業態CD　apBunruiCd:発注分類CD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx

	On Error Resume Next
	afUpdateTenpoOrderbook = False

	' 対象ｵｰﾀﾞﾌﾞｯｸを削除
	xSql = "delete from M_ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and 店舗CD = " & apKeyCd
	xSql = xSql & " and 発注分類CD = " & apBunruiCd
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	' 削除されたｵｰﾀﾞﾌﾞｯｸを再作成
	xSql = "select 企業食材CD, 優先順位 from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = 1 and KEYCD = " & apKeyCd & "and 発注分類CD = " & apBunruiCd
	xSql = xSql & " and 選択 = 1 "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS
			For xIdx = 0 To xTempCnt - 1
				' 対象ｵｰﾀﾞﾌﾞｯｸを登録
				xSql = "insert into M_ｵｰﾀﾞﾌﾞｯｸ ( "
				xSql = xSql & " 企業CD, 店舗CD, 発注分類CD "
				xSql = xSql & ", 食材CD, 優先順位 "
				xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
				xSql = xSql & ") values ( "
				xSql = xSql & aglngKigyoCd & ", " & apKeyCd & ", " & apBunruiCd
				xSql = xSql & ", '" & xTemp(0, xIdx) & "', " & xTemp(1, xIdx)
				xSql = xSql & ", '" & Session("LogonID") & "', '" & cfSetDatetime() & "') ":
				objConn.Execute xSql
				If Err <> 0 Then
					Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
					Exit Function
				End If
			Next
		Case SQL_DATA_NONE
			' つき合わせた結果選択状態になっている食材は1件もない
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
	End Select

	' ワークテーブルに反映を設定
	xSql = "update WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 set "
''	xSql = xSql & " 反映区分 = 2 "
	xSql = xSql & " 反映区分 = (case when (反映区分 = 0) or (反映区分 = 2) then 反映区分 + 1 else 反映区分 end) "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = 1 and KEYCD = " & apKeyCd & " and 発注分類CD = " & apBunruiCd
''	xSql = xSql & " and 選択 = 1 "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	afUpdateTenpoOrderbook = True
End Function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML
'*  版数        : 001
'*  機能概要    : 表示画面HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xTitle
	Dim xItems
	Dim xIdx
	Dim xBtnHTML(1)
	Dim xBGColor
	Dim xLinkHTML

	Call csGetCookie()

	If CStr(aglngKensakuJyouken) = "1" Then
		xTitle = "店舗名"
	Else
		xTitle = "業態名"
	End If

	xBtnHTML(0) = "&nbsp;"
	xBtnHTML(1) = "&nbsp;"
	Select Case agstrResultFlg
		Case BUTTON_NEXT	' 先頭ページ
			xBtnHTML(1) = "<input type='button' name='btnNext' value='次のデータ' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();'>"
		Case BUTTON_BACK	' 最終ページ
			xBtnHTML(0) = "<input type='button' name='btnPrev' value='前のデータ' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();'>"
		Case BUTTON_BOTH
			xBtnHTML(0) = "<input type='button' name='btnPrev' value='前のデータ' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();'>"
			xBtnHTML(1) = "<input type='button' name='btnNext' value='次のデータ' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();'>"
	End Select
%>
<script language="JavaScript">
<!--//
// ページ選択セレクトボックス選択時
function afMovePage(apPage) {
	frmMeisai.hidKensakuHoukou.value = 1;
	frmMeisai.hidRcdNum.value = <%= aglngHyoujiKensu %> * (apPage - 2);
	frmMeisai.submit();
	return true;
}

var PopOrderbook;
// オーダブック詳細画面ポップアップ
function asOpenWin(apSessinId, apSakuseiDate, apKigyoCd, apKeyKubun, apKeyCd, apKeyNm, apHattyuCd, apHattyuNm, apSyokuzaiKensu) {
	var apVal;

	apVal = csGetCookie("DefaultPopHyoujiKensu");
	if(apVal == ""){apVal = 10;};

	PopOrderbook = window.open("", "PopOrderbook", "width=1000px,height=650px,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
	PopOrderbook.moveTo(0, 0);
	frmPopDefault.hidSessionId.value = apSessinId;
	frmPopDefault.hidSakuseiJikan.value = apSakuseiDate;
	frmPopDefault.hidKigyoCd.value = apKigyoCd;
	frmPopDefault.hidKensakuJyouken.value = apKeyKubun;
	frmPopDefault.hidKeyCd.value = apKeyCd;
	frmPopDefault.hidKeyNm.value = apKeyNm;
	frmPopDefault.hidHattyuBunruiCd.value = apHattyuCd;
	frmPopDefault.hidHattyuBunruiNm.value = apHattyuNm;
	frmPopDefault.hidSyokuzaiKensu.value = apSyokuzaiKensu;
	frmPopDefault.selPopHyoujiKensu.value = apVal;

	frmPopDefault.submit();
}
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (PopOrderbook==null){
		return true;
	}else{
		PopOrderbook.close();
	}
}
function asDisalbed(apMode){
	if(apMode == true) {
		parent.fraCommand.document.imgKensakuimg.disabled = true;
		parent.fraCommand.document.imgKensakuimg.src="./images/kensakujikkou_disable.gif"
		parent.fraCommand.document.imgPrintOB.disabled = true;
		parent.fraCommand.document.imgPrintOB.src="./images/obprint_disable.gif"
		parent.fraCommand.document.imgReflectOB.disabled = true;
		parent.fraCommand.document.imgReflectOB.src="./images/obhanei_disable.gif"
	} else {
		parent.fraCommand.document.imgKensakuimg.disabled = false;
		parent.fraCommand.document.imgKensakuimg.src="./images/kensakujikkou.gif"
		parent.fraCommand.document.imgPrintOB.disabled = false;
		parent.fraCommand.document.imgPrintOB.src="./images/obprint.gif"
		parent.fraCommand.document.imgReflectOB.disabled = false;
		parent.fraCommand.document.imgReflectOB.src="./images/obhanei.gif"
	}
}
//-->
</script>
	<body onload="asDisalbed(false);">
		<form name="frmMeisai" method="post" action="./meisai.asp" target="fraMeisai">
		<table width="500px" align="center" border="0" cellspacing="1" cellpadding="1"
			bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="23px" nowrap>
				<td width="100px" align="center"><%= xBtnHTML(0) %></td>
				<td>
					<table width="300px" align="center" border="1" cellspacing="1" cellpadding="1"
						bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
						bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
						bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
						<td width="300px" align="center" bgcolor=<%= MASTER_TABLE_TITLE %>>
							<font color="white">件数：</font>
							<font color="white"><strong><%= aglngOrderbookCnt %></strong></font>
							<font color="white">件 (
								<select name="selPage" style="width:50px; text-align:right;"
									onchange="afMovePage(this.value);">
<%	For xIdx = 1 To (aglngOrderbookCnt + CInt(aglngHyoujiKensu) - 1) \ CInt(aglngHyoujiKensu) %>
<%		If xIdx = CLng(aglngRcdNum) / CLng(aglngHyoujiKensu) + 1 Then %>
									<option value=<%= xIdx %> selected><%= xIdx %></option>
<%		Else %>
									<option value=<%= xIdx %>><%= xIdx %></option>
<%		End If %>
<%	Next %>
								</select>
								/ <%= (aglngOrderbookCnt + CInt(aglngHyoujiKensu) - 1) \ CInt(aglngHyoujiKensu) %>ページ)
							</font>
						</td>
					</table>
				</td>
				<td width="100px" align="center"><%= xBtnHTML(1) %></td>
			</tr>
		</table>
		<table align="center" width="900px" border="1" cellspacing="1" cellpadding="1"
			bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="23px">
				<td align="center" width="360px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white"><%= xTitle %></font></td>
				<td align="center" width="360px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">発注分類名</font></td>
				<td align="center" width="80px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">食材件数</font></td>
				<td align="center" width="50px"  bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">選択</font></td>
				<td align="center" width="50px"  bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">反映</font></td>
			</tr>
<%	For xIdx = 0 To UBound(agstrOrderbook, 2) %>
<%		xBGColor = MASTER_TABLE_FIELD %>
		<!-- リンク用の文字列を作成 -->
<%		xLinkHTML = "'" & agstrOrderbook(0,xIdx) & "','" & agstrOrderbook(1,xIdx) & "','" & agstrOrderbook(2,xIdx) & "'" %>
<%		xLinkHTML = xLinkHTML & ",'" & agstrOrderbook(3,xIdx) & "','" & agstrOrderbook(4,xIdx) & "','" & agstrOrderbook(5,xIdx) & "'" %>
<%		xLinkHTML = xLinkHTML & ",'" & agstrOrderbook(6,xIdx) & "','" & agstrOrderbook(7,xIdx) & "', '" & agstrOrderbook(10, xIdx) & "'" %>
			<tr height="23px">
				<!-- 業態名 or 店舗名 -->
				<td align="left" width="360px" bgcolor="<%= xBGColor %>">
					<a href="JavaScript:asOpenWin(<%=xLinkHTML%>);"><%= agstrOrderbook(5, xIdx)%></a>
					<input type="hidden" name="hidGyotaiTenpoCd<%=xIdx%>" value="<%=agstrOrderbook(4, xIdx)%>">
				</td>
				<!-- 発注分類名 -->
				<td align="left" width="360px" bgcolor="<%= xBGColor %>">
					<a href="JavaScript:asOpenWin(<%=xLinkHTML%>);"><%= agstrOrderbook(7, xIdx)%></a>
					<input type="hidden" name="hidHattyuBunruiCd<%=xIdx%>" value="<%=agstrOrderbook(6, xIdx)%>">
				</td>
				<!-- 食材件数 -->
				<td align="right" width="80px" bgcolor="<%= xBGColor %>"><%= agstrOrderbook(8, xIdx)%></td>
				<!-- 選択 -->
				<td align="center" width="50px"  bgcolor="<%= xBGColor %>">
<%		If CLng(agstrOrderbook(9, xIdx)) > 1 Then %>
					<input type="checkbox" name="chkSentaku<%=xIdx%>" checked></td>
<%		Else %>
					<input type="checkbox" name="chkSentaku<%=xIdx%>"></td>
<%		End If %>
				<!-- 反映 -->
				<td align="center" width="50px"  bgcolor="<%= xBGColor %>">
<%		If CLng(agstrOrderbook(9, xIdx)) = 1 Or CLng(agstrOrderbook(9, xIdx)) = 3 Then %>
					済
<%		Else %>
					&nbsp;
<%		End If %>
				</td>
			</tr>
<%	Next %>
		</table>
			<input type="hidden" name="hidScreenPhase" value="2">
			<input type="hidden" name="hidSakuseiJikan" value="<%=agstrSakuseiJikan%>">
			<input type="hidden" name="hidKensakuHoukou" value=2>
			<input type="hidden" name="hidRcdNum" value="<%= aglngRcdNum %>">
			<input type="hidden" name="selHyoujiKensu" value="<%= aglngHyoujiKensu %>">
			<input type="hidden" name="hidOrderbookCnt" value=<%=aglngOrderbookCnt%>>

			<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
			<input type="hidden" name="hidKensakuJyouken" value="<%=aglngKensakuJyouken%>">
			<input type="hidden" name="hidSyokuzaiKensu">
			<input type="hidden" name="hidMeisaiCnt" value="<%=UBound(agstrOrderbook, 2)%>">
		</form>
		<form action="popdefault.asp" method="post" name="frmPopDefault" target="PopOrderbook">
			<input type="hidden" name="selPopHyoujiKensu">
			<input type="hidden" name="hidSessionId">
			<input type="hidden" name="hidSakuseiJikan">
			<input type="hidden" name="hidKigyoCd">
			<input type="hidden" name="hidKensakuJyouken">
			<input type="hidden" name="hidKeyCd">
			<input type="hidden" name="hidKeyNm">
			<input type="hidden" name="hidHattyuBunruiCd">
			<input type="hidden" name="hidHattyuBunruiNm">
			<input type="hidden" name="hidSyokuzaiKensu">
		</form>
	</body>
<%
	Exit Sub
End Sub
%>
<%
Function afProgress()
'************************************************************************
'*  関数名      : Function afProgress
'*  版数        : 001
'*  機能概要    : 処理中メッセージ表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	xMsg = "処理中～ しばらくお待ちください"
%>
<body>
	<meta HTTP-EQUIV="refresh" CONTENT="10;URL=meisai.asp?hidScreenPhase=10&hidSakuseiJikan=<%=agstrSakuseiJikan%>
		&hidShienJyouken=<%=aglngShienJyouken%>&hidKikanFrom=<%=agstrKikanFrom%>&hidKikanTo=<%=agstrKikanTo%>&hidMenuKubun=<%=aglngMenuKubun%>
		&hidMenuGroup=<%=agstrMenuGroup%>&hidMenuBumon=<%=agstrMenuBumon%>&hidMenuBunrui1=<%=agstrMenuBunrui1%>&hidMenuBunrui2=<%=agstrMenuBunrui2%>
		&hidMenuCdFrom=<%=agstrMenuCdFrom%>&hidMenuCdTo=<%=agstrMenuCdTo%>&hidMenuNm=<%=agstrMenuNm%>&hidBumon=<%=agstrBumon%>&hidShiiresaki=<%=agstrShiiresaki%>
		&hidSyokuzaiDaibunrui=<%=agstrSyokuzaiDaibunrui%>&hidSyokuzaiTyubunrui=<%=agstrSyokuzaiTyubunrui%>&hidKensakuJyouken=<%=aglngKensakuJyouken%>
		&hidKeyCd=<%=aglngKeyCd%>&hidHattyuBunruiCd=<%=aglngHattyuBunruiCd%>&selHyoujiKensu=<%=aglngHyoujiKensu%>&hidKensakuHoukou=<%=aglngKensakuHoukou%>">
	<table width="100%" height="100%">
		<tr valign="middle">
			<td align="center">
				<table border="1" cellspacing="1" cellpadding="0"
					bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
					bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
					bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr height="40px" valign="middle" bgcolor="<%= MASTER_TABLE_FIELD %>">
						<td nowrap width="300px" align="center">
							<font color="red"><b><marquee><%= xMsg %></marquee></b></font>
						</td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</body>
<%
End Function
%>
</html>
<%
Sub asErrorHTML(apVal)
'************************************************************************
'*  関数名      : Sub asErrorHTML
'*  版数        : 001
'*  機能概要    : エラー画面表示
'*  引数        : apVal
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	Select Case apVal
		Case 1
			xMsg = "WKの作成に失敗しました"
		Case 2
			xMsg = "対象データがありません"
		Case 3
			xMsg = "登録が完了しました"
		Case 4
			xMsg = "反映対象の発注分類が1件も選択されていません"
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
%>
<script language="JavaScript">
<!--//
function asDisalbed() {
	parent.fraCommand.document.imgKensakuimg.disabled = false;
	parent.fraCommand.document.imgKensakuimg.src="./images/kensakujikkou.gif"
	parent.fraCommand.document.imgPrintOB.disabled = true;
	parent.fraCommand.document.imgPrintOB.src="./images/obprint_disable.gif"
	parent.fraCommand.document.imgReflectOB.disabled = true;
	parent.fraCommand.document.imgReflectOB.src="./images/obhanei_disable.gif"
	return true;
}
//-->
</script>

<body onload="asDisalbed();">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<td nowrap align="center">
			<center>
				<p align="center"><font color="red"><strong><%= xMsg %></strong></font></p>
			</center>
		</td>
		</table>
	</body>
</html>

<%
	Exit Sub
End Sub
%>

