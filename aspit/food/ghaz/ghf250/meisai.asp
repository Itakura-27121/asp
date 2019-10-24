<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニュー出数予測条件指定画面
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/03 Rev6.8.9 新規作成 by 安倍
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--//
	//ブラウザの戻るボタンを無効化
	history.forward();

function afRedrawCommandOK() {
	parent.fraCommand.location.href = "command.asp?hidCommandPhase=1";
}
function afRedrawCommandNone() {
	parent.fraCommand.location.href = "command.asp";
}
//-->
</script>

<%
	Dim agstrSessionId
	Dim agstrCreateTime
	' 検索用データ保持変数
	Dim agstrKigyoCd
	Dim agstrTenpoCd
	Dim agstrKikanFrom
	Dim agstrKikanTo
	Dim aglngHyoujiTani
	Dim aglngGyotai
	Dim aglngTenpo
	Dim aglngBumon
	Dim aglngMenuGroup
	Dim aglngMenuBumon
	Dim aglngMenuBunrui1
	Dim aglngMenuBunrui2
	Dim agstrMenuCodeFrom
	Dim agstrMenuCodeTo
	Dim agstrMenuName
	Dim agstrMenuKaishiDateFrom
	Dim agstrMenuKaishiDateTo
	Dim agstrMenuSyuryoDateFrom
	Dim agstrMenuSyuryoDateTo

	Dim aglngRecNum
	Dim aglngTotalData
	Dim aglngHyoujiKensu
	Dim aglngResultFlg
	Dim agstrTblData()
	Dim aglngMeisaiCnt

	Call asMain
%>

<%
Sub asMain()
	If Not cfSessionChk Then Exit Sub

	agstrSessionId = Session.SessionId
	agstrCreateTime = Request("hidCreateTime")
	aglngHyoujiKensu = Request("selHyoujiKensu")
	aglngRecNum = Request("hidRcdNum")
	aglngMeisaiCnt = Request("hidMeisaiCnt")
	' 各検索条件の値を取得
	agstrKikanFrom = Right("0000" & Request("selKikanYearFrom"), 4) & "/" & Right("00" & Request("selKikanMonthFrom"), 2) & "/" & Right("00" & Request("selKikanDayFrom"), 2)
	agstrKikanTo = Right("0000" & Request("selKikanYearTo"), 4) & "/" & Right("00" & Request("selKikanMonthTo"), 2) & "/" & Right("00" & Request("selKikanDayTo"), 2)
	agstrKigyoCd = Session("wk_ComCd")
	agstrTenpoCd = Session("wk_BrcCd")
	aglngHyoujiTani = Request("rdoHyoujiTani")
	aglngGyotai = Request("selGyotai")
	If InStr(Request("selTenpo"), "NOSELECT") <> 0 Then
		' 選択なしが含まれている場合
		aglngTenpo = 0
	Else
		aglngTenpo = Request("selTenpo")
	End If
	aglngBumon = Request("selBumon")
	aglngMenuGroup = Request("selMenuGroup")
	aglngMenuBumon = Request("selMenuBumon")
	aglngMenuBunrui1 = Request("selMenuBunrui1")
	aglngMenuBunrui2 = Request("selMenuBunrui2")
	agstrMenuCodeFrom = Request("txtMenuCodeFrom")
	agstrMenuCodeTo = Request("txtMenuCodeTo")
	agstrMenuName = Request("txtMenuName")
	agstrMenuKaishiDateFrom = right("0000" & Request("selMenuKaishiYearFrom"), 4) & "/" & right("00" & Request("selMenuKaishiMonthFrom"), 2) & "/" & right("00" & Request("selMenuKaishiDayFrom"), 2)
	agstrMenuKaishiDateTo = right("0000" & Request("selMenuKaishiYearTo"), 4) & "/" & right("00" & Request("selMenuKaishiMonthTo"), 2) & "/" & right("00" & Request("selMenuKaishiDayTo"), 2)
	agstrMenuSyuryoDateFrom = right("0000" & Request("selMenuSyuryoYearFrom"), 4) & "/" & right("00" & Request("selMenuSyuryoMonthFrom"), 2) & "/" & right("00" & Request("selMenuSyuryoDayFrom"), 2)
	agstrMenuSyuryoDateTo = right("0000" & Request("selMenuSyuryoYearTo"), 4) & "/" & right("00" & Request("selMenuSyuryoMonthTo"), 2) & "/" & right("00" & Request("selMenuSyuryoDayTo"), 2)


	If Not cfConnectDatabase Then
		Call asDisplayMsg(99)
		Exit Sub
	End If

	Select Case Request("hidCommandPhase")
		Case "1"	' 更新実行時処理
			' ワークテーブルの内容を更新
			If afUpdateWKData = False Then Exit Sub
			' 更新処理実行
			If afRunKoushin = False Then Exit Sub
			' レシピ展開Exe起動
			If afRunExe = False Then Exit Sub
			Call asLoopHTML(0)
		Case "2"	' ページ遷移実行時処理
			' ワークテーブルの内容を更新
			If afUpdateWKData = False Then Exit Sub
			' ワークテーブルから表示対象データ一覧を取得
			If afGetWKData = False Then Exit Sub
			' 明細画面を作成
			Call afCreateMeisaiHTML
		Case "3"	' 反映ボタン押下時処理
			' ワークテーブルの内容を更新
			If afUpdateWKDataOnHanei = False Then Exit Sub
			' ワークテーブルから表示対象データ一覧を取得
			If afGetWKData = False Then Exit Sub
			' 明細画面を作成
			Call afCreateMeisaiHTML
		Case "9"
			' EXEが終了したかをチェック
			If afCheckExe = False Then Exit Sub
		Case Else
			' 検索処理実行
			agstrCreateTime = cfSetDateTime()
			Call afRunKensaku()
	End Select

	Call cfCloseDatabase

End Sub
%>

<%
Function afCheckExe()
'************************************************************************
'*  関数名        : Function afCheckExe()
'*  版数　　　　　: 001
'*  機能概要　　　: EXE実行終了監視
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/08 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	afCheckExe = False

	Call asDisplayMsg(2)

	afCheckExe = True
	Exit Function
End Function
%>

<%
Function afRunExe()
'************************************************************************
'*  関数名        : Function afRunExe()
'*  版数　　　　　: 001
'*  機能概要　　　: H_食材出数予測F展開処理EXE起動
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/08 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim wshShell

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "ghp250.exe " & ASPIT_TYPE & agstrCreateTime & agstrSessionId
	Set wshShell=Nothing

	afRunExe = True
End Function
%>
<%
Function afRunKoushin()
'************************************************************************
'*  関数名        : Function afRunKoushin()
'*  版数　　　　　: 001
'*  機能概要　　　: H_ﾒﾆｭｰ出数予測F更新処理
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/08 Rev6.8.9 新規作成 by 安倍
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xSql
	Dim apstrWHDataTbl()
	Dim aplngWHDataCnt
	Dim aplngWHDataResult
	Dim apstrHDataTbl()
	Dim aplngHDataCnt
	Dim aplngHDataResult
	Dim apIdx
	Dim apstrUpdateTime
	Dim apModeSwitch
	Dim apbFlg

	afRunKoushin = False

	xSql = "select 企業CD, 店舗CD, 部門CD, ﾒﾆｭｰCD, 期間FROM, 期間TO, 日出品予測 "
	xSql = xSql & " from WH_ﾒﾆｭｰ出数予測F "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' "
	xSql = xSql & " and 作成日時 = '" & agstrCreateTime & "' "
	xSql = xSql & " and 変更ﾌﾗｸﾞ <> 0 "
	aplngWHDataResult = cfMkArraySearchData(xSql, aplngWHDataCnt, apstrWHDataTbl, false)
	Select Case aplngWHDataResult
		Case SQL_NG
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asDisplayMsg(3)
			Exit Function
	End Select

	' トランザクションを発生
	objConn.BeginTrans
	apstrUpdateTime = cfSetDatetime()

	For apIdx = 0 To aplngWHDataCnt - 1
		' 登録更新削除実行フラグを実行モードにする
		apbFlg = True

		' 更新対象データがH_ﾒﾆｭｰ出数予測Fに既に登録されているか調べる
		xSql = "select * from H_ﾒﾆｭｰ出数予測F where 企業CD = " & apstrWHDataTbl(0, apIdx)
		xSql = xSql & " and 店舗CD = " & apstrWHDataTbl(1, apIdx)
		xSql = xSql & " and 部門CD = " & apstrWHDataTbl(2, apIdx)
		xSql = xSql & " and ﾒﾆｭｰCD = '" & apstrWHDataTbl(3, apIdx) & "'"
		xSql = xSql & " and 期間FROM = '" & apstrWHDataTbl(4, apIdx) & "' "
		xSql = xSql & " and 期間TO = '" & apstrWHDataTbl(5, apIdx) & "' "
		aplngHDataResult = cfMkArraySearchData(xSql, aplngHDataCnt, apstrHDataTbl, false)
		Select Case aplngHDataResult
			Case SQL_NG
				objConn.RollbackTrans
				Call asDisplayMsg(99)
				Exit Function
			Case SQL_DATA_NONE
				' H_ﾒﾆｭｰ出数予測Fに該当データが無いので登録処理実行
				If CLng(apstrWHDataTbl(6, apIdx)) > 0 Then
					xSql = "insert into H_ﾒﾆｭｰ出数予測F ( "
					xSql = xSql & " 企業CD, 店舗CD, 部門CD, ﾒﾆｭｰCD "
					xSql = xSql & ", 期間FROM, 期間TO, 日出品予測 "
					xSql = xSql & ", ﾕｰｻﾞID, 更新日付) "
					xSql = xSql & " values ( "
					xSql = xSql & apstrWHDataTbl(0, apIdx)
					xSql = xSql & ", " & apstrWHDataTbl(1, apIdx)
					xSql = xSql & ", " & apstrWHDataTbl(2, apIdx)
					xSql = xSql & ", '" & apstrWHDataTbl(3, apIdx) & "' "
					xSql = xSql & ", '" & apstrWHDataTbl(4, apIdx) & "' "
					xSql = xSql & ", '" & apstrWHDataTbl(5, apIdx) & "' "
					xSql = xSql & ", " & apstrWHDataTbl(6, apIdx)
					xSql = xSql & ", '" & Session("LogonID") & "' "
					xSql = xSql & ", '" & apstrUpdateTime & "' ) "

					' 登録処理モード
					apModeSwitch = 0
				Else
					' 日出数予測が0なので登録対象外
					apbFlg = False
				End If
			Case SQL_SUCCESS
				If CLng(apstrWHDataTbl(6, apIdx)) = 0 Then
					' 日出品数が0なのでH_ﾒﾆｭｰ出数予測Fから該当データを削除
					xSql = "delete from H_ﾒﾆｭｰ出数予測F "
					xSql = xSql & " where 企業CD = " & apstrWHDataTbl(0, apIdx)
					xSql = xSql & " and 店舗CD = " & apstrWHDataTbl(1, apIdx)
					xSql = xSql & " and 部門CD = " & apstrWHDataTbl(2, apIdx)
					xSql = xSql & " and ﾒﾆｭｰCD = '" & apstrWHDataTbl(3, apIdx) & "' "
					xSql = xSql & " and 期間FROM = '" & apstrWHDataTbl(4, apIdx) & "' "
					xSql = xSql & " and 期間TO = '" & apstrWHDataTbl(5, apIdx) & "' "

					' 削除処理モード
					apModeSwitch = 1
				Else
					' H_ﾒﾆｭｰ出数予測Fの該当データを更新
					xSql = "update H_ﾒﾆｭｰ出数予測F set "
					xSql = xSql & " 日出品予測 = " & apstrWHDataTbl(6, apIdx)
					xSql = xSql & " , ﾕｰｻﾞID = '" & Session("LogonID") & "' "
					xSql = xSql & " , 更新日付 = '" & apstrUpdateTime & "' "
					xSql = xSql & " where 企業CD = " & apstrWHDataTbl(0, apIdx)
					xSql = xSql & " and 店舗CD = " & apstrWHDataTbl(1, apIdx)
					xSql = xSql & " and 部門CD = " & apstrWHDataTbl(2, apIdx)
					xSql = xSql & " and ﾒﾆｭｰCD = '" & apstrWHDataTbl(3, apIdx) & "' "
					xSql = xSql & " and 期間FROM = '" & apstrWHDataTbl(4, apIdx) & "' "
					xSql = xSql & " and 期間TO = '" & apstrWHDataTbl(5, apIdx) & "' "

					' 更新処理モード
					apModeSwitch = 2
				End If
		End Select

		If apbFlg = True Then
			If cfExecSql(xSql) = False Then
				Select Case apModeSwitch
					Case 0
						Call asDisplayMsg(4)
					Case 1
						Call asDisplayMsg(5)
					Case 2
						Call asDisplayMsg(6)
				End Select
				objConn.RollbackTrans
				Exit Function
			End If
		End If
	Next

	objConn.CommitTrans
	afRunKoushin = True
	Exit Function
End Function
%>

<%
Function afUpdateWKData()
'************************************************************************
'*  関数名        : Function afUpdateWKData()
'*  版数　　　　　: 001
'*  機能概要　　　: WH_ﾒﾆｭｰ出数予測F更新処理
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/08 Rev6.8.9 新規作成 by 安倍
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xSql
	Dim apIdx

	afUpdateWKData = False

	For apIdx = 1 To aglngMeisaiCnt
		xSql = "update WH_ﾒﾆｭｰ出数予測F set "
		xSql = xSql & " 変更ﾌﾗｸﾞ = (case when 変更ﾌﾗｸﾞ <> 2 then case when 日出品予測 <> " & CLng(Request("txtSyuppinYosoku")(apIdx)) & " then 1 else 0 end else 2 end) "
		xSql = xSql & " , 日出品予測 = " & CLng(Request("txtSyuppinYosoku")(apIdx))
		xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' "
		xSql = xSql & " and 作成日時 = '" & agstrCreateTime & "' "
		xSql = xSql & " and 企業CD = " & agstrKigyoCd
		xSql = xSql & " and 店舗CD = " & CLng(Request("hidWKTenpoCd")(apIdx))
		xSql = xSql & " and 部門CD = " & CLng(Request("hidWKBumonCd")(apIdx))
		xSql = xSql & " and ﾒﾆｭｰCD = '" & Request("hidWKMenuCd")(apIdx) & "' "
		xSql = xSql & " and ﾒﾆｭｰ開始日 = '" & CStr(Request("hidWKMenuKaishiDate")(apIdx)) & "' "
		xSql = xSql & " and ﾒﾆｭｰ終了日 = '" & CStr(Request("hidWKMenuSyuryoDate")(apIdx)) & "' "
		xSql = xSql & " and 期間FROM = '" & CStr(Request("hidWKKikanFrom")(apIdx)) & "' "
		xSql = xSql & " and 期間TO = '" & CStr(Request("hidWKKikanTo")(apIdx)) & "' "

		If cfExecSql(xSql) = False Then
			Call asDisplayMsg(99)
			Exit Function
		End If
	Next

	afUpdateWKData = True
	Exit Function
End Function
%>

<%
Function afUpdateWKDataOnHanei()
'************************************************************************
'*  関数名        : Function afUpdateWKDataOnHanei()
'*  版数　　　　　: 001
'*  機能概要　　　: 反映ボタン押下時、WH_ﾒﾆｭｰ出数予測F更新処理
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/08 Rev6.8.9 新規作成 by 安倍
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xSql
	Dim apIdx
	Dim apAllIdx
	Dim apstrKeyCd
	Dim apbFlg

	afUpdateWKDataOnHanei = False

	If aglngHyoujiTani = 1 Then
		' 表示単位が「店舗」である場合の最初のKeyCDを作成
		apstrKeyCd = Right("00000000" & CLng(Request("hidWKTenpoCd")(1)), 8) & Right("0000" & CLng(Request("hidWKBumonCd")(1)), 4)
	Else
		' 表示単位が「メニュー」である場合の最初のKeyCDを作成
'		apstrKeyCd = Right("0000" & CLng(Request("hidWKMenuCd")(1)), 4) & Trim(CStr(Request("hidWKMenuNm")(1)))
		
		apstrKeyCd = Right("00000000000000" & Request("hidWKMenuCd")(1), 14) & Trim(CStr(Request("hidWKMenuNm")(1)))
	End If
	' ワークテーブル更新実行判定フラグをONにする
	apbFlg = True

	apAllIdx = 1
	For apIdx = 1 To aglngMeisaiCnt
		If aglngHyoujiTani = 1 Then
			' 表示単位が「店舗」である場合、keyが変わった場合にグループ単位のカウンタをインクリメント
			If CStr(apstrKeyCd) <> Right("00000000" & CLng(Request("hidWKTenpoCd")(apIdx)), 8) & Right("0000" & CLng(Request("hidWKBumonCd")(apIdx)), 4) Then
				apAllIdx = apAllIdx + 1
				apbFlg = True
				apstrKeyCd = Right("00000000" & CLng(Request("hidWKTenpoCd")(apIdx)), 8) & Right("0000" & CLng(Request("hidWKBumonCd")(apIdx)), 4)
			End If
		Else
			' 表示単位が「メニュー」である場合、keyが変わった場合にグループ単位のカウンタをインクリメント
'			If CStr(apstrKeyCd) <> Right("0000" & CLng(Request("hidWKMenuCd")(apIdx)), 4) & Trim(CStr(Request("hidWKMenuNm")(apIdx))) Then
'				apAllIdx = apAllIdx + 1
'				apbFlg = True
'				apstrKeyCd = Right("0000" & CLng(Request("hidWKMenuCd")(apIdx)), 4) & Trim(CStr(Request("hidWKMenuNm")(apIdx)))
'			End If
			
			If CStr(apstrKeyCd) <> Right("00000000000000" & Request("hidWKMenuCd")(apIdx), 14) & Trim(CStr(Request("hidWKMenuNm")(apIdx))) Then
				apAllIdx = apAllIdx + 1
				apbFlg = True
				apstrKeyCd = Right("00000000000000" & Request("hidWKMenuCd")(apIdx), 14) & Trim(CStr(Request("hidWKMenuNm")(apIdx)))
			End If
		End If

		If apbFlg = True And CStr(Request("txtSyuppinYosokuAll")(apAllIdx)) <> "" Then
			xSql = "update WH_ﾒﾆｭｰ出数予測F set "
			xSql = xSql & " 変更ﾌﾗｸﾞ = 2 "
			xSql = xSql & " , 日出品予測 = " & CLng(Request("txtSyuppinYosokuAll")(apAllIdx))
			xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' "
			xSql = xSql & " and 作成日時 = '" & agstrCreateTime & "' "
			xSql = xSql & " and 企業CD = " & agstrKigyoCd
			If aglngHyoujiTani = 1 Then
				' 表示単位が「店舗」である場合
				xSql = xSql & " and 店舗CD = " & CLng(Request("hidWKTenpoCd")(apIdx))
				xSql = xSql & " and 部門CD = " & CLng(Request("hidWKBumonCd")(apIdx))
			Else
				' 表示単位が「メニュー」である場合
				xSql = xSql & " and ﾒﾆｭｰCD = '" & Trim(CStr(Request("hidWKMenuCd")(apIdx))) & "' "
				xSql = xSql & " and ﾒﾆｭｰ名称 = '" & Trim(CStr(Request("hidWKMenuNm")(apIdx))) & "' "
			End If
''		xSql = xSql & " and ﾒﾆｭｰ開始日 = '" & CStr(Request("hidWKMenuKaishiDate")(apIdx)) & "' "
''		xSql = xSql & " and ﾒﾆｭｰ終了日 = '" & CStr(Request("hidWKMenuSyuryoDate")(apIdx)) & "' "
''		xSql = xSql & " and 期間FROM = '" & CStr(Request("hidWKKikanFrom")(apIdx)) & "' "
''		xSql = xSql & " and 期間TO = '" & CStr(Request("hidWKKikanTo")(apIdx)) & "' "

			If cfExecSql(xSql) = False Then
				Call asDisplayMsg(99)
				Exit Function
			End If
		Else
			' ワークテーブル更新実行判定フラグをOFFにする
			apbFlg = False
		End If

	Next

	afUpdateWKDataOnHanei = True
	Exit Function
End Function
%>

<%
Function afRunKensaku()
'************************************************************************
'*  関数名        : Function afRunKensaku()
'*  版数　　　　　: 001
'*  機能概要　　　: 検索処理
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/04 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim aglngResult
	Dim aglngCnt
	Dim agstrTbl

	' 店舗ﾒﾆｭｰから検索した対象データをワークテーブルに登録
	If afCreateWK = False Then Exit Function
	' ワークテーブルから表示対象データ一覧を取得
	If afGetWKData = False Then Exit Function

	' 明細画面を作成
	Call afCreateMeisaiHTML
End Function
%>

<%
Function afCreateWK()
'************************************************************************
'*  関数名        : Function afCreateWK()
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗ﾒﾆｭｰの対象データをワークテーブルに登録
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/08 Rev6.8.9 新規作成 by 安倍
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xSql
	Dim xWhere

	afCreateWK= False

	xSql = "insert into WH_ﾒﾆｭｰ出数予測F ( "
	xSql = xSql & " SESSIONID, 作成日時, 企業CD, 店舗CD, 店舗名称 "
	xSql = xSql & ", 部門CD, 部門名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称 "
	xSql = xSql & ", ﾒﾆｭｰ開始日, ﾒﾆｭｰ終了日, 期間FROM, 期間TO "
	xSql = xSql & ", 日出品予測  "
	xSql = xSql & "  ) select distinct "
	xSql = xSql & "'" & agstrSessionId & "' as SESSIONID, '" & agstrCreateTime & "' as 作成日時 "
	xSql = xSql & ", VM_店舗使用ﾒﾆｭｰ.企業CD "
	xSql = xSql & ", VM_店舗使用ﾒﾆｭｰ.店舗CD, VM_店舗使用ﾒﾆｭｰ.店舗名称 "
	xSql = xSql & ", isnull(M_部門.部門CD, 0) as 部門CD, isnull(M_部門.部門名称, '') as 部門名称 "
	xSql = xSql & ", VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD, VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ名称 "
	xSql = xSql & ", VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日, VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 "
''	xSql = xSql & ", (case when '" & agstrKikanFrom & "' <= H_ﾒﾆｭｰ出数予測F.期間FROM and H_ﾒﾆｭｰ出数予測F.期間FROM <= '" & agstrKikanTo & "' then "
	xSql = xSql & ", (case when H_ﾒﾆｭｰ出数予測F.期間FROM is not null then "
	xSql = xSql & " H_ﾒﾆｭｰ出数予測F.期間FROM else "
	xSql = xSql & " case when VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 = '0000/00/00' then '" & agstrKikanFrom & "' "
	xSql = xSql & " else case when VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 > '" & agstrKikanFrom & "' then VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 "
	xSql = xSql & " else '" & agstrKikanFrom & "' end end end) as 期間FROM "
''	xSql = xSql & ", (case when '" & agstrKikanFrom & "' <= H_ﾒﾆｭｰ出数予測F.期間TO and H_ﾒﾆｭｰ出数予測F.期間TO <= '" & agstrKikanTo & "' then "
	xSql = xSql & ",  (case when H_ﾒﾆｭｰ出数予測F.期間TO is not null then "
	xSql = xSql & " H_ﾒﾆｭｰ出数予測F.期間TO else "
	xSql = xSql & " case when VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 = '9999/99/99' then '" & agstrKikanTo & "' "
	xSql = xSql & " else case when VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 <= '" & agstrKikanTo & "' then VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 "
	xSql = xSql & " else '" & agstrKikanTo & "' end end end) as 期間TO "
	xSql = xSql & ", isnull(H_ﾒﾆｭｰ出数予測F.日出品予測,0) as 日出品予測 "
	xSql = xSql & " from VM_店舗使用ﾒﾆｭｰ inner join (select * from M_部門 where 企業CD = " & agstrKigyoCd & ") as M_部門 on "
	xSql = xSql & " VM_店舗使用ﾒﾆｭｰ.企業CD = M_部門.企業CD "
	xSql = xSql & " and VM_店舗使用ﾒﾆｭｰ.店舗CD = M_部門.店舗CD "
	xSql = xSql & " left join (select * from H_ﾒﾆｭｰ出数予測F where 企業CD = " & agstrKigyoCd
'' add-sta 2006/08/24
	xSql = xSql & " and (('" & agstrKikanFrom & "' <= 期間FROM and 期間FROM <= '" & agstrKikanTo & "') "
	xSql = xSql & " and ('" & agstrKikanFrom & "' <= 期間TO and 期間TO <= '" & agstrKikanTo & "')) "
'' add-end 2006/08/24
''	xSql = xSql & " and ('" & agstrKikanFrom & "' <= 期間FROM and 期間FROM <= '" & agstrKikanTo & "' "
''	xSql = xSql & " or '" & agstrKikanFrom & "' <= 期間TO and 期間TO <= '" & agstrKikanTo & "') "
	xSql = xSql & " ) as H_ﾒﾆｭｰ出数予測F on "
	xSql = xSql & " VM_店舗使用ﾒﾆｭｰ.企業CD = H_ﾒﾆｭｰ出数予測F.企業CD "
	xSql = xSql & " and VM_店舗使用ﾒﾆｭｰ.店舗CD = H_ﾒﾆｭｰ出数予測F.店舗CD "
	xSql = xSql & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD = H_ﾒﾆｭｰ出数予測F.ﾒﾆｭｰCD "
	xSql = xSql & " and isnull(M_部門.部門CD, 0) = isnull(H_ﾒﾆｭｰ出数予測F.部門CD, 0) "
	xSql = xSql & " and (VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 <= H_ﾒﾆｭｰ出数予測F.期間FROM and H_ﾒﾆｭｰ出数予測F.期間TO <= VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日) "
	xSql = xSql & " left join (select * from M_ﾒﾆｭｰ分類選択 where 企業CD = " & agstrKigyoCd
	xSql = xSql & " and メニュー分類区分 = 1 and Key区分 = 1) as M_ﾒﾆｭｰ分類選択1 on "
	xSql = xSql & " VM_店舗使用ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ分類選択1.企業CD "
	xSql = xSql & " and VM_店舗使用ﾒﾆｭｰ.店舗CD = M_ﾒﾆｭｰ分類選択1.KeyCD "
	xSql = xSql & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択1.ﾒﾆｭｰCD "
	xSql = xSql & " left join (select * from M_ﾒﾆｭｰ分類選択 where 企業CD = " & agstrKigyoCd
	xSql = xSql & " and メニュー分類区分 = 2 and Key区分 = 1) as M_ﾒﾆｭｰ分類選択2 on "
	xSql = xSql & " VM_店舗使用ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ分類選択2.企業CD "
	xSql = xSql & " and VM_店舗使用ﾒﾆｭｰ.店舗CD = M_ﾒﾆｭｰ分類選択2.KeyCD "
	xSql = xSql & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択2.ﾒﾆｭｰCD "
	xSql = xSql & " where VM_店舗使用ﾒﾆｭｰ.企業CD = " & agstrKigyoCd

	xWhere = ""
	If Session("wk_ComType") <> "3" Then
		' 店舗起動時
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.店舗CD = " & agstrTenpoCd
	End If
	If CLng(aglngGyotai) <> "0" Then
		' 業態が選択されている場合
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.業態CD = " & aglngGyotai
	End If
	If CStr(aglngTenpo) <> "0" Then
		' 店舗が選択されている場合
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.店舗CD in (" & aglngTenpo & ") "
	End If
	If aglngBumon <> "NOSELECT" Then
		' 部門が選択されている場合
		xWhere = xWhere & " and isnull(M_部門.部門CD, 0) = " & aglngBumon
	End If
	If aglngMenuGroup <> "NOSELECT" Then
		' メニューグループが選択されている場合
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & aglngMenuGroup
	End If
	If aglngMenuBumon <> "NOSELECT" Then
		' メニュー部門が選択されている場合
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = " & aglngMenuBumon
	End If
	If aglngMenuBunrui1 <> "NOSELECT" Then
		' メニュー分類1が選択されている場合
		xWhere = xWhere & " and isnull(M_ﾒﾆｭｰ分類選択1.ﾒﾆｭｰ分類CD, 0) = " & aglngMenuBunrui1
	End If
	If aglngMenuBunrui2 <> "NOSELECT" Then
		' メニュー分類2が選択されている場合
		xWhere = xWhere & " and isnull(M_ﾒﾆｭｰ分類選択2.ﾒﾆｭｰ分類CD, 0) = " & aglngMenuBunrui2
	End If
	' メニューコード
	If agstrMenuCodeFrom <> "" Then
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & agstrMenuCodeFrom & "'"
	End If
	If agstrMenuCodeTo <> "" Then
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & agstrMenuCodeTo & "'"
	End If
	If Trim(CStr(agstrMenuName)) <> "" Then
		' メニュー名称
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ名称 like '%" & Trim(CStr(agstrMenuName)) & "%' "
	End If
	' メニュー開始日(FROM)
	If agstrMenuKaishiDateFrom <> "0000/00/00" Then
		xWhere = xWhere & " and ('" & agstrMenuKaishiDateFrom & "' <= VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 or VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 = '0000/00/00') "
	End If
	' メニュー開始日(TO)
	If agstrMenuKaishiDateTo <> "0000/00/00" Then
		xWhere = xWhere & " and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 <= '" & agstrMenuKaishiDateTo & "' "
	End If
	' メニュー終了日(FROM)
	If agstrMenuSyuryoDateFrom <> "0000/00/00" Then
		xWhere = xWhere & " and '" & agstrMenuSyuryoDateFrom & "' <= VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 "
	End If
	' メニュー終了日(TO)
	If agstrMenuSyuryoDateTo <> "0000/00/00" Then
		xWhere = xWhere & " and (VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 <= '" & agstrMenuSyuryoDateTo & "' or VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 = '9999/99/99') "
	End If

	xSql = xSql & xWhere

	xSql = xSql & " and ((VM_店舗使用メニュー.ﾒﾆｭｰ開始日 = '0000/00/00' and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 = '9999/99/99') "
	xSql = xSql & " or (VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 = '0000/00/00' and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 >= '" & agstrKikanFrom & "') "
	xSql = xSql & " or ('" & agstrKikanFrom & "' <= VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 <= '" & agstrKikanTo & "') "
	xSql = xSql & " or (('" & agstrKikanFrom & "' >= VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 > '" & agstrKikanTo & "') "
	xSql = xSql & " or ('" & agstrKikanFrom & "' >= VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 = '9999/99/99') "
	xSql = xSql & " or ('0000/00/00' = VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 > '" & agstrKikanTo & "'))) "

	If cfExecSql(xSql) = False Then
		Call asDisplayMsg(99)
		Exit Function
	End If

	afCreateWK = True
	Exit Function
End Function
%>

<%
Function afGetWKData()
'************************************************************************
'*  関数名        : Function afGetWKData()
'*  版数　　　　　: 001
'*  機能概要　　　: ワークテーブルの登録結果から明細に出力するデータを取得
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/04 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetWKData = False

	xSql = "select 店舗CD, 店舗名称, 部門CD, 部門名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称 "
	xSql = xSql & ", ﾒﾆｭｰ開始日, ﾒﾆｭｰ終了日, 期間FROM, 期間TO, 日出品予測 "
	xSql = xSql & ", DateDiff(dd, 期間FROM, 期間TO) as 期間日数 "
	xSql = xSql & " from WH_ﾒﾆｭｰ出数予測F "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' "
	xSql = xSql & " and 作成日時 = '" & agstrCreateTime & "' "
	If CStr(aglngHyoujiTani) = "1" Then
		xSql = xSql & " order by 店舗CD, 部門CD, ﾒﾆｭｰCD, 期間FROM, 期間TO "
	Else
		xSql = xSql & " order by ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 店舗CD, 期間FROM, 期間TO "
	End If

	aglngResultFlg = cfMkSearchTbl(xSql, Request("hidKensakuHoukou"), CLng(aglngHyoujiKensu), aglngRecNum, aglngTotalData, agstrTblData, false)
	Select Case aglngResultFlg
		Case SQL_DATA_NONE
			Call asDisplayMsg(1)
			Exit Function
		Case SQL_NG
			Call asDisplayMsg(99)
			Exit Function
	End Select

	afGetWKData = True
	Exit Function
End Function
%>

<%
Function afCreateMeisaiHTML()
'************************************************************************
'*  関数名        : Function afCreateMeisaiHTML()
'*  版数　　　　　: 001
'*  機能概要　　　: 検索結果一覧明細画面を作成
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/04 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim apbNextBtn
	Dim apbPrevBtn
	Dim apstrHeadderKeyCd
	Dim apstrKikan
	Dim apIdx
	Dim apWidth1
	Dim apWidth2

	apbPrevBtn = ""
	apbNextBtn = ""
	Select Case aglngResultFlg
		Case BUTTON_NONE
			apbNextBtn = "disabled"
			apbPrevBtn = "disabled"
		Case BUTTON_BACK
			apbNextBtn = "disabled"
		Case BUTTON_BOTH
		Case BUTTON_NEXT
			apbPrevBtn = "disabled"
	End Select
	
	If CStr(aglngHyoujiTani) = "1" Then
		apWidth1 = 440
		apWidth2 = 105
	else
		apWidth1 = 400
		apWidth2 = 65
	end if
%>
<body onload="afRedrawCommandOK();afCalcSouSyuppinSu();">
	<table border="1" cellspacing="1" cellpadding="1" align="center" width="100%" height="100%"
		 bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>"
		 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>"
		 bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<table border="1" cellspacing="1" cellpadding="1" align="center" width="560px">
		<tr height="23px">
			<td nowrap width="80px" align="left" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">期間</font></td>
			<td nowrap width="480px" bgcolor="<%= ORDER_TABLE_FIELD %>">
			&nbsp;<%=Request("selKikanYearFrom")%>年<%=Request("selKikanMonthFrom")%>月<%=Request("selKikanDayFrom")%>日 <%=Request("hidKikanYoubiFrom")%>
			&nbsp;～
			&nbsp;<%=Request("selKikanYearTo")%>年<%=Request("selKikanMonthTo")%>月<%=Request("selKikanDayTo")%>日 <%=Request("hidKikanYoubiTo")%>
			</td>
		</tr>
		</table>
		<p>
		<!-- 移動用ボタン類テーブル -->
		<table border="0" cellspacing="1" cellpadding="1" align="center" width="510px">
		<tr height="23px">
			<td nowrap align="center" height="25px">
				<input type="button" value="前のデータ" id="idBtnPrev" name="btnPrev" <%= apbPrevBtn %>
					onclick="if(afCheckData() == true){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.hidCommandPhase.value=2;frmMeisai.submit();}"></td>
			<td nowrap align="center" height="25px" bgcolor="<%= ORDER_TABLE_TITLE %>">
				<font color="white">件数：</font>
				<font color="white"><strong><%= aglngTotalData %></strong></font>
				<font color="white">件 (</font>
				<select name="selPage" style="width:50px; text-align:right" onchange="if(afCheckData() == true){afMovePage(this.value);}">
<%			For apIdx = 1 To CCur((aglngTotalData + CLng(aglngHyoujiKensu) - 1) \ CLng(aglngHyoujiKensu)) %>
<%				If apIdx = (CLng(aglngRecNum) / CLng(aglngHyoujiKensu) + 1) Then %>
					<option value="<%= apIdx %>" selected><%= apIdx %></option>
<%				Else %>
					<option value="<%= apIdx %>"><%= apIdx %></option>
<%				End If %>
<%			Next %>
				</select>
				<font color="white">/ <%= (aglngTotalData + CLng(aglngHyoujiKensu) - 1) \ CLng(aglngHyoujiKensu) %> ページ) </font>
			</td>
			<td nowrap align="center" height="25px">
				<input type="button" value="次のデータ" id="idBtnNext" name="btnNext" <%= apbNextBtn %>
					onclick="if(afCheckData() == true){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidCommandPhase.value=2;frmMeisai.submit();}"></td>
		</tr>
		</table>
		<!-- 明細部分テーブル -->
		<table border="1" cellspacing="1" cellpadding="1" align="center">
		<form action="meisai.asp" method="post" name="frmMeisai" onsubmit="return false;" target="fraMeisai">
			<tr height="23px">
<%			If CStr(aglngHyoujiTani) = "1" Then %>
				<!-- 表示単位に「店舗」を選択した場合 -->
				<td width="<%=apWidth2%>px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td width="195px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
<%			Else %>
				<!-- 表示単位に「メニュー」を選択した場合 -->
				<td width="<%=apWidth2%>px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">店舗ｺｰﾄﾞ</font></td>
				<td width="195px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
<%			End If %>
				<td width="70px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ開始日</font></td>
				<td width="70px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ終了日</font></td>
				<td width="80px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">日出品予測</font></td>
				<td width="80px" align="center" bgcolor="<%= ORDER_TABLE_TITLE %>"><font color="white">総出品数</font></td>
			</tr>

<%		If CStr(aglngHyoujiTani) = "1" Then %>
<%			' 表示単位に「店舗」を選択した場合は店舗CDと部門CDをヘッダ行のKeyとする %>
<%			apstrHeadderKeyCd = Right("00000000" & agstrTblData(0, 0), 8) & Right("0000" & agstrTblData(2, 0), 4) %>
			<tr height="23px">
				<td width="<%=apWidth1%>px" colspan="4" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<%= agstrTblData(0, 0) & "：" & agstrTblData(1, 0) %>
<%			If CStr(agstrTblData(2, 0)) <> "0" Then %>
					【<%= agstrTblData(2, 0) & "：" & agstrTblData(3, 0) %>】
<%			End If %>
				</td>
<%		Else %>
<%			' 表示単位に「メニュー」を選択した場合はﾒﾆｭｰCDとﾒﾆｭｰ名称をヘッダ行のKeyとする %>
<%			apstrHeadderKeyCd = Right("0000" & agstrTblData(4, 0), 4) & Trim(CStr(agstrTblData(5, 0))) %>
			<tr height="23px">
				<td width="<%=apWidth1%>px" colspan="4" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<%= agstrTblData(4, 0) & "：" & agstrTblData(5, 0) %>
				</td>
<%		End If %>
				<!-- 一括出品予測数入力欄 -->
				<td width="80px" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<input type="text" name="txtSyuppinYosokuAll" maxlength="5" style="width:100%; text-align:right;">
				</td>
				<!-- 一括出品予測数反映ボタン -->
				<td width="80px" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<input type="button" name="btnSyuppinYosokuAll" value="反映" style="width:100%;" align="center"
						onclick="if(afCheckHanei() == true){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidRcdNum.value=frmMeisai.hidRcdNum.value - <%=CLng(aglngHyoujiKensu)%>;
								frmMeisai.hidCommandPhase.value=3;frmMeisai.submit();}">
				</td>
			</tr>

			<!-- 期間ヘッダ行を表示 -->
			<tr height="23px">
				<td width="<%=apWidth1%>px" colspan="6" border="0" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					対象期間 [<%= agstrTblData(8, 0) %>&nbsp;～&nbsp;<%= agstrTblData(9, 0) %>]
				</td>
			</tr>
			<!-- 期間のFrom～ToをKeyにする -->
<%			apstrKikan = agstrTblData(8,0) & agstrTblData(9,0) %>

<%		' 明細行数カウンタに初期値を設定 %>
<%		aglngMeisaiCnt = 0 %>
<%		For apIdx = 0 To UBound(agstrTblData, 2) %>
<%			If CStr(aglngHyoujiTani) = "1" Then %>
				<!-- 表示単位に「店舗」を選択した場合 -->
<%				If CStr(apstrHeadderKeyCd) <> CStr(Right("00000000" & agstrTblData(0, apIdx), 8) & Right("0000" & agstrTblData(2, apIdx), 4)) Then %>
<%					apstrHeadderKeyCd = Right("00000000" & agstrTblData(0, apIdx), 8) & Right("0000" & agstrTblData(2, apIdx), 4) %>
			<tr height="23px">
				<td width="<%=apWidth1%>px" colspan="4" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<%= agstrTblData(0, apIdx) & "：" & agstrTblData(1, apIdx) %>
<%					If CStr(agstrTblData(2, apIdx)) <> "0" Then %>
					【<%= agstrTblData(2, apIdx) & "：" & agstrTblData(3, apIdx) %>】
<%					End If %>
				</td>
				<!-- 一括出品予測数入力欄 -->
				<td width="80px" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<input type="text" name="txtSyuppinYosokuAll" maxlength="5" style="width:100%; text-align:right;">
				</td>
				<!-- 一括出品予測数反映ボタン -->
				<td width="80px" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<input type="button" name="btnSyuppinYosokuAll" value="反映" style="width:100%;" align="center"
						onclick="if(afCheckHanei() == true){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidRcdNum.value=frmMeisai.hidRcdNum.value - <%=CLng(aglngHyoujiKensu)%>;
								frmMeisai.hidCommandPhase.value=3;frmMeisai.submit();}">
				</td>
			</tr>
<%					apstrKikan = "" %>
<%				End If %>
<%			Else %>
				<!-- 表示単位に「メニュー」を選択した場合 -->
<%				If CStr(apstrHeadderKeyCd) <> CStr(Right("0000" & agstrTblData(4, apIdx), 4)) & Trim(CStr(agstrTblData(5, apIdx))) Then %>
<%					apstrHeadderKeyCd = Right("0000" & agstrTblData(4, apIdx), 4) & Trim(CStr(agstrTblData(5, apIdx))) %>
			<tr height="23px">
				<td width="<%=apWidth1%>px" colspan="4" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<%= agstrTblData(4, apIdx) & "：" & agstrTblData(5, apIdx) %>
				</td>
				<!-- 一括出品予測数入力欄 -->
				<td width="80px" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<input type="text" name="txtSyuppinYosokuAll" maxlength="5" style="width:100%; text-align:right;">
				</td>
				<!-- 一括出品予測数反映ボタン -->
				<td width="80px" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					<input type="button" name="btnSyuppinYosokuAll" value="反映" style="width:100%;" align="center"
						onclick="if(afCheckHanei() == true){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidRcdNum.value=frmMeisai.hidRcdNum.value - <%=CLng(aglngHyoujiKensu)%>;
								frmMeisai.hidCommandPhase.value=3;frmMeisai.submit();}">
				</td>
			</tr>
<%					apstrKikan = "" %>
<%				End If %>
<%			End If %>

<%			If apstrKikan <> agstrTblData(8, apIdx) & agstrTblData(9, apIdx) Then %>
			<!-- 期間ヘッダ行を表示 -->
			<tr height="23px">
				<td width="<%=apWidth1%>px" colspan="6" bgcolor="<%= ORDER_TABLE_BORDERCOLORLIGHT %>">
					対象期間 [<%= agstrTblData(8, apIdx) %>&nbsp;～&nbsp;<%= agstrTblData(9, apIdx) %>]
				</td>
			</tr>
			<!-- 期間のFrom～ToをKeyにする -->
<%				apstrKikan = agstrTblData(8,apIdx) & agstrTblData(9,apIdx) %>
<%			End If %>

			<tr height="23px">
<%			If CStr(aglngHyoujiTani) = "1" Then %>
				<!-- 表示単位に「店舗」を選択した場合 -->
				<td width="<%=apWidth2%>px" align="right" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<%= agstrTblData(4, apIdx) %></td>
				<td width="195px" align="left" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<%= agstrTblData(5, apIdx) %></td>
<%			Else %>
				<!-- 表示単位に「メニュー」を選択した場合 -->
				<td width="<%=apWidth2%>px" align="right" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<%= agstrTblData(0, apIdx) %></td>
				<td width="195px" align="left" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<%= agstrTblData(1, apIdx) %>
<%				If CStr(agstrTblData(2, apIdx)) <> "0" Then %>
					【<%= agstrTblData(3, apIdx) %>】
<%				End If %>
				</td>
<%			End If %>
				<td width="70px" align="center" bgcolor="<%= ORDER_TABLE_FIELD %>">
<%				If agstrTblData(6, apIdx) <> "0000/00/00" Then %>
					<%= agstrTblData(6, apIdx) %>
<%				Else %>
					&nbsp;
<%				End If %>
				</td>
				<td width="70px" align="center" bgcolor="<%= ORDER_TABLE_FIELD %>">
<%				If agstrTblData(7, apIdx) <> "9999/99/99" Then %>
					<%= agstrTblData(7, apIdx) %>
<%				Else %>
					&nbsp;
<%				End If %>
				</td>
				<td width="80px" align="right" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<input type="text" name="txtSyuppinYosoku" maxlength="5"
						style="width:100%; text-align:right;" value="<%= agstrTblData(10, apIdx) %>"
						onblur="afCalcSouSyuppinSu();">
				</td>
				<td width="80px" align="right" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<font id="idSouSyuppinSu"></font>
				</td>
				<input type="hidden" name="hidKikanNissu" value="<%= agstrTblData(11, apIdx) %>">
			</tr>
			<!-- ワーク更新用の値を保持 -->
			<input type="hidden" name="hidWKTenpoCd" value="<%= agstrTblData(0, apIdx) %>">
			<input type="hidden" name="hidWKBumonCd" value="<%= agstrTblData(2, apIdx) %>">
			<input type="hidden" name="hidWKMenuCd" value="<%= agstrTblData(4, apIdx) %>">
			<input type="hidden" name="hidWKMenuNm" value="<%= agstrTblData(5, apIdx) %>">
			<input type="hidden" name="hidWKMenuKaishiDate" value="<%= agstrTblData(6, apIdx) %>">
			<input type="hidden" name="hidWKMenuSyuryoDate" value="<%= agstrTblData(7, apIdx) %>">
			<input type="hidden" name="hidWKKikanFrom" value="<%= agstrTblData(8, apIdx) %>">
			<input type="hidden" name="hidWKKikanTo" value="<%= agstrTblData(9, apIdx) %>">
<%			' 明細カウンタをインクリメント %>
<%			aglngMeisaiCnt = aglngMeisaiCnt + 1 %>
<%		Next %>
			<input type="hidden" name="hidCreateTime" value="<%= agstrCreateTime %>">
			<input type="hidden" name="selHyoujiKensu" value="<%= aglngHyoujiKensu %>">
			<input type="hidden" name="hidRcdNum" value="<%= aglngRecNum %>">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selKikanYearFrom" value="<%= Request("selKikanYearFrom") %>">
			<input type="hidden" name="selKikanMonthFrom" value="<%= Request("selKikanMonthFrom") %>">
			<input type="hidden" name="selKikanDayFrom" value="<%= Request("selKikanDayFrom") %>">
			<input type="hidden" name="selKikanYearTo" value="<%= Request("selKikanYearTo") %>">
			<input type="hidden" name="selKikanMonthTo" value="<%= Request("selKikanMonthTo") %>">
			<input type="hidden" name="selKikanDayTo" value="<%= Request("selKikanDayTo") %>">
			<input type="hidden" name="hidKikanYoubiFrom" value="<%= Request("hidKikanYoubiFrom") %>">
			<input type="hidden" name="hidKikanYoubiTo" value="<%= Request("hidKikanYoubiTo") %>">
			<input type="hidden" name="rdoHyoujiTani" value="<%= aglngHyoujiTani %>">
			<input type="hidden" name="selGyotai" value="<%= aglngGyotai %>">
			<input type="hidden" name="selTenpo" value="<%= aglngTenpo %>">
			<input type="hidden" name="selBumon" value="<%= aglngBumon %>">
			<input type="hidden" name="selMenuGroup" value="<%= aglngMenuGroup %>">
			<input type="hidden" name="selMenuBumon" value="<%= aglngMenuBumon %>">
			<input type="hidden" name="selMenuBunrui1" value="<%= aglngMenuBunrui1 %>">
			<input type="hidden" name="selMenuBunrui2" value="<%= aglngMenuBunrui2 %>">
			<input type="hidden" name="txtMenuCodeFrom" value="<%= agstrMenuCodeFrom %>">
			<input type="hidden" name="txtMenuCodeTo" value="<%= agstrMenuCodeTo %>">
			<input type="hidden" name="txtMenuName" value="<%= agstrMenuName %>">
			<input type="hidden" name="selMenuKaishiYearFrom" value="<%= Left(agstrMenuKaishiDateFrom, 4) %>">
			<input type="hidden" name="selMenuKaishiMonthFrom" value="<%= Mid(agstrMenuKaishiDateFrom, 6, 2) %>">
			<input type="hidden" name="selMenuKaishiDayFrom" value="<%= Right(agstrMenuKaishiDateFrom, 2) %>">
			<input type="hidden" name="selMenuKaishiYearTo" value="<%= Left(agstrMenuKaishiDateTo, 4) %>">
			<input type="hidden" name="selMenuKaishiMonthTo" value="<%= Mid(agstrMenuKaishiDateTo, 6, 2) %>">
			<input type="hidden" name="selMenuKaishiDayTo" value="<%= Right(agstrMenuKaishiDateTo, 2) %>">
			<input type="hidden" name="selMenuSyuryoYearFrom" value="<%= Left(agstrMenuSyuryoDateFrom, 4) %>">
			<input type="hidden" name="selMenuSyuryoMonthFrom" value="<%= Mid(agstrMenuSyuryoDateFrom, 6, 2) %>">
			<input type="hidden" name="selMenuSyuryoDayFrom" value="<%= Right(agstrMenuSyuryoDateFrom, 2) %>">
			<input type="hidden" name="selMenuSyuryoYearTo" value="<%= Left(agstrMenuSyuryoDateTo, 4) %>">
			<input type="hidden" name="selMenuSyuryoMonthTo" value="<%= Mid(agstrMenuSyuryoDateTo, 6, 2) %>">
			<input type="hidden" name="selMenuSyuryoDayTo" value="<%= Right(agstrMenuSyuryoDateTo, 2) %>">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="hidMeisaiCnt" value="<%= aglngMeisaiCnt %>">
		</form>
		</table>
	</table>
</body>
</html>

<script language="JavaScript">
<!--//
function afMovePage(apPageNum) {
	frmMeisai.hidKensakuHoukou.value = 1;
	frmMeisai.hidRcdNum.value = <%= aglngHyoujiKensu %> * (apPageNum - 2);
	frmMeisai.hidCommandPhase.value = 2;
	frmMeisai.submit();
}
function afCalcSouSyuppinSu() {
	var apIdx

<%	If UBound(agstrTblData, 2) > 0 Then %>
	for(apIdx = 0 ; apIdx <= <%=UBound(agstrTblData, 2)%> ; apIdx++) {
		// 総出品数を計算 (日出品予測 * (期間TO - 期間FROM))
		idSouSyuppinSu[apIdx].innerText = parseInt(frmMeisai.txtSyuppinYosoku[apIdx].value) * (parseInt(frmMeisai.hidKikanNissu[apIdx].value) + 1);
	}
<%	Else %>
		idSouSyuppinSu.innerText = parseInt(frmMeisai.txtSyuppinYosoku.value) * (parseInt(frmMeisai.hidKikanNissu.value) + 1);
<%	End If %>
}
<%
	Call csFuncIsBlank()
	Call csFuncToHankaku()
	Call csFuncIsNumeric2()
%>
function afCheckData() {
	var apIdx
<%	If UBound(agstrTblData, 2) > 0 Then %>
		for(apIdx = 0 ; apIdx <= <%=UBound(agstrTblData, 2)%> ; apIdx++) {
			// 空白のみは認めない
			if(csFuncIsBlank(frmMeisai.txtSyuppinYosoku[apIdx],'日出品予測') == false){return false;}
			// 全角数字は半角数字に変換
			csFuncToHankaku(frmMeisai.txtSyuppinYosoku[apIdx]);
			// 日出品予測は数値のみ
			if(csFuncIsNumeric2(frmMeisai.txtSyuppinYosoku[apIdx], 5, 0) == false){return false;}
			// 日出品予測に負数は認めない
			if(parseInt(frmMeisai.txtSyuppinYosoku[apIdx].value) < 0){
				alert("日出品予測には負の値は設定できません");
				frmMeisai.txtSyuppinYosoku[apIdx].focus();
				return false;
			}
		}
<%	Else %>
		// 空白のみは認めない
		if(csFuncIsBlank(frmMeisai.txtSyuppinYosoku,'日出品予測') == false){return false;}
		// 全角数字は半角数字に変換
		csFuncToHankaku(frmMeisai.txtSyuppinYosoku);
		// 日出品予測は数値のみ
		if(csFuncIsNumeric2(frmMeisai.txtSyuppinYosoku, 5, 0) == false){return false;}
		// 日出品予測に負数は認めない
		if(parseInt(frmMeisai.txtSyuppinYosoku.value) < 0){
			alert("日出品予測には負の値は設定できません");
			frmMeisai.txtSyuppinYosoku.focus();
			return false;
		}
<%	End If %>
	return true;
}
function afCheckHanei() {
	var apIdx;

	if(frmMeisai.txtSyuppinYosokuAll.length > 1) {
		for(apIdx = 0 ; apIdx < frmMeisai.txtSyuppinYosokuAll.length ; apIdx++) {
			// 全角数字は半角数字に変換
			csFuncToHankaku(frmMeisai.txtSyuppinYosokuAll[apIdx]);
			if(csFuncIsNumeric2(frmMeisai.txtSyuppinYosokuAll[apIdx], 5, 0) == false){return false;}
			if(parseInt(frmMeisai.txtSyuppinYosokuAll[apIdx].value) < 0) {
				alert("日出品予測には負の値は設定できません")
				frmMeisai.txtSyuppinYosokuAll[apIdx].focus();
				return false;
			}
		}
	} else {
		// 全角数字は半角数字に変換
		csFuncToHankaku(frmMeisai.txtSyuppinYosokuAll);
		if(csFuncIsNumeric2(frmMeisai.txtSyuppinYosokuAll, 5 ,0) == false){return false;}
		if(parseInt(frmMeisai.txtSyuppinYosokuAll.value) < 0) {
			alert("日出品予測には負の値は設定できません")
			frmMeisai.txtSyuppinYosokuAll.focus();
			return false;
		}
	}
	return true;
}
//-->
</script>
<%
End Function
%>

<%
Sub asDisplayMsg(aplngMsg)
'************************************************************************
'*  関数名        : Sub asDisplayMsg()
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面表示
'*  引数          : aplngMsg: エラーナンバー
'*  戻値          : なし
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/04 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim apstrMsg

	Select Case aplngMsg
		Case 0
			apstrMsg = "テスト中"
		Case 1
			apstrMsg = "検索データがありませんでした"
		Case 2
			apstrMsg = "更新が終了しました"
		Case 3
			apstrMsg = "更新対象データがありませんでした"
		Case 4
			apstrMsg = "登録処理に失敗しました"
		Case 5
			apstrMsg = "削除処理に失敗しました"
		Case 6
			apstrMsg = "更新処理に失敗しました"
		Case Else
			apstrMsg = "データベースエラー(管理者に確認してください)"
	End Select
%>
<body onload="afRedrawCommandNone();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center" height="100%">
			<td nowrap align="center" width="100%">
				<font color="red"><strong><%= apstrMsg %><br></strong></font>
				<p></td></tr>
	</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asLoopHTML(pFlg)
'************************************************************************
'*  関数名　　: asLoopHTML 
'*  版数　　　: 001
'*  機能概要　: EXE処理中メッセージ
'*  引数　　　: pFlg: ﾒｯｾｰｼﾞ出力識別
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/06 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case cint(pFlg)
	case 0 
		xMsg="＜只今、処理中です。しばらくお待ち下さい。＞"
	end select 
	
%>
<body>
	<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=meisai.asp?hidCommandPhase=9">
	<table height="100%" width="100%"><tr valign="middle"><td align="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0"
			bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="40px" valign="middle" bgcolor="<% = ORDER_TABLE_FIELD %>">
			<td nowrap WIDTH="300px" ALIGN="center">
				<font color="red"><b><marquee><%=xMsg%></marquee></b></font>
			</td></tr>
		</table>
	</td></tr>
	</table>
</body>
<%
end Sub
%>
