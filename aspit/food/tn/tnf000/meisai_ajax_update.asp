<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'*              : Rev 22.3.18   No.318 レスポンス改善対応（s-1144） by 川上
'************************************************************************
	'■変数宣言
	Dim aplngShiiresakiCnt				'更新対象仕入先件数
	Dim aparrShiiresakiTbl()			'更新対象仕入先配列
	Dim apintShiiresakiUpdateOtherUserCnt
	Dim aparrShiiresakiUpdateOtherUserTbl()
	Dim apintShiiresakiErrorCnt
	Dim aparrShiiresakiErrorTbl()
	Dim apintShiiresakiTimeoverCnt
	Dim aparrShiiresakiTimeoverTbl()
	Dim apintIllegalDataCnt
	Dim aparrIllegalDataTbl()
	Dim apblnExistShiiresakiKuradashi
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	aplngKigyo					= apRequestDataMap.GetLng("lngKigyo", 0)
	apintTenpo					= apRequestDataMap.GetInt("intTenpo", 0)
	apstrHacchuMotoDenpyoNo		= apRequestDataMap.GetStr("strHacchuMotoDenpyoNo")
	apintNouhinbiKubun			= apRequestDataMap.GetInt("hidNouhinbiKubun", P_CON_NOUHINBI_KUBUN_SHITEIBI)
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apintShiiresakiUpdateOtherUserCnt	= 0
	apintShiiresakiErrorCnt				= 0
	apintShiiresakiTimeoverCnt			= 0
	apintIllegalDataCnt					= 0
	apblnExistShiiresakiKuradashi		= False
	Erase aparrShiiresakiUpdateOtherUserTbl
	Erase aparrShiiresakiErrorTbl
	Erase aparrShiiresakiTimeoverTbl
	Erase aparrIllegalDataTbl
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiUpdate()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 更新対象有無チェック
	'--------------------------------------------------------
	Select Case afValidate_Exist_UpdateTarget()
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	Case SQL_DATA_NONE
		'更新対象無し
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Exit Sub
	Case Else
		'OK
	End Select
	
	'直近発注締の発注日と発注時間を取得する
	Call asGetChokkinHacchuShimeDateTime(apstrChokkinHacchuShimeDate, apstrChokkinHacchuShimeTime)
	apstrChokkinHacchuShimeWeek	= Left(WeekDayName(Weekday(apstrChokkinHacchuShimeDate)), 2)
	
	'--------------------------------------------------------
	' 更新対象仕入先リスト取得
	'--------------------------------------------------------
	If Not afSelectUpdateShiiresakiList(aplngShiiresakiCnt, aparrShiiresakiTbl) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 実テーブルの更新・削除
	'--------------------------------------------------------
	For xIdx = 0 To aplngShiiresakiCnt - 1
		objConn.BeginTrans
		If afUpdateTable(xIdx) Then
			objConn.CommitTrans
		Else
			objConn.RollbackTrans
		End If
	Next
	
	If apintNouhinbiKubun = P_CON_NOUHINBI_KUBUN_CHOKKIN Then
		'--------------------------------------------------------
		' 発注日・納品日の計算結果を再利用可能なよう保存する
		'--------------------------------------------------------
		Call afInsertCaluclateResult()
	End If
	
	'--------------------------------------------------------
	' 発注元受信伝票番号のイレギュラーデータ存在をチェック
	'--------------------------------------------------------
	Call afGetIllegalDataList()
	
End Sub


Function afUpdateTable(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : ByVal vIdx : INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngHacchusakiShiiresakiCd
	Dim xlngHacchusakiShiiresakiName
	Dim xstrHacchusakiShiiresakiCode
	Dim xstrHacchubi
	Dim xstrHacchuShimeTime
	Dim xstrNouhinbi
	Dim xintShimeKubun
	Dim xstrLastUpdateDate_HacchuData
	Dim xstrLastUpdateDate_HacchuBikou
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable = False
	
	xlngHacchusakiShiiresakiCd	 = cfTryCLng(aparrShiiresakiTbl(0, vIdx), 0)
	xstrHacchubi				 = cfTryCStr(aparrShiiresakiTbl(1, vIdx))
	xstrHacchuShimeTime			 = cfTryCStr(aparrShiiresakiTbl(2, vIdx))
	xstrNouhinbi				 = cfTryCStr(aparrShiiresakiTbl(3, vIdx))
	xintShimeKubun				 = cfTryCInt(aparrShiiresakiTbl(4, vIdx), 0)
	xlngHacchusakiShiiresakiName = cfTryCStr(aparrShiiresakiTbl(5, vIdx))
	xstrHacchusakiShiiresakiCode = cfTryCStr(aparrShiiresakiTbl(6, vIdx))
	apstrUpdateDate = cfSetDatetime()
	Call csOutputLogDebug("afUpdateTable(meisai_ajax_update.asp)", err.Description & ":xstrHacchusakiShiiresakiCode=" & (xstrHacchusakiShiiresakiCode), apblnConst_DebugMode)
	Call csOutputLogDebug("afUpdateTable(meisai_ajax_update.asp)", err.Description & ":xlngHacchusakiShiiresakiName=" & (xlngHacchusakiShiiresakiName), apblnConst_DebugMode)
	
	'締時間が過ぎていないかチェック（処理前）
	If afIsShimeZumi(xstrHacchubi, xstrHacchuShimeTime) Then
		ReDim Preserve aparrShiiresakiTimeoverTbl(apintShiiresakiTimeoverCnt)
		aparrShiiresakiTimeoverTbl(apintShiiresakiTimeoverCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiTimeoverCnt = apintShiiresakiTimeoverCnt + 1
		Exit Function
	End If
	
	'発注データ - 行ロック・排他ロック
	If Not(afLockTable_HacchuData(xlngHacchusakiShiiresakiCd, xstrLastUpdateDate_HacchuData)) Then
		ReDim Preserve aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt)
		aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiErrorCnt = apintShiiresakiErrorCnt + 1
		Exit Function
	End If
	
	'発注備考データ - 行ロック・排他ロック
	If Not(afLockTable_HacchuBikou(xlngHacchusakiShiiresakiCd, xstrLastUpdateDate_HacchuBikou)) Then
		ReDim Preserve aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt)
		aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiErrorCnt = apintShiiresakiErrorCnt + 1
		Exit Function
	End If
	
	'他ユーザにより更新が行われていないかをチェック
	Call csOutputLogDebug("afUpdateTable(meisai_ajax_update.asp)", err.Description & ":xstrLastUpdateDate_HacchuData=" & (xstrLastUpdateDate_HacchuData), apblnConst_DebugMode)
	Call csOutputLogDebug("afUpdateTable(meisai_ajax_update.asp)", err.Description & ":xstrLastUpdateDate_HacchuBikou=" & (xstrLastUpdateDate_HacchuBikou), apblnConst_DebugMode)
	Call csOutputLogDebug("afUpdateTable(meisai_ajax_update.asp)", err.Description & ":apstrWorkCreateDate=" & (apstrWorkCreateDate), apblnConst_DebugMode)
	If xstrLastUpdateDate_HacchuData > apstrWorkCreateDate Or xstrLastUpdateDate_HacchuBikou > apstrWorkCreateDate Then
		ReDim Preserve aparrShiiresakiUpdateOtherUserTbl(apintShiiresakiUpdateOtherUserCnt)
		aparrShiiresakiUpdateOtherUserTbl(apintShiiresakiUpdateOtherUserCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiUpdateOtherUserCnt = apintShiiresakiUpdateOtherUserCnt + 1
		Exit Function
	End If
	
	
	'発注データ - INSERT
	If Not(afUpdateTable_InsertHacchuData(xlngHacchusakiShiiresakiCd)) Then
		ReDim Preserve aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt)
		aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiErrorCnt = apintShiiresakiErrorCnt + 1
		Exit Function
	End If
	
	'発注データ - UPDATE
	If Not(afUpdateTable_UpdateHacchuData(xlngHacchusakiShiiresakiCd)) Then
		ReDim Preserve aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt)
		aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiErrorCnt = apintShiiresakiErrorCnt + 1
		Exit Function
	End If
	
	'発注データ - DELETE ※食材コード無しのみ
	If Not(afUpdateTable_DeleteHacchuData(xlngHacchusakiShiiresakiCd)) Then
		ReDim Preserve aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt)
		aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiErrorCnt = apintShiiresakiErrorCnt + 1
		Exit Function
	End If
	
	'発注備考データ - INSERT
	If Not(afUpdateTable_InsertHacchuBikou(xlngHacchusakiShiiresakiCd)) Then
		ReDim Preserve aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt)
		aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiErrorCnt = apintShiiresakiErrorCnt + 1
		Exit Function
	End If
	
	'発注備考データ - UPDATE
	If Not(afUpdateTable_UpdateHacchuBikou(xlngHacchusakiShiiresakiCd)) Then
		ReDim Preserve aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt)
		aparrShiiresakiErrorTbl(apintShiiresakiErrorCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiErrorCnt = apintShiiresakiErrorCnt + 1
		Exit Function
	End If
	
	'締時間が過ぎていないか再度チェック（処理後）
	If afIsShimeZumi(xstrHacchubi, xstrHacchuShimeTime) Then
		ReDim Preserve aparrShiiresakiTimeoverTbl(apintShiiresakiTimeoverCnt)
		aparrShiiresakiTimeoverTbl(apintShiiresakiTimeoverCnt) = xstrHacchusakiShiiresakiCode & " " & xlngHacchusakiShiiresakiName
		apintShiiresakiTimeoverCnt = apintShiiresakiTimeoverCnt + 1
		Exit Function
	End If
	
	If Not(apblnExistShiiresakiKuradashi) Then
		'倉出発注の存在チェック
		Select Case afExistShiiresakiKuradashi(xlngHacchusakiShiiresakiCd)
		Case SQL_NG
			If xDBResult.IsSystemRetryPossible() Then
            	apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        	Else
            	apintResultCode = G_CON_RESULT_CODE_NG
        	End If
		Case SQL_DATA_NONE
		Case Else
			apblnExistShiiresakiKuradashi = True
		End Select
	End If
	
	afUpdateTable = True
	
End Function

Function afIsShimeZumi(ByVal vstrHacchubi, ByVal vstrHacchuShimeTime)
'************************************************************************
'*  関数名      : Function afIsShimeZumi
'*  機能概要    : 締時間が過ぎていないかチェック
'*  引数        : ByVal vstrHacchubi : 発注日
'*              : ByVal vstrHacchubi : 発注日
'*  戻り値      : True:締済、False:未締
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
Dim xTime
	
	afIsShimeZumi = False
	
	xTime = Mid(cfFormatDateTime(Now), 12, 5)
	
	If vstrHacchubi = apstrChokkinHacchuShimeDate Then
		If xTime > "04:00" Then
			If vstrHacchuShimeTime > "04:00" And vstrHacchuShimeTime <= xTime Then
				afIsShimeZumi = True
			End If
		Else
			If vstrHacchuShimeTime > "04:00" Or vstrHacchuShimeTime <= xTime Then
				afIsShimeZumi = True
			End If
		End If
	ElseIf vstrHacchubi < apstrChokkinHacchuShimeDate Then
		afIsShimeZumi = True
	End If
	
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Dim xIdx
	
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		'"更新が終了しました。"
		xMessage = MSG_INF003
		If apintShiiresakiUpdateOtherUserCnt > 0 Then
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "<br>以下の仕入先は他ユーザによる更新が発生したため発注入力は出来ませんでした。"
			For xIdx = 0 To UBound(aparrShiiresakiUpdateOtherUserTbl)
				xMessage = xMessage & "<br><span class=\""ShiiresakiUpdateOtherUser\"">" & aparrShiiresakiUpdateOtherUserTbl(xIdx) & "</span>"
			Next
		End If
		If apintShiiresakiTimeoverCnt > 0 Then
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "<br>以下の仕入先は締時間を過ぎたため発注入力は出来ませんでした。"
			For xIdx = 0 To UBound(aparrShiiresakiTimeoverTbl)
				xMessage = xMessage & "<br><span class=\""ShiiresakiTimeover\"">" & aparrShiiresakiTimeoverTbl(xIdx) & "</span>"
			Next
		End If
		If apintShiiresakiErrorCnt > 0 Then
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "<br>以下の仕入先は登録中にエラーが発生したため発注入力は出来ませんでした。"
			For xIdx = 0 To UBound(aparrShiiresakiErrorTbl)
				xMessage = xMessage & "<br><span class=\""ShiiresakiError\"">" & aparrShiiresakiErrorTbl(xIdx) & "</span>"
			Next
		End If
		If apblnExistShiiresakiKuradashi Then
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "<br>倉出発注が存在します。"
			xMessage = xMessage & "<br><span id=\""idLinkDownload\"" class=\""forLinkText\"">発注データダウンロードに遷移</span>"
		End If
		If apintIllegalDataCnt > 0 Then
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "<br>以下の仕発注元伝票番号に納品日、食材が同一のデータが存在しています。"
			For xIdx = 0 To UBound(aparrIllegalDataTbl, 2)
				xMessage = xMessage & "<br><span class=\""IllegalData\"">" & cfNullToDefault(aparrIllegalDataTbl(0, xIdx), "指定無し") & "</span>"
			Next
		End If
	Case G_CON_RESULT_CODE_NO_DATA
		'"更新対象のデータがありませんでした。"
		xMessage = MSG_INF023
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>,
"strResultMessage"  : "<% = xMessage %>",
"blnShowLinkButon"  : <% = cfIIf(apblnExistShiiresakiKuradashi, "true", "false") %>
}
<%
End Sub
%>
