<!-- configWarningDetailsSelect.asp -->
<%
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarningDetailsSelect.asp
'*  機能概要	: 勤怠ポータル（環境設定（警告詳細選択））
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 新規作成 by 藤本
'************************************************************************

Const P_CON_DISP_KENSU_INIT	= "15"

Const P_CON_RESULT_CODE_NO_PATTERN = 4	'企業変形詳細ﾊﾟﾀｰﾝなしの結果コード
Const P_CON_MSG_NO_PATTERN	= "企業変形詳細ﾊﾟﾀｰﾝの登録がありませんでした。<br>警告詳細設定にて企業変形詳細ﾊﾟﾀｰﾝを登録してください。"

Dim apRequestDataMap
Dim apintResultCode
Dim apstrLogName
Dim apintDisplayCount
Dim apstrGyotaiCd
Dim apstrKigyoCd
Dim apstrSearch_Code
Dim apstrSearch_CodeFrom
Dim apstrSearch_CodeTo
Dim apintSearch_CodeType
Dim apstrSearch_Name
Dim apstrSearch_NameType

Dim apstrWorkCreateDate
Dim apintCurrentPage
Dim apstrSourceId

Dim aplngDataCount
Dim aplngRecordCnt
Dim aparrRecordTbl()

Dim apWorkTimeWarningTbl()
Dim apWorkTimeWarningCnt

Dim apblnConst_DebugMode

Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25

apstrLogName				= SESSION("PROCID")
%>

<%
Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_search.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If( CStr(Request("selRodoJikanKeikokuKubun_" & xIdx)) <> "" AND CStr(Request("intSelectChangeFlg_" & xIdx)) = "1")Then
				If Not afUpdateWork_Input_Sub(xIdx) Then
					Exit Function
				End If
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim xParameterList
	Dim xSql
	Dim xRcdCount
	
	Dim xstrTenpoCode
	Dim xstrGyotaiCode
	Dim xstrPatternCode
	Dim xintUpdateTargetFlg
	
	afUpdateWork_Input_Sub = False
	
	xstrTenpoCode			= apRequestDataMap.GetStr("lngTenpoCd_" & vIdx)
	xstrGyotaiCode			= apRequestDataMap.GetStr("lngGyotaiCd_" & vIdx)
	xstrPatternCode			= apRequestDataMap.GetStr("selRodoJikanKeikokuKubun_" & vIdx)
	xintUpdateTargetFlg		= apRequestDataMap.GetInt("intSelectChangeFlg_" & vIdx,0)
	
	
	Set xParameterList = New ParameterList
	'SQL文
	
	xSql = ""
	xSql = xSql & "UPDATE [WM_企業変形詳細ﾊﾟﾀｰﾝ選択] SET"
	xSql = xSql & " [変形詳細ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(xstrPatternCode, 4 , 0)			'変形詳細ﾊﾟﾀｰﾝCD, varchar(30)
	xSql = xSql & ",[更新対象ﾌﾗｸﾞ] = ?"
	Call xParameterList.AddNumeric(xintUpdateTargetFlg, 1, 0)		'更新対象ﾌﾗｸﾞ, numeric(1, 0)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & " AND [業態CD] = ?"
	Call xParameterList.AddNumeric(xstrGyotaiCode, 8, 0)			'業態CD, numeric(8, 0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(xstrTenpoCode, 8, 0)				'店舗CD, numeric(8, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True

End Function
%>
