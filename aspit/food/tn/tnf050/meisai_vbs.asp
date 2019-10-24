<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim aplngHacchumotoShiiresakiCd     '発注元仕入先CD(中帳合)
	Dim aplngKigyoCd				    '企業CD
	Dim aplngTenpoCd                    '店舗CD
	Dim apstrShiiresakiCodeFrom		    '仕入先コード(From)
	Dim apstrShiiresakiCodeTo		    '仕入先コード(To)
	Dim apstrShiiresakiCode			    '仕入先コード(複数)
	Dim apintShiiresakiCodeMethod	    '仕入先コード(指定条件)
	Dim apstrShiiresakiName			    '仕入先名
	Dim apstrDenpyoNumberFrom		    '伝票番号(From)
	Dim apstrDenpyoNumberTo		        '伝票番号(To)
	Dim apstrDenpyoNumber			    '伝票番号(複数)
	Dim apintDenpyoNumberMethod	        '伝票番号(指定条件)
	Dim apstrShokuzaiName			    '食材名称
	Dim apdateShiteiDateFrom	        '発注日／納品日(From)
	Dim apdateShiteiDateTo  	        '発注日／納品日(To)
	Dim apintShiteiDateKubun            '指定日区分
	Dim apintDisplayCount			    '表示件数
	Dim apintDisplayOrder               '表示順
	
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------
	'【TNF050】変数初期化処理
	'--------------------------------------------------
	aplngHacchumotoShiiresakiCd = 0
	aplngKigyoCd				= 0
	aplngTenpoCd                = 0
	apstrShiiresakiCodeFrom		= ""
	apstrShiiresakiCodeTo		= ""
	apstrShiiresakiCode			= ""
	apintShiiresakiCodeMethod   = G_CON_SHITEI_METHOD_VALUE
	apstrShiiresakiName         = ""
	apstrDenpyoNumberFrom		= ""
	apstrDenpyoNumberTo		    = ""
	apstrDenpyoNumber			= ""
	apintDenpyoNumberMethod	    = G_CON_SHITEI_METHOD_VALUE
	apstrShokuzaiName			= ""
	apdateShiteiDateFrom	    = ""
	apdateShiteiDateTo  	    = ""
	apintShiteiDateKubun        = P_CON_SHITEI_DATE_HACCHU
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apintDisplayOrder           = P_CON_DISPLAY_ORDER_DENPYONUMBER
	
	
	'--------------------------------------------------
	'【TNF050】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_JUCHUKIHON_NONE
		Exit Sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExistShiiresakiHacchuKigyoList_TN(aplngLogonShiiresakiCd, apintLogonEigyoshoCd, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
		Exit sub
	End If
	
	'発注先仕入先の存在チェック
	If Not afIsExistHacchusaki() Then
		Exit sub
	End If
	
	
	
End Sub

Function afIsExistHacchusaki()
'************************************************************************
'*  関数名      : Function afIsExistHacchusaki
'*  機能概要    : M_仕入先発注_発注先選択の存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExistHacchusaki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'営業所CD:AddNumeric(3,0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistHacchusaki(function_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_HACCHUSAKI_NONE
	Case Else
		'SQL_SUCCESS
		afIsExistHacchusaki = True
	End Select
	Set xParameterList = Nothing
	
End Function

'******
'*----- Ajaxから呼び出す関数
'******

Function afUpdateWork_Search_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Search_Input
'*  機能概要    : 画面の内容をワークテーブルに反映（検索結果画面）
'*  引数        : ByVal vintMeisaiType: 明細表示タイプ
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Search_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Search_Input(meisai_vbs.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
		    If apRequestDataMap.GetInt("intChangeFlg_" & xIdx,0) = 1 Then
		    '--明細に変更があった場合のみワークテーブルを更新
			    If Not afUpdateWork_Search_Input_Sub(xIdx) Then
			        Exit Function
			    End If
			End If
		Next
	End If
	
	afUpdateWork_Search_Input = True
	
End Function


Function afUpdateWork_Search_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Search_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 検索結果明細表示時に使用
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xintMeisaiRecord
	Dim xstrInputShokuzaiCd

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Search_Input_Sub = False
	
	xstrInputShokuzaiCd		= apRequestDataMap.GetStr("strInputShokuzaiCd_" & vIdx)
    xintMeisaiRecord        = apRequestDataMap.GetInt("intRecordMeisai_" & vIdx,0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_コード無し発注照会] SET"
	xSql = xSql & " [食材CD] = ?"
	Call xParameterList.AddVarchar(xstrInputShokuzaiCd, 30)		'プロトタイプ名称, varchar(30)
	
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [表示順_明細] = ?"
	Call xParameterList.AddNumeric(xintMeisaiRecord, 8, 0)		'表示順_明細, numeric(8, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Search_Input_Sub(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Search_Input_Sub = True
	
End Function

Function afUpdateWork_Check_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Check_Input
'*  機能概要    : 画面の内容をワークテーブルに反映（確認結果画面）
'*  引数        : ByVal vintMeisaiType: 明細表示タイプ
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Check_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Check_Input(meisai_vbs.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
		    If apRequestDataMap.GetInt("intChangeFlg_" & xIdx,0) = 1 Then
		    '--明細に変更があった場合のみワークテーブルを更新
			    If Not afUpdateWork_Check_Input_Sub(xIdx) Then
			        Exit Function
			    End If
			End If
		Next
	End If
	
	afUpdateWork_Check_Input = True
	
End Function

Function afUpdateWork_Check_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Check_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 確認結果明細表示時に使用
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xintMeisaiRecord
	Dim xintUpdateFlg

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Check_Input_Sub = False
	
	xintUpdateFlg		    = apRequestDataMap.GetInt("blnUpdateFlg_" & vIdx,0)
    xintMeisaiRecord        = apRequestDataMap.GetInt("intRecordMeisai_" & vIdx,0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_コード無し発注照会] SET"
	xSql = xSql & " [更新対象フラグ] = ?"
	Call xParameterList.AddNumeric(xintUpdateFlg, 1, 0)		    '更新対象フラグ, numeric(1, 0)
	
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [表示順_確定] = ?"
	Call xParameterList.AddNumeric(xintMeisaiRecord, 8, 0)		'表示順_確定, numeric(8, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Check_Input_Sub(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Check_Input_Sub = True

End Function
%>
