<!-- kensaku_zaiko_kaiten_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_zaiko_kaiten_vbs.asp
'*  機能概要    : 「在庫回転期間」検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    


Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 「在庫回転期間」検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
        

		
End Sub


Function afGetWorkData_TenpoInfo()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Shokuzai
'*  機能概要    : 対象店舗情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
    Dim xResultCode
	
	afGetWorkData_TenpoInfo = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT "
	
	If apintShukeiFlg =	0 Then
		xSql = xSql & "  DISTINCT "
		xSql = xSql & " [店舗名称]"
		xSql = xSql & " , [部門名称]"
		xSql = xSql & " , [店舗CD]"
		xSql = xSql & " , [部門CD]"
		xSql = xSql & " FROM [WTG_在庫照会_店舗部門] AS 店舗部門"
		xSql = xSql & " WHERE 店舗部門.[SESSIONID] = ? "
		xSql = xSql & "   AND 店舗部門.[作成日時] = ? "
		xSql = xSql & "   AND 店舗部門.[サーバー名] = ? "
		Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
		Call xParameterList.AddVarchar(cfGetServerName(), 20)         'サーバー名, varchar(20)
		If apintTenpoCd <> 0 Then
			xSql = xSql & " AND 店舗部門.[店舗CD] = ? "
			Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)         '店舗CD, numeric(4,0)		
		End If
		If apintTenpoCd <> 0 Or apintBumonCd <> 0 Then
			xSql = xSql & " AND 店舗部門.[部門CD] = ? "
			Call xParameterList.AddNumeric(apintBumonCd, 4, 0)         '部門CD, numeric(4,0)	
		End If
	Else
		xSql = xSql & " [店舗名称]"
		xSql = xSql & " , [部門名称]"
		xSql = xSql & " , [店舗CD]"
		xSql = xSql & " , [部門CD]"
		xSql = xSql & " FROM [WTG_在庫照会_店舗部門] AS 店舗部門"
		xSql = xSql & " WHERE 店舗部門.[SESSIONID] = ? "
		xSql = xSql & "   AND 店舗部門.[作成日時] = ? "
		xSql = xSql & "   AND 店舗部門.[サーバー名] = ? "
		Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
		Call xParameterList.AddVarchar(cfGetServerName(), 20)         'サーバー名, varchar(20)

		xSql = xSql & " ORDER BY 店舗部門.[店舗CD] + 店舗部門.[部門CD]"
	End If
	

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintTargetTenpoCnt, xTempTbl, "afGetWorkData_TenpoInfo(kensaku_loss_rateLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If apintTargetTenpoCnt > 1 Then
			apintShukeiFlg = 1	
		Else
			apintShukeiFlg = 0
		End If
		apstrTargetTenpoName = CStr(cfNullToDefault(xTempTbl(0,0),""))
		apstrTargetBumonName = CStr(cfNullToDefault(xTempTbl(1,0),""))
		apstrTargetTenpoCD   = CLng(cfNullToDefault(xTempTbl(2,0),0))
		apstrTargetBumonCD   = CLng(cfNullToDefault(xTempTbl(3,0),0))
    Case SQL_DATA_NONE
		Erase xTempTbl
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing	
	
	afGetWorkData_TenpoInfo = True
	
End Function


Function afGetWorkData_ShokuzaiInfo()
'************************************************************************
'*  関数名      : Function afGetWorkData_ShokuzaiInfo
'*  機能概要    : 対象食材情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
    Dim xResultCode
	
	afGetWorkData_ShokuzaiInfo = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " [企業食材名称]"
	xSql = xSql & " ,[企業食材CD]"
	xSql = xSql & " FROM [WTG_在庫照会_食材] AS 食材"
	xSql = xSql & " WHERE 食材.[SESSIONID] = ? "
	xSql = xSql & "   AND 食材.[作成日時] = ? "
	xSql = xSql & "   AND 食材.[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call xParameterList.AddVarchar(cfGetServerName(), 20)         'サーバー名, varchar(20)
	If apstrKigyoShokuzaiCd <> "" And apintBackFlg = 1 Then
		xSql = xSql & " AND 食材.[企業食材CD] = ?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)         '企業食材CD, varchar(13)
	End If
	xSql = xSql & " ORDER BY 食材.[企業食材CD]"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintTargetShokuzaiCnt, xTempTbl, "afGetWorkData_TenpoInfo(kensaku_loss_rateLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If apintTargetShokuzaiCnt > 1 Then
			apintShukeiFlg = 1	
		Else
			apintShukeiFlg = 0
		End If
		apstrTargetShokuzaiName = CStr(xTempTbl(0,0))
		apstrTargetShokuzaiCd = CStr(xTempTbl(1,0))
    Case SQL_DATA_NONE
		Erase xTempTbl
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select    	
    
	Set xParameterList = Nothing	
	
	afGetWorkData_ShokuzaiInfo = True
	
End Function


Function afInsertWork_TargetTenpoBumon()
'************************************************************************
'*  関数名      : Function afInsertWork_TargetTenpoBumon
'*  機能概要    : 表示対象店舗部門を登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.7  G_在庫照会対象店舗部門Fの登録で店舗Indexを登録していた不具合を修正 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	Dim xIdx
	Dim xarrTenpoBumonTbl
    Dim xKijunTenpoCd
    xKijunTenpoCd = cfGetTenpoCd_Param(CLng(Right(SESSION("PROCID"),1)), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apintKijunTenpo, apblnConst_DebugMode)
	xarrTenpoBumonTbl = Split(apstrTargetTenpoBumonList, ",")
	
	afInsertWork_TargetTenpoBumon = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " DELETE "
	xSql = xSql & " FROM [G_在庫照会対象店舗部門F]"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND ﾕｰｻﾞID = ?"
	xSql = xSql & " AND 基準企業CD = ?"
	xSql = xSql & " AND 基準店舗CD = ?"
	xSql = xSql & " AND 基準部門CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)		'基準企業CD, numeric(8, 0)	
	Call xParameterList.AddNumeric(xKijunTenpoCd, 4, 0)		    '基準店舗CD, numeric(4, 0)	
	Call xParameterList.AddNumeric(apintKijunBumon, 4, 0)		'基準部門CD, numeric(4, 0)	

	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_TargetTenpoBumon(kensaku_zaiko_kaitenLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function    
    End If

	xParameterList.Clear

	For xIdx = 0 To UBound(xarrTenpoBumonTbl)
		'SQL文
		xSql = ""
		xSql = xSql & "INSERT INTO [G_在庫照会対象店舗部門F] ("
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[基準企業CD]"
		xSql = xSql & ",[基準店舗CD]"
		xSql = xSql & ",[基準部門CD]"
		xSql = xSql & ",[表示対象店舗CD]"
		xSql = xSql & ",[表示対象部門CD]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & " ) VALUES ( "
		xSql = xSql & " ?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID, varchar(8)
		Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)		'基準企業CD, numeric(8, 0)	
		Call xParameterList.AddNumeric(xKijunTenpoCd, 4, 0)		    '基準店舗CD, numeric(4, 0)	
		Call xParameterList.AddNumeric(apintKijunBumon, 4, 0)		'基準部門CD, numeric(4, 0)			
		Call xParameterList.AddNumeric(Left(xarrTenpoBumonTbl(xIdx),4), 4, 0)		'表示対象店舗CD, numeric(4,0)
		Call xParameterList.AddNumeric(Right(xarrTenpoBumonTbl(xIdx),4), 4, 0)		'表示対象部門CD, numeric(4,0)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付, varchar(19)
		'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_TargetTenpoBumon(kensaku_zaiko_kaitenLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		    Set xParameterList = Nothing
		    Exit Function    
        End If

		xParameterList.Clear
	Next	
	
	afInsertWork_TargetTenpoBumon = True
		
End Function


Function afGetWorkTenpoBumonInfo()
'************************************************************************
'*  関数名      : Function afGetWorkTenpoBumonInfo
'*  機能概要    : 表示対象データの店舗部門情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetWorkTenpoBumonInfo = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 店舗部門.[店舗CD] "
	xSql = xSql & ",店舗部門.[部門CD] "
	xSql = xSql & ",店舗部門.[店舗名称] "
	xSql = xSql & ",店舗部門.[部門名称] "
	xSql = xSql & " FROM [WTG_在庫照会_店舗部門] AS 店舗部門 WITH (NOLOCK)"
    xSql = xSql & "  LEFT JOIN (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apintKijunTenpo, xParameterList)
    xSql = xSql & "            ) AS WK_店舗"
    xSql = xSql & "    ON [WK_店舗].[企業CD] = 店舗部門.[企業CD]"
    xSql = xSql & "   AND [WK_店舗].[店舗CD] = 店舗部門.[店舗CD]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	
	Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call xParameterList.AddVarchar(cfGetServerName(), 20)         'サーバー名, varchar(20)
	
    xSql = xSql & " ORDER BY CASE WHEN [WK_店舗].表示順 = ?"
    Call xParameterList.AddNumeric(apintKijunTenpo, 4, 0)         '店舗, numeric(4,0)
    
    If apintKijunBumon > 0 Then
		xSql = xSql & " AND 店舗部門.部門CD = ? "
		Call xParameterList.AddNumeric(apintKijunBumon, 4, 0)         '部門, numeric(4,0)
    End If
    xSql = xSql & "			 THEN 0"
    xSql = xSql & "			 ELSE 1 END"
    xSql = xSql & "			,[店舗部門].[店舗CD] "
    xSql = xSql & "			,[店舗部門].[部門CD] "
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngTenpoBumonCnt, aparrTenpoBumonTbl, "afGetWorkTenpoBumonInfo(kensaku_zaiko_kaitenLoad_meisai.asp)", Session("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		aplngTenpoBumonCnt = 0
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	
	afGetWorkTenpoBumonInfo = True
	
End Function




Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    Dim xIdx
    
    afGetWorkDataList = False
    
    xlngRecordFrom = apintDisplayCount * aplngTenpoBumonCnt * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * aplngTenpoBumonCnt * apintCurrentPage
    
    Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "       食材.企業食材CD "
	xSql = xSql & "      ,食材.企業食材名称 "
	xSql = xSql & "      ,食材.単位 "
	xSql = xSql & "      ,ISNULL(CASE WHEN 実績.[棚卸数] IS NOT NULL THEN 実績.[棚卸数] ELSE CASE WHEN 実績.[指定期間終了時理論在庫数] IS NOT NULL THEN 実績.[指定期間終了時理論在庫数] ELSE 0 END END, 0) "
	xSql = xSql & "      ,実績.在庫回転期間"
	xSql = xSql & "		 ,店舗部門.店舗CD"
	xSql = xSql & "		 ,店舗部門.部門CD"
    xSql = xSql & "      ,実績.単価 "	
	xSql = xSql & "  FROM [WTG_在庫照会_食材] AS 食材 WITH (NOLOCK)"
	xSql = xSql & "  LEFT JOIN [WTG_在庫照会_店舗部門] AS 店舗部門 WITH (NOLOCK)"
	xSql = xSql & "    ON 店舗部門.[SESSIONID] = 食材.[SESSIONID] "
	xSql = xSql & "   AND 店舗部門.[作成日時] = 食材.[作成日時] "
	xSql = xSql & "   AND 店舗部門.[サーバー名] = 食材.[サーバー名] "
	xSql = xSql & "   AND 店舗部門.[企業CD] = 食材.[企業CD] "
	xSql = xSql & "  LEFT JOIN [WTG_在庫照会_実績] AS 実績 WITH (NOLOCK)"
	xSql = xSql & "    ON 実績.[SESSIONID] = 食材.[SESSIONID] "
	xSql = xSql & "   AND 実績.[作成日時] = 食材.[作成日時] "
	xSql = xSql & "   AND 実績.[サーバー名] = 食材.[サーバー名] "
	xSql = xSql & "   AND 実績.[企業CD] = 食材.[企業CD] "
	xSql = xSql & "   AND 実績.[企業食材CD] = 食材.[企業食材CD] "
  	xSql = xSql & "   AND 実績.[店舗CD] = 店舗部門.[店舗CD] "
	xSql = xSql & "   AND 実績.[部門CD] = 店舗部門.[部門CD] "  
    xSql = xSql & "  LEFT JOIN (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apintKijunTenpo, xParameterList)
    xSql = xSql & "            ) AS WK_店舗"
    xSql = xSql & "    ON [WK_店舗].[企業CD] = 店舗部門.[企業CD]"
    xSql = xSql & "   AND [WK_店舗].[店舗CD] = 店舗部門.[店舗CD]"
	xSql = xSql & " WHERE 食材.[SESSIONID] = ? "
	xSql = xSql & "   AND 食材.[作成日時] = ? "
	xSql = xSql & "   AND 食材.[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call xParameterList.AddVarchar(cfGetServerName(), 20)         'サーバー名, varchar(20)
	
	xSql = xSql & " ORDER BY 食材.[企業CD] "
	xSql = xSql & "			,食材.[企業食材CD] "
    xSql = xSql & "			,CASE WHEN [WK_店舗].表示順 = ?"
    Call xParameterList.AddNumeric(apintKijunTenpo, 4, 0)         '店舗, numeric(4,0)
    
    If apintKijunBumon > 0 Then
		xSql = xSql & " AND 店舗部門.部門CD = ? "
		Call xParameterList.AddNumeric(apintKijunBumon, 4, 0)         '部門, numeric(4,0)
    End If
    xSql = xSql & "			 THEN 0"
    xSql = xSql & "			 ELSE 1 END"
    xSql = xSql & "			,[店舗部門].[店舗CD] "
    xSql = xSql & "			,[店舗部門].[部門CD] "
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngResultCnt, xTempTbl, "afGetWorkDataList(kensaku_zaiko_kaitenLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		aplngDataCount = CLng(aplngResultCnt / (aplngTenpoBumonCnt ))
		apstrShokuzaiCdList = xTempTbl(0,0)
		apstrShokuzaiNmList = xTempTbl(1,0)
		apstrShokuzaiTaniList = xTempTbl(2,0)
		apstrShokuzaiTankaList = xTempTbl(7,0)
		For xIdx = 1 To UBound(xTempTbl,2)
			If xTempTbl(0,xIdx - 1) <> xTempTbl(0,xIdx) Then
				apstrShokuzaiCdList		= apstrShokuzaiCdList & "," & xTempTbl(0,xIdx)
				apstrShokuzaiNmList		= apstrShokuzaiNmList & "," & xTempTbl(1,xIdx)
				apstrShokuzaiTaniList	= apstrShokuzaiTaniList & "," & xTempTbl(2,xIdx)
				apstrShokuzaiTankaList	= apstrShokuzaiTankaList & "," & xTempTbl(7,xIdx)
			End If
		Next	
    Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	xParameterList.Clear()
		
    'SQL文(明細取得)
	xSql = ""
	xSql = xSql & " SELECT * FROM ("
	xSql = xSql & " SELECT "
	xSql = xSql & "       食材.企業食材CD "
	xSql = xSql & "      ,食材.企業食材名称 "
	xSql = xSql & "      ,食材.単位 "
	xSql = xSql & "      ,CASE WHEN 実績.[棚卸数] IS NOT NULL THEN 実績.[棚卸数] ELSE CASE WHEN 実績.[指定期間終了時理論在庫数] IS NOT NULL THEN 実績.[指定期間終了時理論在庫数] ELSE NULL END END AS 理論在庫数"
	xSql = xSql & "      ,実績.在庫回転期間 AS 在庫回転期間"
	xSql = xSql & "		 ,店舗部門.店舗CD"
	xSql = xSql & "		 ,店舗部門.部門CD"
	xSql = xSql & "		 ,ROW_NUMBER() OVER("
	xSql = xSql & "			ORDER BY 食材.[企業CD] "
	xSql = xSql & "			,食材.[企業食材CD] "
    xSql = xSql & "			,CASE WHEN [WK_店舗].表示順 = ?"
    Call xParameterList.AddNumeric(apintKijunTenpo, 4, 0)         '店舗, numeric(4,0)
    
    If apintKijunBumon > 0 Then
		xSql = xSql & " AND 店舗部門.部門CD = ? "
		Call xParameterList.AddNumeric(apintKijunBumon, 4, 0)         '部門, numeric(4,0)
    End If
    xSql = xSql & "			 THEN 0"
    xSql = xSql & "			 ELSE 1 END"
    xSql = xSql & "			,[店舗部門].[店舗CD] "
    xSql = xSql & "			,[店舗部門].[部門CD] "	
    xSql = xSql & "		 ) AS 表示順"	
    xSql = xSql & "      ,実績.単価 "
	xSql = xSql & "  FROM [WTG_在庫照会_食材] AS 食材 WITH (NOLOCK)"
	xSql = xSql & "  LEFT JOIN [WTG_在庫照会_店舗部門] AS 店舗部門 WITH (NOLOCK)"
	xSql = xSql & "    ON 店舗部門.[SESSIONID] = 食材.[SESSIONID] "
	xSql = xSql & "   AND 店舗部門.[作成日時] = 食材.[作成日時] "
	xSql = xSql & "   AND 店舗部門.[サーバー名] = 食材.[サーバー名] "
	xSql = xSql & "   AND 店舗部門.[企業CD] = 食材.[企業CD] "
	xSql = xSql & "  LEFT JOIN [WTG_在庫照会_実績] AS 実績 WITH (NOLOCK)"
	xSql = xSql & "    ON 実績.[SESSIONID] = 食材.[SESSIONID] "
	xSql = xSql & "   AND 実績.[作成日時] = 食材.[作成日時] "
	xSql = xSql & "   AND 実績.[サーバー名] = 食材.[サーバー名] "
	xSql = xSql & "   AND 実績.[企業CD] = 食材.[企業CD] "
	xSql = xSql & "   AND 実績.[企業食材CD] = 食材.[企業食材CD] "
  	xSql = xSql & "   AND 実績.[店舗CD] = 店舗部門.[店舗CD] "
	xSql = xSql & "   AND 実績.[部門CD] = 店舗部門.[部門CD] "  
    xSql = xSql & "  LEFT JOIN (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apintKijunTenpo, xParameterList)
    xSql = xSql & "            ) AS WK_店舗"
    xSql = xSql & "    ON [WK_店舗].[企業CD] = 店舗部門.[企業CD]"
    xSql = xSql & "   AND [WK_店舗].[店舗CD] = 店舗部門.[店舗CD]"
	xSql = xSql & " WHERE 食材.[SESSIONID] = ? "
	xSql = xSql & "   AND 食材.[作成日時] = ? "
	xSql = xSql & "   AND 食材.[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call xParameterList.AddVarchar(cfGetServerName(), 20)         'サーバー名, varchar(20)
	xSql = xSql & " ) AS WK_在庫回転期間明細 "
	xSql = xSql & " WHERE 表示順 BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(xlngRecordFrom, 8,0)		'範囲指定From, numeric(8,0)	
	Call xParameterList.AddNumeric(xlngRecordTo, 8,0)			'範囲指定To, numeric(8,0)		

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt, aparrResultTbl, "afGetWorkDataList(kensaku_zaiko_kaitenLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


%>
