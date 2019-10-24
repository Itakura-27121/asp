<!-- copy_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintCopyFrom_FukushaKbn
	Dim apintCopyFrom_TenpoKbn
    Dim aplngCopyFrom_KigyoCD
    Dim aplngCopyFrom_SEigyoshoCD
    Dim apintCopyFrom_TenpoCD
    Dim apintCopyFrom_HaisoCD
    Dim apstrCopyFrom_Name
    Dim apintCopyTuikaHaisoKbn

	Dim aparrCopyFrom_List()		    '複写元配列
	Dim apintCopyFrom_ListCnt	        '複写元配列件数
	Dim aparrCopyFrom_HolidayList()	    '複写元休日設定配列
	Dim apintCopyFrom_HolidayListCnt	'複写元休日設定配列件数

Sub asInitialize_Copy()
'************************************************************************
'*  関数名      : Function asInitialize_Copy()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'【tmf870】前画面からの引継値を取得
	'--------------------------------------------------
	apintCopyFrom_FukushaKbn    = CInt(Trim(CStr(Request("hidFukushaKbn"))))
	apintCopyFrom_TenpoKbn      = CInt(Trim(CStr(Request("hidRTenpoKbn"))))
    aplngCopyFrom_KigyoCD       = CLng(Trim(CStr(Request("hidRKigyoCD"))))
    aplngCopyFrom_SEigyoshoCD   = CLng(Trim(CStr(Request("hidRSEigyoshoCD"))))
    apintCopyFrom_TenpoCD       = CInt(Trim(CStr(Request("hidRTenpoCD"))))
    apintCopyFrom_HaisoCD       = CInt(Trim(CStr(Request("hidRHaisoCD"))))
    apstrCopyFrom_Name          = Trim(CStr(Request("hidRSelfName")))
	apintCopyTuikaHaisoKbn      = CInt(Trim(CStr(Request("hidRTuikaHaisoKbn"))))
	
	
	'--------------------------------------------------
	'【tmf870】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If

	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'--------------------------------------------------
	'【tmf870】複写元表示用データを取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	
	If apintCopyFrom_FukushaKbn = P_CON_HAISOSHIME_KBN_HAISO Then
	'配送設定処理
	    'SQL文
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
        xSql = xSql & "	,[ﾋﾟｯｷﾝｸﾞ日1],[ﾋﾟｯｷﾝｸﾞ日2],[ﾋﾟｯｷﾝｸﾞ日3],[ﾋﾟｯｷﾝｸﾞ日4],[ﾋﾟｯｷﾝｸﾞ日5],[ﾋﾟｯｷﾝｸﾞ日6],[ﾋﾟｯｷﾝｸﾞ日7] "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合
            xSql = xSql & "	,CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN 1 "
            xSql = xSql & "	    ELSE 0 END AS 移行フラグ "
        Else
            '移行判定を行わない場合、常に移行前企業として動作する
            xSql = xSql & "	,0 AS 移行フラグ "
        End If
        If apintCopyTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
            xSql = xSql & "FROM [M_配送基本2014] AS TBL_配送基本 WITH(NOLOCK) "
        Else
            xSql = xSql & "FROM [M_配送基本2014_追加] AS TBL_配送基本 WITH(NOLOCK) "
        End If
        '複写元が移行前企業か判断するためにJOIN
        xSql = xSql & "LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & "  ON TBL_配送基本.[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
        xSql = xSql & " AND [M_発注ｺﾝﾄﾛｰﾙ].[使用開始日] <= ? "
        Call xParameterList.AddVarchar(apstrSysDate, 10)		        'システム日付
        
        If apintCopyFrom_TenpoKbn = P_CON_KBN_KIGYO Then
            '--企業データ
            xSql = xSql & "WHERE TBL_配送基本.[仕入先CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[企業CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[営業所CD] = 0 "
            xSql = xSql & "	 AND TBL_配送基本.[店舗CD] = 0 "
            xSql = xSql & "	 AND TBL_配送基本.[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)

        ElseIf apintCopyFrom_TenpoKbn = P_CON_KBN_EIGYOSHO Then
            '--営業所データ
            xSql = xSql & "WHERE TBL_配送基本.[仕入先CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[企業CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[営業所CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[営業所CD] <> 0 "
            xSql = xSql & "	 AND TBL_配送基本.[店舗CD] = 0 "
            xSql = xSql & "	 AND TBL_配送基本.[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_SEigyoshoCD, 4, 0) '営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
        	
        Else
            '--店舗データ
            xSql = xSql & "WHERE TBL_配送基本.[仕入先CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[企業CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[営業所CD] = 0 "
            xSql = xSql & "	 AND TBL_配送基本.[店舗CD] = ? "
            xSql = xSql & "	 AND TBL_配送基本.[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_TenpoCD, 4, 0)	    '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
        	
        End If

	    'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCopyFrom_ListCnt, aparrCopyFrom_List, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case SQL_DATA_NONE
		    Call csOutputSqlLogError_Param("asInitialize_Copy(copy_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case Else
		    'SQL_SUCCESS
		    xParameterList.Clear()
	    End Select

        '----------------------------------------------
        '　その他休日データ取得(通常配送時のみ)
        '----------------------------------------------
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [第何曜日],[曜日] "
        xSql = xSql & "FROM [M_配送休日設定] AS MHK WITH(NOLOCK) "

        If apintCopyFrom_TenpoKbn = P_CON_KBN_KIGYO Then
            '--企業データ
            xSql = xSql & "WHERE [仕入先CD] = ? "
            xSql = xSql & "	 AND [企業CD] = ? "
            xSql = xSql & "	 AND [営業所CD] = 0 "
            xSql = xSql & "	 AND [店舗CD] = 0 "
            xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)

        ElseIf apintCopyFrom_TenpoKbn = P_CON_KBN_EIGYOSHO Then
            '--営業所データ
            xSql = xSql & "WHERE [仕入先CD] = ? "
            xSql = xSql & "	 AND [企業CD] = ? "
            xSql = xSql & "	 AND [営業所CD] = ? "
            xSql = xSql & "	 AND [店舗CD] = 0 "
            xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_SEigyoshoCD, 4, 0) '営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
        	
        Else
            '--店舗データ
            xSql = xSql & "WHERE [仕入先CD] = ? "
            xSql = xSql & "	 AND [企業CD] = ? "
            xSql = xSql & "	 AND [営業所CD] = 0 "
            xSql = xSql & "	 AND [店舗CD] = ? "
            xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_TenpoCD, 4, 0)	    '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
        	
        End If
        xSql = xSql & "ORDER BY [第何曜日],[曜日] "

        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCopyFrom_HolidayListCnt, aparrCopyFrom_HolidayList, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
	        apintDefault_ErrCd = 99
	        Set xParameterList = Nothing
	        Exit Sub
        Case Else
	        'SQL_SUCCESS
        End Select
    Else
    '締時間設定処理
        xSql = ""
        xSql = xSql & "	SELECT "
        xSql = xSql & "		 TBL_発注締時間.[仕入先CD] "
        xSql = xSql & "		,TBL_発注締時間.[企業CD] "
        xSql = xSql & "	    ,TBL_発注締時間.[営業所CD] "
        xSql = xSql & "	    ,TBL_発注締時間.[店舗CD] "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合
            xSql = xSql & "	    ,CASE WHEN [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] IS NOT NULL "
            xSql = xSql & "	        THEN 1 "
            xSql = xSql & "	        ELSE 0 END AS 移行フラグ "
        Else
            '移行判定を行わない場合、常に移行前企業として動作する
            xSql = xSql & "	    ,0 AS 移行フラグ "
        End If
        If apintCopyTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
            xSql = xSql & "	FROM [M_発注締時間] AS TBL_発注締時間 WITH(NOLOCK) "
        Else
            xSql = xSql & "	FROM [M_発注締時間_追加] AS TBL_発注締時間 WITH(NOLOCK) "
        End If
        '複写元が移行前企業か判断するためにJOIN
        xSql = xSql & " LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & "  ON TBL_発注締時間.[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
        xSql = xSql & " AND [M_発注ｺﾝﾄﾛｰﾙ].[使用開始日] <= ? "
        Call xParameterList.AddVarchar(apstrSysDate, 10)		        'システム日付
            
        If apintCopyFrom_TenpoKbn = P_CON_KBN_KIGYO Then
            '--企業データ
            xSql = xSql & "	WHERE TBL_発注締時間.[仕入先CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[企業CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[営業所CD] = 0 "
            xSql = xSql & "	AND   TBL_発注締時間.[店舗CD] = 0 "
            xSql = xSql & "	AND   TBL_発注締時間.[配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[発注日] = '9999/99/99' "
            xSql = xSql & "	AND   TBL_発注締時間.[当日納品区分] = 0 "
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		TBL_発注締時間.[仕入先CD],TBL_発注締時間.[企業CD],TBL_発注締時間.[営業所CD],TBL_発注締時間.[店舗CD],[M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)	    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 5, 0)		'配送パターンCD:Numeric(5, 0)

        ElseIf apintCopyFrom_TenpoKbn = P_CON_KBN_EIGYOSHO Then
            '--営業所データ
            xSql = xSql & "	WHERE TBL_発注締時間.[仕入先CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[企業CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[営業所CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[営業所CD] <> 0 "
            xSql = xSql & "	AND   TBL_発注締時間.[店舗CD] = 0 "
            xSql = xSql & "	AND   TBL_発注締時間.[配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[発注日] = '9999/99/99' "
            xSql = xSql & "	AND   TBL_発注締時間.[当日納品区分] = 0 "
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		TBL_発注締時間.[仕入先CD],TBL_発注締時間.[企業CD],TBL_発注締時間.[営業所CD],TBL_発注締時間.[店舗CD],[M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_SEigyoshoCD, 4, 0)	'営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 5, 0)		'配送パターンCD:Numeric(5, 0)
        	
        Else
            '--店舗データ
            xSql = xSql & "	WHERE TBL_発注締時間.[仕入先CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[企業CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[営業所CD] = 0 "
            xSql = xSql & "	AND   TBL_発注締時間.[店舗CD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   TBL_発注締時間.[発注日] = '9999/99/99' "
            xSql = xSql & "	AND   TBL_発注締時間.[当日納品区分] = 0 "
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		TBL_発注締時間.[仕入先CD],TBL_発注締時間.[企業CD],TBL_発注締時間.[営業所CD],TBL_発注締時間.[店舗CD],[M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngCopyFrom_KigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_TenpoCD, 4, 0)	    '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 5, 0)		'配送パターンCD:Numeric(5, 0)
        	
        End If

	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCopyFrom_ListCnt, aparrCopyFrom_List, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case SQL_DATA_NONE
		    Call csOutputSqlLogError_Param("asInitialize_Copy(copy_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
        Case Else
	        'SQL_SUCCESS
        End Select
    End If

	Set xParameterList = Nothing
	
	If apintCopyFrom_FukushaKbn = P_CON_HAISOSHIME_KBN_HAISO Then
	    '配送設定複写時→複写元のピッキング日設定を取得する
        If CInt(aparrCopyFrom_List(P_CON_COL_COPY_FROM_IKOFLG, 0)) = 0 Then
        '--*複写元が新受発注に移行していない場合はピッキング日設定無し
            apintPickingExistKbn = P_CON_PICKING_SETTEI_NONE
        Else
	        If Not afGetPickingSettei(apintCopyTuikaHaisoKbn, apintCopyFrom_TenpoKbn, aplngCopyFrom_KigyoCD, aplngCopyFrom_SEigyoshoCD, apintCopyFrom_TenpoCD, apintCopyFrom_HaisoCD, apintPickingExistKbn) Then
                apintDefault_ErrCd = 99
                Exit Sub
            End If
            If apintPickingExistKbn = P_CON_PICKING_DATA_NONE Then
                '複写元の設定が取得できなかった場合は処理エラーとする
                apintDefault_ErrCd = 99
                Exit Sub
            End If
        End If
	End If
	
End Sub

%>
