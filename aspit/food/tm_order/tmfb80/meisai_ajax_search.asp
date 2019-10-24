<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfb80/const.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisai_ajax_search_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	'■変数宣言
	
	Dim apIntHaisoBumonIdx
	Dim apIntHaisoBumonCD
	Dim apStrHaisoBumonName

	Dim apstrChikuCD
	Dim apStrChikuName
	
	Dim apstrTenpoIdx
	Dim apstrTenpoCD
	Dim apStrTenpoName

	Dim apIntHaisoPatternCD
	Dim apStrHaisoPatternName
	
	Dim apIntCalInterval	        'カレンダー前後間隔(0:検索実行時,-6:6週間前,-1:1週間前,1:1週間後,6:6週間後,9:更新後の再表示時)
	Dim apStrCalYMD	                'カレンダー用検索日付
	
	Dim xstrArrChiku
	Dim xstrOtherChiku
	Dim xstrArrTenpo
	Dim xstrOtherTenpo
	
    Dim apSettingKubun              '0:休日 1:配送 9:締時間
    
    Dim apWeekDayName               '曜日(ja)
    apWeekDayName = Array("X","日","月","火","水","木","金","土")   ''Xはダミー

    Dim apCalDateArray()            '定数での配列数変更用にReDimを利用する
    ReDim apCalDateArray(4 ,P_CON_CAL_DAYS_COUNT) 'カレンダー日付配列 '0:年 1:月 2:日 3:曜日 4:年月日
	
	Dim apListHoliDayCnt            '祝祭日数
	Dim apListHoliDayTbl()          '祝祭日データ
	
	Dim apListCnt                   '配送設定データ件数
	Dim apListTbl()                 '配送設定データリスト

	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap
	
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

    apintDefault_ErrCd          = G_CON_RESULT_CODE_NG
    apstrSysDate                = Format(cfSetDatetime(), "YYYY/MM/DD")
	
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apdateTaishoKikan		    = apRequestDataMap.GetStr("dateTaishoKikan")

    apIntCalInterval            = apRequestDataMap.GetInt("idhidInterval", 0)
    apStrCalYMD                 = apRequestDataMap.GetStr("idhidKensakuCalYMD")
    
    If apIntCalInterval = 0 Then
        '検索実行時
        If apstrWkComType = CON_TENPO Then
            '店舗（配送部門）ログイン時はログイン店舗コード・名称を設定
            apIntHaisoBumonCD       = aplngTenpoCd
            apStrHaisoBumonName     = Trim(Session("wk_BrcName"))
        Else
            '上記以外は選択配送部門CD(INDEX)を設定
            apIntHaisoBumonIdx      = apRequestDataMap.GetInt("idHaisoBumonSelector", 0)
	    End If

        apstrChikuCD                = apRequestDataMap.GetStr("idChikuSelector")
        apStrChikuName              = apRequestDataMap.GetStr("idChikuName")

        apstrTenpoIdx               = apRequestDataMap.GetStr("idTenpoSelector")
        apStrTenpoName              = apRequestDataMap.GetStr("idTenpoName")
        
        apIntHaisoPatternCD         = apRequestDataMap.GetLng("idHaisoSelector", 0)
        apStrHaisoPatternName       = apRequestDataMap.GetStr("idHaisoPatternName")
    Else
        '1週間後等押下時
        apIntHaisoBumonCD           = apRequestDataMap.GetInt("hidHaisoBumonCD", 0)
        apStrHaisoBumonName         = apRequestDataMap.GetStr("hidHaisoBumonName")
        apIntHaisoBumonIdx          = apRequestDataMap.GetInt("hidHaisoBumonIdx", 0)
    
        apstrChikuCD                = apRequestDataMap.GetStr("hidChikuCD")
        apStrChikuName              = apRequestDataMap.GetStr("hidChikuName")

        apstrTenpoCD                = apRequestDataMap.GetStr("hidTenpoCD")
        apStrTenpoName              = apRequestDataMap.GetStr("hidTenpoName")
        apstrTenpoIdx               = apRequestDataMap.GetStr("hidTenpoIdx")
        
        apIntHaisoPatternCD         = apRequestDataMap.GetLng("hidHaisoPatternCD", 0)
        apStrHaisoPatternName       = apRequestDataMap.GetStr("hidHaisoPatternName")
    End If
    
	xstrArrChiku = Split(apStrChikuName, ",")
	xstrOtherChiku = ""
	If UBound(xstrArrChiku) > 0 and Trim(xstrArrChiku(0)) <> "選択無し"Then
	    '地区が複数選択 and 選択無しを含まない
    	xstrOtherChiku = "　その他" & UBound(xstrArrChiku) & "地区"
    End If
	If Trim(xstrArrChiku(0)) = "選択無し"Then
	    '選択無しを含む複数選択の場合は"選択無し"
        apstrChikuCD    = "0"
        apStrChikuName  = "選択無し"
    End If
    
	xstrArrTenpo = Split(apStrTenpoName, ",")
	xstrOtherTenpo = ""
	If UBound(xstrArrTenpo) > 0 and Trim(xstrArrTenpo(0)) <> "選択無し"Then
	    '店舗が複数選択 and 選択無しを含まない
    	xstrOtherTenpo = "　その他" & UBound(xstrArrTenpo) & "店舗"
    End If
	If Trim(xstrArrTenpo(0)) = "選択無し"Then
	    '選択無しを含む複数選択の場合は"選択無し"
        apstrTenpoIdx   = "0"
        apstrTenpoCD    = "0"
        apStrTenpoName  = "選択無し"
    End If

	apblnIsError				= apRequestDataMap.GetBool("blnIsError")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_Meisai_Search()
	Else
		Response.Clear()
		Call asCreateHtml_Meisai_Search_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	
	If apblnIsError Then
		'エラー動作の確認
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
    If apIntCalInterval = 0 Then
        '検索実行時のみ
	    '----------------------------------------------
	    '　配送部門CD取得
	    '----------------------------------------------
	    If apstrwkComType <> CON_TENPO Then
	        If Not(afGetTenpo(apIntHaisoBumonCD, apIntHaisoBumonIdx, G_CON_TENPO_KBN_HAISOU)) Then 
		        Exit Sub
            End If
	    End If

	    '----------------------------------------------
	    '　店舗CD取得
	    '----------------------------------------------
	    If apstrTenpoCD <> "0" Then
            If Not(afGetTenpo(apstrTenpoCD, apstrTenpoIdx, G_CON_TENPO_KBN_ALL)) Then 
	            Exit Sub
            End If
        End If
    End If

	'--------------------------------------------------
	' カレンダーデータ取得(6週間分)
	'--------------------------------------------------
	Call asCreateCalendar
	

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetHaisoSetting() Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	' 祝祭日取得処理
	'--------------------------------------------------
	If Not afGetHoliDay() Then
		Exit Sub
	End If

    apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub


Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗(配送部門)CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next

		'配送部門の場合、配送部門名取得
		If vTenpoKbn = G_CON_TENPO_KBN_HAISOU Then
    	    apStrHaisoBumonName = xTempTbl(1, 0)
		End If

		afGetTenpo = True
	End Select
	
	Set xParameterList = Nothing
	
End Function

Sub asCreateCalendar()
'************************************************************************
'*  関数名      : Sub asCreateCalendar
'*  機能概要    : 指定日より６週間後までの日付を取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************

    Dim xCalDate      'カレンダー日付
    Dim xWeekDay      '数値(1-7:日-土)
    Dim xIdx

    xCalDate = apStrCalYMD

    '更新時は間隔を0にする
    If (apIntCalInterval = 9) Then
        apIntCalInterval = 0
    End If

    '何週間後 or 何週間前をセット
    xCalDate = Format(DateAdd("ww", apIntCalInterval, xCalDate), "yyyy/mm/dd")

    apStrCalYMD = xCalDate
    
    '指定日の週の日曜日を開始日とする
    Select Case Cint(Weekday(xCalDate))
        Case 1
            '日曜始まり(そのまま)
        Case 2
            xCalDate = DateAdd("d", -1, xCalDate)      ''１日前
        Case 3
            xCalDate = DateAdd("d", -2, xCalDate)      ''２日前
        Case 4
            xCalDate = DateAdd("d", -3, xCalDate)      ''３日前
        Case 5
            xCalDate = DateAdd("d", -4, xCalDate)      ''４日前
        Case 6
            xCalDate = DateAdd("d", -5, xCalDate)      ''５日前
        Case 7
            xCalDate = DateAdd("d", -6, xCalDate)      ''６日前
    End Select
    
    '６週間分のデータを配列に設定
    For xIdx = 0 to P_CON_CAL_DAYS_COUNT
    
        xWeekDay = Weekday(xCalDate)
        apCalDateArray(0,xIdx) = Year(xCalDate)    ''年
        apCalDateArray(1,xIdx) = Month(xCalDate)   ''月
        apCalDateArray(2,xIdx) = Day(xCalDate)     ''日
        apCalDateArray(3,xIdx) = xWeekDay          ''曜日
        apCalDateArray(4,xIdx) = Year(xCalDate) & "/" & afGetKeta(Month(xCalDate),2) & "/" & afGetKeta(Day(xCalDate),2)  ''年月日(YYYY/MM/DD)
        
        xCalDate = DateAdd("d", +1, xCalDate)      ''１日後
        
    Next

End Sub

'************************************************************************
'*	関数名      : afGetHoliDay
'*	機能概要    : 祝祭日データ取得
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afGetHoliDay()

    Dim xSql
    Dim xParameterList

    afGetHoliDay = False    '初期値でFalse
    
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT 年月日 FROM M_祝祭日 "
	xSql = xSql & " WHERE 年月日 >= ? "
	Call xParameterList.AddVarchar(apCalDateArray(4, 0), 10)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListHoliDayCnt, apListHoliDayTbl, "afGetHoliDay(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG

	Case Else
		'SQL_DATA_NONE, SQL_SUCCESS
    	afGetHoliDay = True
    End Select
    
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*	関数名      : afGetHaisoSetting
'*	機能概要    : 表示データ取得
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afGetHaisoSetting()

    Dim xSql
    Dim xParameterList
    Dim xstrArrTemp
    Dim xIdx

    afGetHaisoSetting = False    '初期値でFalse
    
	Set xParameterList = New ParameterList

	xSql = ""
'***配送ｶﾚﾝﾀﾞ＆発注締時間のデータ
	xSql = xSql & "SELECT "
	xSql = xSql & "  CASE WHEN M_配送ｶﾚﾝﾀﾞ.地区CD = 0 "
	xSql = xSql & "     THEN "
	xSql = xSql & "         CASE WHEN M_店舗.地区CD IS NULL "
	xSql = xSql & "             THEN 0 "
	xSql = xSql & "             ELSE M_店舗.地区CD "
	xSql = xSql & "             END "
	xSql = xSql & "     ELSE M_配送ｶﾚﾝﾀﾞ.地区CD"
	xSql = xSql & "     END AS 地区CD "
	xSql = xSql & " ,CASE WHEN M_配送ｶﾚﾝﾀﾞ.地区CD = 0 "
	xSql = xSql & "     THEN "
	xSql = xSql & "         CASE WHEN M_店舗.地区CD IS NULL "
	xSql = xSql & "             THEN '全地区' "
	xSql = xSql & "             ELSE 店舗地区.地区名称 "
	xSql = xSql & "             END "
	xSql = xSql & "     ELSE M_地区.地区名称"
	xSql = xSql & "     END AS 地区名称 "
	xSql = xSql & " ,M_配送ｶﾚﾝﾀﾞ.店舗CD "
	xSql = xSql & " ,CASE WHEN M_配送ｶﾚﾝﾀﾞ.店舗CD = 0 "
	xSql = xSql & "     THEN '全店舗' "
	xSql = xSql & "     ELSE M_店舗.店舗名称 "
	xSql = xSql & "     END AS 店舗名称 "
	xSql = xSql & " ,CASE WHEN M_配送ｶﾚﾝﾀﾞ.発注日 = '' "
	xSql = xSql & "     THEN 0 "
	xSql = xSql & "     ELSE 1 "
	xSql = xSql & "     END AS 休日区分 "
	xSql = xSql & " ,M_配送ｶﾚﾝﾀﾞ.納品日 "
	xSql = xSql & " ,M_配送ｶﾚﾝﾀﾞ.発注日 "
	xSql = xSql & " ,発注締時間 "
	xSql = xSql & " ,M_配送ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " ,CASE WHEN M_配送ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD = 0 "
	xSql = xSql & "     THEN '基本配送'"
	xSql = xSql & "     ELSE "
	xSql = xSql & "         CASE WHEN M_配送ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD = 99999 "
	xSql = xSql & "             THEN '全配送' "
	xSql = xSql & "             ELSE M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "             END "
	xSql = xSql & "     END AS 配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & "FROM M_配送ｶﾚﾝﾀﾞ "
	xSql = xSql & "LEFT JOIN M_地区 "
	xSql = xSql & "     ON  M_配送ｶﾚﾝﾀﾞ.企業CD = M_地区.企業CD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.地区CD = M_地区.地区CD "
	xSql = xSql & "LEFT JOIN M_店舗 "
	xSql = xSql & "     ON  M_配送ｶﾚﾝﾀﾞ.企業CD = M_店舗.企業CD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_地区 AS 店舗地区 "
	xSql = xSql & "     ON  M_店舗.企業CD = 店舗地区.企業CD "
	xSql = xSql & "     AND M_店舗.地区CD = 店舗地区.地区CD "
	xSql = xSql & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "     ON  M_配送ｶﾚﾝﾀﾞ.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "LEFT JOIN M_発注締時間配送 "
	xSql = xSql & "     ON  M_配送ｶﾚﾝﾀﾞ.企業CD = M_発注締時間配送.企業CD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.配送部門CD = M_発注締時間配送.配送部門CD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.地区CD = M_発注締時間配送.地区CD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.店舗CD = M_発注締時間配送.店舗CD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD = M_発注締時間配送.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "     AND M_配送ｶﾚﾝﾀﾞ.発注日 = M_発注締時間配送.発注日 "
	xSql = xSql & "     AND M_発注締時間配送.当日納品区分 = 0 "
	xSql = xSql & "     AND M_発注締時間配送.発注曜日 = 0 "
	xSql = xSql & "WHERE M_配送ｶﾚﾝﾀﾞ.企業CD = ? "
	xSql = xSql & "  AND M_配送ｶﾚﾝﾀﾞ.配送部門CD = ? "
	xSql = xSql & "  AND M_配送ｶﾚﾝﾀﾞ.納品日 >= ? "
	xSql = xSql & "  AND M_配送ｶﾚﾝﾀﾞ.納品日 <= ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apIntHaisoBumonCD, 4, 0)		'配送部門CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apCalDateArray(4, 0), 10)                    '対象期間(From)
	Call xParameterList.AddVarchar(apCalDateArray(4, P_CON_CAL_DAYS_COUNT), 10) '対象期間(To)

    If apstrChikuCD <> "0" and apstrTenpoCD <> "0" Then
        '地区と店舗が選択されている場合(地区CDと店舗CDともに0以外というデータは存在しないのでOR条件でつなぐ)
        '地区
        xstrArrTemp = Split(apstrChikuCD, ",")
	    xSql = xSql & "  AND M_店舗.地区CD IN ("
        For xIdx = 0 To UBound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
        Next
        xSql = xSql & ") "
        '店舗
        xstrArrTemp = Split(apstrTenpoCD, ",")
	    xSql = xSql & "  AND M_店舗.店舗CD IN ("
        For xIdx = 0 To UBound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'店舗CD:Numeric(4, 0)
        Next
        xSql = xSql & ") "
    Else
        If apstrChikuCD <> "0" Then
	        '選択地区が"選択無し"以外の場合(地区配下のデータも取得)
            xstrArrTemp = Split(apstrChikuCD, ",")
    	    xSql = xSql & "  AND (M_配送ｶﾚﾝﾀﾞ.地区CD IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
            Next
            xSql = xSql & ") "

    	    xSql = xSql & "  OR M_店舗.地区CD IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
            Next
            xSql = xSql & ")) "
        End If

        If apstrTenpoCD <> "0" Then
	        '選択店舗が"選択無し"以外の場合
            xstrArrTemp = Split(apstrTenpoCD, ",")
    	    xSql = xSql & "  AND M_配送ｶﾚﾝﾀﾞ.店舗CD IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'店舗CD:Numeric(4, 0)
            Next
            xSql = xSql & ") "
        End If
    End If

    If apIntHaisoPatternCD <> -999 Then
	    '選択配送ﾊﾟﾀｰﾝが"選択無し"以外の場合
	    xSql = xSql & "  AND M_配送ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(apIntHaisoPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    End If
    
'***発注締時間のみのデータ
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "  CASE WHEN M_発注締時間配送.地区CD = 0 "
	xSql = xSql & "     THEN "
	xSql = xSql & "         CASE WHEN M_店舗.地区CD IS NULL "
	xSql = xSql & "             THEN 0 "
	xSql = xSql & "             ELSE M_店舗.地区CD "
	xSql = xSql & "             END "
	xSql = xSql & "     ELSE M_発注締時間配送.地区CD"
	xSql = xSql & "     END AS 地区CD "
	xSql = xSql & " ,CASE WHEN M_発注締時間配送.地区CD = 0 "
	xSql = xSql & "     THEN "
	xSql = xSql & "         CASE WHEN M_店舗.地区CD IS NULL "
	xSql = xSql & "             THEN '全地区' "
	xSql = xSql & "             ELSE 店舗地区.地区名称 "
	xSql = xSql & "             END "
	xSql = xSql & "     ELSE M_地区.地区名称"
	xSql = xSql & "     END AS 地区名称 "
	xSql = xSql & " ,M_発注締時間配送.店舗CD "
	xSql = xSql & " ,CASE WHEN M_発注締時間配送.店舗CD = 0 "
	xSql = xSql & "     THEN '全店舗' "
	xSql = xSql & "     ELSE M_店舗.店舗名称 "
	xSql = xSql & "     END AS 店舗名称 "
	xSql = xSql & " ,9 AS 休日区分 "
	xSql = xSql & " ,'9999/99/99' AS 納品日 "
	xSql = xSql & " ,発注日 "
	xSql = xSql & " ,発注締時間 "
	xSql = xSql & " ,M_発注締時間配送.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " ,CASE WHEN M_発注締時間配送.配送ﾊﾟﾀｰﾝCD = 0 "
	xSql = xSql & "     THEN '基本配送'"
	xSql = xSql & "     ELSE "
	xSql = xSql & "         CASE WHEN M_発注締時間配送.配送ﾊﾟﾀｰﾝCD = 99999 "
	xSql = xSql & "             THEN '全配送' "
	xSql = xSql & "             ELSE M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "             END "
	xSql = xSql & "     END AS 配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & "FROM M_発注締時間配送 "
	xSql = xSql & "LEFT JOIN M_地区 "
	xSql = xSql & "     ON  M_発注締時間配送.企業CD = M_地区.企業CD "
	xSql = xSql & "     AND M_発注締時間配送.地区CD = M_地区.地区CD "
	xSql = xSql & "LEFT JOIN M_店舗 "
	xSql = xSql & "     ON  M_発注締時間配送.企業CD = M_店舗.企業CD "
	xSql = xSql & "     AND M_発注締時間配送.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_地区 AS 店舗地区 "
	xSql = xSql & "     ON  M_店舗.企業CD = 店舗地区.企業CD "
	xSql = xSql & "     AND M_店舗.地区CD = 店舗地区.地区CD "
	xSql = xSql & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "     ON  M_発注締時間配送.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "     AND M_発注締時間配送.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "WHERE M_発注締時間配送.企業CD = ? "
	xSql = xSql & "  AND M_発注締時間配送.配送部門CD = ?" 
	xSql = xSql & "  AND M_発注締時間配送.発注日 >= ? "
	xSql = xSql & "  AND M_発注締時間配送.発注日 <= ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apIntHaisoBumonCD, 4, 0)		'配送部門CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apCalDateArray(4, 0), 10)                    '対象期間(From)
	Call xParameterList.AddVarchar(apCalDateArray(4, P_CON_CAL_DAYS_COUNT), 10) '対象期間(To)

    If apstrChikuCD <> "0" and apstrTenpoCD <> "0" Then
        '地区と店舗が選択されている場合(地区CDと店舗CDともに0以外というデータは存在しないのでOR条件でつなぐ)
        '地区
        xstrArrTemp = Split(apstrChikuCD, ",")
	    xSql = xSql & "  AND M_店舗.地区CD IN ("
        For xIdx = 0 To UBound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
        Next
        xSql = xSql & ") "
        '店舗
        xstrArrTemp = Split(apstrTenpoCD, ",")
	    xSql = xSql & "  AND M_発注締時間配送.店舗CD IN ("
        For xIdx = 0 To UBound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'店舗CD:Numeric(4, 0)
        Next
        xSql = xSql & ") "
    Else
        If apstrChikuCD <> "0" Then
	        '選択地区が"選択無し"以外の場合
            xstrArrTemp = Split(apstrChikuCD, ",")
    	    xSql = xSql & "  AND (M_発注締時間配送.地区CD IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
            Next
            xSql = xSql & ") "
            
    	    xSql = xSql & "  OR M_店舗.地区CD IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
            Next
            xSql = xSql & ")) "
        End If

        If apstrTenpoCD <> "0" Then
	        '選択店舗が"選択無し"以外の場合
            xstrArrTemp = Split(apstrTenpoCD, ",")
    	    xSql = xSql & "  AND M_発注締時間配送.店舗CD IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'店舗CD:Numeric(4, 0)
            Next
            xSql = xSql & ") "
        End If
    End If
    
    If apIntHaisoPatternCD <> -999 Then
	    '選択配送ﾊﾟﾀｰﾝが"選択無し"以外の場合
    	xSql = xSql & "  AND M_発注締時間配送.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(apIntHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    End If

    '追加配送設定がない締時間設定だけを取得
	xSql = xSql & "  AND NOT EXISTS("
	xSql = xSql & "     SELECT 'X' "
	xSql = xSql & "     FROM M_配送ｶﾚﾝﾀﾞ "
	xSql = xSql & "     WHERE M_配送ｶﾚﾝﾀﾞ.企業CD = M_発注締時間配送.企業CD "
	xSql = xSql & "       AND M_配送ｶﾚﾝﾀﾞ.配送部門CD = M_発注締時間配送.配送部門CD "
	xSql = xSql & "       AND M_配送ｶﾚﾝﾀﾞ.地区CD = M_発注締時間配送.地区CD "
	xSql = xSql & "       AND M_配送ｶﾚﾝﾀﾞ.店舗CD = M_発注締時間配送.店舗CD "
	xSql = xSql & "       AND M_配送ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD = M_発注締時間配送.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "       AND M_配送ｶﾚﾝﾀﾞ.発注日 = M_発注締時間配送.発注日 "
	xSql = xSql & "       AND M_配送ｶﾚﾝﾀﾞ.納品日 >= ? "
	xSql = xSql & "       AND M_配送ｶﾚﾝﾀﾞ.納品日 <= ? "
	Call xParameterList.AddVarchar(apCalDateArray(4, 0), 10)                    '対象期間(From)
	Call xParameterList.AddVarchar(apCalDateArray(4, P_CON_CAL_DAYS_COUNT), 10) '対象期間(To)
	xSql = xSql & "       AND M_発注締時間配送.当日納品区分 = 0 "
	xSql = xSql & "       AND M_発注締時間配送.発注曜日 = 0 "
	xSql = xSql & "     ) "
	xSql = xSql & "ORDER BY 地区CD, 店舗CD, 納品日, 配送ﾊﾟﾀｰﾝCD ASC , 休日区分 DESC"    '休日・配送両方のデータがあった場合は、配送のみ表示するため休日区分のみDESC

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListCnt, apListTbl, "afGetHaisoSetting(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG

	Case Else
		'SQL_DATA_NONE, SQL_SUCCESS
    	afGetHaisoSetting = True
    End Select
    
	Set xParameterList = Nothing

End Function

'************************************************************************
'*  関数名      : afGetKeta
'*  機能概要    : 桁数分を0埋めする (例)afGetKeta(2,3)→002
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afGetKeta(Byval value, ByVal length)

    afGetKeta = Replace(Space(length - Len(value)) & value, Space(1), 0)

End Function

%>
