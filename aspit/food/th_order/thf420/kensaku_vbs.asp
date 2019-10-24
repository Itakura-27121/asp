<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 土井
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 土井
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    Call csMonitorLog("kensaku_vbs.asp", "START")
	'--------------------------------------------------
	'アクションログ出力(画面起動)
	'--------------------------------------------------
    Call asPutUserActionLog_Start(aplngLogonTenpoCd)
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount               = P_CON_MAX_COUNT_DEFAULT                                           '表示件数

	'発注想定日を取得
    Dim xObjOrder_cpt
    Set xObjOrder_cpt = New vbs_order_cpt
    Call xObjOrder_cpt.SetRequiredItem(agstrLogName,agblnDebugMode)
    apdateOrderingAssumedDate = xObjOrder_cpt.cfGetHatchuSoteibi()
    Set xObjOrder_cpt = Nothing

    If apdateOrderingAssumedDate = "" Then
        '戻り値が空の場合は異常終了
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    apdateDisplayPeriodCoveredFrom  = DateAdd("ww",-2,apdateOrderingAssumedDate)                        '表示対象期間(From)初期値：(発注想定日-2週間)
    apdateReferenceDate             = apdateOrderingAssumedDate                                         '基準日            初期値：(発注想定日)
    apstrIngredientsCodeFrom        = ""                                                                '食材コード(From)
    apstrIngredientsCodeTo          = ""                                                                '食材コード(To)
    apstrIngredientsCode            = ""                                                                '食材コード(複数)
    aplngIngredientsCodeMethod      = G_CON_SHITEI_METHOD_VALUE                                         '食材コード(指定条件)
    apstrIngredientsName            = ""                                                                '食材名
    aplngDisplayOrder               = P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode  '表示順
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(0, aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = 101
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = 102
        Exit Sub
    End If

    '発注基本マスタの存在チェック
    If Not afIsExistMHacchuCntrl() Then
        aplngErrorCode = P_CON_ERROR_CODE_NODATA_HACCHUKIHON
        Exit Sub
    End If

    '物流センターリストの存在チェック
    If Not cfIsExistButsuryuCenter_thf420_List_Param(apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_ERROR_CODE_NODATA_BUSTURYUCENTER_SELECT
        Exit Sub
    End If

    '仕入先リストの存在チェック
    If Not cfIsExistShiiresaki_thf420_List_Param(apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_ERROR_CODE_NODATA_SHIIRESAKI_SELECT
        Exit Sub
    End If

    '大分類リストの存在チェック
    If Not cfIsExistShokuzaiDaiBunruiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_ERROR_CODE_NODATA_DAIBUNRUI_SELECT
        Exit Sub
    End If
    
	'--------------------------------------------------
	'DBの現在時刻を取得
	'--------------------------------------------------
    If Not afGetCurrentTime() Then
        Exit Sub
    End If
    
	Call csMonitorLog("kensaku_vbs.asp", "END" & vbCrLf)
End Sub

Function afGetCurrentTime()
'************************************************************************
'*  関数名      : afGetCurrentTime
'*  機能概要    : DBの現在時刻を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : thf020から流用
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Call csMonitorLog("kensaku_vbs.asp", "afGetCurrentTime")
    
    afGetCurrentTime = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CONVERT(VARCHAR,GETDATE(),111) + ' ' + CONVERT(VARCHAR, GETDATE(), 108) AS 現在時刻 "

	Call csSQLMonitorLog("kensaku_vbs.asp", "  afGetCurrentTime",xSql,xParameterList)
    Set xDBResult = cfSelectFirstData(xSql, Nothing, "afGetCurrentTime(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrCurrentTime = xDBResult.FirstData
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetCurrentTime = True

End Function

Function afIsExistMHacchuCntrl()
'************************************************************************
'*  関数名      : afIsExistMHacchuCntrl
'*  機能概要    : 発注基本マスタの存在有無チェ
'*  引数        : 無し
'*  戻り値      : True:存在する／False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 19.05.31 新規作成　No.19_007  イートアンド新受発注対応 by 土井
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Call csMonitorLog("kensaku_vbs.asp", "afIsExistMHacchuCntrl")
    
    afIsExistMHacchuCntrl = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD

	Call csSQLMonitorLog("kensaku_vbs.asp", "  afIsExistMHacchuCntrl",xSql,xParameterList)
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afIsExistMHacchuCntrl(kensaku_vbs.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '発注基本マスタの登録有りの場合のみ、当機能は利用可能
    Case Else
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afIsExistMHacchuCntrl = True

End Function
%>
