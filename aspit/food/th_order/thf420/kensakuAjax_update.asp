<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf420/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->  <%'発注入力関連の共通関数%>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              :              更新対象が複数の発注店舗の食材の場合の更新処理不備を修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Class clsUpdateError   '更新エラー保持クラス
    Public SupplierName         '仕入先名
    Public DeliveryPatternName  '配送パターン
    Public OrderClosingTime     '締時間
    Public TargetCount          '対象件数
End Class
    Dim apObjUpdateErrorOverClosingTime '更新エラー保持配列(締時間跨ぎ)
    Dim apObjUpdateErrorOtherUserUpdate '更新エラー保持配列(他ユーザ更新)
     
    Call csMonitorLog("kensakuAjax_update.asp", "START")

    'アクションログ出力(更新開始)
    Call asPutUserActionLog_Update_Start()

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate             = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateDisplayPeriodCoveredFrom  = apRequestDataMap.GetStr("dateDisplayPeriodCoveredFrom")   '表示対象期間(From)
    apdateDisplayPeriodCoveredTo    = apRequestDataMap.GetStr("hidDisplayPeriodCoveredTo")      '表示対象期間(To)
    apdateOrderingAssumedDate       = apRequestDataMap.GetStr("dateOrderingAssumedDate")        '発注想定日
    aplngOldKigyoCd                 = apRequestDataMap.GetStr("lngOldKigyoCd")                  '旧企業CD

    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("明細更新")
    
    'サーバー名を取得
    apServerName = cfGetServerName()
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
    Call csMonitorLog("kensakuAjax_update.asp", "END" & vbCrLf)
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              :              更新対象が複数の発注店舗の食材の場合の更新処理不備を修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
    Call csMonitorLog("kensakuAjax_update.asp", "asAjaxMain")
    Const CON_IDX_TARGETCOUNT           = 0  '対象件数
    Const CON_IDX_SUPPLIERCODE          = 1  '仕入先CD
    Const CON_IDX_SALESOFFICECODE       = 2  '営業所CD
    Const CON_IDX_DELIVERYPATTERNCODE   = 3  '配送パターンCD
    Const CON_IDX_STORECODE             = 4  '店舗CD
    Const CON_IDX_SUPPLIERNAME          = 5  '仕入先名
    Const CON_IDX_DELIVERYPATTERNNAME   = 6  '配送パターン名

    Dim xIdx
    Dim xUpdateDateTime             'H_発注Fの更新日付
    Dim xUpdateTargetDBResult       '更新対象データ用のDBResult
    Dim xOrderClosingTime           '発注締時間
    Dim xOrderClosingTimeForCheck   '発注締時間(チェック用)
    Dim xCheckErrerFlag             'チェックエラーフラグ
    Dim xUpdateResultCount          '更新結果件数
    Dim xOrderDate                  '発注日

    Dim xObjOrder_cpt               '共通関数用

    '--------------------------------------------------------
    ' 日付跨ぎチェック
    '--------------------------------------------------------
    If Not afCheckSameDate() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 更新対象データ取得
    '--------------------------------------------------------
    If Not afGetUpdateTargetData(xUpdateTargetDBResult) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 現在日時の取得(更新日付をセット)
    '--------------------------------------------------------
    xUpdateDateTime = cfSetDatetime()
    
    xUpdateResultCount = 0 '更新結果件数

    '--------------------------------------------------------
    ' 発注日の取得
    '--------------------------------------------------------
    Set xObjOrder_cpt = New vbs_order_cpt
    Call xObjOrder_cpt.SetRequiredItem(agstrLogName,agblnDebugMode)

    '現在時刻の発注想定日を取得
    xOrderDate = xObjOrder_cpt.cfGetHatchuSoteibi()
    Set xObjOrder_cpt = Nothing
    If xOrderDate = "" Then
        '戻り値が空の場合は異常終了
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    '--------------------------------------------------------
    ' H_発注Fの登録・更新処理
    '--------------------------------------------------------
    '[仕入先]・[配送パターン]単位でループ
    For xIdx = 0 To xUpdateTargetDBResult.RecordCnt -1
        'アクションログ出力(更新処理対象)
        Call asPutUserActionLog_Update_Target(xUpdateTargetDBResult.RecordTbl(CON_IDX_SUPPLIERCODE,xIdx) _
                                             ,xUpdateTargetDBResult.RecordTbl(CON_IDX_STORECODE,xIdx) _
                                             ,xUpdateTargetDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNCODE,xIdx) _
                                             )

        xCheckErrerFlag = False
        '--------------------------------------------------------
        ' 発注締時間の取得
        '--------------------------------------------------------
        If Not cfGetShiireShime(aplngLogonKigyoCd _
                               ,xUpdateTargetDBResult.RecordTbl(CON_IDX_STORECODE,xIdx) _
                               ,xUpdateTargetDBResult.RecordTbl(CON_IDX_SUPPLIERCODE,xIdx) _
                               ,xUpdateTargetDBResult.RecordTbl(CON_IDX_SALESOFFICECODE,xIdx) _
                               ,apdateOrderingAssumedDate _
                               ,0 _
                               ,xUpdateTargetDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNCODE,xIdx) _
                               ,xOrderClosingTime _
                               ) Then
            aplngResultCode = G_CON_RESULT_CODE_NG
            Exit Sub
        End If
        '--------------------------------------------------------
        ' 発注締時間跨ぎチェック(ワーク作成日時 < チェック日付　かつ　チェック日付 <= 更新日時　の場合、発注締時間跨ぎエラー)
        '--------------------------------------------------------
		If xOrderClosingTime < Mid(apstrWorkCreateDate,12,5) Then
            '発注締時間よりワーク作成日時が未来の場合はチェック用発注締時間は1日後にする
			xOrderClosingTimeForCheck = cfFormatDateYMD(dateadd("d",1,apstrWorkCreateDate)) & " " & xOrderClosingTime
		Else
			xOrderClosingTimeForCheck = cfFormatDateYMD(apstrWorkCreateDate) & " " & xOrderClosingTime
		End If
		If xOrderClosingTimeForCheck > apstrWorkCreateDate And xOrderClosingTimeForCheck <= xUpdateDateTime Then
            'チェックエラーの場合、更新エラー保持配列に更新対象情報をセット
            Call asSetUpdateError(xUpdateTargetDBResult.RecordTbl(CON_IDX_SUPPLIERNAME,xIdx) _
                             ,xUpdateTargetDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNNAME,xIdx) _
                             ,xOrderClosingTime _
                             ,xUpdateTargetDBResult.RecordTbl(CON_IDX_TARGETCOUNT,xIdx) _
                             ,apObjUpdateErrorOverClosingTime _
                             )
            'アクションログ出力
            Call asPutUserActionLog_Update_Check("締時間跨ぎチェック","NG")
            xCheckErrerFlag = True
        Else
            'アクションログ出力
            Call asPutUserActionLog_Update_Check("締時間跨ぎチェック","OK")
		End If

        '--------------------------------------------------------
        ' 他ユーザ更新チェック
        '--------------------------------------------------------
        If Not xCheckErrerFlag Then
            If Not afValidate_Exist_UpdateOtherUser(xUpdateTargetDBResult.RecordTbl(CON_IDX_SUPPLIERCODE,xIdx) _
                                                   ,xUpdateTargetDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNCODE,xIdx) _
                                                   ,xUpdateTargetDBResult.RecordTbl(CON_IDX_STORECODE,xIdx) _
                                                   ) Then
                'チェックエラーの場合、更新エラー保持配列に更新対象情報をセット
                Call asSetUpdateError(xUpdateTargetDBResult.RecordTbl(CON_IDX_SUPPLIERNAME,xIdx) _
                                     ,xUpdateTargetDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNNAME,xIdx) _
                                     ,xOrderClosingTime _
                                     ,xUpdateTargetDBResult.RecordTbl(CON_IDX_TARGETCOUNT,xIdx) _
                                     ,apObjUpdateErrorOtherUserUpdate _
                                     )
                'アクションログ出力
                Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","NG")
                xCheckErrerFlag = True
            Else
                'アクションログ出力
                Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","OK")
            End If
        End If

        If Not xCheckErrerFlag Then
            'チェックでエラーが無い場合、登録・更新処理を実施
            'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
            objConn.BeginTrans
    
            If afUpdateTable(xUpdateTargetDBResult.RecordTbl(CON_IDX_SUPPLIERCODE,xIdx) _
                                ,xUpdateTargetDBResult.RecordTbl(CON_IDX_SALESOFFICECODE,xIdx) _
                                ,xUpdateTargetDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNCODE,xIdx) _
                                ,xUpdateTargetDBResult.RecordTbl(CON_IDX_STORECODE,xIdx) _
                                ,xUpdateDateTime _
                                ,xUpdateResultCount _
                                ,xOrderDate _
                                ) Then
                objConn.CommitTrans
            Else
                objConn.RollbackTrans
                Exit Sub
            End If
        End If
    Next

    'アクションログ出力(更新終了)
    Call asPutUserActionLog_Update_End(xUpdateResultCount)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub

'************************************************************************
'*  関数名      : afCheckSameDate
'*  機能概要    : 日付跨ぎチェック
'*  引数        : なし
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Function afCheckSameDate()
    Call csMonitorLog("kensakuAjax_update.asp", "afCheckSameDate")
    Dim xReturn
    Dim xObjOrder_cpt
    Dim xDBResultCode
    Dim xOrderingAssumedDate_Search
    Dim xOrderingAssumedDate_Now

    afCheckSameDate = False

    Set xObjOrder_cpt = New vbs_order_cpt
    Call xObjOrder_cpt.SetRequiredItem(agstrLogName,agblnDebugMode)

    '検索時刻時点の発注想定日を取得
    xOrderingAssumedDate_Search = xObjOrder_cpt.cfGetNowTimeOfKirikaeTime(apstrWorkCreateDate)
    If xOrderingAssumedDate_Search = "" Then
        '戻り値が空の場合は異常終了
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xObjOrder_cpt = Nothing
        Exit Function
    End If

    '現在時刻の発注想定日を取得
    xOrderingAssumedDate_Now = xObjOrder_cpt.cfGetHatchuSoteibi()
    Set xObjOrder_cpt = Nothing
    If xOrderingAssumedDate_Now = "" Then
        '戻り値が空の場合は異常終了
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If

    '検索時刻時点の発注想定日 <> 現在時刻の発注想定日 の場合、エラーメッセージを表示
    If Left(xOrderingAssumedDate_Search,10) <> xOrderingAssumedDate_Now Then
        aplngResultCode = P_CON_RESULT_CODE_SAMEDATE_CHECKERROR
        Exit Function
    End If
    
    afCheckSameDate = True
End Function

Function afGetUpdateTargetData(ByRef rUpdateTargetDBResult)
'************************************************************************
'*  関数名      : Function afGetUpdateTargetData
'*  機能概要    : 更新対象データを取得
'*  引数        : rUpdateTargetDBResult：更新対象データ格納用DBResultオブジェクト
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuAjax_update.asp", "afGetUpdateTargetData")
    Dim xSql
    Dim xParameterList
   
    afGetUpdateTargetData = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    COUNT(*) 件数 "
    xSql = xSql & "    , 仕入先CD "
    xSql = xSql & "    , 営業所CD "
    xSql = xSql & "    , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , 店舗CD "
    xSql = xSql & "    , 仕入先名 "
    xSql = xSql & "    , 配送ﾊﾟﾀｰﾝ名 "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_物流センター用発注入力  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND 作成日時 = ? "
    xSql = xSql & "    AND サーバー名 = ? "
    xSql = xSql & "    AND 表示区分 = 7 "
    xSql = xSql & "    AND 更新ﾌﾗｸﾞ = 1 "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    仕入先CD "
    xSql = xSql & "    , 営業所CD "
    xSql = xSql & "    , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , 店舗CD "
    xSql = xSql & "    , 仕入先名 "
    xSql = xSql & "    , 配送ﾊﾟﾀｰﾝ名 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    仕入先CD "
    xSql = xSql & "    , 配送ﾊﾟﾀｰﾝCD "

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名
    
    Call csSQLMonitorLog("kensakuAjax_update.asp", "  afGetUpdateTargetData",xSql,xParameterList)
    Set rUpdateTargetDBResult = cfSelectArrayData(xSql, xParameterList, "afGetUpdateTargetData(kensakuAjax_update.asp)")
    Select Case rUpdateTargetDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If rUpdateTargetDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUpdateTargetData = True
    
End Function

Function afValidate_Exist_UpdateOtherUser(ByVal vSupplierCode _
                                         ,ByVal vDeliveryPatternCode _
                                         ,ByVal vStoreCode _
                                         )
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : vSupplierCode       ：仕入先CD
'*              : vDeliveryPatternCode：配送パターンCD
'*              : vStoreCode          ：店舗CD
'*  戻り値      : True:他ユーザ更新なし(OK)、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              :              更新対象が複数の発注店舗の食材の場合の更新処理不備を修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuAjax_update.asp", "afValidate_Exist_UpdateOtherUser")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      *  "
    xSql = xSql & "FROM "
    xSql = xSql & "    H_発注F  "
    xSql = xSql & "    INNER JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              *  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            WH_物流センター用発注入力  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            WH_物流センター用発注入力.SESSIONID = ? "
    xSql = xSql & "            AND WH_物流センター用発注入力.作成日時 = ? "
    xSql = xSql & "            AND WH_物流センター用発注入力.サーバー名 = ? "
    xSql = xSql & "            AND WH_物流センター用発注入力.企業CD = ?  "
    xSql = xSql & "            AND WH_物流センター用発注入力.仕入先CD = ? "
    xSql = xSql & "            AND WH_物流センター用発注入力.配送ﾊﾟﾀｰﾝCD = ? "
    xSql = xSql & "            AND WH_物流センター用発注入力.店舗CD = ? "
    xSql = xSql & "            AND WH_物流センター用発注入力.更新ﾌﾗｸﾞ = 1  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)            'サーバー名
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(vSupplierCode, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(vDeliveryPatternCode, 4, 0)  '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vStoreCode, 4, 0)            '店舗CD
    xSql = xSql & "    ) AS WH_物流センター用発注入力  "
    xSql = xSql & "        ON WH_物流センター用発注入力.店舗CD = H_発注F.店舗CD  "
    xSql = xSql & "        AND WH_物流センター用発注入力.部門CD = H_発注F.部門CD  "
    xSql = xSql & "        AND WH_物流センター用発注入力.仕入先CD = H_発注F.仕入先CD  "
    xSql = xSql & "        AND WH_物流センター用発注入力.配送ﾊﾟﾀｰﾝCD = H_発注F.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    H_発注F.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                         FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                        UNION "
    xSql = xSql & "                       SELECT DISTINCT 新企業CD "
    xSql = xSql & "                         FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                      ) "
    xSql = xSql & "    AND H_発注F.納品日 BETWEEN ? AND ? "
    xSql = xSql & "    AND H_発注F.更新日付 > ? "
    Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("d",1,apdateOrderingAssumedDate)),10)    '発注想定日+1日
    Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredTo,10)                                 '表示対象期間To
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                                         '更新日付
    
    Call csSQLMonitorLog("kensakuAjax_update.asp", "  afValidate_Exist_UpdateOtherUser",xSql,xParameterList)
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '他ユーザによる更新あり
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_UpdateOtherUser = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Sub asSetUpdateError(ByVal vSupplierName _
                    ,ByVal vDeliveryPatternName _
                    ,ByVal vOrderClosingTime _
                    ,ByVal vTargetCount _
                    ,ByRef rObjUpdateError _
                    )
'************************************************************************
'*  関数名      : Sub asSetUpdateError
'*  機能概要    : 更新エラーを配列に保持する
'*  引数        : vSupplierName       ：仕入先名
'*              : vDeliveryPatternName：配送パターン名
'*              : vOrderClosingTime   ：締時間
'*              : vTargetCount        ：対象件数
'*              : rObjUpdateError     ：更新エラー保持配列
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuAjax_update.asp", "asSetUpdateError")
    If IsArray(rObjUpdateError) Then
        Redim Preserve rObjUpdateError(Ubound(rObjUpdateError)+1)
    Else
        Redim rObjUpdateError(0)
    End If
    Set rObjUpdateError(Ubound(rObjUpdateError)) = New clsUpdateError
    rObjUpdateError(Ubound(rObjUpdateError)).SupplierName        = vSupplierName
    rObjUpdateError(Ubound(rObjUpdateError)).DeliveryPatternName = vDeliveryPatternName
    rObjUpdateError(Ubound(rObjUpdateError)).OrderClosingTime    = vOrderClosingTime
    rObjUpdateError(Ubound(rObjUpdateError)).TargetCount         = vTargetCount
End Sub

Function afUpdateTable(ByVal vSupplierCode _
                      ,ByVal vSalesOfficeCode _
                      ,ByVal vDeliveryPatternCode _
                      ,ByVal vStoreCode _
                      ,ByVal vUpdateDateTime _
                      ,ByRef rUpdateResultCount _
                      ,ByVal xOrderDate _
                      )
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの登録・更新
'*  引数        : vSupplierCode       ：仕入先CD
'*              : vSalesOfficeCode    ：営業所CD
'*              : vDeliveryPatternCode：配送パターンCD
'*              : vStoreCode          ：店舗CD
'*              : vUpdateDateTime     ：H_発注Fの更新日付
'*              : rUpdateResultCount  ：更新結果件数
'*              : xOrderDate          ：発注日
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              :              更新対象が複数の発注店舗の食材の場合の更新処理不備を修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuAjax_update.asp", "afUpdateTable")
    Const CON_IDX_STORECODE          = 0   '店舗コード
    Const CON_IDX_DEPARTMENTCODE     = 1   '部門コード
    Const CON_IDX_INGREDIENTSCODE    = 2   '食材コード
    Const CON_IDX_DELIVERYDATE_START = 3   '納品日0
    Const CON_IDX_ORDERCOUNT_START   = 31  '発注予定数量0
    Const CON_IDX_ORDERMONEY_START   = 59  '発注予定金額0

    Dim xSql
    Dim xParameterList
    Dim xDBResult_Select
    Dim xDBResult
    Dim xIdx
    Dim xIdx_Date
    Dim xDeliveryDate   '納品日
    
    afUpdateTable = False

    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' 対象仕入先、配送パターンのワークデータを取得
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [店舗CD] "               '0
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [食材CD] "
    xSql = xSql & "    , [納品日0] "            '3
    xSql = xSql & "    , [納品日1] "
    xSql = xSql & "    , [納品日2] "            '5
    xSql = xSql & "    , [納品日3] "
    xSql = xSql & "    , [納品日4] "
    xSql = xSql & "    , [納品日5] "
    xSql = xSql & "    , [納品日6] "
    xSql = xSql & "    , [納品日7] "            '10
    xSql = xSql & "    , [納品日8] "
    xSql = xSql & "    , [納品日9] "
    xSql = xSql & "    , [納品日10] "           
    xSql = xSql & "    , [納品日11] "
    xSql = xSql & "    , [納品日12] "           '15
    xSql = xSql & "    , [納品日13] "
    xSql = xSql & "    , [納品日14] "
    xSql = xSql & "    , [納品日15] "
    xSql = xSql & "    , [納品日16] "
    xSql = xSql & "    , [納品日17] "           '20
    xSql = xSql & "    , [納品日18] "
    xSql = xSql & "    , [納品日19] "
    xSql = xSql & "    , [納品日20] "
    xSql = xSql & "    , [納品日21] "
    xSql = xSql & "    , [納品日22] "           '25
    xSql = xSql & "    , [納品日23] "
    xSql = xSql & "    , [納品日24] "
    xSql = xSql & "    , [納品日25] "
    xSql = xSql & "    , [納品日26] "
    xSql = xSql & "    , [納品日27] "           '30
    xSql = xSql & "    , [発注量0] / [入数] "   '31
    xSql = xSql & "    , [発注量1] / [入数] "
    xSql = xSql & "    , [発注量2] / [入数] "
    xSql = xSql & "    , [発注量3] / [入数] "
    xSql = xSql & "    , [発注量4] / [入数] "   '35
    xSql = xSql & "    , [発注量5] / [入数] "
    xSql = xSql & "    , [発注量6] / [入数] "
    xSql = xSql & "    , [発注量7] / [入数] "
    xSql = xSql & "    , [発注量8] / [入数] "
    xSql = xSql & "    , [発注量9] / [入数] "   '40
    xSql = xSql & "    , [発注量10] / [入数] "
    xSql = xSql & "    , [発注量11] / [入数] "
    xSql = xSql & "    , [発注量12] / [入数] "
    xSql = xSql & "    , [発注量13] / [入数] "
    xSql = xSql & "    , [発注量14] / [入数] "  '45
    xSql = xSql & "    , [発注量15] / [入数] "
    xSql = xSql & "    , [発注量16] / [入数] "
    xSql = xSql & "    , [発注量17] / [入数] "
    xSql = xSql & "    , [発注量18] / [入数] "
    xSql = xSql & "    , [発注量19] / [入数] "  '50
    xSql = xSql & "    , [発注量20] / [入数] "
    xSql = xSql & "    , [発注量21] / [入数] "
    xSql = xSql & "    , [発注量22] / [入数] "
    xSql = xSql & "    , [発注量23] / [入数] "
    xSql = xSql & "    , [発注量24] / [入数] "  '55
    xSql = xSql & "    , [発注量25] / [入数] "
    xSql = xSql & "    , [発注量26] / [入数] "
    xSql = xSql & "    , [発注量27] / [入数] "
    xSql = xSql & "    , [発注量0] * [単価] "   '59
    xSql = xSql & "    , [発注量1] * [単価] "   '60
    xSql = xSql & "    , [発注量2] * [単価] "
    xSql = xSql & "    , [発注量3] * [単価] "   
    xSql = xSql & "    , [発注量4] * [単価] "
    xSql = xSql & "    , [発注量5] * [単価] "
    xSql = xSql & "    , [発注量6] * [単価] "   '65
    xSql = xSql & "    , [発注量7] * [単価] "
    xSql = xSql & "    , [発注量8] * [単価] "   
    xSql = xSql & "    , [発注量9] * [単価] "
    xSql = xSql & "    , [発注量10] * [単価] "
    xSql = xSql & "    , [発注量11] * [単価] "  '70
    xSql = xSql & "    , [発注量12] * [単価] "
    xSql = xSql & "    , [発注量13] * [単価] "  
    xSql = xSql & "    , [発注量14] * [単価] "
    xSql = xSql & "    , [発注量15] * [単価] "
    xSql = xSql & "    , [発注量16] * [単価] "  '75
    xSql = xSql & "    , [発注量17] * [単価] "
    xSql = xSql & "    , [発注量18] * [単価] "  
    xSql = xSql & "    , [発注量19] * [単価] "
    xSql = xSql & "    , [発注量20] * [単価] "
    xSql = xSql & "    , [発注量21] * [単価] "  '80
    xSql = xSql & "    , [発注量22] * [単価] "
    xSql = xSql & "    , [発注量23] * [単価] "  
    xSql = xSql & "    , [発注量24] * [単価] "
    xSql = xSql & "    , [発注量25] * [単価] "
    xSql = xSql & "    , [発注量26] * [単価] "  '85
    xSql = xSql & "    , [発注量27] * [単価] "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_物流センター用発注入力  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [仕入先CD] = ? "
    xSql = xSql & "    AND [営業所CD] = ? "
    xSql = xSql & "    AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND 表示区分 = 7 "
    xSql = xSql & "    AND 更新ﾌﾗｸﾞ = 1 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)            'サーバー名
    Call xParameterList.AddNumeric(vSupplierCode, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(vSalesOfficeCode, 4, 0)      '営業所CD
    Call xParameterList.AddNumeric(vDeliveryPatternCode, 4, 0)  '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vStoreCode, 4, 0)            '店舗CD

    Call csSQLMonitorLog("kensakuAjax_update.asp", "  afUpdateTable:1",xSql,xParameterList)
    Set xDBResult_Select = cfSelectArrayData(xSql, xParameterList, "afUpdateTable(kensakuAjax_update_1.asp)")
    Select Case xDBResult_Select.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '次のループへ
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult_Select.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    '--------------------------------------------------------
    ' H_発注Fの登録・更新処理
    '--------------------------------------------------------
    For xIdx = 0 To xDBResult_Select.RecordCnt -1
        For xIdx_Date = 0 To P_CON_ORDERCOUNT_MAX_INDEX
            If CLng(xDBResult_Select.RecordTbl(CON_IDX_DELIVERYDATE_START + xIdx_Date, xIdx)) > 0 Then
                '納品可能日(納品日index > 0)の場合

                '納品日を計算
                xDeliveryDate = cfFormatDateYMD(DateAdd("d",xIdx_Date,apdateDisplayPeriodCoveredFrom))

                'パラメータをクリア
                xParameterList.Clear()

                xSql = ""
                xSql = xSql & "MERGE INTO H_発注F AS A "
                xSql = xSql & "    USING "
                xSql = xSql & "    (SELECT "
                xSql = xSql & "        ?   AS 企業CD "
                xSql = xSql & "        , ? AS 旧企業CD "
                xSql = xSql & "        , ? AS 店舗CD "
                xSql = xSql & "        , ? AS 部門CD "
                xSql = xSql & "        , ? AS 仕入先CD "
                xSql = xSql & "        , ? AS 発注日 "
                xSql = xSql & "        , ? AS 納品日 "
                xSql = xSql & "        , ? AS 企業食材CD "
                xSql = xSql & "        , ? AS 発注数量 "
                xSql = xSql & "        , ? AS 発注金額 "
                xSql = xSql & "        , 0 AS 科目CD "
                xSql = xSql & "        , ? AS 営業所CD "
                xSql = xSql & "        , ? AS 配送ﾊﾟﾀｰﾝCD "
                xSql = xSql & "        , ? AS ﾕｰｻﾞID "
                xSql = xSql & "        , ? AS 更新日付 "
                xSql = xSql & "    ) AS B "
                xSql = xSql & "    ON "
                xSql = xSql & "    ( "
                xSql = xSql & "       A.企業CD IN (B.企業CD, B.旧企業CD) "
                xSql = xSql & "       AND A.店舗CD = B.店舗CD "
                xSql = xSql & "       AND A.部門CD = B.部門CD "
                xSql = xSql & "       AND A.科目CD = B.科目CD "
                xSql = xSql & "       AND A.仕入先CD = B.仕入先CD "
                xSql = xSql & "       AND A.納品日 = B.納品日 "
                xSql = xSql & "       AND A.企業食材CD = B.企業食材CD "
                xSql = xSql & "       AND A.配送ﾊﾟﾀｰﾝCD = B.配送ﾊﾟﾀｰﾝCD "
                xSql = xSql & "       AND A.発注締ﾌﾗｸﾞ = 0 "
                xSql = xSql & "    ) "
                xSql = xSql & "    WHEN MATCHED THEN "
                xSql = xSql & "        UPDATE SET "
                xSql = xSql & "             発注日 = B.発注日 "
                xSql = xSql & "            ,発注数量 = B.発注数量 "
                xSql = xSql & "            ,発注金額 = B.発注金額 "
                xSql = xSql & "            ,ﾕｰｻﾞID = B.ﾕｰｻﾞID "
                xSql = xSql & "            ,更新日付 = B.更新日付 "
                If xDBResult_Select.RecordTbl(CON_IDX_ORDERCOUNT_START + xIdx_Date,xIdx) > 0 Then
                    '発注数が0より大きい場合
                    xSql = xSql & "    WHEN NOT MATCHED THEN "
                    xSql = xSql & "        INSERT ( "
                    xSql = xSql & "            [企業CD] "
                    xSql = xSql & "            , [店舗CD] "
                    xSql = xSql & "            , [部門CD] "
                    xSql = xSql & "            , [仕入先CD] "
                    xSql = xSql & "            , [発注日] "
                    xSql = xSql & "            , [納品日] "
                    xSql = xSql & "            , [企業食材CD] "
                    xSql = xSql & "            , [発注数量] "
                    xSql = xSql & "            , [発注金額] "
                    xSql = xSql & "            , [科目CD] "
                    xSql = xSql & "            , [営業所CD] "
                    xSql = xSql & "            , [配送ﾊﾟﾀｰﾝCD] "
                    xSql = xSql & "            , [ﾕｰｻﾞID] "
                    xSql = xSql & "            , [更新日付] "
                    xSql = xSql & "        ) "
                    xSql = xSql & "        VALUES "
                    xSql = xSql & "        ( "
                    xSql = xSql & "             B.企業CD "
                    xSql = xSql & "            ,B.店舗CD "
                    xSql = xSql & "            ,B.部門CD "
                    xSql = xSql & "            ,B.仕入先CD "
                    xSql = xSql & "            ,B.発注日 "
                    xSql = xSql & "            ,B.納品日 "
                    xSql = xSql & "            ,B.企業食材CD "
                    xSql = xSql & "            ,B.発注数量 "
                    xSql = xSql & "            ,B.発注金額 "
                    xSql = xSql & "            ,B.科目CD "
                    xSql = xSql & "            ,B.営業所CD "
                    xSql = xSql & "            ,B.配送ﾊﾟﾀｰﾝCD "
                    xSql = xSql & "            ,B.ﾕｰｻﾞID "
                    xSql = xSql & "            ,B.更新日付 "
                    xSql = xSql & "        ) "
                End If
                xSql = xSql & ";"

                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                                     '企業CD
                Call xParameterList.AddNumeric(aplngOldKigyoCd, 8, 0)                                                       '旧企業CD
                Call xParameterList.AddNumeric(vStoreCode, 4, 0)                                                            '店舗CD
                Call xParameterList.AddNumeric(xDBResult_Select.RecordTbl(CON_IDX_DEPARTMENTCODE, xIdx), 4, 0)              '部門CD
                Call xParameterList.AddNumeric(vSupplierCode, 8, 0)                                                         '仕入先CD
                Call xParameterList.AddVarchar(xOrderDate, 10)                                                              '発注日
                Call xParameterList.AddVarchar(xDeliveryDate, 10)                                                           '納品日
                Call xParameterList.AddVarchar(xDBResult_Select.RecordTbl(CON_IDX_INGREDIENTSCODE, xIdx), 13)               '企業食材CD
                Call xParameterList.AddMoney(xDBResult_Select.RecordTbl(CON_IDX_ORDERCOUNT_START + xIdx_Date,xIdx))         '発注数量
                Call xParameterList.AddNumeric(xDBResult_Select.RecordTbl(CON_IDX_ORDERMONEY_START + xIdx_Date,xIdx),10,0)  '発注金額
                Call xParameterList.AddNumeric(vSalesOfficeCode, 4, 0)                                                      '営業所CD
                Call xParameterList.AddNumeric(vDeliveryPatternCode, 4, 0)                                                  '配送ﾊﾟﾀｰﾝCD
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)                                                         'ﾕｰｻﾞID
                Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                                         '更新日付

                'MERGE実行
                Call csSQLMonitorLog("kensakuAjax_update.asp", "  afUpdateTable:2",xSql,xParameterList)
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(kensakuAjax_update_2.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                    If xDBResult.RecordCnt Then
                        'アクションログ出力(更新対象)
                        Call asPutUserActionLog_Update(xDBResult_Select.RecordTbl(CON_IDX_INGREDIENTSCODE, xIdx) _
                                                      ,xDeliveryDate _
                                                      ,xDBResult_Select.RecordTbl(CON_IDX_ORDERCOUNT_START + xIdx_Date, xIdx) _
                                                      ,xDBResult_Select.RecordTbl(CON_IDX_ORDERMONEY_START + xIdx_Date, xIdx) _
                                                      ,"OK" _
                                                       )
                        rUpdateResultCount = rUpdateResultCount + 1
                    End If
                Case Else
                    'SQL_NG
                    'アクションログ出力(更新対象)
                    Call asPutUserActionLog_Update(xDBResult_Select.RecordTbl(CON_IDX_INGREDIENTSCODE, xIdx) _
                                                  ,xDeliveryDate _
                                                  ,xDBResult_Select.RecordTbl(CON_IDX_ORDERCOUNT_START + xIdx_Date, xIdx) _
                                                  ,xDBResult_Select.RecordTbl(CON_IDX_ORDERMONEY_START + xIdx_Date, xIdx) _
                                                  ,"NG" _
                                                  )

                    If xDBResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Exit Function
                End Select
            End If
        Next    'xIdx_Date
    Next    'xIdx
    Set xParameterList = Nothing

    afUpdateTable = True
    
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuAjax_update.asp", "asCreateJSON_MeisaiUpdate")
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_NO_DATA
        '"更新対象のデータがありませんでした。"
        xMessage = MSG_INF023
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_SAMEDATE_CHECKERROR
        '"日付をまたいでの入力はできません。検索からやり直してください。"
        xMessage = MSG_ERR048
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"                    : <% cwStr(aplngResultCode) %>
,"strResultMessage"                 : "<% Response.Write xMessage %>"
,"strResultTableOverClosingTime"    : [<%Call asCreateJSON_UpdateError(apObjUpdateErrorOverClosingTime)%>]
,"strResultTableOtherUserUpdate"    : [<%Call asCreateJSON_UpdateError(apObjUpdateErrorOtherUserUpdate)%>]
}
<%
End Sub

Sub asCreateJSON_UpdateError(ByVal vObjUpdateError)
'************************************************************************
'*  関数名      : Sub asCreateJSON_UpdateError()
'*  機能概要    : 結果JSONの更新エラー部分を生成
'*  引数        : vObjUpdateError：更新エラー保持配列
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuAjax_update.asp", "asCreateJSON_UpdateError")
    Dim xIdx
%>
<%If IsArray(vObjUpdateError) Then%>
    <%For xIdx = 0 To Ubound(vObjUpdateError)%>
        <%If xIdx <> 0 Then %>
                           ,
        <%End If%>
                            ["<%cwStr(vObjUpdateError(xIdx).SupplierName)%>","<%cwStr(vObjUpdateError(xIdx).DeliveryPatternName)%>","<%cwStr(vObjUpdateError(xIdx).OrderClosingTime)%>","<%cwStr(vObjUpdateError(xIdx).TargetCount)%>"]
    <%Next%>
<%End If%>
<%
End Sub
%>
