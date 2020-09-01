<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf420/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : StockMoveInputLayer_ajaxUpdate.asp
'*  機能概要    : 在庫移動入力更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Class clsExecutBatchTarget
    Public LogisticsCenterCode  '物流センターCD
    Public LogisticsCenterName  '物流センター名
    Public ResultMessage        '在庫計算処理状況
End Class
    Dim apObjExecutBatchTarget

Class clsStockMoveInputDestination
    Public LogisticsCenterCode  '物流センターCD
    Public MoveCount            '移動数
    Public MoveCountBeforeInput '移動数(変更前)
    Public LeadTime             'リードタイム
    Public LeadTimeBeforeInput  'リードタイム(変更前)
End Class
    Dim apObjStockMoveInputDestination  '移動先情報

    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "START")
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
    apstrWorkCreateDate             = apRequestDataMap.GetStr("strWorkCreateDate")              'ワーク作成日時
    apdateDisplayPeriodCoveredFrom  = apRequestDataMap.GetStr("dateDisplayPeriodCoveredFrom")   '表示対象期間(From)
    apdateDisplayPeriodCoveredTo    = apRequestDataMap.GetStr("hidDisplayPeriodCoveredTo")      '表示対象期間(To)

    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("在庫移動入力更新")
    
    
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
    Call asCreateHtml_StockMoveInputResult()

    Set apRequestDataMap = Nothing
    
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "END" & vbCrLf)
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "asAjaxMain")
    Dim xLogisticsCenterSupplierCode    '物流センター仕入先CD
    Dim xLogisticsCenterCode            '物流センターCD
    Dim xIngredientsCode                '企業食材CD
    Dim xTargetDate                     '対象年月日

    xLogisticsCenterSupplierCode = apRequestDataMap.GetStr("idLayerLogisticsCenterSupplierCode")    '物流センター仕入先CD
    xLogisticsCenterCode         = apRequestDataMap.GetStr("idLayerLogisticsCenterCode")            '物流センターCD
    xIngredientsCode             = apRequestDataMap.GetStr("idLayerIngredientsCode")                '企業食材CD
    xTargetDate                  = apRequestDataMap.GetStr("idLayerTargetDate")                     '対象年月日
    
    '--------------------------------------------------------
    ' 他ユーザ更新チェック
    '--------------------------------------------------------
    If Not afValidate_Exist_UpdateOtherUser(xLogisticsCenterSupplierCode _
                                           ,xLogisticsCenterCode _
                                           ,xIngredientsCode _
                                           ,xTargetDate _
                                            ) Then
        Exit Sub
    End If

    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic(xLogisticsCenterSupplierCode _
                       ,xLogisticsCenterCode _
                       ,xIngredientsCode _
                       ,xTargetDate _
                        ) Then
        objConn.CommitTrans

        '--------------------------------------------------------
        ' ワークテーブルの更新
        '--------------------------------------------------------
        If Not afUpdateWorkTable Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 理論在庫計算バッチの実行
        '--------------------------------------------------------
        If Not afExecuteBatch Then
            Exit Sub
        End If
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afValidate_Exist_UpdateOtherUser(ByVal vLogisticsCenterSupplierCode _
                                         ,ByVal vLogisticsCenterCode _
                                         ,ByVal vIngredientsCode _
                                         ,ByVal vTargetDate _
                                          )
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : vLogisticsCenterSupplierCode：物流ｾﾝﾀｰ仕入先CD
'*              : vLogisticsCenterCode：物流ｾﾝﾀｰCD
'*              : vIngredientsCode：企業食材CD
'*              : vTargetDate：対象年月日
'*  戻り値      : True:他ユーザ更新なし(OK)、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afValidate_Exist_UpdateOtherUser")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    *  "
    xSql = xSql & "FROM "
    xSql = xSql & "    G_物流ｾﾝﾀｰ在庫入力F  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = ? "
    xSql = xSql & "    AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD = ? "
    xSql = xSql & "    AND G_物流ｾﾝﾀｰ在庫入力F.企業CD = ? "
    xSql = xSql & "    AND G_物流ｾﾝﾀｰ在庫入力F.企業食材CD = ? "
    xSql = xSql & "    AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 = ? "
    xSql = xSql & "    AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = 4 "
    xSql = xSql & "    AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = 1 "
    xSql = xSql & "    AND G_物流ｾﾝﾀｰ在庫入力F.更新日付 > ? "

    Call xParameterList.AddNumeric(vLogisticsCenterSupplierCode, 8, 0)                                      '物流ｾﾝﾀｰ仕入先CD
    Call xParameterList.AddNumeric(vLogisticsCenterCode, 4, 0)                                              '物流ｾﾝﾀｰCD
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                                 '企業CD
    Call xParameterList.AddVarchar(vIngredientsCode, 13)                                                    '企業食材CD
    Call xParameterList.AddVarchar(vTargetDate, 10)                                                         '対象年月日
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("idLayerUpdateDateTimeForOtherUserCheck"), 19)   '更新日付
    
    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afValidate_Exist_UpdateOtherUser",xSql,xParameterList)
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(StockMoveInputLayer_ajaxUpdate.asp)")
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

Function afMainTransLogic(ByVal vLogisticsCenterSupplierCode _
                         ,ByVal vLogisticsCenterCode _
                         ,ByVal vIngredientsCode _
                         ,ByVal vTargetDate _
                          )
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : vLogisticsCenterSupplierCode：物流ｾﾝﾀｰ仕入先CD
'*              : vLogisticsCenterCode        ：物流ｾﾝﾀｰCD
'*              : vIngredientsCode            ：企業食材CD
'*              : vTargetDate                 ：対象年月日
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afMainTransLogic")
    Dim xRecordCount
    Dim xIdx
    Dim xExistsUpdateTargetFlg      '更新対象存在フラグ
    Dim xFirstRegistrationFlg       'ループ初回フラグ
    Dim xSourceID                   '移動元データのID
    Dim xDestinationID              '移動先データのID
    Dim xDestinationIDBeforeInput   '移動先データのID(変更前)

    Dim xSourceQuantity                 '移動元数量
    Dim xUpdateDateTime                 '更新日付

    Dim xDestinationLogisticsCenterName '移動先物流センター名称
    Dim xDestinationLogisticsCenterCode '移動先物流センターCD
    Dim xDestinationMoveCount           '移動先数量
    Dim xDestinationLeadTime            '移動先リードタイム
    Dim xDestinationLeadTimeBeforeInput '移動先リードタイム(変更前)
    Dim xDestinationMemo                '移動先メモ
    Dim xDestinationMemoBeforeInput     '移動先メモ(変更前)
    Dim xDestinationTargetDate          '移動先対象年月日
    
    Dim xDestinationUpdateCount         '移動先更新件数(アクションログ用)

    afMainTransLogic = False

    xSourceQuantity              = apRequestDataMap.GetStr("SourceQuantity")                        '移動元数量
    xUpdateDateTime              = cfSetDatetime()                                                  '更新日付

    xRecordCount = apRequestDataMap.GetLng("idDestinationLogisticsCenterRecordCount", 0)

    'アクションログ出力(在庫移動入力更新開始)
    Call asPutUserActionLog_StockMoveInputUpdate_Start(vTargetDate _
                                                      ,vLogisticsCenterCode _
                                                      ,vIngredientsCode _
                                                      )

    '在庫移動先物流センターの件数分ループ
    xExistsUpdateTargetFlg = False
    xFirstRegistrationFlg  = True
    xDestinationUpdateCount = 0
    For xIdx = 0 To xRecordCount -1
        '入力データに変更があるか確認
        If afIsStockMoveInputTarget(xIdx) Then
            xExistsUpdateTargetFlg = True

            '--------------------------------------------------------
            ' G_物流ｾﾝﾀｰ在庫入力F(移動元)データ登録・更新
            '--------------------------------------------------------
            If xFirstRegistrationFlg Then
                '初回のみ移動元データを登録する
                If Not afMergeStockMoveInputSource(vLogisticsCenterSupplierCode _
                                                   ,vLogisticsCenterCode _
                                                   ,vIngredientsCode _
                                                   ,vTargetDate _
                                                   ,xSourceQuantity _
                                                   ,xUpdateDateTime _
                                                   ,xSourceID _
                                                   ) Then
                    Exit Function
                End If

                Redim apObjExecutBatchTarget(0)
                Set apObjExecutBatchTarget(0) = New clsExecutBatchTarget
                apObjExecutBatchTarget(0).LogisticsCenterCode = vLogisticsCenterCode
                apObjExecutBatchTarget(0).LogisticsCenterName = apRequestDataMap.GetStr("idLayerLogisticsCenterName")
                xFirstRegistrationFlg = False
            End If

            '--------------------------------------------------------
            ' G_物流ｾﾝﾀｰ在庫入力F(移動先)データ登録・更新
            '--------------------------------------------------------
            xDestinationLogisticsCenterName = apRequestDataMap.GetStr("idDestinationLogisticsCenterName_Y" & cfZeroFmt(xIdx,2))
            xDestinationLogisticsCenterCode = apRequestDataMap.GetStr("idDestinationLogisticsCenterCode_Y" & cfZeroFmt(xIdx,2))
            xDestinationMoveCount           = apRequestDataMap.GetCur("idMoveCount_Y" & cfZeroFmt(xIdx,2),0)
            xDestinationLeadTime            = apRequestDataMap.GetStr("idLeadTime_Y" & cfZeroFmt(xIdx,2))
            xDestinationLeadTimeBeforeInput = apRequestDataMap.GetStr("idLeadTimeBeforeInput_Y" & cfZeroFmt(xIdx,2))
            xDestinationMemo                = apRequestDataMap.GetStr("idMemo_Y" & cfZeroFmt(xIdx,2))
            xDestinationMemoBeforeInput     = apRequestDataMap.GetStr("idMemoBeforeInput_Y" & cfZeroFmt(xIdx,2))

            If xDestinationLeadTime <> xDestinationLeadTimeBeforeInput Then
                'リードタイムが変更されている場合、既存のリードタイムのデータは数量を0で更新
                xDestinationTargetDate = cfFormatDateYMD(DateAdd("d",xDestinationLeadTimeBeforeInput,vTargetDate))
                If Not afUpdateStockMoveInputDestination(vLogisticsCenterSupplierCode _
                                                        ,xDestinationLogisticsCenterCode _
                                                        ,vIngredientsCode _
                                                        ,xDestinationTargetDate _
                                                        ,0 _
                                                        ,xDestinationLeadTimeBeforeInput _
                                                        ,xDestinationMemoBeforeInput _
                                                        ,xUpdateDateTime _
                                                        ,xDestinationIDBeforeInput _
                                                        ) Then
                    Exit Function
                End If
            End If

            '数量を入力された移動数で登録・更新
            xDestinationTargetDate = cfFormatDateYMD(DateAdd("d",xDestinationLeadTime,vTargetDate))
            If Not afMergeStockMoveInputDestination(vLogisticsCenterSupplierCode _
                                                    ,xDestinationLogisticsCenterCode _
                                                    ,vIngredientsCode _
                                                    ,xDestinationTargetDate _
                                                    ,xDestinationMoveCount _
                                                    ,xDestinationLeadTime _
                                                    ,xDestinationMemo _
                                                    ,xUpdateDateTime _
                                                    ,xDestinationLeadTime <> xDestinationLeadTimeBeforeInput _
                                                    ,xDestinationID _
                                                    ) Then
                'アクションログ出力(更新対象)
                Call asPutUserActionLog_StockMoveInputUpdate(xDestinationLogisticsCenterCode _
                                                            ,xDestinationMoveCount _
                                                            ,xDestinationLeadTime _
                                                            ,"NG" _
                                                            )
                Exit Function
            Else
                'アクションログ出力(更新対象)
                Call asPutUserActionLog_StockMoveInputUpdate(xDestinationLogisticsCenterCode _
                                                            ,xDestinationMoveCount _
                                                            ,xDestinationLeadTime _
                                                            ,"OK" _
                                                            )
            End If

            Redim Preserve apObjExecutBatchTarget(Ubound(apObjExecutBatchTarget)+1)
            Set apObjExecutBatchTarget(Ubound(apObjExecutBatchTarget)) = New clsExecutBatchTarget
            apObjExecutBatchTarget(Ubound(apObjExecutBatchTarget)).LogisticsCenterCode = xDestinationLogisticsCenterCode
            apObjExecutBatchTarget(Ubound(apObjExecutBatchTarget)).LogisticsCenterName = xDestinationLogisticsCenterName
            
            'ワーク更新用に移動先データを保持
            If IsArray(apObjStockMoveInputDestination) Then
                Redim Preserve apObjStockMoveInputDestination(Ubound(apObjStockMoveInputDestination)+1)
            Else
                Redim apObjStockMoveInputDestination(0)
            End If
            Set apObjStockMoveInputDestination(Ubound(apObjStockMoveInputDestination)) = New clsStockMoveInputDestination
            apObjStockMoveInputDestination(Ubound(apObjStockMoveInputDestination)).LogisticsCenterCode = xDestinationLogisticsCenterCode
            apObjStockMoveInputDestination(Ubound(apObjStockMoveInputDestination)).MoveCount = xDestinationMoveCount
            apObjStockMoveInputDestination(Ubound(apObjStockMoveInputDestination)).MoveCountBeforeInput = apRequestDataMap.GetStr("idMoveCountBeforeInput_Y" & cfZeroFmt(xIdx,2))
            apObjStockMoveInputDestination(Ubound(apObjStockMoveInputDestination)).LeadTime = xDestinationLeadTime
            apObjStockMoveInputDestination(Ubound(apObjStockMoveInputDestination)).LeadTimeBeforeInput = xDestinationLeadTimeBeforeInput
            '--------------------------------------------------------
            ' G_物流ｾﾝﾀｰ移動入力Fデータ登録・更新
            '--------------------------------------------------------
            If xDestinationID <> "" Then
                If Not afMergeStockMoveInputRelated(xSourceID _
                                                   ,xDestinationIDBeforeInput _
                                                   ,xDestinationID _
                                                   ,xUpdateDateTime _
                                                    ) Then
                    Exit Function
                End If
            End If


        End If
    Next

    If Not xExistsUpdateTargetFlg Then
        '更新対象が存在しない
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    End If

    'アクションログ出力(更新終了)
    Call asPutUserActionLog_Update_End(Ubound(apObjStockMoveInputDestination)+1)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afIsStockMoveInputTarget(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afIsStockMoveInputTarget()
'*  機能概要    : 在庫移動入力対象か判別する
'*  引数        : vIdx：移動先物流センターのインデックス
'*  戻り値      : True:在庫移動入力対象、False:非在庫移動入力対象
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afIsStockMoveInputTarget")
    Dim xMoveCount
    Dim xMoveCountBeforeInput
    Dim xLeadTime
    Dim xLeadTimeBeforeInput
    Dim xMemo
    Dim xMemoBeforeInput

    afIsStockMoveInputTarget = False

    xMoveCount            = apRequestDataMap.GetStr("idMoveCount_Y" & cfZeroFmt(vIdx,2))
    xMoveCountBeforeInput = apRequestDataMap.GetStr("idMoveCountBeforeInput_Y" & cfZeroFmt(vIdx,2))
    xLeadTime             = apRequestDataMap.GetStr("idLeadTime_Y" & cfZeroFmt(vIdx,2))
    xLeadTimeBeforeInput  = apRequestDataMap.GetStr("idLeadTimeBeforeInput_Y" & cfZeroFmt(vIdx,2))
    xMemo                 = apRequestDataMap.GetStr("idMemo_Y" & cfZeroFmt(vIdx,2))
    xMemoBeforeInput      = apRequestDataMap.GetStr("idMemoBeforeInput_Y" & cfZeroFmt(vIdx,2))

    If Len(xMoveCountBeforeInput) Then
        '入力前の移動数が空でない場合
        If (xMoveCount = xMoveCountBeforeInput) _
            And (xLeadTime = xLeadTimeBeforeInput) _
            And (xMemo = xMemoBeforeInput) Then
            '全ての項目(移動数AndリードタイムAndメモ)に変更が無い場合は非在庫移動入力対象
            afIsStockMoveInputTarget = False
            Exit Function
        End If
    Else
        '入力前の移動数が空の場合
        If xMoveCount = "" Then
            '移動数が空の場合は非在庫移動入力対象
            afIsStockMoveInputTarget = False
            Exit Function
        End If
    End If

    afIsStockMoveInputTarget = True
End Function

Function afMergeStockMoveInputSource(ByVal vLogisticsCenterSupplierCode _
                                    ,ByVal vLogisticsCenterCode _
                                    ,ByVal vIngredientsCode _
                                    ,ByVal vTargetDate _
                                    ,ByVal vSourceQuantity _
                                    ,ByVal vUpdateDateTime _
                                    ,ByRef rID _
                                    )
'************************************************************************
'*  関数名      : Function afMergeStockMoveInputSource
'*  機能概要    : G_物流ｾﾝﾀｰ在庫入力F(移動元)データ登録
'*  引数        : vLogisticsCenterSupplierCode：物流ｾﾝﾀｰ仕入先CD
'*              : vLogisticsCenterCode        ：物流ｾﾝﾀｰCD
'*              : vIngredientsCode            ：企業食材CD
'*              : vTargetDate                 ：対象年月日
'*              : vSourceQuantity             ：数量
'*              : vUpdateDateTime             ：更新日付
'*              : rID                         ：移動元ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afMergeStockMoveInputSource")
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afMergeStockMoveInputSource = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "MERGE INTO G_物流ｾﾝﾀｰ在庫入力F "
    xSql = xSql & "USING (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            ? AS 物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "            , ? AS 物流ｾﾝﾀｰCD "
    xSql = xSql & "            , ? AS 企業CD "
    xSql = xSql & "            , ? AS 企業食材CD "
    xSql = xSql & "            , ? AS 対象年月 "
    xSql = xSql & "            , ? AS 対象年月日 "
    xSql = xSql & "            , 4 AS 入力区分 "
    xSql = xSql & "            , 1 AS 入出庫区分 "
    xSql = xSql & "            , ? AS 数量 "
    xSql = xSql & "            , 0 AS ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "            , ? AS ﾕｰｻﾞID "
    xSql = xSql & "            , ? AS 更新日付 "
    xSql = xSql & "    ) AS 入力データ  "
    xSql = xSql & "        ON (  "
    xSql = xSql & "            G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = 入力データ.物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD = 入力データ.物流ｾﾝﾀｰCD  "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.企業CD = 入力データ.企業CD  "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.企業食材CD = 入力データ.企業食材CD "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 = 入力データ.対象年月日 "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = 入力データ.入力区分  "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = 入力データ.入出庫区分 "
    xSql = xSql & "        )  "
    xSql = xSql & "WHEN MATCHED THEN "
    xSql = xSql & "UPDATE SET "
    xSql = xSql & "    数量 = 入力データ.数量 "
    xSql = xSql & "    , ﾕｰｻﾞID = 入力データ.ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付 = 入力データ.更新日付 "
    xSql = xSql & "WHEN NOT MATCHED THEN  "
    xSql = xSql & "INSERT (  "
    xSql = xSql & "    [物流ｾﾝﾀｰ仕入先CD] "
    xSql = xSql & "    , [物流ｾﾝﾀｰCD] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [企業食材CD] "
    xSql = xSql & "    , [対象年月] "
    xSql = xSql & "    , [対象年月日] "
    xSql = xSql & "    , [入力区分] "
    xSql = xSql & "    , [入出庫区分] "
    xSql = xSql & "    , [数量] "
    xSql = xSql & "    , [ﾘｰﾄﾞﾀｲﾑ] "
    xSql = xSql & "    , [ﾕｰｻﾞID] "
    xSql = xSql & "    , [更新日付] "
    xSql = xSql & ")  "
    xSql = xSql & "VALUES (  "
    xSql = xSql & "    入力データ.物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "    , 入力データ.物流ｾﾝﾀｰCD "
    xSql = xSql & "    , 入力データ.企業CD "
    xSql = xSql & "    , 入力データ.企業食材CD "
    xSql = xSql & "    , 入力データ.対象年月 "
    xSql = xSql & "    , 入力データ.対象年月日 "
    xSql = xSql & "    , 入力データ.入力区分 "
    xSql = xSql & "    , 入力データ.入出庫区分 "
    xSql = xSql & "    , 入力データ.数量 "
    xSql = xSql & "    , 入力データ.ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "    , 入力データ.ﾕｰｻﾞID "
    xSql = xSql & "    , 入力データ.更新日付 "
    xSql = xSql & ")OUTPUT INSERTED.ID;"

    Call xParameterList.AddNumeric(vLogisticsCenterSupplierCode, 8, 0)  '物流ｾﾝﾀｰ仕入先CD
    Call xParameterList.AddNumeric(vLogisticsCenterCode, 4, 0)          '物流ｾﾝﾀｰCD
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD
    Call xParameterList.AddVarchar(vIngredientsCode, 13)                '企業食材CD
    Call xParameterList.AddVarchar(Left(vTargetDate,7), 10)             '対象年月
    Call xParameterList.AddVarchar(vTargetDate, 10)                     '対象年月日
    Call xParameterList.AddMoney(vSourceQuantity)                       '数量
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                 '更新日付

    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afMergeStockMoveInputSource",xSql,xParameterList)
    'MERGE実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afMergeStockMoveInputSource(StockMoveInputLayer_ajaxUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rID = xDBResult.FirstData
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing
        
    afMergeStockMoveInputSource = True
    
End Function

Function afUpdateStockMoveInputDestination(ByVal vLogisticsCenterSupplierCode _
                                          ,ByVal vLogisticsCenterCode _
                                          ,ByVal vIngredientsCode _
                                          ,ByVal vTargetDate _
                                          ,ByVal vSourceQuantity _
                                          ,ByVal vLeadTime _
                                          ,ByVal vMemo _
                                          ,ByVal vUpdateDateTime _
                                          ,ByRef rID _
                                          )
'************************************************************************
'*  関数名      : Function afUpdateStockMoveInputDestination
'*  機能概要    : G_物流ｾﾝﾀｰ在庫入力F(移動先)データ更新
'*  引数        : vLogisticsCenterSupplierCode：物流ｾﾝﾀｰ仕入先CD
'*              : vLogisticsCenterCode        ：物流ｾﾝﾀｰCD
'*              : vIngredientsCode            ：企業食材CD
'*              : vTargetDate                 ：対象年月日
'*              : vSourceQuantity             ：数量
'*              : vLeadTime                   ：リードタイム
'*              : vMemo                       ：メモ
'*              : vUpdateDateTime             ：更新日付
'*              : rID                         ：移動先ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afUpdateStockMoveInputDestination")
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateStockMoveInputDestination = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE G_物流ｾﾝﾀｰ在庫入力F  "
    xSql = xSql & "SET "
    xSql = xSql & "    [数量] = ? "
    xSql = xSql & "    , [ﾒﾓ] = ? "
    xSql = xSql & "    , [ﾕｰｻﾞID] = ? "
    xSql = xSql & "    , [更新日付] = ? "
    xSql = xSql & "OUTPUT INSERTED.ID "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [物流ｾﾝﾀｰ仕入先CD] = ? "
    xSql = xSql & "    AND [物流ｾﾝﾀｰCD] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [企業食材CD] = ? "
    xSql = xSql & "    AND [対象年月日] = ? "
    xSql = xSql & "    AND [入力区分] = 4 "
    xSql = xSql & "    AND [入出庫区分] = 2 "
    xSql = xSql & "    AND [ﾘｰﾄﾞﾀｲﾑ] = ? "

    Call xParameterList.AddMoney(vSourceQuantity)                       '数量
    Call xParameterList.AddVarchar(vMemo,50)                            'メモ
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                 '更新日付

    Call xParameterList.AddNumeric(vLogisticsCenterSupplierCode, 8, 0)  '物流ｾﾝﾀｰ仕入先CD
    Call xParameterList.AddNumeric(vLogisticsCenterCode, 4, 0)          '物流ｾﾝﾀｰCD
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD
    Call xParameterList.AddVarchar(vIngredientsCode, 13)                '企業食材CD
    Call xParameterList.AddVarchar(vTargetDate, 10)                     '対象年月日
    Call xParameterList.AddNumeric(vLeadTime,2,0)                       'リードタイム

    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afUpdateStockMoveInputDestination",xSql,xParameterList)
    'MERGE実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afUpdateStockMoveInputDestination(StockMoveInputLayer_ajaxUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rID = xDBResult.FirstData
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
 
    Set xParameterList = Nothing
        
    afUpdateStockMoveInputDestination = True
    
End Function

Function afMergeStockMoveInputDestination(ByVal vLogisticsCenterSupplierCode _
                                         ,ByVal vLogisticsCenterCode _
                                         ,ByVal vIngredientsCode _
                                         ,ByVal vTargetDate _
                                         ,ByVal vSourceQuantity _
                                         ,ByVal vLeadTime _
                                         ,ByVal vMemo _
                                         ,ByVal vUpdateDateTime _
                                         ,ByVal vLeadTimeChangeFlag _
                                         ,ByRef rID _
                                         )
'************************************************************************
'*  関数名      : Function afMergeStockMoveInputDestination
'*  機能概要    : G_物流ｾﾝﾀｰ在庫入力F(移動先)データ登録
'*  引数        : vLogisticsCenterSupplierCode：物流ｾﾝﾀｰ仕入先CD
'*              : vLogisticsCenterCode        ：物流ｾﾝﾀｰCD
'*              : vIngredientsCode            ：企業食材CD
'*              : vTargetDate                 ：対象年月日
'*              : vSourceQuantity             ：数量
'*              : vLeadTime                   ：リードタイム
'*              : vMemo                       ：メモ
'*              : vUpdateDateTime             ：更新日付
'*              : vLeadTimeChangeFlag         ：リードタイム変更フラグ
'*              : rID                         ：移動先ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afMergeStockMoveInputDestination")
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afMergeStockMoveInputDestination = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "MERGE INTO G_物流ｾﾝﾀｰ在庫入力F "
    xSql = xSql & "USING (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            ? AS 物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "            , ? AS 物流ｾﾝﾀｰCD "
    xSql = xSql & "            , ? AS 企業CD "
    xSql = xSql & "            , ? AS 企業食材CD "
    xSql = xSql & "            , ? AS 対象年月 "
    xSql = xSql & "            , ? AS 対象年月日 "
    xSql = xSql & "            , 4 AS 入力区分 "
    xSql = xSql & "            , 2 AS 入出庫区分 "
    xSql = xSql & "            , ? AS 数量 "
    xSql = xSql & "            , ? AS ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "            , ? AS ﾒﾓ "
    xSql = xSql & "            , ? AS ﾕｰｻﾞID "
    xSql = xSql & "            , ? AS 更新日付 "
    xSql = xSql & "    ) AS 入力データ  "
    xSql = xSql & "        ON (  "
    xSql = xSql & "            G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = 入力データ.物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD = 入力データ.物流ｾﾝﾀｰCD  "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.企業CD = 入力データ.企業CD  "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.企業食材CD = 入力データ.企業食材CD "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 = 入力データ.対象年月日 "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = 入力データ.入力区分  "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = 入力データ.入出庫区分 "
    xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.ﾘｰﾄﾞﾀｲﾑ = 入力データ.ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "        )  "
    xSql = xSql & "WHEN MATCHED THEN "
    xSql = xSql & "UPDATE SET "
    xSql = xSql & "    数量 = 入力データ.数量 "
    xSql = xSql & "    , ﾒﾓ = 入力データ.ﾒﾓ "
    xSql = xSql & "    , ﾕｰｻﾞID = 入力データ.ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付 = 入力データ.更新日付 "
    xSql = xSql & "WHEN NOT MATCHED THEN  "
    xSql = xSql & "INSERT (  "
    xSql = xSql & "    [物流ｾﾝﾀｰ仕入先CD] "
    xSql = xSql & "    , [物流ｾﾝﾀｰCD] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [企業食材CD] "
    xSql = xSql & "    , [対象年月] "
    xSql = xSql & "    , [対象年月日] "
    xSql = xSql & "    , [入力区分] "
    xSql = xSql & "    , [入出庫区分] "
    xSql = xSql & "    , [数量] "
    xSql = xSql & "    , [ﾘｰﾄﾞﾀｲﾑ] "
    xSql = xSql & "    , [ﾒﾓ] "
    xSql = xSql & "    , [ﾕｰｻﾞID] "
    xSql = xSql & "    , [更新日付] "
    xSql = xSql & ")  "
    xSql = xSql & "VALUES (  "
    xSql = xSql & "    入力データ.物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "    , 入力データ.物流ｾﾝﾀｰCD "
    xSql = xSql & "    , 入力データ.企業CD "
    xSql = xSql & "    , 入力データ.企業食材CD "
    xSql = xSql & "    , 入力データ.対象年月 "
    xSql = xSql & "    , 入力データ.対象年月日 "
    xSql = xSql & "    , 入力データ.入力区分 "
    xSql = xSql & "    , 入力データ.入出庫区分 "
    xSql = xSql & "    , 入力データ.数量 "
    xSql = xSql & "    , 入力データ.ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "    , 入力データ.ﾒﾓ "
    xSql = xSql & "    , 入力データ.ﾕｰｻﾞID "
    xSql = xSql & "    , 入力データ.更新日付 "
    If vLeadTimeChangeFlag Then
        'リードタイムが変更されている場合は、G_物流ｾﾝﾀｰ移動入力FのUPDATE用に必ずIDを取得
        xSql = xSql & ")OUTPUT INSERTED.ID;"
    Else
        'リードタイムが変更されていない場合は、G_物流ｾﾝﾀｰ移動入力FのUPDATEは不要なのでINSERTの時のみIDを取得
        xSql = xSql & ")OUTPUT CASE $ACTION WHEN 'INSERT' THEN INSERTED.ID ELSE NULL END;"
    End If

    Call xParameterList.AddNumeric(vLogisticsCenterSupplierCode, 8, 0)  '物流ｾﾝﾀｰ仕入先CD
    Call xParameterList.AddNumeric(vLogisticsCenterCode, 4, 0)          '物流ｾﾝﾀｰCD
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD
    Call xParameterList.AddVarchar(vIngredientsCode, 13)                '企業食材CD
    Call xParameterList.AddVarchar(Left(vTargetDate,7), 10)             '対象年月
    Call xParameterList.AddVarchar(vTargetDate, 10)                     '対象年月日
    Call xParameterList.AddMoney(vSourceQuantity)                       '数量
    Call xParameterList.AddNumeric(vLeadTime,2,0)                       'リードタイム
    Call xParameterList.AddVarchar(vMemo,50)                            'メモ
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                 '更新日付

    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afMergeStockMoveInputDestination",xSql,xParameterList)
    'MERGE実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afMergeStockMoveInputDestination(StockMoveInputLayer_ajaxUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rID = xDBResult.FirstData
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
 
    Set xParameterList = Nothing
        
    afMergeStockMoveInputDestination = True
    
End Function

Function afMergeStockMoveInputRelated(ByVal vSourceID _
                                     ,ByVal vDestinationIDBeforeInput _
                                     ,ByVal vDestinationID _
                                     ,ByVal vUpdateDateTime _
                                    )
'************************************************************************
'*  関数名      : Function afMergeStockMoveInputRelated
'*  機能概要    : G_物流ｾﾝﾀｰ移動入力Fデータ登録・更新
'*  引数        : vSourceID                 ：移動元ID
'*              : vDestinationIDBeforeInput ：移動先ID(変更前)
'*              : vDestinationID            ：移動先ID
'*              : vUpdateDateTime           ：更新日付
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afMergeStockMoveInputRelated")
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afMergeStockMoveInputRelated = False
    
    Set xParameterList = New ParameterList

    If Len(vDestinationIDBeforeInput) Then
        '移動先ID(変更前)が空で無い場合(リードタイムが変更された場合)
        xSql = ""
        xSql = xSql & "UPDATE G_物流ｾﾝﾀｰ移動入力F "
        xSql = xSql & "SET "
        xSql = xSql & "    [移動先ID] = ? "
        xSql = xSql & "    , [ﾕｰｻﾞID] = ? "
        xSql = xSql & "    , [更新日付] = ? "
        xSql = xSql & "WHERE "
        xSql = xSql & "    [移動元ID] = ? "
        xSql = xSql & "    AND [移動先ID] = ? "
        Call xParameterList.AddNumeric(vDestinationID,32, 0)            '移動先ID
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ﾕｰｻﾞID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)             '更新日付
        Call xParameterList.AddNumeric(vSourceID,32, 0)                 '移動元ID
        Call xParameterList.AddNumeric(vDestinationIDBeforeInput,32, 0) '移動先ID(変更前)
    Else
        xSql = ""
        xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ移動入力F( "
        xSql = xSql & "	[移動元ID] "
        xSql = xSql & "   ,[移動先ID] "
        xSql = xSql & "   ,[ﾕｰｻﾞID] "
        xSql = xSql & "   ,[更新日付] "
        xSql = xSql & ")VALUES( "
        xSql = xSql & "    ? "
        xSql = xSql & "   ,? "
        xSql = xSql & "   ,? "
        xSql = xSql & "   ,? "
        xSql = xSql & ") "
        Call xParameterList.AddNumeric(vSourceID,32, 0)         '移動元ID
        Call xParameterList.AddNumeric(vDestinationID,32, 0)    '移動先ID
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)     '更新日付
    End If

    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afMergeStockMoveInputRelated",xSql,xParameterList)
    'INSERTorUPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afMergeStockMoveInputRelated(StockMoveInputLayer_ajaxUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
 
    Set xParameterList = Nothing
        
    afMergeStockMoveInputRelated = True
    
End Function

Function afUpdateWorkTable()
'************************************************************************
'*  関数名      : Function afUpdateWorkTable
'*  機能概要    : ワークテーブルを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afUpdateWorkTable")
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Dim xStoreCode                      '店舗CD
    Dim xDepartmentCode                 '部門CD
    Dim xIngredientsCode                '食材CD

    Dim xOrderCountIndex                '更新する発注量のインデックス
    Dim xOrderCountColumnName           '更新する発注量の列名
    Dim xDisplayPeriodCoveredToIndex    '表示対象期間(To)のインデックス
    Dim xTheoryStockCountColumnName     '更新する理論在庫数の列名
    Dim xTempSubQuery
    Dim xUpdateMoveCount                '更新用移動数
    Dim xReceiveCountColumnName         '更新する入荷数の列名
    Dim xReceiveCountColumnNameBefore   '更新する入荷数の列名(変更前)

    Dim xIdx                            'インデックス(ループ用)
    Dim xIdx_Days                       'インデックス(日付ループ用)

    afUpdateWorkTable = False
    
    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' 移動元ワークデータ更新
    '--------------------------------------------------------
    xStoreCode       = apRequestDataMap.GetStr("idLayerStoreCode")      '店舗CD
    xDepartmentCode  = apRequestDataMap.GetStr("idLayerDepartmentCode") '部門CD
    xIngredientsCode = apRequestDataMap.GetStr("idLayerIngredientsCode")'食材CD
    xOrderCountIndex = apRequestDataMap.GetLng("idLayerLinkIndex_X",0)  '更新する発注数のインデックス

    '伝なし移動数(表示区分=5)を更新
    xOrderCountColumnName = "発注量" & xOrderCountIndex                 '更新する発注量の列名

    xSql = ""
    xSql = xSql & "UPDATE WH_物流センター用発注入力  "
    xSql = xSql & "SET "
    xSql = xSql & "    " & xOrderCountColumnName & " = ? "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [部門CD] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [表示区分] = 5 "

    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("SourceQuantity"), 8, 0) '移動元数量
    Call xParameterList.AddVarchar(Session.SessionID, 20)                           'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                         '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                           'サーバー名
    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("KigyoCode"), 8, 0)      '企業CD
    Call xParameterList.AddNumeric(xStoreCode, 4, 0)                                '店舗CD
    Call xParameterList.AddNumeric(xDepartmentCode, 4, 0)                           '部門CD
    Call xParameterList.AddVarchar(xIngredientsCode, 13)                            '食材CD

    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afUpdateWorkTable:1",xSql,xParameterList)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkTable(StockMoveInputLayer_ajaxUpdate.asp_1)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        aplngResultCode = P_CON_RESULT_CODE_MEISAI_REDISPLAY_FAILED
        Set xParameterList = Nothing
        Exit Function
    End Select

    'パラメータをクリア
    xParameterList.Clear()

    '入力されたセル以降(表示対象期間(To)まで)の実在庫数(表示区分=8)を取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "     発注量0   "
    xSql = xSql & "    , 発注量1  "
    xSql = xSql & "    , 発注量2  "
    xSql = xSql & "    , 発注量3  "
    xSql = xSql & "    , 発注量4  "
    xSql = xSql & "    , 発注量5  "
    xSql = xSql & "    , 発注量6  "
    xSql = xSql & "    , 発注量7  "
    xSql = xSql & "    , 発注量8  "
    xSql = xSql & "    , 発注量9  "
    xSql = xSql & "    , 発注量10  "
    xSql = xSql & "    , 発注量11  "
    xSql = xSql & "    , 発注量12  "
    xSql = xSql & "    , 発注量13  "
    xSql = xSql & "    , 発注量14  "
    xSql = xSql & "    , 発注量15  "
    xSql = xSql & "    , 発注量16  "
    xSql = xSql & "    , 発注量17  "
    xSql = xSql & "    , 発注量18  "
    xSql = xSql & "    , 発注量19  "
    xSql = xSql & "    , 発注量20  "
    xSql = xSql & "    , 発注量21  "
    xSql = xSql & "    , 発注量22  "
    xSql = xSql & "    , 発注量23  "
    xSql = xSql & "    , 発注量24  "
    xSql = xSql & "    , 発注量25  "
    xSql = xSql & "    , 発注量26  "
    xSql = xSql & "    , 発注量27  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_物流センター用発注入力  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [部門CD] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [表示区分] = 8 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                     '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'サーバー名
    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("KigyoCode"), 8, 0)  '企業CD
    Call xParameterList.AddNumeric(xStoreCode, 4, 0)                            '店舗CD
    Call xParameterList.AddNumeric(xDepartmentCode, 4, 0)                       '部門CD
    Call xParameterList.AddVarchar(xIngredientsCode, 13)                        '食材CD

    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afUpdateWorkTable:2",xSql,xParameterList)
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afUpdateWorkTable:2(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    'パラメータをクリア
    xParameterList.Clear()

    '入力されたセル以降(表示対象期間(To)まで)の理論在庫数(表示区分=6)を更新
    xDisplayPeriodCoveredToIndex = DateDiff("d",apdateDisplayPeriodCoveredFrom,apdateDisplayPeriodCoveredTo)    '表示対象期間(To)のインデックスを求める
    For xIdx_Days = xOrderCountIndex To xDisplayPeriodCoveredToIndex
        If Not IsNull(xDBResult.RecordTbl(xIdx_Days, 0)) Then
            '実在庫データが存在する場合、その日以降の理論在庫数の更新は行わない
            Exit For
        End If

        If Len(xTheoryStockCountColumnName ) Then
            xTheoryStockCountColumnName = xTheoryStockCountColumnName & " , "
        End If
        xTheoryStockCountColumnName = xTheoryStockCountColumnName & "発注量" & xIdx_Days & " = 発注量" & xIdx_Days & " + ? "  '現在の理論在庫数に発注数(入力前後の差)を足す
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("TheoryStockCountDifference", 0), 8, 0)  '理論在庫数(入力前後の差)
    Next

    xSql = ""
    xSql = xSql & "UPDATE WH_物流センター用発注入力  "
    xSql = xSql & "SET "
    xSql = xSql & "    " & xTheoryStockCountColumnName
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [部門CD] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [表示区分] = 6 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                     '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'サーバー名
    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("KigyoCode"), 8, 0)  '企業CD
    Call xParameterList.AddNumeric(xStoreCode, 4, 0)                            '店舗CD
    Call xParameterList.AddNumeric(xDepartmentCode, 4, 0)                       '部門CD
    Call xParameterList.AddVarchar(xIngredientsCode, 13)                        '食材CD

    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afUpdateWorkTable:3",xSql,xParameterList)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkTable:3(StockMoveInputLayer_ajaxUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        aplngResultCode = P_CON_RESULT_CODE_MEISAI_REDISPLAY_FAILED
        Set xParameterList = Nothing
        Exit Function
    End Select

    '--------------------------------------------------------
    ' 移動先ワークデータ更新
    '--------------------------------------------------------
    For xIdx = 0 To Ubound(apObjStockMoveInputDestination)

        If xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTime <= xDisplayPeriodCoveredToIndex Then
            '移動先更新対象が表示対象期間内(表示対象期間To以下)場合のみ、移動先ワークデータを更新する

            'パラメータをクリア
            xParameterList.Clear()

            '入力されたセル以降(表示対象期間(To)まで)の実在庫数(表示区分=8)を取得
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "     発注量0   "
            xSql = xSql & "    , 発注量1  "
            xSql = xSql & "    , 発注量2  "
            xSql = xSql & "    , 発注量3  "
            xSql = xSql & "    , 発注量4  "
            xSql = xSql & "    , 発注量5  "
            xSql = xSql & "    , 発注量6  "
            xSql = xSql & "    , 発注量7  "
            xSql = xSql & "    , 発注量8  "
            xSql = xSql & "    , 発注量9  "
            xSql = xSql & "    , 発注量10  "
            xSql = xSql & "    , 発注量11  "
            xSql = xSql & "    , 発注量12  "
            xSql = xSql & "    , 発注量13  "
            xSql = xSql & "    , 発注量14  "
            xSql = xSql & "    , 発注量15  "
            xSql = xSql & "    , 発注量16  "
            xSql = xSql & "    , 発注量17  "
            xSql = xSql & "    , 発注量18  "
            xSql = xSql & "    , 発注量19  "
            xSql = xSql & "    , 発注量20  "
            xSql = xSql & "    , 発注量21  "
            xSql = xSql & "    , 発注量22  "
            xSql = xSql & "    , 発注量23  "
            xSql = xSql & "    , 発注量24  "
            xSql = xSql & "    , 発注量25  "
            xSql = xSql & "    , 発注量26  "
            xSql = xSql & "    , 発注量27  "
            xSql = xSql & "FROM "
            xSql = xSql & "    WH_物流センター用発注入力  "
            xSql = xSql & "WHERE "
            xSql = xSql & "    WH_物流センター用発注入力.SESSIONID = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.[作成日時] = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.[サーバー名] = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.[企業CD] = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.[食材CD] = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.[表示区分] = 8  "
            xSql = xSql & "    AND WH_物流センター用発注入力.[物流ｾﾝﾀｰCD] = ? "

            Call xParameterList.AddVarchar(Session.SessionID, 20)                                           'SESSIONID
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                                         '作成日時
            Call xParameterList.AddVarchar(cfGetServerName(), 20)                                           'サーバー名
            Call xParameterList.AddNumeric(apRequestDataMap.GetStr("KigyoCode"), 8, 0)                      '企業CD
            Call xParameterList.AddVarchar(xIngredientsCode, 13)                                            '食材CD
            Call xParameterList.AddNumeric(apObjStockMoveInputDestination(xIdx).LogisticsCenterCode, 4, 0)  '物流ｾﾝﾀｰCD

            Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afUpdateWorkTable:4",xSql,xParameterList)
            Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afUpdateWorkTable:4(kensakuLoad_meisai.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                'メイン画面に表示されている物流センターの場合、ワークテーブルを更新する

                'パラメータをクリア
                xParameterList.Clear()

                xTheoryStockCountColumnName = ""
                If (apObjStockMoveInputDestination(xIdx).LeadTime <> apObjStockMoveInputDestination(xIdx).LeadTimeBeforeInput) And (CStr(apObjStockMoveInputDestination(xIdx).MoveCount) = apObjStockMoveInputDestination(xIdx).MoveCountBeforeInput) Then
                    'リードタイム変更した かつ 移動数は変更していない場合、リードタイム変更前後でリードタイムが短いセルの理論在庫数を更新
                    If apObjStockMoveInputDestination(xIdx).LeadTime < apObjStockMoveInputDestination(xIdx).LeadTimeBeforeInput Then
                        '変更後のリードタイムが小さい場合、現在の理論在庫数に移動数を足す
                        xTheoryStockCountColumnName = "WH_物流センター用発注入力.発注量" & xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTime & " = WH_物流センター用発注入力.発注量" & xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTime & " + ? "
                    Else
                        '変更前のリードタイムが小さい場合、現在の理論在庫数から移動数を引く
                        xTheoryStockCountColumnName = "WH_物流センター用発注入力.発注量" & xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTimeBeforeInput & " = WH_物流センター用発注入力.発注量" & xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTimeBeforeInput & " - ? "  '現在の理論在庫数から移動数を引く
                    End If
                    Call xParameterList.AddMoney(apObjStockMoveInputDestination(xIdx).MoveCount)  '移動先移動数
                Else
                    '入力されたセル以降(表示対象期間(To)まで)の理論在庫数(表示区分=6)を更新
                    For xIdx_Days = xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTime To xDisplayPeriodCoveredToIndex
                        If Not IsNull(xDBResult.RecordTbl(xIdx_Days, 0)) Then
                            '実在庫データが存在する場合、その日以降の理論在庫数の更新は行わない
                            Exit For
                        End If
                        If Len(xTheoryStockCountColumnName ) Then
                            xTheoryStockCountColumnName = xTheoryStockCountColumnName & " , "
                        End If
                        xTheoryStockCountColumnName = xTheoryStockCountColumnName & "WH_物流センター用発注入力.発注量" & xIdx_Days & " = WH_物流センター用発注入力.発注量" & xIdx_Days & " + ? "  '現在の理論在庫数に発注数(入力前後の差)を足す
                        Call xParameterList.AddMoney(apObjStockMoveInputDestination(xIdx).MoveCount - cfTryCCur(apObjStockMoveInputDestination(xIdx).MoveCountBeforeInput,0))  '移動先移動数の入力前後の差
                    Next
                End If

                xSql = ""
                xSql = xSql & "UPDATE WH_物流センター用発注入力  "
                xSql = xSql & "SET "
                xSql = xSql & "    " & xTheoryStockCountColumnName
                xSql = xSql & "FROM "
                xSql = xSql & "    WH_物流センター用発注入力  "
                xSql = xSql & "WHERE "
                xSql = xSql & "    WH_物流センター用発注入力.SESSIONID = ? "
                xSql = xSql & "    AND WH_物流センター用発注入力.[作成日時] = ? "
                xSql = xSql & "    AND WH_物流センター用発注入力.[サーバー名] = ? "
                xSql = xSql & "    AND WH_物流センター用発注入力.[企業CD] = ? "
                xSql = xSql & "    AND WH_物流センター用発注入力.[食材CD] = ? "
                xSql = xSql & "    AND WH_物流センター用発注入力.[表示区分] = 6  "
                xSql = xSql & "    AND WH_物流センター用発注入力.[物流ｾﾝﾀｰCD] = ? "

                Call xParameterList.AddVarchar(Session.SessionID, 20)                                           'SESSIONID
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                                         '作成日時
                Call xParameterList.AddVarchar(cfGetServerName(), 20)                                           'サーバー名
                Call xParameterList.AddNumeric(apRequestDataMap.GetStr("KigyoCode"), 8, 0)                      '企業CD
                Call xParameterList.AddVarchar(xIngredientsCode, 13)                                            '食材CD
                Call xParameterList.AddNumeric(apObjStockMoveInputDestination(xIdx).LogisticsCenterCode, 4, 0)  '物流ｾﾝﾀｰCD

                Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afUpdateWorkTable:5",xSql,xParameterList)
                'UPDATE実行
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkTable:5(StockMoveInputLayer_ajaxUpdate.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    aplngResultCode = P_CON_RESULT_CODE_MEISAI_REDISPLAY_FAILED
                    Set xParameterList = Nothing
                    Exit Function
                End Select

                'パラメータをクリア
                xParameterList.Clear()

                '入荷数(表示区分=2)を更新
                'ワークのリードタイムの変更前と変更後の位置を更新する
                xReceiveCountColumnName =       "発注量" & xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTime'更新する発注量の列名、移動元のインデックスにリードタイムを加算する

                If apObjStockMoveInputDestination(xIdx).LeadTime <> apObjStockMoveInputDestination(xIdx).LeadTimeBeforeInput Then
                    'リードタイムが変わっている場合、変更後の移動数で更新する
                    xUpdateMoveCount = apObjStockMoveInputDestination(xIdx).MoveCount
                Else
                    'リードタイムが変わっていない場合、移動数の変更前後の差分で更新する
                    xUpdateMoveCount = apObjStockMoveInputDestination(xIdx).MoveCount - cfTryCCur(apObjStockMoveInputDestination(xIdx).MoveCountBeforeInput,0)
                End If

                xSql = ""
                xSql = xSql & "UPDATE WH_物流センター用発注入力  "
                xSql = xSql & "SET "
                xSql = xSql & "    " & xReceiveCountColumnName & " = ISNULL(" & xReceiveCountColumnName & ",0) + ? "
                Call xParameterList.AddMoney(xUpdateMoveCount)    '移動先数量
                If (apObjStockMoveInputDestination(xIdx).MoveCountBeforeInput <> "") And (apObjStockMoveInputDestination(xIdx).LeadTime <> apObjStockMoveInputDestination(xIdx).LeadTimeBeforeInput) Then
                    '変更前移動数が入力されていた、かつリードタイムが変わっている場合、変更前の入荷数を更新する
                    xReceiveCountColumnNameBefore = "発注量" & xOrderCountIndex + apObjStockMoveInputDestination(xIdx).LeadTimeBeforeInput
                    xSql = xSql & "    ," & xReceiveCountColumnNameBefore & " = " &  xReceiveCountColumnNameBefore & " - ? "
                    Call xParameterList.AddMoney(xUpdateMoveCount)'移動先数量
                End If
                xSql = xSql & "WHERE "
                xSql = xSql & "    SESSIONID = ? "
                xSql = xSql & "    AND [作成日時] = ? "
                xSql = xSql & "    AND [サーバー名] = ? "
                xSql = xSql & "    AND [企業CD] = ? "
                xSql = xSql & "    AND [食材CD] = ? "
                xSql = xSql & "    AND [表示区分] = 2 "
                xSql = xSql & "    AND [物流ｾﾝﾀｰCD] = ? "

                Call xParameterList.AddVarchar(Session.SessionID, 20)                                           'SESSIONID
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                                         '作成日時
                Call xParameterList.AddVarchar(cfGetServerName(), 20)                                           'サーバー名
                Call xParameterList.AddNumeric(apRequestDataMap.GetStr("KigyoCode"), 8, 0)                      '企業CD
                Call xParameterList.AddVarchar(xIngredientsCode, 13)                                            '食材CD
                Call xParameterList.AddNumeric(apObjStockMoveInputDestination(xIdx).LogisticsCenterCode, 4, 0)  '物流ｾﾝﾀｰCD
    

                Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afUpdateWorkTable:6",xSql,xParameterList)
                'UPDATE実行
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkTable:6(StockMoveInputLayer_ajaxUpdate.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    aplngResultCode = P_CON_RESULT_CODE_MEISAI_REDISPLAY_FAILED
                    Set xParameterList = Nothing
                    Exit Function
                End Select
            Case SQL_DATA_NONE
                'メイン画面に表示されていない物流センターの場合、次の移動先物流センターへ。
            Case Else
                'SQL_NG
                If xDBResult.IsSystemRetryPossible() Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select
        End If
    Next
    
    Set xParameterList = Nothing
        
    afUpdateWorkTable = True
    
End Function

Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afExecuteBatch()
'*  機能概要    : 理論在庫計算バッチの実行
'*  引数        : 無し
'*  戻り値      : True:在庫移動入力対象、False:非在庫移動入力対象
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afExecuteBatch")
On Error Resume Next
    Dim xCreateDateTime '作成日時
    Dim xIdx            'Index
    Dim xIsRunningBatch 'バッチ実行中フラグ(True：実行中、False：実行中でない)
	Dim xstrArgument    '引数
	Dim xShell          'オブジェクト

    afExecuteBatch = False

	'--------------------------------------------------
    '●引数                 桁
    ' ①ｾｯｼｮﾝID             20  必須（空白でうめること）
    ' ①作成日時            19  必須
    ' ②企業CD               8  0埋め
    ' ②物流ｾﾝﾀｰ仕入先CD     8  0埋め
    ' ②物流ｾﾝﾀｰCD           4  0埋め
    ' ②企業食材CD          13  13桁まで空白でうめること
    ' ②指定日               8  yyyyMMdd
	'--------------------------------------------------
    '※引数①と②は別引数という位置づけでﾀﾞﾌﾞﾙｺｰﾃｰｼｮﾝで区切って渡す
    '例)GGP390.exe "            123456782011/06/25 12:12:12""12345678000000001000      001234520151201"

    '作成日時に現在日時をセット
    xCreateDateTime = cfSetDatetime()
    For xIdx = 0 To Ubound(apObjExecutBatchTarget)
        If Not afCheckRunningBatch(apObjExecutBatchTarget(xIdx).LogisticsCenterCode,xIsRunningBatch) Then
            apObjExecutBatchTarget(xIdx).ResultMessage = "在庫計算処理実行中チェックでエラーが発生しました。"
            '次のループへ
        Else
            If xIsRunningBatch Then
                '理論在庫計算バッチが実行中の場合
                apObjExecutBatchTarget(xIdx).ResultMessage = "他ユーザまたは定期バッチにより在庫計算処理中のため実行できませんでした。<br>(定期処理をお待ちいただくか、在庫帳票より在庫計算処理を実行ください)"
                '次のループへ
            Else
	            '引数作成
	            xstrArgument = """"
	            xstrArgument = xstrArgument & Right(Space(20) & Session.SessionID,20)                                               'セッションID
	            xstrArgument = xstrArgument & xCreateDateTime                                                                       '作成日時
	            xstrArgument = xstrArgument & """ """
	            xstrArgument = xstrArgument & Right("0000000" & aplngLogonKigyoCd,8)                                                '企業CD
	            xstrArgument = xstrArgument & Right("0000000" & apRequestDataMap.GetStr("idLayerLogisticsCenterSupplierCode"),8)    '物流ｾﾝﾀｰ仕入先CD
	            xstrArgument = xstrArgument & Right("000" & apObjExecutBatchTarget(xIdx).LogisticsCenterCode,4)                     '物流ｾﾝﾀｰCD
	            xstrArgument = xstrArgument & Right(Space(13) & apRequestDataMap.GetStr("idLayerIngredientsCode"),13)               '企業食材CD
	            xstrArgument = xstrArgument & Replace(apRequestDataMap.GetStr("idLayerTargetDate"),"/","")                          '指定日
	            xstrArgument = xstrArgument & """"

	            'exeの実行
	            Set xShell = Server.CreateObject("WScript.Shell")
	            xShell.Run SERVER_EXEPATH & "\BATCH\GGP390\GGP390.exe" & " " & xstrArgument
	            Set xShell = Nothing

                'セッションID、作成日時が同じでEXEを実行するとPK_W_処理状況でPRIMARY KEY 違反になるので作成日時に1秒加算する
                xCreateDateTime = cfFormatDateTime(DateAdd("s",1,xCreateDateTime))

                If Err.Number = 0 Then
                    apObjExecutBatchTarget(xIdx).ResultMessage = "在庫計算処理を実行しました。"
                Else
                    apObjExecutBatchTarget(xIdx).ResultMessage = "在庫計算処理実行でエラーが発生しました。"
                End If
            End If
        End If
    Next

    afExecuteBatch = True
End Function

Function afCheckRunningBatch(ByVal vLogisticsCenterCode,ByRef rIsRunningBatch)
'************************************************************************
'*  関数名      : Function afCheckRunningBatch
'*  機能概要    : バッチが実行中かチェック
'*  引数        : vLogisticsCenterCode：チェック対象の物流センターCD
'*              : rIsRunningBatch     ：True：実行中、False：実行中でない
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "afCheckRunningBatch")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckRunningBatch = False
    
    Set xParameterList = New ParameterList

    rIsRunningBatch = False
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    M_物流ｾﾝﾀｰ.ﾊﾞｯﾁ起動日時  "
    xSql = xSql & "   ,M_物流ｾﾝﾀｰ.ﾊﾞｯﾁ終了日時  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_物流ｾﾝﾀｰ  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_物流ｾﾝﾀｰ.仕入先CD = ? "
    xSql = xSql & "    AND M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD = ? "

    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("idLayerLogisticsCenterSupplierCode"), 8, 0) '物流ｾﾝﾀｰ仕入先CD
    Call xParameterList.AddNumeric(vLogisticsCenterCode, 4, 0)                                          '物流ｾﾝﾀｰCD
    
    Call csSQLMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "  afCheckRunningBatch",xSql,xParameterList)
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckRunningBatch(StockMoveInputLayer_ajaxUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordTbl(0, 0) <> "" And xDBResult.RecordTbl(1, 0) = "" Then
            'ﾊﾞｯﾁ起動日時が空でない かつ ﾊﾞｯﾁ終了日時が空 の場合、バッチ実行中
            rIsRunningBatch = True
        End If
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCheckRunningBatch = True
End Function

Sub asCreateHtml_StockMoveInputResult()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 在庫移動入力更新結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("StockMoveInputLayer_ajaxUpdate.asp", "asCreateHtml_StockMoveInputResult")
    Dim xMessage
    Dim xIdx
    Dim xReDisplayFlg
    Dim xDestinationLogisticsCenterCodeCSV

    xReDisplayFlg = 0

    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
        xReDisplayFlg = 1
    Case G_CON_RESULT_CODE_NO_DATA
        '"更新対象のデータがありませんでした。。"
        xMessage = MSG_INF023
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br>（再表示ボタンより画面を再表示することができます）"
        xMessage = MSG_ERR061
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_MEISAI_REDISPLAY_FAILED
        '"画面再表示処理に失敗しました。検索からやり直してください。"
        xMessage = MSG_ERR060
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select

    'メイン画面反映用に移動先物流センターCDをセット
    xDestinationLogisticsCenterCodeCSV = ""
    If IsArray(apObjExecutBatchTarget) Then
        For xIdx = 0 To Ubound(apObjExecutBatchTarget)
            If xDestinationLogisticsCenterCodeCSV <> "" Then
                xDestinationLogisticsCenterCodeCSV = xDestinationLogisticsCenterCodeCSV & ","
            End If
            If apRequestDataMap.GetStr("idLayerLogisticsCenterCode") <> apObjExecutBatchTarget(xIdx).LogisticsCenterCode Then
                '移動元物流センターCDは省く
                xDestinationLogisticsCenterCodeCSV = xDestinationLogisticsCenterCodeCSV & apObjExecutBatchTarget(xIdx).LogisticsCenterCode
            End If
        Next
    End If

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div align="center">
    <table>
        <tr>
            <td>
                <div class="forMessage"><%=xMessage%></div><% 'Because a tag is needed.%>
                <%If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then%>
                    <input type="hidden" id="idSourceQuantity" value="<%cwStr(apRequestDataMap.GetStr("SourceQuantity"))%>" />
                    <br />
                    <table class="tbl_radius tbl_shadow tbl_border">
                        <tr>
                            <td class="cell_header cell_center">
                                物流センター名
                            </td>
                            <td class="cell_header cell_center">
                                在庫計算処理状況
                            </td>
                        </tr>
                        <%For xIdx = 0 To Ubound(apObjExecutBatchTarget)%>
                        <tr>
                            <td class="cell_field">
                                <% cwStr(apObjExecutBatchTarget(xIdx).LogisticsCenterName) %>
                            </td>
                            <td class="cell_field">
                                <%=apObjExecutBatchTarget(xIdx).ResultMessage%><% 'Because a tag is needed.%>
                            </td>
                        </tr>
                        <%Next %>
                    </table>
                    <input type="hidden" id="idDestinationLogisticsCenterCodeCSV" value="<%cwStr(xDestinationLogisticsCenterCodeCSV)%>" />
                <%Else%>
                    <td>
                        <img src="<% cwStr(G_CON_IMG_BTN_REDISPLAY) %>" id="imgRedisplay_Layer" class="img_button" />
                    </td>
                <%End If%>
                <input type="hidden" id="idReDisplayFlg" value="<%cwStr(xReDisplayFlg)%>" />
            </td>
        </tr>
    </table>
</div>
<%  
End Sub
%>
