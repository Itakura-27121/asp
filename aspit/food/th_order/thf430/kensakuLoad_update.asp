<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf430/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'*              : Rev 20.6.5   No.139 ホンダ開発様の発注入力における仕様改修の件（s-1063） by 川村
'************************************************************************
    Dim apListOfShimeTimeOver   '締時間またぎエラーによる未処理リスト
    Dim apListOfExistShimeZumi  '締済みデータありによる未処理リスト
    Dim apListOfUpdateOther     '他ユーザ更新ありによる未処理リスト
    Dim apListOfUpdateError     '更新処理エラーによる未処理リスト
    Dim aplngRecordCnt          'レコード件数
    Dim aplngUpdateCnt          '更新件数
    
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngRecordCnt      = apRequestDataMap.GetLng("lngRecordCnt", 0)
    aplngUpdateCnt      = 0
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("更新")
    Call csWriteDebugLog("(kensakuLoad_update.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
    
    '--------------------------------------------------------
    ' 未処理情報リスト初期化
    '--------------------------------------------------------
    Set apListOfShimeTimeOver   = New UntreatedInfoList
    Set apListOfExistShimeZumi  = New UntreatedInfoList
    Set apListOfUpdateOther     = New UntreatedInfoList
    Set apListOfUpdateError     = New UntreatedInfoList
    apListOfShimeTimeOver.Message   = MSG_ERR050 '"締時間を跨いで入力した以下条件の発注データは更新できませんでした。"
    apListOfExistShimeZumi.Message  = MSG_ERR051 '"以下条件のデータは一部の食材が既に締められていたため更新できませんでした。<br />検索処理から再度行ってください。"
    apListOfUpdateOther.Message     = MSG_ERR052 '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
    apListOfUpdateError.Message     = MSG_ERR053 '"以下条件の発注データの更新処理に失敗しました。<br />検索処理から再度行ってください。"
    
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
    Call asCreateHtml_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂・吉村
'************************************************************************
    Const X_CON_IDX_KENSU             = 0 '件数
    Const X_CON_IDX_TENPO_CD          = 1 '店舗CD
    Const X_CON_IDX_SHIIRESAKI_CD     = 2 '仕入先CD
    Const X_CON_IDX_EIGYOSHO_CD       = 3 '営業所CD
    Const X_CON_IDX_HAISOU_PATTERN_CD = 4 '配送ﾊﾟﾀｰﾝCD
    Const X_CON_IDX_NOUHIN_DATE       = 5 '納品日
    Const X_CON_IDX_SHIIRESAKI_NAME   = 6 '仕入先名
    
    Dim xDBResult
    Dim xIdx
    Dim xUpdateDateTime     '更新日時
    Dim xHacchuShimeJikan   '発注締時間
    Dim xCheckOKFlag        'チェックOKフラグ
    Dim xlngHN_Number       '発注書兼納品書番号
    Dim xstrLogonUserName   'ログオンユーザ名
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 日付跨ぎチェック
    '--------------------------------------------------------
    If Not afCheckSameDate() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 更新対象データ取得
    '--------------------------------------------------------
    If Not afGetUpdateTargetData(xDBResult) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' ログオンユーザ名取得
    '--------------------------------------------------------
    If Not afGetLogonUserName(xstrLogonUserName) Then
        Exit Sub
    End If
    
    '更新対象データ分ループ ここから
    '仕入先CD・配送ﾊﾟﾀｰﾝCD・納品日単位
    For xIdx = 0 To xDBResult.RecordCnt - 1
        xCheckOKFlag = True '初期化
        
        '更新日付をセットする
        xUpdateDateTime = cfSetDatetime()
        
        '発注締時間跨ぎチェック
        If Not afCheckShimeTimeOver(xDBResult.RecordTbl(X_CON_IDX_TENPO_CD, xIdx) _
                                   ,xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_CD, xIdx) _
                                   ,xDBResult.RecordTbl(X_CON_IDX_EIGYOSHO_CD, xIdx) _
                                   ,xDBResult.RecordTbl(X_CON_IDX_HAISOU_PATTERN_CD, xIdx) _
                                   ,apstrReqHatchuSoteibi _
                                   ,xUpdateDateTime _
                                   ,xHacchuShimeJikan _
                                   ) Then
            '未処理情報リストに追加し、次のループ処理へ
            Call apListOfShimeTimeOver.Add(xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_NAME, xIdx), xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx), xHacchuShimeJikan, xDBResult.RecordTbl(X_CON_IDX_KENSU, xIdx))
            xCheckOKFlag = False
        End If
        
        '食材単位の締済みチェック
        If xCheckOKFlag Then
            If Not afCheckShimeZumi(xDBResult.RecordTbl(X_CON_IDX_TENPO_CD, xIdx) _
                                   ,xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_CD, xIdx) _
                                   ,xDBResult.RecordTbl(X_CON_IDX_HAISOU_PATTERN_CD, xIdx) _
                                   ,xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx) _
                                   ) Then
                '未処理情報リストに追加し、次のループ処理へ
                Call apListOfExistShimeZumi.Add(xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_NAME, xIdx), xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx), xHacchuShimeJikan, xDBResult.RecordTbl(X_CON_IDX_KENSU, xIdx))
                xCheckOKFlag = False
            End If
        End If
        
        '他ユーザ更新チェック
        If xCheckOKFlag Then
            If Not afCheckUpdateAnotherUser(xDBResult.RecordTbl(X_CON_IDX_TENPO_CD, xIdx) _
                                           ,xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_CD, xIdx) _
                                           ,xDBResult.RecordTbl(X_CON_IDX_HAISOU_PATTERN_CD, xIdx) _
                                           ,xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx) _
                                           ) Then
                '未処理情報リストに追加し、次のループ処理へ
                Call apListOfUpdateOther.Add(xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_NAME, xIdx), xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx), xHacchuShimeJikan, xDBResult.RecordTbl(X_CON_IDX_KENSU, xIdx))
                xCheckOKFlag = False
            End If
        End If
        
        If xCheckOKFlag Then
            'トランザクション開始
            objConn.BeginTrans
            '発注書兼納品書番号の取得
            If afGetHacchushoAndNouhinsho_Number(xDBResult.RecordTbl(X_CON_IDX_TENPO_CD, xIdx) _
                                                ,xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_CD, xIdx) _
                                                ,xDBResult.RecordTbl(X_CON_IDX_HAISOU_PATTERN_CD, xIdx) _
                                                ,xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx) _
                                                ,xUpdateDateTime _
                                                ,xlngHN_Number _
                                                ) Then
                objConn.CommitTrans
            Else
                objConn.RollbackTrans
                '未処理情報リストに追加し、次のループ処理へ
                Call apListOfUpdateError.Add(xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_NAME, xIdx), xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx), xHacchuShimeJikan, xDBResult.RecordTbl(X_CON_IDX_KENSU, xIdx))
                xCheckOKFlag = False
            End If
        End If
        
        If xCheckOKFlag Then
            'トランザクション開始
            objConn.BeginTrans
            
            'H_発注Fの登録
            If afUpdate_H_HacchuF(xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_CD, xIdx) _
                                 ,xDBResult.RecordTbl(X_CON_IDX_HAISOU_PATTERN_CD, xIdx) _
                                 ,xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx) _
                                 ,xlngHN_Number _
                                 ,xUpdateDateTime _
                                 ,xstrLogonUserName _
                                 ) Then
                'コミット
                objConn.CommitTrans
            Else
                'ロールバック
                objConn.RollbackTrans
                
                '未処理情報リストに追加し、次のループ処理へ
                Call apListOfUpdateError.Add(xDBResult.RecordTbl(X_CON_IDX_SHIIRESAKI_NAME, xIdx), xDBResult.RecordTbl(X_CON_IDX_NOUHIN_DATE, xIdx), xHacchuShimeJikan, xDBResult.RecordTbl(X_CON_IDX_KENSU, xIdx))
            End If
        End If
    Next
    '更新対象データ分ループ ここまで
End Sub

Function afCheckSameDate()
'************************************************************************
'*  関数名      : afCheckSameDate
'*  機能概要    : 日付跨ぎチェック
'*  引数        : なし
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'************************************************************************
    Dim xObjOrder_cpt
    Dim xOrderingAssumedDate_Search
    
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
    apstrReqHatchuSoteibi = xObjOrder_cpt.cfGetHatchuSoteibi()
    Set xObjOrder_cpt = Nothing
    If apstrReqHatchuSoteibi = "" Then
        '戻り値が空の場合は異常終了
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    '検索時刻時点の発注想定日 <> 現在時刻の発注想定日 の場合、エラーメッセージを表示
    If Left(xOrderingAssumedDate_Search,10) <> apstrReqHatchuSoteibi Then
        aplngResultCode = P_CON_RESULT_CODE_UPDATE_DATE_PAST
        Exit Function
    End If
    
    afCheckSameDate = True
End Function

Function afGetUpdateTargetData(ByRef rDBResult)
'************************************************************************
'*  関数名      : afGetUpdateTargetData
'*  機能概要    : 更新対象データ取得
'*  引数        : ByRef rDBResult : 更新対象データリストのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂＆吉村
'*              : Rev 20.6.5   No.139 ホンダ開発様の発注入力における仕様改修の件（s-1063） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetUpdateTargetData = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      COUNT(*)                 AS 件数 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.店舗CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.仕入先CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.営業所CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.納品日 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.仕入先名  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_発注入力更新ソフメリ対応 WITH (NOLOCK)  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_発注入力更新ソフメリ対応.SESSIONID = ? "
    xSql = xSql & "    AND WH_発注入力更新ソフメリ対応.作成日時 = ? "
    xSql = xSql & "    AND WH_発注入力更新ソフメリ対応.サーバー名 = ? "
    xSql = xSql & "    AND "
    xSql = xSql & "    ("
    xSql = xSql & "      ("
    xSql = xSql & "        WH_発注入力更新ソフメリ対応.更新ﾌﾗｸﾞ = 1"
    xSql = xSql & "        OR"
    xSql = xSql & "        WH_発注入力更新ソフメリ対応.摘要更新ﾌﾗｸﾞ = 1"
    xSql = xSql & "      )"
    xSql = xSql & "      AND"
    xSql = xSql & "      ("
    xSql = xSql & "        (WH_発注入力更新ソフメリ対応.ID = 'NEW' AND WH_発注入力更新ソフメリ対応.発注量 <> 0)"
    xSql = xSql & "        OR"
    xSql = xSql & "        (WH_発注入力更新ソフメリ対応.ID <> 'NEW')"
    xSql = xSql & "      )"
    xSql = xSql & "    )  "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    WH_発注入力更新ソフメリ対応.店舗CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.仕入先CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.営業所CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.納品日 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.仕入先名  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    WH_発注入力更新ソフメリ対応.仕入先CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.納品日 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名
    
    'SQL発行
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afGetUpdateTargetData(kensakuLoad_update.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        afGetUpdateTargetData = True
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_NO_UPDATE
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetLogonUserName(ByRef rstrLogonUserName)
'************************************************************************
'*  関数名      : afGetLogonUserName
'*  機能概要    : ログオンユーザ名取得
'*  引数        : ByRef rstrLogonUserName : 更新対象データリストのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetLogonUserName = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT CONVERT(varchar(40), [ﾕｰｻﾞ名]) FROM [M_ユーザ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ﾕｰｻﾞID] = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)       'ﾕｰｻﾞID
    
    'SQL発行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetLogonUserName(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetLogonUserName = True
        rstrLogonUserName = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG, SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afCheckShimeTimeOver(ByVal vlngTenpoCd _
                             ,ByVal vlngShiiresakiCd _
                             ,ByVal vlngEigyoshoCd _
                             ,ByVal vlngHaisouPatternCd _
                             ,ByVal vstrHacchuDate _
                             ,ByVal vstrUpdateDateTime _
                             ,ByRef rstrHacchuShimeTime _
                             )
'************************************************************************
'*  関数名      : afCheckShimeTimeOver
'*  機能概要    : 仕入先配送パターンの発注締時間を取得する
'*  引数        : vlngTenpoCd           ：店舗CD
'*              : vlngShiiresakiCd      ：仕入先CD
'*              : vlngEigyoshoCd        ：営業所CD
'*              : vlngHaisouPatternCd   ：配送パターンCD
'*              : vstrHacchuDate        ：発注日
'*              : vstrUpdateDateTime    ：更新日時
'*              : rstrHacchuShimeTime   ：発注締時間
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : vbs_order_cpt.aspのcfGetShiireShimeTimeを元に作成
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'************************************************************************
    Dim xWkYobi
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTempDateTimeForCheck   'チェック用締日時
    
    afCheckShimeTimeOver = False
    
    rstrHacchuShimeTime = ""
    xWkYobi = WeekDay(vstrHacchuDate, 1)
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & "  [発注締時間] "
    xSql = xSql & "FROM [M_発注締時間] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "AND   [企業CD] IN (0, ?) "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] IN (99999, ?) "
    xSql = xSql & "AND   [店舗CD] IN (0, ?) "
    xSql = xSql & "AND   [営業所CD] IN (0, ?) "
    xSql = xSql & "AND   (   [発注曜日] = ? "
    xSql = xSql & "       OR [発注日] = ?) "
    xSql = xSql & "AND   [当日納品区分] = 0 "
    Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)      '仕入先CD
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(vlngHaisouPatternCd, 5, 0)   '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)           '店舗CD
    Call xParameterList.AddNumeric(vlngEigyoshoCd, 4, 0)        '営業所CD
    Call xParameterList.AddNumeric(xWkYobi, 1, 0)               '発注曜日
    Call xParameterList.AddVarchar(vstrHacchuDate, 10)          '発注日
    xSql = xSql & "ORDER BY [発注日], [店舗CD] DESC, [営業所CD] DESC, [企業CD] DESC, [配送ﾊﾟﾀｰﾝCD]"
    
    'RECOMPILE無しに設定する
    xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
    
    'SQL発行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckShimeTimeOver(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrHacchuShimeTime = xDBResult.FirstData
    Case SQL_DATA_NONE
        '締時間設定無し ⇒ チェック不要
        afCheckShimeTimeOver = True
        Exit Function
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
    
    'チェック用締日時をセット
    If rstrHacchuShimeTime < Mid(apstrWorkCreateDate,12,5) Then
        'ワーク作成日時が締時間を過ぎている場合
        '翌日の締日時をチェック用締日時にセット
        xTempDateTimeForCheck = cfFormatDateYMD(DateAdd("d",1,apstrWorkCreateDate)) & " " & rstrHacchuShimeTime
    Else
        'ワーク作成日時が締時間を過ぎていない場合
        '同日の締日時をチェック用締日時にセット
        xTempDateTimeForCheck = cfFormatDateYMD(apstrWorkCreateDate) & " " & rstrHacchuShimeTime
    End If
    
    '締時間跨ぎチェック実施
    If xTempDateTimeForCheck > apstrWorkCreateDate And xTempDateTimeForCheck <= vstrUpdateDateTime Then
        '更新日時がチェック用締日時を過ぎている場合、締時間を跨いでいる
        afCheckShimeTimeOver = False
    Else
        '更新日時がチェック用締日時を過ぎていない場合、締時間を跨いでいない
        afCheckShimeTimeOver = True
    End If
End Function


Public Function afCheckShimeZumi(ByVal vlngTenpoCd _
                                ,ByVal vlngShiiresakiCd _
                                ,ByVal vlngHaisouPatternCd _
                                ,ByVal vstrNouhinDate _
                                )
'************************************************************************
'*  関数名      : afCheckShimeZumi
'*  機能概要    : 食材単位の締済みチェックを行う
'*  引数        : vlngTenpoCd           ：店舗CD
'*              : vlngShiiresakiCd      ：仕入先CD
'*              : vlngHaisouPatternCd   ：配送パターンCD
'*              : vstrNouhinDate        ：納品日
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : vbs_order_cpt.aspのcfCheckShimeZumiを元に作成
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckShimeZumi = False
    
    Set xParameterList = New ParameterList
    
    'H_発注Fに存在し、今回更新対象となったデータの中で、締処理されているデータがないかチェック
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM "
    xSql = xSql & "    H_発注F AS H  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    H.企業CD = ? "
    xSql = xSql & "    AND H.店舗CD = ? "
    xSql = xSql & "    AND H.仕入先CD = ? "
    xSql = xSql & "    AND H.配送ﾊﾟﾀｰﾝCD = ? "
    xSql = xSql & "    AND H.納品日 = ? "
    xSql = xSql & "    AND H.締日時 <> '' "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)           '店舗CD
    Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)      '仕入先CD
    Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddVarchar(vstrNouhinDate, 10)          '納品日
    
    xSql = xSql & "    AND EXISTS (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              'X'  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            WH_発注入力更新ソフメリ対応 AS W  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            W.SESSIONID = ? "
    xSql = xSql & "            AND W.作成日時 = ? "
    xSql = xSql & "            AND W.サーバー名 = ? "
    xSql = xSql & "            AND W.更新ﾌﾗｸﾞ = 1 "
    xSql = xSql & "            AND W.ID <> 'NEW' "
    xSql = xSql & "            AND W.ID = CONVERT(VARCHAR, H.ID) "
    xSql = xSql & "    )  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名
    
    'SQL発行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckShimeZumi(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'チェックNG
    Case SQL_DATA_NONE
        afCheckShimeZumi = True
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


Function afCheckUpdateAnotherUser(ByVal vlngTenpoCd _
                                 ,ByVal vlngShiiresakiCd _
                                 ,ByVal vlngHaisouPatternCd _
                                 ,ByVal vstrNouhinDate _
                                 )
'************************************************************************
'*  関数名      : afCheckUpdateAnotherUser
'*  機能概要    : 他ユーザ更新チェック処理を行う 
'*  引数        : vlngTenpoCd           ：店舗CD
'*              : vlngShiiresakiCd      ：仕入先CD
'*              : vlngHaisouPatternCd   ：配送パターンCD
'*              : vstrNouhinDate        ：納品日
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : vbs_order_cpt.aspのcfCheckUpdateAnotherUserを元に作成
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckUpdateAnotherUser = False
    
    Set xParameterList = New ParameterList
    
    '検索実行日時以降に、今回更新対象の食材がH_発注Fに更新されていないかチェック
    '「＠ワーク検索日時 < H_発注F．更新日時」 の場合、同食材に対して他ユーザが更新処理を行ったとみなす。
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM "
    xSql = xSql & "    H_発注F AS H  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    H.企業CD = ? "
    xSql = xSql & "    AND H.店舗CD = ? "
    xSql = xSql & "    AND H.仕入先CD = ? "
    xSql = xSql & "    AND H.配送ﾊﾟﾀｰﾝCD = ? "
    xSql = xSql & "    AND H.納品日 = ? "
    xSql = xSql & "    AND H.発注締ﾌﾗｸﾞ = 0  "
    xSql = xSql & "    AND H.更新日付 > ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)           '店舗CD
    Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)      '仕入先CD
    Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddVarchar(vstrNouhinDate, 10)          '納品日
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '更新日付
    
    xSql = xSql & "    AND EXISTS (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              'X'  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            WH_発注入力更新ソフメリ対応 AS W  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            W.SESSIONID = ? "
    xSql = xSql & "            AND W.作成日時 = ? "
    xSql = xSql & "            AND W.サーバー名 = ? "
    xSql = xSql & "            AND (  "
    xSql = xSql & "                (W.更新ﾌﾗｸﾞ = 1)  "
    xSql = xSql & "                AND (  "
    xSql = xSql & "                        (W.ID = 'NEW' AND W.発注量 > 0) OR (W.ID <> 'NEW')  "
    xSql = xSql & "                ) "
    xSql = xSql & "            )  "
    xSql = xSql & "            AND W.企業CD = H.企業CD  "
    xSql = xSql & "            AND W.店舗CD = H.店舗CD  "
    xSql = xSql & "            AND W.仕入先CD = H.仕入先CD  "
    xSql = xSql & "            AND W.配送ﾊﾟﾀｰﾝCD = H.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "            AND W.納品日 = H.納品日  "
    xSql = xSql & "            AND W.食材CD = H.企業食材CD "
    xSql = xSql & "    )  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名
    
    'SQL発行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckUpdateAnotherUser(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        afCheckUpdateAnotherUser = True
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


Function afGetHacchushoAndNouhinsho_Number(ByVal vlngTenpoCd, ByVal vlngShiiresakiCd, ByVal vlngHaisouPatternCd, ByVal vstrNouhinDate, ByVal vstrUpdateDateTime, ByRef rlngHN_Number)
'************************************************************************
'*  関数名      : afGetHacchushoAndNouhinsho_Number
'*  機能概要    : 発注書兼納品書番号の取得
'*  引数        : ByVal vlngTenpoCd         ：店舗CD(IN)
'*              : ByVal vlngShiiresakiCd    ：仕入先CD(IN)
'*              : ByVal vlngHaisouPatternCd ：配送パターンCD(IN)
'*              : ByVal vstrNouhinDate      ：納品日(IN)
'*              : ByVal vstrUpdateDateTime  ：更新日時(IN)
'*              : ByRef rlngHN_Number       ：発注書兼納品書番号(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : トランザクション内処理
'*              : 楽観的な方法で番号を取得する。
'*              : [H_発注F]の読み込み後に[H_発注F]への登録がされてしまうと、
'*              : 同一になる予定の番号が分かれてしまうがレアケースとして許容する。
'*              : また、採番後に登録処理がエラーになると空き番号が出るがこれも許容する。
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetHacchushoAndNouhinsho_Number = False
    
    '○[H_発注F]から取得できた場合それを採用
    
    Set xParameterList = New ParameterList
    'SQL文([H_発注F]から取得・ここはNOLOCKで読む)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " MAX(発注書兼納品書番号) AS 更新用番号"
    xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 店舗CD = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    xSql = xSql & " AND 納品日 = ?"
    xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ?"
    xSql = xSql & " AND 発注締ﾌﾗｸﾞ = 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)           '店舗CD
    Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)      '仕入先CD
    Call xParameterList.AddVarchar(vstrNouhinDate, 10)          '納品日
    Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '配送ﾊﾟﾀｰﾝCD
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetHacchushoAndNouhinsho_Number:1(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If Not IsNull(xDBResult.FirstData) Then
            '取得成功
            rlngHN_Number = xDBResult.FirstData
            afGetHacchushoAndNouhinsho_Number = True
            Set xParameterList = Nothing
            Exit Function
        End If
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetHacchushoAndNouhinsho_Number:1(kensakuLoad_update.asp)", "DATA_NONE:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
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
    xParameterList.Clear()
    
    
    '○[H_発注F]から取得できなかった場合、[M_発注書兼納品書番号管理]から採番する
    'SQL文([M_発注書兼納品書番号管理]から取得・ここから更新ロック)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [最終番号] AS 更新用番号"
    xSql = xSql & " FROM [M_発注書兼納品書番号管理] WITH(ROWLOCK, UPDLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetHacchushoAndNouhinsho_Number:2(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '取得成功
        rlngHN_Number = xDBResult.FirstData
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetHacchushoAndNouhinsho_Number:2(kensakuLoad_update.asp)", "DATA_NONE:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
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
    xParameterList.Clear()
    
    'SQL文(最終番号を更新)
    xSql = ""
    xSql = xSql & "UPDATE [M_発注書兼納品書番号管理] SET"
    xSql = xSql & " [最終番号] = CASE WHEN [最終番号] < [終了番号] THEN [最終番号] + 1 ELSE [開始番号] END"
    xSql = xSql & ",[ﾕｰｻﾞID] = ?"
    xSql = xSql & ",[更新日時] = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(vstrUpdateDateTime, 19)      '更新日付
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afGetHacchushoAndNouhinsho_Number:3(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        afGetHacchushoAndNouhinsho_Number = True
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



Function afUpdate_H_HacchuF(ByVal vlngShiiresakiCd _
                           ,ByVal vlngHaisouPatternCd _
                           ,ByVal vstrNouhinDate _
                           ,ByVal vlngHN_Number _
                           ,ByVal vstrUpdateDateTime _
                           ,ByVal vstrLogonUserName _
                           )
'************************************************************************
'*  関数名      : afUpdate_H_HacchuF
'*  機能概要    : WH_発注入力更新ソフメリ対応の内容をH_発注Fへ登録（更新）する。
'*  引数        : vlngShiiresakiCd      ：仕入先CD
'*              : vlngHaisouPatternCd   ：配送パターンCD
'*              : vstrNouhinDate        ：納品日
'*              : vlngHN_Number         ：発注書兼納品書番号
'*              : vstrUpdateDateTime    ：更新日時
'*              : vstrLogonUserName     ：ログオンユーザ名
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂＆吉村
'*              : Rev 20.6.5   No.139 ホンダ開発様の発注入力における仕様改修の件（s-1063） by 川村
'************************************************************************
    Const X_CON_IDX_KIGYO_CD        = 0     '企業CD
    Const X_CON_IDX_TENPO_CD        = 1     '店舗CD
    Const X_CON_IDX_SHOKUZAI_CD     = 2     '食材CD
    Const X_CON_IDX_ID              = 3     'ID
    Const X_CON_IDX_HACCHU_AMOUNT   = 4     '発注量
    Const X_CON_IDX_KINGAKU         = 5     '金額
    Const X_CON_IDX_EIGYOSHO_CD     = 6     '営業所CD
    Const X_CON_IDX_HACCHU_DATE     = 7     '発注日
    Const X_CON_IDX_TEKIYOU_MONGON  = 8     '摘要文言
    Const X_CON_IDX_JISSHI_DATE     = 9     '実施日
    Const X_CON_IDX_EATING_KIND     = 10    '食種名
    Const X_CON_IDX_TEIKYO_TIME_CD  = 11    '提供時間CD
    Const X_CON_IDX_MENU_NAME       = 12    '料理名
    
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xUpdateDBResult
    Dim xIdx
    Dim xUpdateResultCount  '仕入先・配送パターン・納品日単位の更新結果件数
    
    Set xParameterList = New ParameterList
    '-------------------------------------
    '更新対象のワークデータを取得
    '-------------------------------------
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      WH_発注入力更新ソフメリ対応.企業CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.店舗CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.食材CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.ID "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.発注量 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.金額 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.営業所CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.発注日 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.摘要文言 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.実施日 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.食種名 "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.提供時間CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.料理名 "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_発注入力更新ソフメリ対応 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_発注入力更新ソフメリ対応.SESSIONID = ? "
    xSql = xSql & "    AND WH_発注入力更新ソフメリ対応.作成日時 = ? "
    xSql = xSql & "    AND WH_発注入力更新ソフメリ対応.サーバー名 = ? "
    xSql = xSql & "    AND WH_発注入力更新ソフメリ対応.納品日 = ? "
    xSql = xSql & "    AND WH_発注入力更新ソフメリ対応.仕入先CD = ? "
    xSql = xSql & "    AND WH_発注入力更新ソフメリ対応.配送ﾊﾟﾀｰﾝCD = ? "
    xSql = xSql & "    AND "
    xSql = xSql & "    ("
    xSql = xSql & "      ("
    xSql = xSql & "        WH_発注入力更新ソフメリ対応.更新ﾌﾗｸﾞ = 1"
    xSql = xSql & "        OR"
    xSql = xSql & "        WH_発注入力更新ソフメリ対応.摘要更新ﾌﾗｸﾞ = 1"
    xSql = xSql & "      )"
    xSql = xSql & "      AND"
    xSql = xSql & "      ("
    xSql = xSql & "        (WH_発注入力更新ソフメリ対応.ID = 'NEW' AND WH_発注入力更新ソフメリ対応.発注量 <> 0)"
    xSql = xSql & "        OR"
    xSql = xSql & "        (WH_発注入力更新ソフメリ対応.ID <> 'NEW')"
    xSql = xSql & "      )"
    xSql = xSql & "    )  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    WH_発注入力更新ソフメリ対応.仕入先CD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , WH_発注入力更新ソフメリ対応.納品日 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名
    Call xParameterList.AddVarchar(vstrNouhinDate, 10)          '納品日
    Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)      '仕入先CD
    Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '配送ﾊﾟﾀｰﾝCD
    
    'SQL発行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afUpdate_H_HacchuF:1(kensakuLoad_update.asp)")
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
        Exit Function
    End Select
    
    '-------------------------------------
    'H_発注Fへ登録（更新）処理を行う。
    '-------------------------------------
    xUpdateResultCount = 0
    
    '更新対象データ分ループ ここから
    '仕入先CD・配送ﾊﾟﾀｰﾝCD・納品日・食材CD単位
    For xIdx = 0 To xDBResult.RecordCnt - 1
        xParameterList.Clear()
        If xDBResult.RecordTbl(X_CON_IDX_ID, xIdx) = "NEW" Then
            '≫ 取得ﾃﾞｰﾀ．ID = "NEW" AND　取得ﾃﾞｰﾀ．発注量 <> 0 の場合、　Insert処理実施
            xSql = ""
            xSql = xSql & "INSERT INTO H_発注F(  "
            xSql = xSql & "      [企業CD] "
            xSql = xSql & "    , [店舗CD] "
            xSql = xSql & "    , [仕入先CD] "
            xSql = xSql & "    , [営業所CD] "
            xSql = xSql & "    , [発注日] "
            xSql = xSql & "    , [納品日] "
            xSql = xSql & "    , [企業食材CD] "
            xSql = xSql & "    , [発注数量] "
            xSql = xSql & "    , [発注金額] "
            xSql = xSql & "    , [摘要文言] "
            xSql = xSql & "    , [ﾕｰｻﾞID] "
            xSql = xSql & "    , [更新日付] "
            xSql = xSql & "    , [配送ﾊﾟﾀｰﾝCD] "
            xSql = xSql & "    , [発注書兼納品書番号] "
            xSql = xSql & "    , [実施日] "
            xSql = xSql & "    , [食種名] "
            xSql = xSql & "    , [提供時間CD] "
            xSql = xSql & "    , [料理名] "
            xSql = xSql & "    , [発注者] "
            xSql = xSql & ")VALUES (  "
            xSql = xSql & "      ? "    '企業CD
            xSql = xSql & "    , ? "    '店舗CD
            xSql = xSql & "    , ? "    '仕入先CD
            xSql = xSql & "    , ? "    '営業所CD
            xSql = xSql & "    , ? "    '発注日
            xSql = xSql & "    , ? "    '納品日
            xSql = xSql & "    , ? "    '企業食材CD
            xSql = xSql & "    , ? "    '発注数量
            xSql = xSql & "    , ? "    '発注金額
            xSql = xSql & "    , ? "    '摘要文言
            xSql = xSql & "    , ? "    'ﾕｰｻﾞID
            xSql = xSql & "    , ? "    '更新日付
            xSql = xSql & "    , ? "    '配送ﾊﾟﾀｰﾝCD
            xSql = xSql & "    , ? "    '発注書兼納品書番号
            xSql = xSql & "    , ? "    '実施日
            xSql = xSql & "    , ? "    '食種名
            xSql = xSql & "    , ? "    '提供時間CD
            xSql = xSql & "    , ? "    '料理名
            xSql = xSql & "    , ? "    '発注者
            xSql = xSql & ") "
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_KIGYO_CD, xIdx), 8, 0)         '企業CD
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_TENPO_CD, xIdx), 4, 0)         '店舗CD
            Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)                                      '仕入先CD
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_EIGYOSHO_CD, xIdx), 3, 0)      '営業所CD
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_HACCHU_DATE, xIdx), 10)        '発注日
            Call xParameterList.AddVarchar(vstrNouhinDate, 10)                                          '納品日
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_SHOKUZAI_CD, xIdx), 13)        '食材CD
            Call xParameterList.AddMoney(xDBResult.RecordTbl(X_CON_IDX_HACCHU_AMOUNT, xIdx))            '発注数量
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_KINGAKU, xIdx),10, 0)          '発注金額
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_TEKIYOU_MONGON, xIdx), 60)     '摘要文言
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)                                         'ﾕｰｻﾞID
            Call xParameterList.AddVarchar(vstrUpdateDateTime, 19)                                      '更新日付
            Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)                                   '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddNumeric(vlngHN_Number, 12, 0)                                        '発注書兼納品書番号
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_JISSHI_DATE, xIdx), 10)        '実施日
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_EATING_KIND, xIdx), 30)        '食種名
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_TEIKYO_TIME_CD, xIdx), 8, 0)   '提供時間CD
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_MENU_NAME, xIdx), 60)          '料理名
            Call xParameterList.AddVarchar(vstrLogonUserName, 40)                                       '発注者
        Else
            '≫ 取得ﾃﾞｰﾀ．ID <> "NEW"  の場合、　Update処理実施
            xSql = ""
            xSql = xSql & "UPDATE H_発注F SET "
            xSql = xSql & "      発注日 = ? "
            xSql = xSql & "    , 発注数量 = ? "
            xSql = xSql & "    , 発注金額 = ? "
            xSql = xSql & "    , 摘要文言 = ? "
            xSql = xSql & "    , ﾕｰｻﾞID = ? "
            xSql = xSql & "    , 更新日付 = ? "
            xSql = xSql & "    , 実施日 = ? "
            xSql = xSql & "    , 食種名 = ? "
            xSql = xSql & "    , 提供時間CD = ? "
            xSql = xSql & "    , 料理名 = ? "
            xSql = xSql & "WHERE "
            xSql = xSql & "    ID = ? "
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_HACCHU_DATE, xIdx), 10)        '発注日
            Call xParameterList.AddMoney(xDBResult.RecordTbl(X_CON_IDX_HACCHU_AMOUNT, xIdx))            '発注数量
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_KINGAKU, xIdx),10, 0)          '発注金額
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_TEKIYOU_MONGON, xIdx), 60)     '摘要文言
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)                                         'ﾕｰｻﾞID
            Call xParameterList.AddVarchar(vstrUpdateDateTime, 19)                                      '更新日付
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_JISSHI_DATE, xIdx), 10)        '実施日
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_EATING_KIND, xIdx), 30)        '食種名
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_TEIKYO_TIME_CD, xIdx), 8, 0)   '提供時間CD
            Call xParameterList.AddVarchar(xDBResult.RecordTbl(X_CON_IDX_MENU_NAME, xIdx), 60)          '料理名
            Call xParameterList.AddNumeric(xDBResult.RecordTbl(X_CON_IDX_ID, xIdx), 32, 0)              'ID
        End If
        
        Set xUpdateDBResult = cfExecuteSql(xSql, xParameterList, "afUpdate_H_HacchuF:2(kensakuLoad_update.asp)")
        Select Case xUpdateDBResult.Code
        Case SQL_SUCCESS
            '仕入先・配送パターン・納品日単位の更新結果件数を加算
            xUpdateResultCount = xUpdateResultCount + xUpdateDBResult.RecordCnt
        Case Else
            'SQL_NG
            If xUpdateDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    Next
    '更新対象データ分ループ ここまで
    
    '全体の更新結果件数に仕入先・配送パターン・納品日単位の更新結果件数を加算
    aplngUpdateCnt = aplngUpdateCnt + xUpdateResultCount
    
    Set xParameterList = Nothing
    
    afUpdate_H_HacchuF = True
        
End Function


Sub asCreateHtml_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUpdate()
'*  機能概要    : 処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" style="width:900px; text-align:center;">
    <%
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Response.Write aplngUpdateCnt & " / " & aplngRecordCnt & " 件 の発注データを確かに更新しました。<br />"
        Response.Write "<br />"
        Response.Write "<br />"
        Response.Write "引続き発注入力する場合、検索条件を指定して、検索実行ボタンを押してください。<br />"
        Response.Write "入力済みの食材を確認する場合、発注入力済検索実行ボタンを押してください。"
    Else
        Response.Write afGetMessage(aplngResultCode)
    End If
    %>
    </div>
</div>
<%
    Call apListOfShimeTimeOver.CreateHtml()
    Call apListOfExistShimeZumi.CreateHtml()
    Call apListOfUpdateOther.CreateHtml()
    Call apListOfUpdateError.CreateHtml()
    
End Sub


'******
'*----- 未処理情報リスト格納用のUntreatedInfoList
'******

Class UntreatedInfoList
'************************************************************************
'*  クラス名    : Class UntreatedInfoList
'*  機能概要    : 未処理情報リスト格納用クラス
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'************************************************************************
    Public Message          'エラーメッセージ
    Private m_RecordCnt     '未処理情報レコード数
    Private m_RecordTbl()   '未処理情報レコード配列
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
        m_RecordCnt = 0
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
        m_RecordCnt = 0
        Erase m_RecordTbl
    End Sub
    
    Public Sub Add(ByVal vShiiresakiName, ByVal vNouhinDate, ByVal vShimeTime, ByVal vTargetCount)
    '************************************************************************
    '*  関数名      : Public Sub Add
    '*  機能概要    : 未処理情報の追加
    '*  引数        : ByVal vShiiresakiName : 仕入先名(IN)
    '*              : ByVal vNouhinDate     : 納品日(IN)
    '*              : ByVal vShimeTime      : 締時間(IN)
    '*              : ByVal vTargetCount    : 対象件数(IN)
    '************************************************************************
        Redim Preserve m_RecordTbl(3, m_RecordCnt)
        m_RecordTbl(0, m_RecordCnt) = vShiiresakiName
        m_RecordTbl(1, m_RecordCnt) = Right(vNouhinDate,5)
        m_RecordTbl(2, m_RecordCnt) = vShimeTime
        m_RecordTbl(3, m_RecordCnt) = vTargetCount
        m_RecordCnt = m_RecordCnt + 1
    End Sub
    
    Public Sub CreateHtml()
    '************************************************************************
    '*  関数名      : Public Sub CreateHtml
    '*  機能概要    : 未処理情報HTMLを出力する
    '*  引数        : 無し
    '************************************************************************
        Dim xIdx
        If m_RecordCnt > 0 Then
%>
<div class="messageBlock" style="width:900px; margin:20px;">
    <div class="forMessage" style="width:900px; text-align:center;"><% Response.Write Message %></div>
    <table class="tbl_radius tbl_shadow tbl_border" style="width:900px; margin-top: 5px;">
    <tr>
        <td class="cell_header cell_center">仕入先名</td>
        <td class="cell_header cell_center">納品日</td>
        <td class="cell_header cell_center">締時間</td>
        <td class="cell_header cell_center">対象件数</td>
    </tr>
    <% For xIdx = 0 To m_RecordCnt - 1 %>
    <tr>
        <td class="cell_field cell_left"><% cwStr(m_RecordTbl(0, xIdx)) %></td>
        <td class="cell_field cell_center"><% cwStr(m_RecordTbl(1, xIdx)) %></td>
        <td class="cell_field cell_center"><% cwStr(m_RecordTbl(2, xIdx)) %></td>
        <td class="cell_field cell_right"><% cwStr(m_RecordTbl(3, xIdx)) %></td>
    </tr>
    <% Next %>
    </table>
</div>
<%
        End If
    End Sub
    
End Class
%>
