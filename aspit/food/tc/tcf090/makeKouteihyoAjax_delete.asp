<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_delete.asp
'*  機能概要    : 削除処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    Dim apblnExistsGyotaiKoutei
    Dim apstrGyotaiKouteihyoId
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    apstrBaseKouteihyoId        = apRequestDataMap.GetStrNullToDefault("kouteihyoid", "0")
    aplngBaseTenpoCode          = apRequestDataMap.GetLng("tenpocode", 0)
    
    aplngResultCode = G_CON_RESULT_CODE_NG
    apblnExistsGyotaiKoutei = False
    apstrGyotaiKouteihyoId = ""

    Call csCollectOperationLog("調理工程表：削除")
    
    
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
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 調理工程表情報取得
    '--------------------------------------------------------
    If Not afGetStandard_ChouriKouteihyoById(apstrBaseKouteihyoId) Then
        If apDBResult_Standard_ChouriKouteihyo.Code = SQL_DATA_NONE Then
            aplngResultCode = P_CON_RESULT_CODE_CANNOT_DELETE_NOTEXISTS
        End If
        Exit Function
    End If

    '--------------------------------------------------------
    ' 一時保存_調理工程表情報取得（作成ステータス取得のため）
    '--------------------------------------------------------
    If (Not afGetTemporary_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
        If apDBResult_Temporary_ChouriKouteihyo.Code <> SQL_DATA_NONE Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    '作成ステータス設定
    '--------------------------------------------------------
    Call asSetCreateStatus()

    '--------------------------------------------------------
    '公開ステータスによる削除不可判定
    '--------------------------------------------------------
    '公開中の場合は終了
    Select Case CLng(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_KOUKAI_STATUS, 0))
        Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
            Select Case aplngCreateStatus
                Case P_CON_CREATESTATUS_CREATED
                    '作成済み（削除対象がC_調理工程）の場合で公開中は削除不可
                    aplngResultCode = P_CON_RESULT_CODE_CANNOT_DELETE_KOUKAICHU
                    Exit Function
            End Select
    End Select
    
    '--------------------------------------------------------
    '作成ステータスごとに削除対象分岐
    '--------------------------------------------------------
    Select Case aplngCreateStatus
        Case P_CON_CREATESTATUS_NON
            '＊＊データ無しは削除対象なしで終了
            aplngResultCode = P_CON_RESULT_CODE_CANNOT_DELETE_NOTEXISTS
            Exit Function

        Case P_CON_CREATESTATUS_TEMPORARY
            '＊＊一時保存中は、一時保存データ、通常データを削除（採番用のC_調理工程表を残さないため）
            '--------------------------------------------------------
            ' 実テーブルの削除（一時保存）
            '--------------------------------------------------------
            If Not afDeleteTemporaryDetail(apstrBaseKouteihyoId) Then
                Exit Function
            End If
            If Not afDeleteTemporaryKoutei(apstrBaseKouteihyoId) Then
                Exit Function
            End If
            '--------------------------------------------------------
            ' 実テーブルの削除（通常）（一度も作成されていないので、非公開設定とC_調理工程表詳細は無い）
            '--------------------------------------------------------
            If Not afDeleteStandardKoutei(apstrBaseKouteihyoId) Then
                Exit Function
            End If

        Case P_CON_CREATESTATUS_CREATED
            '＊＊作成済みの場合は、通常テーブルとスナップショットを削除（通常テーブルが一番最後）
            '--------------------------------------------------------
            ' 実テーブルの削除（スナップショット）
            '--------------------------------------------------------
            If Not afDeleteHistoryDetail(apstrBaseKouteihyoId) Then
                Exit Function
            End If
            If Not afDeleteHistoryKoutei(apstrBaseKouteihyoId) Then
                Exit Function
            End If
            '--------------------------------------------------------
            ' 実テーブルの削除（通常）（通常削除時は「非公開設定」も消す）
            '--------------------------------------------------------
            If Not afDeleteKouteiNotKoukaiTenpo(apstrBaseKouteihyoId) Then
                Exit Function
            End If
            If Not afDeleteStandardDetail(apstrBaseKouteihyoId) Then
                Exit Function
            End If
            If Not afDeleteStandardKoutei(apstrBaseKouteihyoId) Then
                Exit Function
            End If

            '店舗の場合、業態調理工程（公開中）の有無確認    
            If CLng(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_TENPOCODE, 0)) <> 0 Then
                If (Not afCheckGyotaiKouteiExists(apstrBaseKouteihyoId, apblnExistsGyotaiKoutei, apstrGyotaiKouteihyoId)) Then
                    Exit Function
                End If
            End If
            
        Case P_CON_CREATESTATUS_CREATEDANDTMP
            '＊＊作成データありかつ一時保存中は、一時保存のみ削除（作成完了したデータは残しておく）
            '--------------------------------------------------------
            ' 実テーブルの削除（一時保存）
            '--------------------------------------------------------
            If Not afDeleteTemporaryDetail(apstrBaseKouteihyoId) Then
                Exit Function
            End If
            If Not afDeleteTemporaryKoutei(apstrBaseKouteihyoId) Then
                Exit Function
            End If

    End Select

    aplngResultCode = P_CON_RESULT_CODE_DELETE_OK
    
    afMainTransLogic = True
    
End Function

Function afCheckGyotaiKouteiExists(ByVal vstrKouteihyoId, ByRef rblnExistsGyotaiKoutei, ByRef rstrGyotaiKouteihyoId)
'************************************************************************
'*  関数名      : afCheckGyotaiKouteiExists()
'*  機能概要    : 公開中業態調理工程の有無確認
'*  引数        : vstrKouteihyoId       ：削除した調理工程の工程表ID（IN）
'*                rblnExistsGyotaiKoutei：公開中の業態調理工程有無（False：なし、True：あり）（OUT）
'*                rstrGyotaiKouteihyoId ：公開中の業態調理工程の工程表ID（OUT）
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckGyotaiKouteiExists = False
    rstrGyotaiKouteihyoId = ""
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 [調理工程表ID] "
    xSql = xSql & "FROM [C_調理工程表] WITH(NOLOCK) "

    xSql = xSql & "INNER JOIN [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "  ON [M_店舗].[企業CD] = [C_調理工程表].[企業CD] "
    xSql = xSql & " AND [M_店舗].[店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & "LEFT JOIN [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
    xSql = xSql & "  ON [M_ﾚｼﾋﾟ].[企業CD] = [C_調理工程表].[企業CD] "
    xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = [M_店舗].[業態CD] "
    xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = [C_調理工程表].[ﾒﾆｭｰ区分] "
    xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = [C_調理工程表].[ﾒﾆｭｰCD] "
    xSql = xSql & " AND [M_ﾚｼﾋﾟ].[新旧区分] = [C_調理工程表].[新旧区分] "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [C_調理工程表].[調理工程表ID] <> ? "
    xSql = xSql & "  AND [C_調理工程表].[公開ステータス] IN (?, ?) "
    xSql = xSql & "  AND [C_調理工程表].[企業CD] = ? "
    xSql = xSql & "  AND [C_調理工程表].[業態CD] = [M_店舗].[業態CD] "
    xSql = xSql & "  AND [C_調理工程表].[店舗CD] = 0 "
    xSql = xSql & "  AND [C_調理工程表].[ﾒﾆｭｰ区分] = ? "
    xSql = xSql & "  AND [C_調理工程表].[ﾒﾆｭｰCD] = ? "
    xSql = xSql & "  AND [C_調理工程表].[新旧区分] = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                                                                          '調理工程表ID:Numeric(32, 0)
    Call xParameterList.AddNumeric(P_CON_KOUKAISTATUS_KOUKAI, 1, 0)                                                                 '公開ステータス:Numeric(1, 0)
    Call xParameterList.AddNumeric(P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT, 1, 0)                                                         '公開ステータス:Numeric(1, 0)
    Call xParameterList.AddNumeric(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_KIGYOCODE, 0), 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_MENUKUBUN, 0), 4, 0)   'ﾒﾆｭｰ区分:Numeric(1, 0)
    Call xParameterList.AddVarchar(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_MENUCODE, 0), 20)      'ﾒﾆｭｰCD:Varchar(20)
    Call xParameterList.AddNumeric(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_NEWOLDKUBUN, 0), 4, 0) '新旧区分:Numeric(1, 0)
    'レシピ組無しか、またはM_ﾚｼﾋﾟのﾚｼﾋﾟ区分＝1:業態･店舗共通
    xSql = xSql & "  AND (([M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] IS NULL) OR ([M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 1)) "

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckGyotaiKouteiExists(makeKouteihyoAjax_delete.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCheckGyotaiKouteiExists = True
        rblnExistsGyotaiKoutei = True
        rstrGyotaiKouteihyoId = xDBResult.RecordTbl(0, 0)
    Case SQL_DATA_NONE
        'NOTFOUNDも正常
        afCheckGyotaiKouteiExists = True
        rblnExistsGyotaiKoutei = False
    Case Else
        'SQL_NG
        rblnExistsGyotaiKoutei = False
        If apDBResult_Standard_ChouriKouteihyo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case P_CON_RESULT_CODE_DELETE_OK
        '"削除が終了しました。"
        xMessage = MSG_INF002
    Case P_CON_RESULT_CODE_CANNOT_DELETE_KOUKAICHU
        xMessage = "公開中のデータは削除できません。<br/>調理工程表一覧画面で 「公開停止」 処理を行ってください。"
    Case P_CON_RESULT_CODE_CANNOT_DELETE_NOTEXISTS
        xMessage = "削除対象のデータが存在しません。"
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"blnExistsGyotaiKoutei": <% cwStr(LCase(CStr(apblnExistsGyotaiKoutei))) %>
,"strGyotaiKouteihyoId": "<% cwStr(LCase(CStr(apstrGyotaiKouteihyoId))) %>"
}
<%
End Sub
%>
