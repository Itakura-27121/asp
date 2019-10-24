<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_DataCheckTCR120.asp
'*  機能概要    : 帳票出力前の調理工程表データチェックajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    'データチェックNG区分
    Const P_CON_PREVIEW_NG_KUBUN_DEL_OR_STOPKOUKAI = 1  'ワーク作成後に削除 or 公開停止したデータが存在した場合
    Const P_CON_PREVIEW_NG_KUBUN_KOUKAI_LATEST     = 2  'ワーク作成後に最新データが公開された場合

    Dim apblnIsMultiTarget  '複数データ対象処理か否か
    Dim aplngPreviewNGKubun 'データチェックNG区分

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
    agstrLogName                        = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate                 = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrTCR120ButtonName               = apRequestDataMap.GetStr("strPreviewButtonName")
    apstrTCR120KouteihyoIdList          = apRequestDataMap.GetStr("arrKouteihyoIdList")
    aplngTCR120KouteihyoIdCount         = apRequestDataMap.GetLng("lngKouteihyoIdCount",0)
    
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apblnIsMultiTarget = (aplngTCR120KouteihyoIdCount > 1)

    
     Call csCollectOperationLog("帳票出力前対象データチェック")
    
    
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
    Response.Clear()
    Call asCreateJSON_DataCheckTCR120()

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    

    '--------------------------------------------------------
    ' 工程表出力対象のデータチェック①（ワーク作成後に削除 or 公開停止されていないか）
    '--------------------------------------------------------
    If Not afCheckIsExist_PreviewKouteihyoData() Then
        Exit Sub
    End If
    
    If apblnIsTenpo Then
        '--------------------------------------------------------
        ' 工程表出力対象のデータチェック②（ワーク作成後に最新データが公開されていないか）
        '--------------------------------------------------------
        If Not afCheckIsExist_PreviewKouteihyoData_KoukaiLatest() Then
            Exit Sub
        End If
        
    End If
    
End Sub

Function afCheckIsExist_PreviewKouteihyoData()
'************************************************************************
'*  関数名      : Function afCheckIsExist_PreviewKouteihyoData
'*  機能概要    : 工程表出力対象のデータチェック①
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ワーク作成後に削除 or 公開停止したデータが存在した場合チェックNGとする
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTmpArray
    Dim xTmpSql

    afCheckIsExist_PreviewKouteihyoData = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT * FROM [C_調理工程表] "
    xSql = xSql & " WHERE "
    '調理工程表ID
    If apblnIsMultiTarget Then
        xTmpArray = Split(apstrTCR120KouteihyoIdList, ",")
	    For xIdx = 0 To UBound(xTmpArray)
	        If (xIdx = 0) Then
	            xTmpSql = "?"
	        Else
	            xTmpSql = xTmpSql & ",?"
	        End If
	        Call xParameterList.AddNumeric(xTmpArray(xIdx), 32, 0)   '調理工程表ID, Numeric(32, 0)
	    Next
        xSql = xSql & " [C_調理工程表].[調理工程表ID] IN (" & xTmpSql & ") "
    Else
        xSql = xSql & "  [C_調理工程表].[調理工程表ID] = ?"
        Call xParameterList.AddNumeric(apstrTCR120KouteihyoIdList, 32, 0)   '調理工程表ID, Numeric(32, 0)
    End If

    If apstrTCR120ButtonName = "imgPreview_KoukaiData" Then
        '『公開中データ』出力時→対象データが公開中であること
        xSql = xSql & " AND [C_調理工程表].[公開ステータス] IN (?, ?) "
        Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI, 1, 0)   '公開ステータス:Numeric(1, 0)
        Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST, 1, 0)   '公開ステータス:Numeric(1, 0)
    End If
    If apblnIsTenpo Then
        '店舗ログイン時→ログイン店舗が[C_調理工程表非公開店舗]に登録されていないこと
        xSql = xSql & "  AND NOT EXISTS( "
        xSql = xSql & "    SELECT *  FROM [C_調理工程表非公開店舗] WITH(NOLOCK)"
        xSql = xSql & "    WHERE"
        xSql = xSql & "      [C_調理工程表非公開店舗].[調理工程表ID] = [C_調理工程表].[調理工程表ID] "
        xSql = xSql & "      AND [C_調理工程表非公開店舗].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
        xSql = xSql & "  )"
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckIsExist_PreviewKouteihyoData(kensakuAjax_DataCheckTCR120.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt <> aplngTCR120KouteihyoIdCount Then
            '処理対象件数<>取得結果の件数⇒削除済みor公開停止データ有
            aplngResultCode = P_CON_RESULT_CODE_PREVIEW_CHECK_NG
        Else
            afCheckIsExist_PreviewKouteihyoData = True
        End If
        
    Case SQL_DATA_NONE
        '処理対象データが削除済みor公開停止
        aplngResultCode = P_CON_RESULT_CODE_PREVIEW_CHECK_NG
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    If aplngResultCode = P_CON_RESULT_CODE_PREVIEW_CHECK_NG Then
        aplngPreviewNGKubun = P_CON_PREVIEW_NG_KUBUN_DEL_OR_STOPKOUKAI
        Call csCollectOperationLog("処理対象データに削除済or公開停止データ有：選択調理工程表ID(" & aplngTCR120KouteihyoIdCount & ")：処理対象件数(" & aplngTCR120KouteihyoIdCount &"件)/SQL取得件数(" & xDBResult.RecordCnt &"件)")
    End If
    Set xParameterList = Nothing

    

End Function

Function afCheckIsExist_PreviewKouteihyoData_KoukaiLatest()
'************************************************************************
'*  関数名      : Function afCheckIsExist_PreviewKouteihyoData_KoukaiLatest
'*  機能概要    : 工程表出力対象のデータチェック②
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ワーク作成後に最新データが公開された場合チェックNGとする
'*              : ※店舗ログイン時のみチェックする
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTmpArray
    Dim xTmpSql

    afCheckIsExist_PreviewKouteihyoData_KoukaiLatest = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT * FROM [C_調理工程表] "
    xSql = xSql & " WHERE "
    '調理工程表ID
    If apblnIsMultiTarget Then
        xTmpArray = Split(apstrTCR120KouteihyoIdList, ",")
	    For xIdx = 0 To UBound(xTmpArray)
	        If (xIdx = 0) Then
	            xTmpSql = "?"
	        Else
	            xTmpSql = xTmpSql & ",?"
	        End If
	        Call xParameterList.AddNumeric(xTmpArray(xIdx), 32, 0)   '調理工程表ID, Numeric(32, 0)
	    Next
        xSql = xSql & " [C_調理工程表].[調理工程表ID] IN (" & xTmpSql & ") "
    Else
        xSql = xSql & "  [C_調理工程表].[調理工程表ID] = ?"
        Call xParameterList.AddNumeric(apstrTCR120KouteihyoIdList, 32, 0)   '調理工程表ID, Numeric(32, 0)
    End If

    '検索実行後に対象データの公開日時が変わっていないこと
    xSql = xSql & " AND [C_調理工程表].[公開日時] < ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckIsExist_PreviewKouteihyoData_KoukaiLatest(kensakuAjax_DataCheckTCR120.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt <> aplngTCR120KouteihyoIdCount Then
            '処理対象件数<>取得結果の件数⇒検索実行後に最新公開されているデータ有
            aplngResultCode = P_CON_RESULT_CODE_PREVIEW_CHECK_NG
        Else
            afCheckIsExist_PreviewKouteihyoData_KoukaiLatest = True
        End If
        
    Case SQL_DATA_NONE
        '処理対象データが検索実行後に最新公開されている
        aplngResultCode = P_CON_RESULT_CODE_PREVIEW_CHECK_NG
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    If aplngResultCode = P_CON_RESULT_CODE_PREVIEW_CHECK_NG Then
        aplngPreviewNGKubun = P_CON_PREVIEW_NG_KUBUN_KOUKAI_LATEST
        Call csCollectOperationLog("処理対象データに最新公開されているデータ有：選択調理工程表ID(" & apstrTCR120KouteihyoIdList & ")：処理対象件数(" & aplngTCR120KouteihyoIdCount &"件)/SQL取得件数(" & xDBResult.RecordCnt &"件)")
    End If
    Set xParameterList = Nothing

    

End Function


Sub asCreateJSON_DataCheckTCR120()
'************************************************************************
'*  関数名      : Sub asCreateJSON_DataCheckTCR120()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xMessage
    Dim xstrTaegetIdList

    If aplngResultCode = P_CON_RESULT_CODE_PREVIEW_CHECK_NG Then
        'PreviewチェックNG時のメッセージをセット
        Select Case aplngPreviewNGKubun
        Case P_CON_PREVIEW_NG_KUBUN_DEL_OR_STOPKOUKAI
            'ワーク作成後に削除 or 公開停止したデータが存在した場合
            If apstrTCR120ButtonName = "imgPreview_KoukaiData" Then
                '公開中データボタン押下時
                xMessage = "対象の調理工程表が公開停止または削除されています。"
            Else
                '作成完了データボタン押下時
                xMessage = "対象の調理工程表が削除されています。"
            ENd If
        Case P_CON_PREVIEW_NG_KUBUN_KOUKAI_LATEST
            'ワーク作成後に最新データが公開された場合
            xMessage = "本部により最新データが公開されている可能性があります。\n再度検索実行から行ってください。"
        End Select
    Else
        xMessage = afGetMessage(aplngResultCode)
    End If

    If apblnIsTenpo Then
        '店舗ログイン時は調理工程表履歴IDを元に出力
        xstrTaegetIdList = apRequestDataMap.GetStr("arrRirekiIdList")
    Else
        xstrTaegetIdList = apstrTCR120KouteihyoIdList
    End If

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"


%>
{
 "lngResultCode"            : <% cwStr(aplngResultCode) %>
,"strResultMessage"         : "<% Response.Write xMessage %>"
,"strPreviewButtonName"     : "<% cwStr(apstrTCR120ButtonName) %>"
,"strTargetIdList"          : "<% cwStr(xstrTaegetIdList) %>"
}
<%  
End Sub
%>
