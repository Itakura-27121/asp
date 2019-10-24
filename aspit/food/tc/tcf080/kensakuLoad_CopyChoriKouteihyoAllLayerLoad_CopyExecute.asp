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
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp
'*  機能概要    : 調理工程表一括複写レイヤの複写処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim apCopyToListDBResult
    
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
    aplngDisplayCount   = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage    = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId       = apRequestDataMap.GetStr("strSourceId")
    apstrUpdateDate     = cfSetDatetime()
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("複写処理(一括複写レイヤ)")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        'agblnDebugMode = True
        Call asAjaxMain()
        'agblnDebugMode = False
        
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
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or _
       aplngResultCode = P_CON_RESULT_CODE_EXISTS_COPY_FAILED Or _
       aplngResultCode = P_CON_RESULT_CODE_ALL_COPY_FAILED Or _
       aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then
        Call asCreateHtml_Meisai()
    Else
        Call asCreateHtml_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xblnExistCommitTrans
    Dim xblnExistRollbackTrans
    Dim xIdx
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 複写の実行
        '--------------------------------------------------------
        '複写先のメニュー情報をワークに登録する
        If Not afCreateWork_CopyTo() Then
            Exit Sub
        End If
        
        '複写先情報を取得する
        If Not afGetCopyToDataList() Then
            Exit Sub
        End If
        
        xblnExistCommitTrans = False
        xblnExistRollbackTrans = False
        For xIdx = 0 To apCopyToListDBResult.RecordCnt - 1
            '複写処理
            objConn.BeginTrans
            If afCopyTransLogic(xIdx) Then
                objConn.CommitTrans
                xblnExistCommitTrans = True
            Else
                objConn.RollbackTrans
                xblnExistRollbackTrans = True
                Call afUpdateWork_CopyResultFailed(xIdx)
            End If
        Next
        
        '複写成功件数をワークに更新
        If Not afUpdateCountOfCopySuccessful() Then
            Exit Sub
        End If
        
        '行番号を更新
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If
        
        '結果コード更新
        If xblnExistCommitTrans Then
            If xblnExistRollbackTrans Then
                '一部失敗
                aplngResultCode = P_CON_RESULT_CODE_EXISTS_COPY_FAILED
            Else
                '全件成功
                aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
            End If
        Else
            If xblnExistRollbackTrans Then
                '全件失敗
                aplngResultCode = P_CON_RESULT_CODE_ALL_COPY_FAILED
            Else
                '処理対象無し
                aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            End If
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
End Sub


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csWriteDebugLog("afUpdateWork_Input(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngGyotaiCode
    Dim xlngTenpoCode
    Dim xblnDisabled
    Dim xlngCopy
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    If apRequestDataMap.GetBool("blnDisabled_" & vIdx) Then
        afUpdateWork_Input_Sub = True
        Exit Function
    End If
    
    xlngGyotaiCode  = apRequestDataMap.GetLng("lngGyotaiCode_" & vIdx, 0)
    xlngTenpoCode   = apRequestDataMap.GetLng("lngTenpoCode_" & vIdx, 0)
    xlngCopy        = apRequestDataMap.GetLng("blnCopy_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表複写対象] SET"
    xSql = xSql & " [複写対象フラグ] = ?"
    Call xParameterList.AddInteger(xlngCopy)                    '複写対象フラグ, int
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [業態CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngGyotaiCode, 4, 0)        '業態CD, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngTenpoCode, 4, 0)         '店舗CD, numeric(4, 0)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afCreateWork_CopyTo()
'************************************************************************
'*  関数名      : Function afCreateWork_CopyTo
'*  機能概要    : 複写先のメニュー情報をワークに登録する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCreateWork_CopyTo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_複写先メニュー調理工程表情報] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰ区分]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[新旧区分]"
    xSql = xSql & ",[複写元調理工程表ID]"
    xSql = xSql & ",[複写先調理工程表ID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " 複写対象.[SESSIONID]"
    xSql = xSql & ",複写対象.[作成日時]"
    xSql = xSql & ",複写対象.[サーバー名]"
    xSql = xSql & ",複写対象.[企業CD]"
    xSql = xSql & ",複写対象.[業態CD]"
    xSql = xSql & ",0 AS [店舗CD]"
    xSql = xSql & ",0 AS [ﾒﾆｭｰ区分]"
    xSql = xSql & ",メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & ",メニュー.[新旧区分]"
    xSql = xSql & ",複写元.[調理工程表ID] AS [複写元調理工程表ID]"
    xSql = xSql & ",ISNULL([C_調理工程表].[調理工程表ID], 0) AS [複写先調理工程表ID]"
    xSql = xSql & " FROM [WC_調理工程表複写対象] AS 複写対象"
    xSql = xSql & " INNER JOIN [VC_調理工程_メニュー_業態メニュー] AS メニュー"
    xSql = xSql & " ON メニュー.[企業CD] = 複写対象.[企業CD]"
    xSql = xSql & " AND メニュー.[業態CD] = 複写対象.[業態CD]"
    xSql = xSql & " INNER JOIN [WC_複写元調理工程表情報] AS 複写元"
    xSql = xSql & " ON 複写元.[SESSIONID] = 複写対象.[SESSIONID]"
    xSql = xSql & " AND 複写元.[作成日時] = 複写対象.[作成日時]"
    xSql = xSql & " AND 複写元.[サーバー名] = 複写対象.[サーバー名]"
    xSql = xSql & " AND 複写元.[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND 複写元.[新旧区分] = メニュー.[新旧区分]"
    xSql = xSql & " LEFT JOIN [C_調理工程表]"
    xSql = xSql & " ON [C_調理工程表].[企業CD] = メニュー.[企業CD]"
    xSql = xSql & " AND [C_調理工程表].[業態CD] = メニュー.[業態CD]"
    xSql = xSql & " AND [C_調理工程表].[店舗CD] = 0"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = メニュー.[新旧区分]"
    xSql = xSql & " WHERE 複写対象.[SESSIONID] = ?"
    xSql = xSql & " AND 複写対象.[作成日時] = ?"
    xSql = xSql & " AND 複写対象.[サーバー名] = ?"
    xSql = xSql & " AND 複写対象.[店舗CD] = 0"
    xSql = xSql & " AND 複写対象.[複写対象フラグ] = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " "
    xSql = xSql & "UNION ALL"
    xSql = xSql & " "
    xSql = xSql & "SELECT"
    xSql = xSql & " 複写対象.[SESSIONID]"
    xSql = xSql & ",複写対象.[作成日時]"
    xSql = xSql & ",複写対象.[サーバー名]"
    xSql = xSql & ",複写対象.[企業CD]"
    xSql = xSql & ",0 AS [業態CD]"
    xSql = xSql & ",複写対象.[店舗CD]"
    xSql = xSql & ",0 AS [ﾒﾆｭｰ区分]"
    xSql = xSql & ",メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & ",メニュー.[新旧区分]"
    xSql = xSql & ",複写元.[調理工程表ID] AS [複写元調理工程表ID]"
    xSql = xSql & ",ISNULL([C_調理工程表].[調理工程表ID], 0) AS [複写先調理工程表ID]"
    xSql = xSql & " FROM [WC_調理工程表複写対象] AS 複写対象"
    xSql = xSql & " INNER JOIN [VC_調理工程_メニュー_店舗メニュー] AS メニュー"
    xSql = xSql & " ON  メニュー.[企業CD] = 複写対象.[企業CD]"
    xSql = xSql & " AND メニュー.[店舗CD] = 複写対象.[店舗CD]"
    xSql = xSql & " INNER JOIN [WC_複写元調理工程表情報] AS 複写元"
    xSql = xSql & " ON 複写元.[SESSIONID] = 複写対象.[SESSIONID]"
    xSql = xSql & " AND 複写元.[作成日時] = 複写対象.[作成日時]"
    xSql = xSql & " AND 複写元.[サーバー名] = 複写対象.[サーバー名]"
    xSql = xSql & " AND 複写元.[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND 複写元.[新旧区分] = メニュー.[新旧区分]"
    xSql = xSql & " LEFT JOIN [C_調理工程表]"
    xSql = xSql & " ON [C_調理工程表].[企業CD] = メニュー.[企業CD]"
    xSql = xSql & " AND [C_調理工程表].[店舗CD] = メニュー.[店舗CD]"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = メニュー.[新旧区分]"
    xSql = xSql & " WHERE 複写対象.[SESSIONID] = ?"
    xSql = xSql & " AND 複写対象.[作成日時] = ?"
    xSql = xSql & " AND 複写対象.[サーバー名] = ?"
    xSql = xSql & " AND 複写対象.[業態CD] = 0"
    xSql = xSql & " AND 複写対象.[複写対象フラグ] = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_CopyTo(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCreateWork_CopyTo = True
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


Function afGetCopyToDataList()
'************************************************************************
'*  関数名      : Function afGetCopyToDataList
'*  機能概要    : 複写先情報を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetCopyToDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(複写先情報取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [業態CD]"               '0
    xSql = xSql & ",[店舗CD]"               '1
    xSql = xSql & ",[ﾒﾆｭｰ区分]"             '2
    xSql = xSql & ",[ﾒﾆｭｰCD]"               '3
    xSql = xSql & ",[新旧区分]"             '4
    xSql = xSql & ",[複写元調理工程表ID]"   '5
    xSql = xSql & ",[複写先調理工程表ID]"   '6
    xSql = xSql & ",CASE WHEN [店舗CD] > 0 THEN 3 ELSE 2 END AS 調理工程区分"   '7
    xSql = xSql & " FROM [WC_複写先メニュー調理工程表情報] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    If Not apRequestDataMap.GetBool("blnOverwrite") Then
        xSql = xSql & " AND [複写先調理工程表ID] = 0"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰ区分]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[新旧区分]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set apCopyToListDBResult = cfSelectArrayData(xSql, xParameterList, "afGetCopyToDataList(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case apCopyToListDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apCopyToListDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetCopyToDataList = True
    
End Function

Function afCopyTransLogic(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afCopyTransLogic()
'*  機能概要    : 複写処理
'*  引数        : ByVal vIdx : apCopyToListDBResult.RecordTblのレコードINDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Const IDX_GYOTAI_CODE   = 0
    Const IDX_TENPO_CODE    = 1
    Const IDX_MENU_KUBUN    = 2
    Const IDX_MENU_CODE     = 3
    Const IDX_NEW_OLD_KUBUN = 4
    Const IDX_COPY_FROM_ID  = 5
    Const IDX_COPY_TO_ID    = 6
    Const IDX_KOUTEI_KUBUN  = 7
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xstrKouteihyoId
    Dim xstrCreateDate
    
    afCopyTransLogic = False
    
    xstrKouteihyoId = CLng(apCopyToListDBResult.RecordTbl(IDX_COPY_TO_ID, vIdx))
    xstrCreateDate = apstrUpdateDate
    
    Set xParameterList = New ParameterList
    If xstrKouteihyoId = 0 Then
        'SQL文（[C_調理工程表]への登録(INSERT)）
        xSql = ""
        xSql = xSql & "INSERT INTO [C_調理工程表]"
        xSql = xSql & "([調理工程区分]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[業態CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[ﾒﾆｭｰ区分]"
        xSql = xSql & ",[ﾒﾆｭｰCD]"
        xSql = xSql & ",[新旧区分]"
        xSql = xSql & ",[ﾚｼﾋﾟ区分]"
        xSql = xSql & ",[ｻﾌﾞﾒﾆｭｰCD]"
        xSql = xSql & ",[選択レイアウトCD]"
        xSql = xSql & ",[ﾕｰｻﾞID]"
        xSql = xSql & ",[更新日付]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ? AS [調理工程区分]"
        Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_KOUTEI_KUBUN, vIdx), 1, 0)    '調理工程区分:numeric(1, 0)
        xSql = xSql & ",? AS [作成日時]"
        Call xParameterList.AddVarchar(apstrUpdateDate, 19)     '作成日時, varchar(19)
        xSql = xSql & ",? AS [企業CD]"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
        xSql = xSql & ",? AS [業態CD]"
        xSql = xSql & ",? AS [店舗CD]"
        xSql = xSql & ",? AS [ﾒﾆｭｰ区分]"
        xSql = xSql & ",? AS [ﾒﾆｭｰCD]"
        xSql = xSql & ",? AS [新旧区分]"
        Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx), 4, 0)     '業態CD:numeric(4, 0)
        Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_TENPO_CODE, vIdx), 4, 0)      '店舗CD:numeric(4, 0)
        Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_MENU_KUBUN, vIdx), 1, 0)      'ﾒﾆｭｰ区分:numeric(1, 0)
        Call xParameterList.AddVarchar(apCopyToListDBResult.RecordTbl(IDX_MENU_CODE, vIdx), 20)         'ﾒﾆｭｰCD:varchar(20)
        Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_NEW_OLD_KUBUN, vIdx), 1, 0)   '新旧区分:numeric(1, 0)
        xSql = xSql & ",複写元.[ﾚｼﾋﾟ区分]"
        xSql = xSql & ",複写元.[ｻﾌﾞﾒﾆｭｰCD]"
        xSql = xSql & ",複写元.[選択レイアウトCD]"
        xSql = xSql & ",? AS [ﾕｰｻﾞID]"
        xSql = xSql & ",? AS [更新日付]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(apstrUpdateDate, 19)     '更新日付, varchar(19)
        xSql = xSql & " FROM [C_調理工程表] AS 複写元"
        xSql = xSql & " WHERE 複写元.[調理工程表ID] = ?"
        Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_COPY_FROM_ID, vIdx), 32, 0)     '調理工程表ID:numeric(32, 0)
        
        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCopyTransLogic_1(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        
        
        'SQL文（[C_調理工程表].[調理工程表ID]の取得）
        xSql = "SELECT @@IDENTITY FROM [C_調理工程表]"
        
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCopyTransLogic_2(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            xstrKouteihyoId = CStr(xDBResult.FirstData)
        Case Else
            'SQL_NG & SQL_DATA_NONE
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    Else
        'SQL文（[C_一時保存_調理工程表詳細]の削除(DELETE)）
        xSql = ""
        xSql = xSql & "DELETE FROM [C_一時保存_調理工程表詳細]"
        xSql = xSql & " WHERE [調理工程表ID] = ?"
        Call xParameterList.AddNumeric(xstrKouteihyoId, 32, 0)  '調理工程表ID:numeric(32, 0)
        
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCopyTransLogic_3(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        
        'SQL文（[C_一時保存_調理工程表]の削除(DELETE)）
        xSql = ""
        xSql = xSql & "DELETE FROM [C_一時保存_調理工程表]"
        xSql = xSql & " WHERE [調理工程表ID] = ?"
        Call xParameterList.AddNumeric(xstrKouteihyoId, 32, 0)  '調理工程表ID:numeric(32, 0)
        
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCopyTransLogic_4(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        
        
        'SQL文（[C_調理工程表]への登録(UPDATE)）
        '・公開ステータスは「1:公開中 → 2:公開中(最新未公開ﾃﾞｰﾀ有)」or「4:公開停止 → 3:公開停止(最新未公開ﾃﾞｰﾀ有)」or「更新なし」
        xSql = ""
        xSql = xSql & "UPDATE [C_調理工程表] SET"
        xSql = xSql & " [作成日時] = CASE WHEN [作成日時] = '' THEN ? ELSE [作成日時] END"
        Call xParameterList.AddVarchar(apstrUpdateDate, 19)     '作成日時, varchar(19)
        xSql = xSql & ",[公開ステータス] = CASE [公開ステータス] WHEN 1 THEN 2 WHEN 4 THEN 3 ELSE [公開ステータス] END"
        xSql = xSql & ",[選択レイアウトCD] = (SELECT 複写元.[選択レイアウトCD] FROM [C_調理工程表] AS 複写元 WHERE 複写元.[調理工程表ID] = ?)"
        Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_COPY_FROM_ID, vIdx), 32, 0)     '調理工程表ID:numeric(32, 0)
        xSql = xSql & ",[ﾕｰｻﾞID] = ?"
        xSql = xSql & ",[更新日付] = ?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(apstrUpdateDate, 19)     '更新日付, varchar(19)
        xSql = xSql & " WHERE [調理工程表ID] = ?"
        Call xParameterList.AddNumeric(xstrKouteihyoId, 32, 0)  '調理工程表ID:numeric(32, 0)
        
        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCopyTransLogic_5(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        
        
        'SQL文（[C_調理工程表詳細]より作成日時の取得）
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [入力値]"
        xSql = xSql & " FROM [C_調理工程表詳細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [調理工程表ID] = ?"
        xSql = xSql & " AND [表示内容ID] = 'R02_027'"
        xSql = xSql & " AND [枝番] = 0"
        xSql = xSql & " AND [入力値] > ''"
        Call xParameterList.AddNumeric(xstrKouteihyoId, 32, 0)  '調理工程表ID:numeric(32, 0)
        
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCopyTransLogic_5(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            xstrCreateDate = CStr(xDBResult.FirstData)
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    End If
    
    
    'SQL文（[C_調理工程表詳細]への登録前DELETE）
    xSql = ""
    xSql = xSql & "DELETE FROM [C_調理工程表詳細]"
    xSql = xSql & " WHERE [調理工程表ID] = ?"
    Call xParameterList.AddNumeric(xstrKouteihyoId, 32, 0)  '調理工程表ID:numeric(32, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCopyTransLogic_6(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文（[C_調理工程表詳細]への登録）
    xSql = ""
    xSql = xSql & "INSERT INTO [C_調理工程表詳細] "
    xSql = xSql & "([調理工程表ID]"
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[帳票項目ID]"
    xSql = xSql & ",[枝番]"
    xSql = xSql & ",[入力値]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [調理工程表ID]"
    Call xParameterList.AddNumeric(xstrKouteihyoId, 32, 0)  '調理工程表ID:numeric(32, 0)
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[帳票項目ID]"
    xSql = xSql & ",[枝番]"
    xSql = xSql & ",CASE [表示内容ID]"
    xSql = xSql & " WHEN 'R02_027' THEN ?"
    xSql = xSql & " WHEN 'R02_028' THEN ?"
    xSql = xSql & " ELSE [入力値]"
    xSql = xSql & " END AS 入力値"
    Call xParameterList.AddVarchar(xstrCreateDate,  720)    '入力値('R02_027'→作成日時), varchar(720)
    Call xParameterList.AddVarchar(apstrUpdateDate, 720)    '入力値('R02_028'→更新日時), varchar(720)
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)     '更新日付, varchar(19)
    xSql = xSql & " FROM [C_調理工程表詳細]"
    xSql = xSql & " WHERE [調理工程表ID] = ?"
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_COPY_FROM_ID, vIdx), 32, 0)     '調理工程表ID:numeric(32, 0)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCopyTransLogic_7(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文（[WC_複写先メニュー調理工程表情報].[複写処理結果]の更新）
    xSql = ""
    xSql = xSql & "UPDATE [WC_複写先メニュー調理工程表情報] SET"
    xSql = xSql & " [複写処理結果] = 1"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [業態CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [ﾒﾆｭｰ区分] = ?"
    xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
    xSql = xSql & " AND [新旧区分] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx), 4, 0)     '業態CD:numeric(4, 0)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_TENPO_CODE, vIdx), 4, 0)      '店舗CD:numeric(4, 0)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_MENU_KUBUN, vIdx), 1, 0)      'ﾒﾆｭｰ区分:numeric(1, 0)
    Call xParameterList.AddVarchar(apCopyToListDBResult.RecordTbl(IDX_MENU_CODE, vIdx), 20)         'ﾒﾆｭｰCD:varchar(20)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_NEW_OLD_KUBUN, vIdx), 1, 0)   '新旧区分:numeric(1, 0)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCopyTransLogic_8(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCopyTransLogic = True
    
End Function

Function afUpdateWork_CopyResultFailed(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_CopyResultFailed
'*  機能概要    : [WC_複写先メニュー調理工程表情報].[複写処理結果]の更新（失敗）
'*  引数        : ByVal vIdx : apCopyToListDBResult.RecordTblのレコードINDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Const IDX_GYOTAI_CODE   = 0
    Const IDX_TENPO_CODE    = 1
    Const IDX_MENU_KUBUN    = 2
    Const IDX_MENU_CODE     = 3
    Const IDX_NEW_OLD_KUBUN = 4
    Const IDX_COPY_FROM_ID  = 5
    Const IDX_COPY_TO_ID    = 6
    Const IDX_KOUTEI_KUBUN  = 7
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_CopyResultFailed = False
    
    Set xParameterList = New ParameterList
    'SQL文（[WC_複写先メニュー調理工程表情報].[複写処理結果]の更新）
    xSql = ""
    xSql = xSql & "UPDATE [WC_複写先メニュー調理工程表情報] SET"
    xSql = xSql & " [複写処理結果] = 9"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [業態CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [ﾒﾆｭｰ区分] = ?"
    xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
    xSql = xSql & " AND [新旧区分] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx), 4, 0)     '業態CD:numeric(4, 0)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_TENPO_CODE, vIdx), 4, 0)      '店舗CD:numeric(4, 0)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_MENU_KUBUN, vIdx), 1, 0)      'ﾒﾆｭｰ区分:numeric(1, 0)
    Call xParameterList.AddVarchar(apCopyToListDBResult.RecordTbl(IDX_MENU_CODE, vIdx), 20)         'ﾒﾆｭｰCD:varchar(20)
    Call xParameterList.AddNumeric(apCopyToListDBResult.RecordTbl(IDX_NEW_OLD_KUBUN, vIdx), 1, 0)   '新旧区分:numeric(1, 0)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_CopyResultFailed(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWork_CopyResultFailed = True
    
End Function


Function afUpdateCountOfCopySuccessful()
'************************************************************************
'*  関数名      : Function afUpdateCountOfCopySuccessful
'*  機能概要    : 複写成功件数をワークに更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateCountOfCopySuccessful = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表複写対象] SET"
    xSql = xSql & " [複写件数] = TMP.複写件数"
    xSql = xSql & ",[業態店舗名称] = CASE WHEN TMP.エラー件数 > 0 THEN '（エラー有）' ELSE '' END + [業態店舗名称]"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",SUM(CASE WHEN [複写処理結果] = 1 THEN 1 ELSE 0 END) AS 複写件数"
    xSql = xSql & ",SUM(CASE WHEN [複写処理結果] = 9 THEN 1 ELSE 0 END) AS エラー件数"
    xSql = xSql & " FROM [WC_複写先メニュー調理工程表情報]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_調理工程表複写対象].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_調理工程表複写対象].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_調理工程表複写対象].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WC_調理工程表複写対象].[企業CD]"
    xSql = xSql & " AND TMP.[業態CD] = [WC_調理工程表複写対象].[業態CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [WC_調理工程表複写対象].[店舗CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateCountOfCopySuccessful(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateCountOfCopySuccessful = True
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


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : [複写対象フラグ] = 1のみとなるように行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表複写対象] SET"
    xSql = xSql & " [行番号] = 0"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    xParameterList.Clear()
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表複写対象] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_調理工程表複写対象].[SESSIONID]"
    xSql = xSql & ",[WC_調理工程表複写対象].[作成日時]"
    xSql = xSql & ",[WC_調理工程表複写対象].[サーバー名]"
    xSql = xSql & ",[WC_調理工程表複写対象].[企業CD]"
    xSql = xSql & ",[WC_調理工程表複写対象].[業態CD]"
    xSql = xSql & ",[WC_調理工程表複写対象].[店舗CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " CASE WHEN [WC_調理工程表複写対象].[業態CD] > 0 THEN 0 ELSE 1 END"
    xSql = xSql & ",[WC_調理工程表複写対象].[業態CD]"
    xSql = xSql & ",[WC_調理工程表複写対象].[店舗CD]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WC_調理工程表複写対象]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [複写対象フラグ] = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_調理工程表複写対象].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_調理工程表複写対象].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_調理工程表複写対象].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WC_調理工程表複写対象].[企業CD]"
    xSql = xSql & " AND TMP.[業態CD] = [WC_調理工程表複写対象].[業態CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [WC_調理工程表複写対象].[店舗CD]"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumber = True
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


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WC_調理工程表複写対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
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
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[業態店舗名称]"
    xSql = xSql & ",[メニュー件数]"
    xSql = xSql & ",[調理工程表件数]"
    xSql = xSql & ",[複写件数]"
    xSql = xSql & " FROM [WC_調理工程表複写対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set apLayerMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp)")
    Select Case apLayerMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apLayerMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Const IDX_GYOTAI_CODE  = 0
    Const IDX_TENPO_CODE   = 1
    Const IDX_GYOTEN_NAME  = 2
    Const IDX_MENU_COUNT   = 3
    Const IDX_COUNT_BEFORE = 4
    Const IDX_COUNT_AFTER  = 5
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xGyotaiCode
    Dim xTenpoCode
    Dim xCount
    Dim xIdx
    
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apLayerMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<div id="divCopyChoriKouteihyoAllLayer_Result_PageButtons" style="padding-top: 10px;">
    <%'画面遷移ボタン部分'%>
    <table width="620px" id="tblCopyChoriKouteihyoAllLayer_Result_PageButtons">
    <tr>
        <td>
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgCopyChoriKouteihyoAllLayer_Result_PagePrev2"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgCopyChoriKouteihyoAllLayer_Result_PagePrev"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る" />
        </td>
        <td width="140px" class="cell_right">
            <select id="lngCopyChoriKouteihyoAllLayer_Result_CurrentPage" class="selNum4" onfocus="this.prevValue=this.value;">
                <% For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
                <% Next %>
            </select>
            /<% cwStr(xMaxPage) %>ページ
        </td>
        <td width="60px" class="cell_left">
            （<% cwStr(aplngDataCount) %>件）
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgCopyChoriKouteihyoAllLayer_Result_PageNext"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgCopyChoriKouteihyoAllLayer_Result_PageNext2"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む" />
        </td>
        <td>
        </td>
    </tr>
    </table>
</div>
<div id="idCopyChoriKouteihyoAllLayer_Result_MeisaiTable" style="margin-top: 5px;">
    <%'明細部分'%>
    <table width="620px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="5">
            ■複写先情報
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" width="50px">
            コード
        </td>
        <td class="cell_header cell_center">
            名称
        </td>
        <td class="cell_header cell_center" width="80px">
            メニュー件数
        </td>
        <td class="cell_header cell_center" width="80px">
            複写前件数
        </td>
        <td class="cell_header cell_center" width="80px">
            複写した件数
        </td>
    </tr>
    <%
    xGyotaiCode = 0
    xTenpoCode  = 0
    For xIdx = 0 To UBound(apLayerMeisaiDBResult.RecordTbl, 2)
        If xGyotaiCode = 0 And CLng(apLayerMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, xIdx)) > 0 Then
    %>
    <tr>
        <td class="cell_header2" colspan="5">
            業態メニュー
        </td>
    </tr>
    <%
        End If
        If xTenpoCode = 0 And CLng(apLayerMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, xIdx)) > 0 Then
    %>
    <tr>
        <td class="cell_header2" colspan="5">
            店舗メニュー
        </td>
    </tr>
    <%
        End If
        xGyotaiCode = CLng(apLayerMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, xIdx))
        xTenpoCode  = CLng(apLayerMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, xIdx))
        
        xCount = CLng(apLayerMeisaiDBResult.RecordTbl(IDX_COUNT_AFTER, xIdx))
    %>
    <tr>
        <td class="cell_field cell_right">
            <% cwStr(cfIIf(xGyotaiCode > 0, xGyotaiCode, xTenpoCode)) %>
        </td>
        <td class="cell_field cell_left">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_GYOTEN_NAME, xIdx)) %>
        </td>
        <td class="cell_field cell_right">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_MENU_COUNT, xIdx)) %>
        </td>
        <td class="cell_field cell_right">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_COUNT_BEFORE, xIdx)) %>
        </td>
        <td class="cell_field cell_right">
            <span style="<% cwStr(cfIIf(xCount > 0, "color: red;", "")) %>"><% cwStr(xCount) %></span>
        </td>
    </tr>
    <% Next %>
    </table>
</div>
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_Result_strWorkCreateDate" value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_Result_hidMaxPage"        value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_Result_lngDisplayCount"   value="<% cwStr(aplngDisplayCount) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_CopyResult"               value="<% cwStr(aplngResultCode) %>" />
<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_CopyResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
