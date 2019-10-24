<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf010/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 店舗別日別明細画面のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（SKUの計算式変更） by 吉村
'************************************************************************
    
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
    apstrTenpo          = apRequestDataMap.GetStr("strTenpo")
    apdateRangeDateFrom = apRequestDataMap.GetStr("dateRangeDateFrom")
    aplngRangeDateDays  = apRequestDataMap.GetStr("lngRangeDateDays")
    aplngDisplayCount   = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrKitenDay       = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngTenpoCd            = apRequestDataMap.GetLng("lngTenpoCd", 0)          '更新時 or 削除時
    apdateTargetDate        = apRequestDataMap.GetStr("dateTargetDate")         '更新時 or 削除時
    apstrMenuWorkCreateDate = apRequestDataMap.GetStr("strMenuWorkCreateDate")  '更新時
    apstrSourceId       = apRequestDataMap.GetStr("strSourceId")
    apdateRangeDateTo   = cfFormatDateYMD(DateAdd("d", aplngRangeDateDays - 1, apdateRangeDateFrom))
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Select Case apstrSourceId
    Case ""
        Call csCollectOperationLog("検索実行")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrTenpo＝【" & apstrTenpo & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateRangeDateFrom＝【" & apdateRangeDateFrom & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateRangeDateTo＝【" & apdateRangeDateTo & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngDisplayCount＝【" & aplngDisplayCount & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
    Case "Update"
        Call csCollectOperationLog("更新(" & aplngTenpoCd & "," & apdateTargetDate & ")")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngTenpoCd＝【" & aplngTenpoCd & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateTargetDate＝【" & apdateTargetDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrMenuWorkCreateDate＝【" & apstrMenuWorkCreateDate & "】")
    Case "Delete"
        Call csCollectOperationLog("削除(" & aplngTenpoCd & "," & apdateTargetDate & ")")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngTenpoCd＝【" & aplngTenpoCd & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateTargetDate＝【" & apdateTargetDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrMenuWorkCreateDate＝【" & apstrMenuWorkCreateDate & "】")
    Case "BackToMeisai"
        'ﾒﾆｭｰ別生産計画入力画面から戻ってきた
    End Select
    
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
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    Select Case apstrSourceId
    Case ""
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    Case "Update"
        '--------------------------------------------------------
        ' [C_日別生産計画F]の更新処理
        '--------------------------------------------------------
        If Not afUpdateTrans_MeisaiSearch() Then
            Exit Sub
        End If
    Case "Delete"
        '--------------------------------------------------------
        ' [C_日別生産計画F]の削除処理
        '--------------------------------------------------------
        If Not afDeleteTrans_MeisaiSearch() Then
            Exit Sub
        End If
    Case "BackToMeisai"
        '---
    End Select
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apMeisaiDBResult.RecordCnt = 0 Then
        If apstrSourceId = "" Then
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WC_生産計画入力対象] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_生産計画入力対象] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    xSql = xSql & ",? AS [企業CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & ",[M_店舗].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",[M_店舗].[業態CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & " FROM [M_店舗]"
    If Not(apblnIsTenpo) Then
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrTenpo, xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    End If
    xSql = xSql & " CROSS JOIN [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " WHERE [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)         '年月日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)           '年月日, varchar(10)
    If apblnIsTenpo Then
        xSql = xSql & " AND [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD, numeric(4, 0)
    End If
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateTrans_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afUpdateTrans_MeisaiSearch
'*  機能概要    : [C_日別生産計画F]の更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateTrans_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "MERGE [C_日別生産計画F] USING "
    xSql = xSql & "(SELECT * FROM [WC_日別生産計画]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19)     '作成日時, varchar(19) ※WC_日別生産計画の作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & ") AS WORK"
    xSql = xSql & " ON [C_日別生産計画F].[企業CD] = WORK.[企業CD]"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = WORK.[店舗CD]"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] = WORK.[年月日]"
    xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD]"
    xSql = xSql & " WHEN MATCHED"
    xSql = xSql & " THEN" '存在する場合はUPDATE
    xSql = xSql & " UPDATE SET"
    xSql = xSql & " [持込み数] = ISNULL(WORK.[持込み数], 0)"
    xSql = xSql & ",[店内生産数] = ISNULL(WORK.[店内生産数], 0)"
    xSql = xSql & ",[時間帯1生産数] = ISNULL(WORK.[時間帯1生産数], 0)"
    xSql = xSql & ",[時間帯2生産数] = ISNULL(WORK.[時間帯2生産数], 0)"
    xSql = xSql & ",[時間帯3生産数] = ISNULL(WORK.[時間帯3生産数], 0)"
    xSql = xSql & ",[時間帯4生産数] = ISNULL(WORK.[時間帯4生産数], 0)"
    xSql = xSql & ",[時間帯5生産数] = ISNULL(WORK.[時間帯5生産数], 0)"
    xSql = xSql & ",[時間帯6生産数] = ISNULL(WORK.[時間帯6生産数], 0)"
    xSql = xSql & ",[時間帯7生産数] = ISNULL(WORK.[時間帯7生産数], 0)"
    xSql = xSql & ",[時間帯8生産数] = ISNULL(WORK.[時間帯8生産数], 0)"
    xSql = xSql & ",[時間帯9生産数] = ISNULL(WORK.[時間帯9生産数], 0)"
    xSql = xSql & ",[時間帯1鉄板数] = ISNULL(WORK.[時間帯1鉄板数], 0)"
    xSql = xSql & ",[時間帯2鉄板数] = ISNULL(WORK.[時間帯2鉄板数], 0)"
    xSql = xSql & ",[時間帯3鉄板数] = ISNULL(WORK.[時間帯3鉄板数], 0)"
    xSql = xSql & ",[時間帯4鉄板数] = ISNULL(WORK.[時間帯4鉄板数], 0)"
    xSql = xSql & ",[時間帯5鉄板数] = ISNULL(WORK.[時間帯5鉄板数], 0)"
    xSql = xSql & ",[時間帯6鉄板数] = ISNULL(WORK.[時間帯6鉄板数], 0)"
    xSql = xSql & ",[時間帯7鉄板数] = ISNULL(WORK.[時間帯7鉄板数], 0)"
    xSql = xSql & ",[時間帯8鉄板数] = ISNULL(WORK.[時間帯8鉄板数], 0)"
    xSql = xSql & ",[時間帯9鉄板数] = ISNULL(WORK.[時間帯9鉄板数], 0)"
    xSql = xSql & ",[持出し数] = ISNULL(WORK.[持出し数], 0)"
    xSql = xSql & ",[合計数量] = ISNULL(WORK.[合計数量], 0)"
    xSql = xSql & ",[売価金額] = ISNULL(WORK.[売価金額], 0)"
    xSql = xSql & ",[原価金額] = ISNULL(WORK.[原価金額], 0)"
    xSql = xSql & ",[ﾕｰｻﾞID] = ?"
    xSql = xSql & ",[更新日付] = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19) '更新日付, varchar(19)
    xSql = xSql & " WHEN NOT MATCHED AND "
    xSql = xSql & "(ISNULL(WORK.[持込み数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[店内生産数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯1鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯2鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯3鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯4鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯5鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯6鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯7鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯8鉄板数], 0) > 0"
    xSql = xSql & " OR ISNULL(WORK.[時間帯9鉄板数], 0) > 0"
    xSql = xSql & ")"
    xSql = xSql & " THEN" '存在しない場合は(持込み数＞０or店内生産数＞０)ならばINSERT
    xSql = xSql & " INSERT "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[持込み食材CD]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[店内生産数]"
    xSql = xSql & ",[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[時間帯1鉄板数]"
    xSql = xSql & ",[時間帯2鉄板数]"
    xSql = xSql & ",[時間帯3鉄板数]"
    xSql = xSql & ",[時間帯4鉄板数]"
    xSql = xSql & ",[時間帯5鉄板数]"
    xSql = xSql & ",[時間帯6鉄板数]"
    xSql = xSql & ",[時間帯7鉄板数]"
    xSql = xSql & ",[時間帯8鉄板数]"
    xSql = xSql & ",[時間帯9鉄板数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[合計数量]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ",[売価金額]"
    xSql = xSql & ",[原価金額]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(WORK.[企業CD]"
    xSql = xSql & ",WORK.[店舗CD]"
    xSql = xSql & ",WORK.[年月日]"
    xSql = xSql & ",WORK.[ﾒﾆｭｰCD]"
    xSql = xSql & ",WORK.[持込み食材CD]"
    xSql = xSql & ",ISNULL(WORK.[持込み数], 0)"
    xSql = xSql & ",ISNULL(WORK.[店内生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯1生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯2生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯3生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯4生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯5生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯6生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯7生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯8生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯9生産数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯1鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯2鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯3鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯4鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯5鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯6鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯7鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯8鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[時間帯9鉄板数], 0)"
    xSql = xSql & ",ISNULL(WORK.[持出し数], 0)"
    xSql = xSql & ",ISNULL(WORK.[合計数量], 0)"
    xSql = xSql & ",ISNULL(WORK.[売価], 0)"
    xSql = xSql & ",ISNULL(WORK.[生産原価], 0)"
    xSql = xSql & ",ISNULL(WORK.[持込み原価], 0)"
    xSql = xSql & ",ISNULL(WORK.[売価金額], 0)"
    xSql = xSql & ",ISNULL(WORK.[原価金額], 0)"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ");"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19) '更新日付, varchar(19)
    
    'MERGE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTrans_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateTrans_MeisaiSearch = True
    Case Else
        'SQL_NG
        afUpdateTrans_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteTrans_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteTrans_MeisaiSearch
'*  機能概要    : [C_日別生産計画F]の削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTrans_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_日別生産計画F]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [年月日] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTrans_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTrans_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteTrans_MeisaiSearch = False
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（SKUの計算式変更） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [WC_生産計画入力対象].[店舗CD]"     '0
    xSql = xSql & ",[WC_生産計画入力対象].[店舗名称]"   '1
    xSql = xSql & ",[WC_生産計画入力対象].[年月日]"     '2
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [WC_生産計画入力対象].[年月日])"
    xSql = xSql & " THEN 'colorHoliday'"
    xSql = xSql & " ELSE 'colorWeekday' + CONVERT(varchar, DATEPART(weekday, [WC_生産計画入力対象].[年月日]))"
    xSql = xSql & " END AS COLOR"                       '3
    xSql = xSql & ",生産計画.持込み数計"                '4
    xSql = xSql & ",生産計画.店内生産数計"              '5
    xSql = xSql & ",生産計画.持出し数計"                '6
    xSql = xSql & ",生産計画.ＳＫＵ"                    '7
    xSql = xSql & ",生産計画.原価率"                    '8
    xSql = xSql & ",生産計画.合計金額"                  '9
    xSql = xSql & ",生産計画.最終更新日付"              '10
    xSql = xSql & " FROM [WC_生産計画入力対象] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",SUM([持込み数]) AS 持込み数計"
    xSql = xSql & ",SUM([店内生産数]) AS 店内生産数計"
    xSql = xSql & ",SUM([持出し数]) AS 持出し数計"
    xSql = xSql & ",SUM(CASE WHEN [店内生産数] > 0 OR [持込み数] > 0 THEN 1 ELSE 0 END) AS ＳＫＵ"
    xSql = xSql & ",ROUND(SUM([持込み数] * [持込み原価] + (([店内生産数] - [持出し数]) * [生産原価])) * 100"
    xSql = xSql & " / NULLIF(SUM(([持込み数] + [店内生産数] - [持出し数]) * [売価]), 0), 1) AS 原価率"
    xSql = xSql & ",SUM(([持込み数] + [店内生産数] - [持出し数]) * [売価]) AS 合計金額"
    xSql = xSql & ",MAX([更新日付]) AS 最終更新日付"
    xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ") AS 生産計画"
    xSql = xSql & " ON 生産計画.[企業CD] = [WC_生産計画入力対象].[企業CD]"
    xSql = xSql & " AND 生産計画.[店舗CD] = [WC_生産計画入力対象].[店舗CD]"
    xSql = xSql & " AND 生産計画.[年月日] = [WC_生産計画入力対象].[年月日]"
    xSql = xSql & " WHERE [WC_生産計画入力対象].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[作成日時] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[サーバー名] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[企業CD] = ?"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WC_生産計画入力対象].[店舗CD]"
    xSql = xSql & ",[WC_生産計画入力対象].[年月日]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
Const IDX_TENPO_CODE = 0
Const IDX_TENPO_NAME = 1
Dim xResultMessage
Dim xBreakKey
Dim xIdx
    xResultMessage = ""
    If apstrSourceId = "Update" Or apstrSourceId = "Delete" Then
        '(店舗名)、MM月DD日の{更新|削除}が終了しました。
        If Not(apblnIsTenpo) Then
            For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
                If aplngTenpoCd = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, xIdx), 0) Then
                    xResultMessage = xResultMessage & apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, xIdx) & "、"
                    Exit For
                End If
            Next
        End If
        xResultMessage = xResultMessage & cfMonth(apdateTargetDate) & "月" & cfDay(apdateTargetDate) & "日の"
        Select Case apstrSourceId
        Case "Update"
            xResultMessage = xResultMessage & MSG_INF003
        Case "Delete"
            xResultMessage = xResultMessage & MSG_INF002
        End Select
    End If
%>
<div id="divResult_MeisaiSearch" style="margin-top: 10px;">
    <table class="tbl_radius tbl_shadow tbl_border">
    <%
        Call asCreateHtml_MeisaiSearch_TableHeader()
        xBreakKey = 0
        For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If Not(apblnIsTenpo) And xBreakKey <> cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, xIdx), 0) Then
                Call asCreateHtml_MeisaiSearch_TableTenpo(xIdx)
                xBreakKey = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, xIdx), 0)
            End If
            Call asCreateHtml_MeisaiSearch_TableField(xIdx)
        Next
    %>
    </table>
    <input type="hidden" id="hidMeisaiSearchResult" value="0" />
    <input type="hidden" id="hidResultMessage"  value="<% cwStr(xResultMessage) %>" />
    <input type="hidden" id="hidTenpo"          value="<% cwStr(apstrTenpo) %>" />
    <input type="hidden" id="hidRangeDateFrom"  value="<% cwStr(apdateRangeDateFrom) %>" />
    <input type="hidden" id="hidRangeDateDays"  value="<% cwStr(aplngRangeDateDays) %>" />
    <input type="hidden" id="hidDisplayCount"   value="<% cwStr(aplngDisplayCount) %>" />
    <input type="hidden" id="strWorkCreateDate" value="<% cwStr(apstrWorkCreateDate) %>" />
    <input type="hidden" id="strSourceId" />
</div>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" colspan="2" nowrap>対象日付</td>
    <td class="cell_header cell_center" width="80px" nowrap>持込み数計</td>
    <td class="cell_header cell_center" width="80px" nowrap>店内生産数計</td>
    <td class="cell_header cell_center" width="100px" nowrap>内、持出し数計</td>
    <td class="cell_header cell_center" width="80px" nowrap>ＳＫＵ</td>
    <td class="cell_header cell_center" width="50px" nowrap>原価率</td>
    <td class="cell_header cell_center" width="60px" nowrap>合計金額</td>
    <td class="cell_header cell_center" width="120px" nowrap>最終更新日付</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableTenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableTenpo()
'*  機能概要    : 検索処理結果のテーブル店舗ヘッダHTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Const IDX_TENPO_CODE            = 0
    Const IDX_TENPO_NAME            = 1
%>
<tr>
    <td class="cell_header2" colspan="9">
        (<% cwStr(cfNullToDefault(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx), "")) %>)
        <% cwStr(cfNullToDefault(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx), "")) %>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Const IDX_TENPO_CODE            = 0
    Const IDX_TENPO_NAME            = 1
    Const IDX_DATE                  = 2
    Const IDX_COLOR                 = 3
    Const IDX_MOCHIKOMI_AMOUNT      = 4
    Const IDX_SEISAN_TOTAL_AMOUNT   = 5
    Const IDX_MOCHIDASHI_AMOUNT     = 6
    Const IDX_SKU                   = 7
    Const IDX_GENKA_RATE            = 8
    Const IDX_TOTAL_AMOUNT          = 9
    Const IDX_LAST_UPDATE_DATE      = 10
    Dim xClass
    xClass = cfIIf(apMeisaiDBResult.RecordTbl(IDX_LAST_UPDATE_DATE, vIdx) > apstrWorkCreateDate, "updated", "")
%>
<tr>
    <td class="cell_field cell_center" width="80px" nowrap>
        <span id="idTargetDate_<% cwStr(vIdx) %>" class="forLinkText linkTargetDate">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_DATE, vIdx)) %>
        </span>
        <input type="hidden" class="hidTenpoCode" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>">
        <input type="hidden" class="hidTargetDate" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_DATE, vIdx)) %>">
    </td>
    <td class="cell_field cell_center" width="16px" nowrap>
        <span class="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_COLOR, vIdx)) %>">
            <% cwStr(WeekDayName(Weekday(apMeisaiDBResult.RecordTbl(IDX_DATE, vIdx)), True)) %>
        </span>
    </td>
    <td class="cell_field cell_right <% cwStr(xClass) %>" width="80px" nowrap>
        <% cwStr(cfNullToDefault(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, vIdx), 0), "")) %>
    </td>
    <td class="cell_field cell_right <% cwStr(xClass) %>" width="80px" nowrap>
        <% cwStr(cfNullToDefault(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SEISAN_TOTAL_AMOUNT, vIdx), 0), "")) %>
    </td>
    <td class="cell_field cell_right <% cwStr(xClass) %>" width="100px" nowrap>
        <% cwStr(cfNullToDefault(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, vIdx), 0), "")) %>
    </td>
    <td class="cell_field cell_right <% cwStr(xClass) %>" width="80px" nowrap>
        <% cwStr(cfNullToDefault(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SKU, vIdx), 0), "")) %>
    </td>
    <td class="cell_field cell_right <% cwStr(xClass) %>" width="50px" nowrap>
        <% cwStr(cfNullToDefault(afFormatCommaRate(apMeisaiDBResult.RecordTbl(IDX_GENKA_RATE, vIdx), 1), "")) %>
    </td>
    <td class="cell_field cell_right <% cwStr(xClass) %>" width="60px" nowrap>
        <% cwStr(cfNullToDefault(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_TOTAL_AMOUNT, vIdx), 0), "")) %>
    </td>
    <td class="cell_field cell_center <% cwStr(xClass) %>" width="120px" nowrap>
        <% cwStr(cfNullToDefault(apMeisaiDBResult.RecordTbl(IDX_LAST_UPDATE_DATE, vIdx), "")) %>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
