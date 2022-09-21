<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf020/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 生産実績入力画面のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加・レイアウトの一部修正） by 吉村
'*              : Rev 16.7.11  追加対応（生産管理対象外でも計画入力有りのメニューは入力可とする） by 吉村
'*              : Rev 22.1.17  No.268 生産計画発注リスト出力条件の追加 by 鈴木
'*          　  : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) by 中間
'*              : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) 追加分 by 村山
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
    aplngTenpo          = apRequestDataMap.GetLng("lngTenpo", 0)
    aplngTenpoCd        = apRequestDataMap.GetLng("lngTenpoCd", 0)
    apdateTargetDate    = apRequestDataMap.GetStr("dateTargetDate")
    aplngDisplayCount   = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngNebikiKingaku  = apRequestDataMap.GetLng("lngNebikiKingaku", 0)
    apblnShowKeikakuWarn= apRequestDataMap.GetBool("blnShowKeikakuWarn")
    aplngCurrentPage    = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId       = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngTenpo＝【" & aplngTenpo & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateTargetDate＝【" & apdateTargetDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngDisplayCount＝【" & aplngDisplayCount & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
    Else
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "ページ遷移")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrSourceId＝【" & apstrSourceId & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngCurrentPage＝【" & aplngCurrentPage & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngDisplayCount＝【" & aplngDisplayCount & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngTenpoCd＝【" & aplngTenpoCd & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateTargetDate＝【" & apdateTargetDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngNebikiKingaku＝【" & aplngNebikiKingaku & "】")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（開始）
            Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        End If
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（終了）
            Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        End If
        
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
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    If apstrSourceId = "" Then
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
    Else
        '--------------------------------------------------------
        ' ページ制御時にワークテーブルを更新しない（同期済）
        '--------------------------------------------------------
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WC_日別生産実績] "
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
'*  機能概要    : ワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xUseTenpoMenu
    Dim xRequireExpandRecipe
    
    afInsertWork_MeisaiSearch = False
    Call csWriteDebugLog("afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)", "START")
    
    '店舗メニュー使用判定
    If Not afGetTenpoInfo(xUseTenpoMenu) Then
        Exit Function
    End If
    If aplngResultCode = P_CON_RESULT_CODE_MENU_MASTER_NONE Then
        Exit Function
    End If
    
    '生産実績データをもとに、ワークに登録
    If Not afInsertWork_SeisanJisseki(xUseTenpoMenu) Then
        Exit Function
    End If
    
    '生産計画データをもとに、ワークに登録
    If Not afInsertWork_SeisanKeikaku(xUseTenpoMenu) Then
        Exit Function
    End If
    
    '生産管理対象のメニューをワークに登録する
    If Not afInsertWork_SeisanKanri(xUseTenpoMenu) Then
        Exit Function
    End If
    
    'この段階でメニュー数が確定しているので、件数を取得する
    If Not afGetWorkDataCount() Then
        Exit Function
    End If
    If aplngDataCount = 0 Then
        aplngResultCode = P_CON_RESULT_CODE_MENU_NONE
        Exit Function
    End If
    apblnShowKeikakuWarn = (aplngJissekiCount = 0 And aplngKeikakuCount > 0)
    
    '持込み原価を登録する （※店舗使用食材サブクエリを使うのでリスト登録後に更新）
    If Not afUpdateWork_MochikomiGenka() Then
        Exit Function
    End If
    
    'レシピ展開要否チェック
    If Not afGetRequireExpandRecipe(xRequireExpandRecipe) Then
        Exit Function
    End If
    
    If xRequireExpandRecipe Then
        'レシピ展開対象登録
        If Not afInsertTargetOfExpandRecipe() Then
            Exit Function
        End If
        
        'レシピ展開実行
        If Not afExpandRecipe_Menu() Then
            Exit Function
        End If
    End If
    
    'レシピ情報を元に生地食材を登録する
    If Not afUpdateWork_KijiShokuzai() Then
        Exit Function
    End If
    
    'ﾒﾆｭｰ分類CDを登録する
    If Not afUpdateWork_MenuBunruiCd(xUseTenpoMenu) Then
        Exit Function
    End If
    
    '行番号を設定する
    If Not afUpdateWork_RowNumber() Then
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch = True
    
End Function

Function afGetTenpoInfo(ByRef rUseTenpoMenu)
'************************************************************************
'*  関数名      : Function afGetTenpoInfo
'*  機能概要    : 店舗情報の取得
'*  引数        : ByRef rUseTenpoMenu  : 店舗メニュー使用有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTenpoInfo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_店舗].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",[M_店舗].[業態CD]"
    xSql = xSql & ",CASE WHEN EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS 店舗メニュー有"
    xSql = xSql & ",CASE WHEN EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_ﾒﾆｭｰ].[業態CD] = [M_店舗].[業態CD]"
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS 業態メニュー有"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    If apblnIsTenpo Then
        xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD, numeric(4, 0)
    Else
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngTenpo, xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTenpoInfo(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngTenpoCd    = cfTryCLng(xDBResult.RecordTbl(0, 0), 0)
        apstrTenpoName  = CStr(xDBResult.RecordTbl(1, 0))
        aplngGyotaiCd   = cfTryCLng(xDBResult.RecordTbl(2, 0), 0)
        If cfTryCLng(xDBResult.RecordTbl(3, 0), 0) = 1 Then
            rUseTenpoMenu = True
        Else
            If cfTryCLng(xDBResult.RecordTbl(4, 0), 0) = 1 Then
                rUseTenpoMenu = False
            Else
                aplngResultCode = P_CON_RESULT_CODE_MENU_MASTER_NONE
            End If
        End If
        afGetTenpoInfo = True
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetTenpoInfo(kensakuLoad_meisai.asp)", "NO TENPO")
        aplngResultCode = G_CON_RESULT_CODE_NG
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

Function afInsertWork_SeisanJisseki(ByVal vUseTenpoMenu)
'************************************************************************
'*  関数名      : Function afInsertWork_SeisanJisseki
'*  機能概要    : 生産実績データをもとに、ワークに登録
'*  引数        : ByVal vUseTenpoMenu  : 店舗メニュー使用有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.7.11  追加対応（生産管理対象外でも計画入力有りのメニューは入力可とする） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_SeisanJisseki = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_日別生産実績] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[管理区分]"
    xSql = xSql & ",[持込み食材CD]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ",[C_日別生産実績F].[企業CD]"
    xSql = xSql & ",[C_日別生産実績F].[店舗CD]"
    xSql = xSql & ",? AS [店舗名称]"
    xSql = xSql & ",? AS [業態CD]"
    Call xParameterList.AddVarchar(apstrTenpoName, 50)  '店舗名称, varchar(50)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD, numeric(4, 0)
    xSql = xSql & ",[C_日別生産実績F].[年月日]"
    xSql = xSql & ",[C_日別生産実績F].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ISNULL(CASE WHEN メニューマスタ.[新予約日] <= [C_日別生産実績F].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ名称] ELSE メニューマスタ.[ﾒﾆｭｰ名称] END, '') AS ﾒﾆｭｰ名称"
    xSql = xSql & ",CASE WHEN メニューマスタ.[ﾒﾆｭｰCD] IS NULL THEN 0 ELSE ISNULL([M_生産管理対象ﾒﾆｭｰ].[管理区分], 5) END AS 管理区分"
    xSql = xSql & ",[C_日別生産実績F].[持込み食材CD]"
    xSql = xSql & ",[C_日別生産実績F].[持込み数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯1生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯2生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯3生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯4生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯5生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯6生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯7生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯8生産数]"
    xSql = xSql & ",[C_日別生産実績F].[時間帯9生産数]"
    xSql = xSql & ",[C_日別生産実績F].[持出し数]"
    xSql = xSql & ",[C_日別生産実績F].[売価]"
    xSql = xSql & ",[C_日別生産実績F].[生産原価]"
    xSql = xSql & ",[C_日別生産実績F].[持込み原価]"
    xSql = xSql & " FROM [C_日別生産実績F] WITH(NOLOCK)"
    If vUseTenpoMenu Then
        xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [C_日別生産実績F].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[店舗CD] = [C_日別生産実績F].[店舗CD]"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [C_日別生産実績F].[ﾒﾆｭｰCD]"
    Else
        xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [C_日別生産実績F].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[業態CD] = ?"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [C_日別生産実績F].[ﾒﾆｭｰCD]"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD, numeric(4, 0)
    End If
    xSql = xSql & " LEFT JOIN [M_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " ON [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [C_日別生産実績F].[企業CD]"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = [C_日別生産実績F].[店舗CD]"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [C_日別生産実績F].[ﾒﾆｭｰCD]"
    xSql = xSql & " WHERE [C_日別生産実績F].[企業CD] = ?"
    xSql = xSql & " AND [C_日別生産実績F].[店舗CD] = ?"
    xSql = xSql & " AND [C_日別生産実績F].[年月日] = ?"
    xSql = xSql & " AND [C_日別生産実績F].[ﾒﾆｭｰCD] <> '0'"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_SeisanJisseki(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_SeisanJisseki = True
        aplngJissekiCount = xDBResult.RecordCnt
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

Function afInsertWork_SeisanKeikaku(ByVal vUseTenpoMenu)
'************************************************************************
'*  関数名      : Function afInsertWork_SeisanKeikaku
'*  機能概要    : 生産計画データをもとに、ワークに登録
'*  引数        : ByVal vUseTenpoMenu  : 店舗メニュー使用有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.7.11  追加対応（生産管理対象外でも計画入力有りのメニューは入力可とする） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_SeisanKeikaku = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_日別生産実績] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[管理区分]"
    xSql = xSql & ",[持込み食材CD]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ",[C_日別生産計画F].[企業CD]"
    xSql = xSql & ",[C_日別生産計画F].[店舗CD]"
    xSql = xSql & ",? AS [店舗名称]"
    xSql = xSql & ",? AS [業態CD]"
    Call xParameterList.AddVarchar(apstrTenpoName, 50)  '店舗名称, varchar(50)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD, numeric(4, 0)
    xSql = xSql & ",[C_日別生産計画F].[年月日]"
    xSql = xSql & ",[C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ISNULL(CASE WHEN メニューマスタ.[新予約日] <= [C_日別生産計画F].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ名称] ELSE メニューマスタ.[ﾒﾆｭｰ名称] END, '') AS ﾒﾆｭｰ名称"
    xSql = xSql & ",CASE WHEN メニューマスタ.[ﾒﾆｭｰCD] IS NULL THEN 0 ELSE ISNULL([M_生産管理対象ﾒﾆｭｰ].[管理区分], 5) END AS 管理区分"
    xSql = xSql & ",[C_日別生産計画F].[持込み食材CD]"
    If aplngJissekiCount > 0 Then
        xSql = xSql & ",0 AS [持込み数]"
        xSql = xSql & ",0 AS [時間帯1生産数]"
        xSql = xSql & ",0 AS [時間帯2生産数]"
        xSql = xSql & ",0 AS [時間帯3生産数]"
        xSql = xSql & ",0 AS [時間帯4生産数]"
        xSql = xSql & ",0 AS [時間帯5生産数]"
        xSql = xSql & ",0 AS [時間帯6生産数]"
        xSql = xSql & ",0 AS [時間帯7生産数]"
        xSql = xSql & ",0 AS [時間帯8生産数]"
        xSql = xSql & ",0 AS [時間帯9生産数]"
        xSql = xSql & ",0 AS [持出し数]"
    Else
        xSql = xSql & ",[C_日別生産計画F].[持込み数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯1生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯2生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯3生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯4生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯5生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯6生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯7生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯8生産数]"
        xSql = xSql & ",[C_日別生産計画F].[時間帯9生産数]"
        xSql = xSql & ",[C_日別生産計画F].[持出し数]"
    End If
    xSql = xSql & ",CASE WHEN メニューマスタ.[新予約日] <= [C_日別生産計画F].[年月日] THEN メニューマスタ.[新売価] ELSE メニューマスタ.[売価] END AS 売価"
    xSql = xSql & ",CASE WHEN メニューマスタ.[新予約日] <= [C_日別生産計画F].[年月日] THEN メニューマスタ.[新原価] ELSE メニューマスタ.[原価] END AS 生産原価"
    xSql = xSql & ",0 AS [持込み原価]"
    xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"
    If vUseTenpoMenu Then
        xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [C_日別生産計画F].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[店舗CD] = [C_日別生産計画F].[店舗CD]"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    Else
        xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [C_日別生産計画F].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[業態CD] = ?"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD, numeric(4, 0)
    End If
    xSql = xSql & " LEFT JOIN [M_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " ON [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = [C_日別生産計画F].[店舗CD]"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WC_日別生産実績]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_SeisanKeikaku(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_SeisanKeikaku = True
        aplngKeikakuCount = xDBResult.RecordCnt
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

Function afInsertWork_SeisanKanri(ByVal vUseTenpoMenu)
'************************************************************************
'*  関数名      : Function afInsertWork_SeisanKanri
'*  機能概要    : 生産管理対象のメニューをワークに登録する
'*  引数        : ByVal vUseTenpoMenu  : 店舗メニュー使用有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_SeisanKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_日別生産実績] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[管理区分]"
    xSql = xSql & ",[持込み食材CD]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & ",? AS [店舗名称]"
    xSql = xSql & ",? AS [業態CD]"
    Call xParameterList.AddVarchar(apstrTenpoName, 50)  '店舗名称, varchar(50)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD, numeric(4, 0)
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ISNULL(CASE WHEN メニューマスタ.[新予約日] <= [Z_年月日].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ名称] ELSE メニューマスタ.[ﾒﾆｭｰ名称] END, '') AS ﾒﾆｭｰ名称"
    xSql = xSql & ",CASE WHEN メニューマスタ.[ﾒﾆｭｰCD] IS NULL THEN 0 ELSE [M_生産管理対象ﾒﾆｭｰ].[管理区分] END AS 管理区分"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[持込み食材CD]"
    xSql = xSql & ",0 AS [持込み数]"
    xSql = xSql & ",0 AS [時間帯1生産数]"
    xSql = xSql & ",0 AS [時間帯2生産数]"
    xSql = xSql & ",0 AS [時間帯3生産数]"
    xSql = xSql & ",0 AS [時間帯4生産数]"
    xSql = xSql & ",0 AS [時間帯5生産数]"
    xSql = xSql & ",0 AS [時間帯6生産数]"
    xSql = xSql & ",0 AS [時間帯7生産数]"
    xSql = xSql & ",0 AS [時間帯8生産数]"
    xSql = xSql & ",0 AS [時間帯9生産数]"
    xSql = xSql & ",0 AS [持出し数]"
    xSql = xSql & ",CASE WHEN メニューマスタ.[新予約日] <= [Z_年月日].[年月日] THEN メニューマスタ.[新売価] ELSE メニューマスタ.[売価] END AS 売価"
    xSql = xSql & ",CASE WHEN メニューマスタ.[新予約日] <= [Z_年月日].[年月日] THEN メニューマスタ.[新原価] ELSE メニューマスタ.[原価] END AS 生産原価"
    xSql = xSql & ",0 AS [持込み原価]"
    xSql = xSql & " FROM [M_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " CROSS JOIN [Z_年月日] WITH(NOLOCK)"
    If vUseTenpoMenu Then
        xSql = xSql & " INNER JOIN [M_店舗ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [M_生産管理対象ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[店舗CD] = [M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND メニューマスタ.[予約日] <= [Z_年月日].[年月日]"
        xSql = xSql & " AND メニューマスタ.[終了日] >= [Z_年月日].[年月日]"
    Else
        xSql = xSql & " INNER JOIN [M_ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [M_生産管理対象ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[業態CD] = ?"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND メニューマスタ.[予約日] <= [Z_年月日].[年月日]"
        xSql = xSql & " AND メニューマスタ.[終了日] >= [Z_年月日].[年月日]"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD, numeric(4, 0)
    End If
    xSql = xSql & " WHERE [M_生産管理対象ﾒﾆｭｰ].[企業CD] = ?"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = ?"
    xSql = xSql & " AND [Z_年月日].[年月日] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WC_日別生産実績]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_SeisanKanri(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_SeisanKanri = True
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

Function afUpdateWork_MochikomiGenka()
'************************************************************************
'*  関数名      : Function afUpdateWork_MochikomiGenka
'*  機能概要    : 持込み原価を登録する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xObjArgument
    Dim xDBResult
    
    afUpdateWork_MochikomiGenka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産実績] SET"
    xSql = xSql & " [持込み原価] = CASE WHEN 店舗使用食材.[半製品区分] = 1"
    xSql = xSql & " THEN "
    xSql = xSql & "(CASE WHEN [WC_日別生産実績].[年月日] >= 店舗使用食材.[新振替単価開始日]"
    xSql = xSql & " THEN "
    xSql = xSql & "(CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & " WHEN 0 THEN ROUND((CASE WHEN [WC_日別生産実績].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) * (100 + 店舗使用食材.[新振替単価]) / 100, 0)"
    xSql = xSql & " WHEN 1 THEN (CASE WHEN [WC_日別生産実績].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) + 店舗使用食材.[新振替単価]"
    xSql = xSql & " ELSE 店舗使用食材.[新振替単価]"
    xSql = xSql & " END"
    xSql = xSql & ")"
    xSql = xSql & " ELSE "
    xSql = xSql & "(CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & " WHEN 0 THEN ROUND((CASE WHEN [WC_日別生産実績].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) * (100 + 店舗使用食材.[振替単価]) / 100, 0)"
    xSql = xSql & " WHEN 1 THEN (CASE WHEN [WC_日別生産実績].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) + 店舗使用食材.[振替単価]"
    xSql = xSql & " ELSE 店舗使用食材.[振替単価]"
    xSql = xSql & " END"
    xSql = xSql & ")"
    xSql = xSql & " END"
    xSql = xSql & ")"
    xSql = xSql & " ELSE 店舗使用食材.[店舗売価]"
    xSql = xSql & " END"
    xSql = xSql & " FROM [WC_日別生産実績]"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_BaikaItem = True
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " ON 店舗使用食材.[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND 店舗使用食材.[店舗CD] = [WC_日別生産実績].[店舗CD]"
    xSql = xSql & " AND 店舗使用食材.[企業食材CD] = [WC_日別生産実績].[持込み食材CD]"
    xSql = xSql & " AND 店舗使用食材.[開始日] <= [WC_日別生産実績].[年月日]"
    xSql = xSql & " AND 店舗使用食材.[終了日] > [WC_日別生産実績].[年月日]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[持込み食材CD] <> ''"
    xSql = xSql & " AND ISNULL([WC_日別生産実績].[持込み原価],0) = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_MochikomiGenka(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_MochikomiGenka = True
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

Function afGetRequireExpandRecipe(ByRef rRequireExpandRecipe)
'************************************************************************
'*  関数名      : Function afGetRequireExpandRecipe
'*  機能概要    : レシピ展開要否チェック
'*  引数        : ByRef rRequireExpandRecipe  : レシピ展開要否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetRequireExpandRecipe = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [WC_日別生産実績]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [WC_日別生産実績].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, [WC_日別生産実績].[業態CD])"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [WC_日別生産実績].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetRequireExpandRecipe(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rRequireExpandRecipe = True
        afGetRequireExpandRecipe = True
    Case SQL_DATA_NONE
        rRequireExpandRecipe = False
        afGetRequireExpandRecipe = True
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

Function afInsertTargetOfExpandRecipe()
'************************************************************************
'*  関数名      : Function afInsertTargetOfExpandRecipe
'*  機能概要    : レシピ展開対象登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTargetOfExpandRecipe = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[メニューCD]"
    xSql = xSql & ",[メニュー区分]"
    xSql = xSql & ",[事前登録フラグ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産実績].[作成日時]"
    xSql = xSql & ",[WC_日別生産実績].[企業CD]"
    xSql = xSql & ",0 AS [業態CD]"
    xSql = xSql & ",[WC_日別生産実績].[店舗CD]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & ",0 AS [メニュー区分]"
    xSql = xSql & ",1 AS [事前登録フラグ]"
    xSql = xSql & " FROM [WC_日別生産実績]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [WC_日別生産実績].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, [WC_日別生産実績].[業態CD])"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [WC_日別生産実績].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTargetOfExpandRecipe(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertTargetOfExpandRecipe = True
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

Function afExpandRecipe_Menu()
'************************************************************************
'*  関数名      : Function afExpandRecipe_Menu
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xObjRecipe
    Dim xResult
    
    afExpandRecipe_Menu = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuLoad_meisai.asp)", "【CreateObjectエラー】" & err.Description)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    
    xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngLogonKigyoCd, "", aplngTenpoCd, "")
    If err <> 0 Or xResult <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuLoad_meisai.asp)", "【レシピ展開エラー】" & err.Description)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0
    
    afExpandRecipe_Menu = True
    
End Function

Function afUpdateWork_KijiShokuzai()
'************************************************************************
'*  関数名      : Function afUpdateWork_KijiShokuzai
'*  機能概要    : レシピ情報を元に生地食材を登録する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_KijiShokuzai = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産実績] SET"
    xSql = xSql & " [生地食材CD] = TMP.[企業食材CD]"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産実績].[作成日時]"
    xSql = xSql & ",[WC_日別生産実績].[サーバー名]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産実績].[作成日時]"
    xSql = xSql & ",[WC_日別生産実績].[サーバー名]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & ") AS ランク"
    xSql = xSql & " FROM [WC_日別生産実績]"
    xSql = xSql & " LEFT JOIN [TMP_レシピ展開_メニュー]"
    xSql = xSql & " ON [TMP_レシピ展開_メニュー].[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[業態CD] = [WC_日別生産実績].[業態CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [WC_日別生産実績].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[開始日] <= [WC_日別生産実績].[年月日]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[終了日] > [WC_日別生産実績].[年月日]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[階層番号] = 1"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[半製品区分] = 0"
    xSql = xSql & " LEFT JOIN [M_企業食材]"
    xSql = xSql & " ON [M_企業食材].[企業CD] = [TMP_レシピ展開_メニュー].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [MNT_生産管理ｺﾝﾄﾛｰﾙ]"
    xSql = xSql & " WHERE [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND ',' + [MNT_生産管理ｺﾝﾄﾛｰﾙ].[生地用大分類CD] + ',' like '%,' + Convert(Varchar, [M_企業食材].[大分類CD]) + ',%'"
    xSql = xSql & ")"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_日別生産実績].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_日別生産実績].[サーバー名]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND TMP.ランク = 1"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_KijiShokuzai(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_KijiShokuzai = True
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

Function afUpdateWork_MenuBunruiCd(ByVal vUseTenpoMenu)
'************************************************************************
'*  関数名      : Function afUpdateWork_MenuBunruiCd
'*  機能概要    : ﾒﾆｭｰ分類CDを登録する
'*  引数        : ByVal vUseTenpoMenu  : 店舗メニュー使用有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_MenuBunruiCd = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産実績] SET"
    xSql = xSql & " [ﾒﾆｭｰ分類CD] = TMP.[ﾒﾆｭｰ分類CD]"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産実績].[作成日時]"
    xSql = xSql & ",[WC_日別生産実績].[サーバー名]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD]"
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産実績].[作成日時]"
    xSql = xSql & ",[WC_日別生産実績].[サーバー名]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_ﾒﾆｭｰ分類選択].[Key区分] ASC" '※店舗や業態の設定が優先
    xSql = xSql & ",[M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD] ASC"
    xSql = xSql & ") AS ランク"
    xSql = xSql & " FROM [WC_日別生産実績]"
    xSql = xSql & " INNER JOIN [M_ﾒﾆｭｰ分類選択]"
    xSql = xSql & " ON [M_ﾒﾆｭｰ分類選択].[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分] = 1"
    xSql = xSql & " AND (([M_ﾒﾆｭｰ分類選択].[Key区分] = 2 AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = [WC_日別生産実績].[業態CD])"
    If vUseTenpoMenu Then
        xSql = xSql & " OR ([M_ﾒﾆｭｰ分類選択].[Key区分] = 1 AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = [WC_日別生産実績].[店舗CD])"
    Else
        xSql = xSql & " OR ([M_ﾒﾆｭｰ分類選択].[Key区分] = 0 AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = [WC_日別生産実績].[業態CD])"
    End If
    xSql = xSql & ")"
    xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_日別生産実績].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_日別生産実績].[サーバー名]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND TMP.ランク = 1"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_MenuBunruiCd(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_MenuBunruiCd = True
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
'*  機能概要    : 行番号を設定する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産実績] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産実績].[作成日時]"
    xSql = xSql & ",[WC_日別生産実績].[サーバー名]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " [WC_日別生産実績].[生地食材CD]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰ分類CD]"
    xSql = xSql & ",[WC_日別生産実績].[ﾒﾆｭｰCD]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WC_日別生産実績]"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_日別生産実績].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_日別生産実績].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_日別生産実績].[サーバー名]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [WC_日別生産実績].[ﾒﾆｭｰCD]"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)")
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
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(画面表示用時間帯を取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " [時間帯1使用有無]"
    xSql = xSql & ",[時間帯2使用有無]"
    xSql = xSql & ",[時間帯3使用有無]"
    xSql = xSql & ",[時間帯4使用有無]"
    xSql = xSql & ",[時間帯5使用有無]"
    xSql = xSql & ",[時間帯6使用有無]"
    xSql = xSql & ",[時間帯7使用有無]"
    xSql = xSql & ",[時間帯8使用有無]"
    xSql = xSql & ",[時間帯9使用有無]"
    xSql = xSql & ",[時間帯1名称]"
    xSql = xSql & ",[時間帯2名称]"
    xSql = xSql & ",[時間帯3名称]"
    xSql = xSql & ",[時間帯4名称]"
    xSql = xSql & ",[時間帯5名称]"
    xSql = xSql & ",[時間帯6名称]"
    xSql = xSql & ",[時間帯7名称]"
    xSql = xSql & ",[時間帯8名称]"
    xSql = xSql & ",[時間帯9名称]"
    xSql = xSql & " FROM [M_生産時間帯] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WC_日別生産実績] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_日別生産実績].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産実績].[サーバー名] = ?"
    xSql = xSql & " AND [M_生産時間帯].[企業CD] = [WC_日別生産実績].[企業CD]"
    xSql = xSql & " AND [M_生産時間帯].[業態CD] IN (0, [WC_日別生産実績].[業態CD])"
    xSql = xSql & " AND [M_生産時間帯].[店舗CD] IN (0, [WC_日別生産実績].[店舗CD])"
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_生産時間帯].[店舗CD] DESC"
    xSql = xSql & ",[M_生産時間帯].[業態CD] DESC"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set apJikantaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apJikantaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_NONE")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apJikantaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    If apstrSourceId <> "" Then
        'データ件数を取得
        If Not afGetWorkDataCount() Then
            Set xParameterList = Nothing
            Exit Function
        End If
    End If
    If aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    'SQL文(画面表示用データを取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [店舗CD]"           '0
    xSql = xSql & ",[店舗名称]"         '1
    xSql = xSql & ",[年月日]"           '2
    xSql = xSql & ",[ﾒﾆｭｰCD]"           '3
    xSql = xSql & ",[ﾒﾆｭｰ名称]"         '4
    xSql = xSql & ",[管理区分]"         '5
    xSql = xSql & ",NULLIF([持込み数],0)"       '6
    xSql = xSql & ",NULLIF([店内生産数],0)"     '7
    xSql = xSql & ",NULLIF([時間帯1生産数],0)"  '8
    xSql = xSql & ",NULLIF([時間帯2生産数],0)"  '9
    xSql = xSql & ",NULLIF([時間帯3生産数],0)"  '10
    xSql = xSql & ",NULLIF([時間帯4生産数],0)"  '11
    xSql = xSql & ",NULLIF([時間帯5生産数],0)"  '12
    xSql = xSql & ",NULLIF([時間帯6生産数],0)"  '13
    xSql = xSql & ",NULLIF([時間帯7生産数],0)"  '14
    xSql = xSql & ",NULLIF([時間帯8生産数],0)"  '15
    xSql = xSql & ",NULLIF([時間帯9生産数],0)"  '16
    xSql = xSql & ",NULLIF([持出し数],0)"       '17
    xSql = xSql & ",NULLIF([合計数量],0)"       '18
    xSql = xSql & ",[売価]"             '19
    xSql = xSql & ",[生産原価]"         '20
    xSql = xSql & ",[持込み原価]"       '21
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [WC_日別生産実績].[年月日])"
    xSql = xSql & " THEN 'colorHoliday'"
    xSql = xSql & " ELSE 'colorWeekday' + CONVERT(varchar, DATEPART(weekday, [WC_日別生産実績].[年月日]))"
    xSql = xSql & " END AS COLOR"       '22
    xSql = xSql & " FROM [WC_日別生産実績] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddInteger(xlngRecordFrom)          '行番号, int
    Call xParameterList.AddInteger(xlngRecordTo)            '行番号, int
    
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
    xParameterList.Clear()
    
    If apstrSourceId = "" Then
        'SQL文(値引金額を取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [売価金額] * -1 AS 値引金額"
        xSql = xSql & " FROM [C_日別生産実績F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [年月日] = ?"
        xSql = xSql & " AND [ﾒﾆｭｰCD] = '0'"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
        Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
        
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            aplngNebikiKingaku = cfTryCLng(xDBResult.FirstData, 0)
        Case SQL_DATA_NONE
            aplngNebikiKingaku = 0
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
    End If
    
    'SQL文(画面表示用データ（合計）を取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " SUM(ISNULL([持込み数],0)) AS 持込み数"              '0
    xSql = xSql & ",SUM(ISNULL([店内生産数],0)) AS 店内生産数"          '1
    xSql = xSql & ",SUM(ISNULL([時間帯1生産数],0)) AS 時間帯1生産数"    '2
    xSql = xSql & ",SUM(ISNULL([時間帯2生産数],0)) AS 時間帯2生産数"    '3
    xSql = xSql & ",SUM(ISNULL([時間帯3生産数],0)) AS 時間帯3生産数"    '4
    xSql = xSql & ",SUM(ISNULL([時間帯4生産数],0)) AS 時間帯4生産数"    '5
    xSql = xSql & ",SUM(ISNULL([時間帯5生産数],0)) AS 時間帯5生産数"    '6
    xSql = xSql & ",SUM(ISNULL([時間帯6生産数],0)) AS 時間帯6生産数"    '7
    xSql = xSql & ",SUM(ISNULL([時間帯7生産数],0)) AS 時間帯7生産数"    '8
    xSql = xSql & ",SUM(ISNULL([時間帯8生産数],0)) AS 時間帯8生産数"    '9
    xSql = xSql & ",SUM(ISNULL([時間帯9生産数],0)) AS 時間帯9生産数"    '10
    xSql = xSql & ",SUM(ISNULL([持出し数],0)) AS 持出し数"              '11
    xSql = xSql & ",SUM(ISNULL([合計数量],0)) AS 合計数量"              '12
    xSql = xSql & " FROM [WC_日別生産実績] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set apTotalDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apTotalDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apTotalDBResult.IsSystemRetryPossible() Then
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

Function afGetWorkDataCount()
'************************************************************************
'*  関数名      : Function afGetWorkDataCount
'*  機能概要    : データ件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataCount = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*)"
    xSql = xSql & " FROM [WC_日別生産実績] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataCount(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = cfTryCLng(xDBResult.FirstData, 0)
        afGetWorkDataCount = True
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataCount(kensakuLoad_menu_meisai.asp)", "DATA_NONE")
        aplngResultCode = G_CON_RESULT_CODE_NG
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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
Dim xShowDeleteButton
    If apstrSourceId = "" Then
        '検索ボタン押下時
        xShowDeleteButton = (aplngJissekiCount > 0) Or (aplngNebikiKingaku > 0)
%>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<input type="hidden" id="hidShowDeleteButton"   value="<% cwStr(cfIIf(xShowDeleteButton, "true", "")) %>" />
<input type="hidden" id="hidTenpo"              value="<% cwStr(aplngTenpo) %>" />
<input type="hidden" id="hidTenpoCd"            value="<% cwStr(aplngTenpoCd) %>" />
<input type="hidden" id="hidTargetDate"         value="<% cwStr(apdateTargetDate) %>" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="blnShowKeikakuWarn"    value="<% cwStr(cfIIf(apblnShowKeikakuWarn, 1, 0)) %>" />
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*          　  : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) 追加分 by 村山
'************************************************************************
    Const DIFF_JIKANTAI_USE         = -1
    Const DIFF_TOTAL_SEISAN_AMOUNT  = 1
    Const IDX_TOTAL_TOTAL_AMOUNT    = 12
    Const MAX_JIKANTAI = 9
    Dim xTenpoCode          '店舗CD
    Dim xTenpoName          '店舗名称
    Dim xNengappi           '年月日
    Dim xNengappiColor      '年月日の曜日色用のclass
    Dim xTotal_TotalAmount  '総合計数
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xTimeRangeCount
    Dim xMeisaiMainWidth
    Dim xShowWarning
    Dim xIdx
    Dim xIdxTimeRange
    
    xTenpoCode = apMeisaiDBResult.RecordTbl(0, 0)
    xTenpoName = apMeisaiDBResult.RecordTbl(1, 0)
    xNengappi  = apMeisaiDBResult.RecordTbl(2, 0)
    xNengappiColor = apMeisaiDBResult.RecordTbl(22, 0)
    xTotal_TotalAmount = cfTryCLng(apTotalDBResult.RecordTbl(IDX_TOTAL_TOTAL_AMOUNT, 0), 0)
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
    
    xTimeRangeCount = 0
    xShowWarning = False
    For xIdxTimeRange = 1 To MAX_JIKANTAI
        If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
            xTimeRangeCount = xTimeRangeCount + 1
        Else
            '使用しない時間帯に０より大きい実績がある場合、警告メッセージ表示フラグを立てる
            If cfTryCLng(apTotalDBResult.RecordTbl(xIdxTimeRange + DIFF_TOTAL_SEISAN_AMOUNT, 0), 0) > 0 Then
                xShowWarning = True
            End If
        End If
    Next
    xMeisaiMainWidth = (xTimeRangeCount * 71) + 475
%>
<div id="divMeisai_Head" style="padding: 5px;">
    <%'値引金額用のブロック'%>
    <table width="420px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="60px">
            店舗名
        </td>
        <td class="cell_field">
            (<% cwStr(xTenpoCode) %>) <% cwStr(xTenpoName) %>
        </td>
        <td class="cell_header" width="60px">
            総合計数
        </td>
        <td class="cell_field cell_right" width="100px">
            <span id="idGoukei_TotalAmount"><% cwStr(cfFormatCommaNumber(xTotal_TotalAmount, 0)) %></span>
            個
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="60px">
            年月日
        </td>
        <td class="cell_field">
            <% cwStr(cfFormatDateNengappi(xNengappi)) %>（<span class="<% cwStr(xNengappiColor) %>"><% cwStr(WeekDayName(Weekday(xNengappi), True)) %></span>）
        </td>
        <td class="cell_header" width="60px">
            値引金額
        </td>
        <td class="cell_field cell_right" width="100px">
            <input type="text" id="lngNebikiKingaku" class="txtNum8" maxlength="8"
             value="<% cwStr(cfIIf(aplngNebikiKingaku = 0, "", aplngNebikiKingaku)) %>" />
            円
        </td>
    </tr>
    </table>
    <%'ページ制御ボタン群'%>
    <table id="tblPageButtons" style="margin-top: 5px;">
    <tr>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td class="cell_right">
            <style type="text/css"> p { white-space:nowrap;} </style><p>
            <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
            <% If apMeisaiDBResult.RecordCnt > 0 Then %>
            <%  For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
            <%  Next %>
            <% Else %>
                <option value="0" selected>0</option>
            <% End If %>
            </select>
            /<% cwStr(xMaxPage) %>ページ </p>
        </td>
        <td width="60px" class="cell_left">
            <style type="text/css"> p { white-space:nowrap;} </style><p>
            （<% cwStr(aplngDataCount) %>件）
                </p>
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td width="140px" class="cell_right" style="padding-right: 10px">
            <style type="text/css"> p { white-space:nowrap;} </style><p>
            表示件数
            <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件 </p>
        </td>
        <% If apblnShowKeikakuWarn Then %>
        <td width="560px" height="45px" class="cell_left" style="padding-left: 10px">
            <div class="forMessage" style="margin-top: 5px;">
                ※計画値を初期表示しています。表示データは更新ボタンを押下するまで反映されません。<br>
                （必要に応じて、数量の修正を行ってください）
            </div>
        </td>
        <% End If %>
    </tr>
    </table>
</div>
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<div id="divMeisai_TableHeader">
    <%
    '明細表のヘッダ行（位置固定）
    Call asCreateHtml_MeisaiSearch_TableHeader()
    %>
</div>
<%  End If %>
<div id="divMeisai_Main" class="clearfix" style="width:<% cwStr(xMeisaiMainWidth) %>px">
    <table id="tblMeisai_Meisai" class="tbl_radius tbl_shadow tbl_border left" style="width:auto;">
    <%
    If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then
        '明細表のヘッダ行（位置固定）
        Call asCreateHtml_MeisaiSearch_TableHeader()
    End If
    '明細表の明細行（スクロール）
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
    %>
    </table>
</div>
<%
    If xShowWarning Then
%>
<div class="forMessage" style="margin-top: 5px;">
    ※現在、使用設定されていない時間帯に入力データが存在します。
</div>
<%
    End If
%>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<textarea id="idJsonArea_Meisai" class="nodisp">
<%  Call asCreateJSON_MeisaiSearch() %>
</textarea>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Const DIFF_JIKANTAI_USE             = -1
    Const DIFF_JIKANTAI_NAME            = 8
    Const MAX_JIKANTAI = 9
    Dim xIdxTimeRange
    
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
%>
    <table id="tblMeisai_Header" class="tbl_radius tbl_shadow tbl_border left" style="width:100%;">
<%  End If %>
    <tr>
        <td class="cell_header cell_center menuMeisai_MenuName">
            メニュー名
        </td>
        <td class="cell_header cell_center menuMeisai_TotalAmount">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TC_TotalAmount')">
                合計数
            </span>
        </td>
        <td class="cell_header cell_center menuMeisai_MochikomiAmount">
            持込み
        </td>
        <td class="cell_header cell_center menuMeisai_SeisanTotalAmount">
            店内生産
        </td>
        <%
        For xIdxTimeRange = 1 To MAX_JIKANTAI
            If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
        %>
        <td class="cell_header cell_center menuMeisai_SeisanAmount" style="font-size:8.5pt;">
            <% cwStr(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_NAME, 0)) %>
        </td>
        <%
            End If
        Next
        %>
        <td class="cell_header cell_center menuMeisai_MochidashiAmount">
            持出し
        </td>
    </tr>
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    </table>
<%
    End If
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加・レイアウトの一部修正） by 吉村
'*              : Rev 16.7.11  追加対応（生産管理対象外でも計画入力有りのメニューは入力可とする） by 吉村
'************************************************************************
    Const DIFF_JIKANTAI_USE         = -1
    Const IDX_MENU_CODE             = 3
    Const IDX_MENU_NAME             = 4
    Const IDX_KANRI_KUBUN           = 5
    Const IDX_MOCHIKOMI_AMOUNT      = 6
    Const IDX_SEISAN_TOTAL_AMOUNT   = 7
    Const IDX_MOCHIDASHI_AMOUNT     = 17
    Const IDX_TOTAL_AMOUNT          = 18
    Const DIFF_SEISAN_AMOUNT        = 7
    Const MAX_JIKANTAI = 9
    Dim xCellFieldClass
    Dim xKanriKubun
    Dim xIdxTimeRange
    xCellFieldClass = cfIIf(vIdx Mod 2 = 0, "cell_field", "cell_field_odd")
    xKanriKubun = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_KANRI_KUBUN, vIdx), 0)
%>
    <tr>
        <td class="<% cwStr(xCellFieldClass) %> cell_left menuMeisai_MenuName">
            <input type="hidden" id="hidMenuMeisai_MenuCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>" />
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_TotalAmount">
            <span id="idTotalAmount_<% cwStr(vIdx) %>"><% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_TOTAL_AMOUNT, vIdx), 0)) %></span>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_MochikomiAmount">
            <%
            If xKanriKubun = P_CON_KANRI_KUBUN_MOCHIKOMI_ONLY Or _
               xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIKOMI Or _
               xKanriKubun = P_CON_KANRI_KUBUN_CHANGE_TO_UNMANAGED Then
            %>
            <input type="text" id="txtMochikomiAmount_<% cwStr(vIdx) %>" class="txtNum4 txt_100per txtMochikomiAmount txtAmount_<% cwStr(vIdx) %>" maxlength="4"
             value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, vIdx)) %>"
             onblur="asOnChangeMochikomiAmount(<% cwStr(vIdx) %>)"
             />
            <%
            Else
                cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, vIdx), 0))
            End If
            %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_SeisanTotalAmount">
            <span id="idSeisanTotalAmount_<% cwStr(vIdx) %>"><% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SEISAN_TOTAL_AMOUNT, vIdx), 0)) %></span>
        </td>
        <%
        For xIdxTimeRange = 1 To MAX_JIKANTAI
            If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
        %>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_SeisanAmount">
            <%
            If xKanriKubun = P_CON_KANRI_KUBUN_TENPO_ONLY Or _
               xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIKOMI Or _
               xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIDASHI Or _
               xKanriKubun = P_CON_KANRI_KUBUN_CHANGE_TO_UNMANAGED Then
            %>
            <input type="text" id="txtSeisanAmount<% cwStr(xIdxTimeRange) %>_<% cwStr(vIdx) %>" class="txtNum4 txt_100per txtSeisanAmount<% cwStr(xIdxTimeRange) %> txtAmount_<% cwStr(vIdx) %>" maxlength="4"
             value="<% cwStr(apMeisaiDBResult.RecordTbl(xIdxTimeRange + DIFF_SEISAN_AMOUNT, vIdx)) %>"
             onfocus="asOnFocusAmountText(<% cwStr(vIdx) %>)" onblur="asOnChangeSeisanAmount(<% cwStr(xIdxTimeRange) %>, <% cwStr(vIdx) %>)"
             />
            <%
            Else
                cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(xIdxTimeRange + DIFF_SEISAN_AMOUNT, vIdx), 0))
            End If
            %>
        </td>
        <%
            End If
        Next
        %>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_MochidashiAmount">
            <%
            If xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIDASHI Or _
               xKanriKubun = P_CON_KANRI_KUBUN_CHANGE_TO_UNMANAGED Then
            %>
            <input type="text" id="txtMochidashiAmount_<% cwStr(vIdx) %>" class="txtNum4 txt_100per txtMochidashiAmount txtAmount_<% cwStr(vIdx) %>" maxlength="4"
             value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, vIdx)) %>"
             onfocus="asOnFocusAmountText(<% cwStr(vIdx) %>)" onblur="asOnChangeMochidashiAmount(<% cwStr(vIdx) %>)"
             />
            <%
            Else
                cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, vIdx), 0))
            End If
            %>
        </td>
    </tr>
<%
End Sub


Sub asCreateJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiSearch()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Const IDX_TOTAL_TOTAL_AMOUNT    = 12
    Const IDX_MOCHIKOMI_AMOUNT      = 6
    Const IDX_SEISAN_TOTAL_AMOUNT   = 7
    Const IDX_MOCHIDASHI_AMOUNT     = 17
    Const IDX_TOTAL_AMOUNT          = 18
    Const DIFF_SEISAN_AMOUNT        = 7
    Dim xTotalHidden
    Dim xIdx
    xTotalHidden       = cfTryCLng(apTotalDBResult.RecordTbl(IDX_TOTAL_TOTAL_AMOUNT, 0), 0)
    Response.Write "{" & afWrapStr("lngRecordCount")        & ":" & afWrapVal(apMeisaiDBResult.RecordCnt)
    Response.Write "," & afWrapStr("arrRecords")            & ":"
    Response.Write "["
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        If xIdx > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("MochikomiAmount")   & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount1")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 1, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount2")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 2, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount3")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 3, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount4")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 4, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount5")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 5, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount6")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 6, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount7")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 7, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount8")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 8, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount9")     & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 9, xIdx), 0))
        Response.Write "," & afWrapStr("MochidashiAmount")  & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanTotalAmount") & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_SEISAN_TOTAL_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("TotalAmount")       & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_TOTAL_AMOUNT, xIdx), 0))
        Response.Write "}"
        xTotalHidden       = xTotalHidden       - cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_TOTAL_AMOUNT, xIdx), 0)
    Next
    Response.Write "]"
    Response.Write "," & afWrapStr("TotalHidden")           & ":" & afWrapVal(xTotalHidden)
    Response.Write "," & afWrapStr("Goukei_TotalAmount")    & ":" & afWrapVal(cfTryCLng(apTotalDBResult.RecordTbl(IDX_TOTAL_TOTAL_AMOUNT, 0), 0))
    Response.Write "}"
End Sub

Function afWrapStr(ByVal vStr)
    afWrapStr = """" & vStr & """"
End Function
Function afWrapVal(ByVal vStr)
    afWrapVal = vStr
End Function


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
