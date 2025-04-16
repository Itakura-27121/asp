<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf010/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_menu_meisai.asp
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.4.1   フェーズ２・累計計算の修正 by 吉村
'*              : Rev 16.5.24  追加対応（レイアウトの一部修正） by 吉村
'*              : Rev 22.1.17  No.268 生産計画発注リスト出力条件の追加 by 鈴木
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 25.4.16  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366）by 川﨑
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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate     = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngTenpoCd            = apRequestDataMap.GetLng("lngTenpoCd", 0)
    apdateTargetDate        = apRequestDataMap.GetStr("dateTargetDate")
    apblnEditable           = apRequestDataMap.GetBoolNullToDefault("blnEditable", apdateTargetDate >= cfFormatDateYMD(Now))
    aplngDisplayCount       = apRequestDataMap.GetLng("hidDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrMenuWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strMenuWorkCreateDate", cfSetDatetime())
    aplngCurrentPage        = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId           = apRequestDataMap.GetStr("strSourceId")
    apstrReferDate          = apRequestDataMap.GetStrNullToDefault("strReferDate", cfFormatDateYMD(DateAdd("d", -7, apdateTargetDate)))
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Select Case apstrSourceId
    Case ""
        Call csCollectOperationLog("年月日指定")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngTenpoCd＝【" & aplngTenpoCd & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateTargetDate＝【" & apdateTargetDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrMenuWorkCreateDate＝【" & apstrMenuWorkCreateDate & "】")
    Case "ReflectPlannedValue"
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "計画値を反映：apstrReferDate＝【" & apstrReferDate & "】")
    Case "ReflectActualValue"
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "実績値を反映：apstrReferDate＝【" & apstrReferDate & "】")
    End Select
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（開始）
            Call cfSrchWriteLog_Param(apstrMenuWorkCreateDate)
        End If
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（終了）
            Call cfSrchWriteEndLog_Param(apstrMenuWorkCreateDate)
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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or _
       aplngResultCode = P_CON_RESULT_CODE_REFER_DATA_NONE Then
        Call asCreateHtml_MenuMeisaiSearch()
    Else
        Call asCreateHtml_MenuMeisaiSearch_Error()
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
        If Not afDeleteWork_MenuMeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MenuMeisaiSearch() Then
            Exit Sub
        End If
    Case "ReflectPlannedValue"
        '--------------------------------------------------------
        ' 計画値をワークテーブルに反映
        '--------------------------------------------------------
        If Not afReflectPlannedValue() Then
            Exit Sub
        End If
    Case "ReflectActualValue"
        '--------------------------------------------------------
        ' 実績値をワークテーブルに反映
        '--------------------------------------------------------
        If Not afReflectActualValue() Then
            Exit Sub
        End If
    End Select
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetMenuWorkDataList() Then
        Exit Sub
    End If
    
End Sub


Function afDeleteWork_MenuMeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MenuMeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MenuMeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WC_日別生産計画] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MenuMeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MenuMeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MenuMeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function
    
Function afInsertWork_MenuMeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MenuMeisaiSearch()
'*  機能概要    : ワークテーブルに登録
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xUseTenpoMenu
    Dim xRequireExpandRecipe
    
    afInsertWork_MenuMeisaiSearch = False
    
    '店舗メニュー使用判定
    If Not afGetUseTenpoMenu(xUseTenpoMenu) Then
        Exit Function
    End If
    
    '生産管理対象のメニューをワークに登録する
    If Not afInsertWork_SeisanKanri(xUseTenpoMenu) Then
        Exit Function
    End If
    
    '生産管理対象外だが計画入力済みであるメニューをワークに登録する
    If Not afInsertWork_WithoutSeisanKanri(xUseTenpoMenu) Then
        Exit Function
    End If
    
    'この段階でメニュー数が確定しているので、件数を取得する
    If Not afGetMenuWorkDataCount() Then
        Exit Function
    End If
    If aplngMenuDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Call asGetNoMenuInfo()
        Exit Function
    End If
    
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
    
    afInsertWork_MenuMeisaiSearch = True
    
End Function

Function afGetUseTenpoMenu(ByRef rUseTenpoMenu)
'************************************************************************
'*  関数名      : Function afGetUseTenpoMenu
'*  機能概要    : 店舗メニュー使用有無を取得
'*  引数        : ByRef rUseTenpoMenu  : 店舗メニュー使用有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetUseTenpoMenu = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetUseTenpoMenu(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rUseTenpoMenu = True
        afGetUseTenpoMenu = True
    Case SQL_DATA_NONE
        rUseTenpoMenu = False
        afGetUseTenpoMenu = True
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
'*  引数        : ByVal vUseTenpoMenu  : 店舗メニュー使用有無(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_SeisanKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_日別生産計画] "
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
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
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
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[WC_生産計画入力対象].[企業CD]"
    xSql = xSql & ",[WC_生産計画入力対象].[店舗CD]"
    xSql = xSql & ",[WC_生産計画入力対象].[店舗名称]"
    xSql = xSql & ",[WC_生産計画入力対象].[業態CD]"
    xSql = xSql & ",[WC_生産計画入力対象].[年月日]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & ",CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ名称] ELSE メニューマスタ.[ﾒﾆｭｰ名称] END AS ﾒﾆｭｰ名称"
    xSql = xSql & ",CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ部門CD] ELSE メニューマスタ.[ﾒﾆｭｰ部門CD] END AS ﾒﾆｭｰ部門CD"
    xSql = xSql & ",メニュー部門マスタ.[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[管理区分]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[持込み食材CD]"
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
    xSql = xSql & ",[C_日別生産計画F].[時間帯1鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯2鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯3鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯4鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯5鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯6鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯7鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯8鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯9鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[持出し数]"
    xSql = xSql & ",ISNULL([C_日別生産計画F].[売価], CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新売価] ELSE メニューマスタ.[売価] END) AS 売価"
    xSql = xSql & ",ISNULL([C_日別生産計画F].[生産原価], CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新原価] ELSE メニューマスタ.[原価] END) AS 生産原価"
    xSql = xSql & ",[C_日別生産計画F].[持込み原価]"
    xSql = xSql & " FROM [WC_生産計画入力対象] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " ON [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [WC_生産計画入力対象].[企業CD]"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = [WC_生産計画入力対象].[店舗CD]"
    If vUseTenpoMenu Then
        xSql = xSql & " INNER JOIN [M_店舗ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [WC_生産計画入力対象].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[店舗CD] = [WC_生産計画入力対象].[店舗CD]"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND メニューマスタ.[予約日] <= [WC_生産計画入力対象].[年月日]"
        xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ部門] AS メニュー部門マスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニュー部門マスタ.[企業CD] = メニューマスタ.[企業CD]"
        xSql = xSql & " AND メニュー部門マスタ.[店舗CD] = メニューマスタ.[店舗CD]"
        xSql = xSql & " AND メニュー部門マスタ.[ﾒﾆｭｰ部門CD] = CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ部門CD] ELSE メニューマスタ.[ﾒﾆｭｰ部門CD] END"
    Else
        xSql = xSql & " INNER JOIN [M_ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [WC_生産計画入力対象].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[業態CD] = [WC_生産計画入力対象].[業態CD]"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND メニューマスタ.[予約日] <= [WC_生産計画入力対象].[年月日]"
        xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ部門] AS メニュー部門マスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニュー部門マスタ.[企業CD] = メニューマスタ.[企業CD]"
        xSql = xSql & " AND メニュー部門マスタ.[業態CD] = メニューマスタ.[業態CD]"
        xSql = xSql & " AND メニュー部門マスタ.[ﾒﾆｭｰ部門CD] = CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ部門CD] ELSE メニューマスタ.[ﾒﾆｭｰ部門CD] END"
    End If
    xSql = xSql & " LEFT JOIN [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " ON [C_日別生産計画F].[企業CD] = [WC_生産計画入力対象].[企業CD]"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = [WC_生産計画入力対象].[店舗CD]"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] = [WC_生産計画入力対象].[年月日]"
    xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & " WHERE [WC_生産計画入力対象].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[作成日時] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[サーバー名] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[企業CD] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[店舗CD] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[年月日] = ?"
    xSql = xSql & " AND (メニューマスタ.[終了日] >= [WC_生産計画入力対象].[年月日] OR [C_日別生産計画F].[ﾒﾆｭｰCD] IS NOT NULL)"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19) ※生産計画入力対象の作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_SeisanKanri(kensakuLoad_menu_meisai.asp)")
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

Function afInsertWork_WithoutSeisanKanri(ByVal vUseTenpoMenu)
'************************************************************************
'*  関数名      : Function afInsertWork_WithoutSeisanKanri
'*  機能概要    : 生産管理対象外だが計画入力済みであるメニューをワークに登録する
'*  引数        : ByVal vUseTenpoMenu  : 店舗メニュー使用有無(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_WithoutSeisanKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_日別生産計画] "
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
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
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
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[WC_生産計画入力対象].[企業CD]"
    xSql = xSql & ",[WC_生産計画入力対象].[店舗CD]"
    xSql = xSql & ",[WC_生産計画入力対象].[店舗名称]"
    xSql = xSql & ",[WC_生産計画入力対象].[業態CD]"
    xSql = xSql & ",[WC_生産計画入力対象].[年月日]"
    xSql = xSql & ",[C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ISNULL(CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ名称] ELSE メニューマスタ.[ﾒﾆｭｰ名称] END, '') AS ﾒﾆｭｰ名称"
    xSql = xSql & ",ISNULL(CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ部門CD] ELSE メニューマスタ.[ﾒﾆｭｰ部門CD] END, 0) AS ﾒﾆｭｰ部門CD"
    xSql = xSql & ",ISNULL(メニュー部門マスタ.[ﾒﾆｭｰ部門名称], '') AS ﾒﾆｭｰ部門名称"
    xSql = xSql & ",0 AS [管理区分]"
    xSql = xSql & ",[C_日別生産計画F].[持込み食材CD]"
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
    xSql = xSql & ",[C_日別生産計画F].[時間帯1鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯2鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯3鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯4鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯5鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯6鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯7鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯8鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[時間帯9鉄板数]"
    xSql = xSql & ",[C_日別生産計画F].[持出し数]"
    xSql = xSql & ",[C_日別生産計画F].[売価]"
    xSql = xSql & ",[C_日別生産計画F].[生産原価]"
    xSql = xSql & ",[C_日別生産計画F].[持込み原価]"
    xSql = xSql & " FROM [WC_生産計画入力対象] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " ON [C_日別生産計画F].[企業CD] = [WC_生産計画入力対象].[企業CD]"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = [WC_生産計画入力対象].[店舗CD]"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] = [WC_生産計画入力対象].[年月日]"
    If vUseTenpoMenu Then
        xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [WC_生産計画入力対象].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[店舗CD] = [WC_生産計画入力対象].[店舗CD]"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
        xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ部門] AS メニュー部門マスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニュー部門マスタ.[企業CD] = メニューマスタ.[企業CD]"
        xSql = xSql & " AND メニュー部門マスタ.[店舗CD] = メニューマスタ.[店舗CD]"
        xSql = xSql & " AND メニュー部門マスタ.[ﾒﾆｭｰ部門CD] = CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ部門CD] ELSE メニューマスタ.[ﾒﾆｭｰ部門CD] END"
    Else
        xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ] AS メニューマスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニューマスタ.[企業CD] = [WC_生産計画入力対象].[企業CD]"
        xSql = xSql & " AND メニューマスタ.[業態CD] = [WC_生産計画入力対象].[業態CD]"
        xSql = xSql & " AND メニューマスタ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
        xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ部門] AS メニュー部門マスタ WITH(NOLOCK)"
        xSql = xSql & " ON メニュー部門マスタ.[企業CD] = メニューマスタ.[企業CD]"
        xSql = xSql & " AND メニュー部門マスタ.[業態CD] = メニューマスタ.[業態CD]"
        xSql = xSql & " AND メニュー部門マスタ.[ﾒﾆｭｰ部門CD] = CASE WHEN メニューマスタ.[新予約日] <= [WC_生産計画入力対象].[年月日] THEN メニューマスタ.[新ﾒﾆｭｰ部門CD] ELSE メニューマスタ.[ﾒﾆｭｰ部門CD] END"
    End If
    xSql = xSql & " WHERE [WC_生産計画入力対象].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[作成日時] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[サーバー名] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[企業CD] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[店舗CD] = ?"
    xSql = xSql & " AND [WC_生産計画入力対象].[年月日] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19) ※生産計画入力対象の作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_WithoutSeisanKanri(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_WithoutSeisanKanri = True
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xObjArgument
    Dim xDBResult
    
    afUpdateWork_MochikomiGenka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [持込み原価] = CASE WHEN 店舗使用食材.[半製品区分] = 1"
    xSql = xSql & " THEN "
    xSql = xSql & "(CASE WHEN [WC_日別生産計画].[年月日] >= 店舗使用食材.[新振替単価開始日]"
    xSql = xSql & " THEN "
    xSql = xSql & "(CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & " WHEN 0 THEN ROUND((CASE WHEN [WC_日別生産計画].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) * (100 + 店舗使用食材.[新振替単価]) / 100, 0)"
    xSql = xSql & " WHEN 1 THEN (CASE WHEN [WC_日別生産計画].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) + 店舗使用食材.[新振替単価]"
    xSql = xSql & " ELSE 店舗使用食材.[新振替単価]"
    xSql = xSql & " END"
    xSql = xSql & ")"
    xSql = xSql & " ELSE "
    xSql = xSql & "(CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & " WHEN 0 THEN ROUND((CASE WHEN [WC_日別生産計画].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) * (100 + 店舗使用食材.[振替単価]) / 100, 0)"
    xSql = xSql & " WHEN 1 THEN (CASE WHEN [WC_日別生産計画].[年月日] >= 店舗使用食材.[新半製品開始日] THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END) + 店舗使用食材.[振替単価]"
    xSql = xSql & " ELSE 店舗使用食材.[振替単価]"
    xSql = xSql & " END"
    xSql = xSql & ")"
    xSql = xSql & " END"
    xSql = xSql & ")"
    xSql = xSql & " ELSE 店舗使用食材.[店舗売価]"
    xSql = xSql & " END"
    xSql = xSql & " FROM [WC_日別生産計画]"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_BaikaItem = True
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " ON 店舗使用食材.[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND 店舗使用食材.[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND 店舗使用食材.[企業食材CD] = [WC_日別生産計画].[持込み食材CD]"
    xSql = xSql & " AND 店舗使用食材.[開始日] <= [WC_日別生産計画].[年月日]"
    xSql = xSql & " AND 店舗使用食材.[終了日] > [WC_日別生産計画].[年月日]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[持込み食材CD] <> ''"
    xSql = xSql & " AND ISNULL([WC_日別生産計画].[持込み原価],0) = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_MochikomiGenka(kensakuLoad_menu_meisai.asp)")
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetRequireExpandRecipe = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [WC_日別生産計画]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, [WC_日別生産計画].[業態CD])"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetRequireExpandRecipe(kensakuLoad_menu_meisai.asp)")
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
    xSql = xSql & " [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産計画].[作成日時]"
    xSql = xSql & ",[WC_日別生産計画].[企業CD]"
    xSql = xSql & ",0 AS [業態CD]"
    xSql = xSql & ",[WC_日別生産計画].[店舗CD]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & ",0 AS [メニュー区分]"
    xSql = xSql & ",1 AS [事前登録フラグ]"
    xSql = xSql & " FROM [WC_日別生産計画]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, [WC_日別生産計画].[業態CD])"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTargetOfExpandRecipe(kensakuLoad_menu_meisai.asp)")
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xObjRecipe
    Dim xResult
    
    afExpandRecipe_Menu = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuLoad_menu_meisai.asp)", "【CreateObjectエラー】")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    
    xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrMenuWorkCreateDate, aplngLogonKigyoCd, "", aplngTenpoCd, "")
    If err <> 0 Or xResult <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuLoad_menu_meisai.asp)", "【レシピ展開エラー】")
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
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [生地食材CD] = TMP.[企業食材CD]"
    xSql = xSql & ",[生地食材名称] = TMP.[企業食材名称]"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産計画].[作成日時]"
    xSql = xSql & ",[WC_日別生産計画].[サーバー名]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & ",[M_企業食材].[企業食材名称]"
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産計画].[作成日時]"
    xSql = xSql & ",[WC_日別生産計画].[サーバー名]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & ") AS ランク"
    xSql = xSql & " FROM [WC_日別生産計画]"
    xSql = xSql & " LEFT JOIN [TMP_レシピ展開_メニュー]"
    xSql = xSql & " ON [TMP_レシピ展開_メニュー].[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[業態CD] = [WC_日別生産計画].[業態CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[開始日] <= [WC_日別生産計画].[年月日]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[終了日] > [WC_日別生産計画].[年月日]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[階層番号] = 1"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[半製品区分] = 0"
    xSql = xSql & " LEFT JOIN [M_企業食材]"
    xSql = xSql & " ON [M_企業食材].[企業CD] = [TMP_レシピ展開_メニュー].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [MNT_生産管理ｺﾝﾄﾛｰﾙ]"
    xSql = xSql & " WHERE [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND ',' + [MNT_生産管理ｺﾝﾄﾛｰﾙ].[生地用大分類CD] + ',' like '%,' + Convert(Varchar, [M_企業食材].[大分類CD]) + ',%'"
    xSql = xSql & ")"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_日別生産計画].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_日別生産計画].[サーバー名]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND TMP.ランク = 1"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_KijiShokuzai(kensakuLoad_menu_meisai.asp)")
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
'*  引数        : ByVal vUseTenpoMenu  : 店舗メニュー使用有無(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_MenuBunruiCd = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [ﾒﾆｭｰ分類CD] = TMP.[ﾒﾆｭｰ分類CD]"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産計画].[作成日時]"
    xSql = xSql & ",[WC_日別生産計画].[サーバー名]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD]"
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産計画].[作成日時]"
    xSql = xSql & ",[WC_日別生産計画].[サーバー名]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_ﾒﾆｭｰ分類選択].[Key区分] ASC" '※店舗や業態の設定が優先
    xSql = xSql & ",[M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD] ASC"
    xSql = xSql & ") AS ランク"
    xSql = xSql & " FROM [WC_日別生産計画]"
    xSql = xSql & " INNER JOIN [M_ﾒﾆｭｰ分類選択]"
    xSql = xSql & " ON [M_ﾒﾆｭｰ分類選択].[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分] = 1"
    xSql = xSql & " AND (([M_ﾒﾆｭｰ分類選択].[Key区分] = 2 AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = [WC_日別生産計画].[業態CD])"
    If vUseTenpoMenu Then
        xSql = xSql & " OR ([M_ﾒﾆｭｰ分類選択].[Key区分] = 1 AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = [WC_日別生産計画].[店舗CD])"
    Else
        xSql = xSql & " OR ([M_ﾒﾆｭｰ分類選択].[Key区分] = 0 AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = [WC_日別生産計画].[業態CD])"
    End If
    xSql = xSql & ")"
    xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_日別生産計画].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_日別生産計画].[サーバー名]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & ",[WC_日別生産計画].[作成日時]"
    xSql = xSql & ",[WC_日別生産計画].[サーバー名]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " [WC_日別生産計画].[生地食材CD]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰ分類CD]"
    xSql = xSql & ",[WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WC_日別生産計画]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_日別生産計画].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_日別生産計画].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_日別生産計画].[サーバー名]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_menu_meisai.asp)")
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


Function afReflectPlannedValue()
'************************************************************************
'*  関数名      : Function afReflectPlannedValue
'*  機能概要    : 計画値をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afReflectPlannedValue = False
    
    Set xParameterList = New ParameterList
    'SQL文(データ存在チェック)
    xSql = ""
    xSql = xSql & "SELECT * FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND [WC_日別生産計画].[店舗CD] = [C_日別生産計画F].[店舗CD]"
    xSql = xSql & " AND [WC_日別生産計画].[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrReferDate, 10)          '年月日, varchar(10)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afReflectPlannedValue(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        '対象データなし
        afReflectPlannedValue = True
        aplngResultCode = P_CON_RESULT_CODE_REFER_DATA_NONE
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
    
    'SQL文(ワークのクリア)
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [持込み数] = 0"
    xSql = xSql & ",[時間帯1生産数] = 0"
    xSql = xSql & ",[時間帯2生産数] = 0"
    xSql = xSql & ",[時間帯3生産数] = 0"
    xSql = xSql & ",[時間帯4生産数] = 0"
    xSql = xSql & ",[時間帯5生産数] = 0"
    xSql = xSql & ",[時間帯6生産数] = 0"
    xSql = xSql & ",[時間帯7生産数] = 0"
    xSql = xSql & ",[時間帯8生産数] = 0"
    xSql = xSql & ",[時間帯9生産数] = 0"
    xSql = xSql & ",[時間帯1鉄板数] = 0"
    xSql = xSql & ",[時間帯2鉄板数] = 0"
    xSql = xSql & ",[時間帯3鉄板数] = 0"
    xSql = xSql & ",[時間帯4鉄板数] = 0"
    xSql = xSql & ",[時間帯5鉄板数] = 0"
    xSql = xSql & ",[時間帯6鉄板数] = 0"
    xSql = xSql & ",[時間帯7鉄板数] = 0"
    xSql = xSql & ",[時間帯8鉄板数] = 0"
    xSql = xSql & ",[時間帯9鉄板数] = 0"
    xSql = xSql & ",[持出し数] = 0"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afReflectPlannedValue(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afReflectPlannedValue = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    xParameterList.Clear()
    
    'SQL文(ワークの更新)
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [持込み数] = [C_日別生産計画F].[持込み数]"
    xSql = xSql & ",[時間帯1生産数] = [C_日別生産計画F].[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数] = [C_日別生産計画F].[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数] = [C_日別生産計画F].[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数] = [C_日別生産計画F].[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数] = [C_日別生産計画F].[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数] = [C_日別生産計画F].[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数] = [C_日別生産計画F].[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数] = [C_日別生産計画F].[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数] = [C_日別生産計画F].[時間帯9生産数]"
    xSql = xSql & ",[時間帯1鉄板数] = [C_日別生産計画F].[時間帯1鉄板数]"
    xSql = xSql & ",[時間帯2鉄板数] = [C_日別生産計画F].[時間帯2鉄板数]"
    xSql = xSql & ",[時間帯3鉄板数] = [C_日別生産計画F].[時間帯3鉄板数]"
    xSql = xSql & ",[時間帯4鉄板数] = [C_日別生産計画F].[時間帯4鉄板数]"
    xSql = xSql & ",[時間帯5鉄板数] = [C_日別生産計画F].[時間帯5鉄板数]"
    xSql = xSql & ",[時間帯6鉄板数] = [C_日別生産計画F].[時間帯6鉄板数]"
    xSql = xSql & ",[時間帯7鉄板数] = [C_日別生産計画F].[時間帯7鉄板数]"
    xSql = xSql & ",[時間帯8鉄板数] = [C_日別生産計画F].[時間帯8鉄板数]"
    xSql = xSql & ",[時間帯9鉄板数] = [C_日別生産計画F].[時間帯9鉄板数]"
    xSql = xSql & ",[持出し数] = [C_日別生産計画F].[持出し数]"
    xSql = xSql & " FROM [C_日別生産計画F]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrReferDate, 10)          '年月日, varchar(10)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afReflectPlannedValue(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afReflectPlannedValue = True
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

Function afReflectActualValue()
'************************************************************************
'*  関数名      : Function afReflectActualValue
'*  機能概要    : 実績値をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afReflectActualValue = False
    
    Set xParameterList = New ParameterList
    'SQL文(データ存在チェック)
    xSql = ""
    xSql = xSql & "SELECT * FROM [C_日別生産実績F] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[企業CD] = [C_日別生産実績F].[企業CD]"
    xSql = xSql & " AND [WC_日別生産計画].[店舗CD] = [C_日別生産実績F].[店舗CD]"
    xSql = xSql & " AND [WC_日別生産計画].[ﾒﾆｭｰCD] = [C_日別生産実績F].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    xSql = xSql & " AND [C_日別生産実績F].[年月日] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrReferDate, 10)          '年月日, varchar(10)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afReflectActualValue(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        '対象データなし
        afReflectActualValue = True
        aplngResultCode = P_CON_RESULT_CODE_REFER_DATA_NONE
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
    
    'SQL文(ワークのクリア)
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [持込み数] = 0"
    xSql = xSql & ",[時間帯1生産数] = 0"
    xSql = xSql & ",[時間帯2生産数] = 0"
    xSql = xSql & ",[時間帯3生産数] = 0"
    xSql = xSql & ",[時間帯4生産数] = 0"
    xSql = xSql & ",[時間帯5生産数] = 0"
    xSql = xSql & ",[時間帯6生産数] = 0"
    xSql = xSql & ",[時間帯7生産数] = 0"
    xSql = xSql & ",[時間帯8生産数] = 0"
    xSql = xSql & ",[時間帯9生産数] = 0"
    xSql = xSql & ",[持出し数] = 0"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afReflectActualValue(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afReflectActualValue = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    xParameterList.Clear()
    
    'SQL文(ワークの更新)
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    xSql = xSql & " [持込み数] = [C_日別生産実績F].[持込み数]"
    xSql = xSql & ",[時間帯1生産数] = [C_日別生産実績F].[時間帯1生産数]"
    xSql = xSql & ",[時間帯2生産数] = [C_日別生産実績F].[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数] = [C_日別生産実績F].[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数] = [C_日別生産実績F].[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数] = [C_日別生産実績F].[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数] = [C_日別生産実績F].[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数] = [C_日別生産実績F].[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数] = [C_日別生産実績F].[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数] = [C_日別生産実績F].[時間帯9生産数]"
    xSql = xSql & ",[持出し数] = [C_日別生産実績F].[持出し数]"
    xSql = xSql & " FROM [C_日別生産実績F]"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    xSql = xSql & " AND [C_日別生産実績F].[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND [C_日別生産実績F].[店舗CD] = [WC_日別生産計画].[店舗CD]"
    xSql = xSql & " AND [C_日別生産実績F].[ﾒﾆｭｰCD] = [WC_日別生産計画].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [C_日別生産実績F].[年月日] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrReferDate, 10)          '年月日, varchar(10)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afReflectActualValue(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afReflectActualValue = True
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




Function afGetMenuWorkDataList()
'************************************************************************
'*  関数名      : Function afGetMenuWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.4.1   フェーズ２・累計計算の修正 by 吉村
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRuikei
    Dim xIdx
    
    afGetMenuWorkDataList = False
    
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
    xSql = xSql & "(SELECT * FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_日別生産計画].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[作成日時] = ?"
    xSql = xSql & " AND [WC_日別生産計画].[サーバー名] = ?"
    xSql = xSql & " AND [M_生産時間帯].[企業CD] = [WC_日別生産計画].[企業CD]"
    xSql = xSql & " AND [M_生産時間帯].[業態CD] IN (0, [WC_日別生産計画].[業態CD])"
    xSql = xSql & " AND [M_生産時間帯].[店舗CD] IN (0, [WC_日別生産計画].[店舗CD])"
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_生産時間帯].[店舗CD] DESC"
    xSql = xSql & ",[M_生産時間帯].[業態CD] DESC"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set apJikantaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMenuWorkDataList(kensakuLoad_menu_meisai.asp)")
    Select Case apJikantaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetMenuWorkDataList(kensakuLoad_menu_meisai.asp)", "DATA_NONE")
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
        If Not afGetMenuWorkDataCount() Then
            Set xParameterList = Nothing
            Exit Function
        End If
    End If
    If aplngMenuDataCount = 0 Then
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
    xSql = xSql & ",NULLIF([時間帯1鉄板数],0)"  '17
    xSql = xSql & ",NULLIF([時間帯2鉄板数],0)"  '18
    xSql = xSql & ",NULLIF([時間帯3鉄板数],0)"  '19
    xSql = xSql & ",NULLIF([時間帯4鉄板数],0)"  '20
    xSql = xSql & ",NULLIF([時間帯5鉄板数],0)"  '21
    xSql = xSql & ",NULLIF([時間帯6鉄板数],0)"  '22
    xSql = xSql & ",NULLIF([時間帯7鉄板数],0)"  '23
    xSql = xSql & ",NULLIF([時間帯8鉄板数],0)"  '24
    xSql = xSql & ",NULLIF([時間帯9鉄板数],0)"  '25
    xSql = xSql & ",NULLIF([持出し数],0)"       '26
    xSql = xSql & ",NULLIF([合計数量],0)"       '27
    xSql = xSql & ",[生地食材名称]"     '28
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"     '29
    xSql = xSql & ",[売価]"             '30
    xSql = xSql & ",[生産原価]"         '31
    xSql = xSql & ",[持込み原価]"       '32
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [WC_日別生産計画].[年月日])"
    xSql = xSql & " THEN 'colorHoliday'"
    xSql = xSql & " ELSE 'colorWeekday' + CONVERT(varchar, DATEPART(weekday, [WC_日別生産計画].[年月日]))"
    xSql = xSql & " END AS COLOR"       '33
    xSql = xSql & " FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddInteger(xlngRecordFrom)              '行番号, int
    Call xParameterList.AddInteger(xlngRecordTo)                '行番号, int
    
    Set apMenuMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMenuWorkDataList(kensakuLoad_menu_meisai.asp)")
    Select Case apMenuMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apMenuMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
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
    xSql = xSql & ",SUM(ISNULL([時間帯1鉄板数],0)) AS 時間帯1鉄板数"    '11
    xSql = xSql & ",SUM(ISNULL([時間帯2鉄板数],0)) AS 時間帯2鉄板数"    '12
    xSql = xSql & ",SUM(ISNULL([時間帯3鉄板数],0)) AS 時間帯3鉄板数"    '13
    xSql = xSql & ",SUM(ISNULL([時間帯4鉄板数],0)) AS 時間帯4鉄板数"    '14
    xSql = xSql & ",SUM(ISNULL([時間帯5鉄板数],0)) AS 時間帯5鉄板数"    '15
    xSql = xSql & ",SUM(ISNULL([時間帯6鉄板数],0)) AS 時間帯6鉄板数"    '16
    xSql = xSql & ",SUM(ISNULL([時間帯7鉄板数],0)) AS 時間帯7鉄板数"    '17
    xSql = xSql & ",SUM(ISNULL([時間帯8鉄板数],0)) AS 時間帯8鉄板数"    '18
    xSql = xSql & ",SUM(ISNULL([時間帯9鉄板数],0)) AS 時間帯9鉄板数"    '19
    xSql = xSql & ",SUM(ISNULL([持出し数],0)) AS 持出し数"              '20
    xSql = xSql & ",SUM(ISNULL([合計数量],0)) AS 合計数量"              '21
    xSql = xSql & ",0 AS 時間帯1累計生産数" '22
    xSql = xSql & ",0 AS 時間帯2累計生産数" '23
    xSql = xSql & ",0 AS 時間帯3累計生産数" '24
    xSql = xSql & ",0 AS 時間帯4累計生産数" '25
    xSql = xSql & ",0 AS 時間帯5累計生産数" '26
    xSql = xSql & ",0 AS 時間帯6累計生産数" '27
    xSql = xSql & ",0 AS 時間帯7累計生産数" '28
    xSql = xSql & ",0 AS 時間帯8累計生産数" '29
    xSql = xSql & ",0 AS 時間帯9累計生産数" '30
    xSql = xSql & " FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set apMenuTotalDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMenuWorkDataList(kensakuLoad_menu_meisai.asp)")
    Select Case apMenuTotalDBResult.Code
    Case SQL_SUCCESS
        xRuikei = cfTryCLng(apMenuTotalDBResult.RecordTbl(0, 0), 0)
        For xIdx = 1 To 9
            xRuikei = xRuikei + cfTryCLng(apMenuTotalDBResult.RecordTbl(xIdx + 1, 0), 0)
            apMenuTotalDBResult.RecordTbl(xIdx + 21, 0) = xRuikei
        Next
    Case Else
        'SQL_NG
        If apMenuTotalDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetMenuWorkDataList = True
    
End Function

Sub asGetNoMenuInfo()
'************************************************************************
'*  関数名      : Function asGetNoMenuInfo
'*  機能概要    : メニュー無し時画面用の情報を取得
'*  引数        : 無し
'*  備考        : エラー画面用なので、異常時もエラーにしない
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [店舗CD]"           '0
    xSql = xSql & ",[店舗名称]"         '1
    xSql = xSql & ",[年月日]"           '2
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [WC_生産計画入力対象].[年月日])"
    xSql = xSql & " THEN 'colorHoliday'"
    xSql = xSql & " ELSE 'colorWeekday' + CONVERT(varchar, DATEPART(weekday, [WC_生産計画入力対象].[年月日]))"
    xSql = xSql & " END AS COLOR"       '3
    xSql = xSql & " FROM [WC_生産計画入力対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [年月日] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19) ※生産計画入力対象の作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTargetDate, 10)    '年月日, varchar(10)
    
    Set apMenuMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "asGetNoMenuInfo(kensakuLoad_menu_meisai.asp)")
    Select Case apMenuMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Dim xRecordTbl(3, 0)
        xRecordTbl(0, 0) = aplngTenpoCd
        xRecordTbl(1, 0) = ""
        xRecordTbl(2, 0) = apdateTargetDate
        xRecordTbl(3, 0) = "colorWeekday" & CStr(Weekday(apdateTargetDate))
        Set apMenuMeisaiDBResult = New DBResult
        Call apMenuMeisaiDBResult.SetValues(SQL_SUCCESS, 1, xRecordTbl, 1)
    End Select
    Set xParameterList = Nothing
    
End Sub

Function afGetMenuWorkDataCount()
'************************************************************************
'*  関数名      : Function afGetMenuWorkDataCount
'*  機能概要    : データ件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetMenuWorkDataCount = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*)"
    xSql = xSql & " FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetMenuWorkDataCount(kensakuLoad_menu_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngMenuDataCount = cfTryCLng(xDBResult.FirstData, 0)
        afGetMenuWorkDataCount = True
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetMenuWorkDataCount(kensakuLoad_menu_meisai.asp)", "DATA_NONE")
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


Sub asCreateHtml_MenuMeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisaiSearch()
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
Const IDX_TOTAL_MOCHIKOMI_AMOUNT    = 0
Const IDX_TOTAL_SEISAN_TOTAL_AMOUNT = 1
Const IDX_TOTAL_MOCHIDASHI_AMOUNT   = 20
Const IDX_TOTAL_TOTAL_AMOUNT        = 21
Dim xShowDeleteButton
    If apstrSourceId = "" Then
        '検索ボタン押下時
        xShowDeleteButton = cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIKOMI_AMOUNT, 0), 0) > 0 Or _
                            cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_SEISAN_TOTAL_AMOUNT, 0), 0) > 0 Or _
                            cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIDASHI_AMOUNT, 0), 0) > 0
%>
<div id="divMenuMeisai_Result">
<% Call asCreateHtml_MenuMeisaiSearch_Result() %>
</div>
<input type="hidden" id="hidShowDeleteButton"   value="<% cwStr(cfIIf(xShowDeleteButton, "true", "")) %>" />
<input type="hidden" id="hidTenpoCd"            value="<% cwStr(aplngTenpoCd) %>" />
<input type="hidden" id="hidTargetDate"         value="<% cwStr(apdateTargetDate) %>" />
<input type="hidden" id="hidEditable"           value="<% cwStr(cfIIf(apblnEditable, 1, 0)) %>" />
<input type="hidden" id="hidMenuWorkCreateDate" value="<% cwStr(apstrMenuWorkCreateDate) %>" />
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MenuMeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MenuMeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisaiSearch_Result()
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面HTMLを出力する(不可視の枠以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Const DIFF_JIKANTAI_USE         = -1
    Const DIFF_TOTAL_SEISAN_AMOUNT  = 1
    Const DIFF_TOTAL_TEPPAN_AMOUNT  = 10
    Const MAX_JIKANTAI = 9
    Dim xTenpoCode          '店舗CD
    Dim xTenpoName          '店舗名称
    Dim xNengappi           '年月日
    Dim xNengappiColor      '年月日の曜日色用のclass
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xTimeRangeCount
    Dim xMeisaiMainWidth
    Dim xShowWarning
    Dim xIdx
    Dim xIdxTimeRange
    
    xTenpoCode = apMenuMeisaiDBResult.RecordTbl(0, 0)
    xTenpoName = apMenuMeisaiDBResult.RecordTbl(1, 0)
    xNengappi = apMenuMeisaiDBResult.RecordTbl(2, 0)
    xNengappiColor = apMenuMeisaiDBResult.RecordTbl(33, 0)
    
    ' 総ページ数
    xMaxPage = (aplngMenuDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMenuMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
    
    xTimeRangeCount = 0
    xShowWarning = False
    For xIdxTimeRange = 1 To MAX_JIKANTAI
        If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
            xTimeRangeCount = xTimeRangeCount + 1
        Else
            '使用しない時間帯に０より大きい実績がある場合、警告メッセージ表示フラグを立てる
            If cfTryCLng(apMenuTotalDBResult.RecordTbl(xIdxTimeRange + DIFF_TOTAL_SEISAN_AMOUNT, 0), 0) > 0 Then
                xShowWarning = True
            End If
            If cfTryCLng(apMenuTotalDBResult.RecordTbl(xIdxTimeRange + DIFF_TOTAL_TEPPAN_AMOUNT, 0), 0) > 0 Then
                xShowWarning = True
            End If
        End If
    Next
    xMeisaiMainWidth = (xTimeRangeCount * 106) + 1214
%>
<div id="divMenuMeisai_Head" style="padding: 5px;">
    <div class="clearfix">
        <%'反映用のブロック'%>
        <table width="620px" class="tbl_radius tbl_shadow tbl_border left">
        <tr>
            <td class="cell_header" width="60px">
                店舗名
            </td>
            <td class="cell_field" width="150px">
                (<% cwStr(xTenpoCode) %>) <% cwStr(xTenpoName) %>
            </td>
            <% If apblnEditable Then %>
            <td class="cell_header" width="100px" rowspan="2" style="white-space:nowrap;">
                過去の計画/実績<br>値を反映する
            </td>
            <td class="cell_field" rowspan="2">
                <table>
                <tr>
                    <td colspan="2">
                        <select id="dateReferDate_Y" aspitdate="true">
                            <% Call csMakeNumberList(Year(xNengappi) - 1, Year(xNengappi), 4, cfYear(apstrReferDate), NULL) %>
                        </select>年
                        <select id="dateReferDate_M" aspitdate="true">
                            <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrReferDate), NULL) %>
                        </select>月
                        <select id="dateReferDate_D" aspitdate="true">
                            <% Call csMakeNumberList(1, 31, 2, cfDay(apstrReferDate), NULL) %>
                        </select>日
                        <span id="dateReferDate_W">　</span>
                        <img name="imgReferDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                    </td>
                </tr>
                <tr>
                    <td style="padding-top: 5px;">
                        <img name="imgReflectPlannedValue" src="<% cwStr(G_CON_IMG_BTN_REFLECT_PLANNED_VALUE) %>" class="img_button" alt="計画値を反映" title="計画値を反映" />
                    </td>
                    <td style="padding-top: 5px;">
                        <img name="imgReflectActualValue" src="<% cwStr(G_CON_IMG_BTN_REFLECT_ACTUAL_VALUE) %>" class="img_button" alt="実績値を反映" title="実績値を反映" />
                    </td>
                </tr>
                </table>
            </td>
            <% End If %>
        </tr>
        <tr>
            <td class="cell_header" width="60px">
                年月日
            </td>
            <td class="cell_field" width="150px">
                <% cwStr(cfFormatDateNengappi(xNengappi)) %>（<span class="<% cwStr(xNengappiColor) %>"><% cwStr(WeekDayName(Weekday(xNengappi), True)) %></span>）
            </td>
        </tr>
        </table>
        <img name="imgBackToMeisai" src="<% cwStr(G_CON_IMG_BTN_SUB_RETURN) %>" class="img_button left" alt="戻る" title="戻る"
         style="margin: 15px 5px" />
    </div>
    <%'ページ制御ボタン群'%>
    <table id="tblPageButtons" style="margin: 5px; white-space:nowrap;">
    <tr>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MenuMeisai" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_MenuMeisai(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MenuMeisai" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_MenuMeisai(this);" />
        </td>
        <td width="140px" class="cell_right">
            <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MenuMeisai(this);">
            <% If apMenuMeisaiDBResult.RecordCnt > 0 Then %>
            <%  For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
            <%  Next %>
            <% Else %>
                <option value="0" selected>0</option>
            <% End If %>
            </select>
            /<% cwStr(xMaxPage) %>ページ
        </td>
        <td width="60px" class="cell_left">
            （<% cwStr(aplngMenuDataCount) %>件）
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MenuMeisai" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
             onclick="asReDisplay_MenuMeisai(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MenuMeisai" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_MenuMeisai(this);" />
        </td>
        <td width="140px" class="cell_right" style="padding-right: 10px">
            表示件数
            <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MenuMeisai(this);">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
        <td width="160px" class="cell_right">
            <img name="imgShowRuikeiAndGenka" src="<% cwStr(G_CON_IMG_BTN_SHOW_RUIKEI_AND_GENKA) %>" class="img_button" alt="累計金額/原価表示" title="累計金額/原価表示" />
        </td>
        <td width="160px" class="cell_right">
            <img name="imgShowBunruibetsuShukei" src="<% cwStr(G_CON_IMG_BTN_SHOW_BUNRUIBETSU_SHUKEI) %>" class="img_button" alt="商品分類別集計表示" title="商品分類別集計表示" />
        </td>
    </tr>
    </table>
</div>
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<div id="divMenuMeisai_TableHeader">
    <%
    '明細表のヘッダ行・合計行・累計行（位置固定）
    Call asCreateHtml_MenuMeisaiSearch_TableHeader()
    %>
</div>
<%  End If %>
<div id="divMenuMeisai_Main" class="clearfix" style="width:<% cwStr(xMeisaiMainWidth) %>px">
    <table id="tblMenuMeisai_Meisai" class="tbl_radius tbl_shadow tbl_border left" style="width:auto;">
    <%
    If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then
        '明細表のヘッダ行・合計行・累計行（位置固定）
        Call asCreateHtml_MenuMeisaiSearch_TableHeader()
    End If
    '明細表の明細行（スクロール）
    For xIdx = 0 To apMenuMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MenuMeisaiSearch_TableField(xIdx)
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
<input type="hidden" id="hidMenuMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidMaxPage"                value="<% cwStr(xMaxPage) %>" />
<textarea id="idJsonArea_MenuMeisai" class="nodisp">
<%  Call asCreateJSON_MenuMeisaiSearch() %>
</textarea>
<%
End Sub


Sub asCreateHtml_MenuMeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisaiSearch_TableHeader()
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面のテーブルヘッダ・合計・累計のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Const DIFF_JIKANTAI_USE             = -1
    Const DIFF_JIKANTAI_NAME            = 8
    Const IDX_TOTAL_MOCHIKOMI_AMOUNT    = 0
    Const IDX_TOTAL_SEISAN_TOTAL_AMOUNT = 1
    Const IDX_TOTAL_MOCHIDASHI_AMOUNT   = 20
    Const IDX_TOTAL_TOTAL_AMOUNT        = 21
    Const DIFF_TOTAL_SEISAN_AMOUNT      = 1
    Const DIFF_TOTAL_TEPPAN_AMOUNT      = 10
    Const DIFF_RUIKEI_SEISAN_AMOUNT     = 21
    Const MAX_JIKANTAI = 9
    Dim xIdxTimeRange
    
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
%>
    <table id="tblMenuMeisai_Header" class="tbl_radius tbl_shadow tbl_border left" style="width:100%;">
<%  End If %>
    <tr>
        <td class="cell_header cell_center menuMeisai_MenuName" rowspan="2">
            メニュー名
        </td>
        <td class="cell_header cell_center menuMeisai_TotalAmount" rowspan="2">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TC_TotalAmount')">
                合計数
            </span>
        </td>
        <td class="cell_header cell_center menuMeisai_MochikomiAmount" rowspan="2">
            持込み
        </td>
        <td class="cell_header cell_center menuMeisai_SeisanTotalAmount" rowspan="2">
            店内<br>生産
        </td>
        <%
        For xIdxTimeRange = 1 To MAX_JIKANTAI
            If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
        %>
        <td class="cell_header cell_center" colspan="2" style="height:22px;font-size:8.5pt;">
            <% cwStr(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_NAME, 0)) %>
        </td>
        <%
            End If
        Next
        %>
        <td class="cell_header cell_center menuMeisai_MochidashiAmount" rowspan="2">
            持出し
        </td>
        <td class="cell_header cell_center menuMeisai_MenuCode" rowspan="2">
            メニューコード
        </td>
        <td class="cell_header cell_center menuMeisai_Kiji" rowspan="2">
            生地
        </td>
        <td class="cell_header cell_center menuMeisai_Bunrui" rowspan="2">
            商品分類
        </td>
        <td class="cell_header cell_center menuMeisai_MenuName" rowspan="2">
            メニュー名
        </td>
        <td class="cell_header cell_center menuMeisai_Baika" rowspan="2">
            売価
        </td>
        <td class="cell_header cell_center menuMeisai_SeisanGenka" rowspan="2">
            生産<br>
            原価
        </td>
        <td class="cell_header cell_center menuMeisai_MochikomiGenka" rowspan="2">
            持込み<br>
            原価
        </td>
    </tr>
    <tr>
        <%
        For xIdxTimeRange = 1 To MAX_JIKANTAI
            If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
        %>
        <td class="cell_field cell_center menuMeisai_SeisanAmount" style="height:22px;">
            生産
        </td>
        <td class="cell_field cell_center menuMeisai_TeppanAmount" style="height:22px;">
            鉄板
        </td>
        <%
            End If
        Next
        %>
    </tr>
    <tr>
        <td class="cell_header2 cell_right menuMeisai_MenuName">
            合 計
        </td>
        <td class="cell_header2 cell_right menuMeisai_TotalAmount">
            <span id="idGoukei_TotalAmount"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_TOTAL_AMOUNT, 0), 0)) %></span>
        </td>
        <td class="cell_header2 cell_right menuMeisai_MochikomiAmount">
            <span id="idGoukei_MochikomiAmount"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIKOMI_AMOUNT, 0), 0)) %></span>
        </td>
        <td class="cell_header2 cell_right menuMeisai_SeisanTotalAmount">
            <span id="idGoukei_SeisanTotalAmount"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_SEISAN_TOTAL_AMOUNT, 0), 0)) %></span>
        </td>
        <%
        For xIdxTimeRange = 1 To MAX_JIKANTAI
            If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
        %>
        <td class="cell_header2 cell_right menuMeisai_SeisanAmount">
            <span id="idGoukei_SeisanAmount<% cwStr(xIdxTimeRange) %>"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(xIdxTimeRange + DIFF_TOTAL_SEISAN_AMOUNT, 0), 0)) %></span>
        </td>
        <td class="cell_header2 cell_right menuMeisai_TeppanAmount">
            <span id="idGoukei_TeppanAmount<% cwStr(xIdxTimeRange) %>"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(xIdxTimeRange + DIFF_TOTAL_TEPPAN_AMOUNT, 0), 0)) %></span>
        </td>
        <%
            End If
        Next
        %>
        <td class="cell_header2 cell_right menuMeisai_MochidashiAmount">
            <span id="idGoukei_MochidashiAmount"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIDASHI_AMOUNT, 0), 0)) %></span>
        </td>
        <td class="cell_header2" colspan="7">
        </td>
    </tr>
    <tr>
        <td class="cell_header2 cell_right menuMeisai_MenuName">
            累 計
        </td>
        <td class="cell_header2 cell_right menuMeisai_TotalAmount">
        </td>
        <td class="cell_header2 cell_right menuMeisai_MochikomiAmount">
            <span id="idRuikei_MochikomiAmount"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIKOMI_AMOUNT, 0), 0)) %></span>
        </td>
        <td class="cell_header2 cell_right menuMeisai_SeisanTotalAmount">
        </td>
        <%
        For xIdxTimeRange = 1 To MAX_JIKANTAI
            If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
        %>
        <td class="cell_header2 cell_right menuMeisai_SeisanAmount">
            <span id="idRuikei_SeisanAmount<% cwStr(xIdxTimeRange) %>"><% cwStr(cfFormatCommaNumber(apMenuTotalDBResult.RecordTbl(xIdxTimeRange + DIFF_RUIKEI_SEISAN_AMOUNT, 0), 0)) %></span>
        </td>
        <td class="cell_header2 cell_right menuMeisai_TeppanAmount">
        </td>
        <%
            End If
        Next
        %>
        <td class="cell_header2 cell_right menuMeisai_MochidashiAmount">
        </td>
        <td class="cell_header2" colspan="7">
        </td>
    </tr>
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    </table>
<%
    End If
End Sub


Sub asCreateHtml_MenuMeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisaiSearch_TableField()
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加・レイアウトの一部修正） by 吉村
'************************************************************************
    Const DIFF_JIKANTAI_USE         = -1
    Const IDX_MENU_CODE             = 3
    Const IDX_MENU_NAME             = 4
    Const IDX_KANRI_KUBUN           = 5
    Const IDX_MOCHIKOMI_AMOUNT      = 6
    Const IDX_SEISAN_TOTAL_AMOUNT   = 7
    Const IDX_MOCHIDASHI_AMOUNT     = 26
    Const IDX_TOTAL_AMOUNT          = 27
    Const IDX_KIJI                  = 28
    Const IDX_BUNRUI                = 29
    Const IDX_BAIKA                 = 30
    Const IDX_SEISAN_GENKA          = 31
    Const IDX_MOCHIKOMI_GENKA       = 32
    Const DIFF_SEISAN_AMOUNT        = 7
    Const DIFF_TEPPAN_AMOUNT        = 16
    Const MAX_JIKANTAI = 9
    Dim xCellFieldClass
    Dim xKanriKubun
    Dim xIdxTimeRange
    xCellFieldClass = cfIIf(vIdx Mod 2 = 0, "cell_field", "cell_field_odd")
    xKanriKubun = cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_KANRI_KUBUN, vIdx), 0)
%>
    <tr>
        <td class="<% cwStr(xCellFieldClass) %> cell_left menuMeisai_MenuName">
            <input type="hidden" id="hidMenuMeisai_MenuCd_<% cwStr(vIdx) %>" value="<% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>" />
            <% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_TotalAmount">
            <span id="idTotalAmount_<% cwStr(vIdx) %>"><% cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(IDX_TOTAL_AMOUNT, vIdx), 0)) %></span>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_MochikomiAmount">
            <%
            If apblnEditable And (xKanriKubun = P_CON_KANRI_KUBUN_MOCHIKOMI_ONLY Or xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIKOMI) Then
            %>
            <input type="text" id="txtMochikomiAmount_<% cwStr(vIdx) %>" class="txtNum4 txt_100per txtMochikomiAmount txtAmount_<% cwStr(vIdx) %>" maxlength="4"
             value="<% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, vIdx)) %>"
             onblur="asOnChangeMochikomiAmount(<% cwStr(vIdx) %>)"
             />
            <%
            Else
                cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, vIdx), 0))
            End If
            %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_SeisanTotalAmount">
            <span id="idSeisanTotalAmount_<% cwStr(vIdx) %>"><% cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(IDX_SEISAN_TOTAL_AMOUNT, vIdx), 0)) %></span>
        </td>
        <%
        For xIdxTimeRange = 1 To MAX_JIKANTAI
            If cfTryCLng(apJikantaiDBResult.RecordTbl(xIdxTimeRange + DIFF_JIKANTAI_USE, 0), 0) = 1 Then
        %>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_SeisanAmount">
            <%
            If apblnEditable And (xKanriKubun = P_CON_KANRI_KUBUN_TENPO_ONLY Or xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIKOMI Or xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIDASHI) Then
            %>
            <input type="text" id="txtSeisanAmount<% cwStr(xIdxTimeRange) %>_<% cwStr(vIdx) %>" class="txtNum4 txt_100per txtSeisanAmount<% cwStr(xIdxTimeRange) %> txtAmount_<% cwStr(vIdx) %>" maxlength="4"
             value="<% cwStr(apMenuMeisaiDBResult.RecordTbl(xIdxTimeRange + DIFF_SEISAN_AMOUNT, vIdx)) %>"
             onfocus="asOnFocusAmountText(<% cwStr(vIdx) %>)" onblur="asOnChangeSeisanAmount(<% cwStr(xIdxTimeRange) %>, <% cwStr(vIdx) %>)"
             />
            <%
            Else
                cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(xIdxTimeRange + DIFF_SEISAN_AMOUNT, vIdx), 0))
            End If
            %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_TeppanAmount">
            <%
            If apblnEditable And (xKanriKubun = P_CON_KANRI_KUBUN_TENPO_ONLY Or xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIKOMI Or xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIDASHI) Then
            %>
            <input type="text" id="txtTeppanAmount<% cwStr(xIdxTimeRange) %>_<% cwStr(vIdx) %>" class="txtNum3 txtTeppanAmount<% cwStr(xIdxTimeRange) %>" maxlength="3"
             value="<% cwStr(apMenuMeisaiDBResult.RecordTbl(xIdxTimeRange + DIFF_TEPPAN_AMOUNT, vIdx)) %>"
             onblur="asOnChangeTeppanAmount(<% cwStr(xIdxTimeRange) %>, <% cwStr(vIdx) %>)"
             />
            <%
            Else
                cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(xIdxTimeRange + DIFF_TEPPAN_AMOUNT, vIdx), 0))
            End If
            %>
        </td>
        <%
            End If
        Next
        %>
        <td class="<% cwStr(xCellFieldClass) %> cell_right menuMeisai_MochidashiAmount">
            <%
            If apblnEditable And (xKanriKubun = P_CON_KANRI_KUBUN_TENPO_AND_MOCHIDASHI) Then
            %>
            <input type="text" id="txtMochidashiAmount_<% cwStr(vIdx) %>" class="txtNum4 txt_100per txtMochidashiAmount txtAmount_<% cwStr(vIdx) %>" maxlength="4"
             value="<% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, vIdx)) %>"
             onfocus="asOnFocusAmountText(<% cwStr(vIdx) %>)" onblur="asOnChangeMochidashiAmount(<% cwStr(vIdx) %>)"
             />
            <%
            Else
                cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, vIdx), 0))
            End If
            %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_left menuMeisai_MenuCode">
            <% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_left menuMeisai_Kiji">
            <% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_KIJI, vIdx)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_left menuMeisai_Bunrui">
            <% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_BUNRUI, vIdx)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_left menuMeisai_MenuName">
            <% cwStr(apMenuMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_center menuMeisai_Baika">
            <% cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(IDX_BAIKA, vIdx), 0)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_center menuMeisai_SeisanGenka">
            <% cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(IDX_SEISAN_GENKA, vIdx), 2)) %>
        </td>
        <td class="<% cwStr(xCellFieldClass) %> cell_center menuMeisai_MochikomiGenka">
            <% cwStr(cfFormatCommaNumber(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_GENKA, vIdx), 2)) %>
        </td>
    </tr>
<%
End Sub


Sub asCreateJSON_MenuMeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiSearch()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Const IDX_TOTAL_MOCHIKOMI_AMOUNT    = 0
    Const IDX_TOTAL_SEISAN_TOTAL_AMOUNT = 1
    Const IDX_TOTAL_MOCHIDASHI_AMOUNT   = 20
    Const IDX_TOTAL_TOTAL_AMOUNT        = 21
    Const DIFF_TOTAL_SEISAN_AMOUNT      = 1
    Const DIFF_TOTAL_TEPPAN_AMOUNT      = 10
    Const IDX_MOCHIKOMI_AMOUNT      = 6
    Const IDX_SEISAN_TOTAL_AMOUNT   = 7
    Const IDX_MOCHIDASHI_AMOUNT     = 26
    Const IDX_TOTAL_AMOUNT          = 27
    Const DIFF_SEISAN_AMOUNT        = 7
    Const DIFF_TEPPAN_AMOUNT        = 16
    Const MAX_JIKANTAI = 9
    Dim xMochikomiHidden
    Dim xSeisanHidden1
    Dim xSeisanHidden2
    Dim xSeisanHidden3
    Dim xSeisanHidden4
    Dim xSeisanHidden5
    Dim xSeisanHidden6
    Dim xSeisanHidden7
    Dim xSeisanHidden8
    Dim xSeisanHidden9
    Dim xTeppanHidden1
    Dim xTeppanHidden2
    Dim xTeppanHidden3
    Dim xTeppanHidden4
    Dim xTeppanHidden5
    Dim xTeppanHidden6
    Dim xTeppanHidden7
    Dim xTeppanHidden8
    Dim xTeppanHidden9
    Dim xMochidashiHidden
    Dim xSeisanTotalHidden
    Dim xTotalHidden
    Dim xIdx
    xMochikomiHidden   = cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIKOMI_AMOUNT, 0), 0)
    xSeisanHidden1     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 1, 0), 0)
    xSeisanHidden2     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 2, 0), 0)
    xSeisanHidden3     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 3, 0), 0)
    xSeisanHidden4     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 4, 0), 0)
    xSeisanHidden5     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 5, 0), 0)
    xSeisanHidden6     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 6, 0), 0)
    xSeisanHidden7     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 7, 0), 0)
    xSeisanHidden8     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 8, 0), 0)
    xSeisanHidden9     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 9, 0), 0)
    xTeppanHidden1     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 1, 0), 0)
    xTeppanHidden2     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 2, 0), 0)
    xTeppanHidden3     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 3, 0), 0)
    xTeppanHidden4     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 4, 0), 0)
    xTeppanHidden5     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 5, 0), 0)
    xTeppanHidden6     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 6, 0), 0)
    xTeppanHidden7     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 7, 0), 0)
    xTeppanHidden8     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 8, 0), 0)
    xTeppanHidden9     = cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 9, 0), 0)
    xMochidashiHidden  = cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIDASHI_AMOUNT, 0), 0)
    xSeisanTotalHidden = cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_SEISAN_TOTAL_AMOUNT, 0), 0)
    xTotalHidden       = cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_TOTAL_AMOUNT, 0), 0)
    Response.Write "{" & afWrapStr("lngRecordCount")        & ":" & afWrapVal(apMenuMeisaiDBResult.RecordCnt)
    Response.Write "," & afWrapStr("arrRecords")            & ":"
    Response.Write "["
    For xIdx = 0 To apMenuMeisaiDBResult.RecordCnt - 1
        If xIdx > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("MochikomiAmount")   & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount1")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 1, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount2")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 2, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount3")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 3, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount4")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 4, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount5")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 5, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount6")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 6, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount7")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 7, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount8")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 8, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanAmount9")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 9, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount1")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 1, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount2")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 2, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount3")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 3, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount4")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 4, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount5")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 5, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount6")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 6, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount7")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 7, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount8")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 8, xIdx), 0))
        Response.Write "," & afWrapStr("TeppanAmount9")     & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 9, xIdx), 0))
        Response.Write "," & afWrapStr("MochidashiAmount")  & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("SeisanTotalAmount") & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_SEISAN_TOTAL_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("TotalAmount")       & ":" & afWrapVal(cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_TOTAL_AMOUNT, xIdx), 0))
        Response.Write "}"
        xMochikomiHidden   = xMochikomiHidden   - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_AMOUNT, xIdx), 0)
        xSeisanHidden1     = xSeisanHidden1     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 1, xIdx), 0)
        xSeisanHidden2     = xSeisanHidden2     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 2, xIdx), 0)
        xSeisanHidden3     = xSeisanHidden3     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 3, xIdx), 0)
        xSeisanHidden4     = xSeisanHidden4     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 4, xIdx), 0)
        xSeisanHidden5     = xSeisanHidden5     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 5, xIdx), 0)
        xSeisanHidden6     = xSeisanHidden6     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 6, xIdx), 0)
        xSeisanHidden7     = xSeisanHidden7     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 7, xIdx), 0)
        xSeisanHidden8     = xSeisanHidden8     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 8, xIdx), 0)
        xSeisanHidden9     = xSeisanHidden9     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_SEISAN_AMOUNT + 9, xIdx), 0)
        xTeppanHidden1     = xTeppanHidden1     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 1, xIdx), 0)
        xTeppanHidden2     = xTeppanHidden2     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 2, xIdx), 0)
        xTeppanHidden3     = xTeppanHidden3     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 3, xIdx), 0)
        xTeppanHidden4     = xTeppanHidden4     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 4, xIdx), 0)
        xTeppanHidden5     = xTeppanHidden5     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 5, xIdx), 0)
        xTeppanHidden6     = xTeppanHidden6     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 6, xIdx), 0)
        xTeppanHidden7     = xTeppanHidden7     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 7, xIdx), 0)
        xTeppanHidden8     = xTeppanHidden8     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 8, xIdx), 0)
        xTeppanHidden9     = xTeppanHidden9     - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(DIFF_TEPPAN_AMOUNT + 9, xIdx), 0)
        xMochidashiHidden  = xMochidashiHidden  - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_AMOUNT, xIdx), 0)
        xSeisanTotalHidden = xSeisanTotalHidden - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_SEISAN_TOTAL_AMOUNT, xIdx), 0)
        xTotalHidden       = xTotalHidden       - cfTryCLng(apMenuMeisaiDBResult.RecordTbl(IDX_TOTAL_AMOUNT, xIdx), 0)
    Next
    Response.Write "]"
    Response.Write "," & afWrapStr("MochikomiHidden")    & ":" & afWrapVal(xMochikomiHidden)
    Response.Write "," & afWrapStr("SeisanHidden1")      & ":" & afWrapVal(xSeisanHidden1)
    Response.Write "," & afWrapStr("SeisanHidden2")      & ":" & afWrapVal(xSeisanHidden2)
    Response.Write "," & afWrapStr("SeisanHidden3")      & ":" & afWrapVal(xSeisanHidden3)
    Response.Write "," & afWrapStr("SeisanHidden4")      & ":" & afWrapVal(xSeisanHidden4)
    Response.Write "," & afWrapStr("SeisanHidden5")      & ":" & afWrapVal(xSeisanHidden5)
    Response.Write "," & afWrapStr("SeisanHidden6")      & ":" & afWrapVal(xSeisanHidden6)
    Response.Write "," & afWrapStr("SeisanHidden7")      & ":" & afWrapVal(xSeisanHidden7)
    Response.Write "," & afWrapStr("SeisanHidden8")      & ":" & afWrapVal(xSeisanHidden8)
    Response.Write "," & afWrapStr("SeisanHidden9")      & ":" & afWrapVal(xSeisanHidden9)
    Response.Write "," & afWrapStr("TeppanHidden1")      & ":" & afWrapVal(xTeppanHidden1)
    Response.Write "," & afWrapStr("TeppanHidden2")      & ":" & afWrapVal(xTeppanHidden2)
    Response.Write "," & afWrapStr("TeppanHidden3")      & ":" & afWrapVal(xTeppanHidden3)
    Response.Write "," & afWrapStr("TeppanHidden4")      & ":" & afWrapVal(xTeppanHidden4)
    Response.Write "," & afWrapStr("TeppanHidden5")      & ":" & afWrapVal(xTeppanHidden5)
    Response.Write "," & afWrapStr("TeppanHidden6")      & ":" & afWrapVal(xTeppanHidden6)
    Response.Write "," & afWrapStr("TeppanHidden7")      & ":" & afWrapVal(xTeppanHidden7)
    Response.Write "," & afWrapStr("TeppanHidden8")      & ":" & afWrapVal(xTeppanHidden8)
    Response.Write "," & afWrapStr("TeppanHidden9")      & ":" & afWrapVal(xTeppanHidden9)
    Response.Write "," & afWrapStr("MochidashiHidden")   & ":" & afWrapVal(xMochidashiHidden)
    Response.Write "," & afWrapStr("SeisanTotalHidden")  & ":" & afWrapVal(xSeisanTotalHidden)
    Response.Write "," & afWrapStr("TotalHidden")        & ":" & afWrapVal(xTotalHidden)
    Response.Write "," & afWrapStr("Goukei_MochikomiAmount")   & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIKOMI_AMOUNT, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount1")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 1, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount2")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 2, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount3")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 3, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount4")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 4, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount5")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 5, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount6")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 6, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount7")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 7, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount8")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 8, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanAmount9")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_SEISAN_AMOUNT + 9, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount1")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 1, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount2")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 2, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount3")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 3, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount4")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 4, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount5")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 5, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount6")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 6, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount7")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 7, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount8")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 8, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TeppanAmount9")     & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(DIFF_TOTAL_TEPPAN_AMOUNT + 9, 0), 0))
    Response.Write "," & afWrapStr("Goukei_MochidashiAmount")  & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_MOCHIDASHI_AMOUNT, 0), 0))
    Response.Write "," & afWrapStr("Goukei_SeisanTotalAmount") & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_SEISAN_TOTAL_AMOUNT, 0), 0))
    Response.Write "," & afWrapStr("Goukei_TotalAmount")       & ":" & afWrapVal(cfTryCLng(apMenuTotalDBResult.RecordTbl(IDX_TOTAL_TOTAL_AMOUNT, 0), 0))
    Response.Write "}"
End Sub

Function afWrapStr(ByVal vStr)
    afWrapStr = """" & vStr & """"
End Function
Function afWrapVal(ByVal vStr)
    afWrapVal = vStr
End Function


Sub asCreateHtml_MenuMeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisaiSearch_Error()
'*  機能概要    : エラー時のﾒﾆｭｰ別生産計画入力画面HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then
        Dim xTenpoCode          '店舗CD
        Dim xTenpoName          '店舗名称
        Dim xNengappi           '年月日
        Dim xNengappiColor      '年月日の曜日色用のclass
        xTenpoCode = apMenuMeisaiDBResult.RecordTbl(0, 0)
        xTenpoName = apMenuMeisaiDBResult.RecordTbl(1, 0)
        xNengappi = apMenuMeisaiDBResult.RecordTbl(2, 0)
        xNengappiColor = apMenuMeisaiDBResult.RecordTbl(3, 0)
%>
<div style="padding: 5px;">
    <div class="clearfix">
        <table width="220px" class="tbl_radius tbl_shadow tbl_border left">
        <tr>
            <td class="cell_header" width="60px">
                店舗名
            </td>
            <td class="cell_field">
                (<% cwStr(xTenpoCode) %>) <% cwStr(xTenpoName) %>
            </td>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="60px">
                年月日
            </td>
            <td class="cell_field" width="150px">
                <% cwStr(cfFormatDateNengappi(xNengappi)) %>（<span class="<% cwStr(xNengappiColor) %>"><% cwStr(WeekDayName(Weekday(xNengappi), True)) %></span>）
            </td>
        </tr>
        </table>
        <img name="imgBackToMeisai" src="<% cwStr(G_CON_IMG_BTN_SUB_RETURN) %>" class="img_button left" alt="戻る" title="戻る"
         style="margin: 15px 5px" />
    </div>
</div>
<%
    End If
%>
<input type="hidden" id="hidMenuMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
