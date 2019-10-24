<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcr030/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->             <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'*              : Rev 16.5.24   No.15_021 生産管理追加対応(ベーカリー店舗内向け) 累計行を追加 by 佐藤
'*              : Rev 16.7.15   afUpdateWork_KijiInfo(kensakuAjax_preview.asp)のタイムアウトを2分に変更 by 吉村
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
    apstrWorkCreateDate     = cfSetDatetime()

    aplngTenpoIdx            = apRequestDataMap.GetLng("lngTenpo", 0)
    apdateRangeDateFrom     = apRequestDataMap.GetStr("dateRangeDateFrom")
    aplngRangeDateDays      = apRequestDataMap.GetStr("lngRangeDateDays")
    apdateRangeDateTo       = cfFormatDateYMD(DateAdd("d", aplngRangeDateDays - 1, apdateRangeDateFrom))
    apstrKitenDay           = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngResultCode         = G_CON_RESULT_CODE_SUCCESSFUL

    Call csCollectOperationLog("プレビュー")

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        '操作監視履歴に開始を記録
        Call cfSrchWriteLog_Param(apstrWorkCreateDate)

        'メイン処理呼び出し
        Call asAjaxMain()

        '操作監視履歴(検索終了)
        Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)

        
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
    Call asCreateJSON_Preview()

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************

   

    '--------------------------------------------------------
    ' 生産計画入力の存在チェック
    '--------------------------------------------------------
    If Not afIsExistDataSeisan() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 使用ﾒﾆｭｰ情報を取得
    '--------------------------------------------------------
    If Not afGetMenuInfo() Then
        Exit Sub
    End If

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

    '--------------------------------------------------------
    ' 帳票表示用データを取得＆PDF表示
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    
End Sub


Function afIsExistDataSeisan()
'************************************************************************
'*  関数名      : Function afIsExistDataSeisan
'*  機能概要    : C_日別生産計画Fの存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afIsExistDataSeisan = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 年月日"
    xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"

    If Not(apblnIsTenpo) Then
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngTenpoIdx, xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " ON WK_店舗.企業CD = [C_日別生産計画F].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [C_日別生産計画F].[店舗CD]"
    End If

    xSql = xSql & " WHERE   [C_日別生産計画F].[年月日] >= ?"
    xSql = xSql & " AND     [C_日別生産計画F].[年月日] <= ?"
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10) 

    If apblnIsTenpo Then
        xSql = xSql & " AND [C_日別生産計画F].[企業CD] = ?"
        xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD, numeric(4, 0)
    End If

    xSql = xSql & " GROUP BY [C_日別生産計画F].[年月日]"

    Set apHibetsuDBResult = cfSelectArrayData(xSql, xParameterList, "afIsExistDataSeisan(kensakuAjax_preview.asp)")
    Select Case apHibetsuDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_SEISAN_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apHibetsuDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select


    Set xParameterList = Nothing
    
    afIsExistDataSeisan = True
    
End Function

Function afGetMenuInfo()
'************************************************************************
'*  関数名      : Function afGetMenuInfo
'*  機能概要    : 使用ﾒﾆｭｰ情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetMenuInfo = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  M_店舗.店舗CD"
    xSql = xSql & " ,M_店舗.業態CD"
    xSql = xSql & " ,ISNULL(M_ﾒﾆｭｰ.業態CD,0)"
    xSql = xSql & " ,ISNULL(M_店舗ﾒﾆｭｰ.店舗CD,0)"

    xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"

    If Not(apblnIsTenpo) Then
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngTenpoIdx, xParameterList)
        xSql = xSql & ") AS WK_店舗 "
        xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD] "
        xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD] "
    End If

    xSql = xSql & "LEFT JOIN "
    xSql = xSql & "     ( "
    xSql = xSql & "     SELECT DISTINCT "
    xSql = xSql & "          企業CD "
    xSql = xSql & "         ,業態CD "
    xSql = xSql & "     FROM M_ﾒﾆｭｰ "
    xSql = xSql & "     ) M_ﾒﾆｭｰ "
    xSql = xSql & "ON M_店舗.企業CD=M_ﾒﾆｭｰ.企業CD "
    xSql = xSql & "AND M_店舗.業態CD=M_ﾒﾆｭｰ.業態CD "

    xSql = xSql & "LEFT JOIN "
    xSql = xSql & "     ("
    xSql = xSql & "     SELECT DISTINCT "
    xSql = xSql & "          企業CD "
    xSql = xSql & "         ,店舗CD "
    xSql = xSql & "     FROM M_店舗ﾒﾆｭｰ "
    xSql = xSql & "     ) M_店舗ﾒﾆｭｰ "
    xSql = xSql & "ON M_店舗.企業CD=M_店舗ﾒﾆｭｰ.企業CD "
    xSql = xSql & "AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD"

    If apblnIsTenpo Then
        xSql = xSql & " WHERE [M_店舗].[企業CD] = ? "
        xSql = xSql & " AND [M_店舗].[店舗CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD, numeric(4, 0)
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMenuInfo(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngTenpoCd = CLng(xDBResult.RecordTbl(0,0)) '店舗CD
        aplngGyotaiCd = CLng(xDBResult.RecordTbl(1,0)) '業態CD
        If (CLng(xDBResult.RecordTbl(3,0)) <> 0) Then
        '店舗ﾒﾆｭｰ
            apblnTenpoMenuFlg = True
        Else
            If (CLng(xDBResult.RecordTbl(2,0)) <> 0) Then
            'ﾒﾆｭｰ
                apblnTenpoMenuFlg = False
            Else
            'メニューデータなし
                aplngResultCode = P_CON_RESULT_CODE_MENU_DATA_NONE
                Set xParameterList = Nothing
                Exit Function
            End If
        End If

    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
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


    Set xParameterList = Nothing
    
    afGetMenuInfo = True
    
End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [SVC_生産計画書] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuAjax_preview.asp)")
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
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'*              : Rev 16.5.24   No.15_021 生産管理追加対応(ベーカリー店舗内向け) 累計行を追加 by 佐藤
'************************************************************************
    Dim xIdx
    Dim xDate
    Dim xDispDate
    Dim xRowIdx
    Dim xHibetsuDataFlg
    Dim xRequireExpandRecipe

    afInsertWork_MeisaiSearch = False
    
    '指定日数分ループ処理
    For xIdx = 1 To Clng(aplngRangeDateDays)

        xDate = cfFormatDateYMD(DateAdd("d", xIdx - 1, apdateRangeDateFrom))
        xDispDate = Left(xDate,4) & "年" & Mid(xDate,6,2) & "月" & Right(xDate,2) & "日(" &  WeekDayName(Weekday(xDate), True) & ")"

        xHibetsuDataFlg = False

        '--------------------------------------------------------
        ' C_日別生産計画Fのデータ存在チェック
        '--------------------------------------------------------
        For xRowIdx = 0 To UBound(apHibetsuDBResult.RecordTbl,2)
            If (apHibetsuDBResult.RecordTbl(0,xRowIdx) = xDate) Then
                xHibetsuDataFlg = True
                Exit For 
            End If
        Next

        'C_日別生産計画Fのデータありの場合のみワーク登録処理を行う
        If (xHibetsuDataFlg) Then

            '===============================================================
            ' ①生産計画入力データをもとにメニュー情報をワークに登録
            '===============================================================
            If Not afInsertWork_SeisanKeikaku(xDate, xDispDate) Then
                Exit Function
            End If

            '===============================================================
            ' ②合計行の登録
            '===============================================================
            If Not afInsertWork_SeisanKeikaku_Gokei(xDate) Then
                Exit Function
            End If

            '===============================================================
            ' ②-1 累計行の登録
            '===============================================================
            If Not afInsertWork_SeisanKeikaku_Ruikei(xDate) Then
                Exit Function
            End If

            '===============================================================
            ' ③生産計画未入力 かつ 生産管理対象メニューデータをワークに登録
            '===============================================================
            If Not afInsertWork_SeisanKanri(xDate, xDispDate) Then
                Exit Function
            End If

        End If

    Next

    '--------------------------------------------------------
    ' 帳票表示設定を更新
    '--------------------------------------------------------
    If Not afUpdateWork_RptDispConf() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' レシピ展開要否チェック
    '--------------------------------------------------------

    If Not afGetRequireExpandRecipe(xRequireExpandRecipe) Then
        Exit Function
    End If
    
    If xRequireExpandRecipe Then
        '--------------------------------------------------------
        ' レシピ展開対象登録
        '--------------------------------------------------------
        If Not afInsertTargetOfExpandRecipe() Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        ' レシピ展開実行
        '--------------------------------------------------------
        If Not afExpandRecipe_Menu() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    ' 生地情報をワークに更新
    '--------------------------------------------------------
    If Not afUpdateWork_KijiInfo() Then
        Exit Function
    End If

    '--------------------------------------------------------
    '明細罫線フラグを更新
    '--------------------------------------------------------
    If Not afUpdateWork_KeisenFlg() Then
        Exit Function
    End If

    afInsertWork_MeisaiSearch = True

    
End Function

Function afInsertWork_SeisanKeikaku(ByVal vTaishoDate, ByVal vTaishoDate_Disp)
'************************************************************************
'*  関数名      : Function afInsertWork_SeisanKeikaku
'*  機能概要    : 生産計画入力データをワークテーブルに登録
'*  引数        : ByVal vTaishoDate       対象日付
'*              : ByVal vTaishoDate_Disp  対象日付(表示用)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_SeisanKeikaku = False

    Set xParameterList = New ParameterList


    '===============================================================
    ' ①生産計画入力データをもとにメニュー情報をワークに登録
    '===============================================================
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画書] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[表示用年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ分類1]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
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
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[店内生産数]"						
    xSql = xSql & ",[合計数]"						
    xSql = xSql & ",[ﾕｰｻﾞID]"						
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[C_日別生産計画F].[企業CD]"
    xSql = xSql & ",[C_日別生産計画F].[店舗CD]"
    xSql = xSql & ",[C_日別生産計画F].[年月日]"
    xSql = xSql & ",?"                                          
    Call xParameterList.AddVarchar(vTaishoDate_Disp, 20)        '表示用年月日, varchar(20)
    xSql = xSql & ",[C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ISNULL([優先1ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD],ISNULL([優先2ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD],0))"
    xSql = xSql & ",CASE WHEN [C_日別生産計画F].[年月日] < [WK_ﾒﾆｭｰ].[新予約日] THEN [WK_ﾒﾆｭｰ].[ﾒﾆｭｰ名称] ELSE [WK_ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] END AS ﾒﾆｭｰ名称"
    
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯1生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯2生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯3生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯4生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯5生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯6生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯7生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯8生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯9生産数],0)" 

    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯1鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯2鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯3鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯4鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯5鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯6鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯7鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯8鉄板数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[時間帯9鉄板数],0)" 

    xSql = xSql & ",NULLIF([C_日別生産計画F].[持込み数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[持出し数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[店内生産数],0)" 
    xSql = xSql & ",NULLIF([C_日別生産計画F].[合計数量],0)" 

    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(19)

 	'== C_日別生産計画F =====================================================
    xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"

    If (apblnTenpoMenuFlg) Then
    '＜店舗ﾒﾆｭｰ＞

 	    '== M_店舗ﾒﾆｭｰ =====================================================
        xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ] AS WK_ﾒﾆｭｰ"
        xSql = xSql & " ON  [C_日別生産計画F].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
        xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = [WK_ﾒﾆｭｰ].[店舗CD] "
        xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] "

 	    '== M_ﾒﾆｭｰ分類選択(優先1) =====================================================
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          企業CD "
        xSql = xSql & "         ,KeyCD AS 店舗CD "
        xSql = xSql & "         ,ﾒﾆｭｰCD "
        xSql = xSql & "         ,MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD "
        xSql = xSql & "     FROM M_ﾒﾆｭｰ分類選択 "
        xSql = xSql & "     WHERE ﾒﾆｭｰ分類区分 = 1 "
        xSql = xSql & "     AND   Key区分 = 1 "
        xSql = xSql & "     GROUP BY 企業CD "
        xSql = xSql & "             ,KeyCD "
        xSql = xSql & "             ,ﾒﾆｭｰCD "
        xSql = xSql & "     ) AS 優先1ﾒﾆｭｰ分類選択 "
        xSql = xSql & " ON  [C_日別生産計画F].[企業CD] = [優先1ﾒﾆｭｰ分類選択].[企業CD] "
        xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = [優先1ﾒﾆｭｰ分類選択].[店舗CD]"
        xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [優先1ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD]"

    Else
    '＜業態ﾒﾆｭｰ＞

 	    '== M_ﾒﾆｭｰ =====================================================
        xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ] AS WK_ﾒﾆｭｰ"
        xSql = xSql & " ON  [C_日別生産計画F].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
        xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] "
        xSql = xSql & " AND [WK_ﾒﾆｭｰ].[業態CD] = ? "
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)

 	    '== M_ﾒﾆｭｰ分類選択(優先1) =====================================================
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          企業CD "
        xSql = xSql & "         ,KeyCD AS 業態CD "
        xSql = xSql & "         ,ﾒﾆｭｰCD "
        xSql = xSql & "         ,MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD "
        xSql = xSql & "     FROM M_ﾒﾆｭｰ分類選択 "
        xSql = xSql & "     WHERE ﾒﾆｭｰ分類区分 = 1 "
        xSql = xSql & "     AND   Key区分 = 0 "
        xSql = xSql & "     GROUP BY 企業CD "
        xSql = xSql & "             ,KeyCD "
        xSql = xSql & "             ,ﾒﾆｭｰCD "
        xSql = xSql & "     ) AS 優先1ﾒﾆｭｰ分類選択 "
        xSql = xSql & " ON  [C_日別生産計画F].[企業CD] = [優先1ﾒﾆｭｰ分類選択].[企業CD] "
        xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [優先1ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND [優先1ﾒﾆｭｰ分類選択].[業態CD] = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)

    End If

 	'== M_ﾒﾆｭｰ分類選択(優先2) =====================================================
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "          企業CD "
    xSql = xSql & "         ,KeyCD AS 業態CD "
    xSql = xSql & "         ,ﾒﾆｭｰCD "
    xSql = xSql & "         ,MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD "
    xSql = xSql & "     FROM M_ﾒﾆｭｰ分類選択 "
    xSql = xSql & "     WHERE ﾒﾆｭｰ分類区分 = 1 "
    xSql = xSql & "     AND   Key区分 = 2 "
    xSql = xSql & "     GROUP BY 企業CD "
    xSql = xSql & "             ,KeyCD "
    xSql = xSql & "             ,ﾒﾆｭｰCD "
    xSql = xSql & "     ) AS 優先2ﾒﾆｭｰ分類選択 "
    xSql = xSql & " ON  [C_日別生産計画F].[企業CD] = [優先2ﾒﾆｭｰ分類選択].[企業CD] "
    xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [優先2ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [優先2ﾒﾆｭｰ分類選択].[業態CD] = ?"
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)

    xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = ?"
    xSql = xSql & " AND   [C_日別生産計画F].[店舗CD] = ?"
    xSql = xSql & " AND   [C_日別生産計画F].[年月日] = ?"
   
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vTaishoDate, 10)             '年月日, varchar(10)
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch①(kensakuAjax_preview.asp)")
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
    afInsertWork_SeisanKeikaku = True

End Function

Function afInsertWork_SeisanKeikaku_Gokei(ByVal vTaishoDate)
'************************************************************************
'*  関数名      : Function afInsertWork_SeisanKeikaku_Gokei
'*  機能概要    : 合計行をワークテーブルに登録
'*  引数        : ByVal vTaishoDate       対象日付
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_SeisanKeikaku_Gokei = False
    Set xParameterList = New ParameterList

    '===============================================================
    ' ②合計行の登録
    '===============================================================
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画書] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[表示用年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[時間帯1生産数]"						
    xSql = xSql & ",[時間帯1鉄板数]"
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯2鉄板数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯3鉄板数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯4鉄板数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯5鉄板数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯6鉄板数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯7鉄板数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯8鉄板数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[時間帯9鉄板数]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[店内生産数]"						
    xSql = xSql & ",[合計数]"	
    xSql = xSql & ",[ﾕｰｻﾞID]"						
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[表示用年月日]"
    xSql = xSql & ",''"
    xSql = xSql & ",'合計'"

    xSql = xSql & ",SUM(ISNULL([時間帯1生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯1鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯2生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯2鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯3生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯3鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯4生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯4鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯5生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯5鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯6生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯6鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯7生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯7鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯8生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯8鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯9生産数],0))"
    xSql = xSql & ",SUM(ISNULL([時間帯9鉄板数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0))"
    xSql = xSql & ",SUM(ISNULL([持出し数],0))"
    xSql = xSql & ",SUM(ISNULL([店内生産数],0))"
    xSql = xSql & ",SUM(ISNULL([合計数],0))"

    xSql = xSql & ",?" 'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(19)

	'== M_生産管理対象ﾒﾆｭｰ =====================================================
    xSql = xSql & " FROM [SVC_生産計画書] WITH(NOLOCK)"

    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [年月日] = ?"

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vTaishoDate, 10)                   '年月日, varchar(10)

    xSql = xSql & " GROUP BY [SESSIONID],[作成日時],[サーバー名],[企業CD],[店舗CD],[年月日],[表示用年月日]"


    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch②(kensakuAjax_preview.asp)")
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

    Set xParameterList = New ParameterList

    afInsertWork_SeisanKeikaku_Gokei = True



End Function

Function afInsertWork_SeisanKeikaku_Ruikei(ByVal vTaishoDate)
'************************************************************************
'*  関数名      : Function afInsertWork_SeisanKeikaku_Ruikei
'*  機能概要    : 累計行をワークテーブルに登録
'*  引数        : ByVal vTaishoDate       対象日付
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.24   No.15_021 生産管理追加対応(ベーカリー店舗内向け) 累計行を追加 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_SeisanKeikaku_Ruikei = False
    Set xParameterList = New ParameterList

    '===============================================================
    ' ②合計行の登録
    '===============================================================
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画書] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[表示用年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[時間帯1生産数]"						
    xSql = xSql & ",[時間帯2生産数]"
    xSql = xSql & ",[時間帯3生産数]"
    xSql = xSql & ",[時間帯4生産数]"
    xSql = xSql & ",[時間帯5生産数]"
    xSql = xSql & ",[時間帯6生産数]"
    xSql = xSql & ",[時間帯7生産数]"
    xSql = xSql & ",[時間帯8生産数]"
    xSql = xSql & ",[時間帯9生産数]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[ﾕｰｻﾞID]"						
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[表示用年月日]"
    xSql = xSql & ",'0'"
    xSql = xSql & ",'累計'"

    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0)) + SUM(ISNULL([時間帯3生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0)) + SUM(ISNULL([時間帯3生産数],0)) + SUM(ISNULL([時間帯4生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0)) + SUM(ISNULL([時間帯3生産数],0)) + SUM(ISNULL([時間帯4生産数],0)) + SUM(ISNULL([時間帯5生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0)) + SUM(ISNULL([時間帯3生産数],0)) + SUM(ISNULL([時間帯4生産数],0)) + SUM(ISNULL([時間帯5生産数],0)) + SUM(ISNULL([時間帯6生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0)) + SUM(ISNULL([時間帯3生産数],0)) + SUM(ISNULL([時間帯4生産数],0)) + SUM(ISNULL([時間帯5生産数],0)) + SUM(ISNULL([時間帯6生産数],0)) + SUM(ISNULL([時間帯7生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0)) + SUM(ISNULL([時間帯3生産数],0)) + SUM(ISNULL([時間帯4生産数],0)) + SUM(ISNULL([時間帯5生産数],0)) + SUM(ISNULL([時間帯6生産数],0)) + SUM(ISNULL([時間帯7生産数],0)) + SUM(ISNULL([時間帯8生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0)) + SUM(ISNULL([時間帯1生産数],0)) + SUM(ISNULL([時間帯2生産数],0)) + SUM(ISNULL([時間帯3生産数],0)) + SUM(ISNULL([時間帯4生産数],0)) + SUM(ISNULL([時間帯5生産数],0)) + SUM(ISNULL([時間帯6生産数],0)) + SUM(ISNULL([時間帯7生産数],0)) + SUM(ISNULL([時間帯8生産数],0)) + SUM(ISNULL([時間帯9生産数],0))"
    xSql = xSql & ",SUM(ISNULL([持込み数],0))"

    xSql = xSql & ",?" 'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(19)

	'== M_生産管理対象ﾒﾆｭｰ =====================================================
    xSql = xSql & " FROM [SVC_生産計画書] WITH(NOLOCK)"

    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [年月日] = ?"
    xSql = xSql & " AND [ﾒﾆｭｰCD] <>''"

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vTaishoDate, 10)             '年月日, varchar(10)

    xSql = xSql & " GROUP BY [SESSIONID],[作成日時],[サーバー名],[企業CD],[店舗CD],[年月日],[表示用年月日]"


    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch②-1(kensakuAjax_preview.asp)")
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

    Set xParameterList = New ParameterList

    afInsertWork_SeisanKeikaku_Ruikei = True



End Function

Function afInsertWork_SeisanKanri(ByVal vTaishoDate, ByVal vTaishoDate_Disp)
'************************************************************************
'*  関数名      : Function afInsertWork_SeisanKanri
'*  機能概要    : 生産計画未入力かつ生産管理対象メニューデータをワークに登録
'*  引数        : ByVal vTaishoDate       対象日付
'*              : ByVal vTaishoDate_Disp  対象日付(表示用)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_SeisanKanri = False

    Set xParameterList = New ParameterList

    '===============================================================
    ' ③生産計画未入力 かつ 生産管理対象メニューデータをワークに登録
    '===============================================================
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画書] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[表示用年月日]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ分類1]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[ﾕｰｻﾞID]"						
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vTaishoDate, 10)             '年月日, varchar(10)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vTaishoDate_Disp, 20)        '表示用年月日, varchar(20)
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ISNULL(ISNULL([優先1ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD],[優先2ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD]),0)"
    xSql = xSql & ",CASE WHEN ? < [WK_ﾒﾆｭｰ].[新予約日] THEN [WK_ﾒﾆｭｰ].[ﾒﾆｭｰ名称] ELSE [WK_ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] END AS ﾒﾆｭｰ名称"
    Call xParameterList.AddVarchar(vTaishoDate, 10)             '年月日, varchar(10)

    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID, varchar(19)

	'== M_生産管理対象ﾒﾆｭｰ =====================================================
    xSql = xSql & " FROM [M_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"

    If (apblnTenpoMenuFlg) Then
    '＜店舗ﾒﾆｭｰ＞

	    '== M_店舗ﾒﾆｭｰ =====================================================
        xSql = xSql & " INNER JOIN [M_店舗ﾒﾆｭｰ] AS WK_ﾒﾆｭｰ"
        xSql = xSql & " ON  [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
        xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = [WK_ﾒﾆｭｰ].[店舗CD] "
        xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] "

 	    '== M_ﾒﾆｭｰ分類選択(優先1) =====================================================
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          企業CD "
        xSql = xSql & "         ,KeyCD AS 店舗CD "
        xSql = xSql & "         ,ﾒﾆｭｰCD "
        xSql = xSql & "         ,MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD "
        xSql = xSql & "     FROM M_ﾒﾆｭｰ分類選択 "
        xSql = xSql & "     WHERE ﾒﾆｭｰ分類区分 = 1 "
        xSql = xSql & "     AND   Key区分 = 1 "
        xSql = xSql & "     GROUP BY 企業CD "
        xSql = xSql & "             ,KeyCD "
        xSql = xSql & "             ,ﾒﾆｭｰCD "
        xSql = xSql & "     ) AS 優先1ﾒﾆｭｰ分類選択 "
        xSql = xSql & " ON  [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [優先1ﾒﾆｭｰ分類選択].[企業CD] "
        xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = [優先1ﾒﾆｭｰ分類選択].[店舗CD]"
        xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [優先1ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD]"

    Else
    '＜業態ﾒﾆｭｰ＞

	    '== M_ﾒﾆｭｰ =====================================================
        xSql = xSql & " INNER JOIN [M_ﾒﾆｭｰ] AS WK_ﾒﾆｭｰ"
        xSql = xSql & " ON  [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
        xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] "
        xSql = xSql & " AND [WK_ﾒﾆｭｰ].[業態CD] = ? "
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)

	    '== M_ﾒﾆｭｰ分類選択(優先1) =====================================================
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          企業CD "
        xSql = xSql & "         ,KeyCD AS 業態CD "
        xSql = xSql & "         ,ﾒﾆｭｰCD "
        xSql = xSql & "         ,MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD "
        xSql = xSql & "     FROM M_ﾒﾆｭｰ分類選択 "
        xSql = xSql & "     WHERE ﾒﾆｭｰ分類区分 = 1 "
        xSql = xSql & "     AND   Key区分 = 0 "
        xSql = xSql & "     GROUP BY 企業CD "
        xSql = xSql & "             ,KeyCD "
        xSql = xSql & "             ,ﾒﾆｭｰCD "
        xSql = xSql & "     ) AS 優先1ﾒﾆｭｰ分類選択 "
        xSql = xSql & " ON  [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [優先1ﾒﾆｭｰ分類選択].[企業CD] "
        xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [優先1ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND [優先1ﾒﾆｭｰ分類選択].[業態CD] = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)

    End If

	'== M_ﾒﾆｭｰ分類選択(優先2) =====================================================
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "          企業CD "
    xSql = xSql & "         ,KeyCD AS 業態CD "
    xSql = xSql & "         ,ﾒﾆｭｰCD "
    xSql = xSql & "         ,MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD "
    xSql = xSql & "     FROM M_ﾒﾆｭｰ分類選択 "
    xSql = xSql & "     WHERE ﾒﾆｭｰ分類区分 = 1 "
    xSql = xSql & "     AND   Key区分 = 2 "
    xSql = xSql & "     GROUP BY 企業CD "
    xSql = xSql & "             ,KeyCD "
    xSql = xSql & "             ,ﾒﾆｭｰCD "
    xSql = xSql & "     ) AS 優先2ﾒﾆｭｰ分類選択 "
    xSql = xSql & " ON  [M_生産管理対象ﾒﾆｭｰ].[企業CD] = [優先2ﾒﾆｭｰ分類選択].[企業CD] "
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [優先2ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [優先2ﾒﾆｭｰ分類選択].[業態CD] = ?"
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)

    xSql = xSql & " WHERE [M_生産管理対象ﾒﾆｭｰ].[企業CD] = ?"
    xSql = xSql & " AND   [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = ?"
    xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[予約日] <= ?"
    xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[終了日] >= ?"
   
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vTaishoDate, 10)             '年月日, varchar(10)
    Call xParameterList.AddVarchar(vTaishoDate, 10)             '年月日, varchar(10)
            
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [SVC_生産計画書] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SVC_生産計画書].[SESSIONID] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[作成日時] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[サーバー名] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[企業CD] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[店舗CD] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[年月日] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[企業CD] = [M_生産管理対象ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & " AND [SVC_生産計画書].[店舗CD] = [M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & " AND [SVC_生産計画書].[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vTaishoDate, 10)             '年月日, varchar(10)

   
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch③(kensakuAjax_preview.asp)")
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
    afInsertWork_SeisanKanri = True

End Function

Function afUpdateWork_RptDispConf()
'************************************************************************
'*  関数名      : Function afUpdateWork_RptDispConf
'*  機能概要    : 帳票時設定（企業名・店舗名）を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

    afUpdateWork_RptDispConf = False
    
    Set xParameterList = New ParameterList

	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVC_生産計画書", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
        
	xSql = ""
	xSql = xSql & "UPDATE SVC_生産計画書"
	xSql = xSql & "   SET 企業CDL   = " & xstrItemKigyoCD_L
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "  FROM SVC_生産計画書"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = ?"
	xSql = xSql & "   AND 作成日時  = ?"
	xSql = xSql & "   AND サーバー名 = ?"

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RptDispConf(kensakuAjax_preview.asp)")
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
    afUpdateWork_RptDispConf = True
    
End Function

Function afUpdateWork_KijiInfo()
'************************************************************************
'*  関数名      : Function afUpdateWork_KijiInfo
'*  機能概要    : 生地情報を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'*              : Rev 16.7.15   タイムアウトを2分に変更 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult


    afUpdateWork_KijiInfo = False
    
    Set xParameterList = New ParameterList
        
	xSql = ""
    xSql = xSql & "UPDATE [SVC_生産計画書] SET"
    xSql = xSql & " [生地CD] = TMP.[企業食材CD]"
    xSql = xSql & ",[生地名称] = TMP.[企業食材名称]"
    xSql = xSql & ",[使用数量] = TMP.[食材調理利用量]"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [SVC_生産計画書].[SESSIONID]"
    xSql = xSql & ",[SVC_生産計画書].[作成日時]"
    xSql = xSql & ",[SVC_生産計画書].[サーバー名]"
    xSql = xSql & ",[SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[SVC_生産計画書].[年月日]"
    xSql = xSql & ",[TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & ",[M_企業食材].[企業食材名称]"
    xSql = xSql & ",[TMP_レシピ展開_メニュー].[食材調理利用量]"
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [SVC_生産計画書].[SESSIONID]"
    xSql = xSql & ",[SVC_生産計画書].[作成日時]"
    xSql = xSql & ",[SVC_生産計画書].[サーバー名]"
    xSql = xSql & ",[SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[SVC_生産計画書].[年月日]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & ") AS ランク"
    xSql = xSql & " FROM [SVC_生産計画書]"
    xSql = xSql & " LEFT JOIN [TMP_レシピ展開_メニュー]"
    xSql = xSql & " ON [TMP_レシピ展開_メニュー].[企業CD] = [SVC_生産計画書].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [SVC_生産計画書].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[開始日] <= [SVC_生産計画書].[年月日]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[終了日] > [SVC_生産計画書].[年月日]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[階層番号] = 1"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[半製品区分] = 0"
    xSql = xSql & " LEFT JOIN [M_企業食材]"
    xSql = xSql & " ON [M_企業食材].[企業CD] = [TMP_レシピ展開_メニュー].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [TMP_レシピ展開_メニュー].[企業食材CD]"
    xSql = xSql & " WHERE [SVC_生産計画書].[SESSIONID] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[作成日時] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [MNT_生産管理ｺﾝﾄﾛｰﾙ]"
    xSql = xSql & " WHERE [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [MNT_生産管理ｺﾝﾄﾛｰﾙ].[生地用大分類CD] = [M_企業食材].[大分類CD]"
    xSql = xSql & ")"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [SVC_生産計画書].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [SVC_生産計画書].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [SVC_生産計画書].[サーバー名]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND TMP.[年月日] = [SVC_生産計画書].[年月日]"
    xSql = xSql & " AND TMP.ランク = 1"
    
    'タイムアウトを2分に
    xParameterList.CommandTimeout = 120
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_KijiInfo(kensakuAjax_preview.asp)")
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

    afUpdateWork_KijiInfo = True

    
End Function

Function afUpdateWork_KeisenFlg()
'************************************************************************
'*  関数名      : Function afUpdateWork_KeisenFlg
'*  機能概要    : 明細罫線出力ﾌﾗｸﾞを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'*              : Rev 16.5.24   No.15_021 生産管理追加対応(ベーカリー店舗内向け) 累計行を追加 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_KeisenFlg = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [SVC_生産計画書] SET"
	xSql = xSql & " [明細罫線出力ﾌﾗｸﾞ] = CASE WHEN TMP.明細カウント % 3 = 0 THEN 1 ELSE 0 END " 
	xSql = xSql & " FROM ( "
	xSql = xSql & " SELECT"
	xSql = xSql & "      SESSIONID"
	xSql = xSql & "      , 作成日時"
	xSql = xSql & "      , サーバー名"
	xSql = xSql & "      , 企業CD"
	xSql = xSql & "      , 店舗CD"
	xSql = xSql & "      , 年月日"
	xSql = xSql & "      , 生地CD"
	xSql = xSql & "      , ﾒﾆｭｰ分類1"
	xSql = xSql & "      ,[ﾒﾆｭｰCD]"
	xSql = xSql & "      , ROW_NUMBER() OVER (" 
	xSql = xSql & "         PARTITION BY SESSIONID"
	xSql = xSql & "                     , 作成日時"
	xSql = xSql & "                     , サーバー名"
	xSql = xSql & "                     , 企業CD"
	xSql = xSql & "                     , 店舗CD"
	xSql = xSql & "                     , 年月日"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [生地CD]"
	xSql = xSql & ",[ﾒﾆｭｰ分類1]"
	xSql = xSql & ",[ﾒﾆｭｰCD]"
	xSql = xSql & "         ) AS 明細カウント "
	xSql = xSql & "   FROM SVC_生産計画書"
	xSql = xSql & "   WHERE [SESSIONID] = ?"
	xSql = xSql & "   AND   [作成日時] = ?"
	xSql = xSql & "   AND   [サーバー名] = ?"
	xSql = xSql & "   AND   [ﾒﾆｭｰCD] <> ''"
	xSql = xSql & "   AND   [ﾒﾆｭｰCD] <> '0'"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

	xSql = xSql & " ) AS TMP"
	xSql = xSql & " WHERE TMP.SESSIONID = SVC_生産計画書.SESSIONID"
	xSql = xSql & " AND TMP.作成日時 = SVC_生産計画書.作成日時"
	xSql = xSql & " AND TMP.サーバー名 = SVC_生産計画書.サーバー名"
	xSql = xSql & " AND TMP.企業CD = SVC_生産計画書.企業CD"
	xSql = xSql & " AND TMP.店舗CD = SVC_生産計画書.店舗CD"
	xSql = xSql & " AND TMP.年月日 = SVC_生産計画書.年月日"
	xSql = xSql & " AND TMP.生地CD = SVC_生産計画書.生地CD"
	xSql = xSql & " AND TMP.ﾒﾆｭｰ分類1 = SVC_生産計画書.ﾒﾆｭｰ分類1"
	xSql = xSql & " AND TMP.ﾒﾆｭｰCD = SVC_生産計画書.ﾒﾆｭｰCD"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_KeisenFlg(kensakuAjax_preview.asp)")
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
    afUpdateWork_KeisenFlg = True
    
End Function

Function afGetRequireExpandRecipe(ByRef rRequireExpandRecipe)
'************************************************************************
'*  関数名      : Function afGetRequireExpandRecipe
'*  機能概要    : レシピ展開要否チェック
'*  引数        : ByRef rRequireExpandRecipe  : レシピ展開要否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetRequireExpandRecipe = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [SVC_生産計画書]"
    xSql = xSql & " WHERE [SVC_生産計画書].[SESSIONID] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[作成日時] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [SVC_生産計画書].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [SVC_生産計画書].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [SVC_生産計画書].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, ?)"
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)

    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"

    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [SVC_生産計画書].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [SVC_生産計画書].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetRequireExpandRecipe(kensakuAjax_preview.asp)")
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
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'*              : Rev 16.5.24   No.15_021 生産管理追加対応(ベーカリー店舗内向け) 累計行を追加 by 佐藤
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
    xSql = xSql & " [SVC_生産計画書].[SESSIONID]"
    xSql = xSql & ",[SVC_生産計画書].[作成日時]"
    xSql = xSql & ",[SVC_生産計画書].[企業CD]"
    xSql = xSql & ",0 AS [業態CD]"
    xSql = xSql & ",[SVC_生産計画書].[店舗CD]"
    xSql = xSql & ",[SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & ",0 AS [メニュー区分]"
    xSql = xSql & ",1 AS [事前登録フラグ]"
    xSql = xSql & " FROM [SVC_生産計画書]"
    xSql = xSql & " WHERE [SVC_生産計画書].[SESSIONID] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[作成日時] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[サーバー名] = ?"
    xSql = xSql & " AND [SVC_生産計画書].[ﾒﾆｭｰCD] <> '' "
    xSql = xSql & " AND [SVC_生産計画書].[ﾒﾆｭｰCD] <> '0' "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [SVC_生産計画書].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [SVC_生産計画書].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [SVC_生産計画書].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, ?)"
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & ")"    
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [SVC_生産計画書].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [SVC_生産計画書].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [SVC_生産計画書].[ﾒﾆｭｰCD]"
    xSql = xSql & ") "

    xSql = xSql & "GROUP BY "
    xSql = xSql & " [SVC_生産計画書].[SESSIONID]"
    xSql = xSql & ",[SVC_生産計画書].[作成日時]"
    xSql = xSql & ",[SVC_生産計画書].[企業CD]"
    xSql = xSql & ",[SVC_生産計画書].[店舗CD]"
    xSql = xSql & ",[SVC_生産計画書].[ﾒﾆｭｰCD]"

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
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xObjRecipe
    Dim xResult
    
    afExpandRecipe_Menu = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "【CreateObjectエラー】")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    
    xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngLogonKigyoCd, "", aplngTenpoCd, "")
    If err <> 0 Or xResult <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "【レシピ展開エラー】")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0
    
    afExpandRecipe_Menu = True
    
End Function

Function afGetJikantaiInfo()
'************************************************************************
'*  関数名      : Function afGetJikantaiInfo
'*  機能概要    : M_生産時間帯のデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xColIdx
    Dim xColCnt '対象時間帯のカウント
    Dim xIdx
    
       
    afGetJikantaiInfo = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "  時間帯1使用有無"
    xSql = xSql & " ,時間帯1名称"
    xSql = xSql & " ,時間帯2使用有無"
    xSql = xSql & " ,時間帯2名称"
    xSql = xSql & " ,時間帯3使用有無"
    xSql = xSql & " ,時間帯3名称"
    xSql = xSql & " ,時間帯4使用有無"
    xSql = xSql & " ,時間帯4名称"
    xSql = xSql & " ,時間帯5使用有無"
    xSql = xSql & " ,時間帯5名称"
    xSql = xSql & " ,時間帯6使用有無"
    xSql = xSql & " ,時間帯6名称"
    xSql = xSql & " ,時間帯7使用有無"
    xSql = xSql & " ,時間帯7名称"
    xSql = xSql & " ,時間帯8使用有無"
    xSql = xSql & " ,時間帯8名称"
    xSql = xSql & " ,時間帯9使用有無"
    xSql = xSql & " ,時間帯9名称"

    xSql = xSql & " FROM [M_生産時間帯] WITH(NOLOCK)"

    xSql = xSql & " WHERE  [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)

    xSql = xSql & " AND    [業態CD] IN (0,?) "
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)

    xSql = xSql & " AND    [店舗CD] IN (0,?)"
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)

    xSql = xSql & " ORDER BY [店舗CD] DESC,[業態CD] DESC"

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetJikantaiInfo(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

        Redim apJikanItem(P_CON_COL_RENAME,P_CON_JIKANTAI)
        xColIdx = 0
        xColCnt = 0

        For xIdx = 0 To P_CON_JIKANTAI

            apJikanItem(P_CON_COL_KBN,xIdx) = xDBResult.RecordTbl(xColIdx,0)        '区分
            apJikanItem(P_CON_COL_NM,xIdx) = xDBResult.RecordTbl(xColIdx + 1,0)     '名称

            If (Clng(xDBResult.RecordTbl(xColIdx,0)) = 1) Then
            '時間帯名設定あり
                xColCnt = xColCnt + 1
                apJikanItem(P_CON_COL_RENAME,xIdx) = xColCnt                        'AS用の番号
            Else
            '時間帯名設定なし
                apJikanItem(P_CON_COL_RENAME,xIdx) = 0                              'AS用の番号
            End If

            xColIdx = xColIdx + 2
        Next

        aplngJikanCnt = xColCnt

    Case SQL_DATA_NONE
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


    Set xParameterList = Nothing
    
    afGetJikantaiInfo = True
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 帳票表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xMaxCnt
    Dim xPdfType

    afGetWorkDataList = False
    
    '--------------------------------------------------------
    ' 使用生産時間帯情報を取得
    '--------------------------------------------------------
    If Not afGetJikantaiInfo() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 該当データの存在チェック
    '--------------------------------------------------------
    Set xParameterList = New ParameterList

    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [SVC_生産計画書] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If (CLng(xDBResult.FirstData) = 0) Then
           aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            Set xParameterList = Nothing
           Exit Function
        End If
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
    
    '
    '--------------------------------------------------------
    ' ワークテーブルから、帳票出力用のデータを抽出
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVC_生産計画書].[企業CD]"          
    xSql = xSql & ",[SVC_生産計画書].[企業CDL]"          
    xSql = xSql & ",[SVC_生産計画書].[企業名称L]"         
    xSql = xSql & ",[SVC_生産計画書].[企業名称R]"     
    xSql = xSql & ",[SVC_生産計画書].[店舗CD]"         
    xSql = xSql & ",[SVC_生産計画書].[店舗名称]"         
    xSql = xSql & ",[SVC_生産計画書].[表示用年月日]"         
    xSql = xSql & ",[SVC_生産計画書].[生地名称]"   
    xSql = xSql & ",[SVC_生産計画書].[ﾒﾆｭｰ名称]"                   
    xSql = xSql & ",[SVC_生産計画書].[使用数量]"                 
    For xIdx = 0 To Ubound(apJikanItem, 2)
        If (Clng(apJikanItem(P_CON_COL_KBN,xIdx)) = 1) Then
            xSql = xSql & ",'" & apJikanItem(P_CON_COL_NM,xIdx) & "' AS 時間帯名" &  apJikanItem(P_CON_COL_RENAME,xIdx)
            xSql = xSql & ",[SVC_生産計画書].[時間帯" & xIdx + 1 & "生産数] AS 生産数" &  apJikanItem(P_CON_COL_RENAME,xIdx)
            xSql = xSql & ",[SVC_生産計画書].[時間帯" & xIdx + 1 & "鉄板数] AS 鉄板数" &  apJikanItem(P_CON_COL_RENAME,xIdx)
        End If
    Next


    'レポートパターン取得
    If (aplngJikanCnt <= P_CON_RPT_5) Then
        xMaxCnt = P_CON_RPT_5
        xPdfType = "tcr030_1.xml"
    ElseIf (aplngJikanCnt <= P_CON_RPT_7) Then
        xMaxCnt = P_CON_RPT_7
        xPdfType = "tcr030_2.xml"
    Else 
        xMaxCnt = P_CON_RPT_9
        xPdfType = "tcr030_3.xml"
    End If

    '空項目セット
    For xIdx = aplngJikanCnt + 1 To xMaxCnt
        xSql = xSql & ",'' AS 時間帯名" &  xIdx
        xSql = xSql & ",'' AS 生産数" &  xIdx
        xSql = xSql & ",'' AS 鉄板数" &  xIdx
    Next

    xSql = xSql & ",[SVC_生産計画書].[持込み数]"                 
    xSql = xSql & ",[SVC_生産計画書].[持出し数]"                 
    xSql = xSql & ",[SVC_生産計画書].[店内生産数]"                 
    xSql = xSql & ",[SVC_生産計画書].[合計数]"                 
    xSql = xSql & ",[SVC_生産計画書].[明細罫線出力ﾌﾗｸﾞ]"                 

    xSql = xSql & ",[MNT_生産管理ｺﾝﾄﾛｰﾙ].[ﾒﾆｭｰ廃棄理由名称1]"                 
    xSql = xSql & ",[MNT_生産管理ｺﾝﾄﾛｰﾙ].[ﾒﾆｭｰ廃棄理由名称2]"                 
    xSql = xSql & ",[MNT_生産管理ｺﾝﾄﾛｰﾙ].[ﾒﾆｭｰ廃棄理由名称3]"
                    
	xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,SVC_生産計画書.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVC_生産計画書.店舗CD), 4) + SVC_生産計画書.年月日 AS 改ページキー "

    xSql = xSql & " FROM [SVC_生産計画書] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [MNT_生産管理ｺﾝﾄﾛｰﾙ]"
    xSql = xSql & " ON [SVC_生産計画書].[企業CD] = [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD]"

    xSql = xSql & " WHERE [SVC_生産計画書].[SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [SVC_生産計画書].[作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [SVC_生産計画書].[サーバー名] = '" & apstrServerName & "'"
    xSql = xSql & " ORDER BY [SVC_生産計画書].[年月日], [SVC_生産計画書].[生地CD], [SVC_生産計画書].[ﾒﾆｭｰ分類1], [SVC_生産計画書].[ﾒﾆｭｰCD]"

    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    If Not(afOpenReport(xSql,xPdfType)) Then
        Exit Function
    End If
    

    afGetWorkDataList = True
    
End Function

Function afOpenReport(ByVal vSql, ByVal vPdfType)
'************************************************************************
'*  関数名      : Function afOpenReport
'*  機能概要    : PDF表示
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xWhichRpt
    Dim xobjSvfAccessor   

    afOpenReport = False

    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor

    xobjSvfAccessor.pLayoutFileName = vPdfType
    xobjSvfAccessor.pSql = vSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = Clng(Request.QueryString("cboReport"))

    Call csOutputLogDebug("afOpenReport(kensakuAjax_preview.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, agblnDebugMode)
    Set xobjSvfAccessor = Nothing

    If apstrPdfName = "" Then
        '出力エラー
        aplngResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    End If

    afOpenReport = True

End Function

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case P_CON_RESULT_CODE_SEISAN_DATA_NONE
        xMessage = "対象期間内で生産計画入力データはありませんでした。"
    Case P_CON_RESULT_CODE_MENU_DATA_NONE
        xMessage = "メニューマスタが存在しません。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001

    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strMessage"       : "<% Response.Write xMessage %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
