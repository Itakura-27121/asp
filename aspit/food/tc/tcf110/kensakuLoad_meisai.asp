<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf110/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim aplngSearchTenpoCodeFrom  '検索条件:店舗ｺｰﾄﾞFrom
    Dim aplngSearchTenpoCodeTo    '検索条件:店舗ｺｰﾄﾞTo
    Dim apstrSearchTenpoName      '検索条件:店舗名称
    Dim aplngSearchExposeKubun    '検索条件:公開区分
    Dim aplngRecipeKubun          'レシピ区分
    Dim apblnIsFirstSearch        '初回検索フラグ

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
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStrNullToDefault("strSourceId", "")
    apstrMenuNewReserveDate     = apRequestDataMap.GetStr("hidMenuNewReserveDate")

    aplngSearchTenpoCodeFrom    = apRequestDataMap.GetLng("idTenpoCodeFrom", 0)
    aplngSearchTenpoCodeTo      = apRequestDataMap.GetLng("idTenpoCodeTo", 0)
    apstrSearchTenpoName        = apRequestDataMap.GetStrNullToDefault("idTenpoName", "")
    aplngSearchExposeKubun      = apRequestDataMap.GetLng("lngExposeSetteiMethod", P_CON_EXPOSE_SETTEI_METHOD_ALL)
    aplngExposeStatus           = apRequestDataMap.GetLng("hidExposeStatus", P_CON_EXPOSE_STATUS_NOT_EXPOSE)

    apblnIsFirstSearch         = apRequestDataMap.GetBool("blnIsFirstSearch")
    
    'POST値
    apstrChouriKouteihyoId      = apRequestDataMap.GetStrNullToDefault("hidChouriKouteihyoId", "")                  '調理工程表ID
    aplngChouriKouteiKubun      = apRequestDataMap.GetLng("hidChouriKouteiKubun", P_CON_CHOURI_KOUTEI_KUBUN_ERROR)  '調理工程表区分
    aplngGyotaiCode             = apRequestDataMap.GetLng("hidGyotaiCode", 0)                                       '業態CD
    aplngNewOldKubun            = apRequestDataMap.GetLng("hidNewOldKubun", P_CON_NEW_OLD_KUBUN_ERROR)              '新旧区分
    apstrMenuCd                 = apRequestDataMap.GetStrNullToDefault("hidMenuCd", "")                             'ﾒﾆｭｰCD

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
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
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    If apstrSourceId = "" Then
        
        '--------------------------------------------------------
        ' レシピ区分を取得
        '--------------------------------------------------------
        If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then '調理工程区分:業態
            If Not afGetRecipeKubun Then
                Exit Sub
            End If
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
        ' 非公開区分を更新
        '--------------------------------------------------------
        If aplngExposeStatus <> P_CON_EXPOSE_STATUS_NOT_EXPOSE Then '公開ステータス <> 未公開の場合
            If Not afUpdateWork_ExposeKubun() Then
                Exit Sub
            End If
        End If

        '--------------------------------------------------------
        ' 選択外の非公開区分を削除
        '--------------------------------------------------------
        If aplngSearchExposeKubun <> P_CON_EXPOSE_SETTEI_METHOD_ALL Then '公開区分 <> 全ての場合
            If Not afDeleteWork_ExposeKubun() Then
                Exit Sub
            End If
        End If
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
End Sub

Function afGetRecipeKubun()
'************************************************************************
'*  関数名      : Function afGetRecipeKubun
'*  機能概要    : レシピ区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetRecipeKubun = False
    
    Set xParameterList = New ParameterList
    xSql = xSql & "SELECT DISTINCT "
    xSql = xSql & "  TOP 1 ﾚｼﾋﾟ区分 "
    xSql = xSql & "FROM M_ﾚｼﾋﾟ WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 業態CD = ? "
    xSql = xSql & "  AND ﾒﾆｭｰCD = ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  ﾚｼﾋﾟ区分 DESC "
    Call xParameterList.AddNumeric(CLng(aplngLogonKigyoCd), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(CLng(aplngGyotaiCode), 4, 0)     '業態CD
    Call xParameterList.AddVarchar(apstrMenuCd, 20)                 'ﾒﾆｭｰｺｰﾄﾞ

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetRecipeKubun(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngRecipeKubun = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
        aplngRecipeKubun = P_CON_RECIPE_KUBUN_GYOTAI_TENPO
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

    afGetRecipeKubun = True

End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WC_調理工程表公開先設定] "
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
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""        
    xSql = xSql & "INSERT INTO [WC_調理工程表公開先設定] "
    xSql = xSql & "( [SESSIONID]"
    xSql = xSql & "  ,[作成日時]"
    xSql = xSql & "  ,[サーバー名]"
    xSql = xSql & "  , [調理工程表ID] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [店舗名称] "
    xSql = xSql & "  , [非公開区分] "
    xSql = xSql & "  , [店舗独自の調理工程表存在区分] "
    xSql = xSql & "  , [店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分] "
    xSql = xSql & "  , [店舗派生履歴ﾃﾞｰﾀ存在区分] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    xSql = xSql & ",? AS [調理工程表ID] "
    xSql = xSql & ",? AS [企業CD] "    
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)
    Call xParameterList.AddNumeric(CLng(aplngLogonKigyoCd), 8, 0)   '企業CD
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [店舗名称] "
    xSql = xSql & "  , [非公開区分] "
    xSql = xSql & "  , [店舗独自の調理工程表存在区分] "
    xSql = xSql & "  , [店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分] "
    xSql = xSql & "  , [店舗派生履歴ﾃﾞｰﾀ存在区分] "
    xSql = xSql & "  FROM ( "

    If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then
        If aplngRecipeKubun = P_CON_RECIPE_KUBUN_GYOTAI Then
        '業態
            xSql = xSql & "SELECT M_店舗.店舗CD "
            xSql = xSql & "     , M_店舗.店舗名称 "
            xSql = xSql & "     , CASE WHEN EXISTS (SELECT C_調理工程表非公開店舗.店舗CD FROM C_調理工程表非公開店舗 WHERE C_調理工程表非公開店舗.調理工程表ID= ? "
            xSql = xSql & "         AND C_調理工程表非公開店舗.店舗CD=M_店舗.店舗CD ) THEN 1 ELSE 0 END AS 非公開区分 "
            Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)

            xSql = xSql & "     , 0 店舗独自の調理工程表存在区分 "
            xSql = xSql & "     , 0 店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分 "
            xSql = xSql & "     , 0 店舗派生履歴ﾃﾞｰﾀ存在区分 "
            xSql = xSql & "  FROM M_店舗 WITH(NOLOCK) "
            xSql = xSql & "  LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
            xSql = xSql & "    ON M_店舗詳細.企業CD = M_店舗.企業CD "
            xSql = xSql & "   AND M_店舗詳細.店舗CD = M_店舗.店舗CD "
            xSql = xSql & " WHERE M_店舗.企業CD = ? "
            Call xParameterList.AddNumeric(CLng(aplngLogonKigyoCd), 8, 0)   '企業CD
            xSql = xSql & "   AND M_店舗.業態CD = ? "
            Call xParameterList.AddNumeric(aplngGyotaiCode, 4, 0)   '業態CD:Numeric(4, 0)
            xSql = xSql & "   AND M_店舗.店舗区分 = ? "
            Call xParameterList.AddNumeric(G_CON_TENPO_KBN_TENPO, 1, 0)   '店舗区分・店舗:Numeric(1, 0)
            xSql = xSql & "   AND NOT EXISTS (SELECT * FROM M_店舗ﾒﾆｭｰ WHERE 企業CD=M_店舗.企業CD AND 店舗CD=M_店舗.店舗CD) "

        Else
            '業態店舗
            xSql = xSql & "  SELECT M_店舗.店舗CD "
            xSql = xSql & "     , M_店舗.店舗名称 "
            xSql = xSql & "     , CASE WHEN EXISTS (SELECT C_調理工程表非公開店舗.店舗CD FROM C_調理工程表非公開店舗 WHERE C_調理工程表非公開店舗.調理工程表ID= ? "
            xSql = xSql & "         AND C_調理工程表非公開店舗.店舗CD=M_店舗.店舗CD ) THEN 1 ELSE 0 END AS 非公開区分 "
            Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)

            xSql = xSql & "     , CASE WHEN EXISTS (SELECT C_調理工程表.調理工程表ID FROM C_調理工程表 WHERE C_調理工程表.企業CD = M_店舗.企業CD "
            xSql = xSql & "         AND C_調理工程表.店舗CD = M_店舗.店舗CD "
            xSql = xSql & "         AND C_調理工程表.ﾒﾆｭｰCD= ? "
            xSql = xSql & "         AND C_調理工程表.新旧区分= ?) THEN 1 ELSE 0 END AS 店舗独自の調理工程表存在区分 "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)      'ﾒﾆｭｰCD:Varchar(20)
            Call xParameterList.AddNumeric(CLng(aplngNewOldKubun), 1, 0)   '新旧区分:Numeric(1,0)

            xSql = xSql & "     , CASE WHEN EXISTS (SELECT M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ WHERE M_店舗ﾒﾆｭｰ.企業CD = M_店舗.企業CD "
            xSql = xSql & "         AND M_店舗ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD "
            xSql = xSql & "         AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = ? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)      'ﾒﾆｭｰCD:Varchar(20)
            If aplngNewOldKubun = P_CON_NEW_OLD_KUBUN_NEW Then
                xSql = xSql & "     AND M_店舗ﾒﾆｭｰ.新予約日 = ? "
                Call xParameterList.AddVarchar(apstrMenuNewReserveDate, 10)      '新予約日:Varchar(10)
            End If
            xSql = xSql & "       ) THEN 1 ELSE 0 END AS 店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分 "


            xSql = xSql & "     , CASE WHEN EXISTS (SELECT C_履歴_調理工程表.個別店舗用店舗CD FROM C_履歴_調理工程表 WHERE C_履歴_調理工程表.企業CD=M_店舗.企業CD "
            xSql = xSql & "         AND C_履歴_調理工程表.個別店舗用店舗CD=M_店舗.店舗CD "
            xSql = xSql & "         AND C_履歴_調理工程表.調理工程表ID= ?) THEN 1 ELSE 0 END AS 店舗派生履歴ﾃﾞｰﾀ存在区分 "
            Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)

            xSql = xSql & "  FROM M_店舗 WITH(NOLOCK) "
            xSql = xSql & "  LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
            xSql = xSql & "    ON M_店舗詳細.企業CD = M_店舗.企業CD "
            xSql = xSql & "   AND M_店舗詳細.店舗CD = M_店舗.店舗CD "
            xSql = xSql & " WHERE M_店舗.企業CD = ? "
            Call xParameterList.AddNumeric(CLng(aplngLogonKigyoCd), 8, 0)   '企業CD
            xSql = xSql & "   AND M_店舗.業態CD = ? "
            Call xParameterList.AddNumeric(aplngGyotaiCode, 4, 0)   '業態CD:Numeric(4, 0)
            xSql = xSql & "   AND M_店舗.店舗区分 = ? "
            Call xParameterList.AddNumeric(G_CON_TENPO_KBN_TENPO, 1, 0)   '店舗区分・店舗:Numeric(1, 0)
            xSql = xSql & "   AND ( "
            xSql = xSql & "     NOT EXISTS ( "
            xSql = xSql & "       SELECT * "
            xSql = xSql & "       FROM M_店舗ﾒﾆｭｰ "
            xSql = xSql & "       WHERE 企業CD = M_店舗.企業CD "
            xSql = xSql & "         AND 店舗CD = M_店舗.店舗CD "
            xSql = xSql & "     ) "
    
            xSql = xSql & "     OR EXISTS ( "
            xSql = xSql & "       SELECT * "
            xSql = xSql & "       FROM M_店舗ﾒﾆｭｰ "
            xSql = xSql & "       WHERE 企業CD = M_店舗.企業CD "
            xSql = xSql & "         AND 店舗CD = M_店舗.店舗CD "
            xSql = xSql & "         AND ﾒﾆｭｰCD = ? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)      'ﾒﾆｭｰCD:Varchar(20)
            If aplngNewOldKubun = P_CON_NEW_OLD_KUBUN_NEW Then
                xSql = xSql & "     AND 新予約日 = ? "
                Call xParameterList.AddVarchar(apstrMenuNewReserveDate, 10)      '新予約日:Varchar(10)
            End If
            xSql = xSql & "     ) "

            xSql = xSql & "   ) "
        End If
    Else
    
        '半製品
        xSql = xSql & "SELECT "
        xSql = xSql & "  M_店舗.店舗CD "
        xSql = xSql & "  , M_店舗.店舗名称 "

        xSql = xSql & "     , CASE WHEN EXISTS (SELECT C_調理工程表非公開店舗.店舗CD FROM C_調理工程表非公開店舗 WHERE C_調理工程表非公開店舗.調理工程表ID= ? "
        xSql = xSql & "         AND C_調理工程表非公開店舗.店舗CD=M_店舗.店舗CD ) THEN 1 ELSE 0 END AS 非公開区分 "
        Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)

        xSql = xSql & "  , 0 店舗独自の調理工程表存在区分 "

        xSql = xSql & "     , CASE WHEN EXISTS (SELECT M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD FROM M_店舗ﾚｼﾋﾟ WHERE M_店舗ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
        xSql = xSql & "         AND M_店舗ﾚｼﾋﾟ.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "         AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = ? "
        xSql = xSql & "         AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 1) THEN 1 ELSE 0 END AS 店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分 "
        Call xParameterList.AddVarchar(apstrMenuCd, 20)      'ﾒﾆｭｰCD:Varchar(20)

        xSql = xSql & "     , CASE WHEN EXISTS (SELECT C_履歴_調理工程表.個別店舗用店舗CD FROM C_履歴_調理工程表 WHERE C_履歴_調理工程表.企業CD=M_店舗.企業CD "
        xSql = xSql & "         AND C_履歴_調理工程表.個別店舗用店舗CD=M_店舗.店舗CD "
        xSql = xSql & "         AND C_履歴_調理工程表.調理工程表ID= ?) THEN 1 ELSE 0 END AS 店舗派生履歴ﾃﾞｰﾀ存在区分 "
        Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)
        xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "
        xSql = xSql & "  LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
        xSql = xSql & "    ON M_店舗詳細.企業CD = M_店舗.企業CD "
        xSql = xSql & "   AND M_店舗詳細.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "WHERE "
        xSql = xSql & "  M_店舗.企業CD = ? "
        Call xParameterList.AddNumeric(CLng(aplngLogonKigyoCd), 8, 0)   '企業CD
        xSql = xSql & "   AND M_店舗.店舗区分 IN (?, ?) "
        Call xParameterList.AddNumeric(G_CON_TENPO_KBN_TENPO, 1, 0)          '店舗区分・店舗:Numeric(1, 0)
        Call xParameterList.AddNumeric(G_CON_TENPO_KBN_TENPO_HAISOU, 1, 0)   '店舗区分・配送:Numeric(1, 0)

    End If
    xSql = xSql & "   AND M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 >= ? "
    Call xParameterList.AddVarchar(cfFormatDateYMD(apstrWorkCreateDate), 10)  'システム日付:Varchar(10, 0)

    If Not aplngSearchTenpoCodeFrom = 0 Then
        xSql = xSql & "   AND M_店舗.店舗CD >= ? "
        Call xParameterList.AddNumeric(CLng(aplngSearchTenpoCodeFrom), 4, 0)   '店舗CD
    End If
    If Not aplngSearchTenpoCodeTo = 0 Then
        xSql = xSql & "   AND M_店舗.店舗CD <= ? "
        Call xParameterList.AddNumeric(CLng(aplngSearchTenpoCodeTo), 4, 0)   '店舗CD
    End If
    If Not apstrSearchTenpoName = "" Then
        xSql = xSql & "   AND M_店舗.店舗名称 LIKE ? "
        Call xParameterList.AddVarchar("%" & apstrSearchTenpoName & "%", 32)      '店舗名称:Varchar(32)
    End If

    xSql = xSql & "   ) AS TMP_調理工程表公開先設定 "

    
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


Function afUpdateWork_ExposeKubun()
'************************************************************************
'*  関数名      : Function afUpdateWork_ExposeKubun
'*  機能概要    : 非公開区分を更新
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_ExposeKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表公開先設定] SET"
    xSql = xSql & "[非公開区分] = 1 "
    xSql = xSql & "FROM WC_調理工程表公開先設定 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  SESSIONID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & "  AND 店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分 = 1 "
    xSql = xSql & "  AND 店舗派生履歴ﾃﾞｰﾀ存在区分 = 0 "



    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_ExposeKubun(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_ExposeKubun = True
    Case Else
        'SQL_NG
        afUpdateWork_ExposeKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWork_ExposeKubun()
'************************************************************************
'*  関数名      : Function afDeleteWork_ExposeKubun
'*  機能概要    : 選択外の非公開区分を削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_ExposeKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WC_調理工程表公開先設定] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                  'サーバー名, varchar(20)
    If aplngSearchExposeKubun = P_CON_EXPOSE_SETTEI_METHOD_EXPOSE Then
        xSql = xSql & " AND ( [非公開区分] = ? OR [店舗独自の調理工程表存在区分] = 1 ) "
        Call xParameterList.AddNumeric(P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE, 1, 0)   '公開区分:Numeric(1,0)
    ElseIf aplngSearchExposeKubun = P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE Then
        xSql = xSql & " AND ( [非公開区分] = ? AND [店舗独自の調理工程表存在区分] = 0 ) "
        Call xParameterList.AddNumeric(P_CON_EXPOSE_SETTEI_METHOD_EXPOSE, 1, 0)       '公開区分:Numeric(1,0)
    End If


    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_ExposeKubun(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_ExposeKubun = True
    Case Else
        'SQL_NG
        afDeleteWork_ExposeKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_meisai.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xlngMeisaiTenpoCode
    Dim xlngExposeKubun
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngMeisaiTenpoCode     = apRequestDataMap.GetLng("hidMeisaiTenpoCode_" & vIdx, 0)
    xlngExposeKubun         = apRequestDataMap.GetLng("lngExposeSetteiMethodMeisai_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表公開先設定] SET"
    xSql = xSql & "[非公開区分] = ?"
    Call xParameterList.AddNumeric(xlngExposeKubun, 1, 0)    '非公開区分, numeric(1, 0)

    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngMeisaiTenpoCode, 4, 0)     '店舗CD, numeric(4, 0)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_meisai.asp)")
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


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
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
    xSql = xSql & " FROM [WC_調理工程表公開先設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)

        If aplngDataCount = 0 Then
            If apblnIsFirstSearch Then
                aplngResultCode = P_CON_RESULT_CODE_EXPOSE_TENPO_NONE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            End If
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
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [調理工程表ID] "                        '0
    xSql = xSql & "  , [企業CD] "                            '1
    xSql = xSql & "  , [店舗CD] "                            '2
    xSql = xSql & "  , [店舗名称] "                          '3
    xSql = xSql & "  , [非公開区分] "                        '4
    xSql = xSql & "  , [店舗独自の調理工程表存在区分] "      '5
    xSql = xSql & "  , [店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分] "              '6
    xSql = xSql & "  , [店舗派生履歴ﾃﾞｰﾀ存在区分] "          '7
    xSql = xSql & "  , [行番号] "                            '8
    xSql = xSql & " FROM (SELECT * "
    xSql = xSql & "         , ROW_NUMBER() OVER (ORDER BY 店舗CD ) AS 行番号 "
    xSql = xSql & "     FROM [WC_調理工程表公開先設定] WITH(NOLOCK)"
    xSql = xSql & "     WHERE [SESSIONID] = ?"
    xSql = xSql & "       AND [作成日時] = ?"
    xSql = xSql & "       AND [サーバー名] = ? ) AS TMP_調理工程表公開先設定 "
    xSql = xSql & " WHERE [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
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
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時

        'ページ遷移時
        %><div id="divResult_MeisaiSearch"><%
            Call asCreateHtml_MeisaiSearch_Result()
        %></div><%
    Else
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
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
%>
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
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
        （<% cwStr(aplngDataCount) %>件）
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
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="130px">設定</td>
    <td class="cell_header cell_center" width="70px">店舗コード</td>
    <td class="cell_header cell_center" width="220px">店舗名称</td>
    <%If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then %>
        <td class="cell_header cell_center" width="220px">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCF110_Tenpo_Dokuji_ChouriKouteihyo_Umu')" >店舗独自の調理工程表有無</span></td>
        <td class="cell_header cell_center" width="220px">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCF110_Tenpo_Menu_Sonzai_Umu')" >店舗ﾒﾆｭｰの存在有無</span></td>
    <%Else %>
        <td class="cell_header cell_center" width="220px">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCF110_Tenpo_Recipe_Sonzai_Umu')" >店舗ﾚｼﾋﾟの存在有無</span></td>
    <%End If %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Const IDX_CHOURI_KOUTEIHYO_ID                       = 0
    Const IDX_KIGYO_CODE                                = 1
    Const IDX_TENPO_CODE                                = 2
    Const IDX_TENPO_NAME                                = 3
    Const IDX_NOT_EXPOSE_KUBUN                          = 4
    Const IDX_TENPO_DOKUJI_TYOURIKOUTEIHYO_EXIST_KUBUN  = 5
    Const IDX_TENPO_MENU_RECIPE_EXIST_KUBUN             = 6
    Const IDX_TENPO_HASEI_RIREKI_DATA_EXIST_KUBUN       = 7
    Const IDX_ROW_NUMBER                                = 8

    Dim xTenpoDokujiExistFlg
    'xKubun = apMeisaiDBResult.RecordTbl(IDX_PROTOTYPE_KUBUN, vIdx)

    Dim xExposeDisable
    Dim xExposeChecked
    Dim xNotExposeChecked
    xExposeDisable = ""
    xExposeChecked = ""
    xNotExposeChecked =""
    xTenpoDokujiExistFlg = (CLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_DOKUJI_TYOURIKOUTEIHYO_EXIST_KUBUN, vIdx)) = 0)
    '公開/非公開ボタン非活性判断
    If Not xTenpoDokujiExistFlg Then
        xExposeDisable = " disabled "
    End If

    If CLng(apMeisaiDBResult.RecordTbl(IDX_NOT_EXPOSE_KUBUN, vIdx)) = 0 And xTenpoDokujiExistFlg Then
         xExposeChecked = " checked "
    Else
        xNotExposeChecked =" checked "
    End If
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <div id="idExposeSetteiMethodMeisai_<%cwStr(vIdx) %>" class="left">
            <label for="lngExposeSetteiMethodMeisai_<%cwStr(vIdx)%>_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_EXPOSE) %>">
                <input type="radio" name="lngExposeSetteiMethodMeisai_<%cwStr(vIdx)%>"
                    id="lngExposeSetteiMethodMeisai_<%cwStr(vIdx)%>_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_EXPOSE) %>"
                    value="<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_EXPOSE) %>"
                    <%cwStr(xExposeDisable) %> <%cwStr(xExposeChecked) %>
                    />公開
            </label>
            <label for="lngExposeSetteiMethodMeisai_<%cwStr(vIdx)%>_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE) %>">
                <input type="radio" name="lngExposeSetteiMethodMeisai_<%cwStr(vIdx)%>"
                    id="lngExposeSetteiMethodMeisai_<%cwStr(vIdx)%>_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE) %>"
                    value="<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE) %>"
                    <%cwStr(xExposeDisable) %> <%cwStr(xNotExposeChecked) %>
                    />非公開
            </label>
        </div>
    </td>
    <td class="cell_field cell_right">
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>
        <input type="hidden" id="hidMeisaiTenpoCode_<%cwStr(vIdx) %>" value="<%cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left">
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx)) %>
    </td>    
    <%If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then %>
        <td class="cell_field cell_center">
            <%If Not xTenpoDokujiExistFlg Then %>
                有
            <%End If %>
        </td>
    <%End If%>
    <td class="cell_field cell_center">
        <%If CLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_MENU_RECIPE_EXIST_KUBUN, vIdx)) <> 0 Then %>
            有
        <%End If %>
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
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
