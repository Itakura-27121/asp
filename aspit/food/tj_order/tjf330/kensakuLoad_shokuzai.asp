<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tjf330/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_shokuzai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngDisplayCount           = apRequestDataMap.GetLng("hidDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrWorkCreateDate_S       = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate_S", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")

    If apblnIsShiire Then
        apstrKigyoCode              = apRequestDataMap.GetStr("hidstrKigyoCd")
    Else
        apstrShiiresakiCode         = apRequestDataMap.GetStr("hidstrShiiresakiCd")
    End If
    aplngRecordNum              = apRequestDataMap.GetStr("hidSelectRecordNum")

    aplngEntryType              = apRequestDataMap.GetLng("hidEntryType", P_CON_ENTRY_TYPE_ALL)
    aplngIraiDayShitei          = apRequestDataMap.GetLng("hidIraiDayShitei", P_CON_DATE_SHITEI_MULTIPLE)
    aplngKaitouKigenShitei      = apRequestDataMap.GetLng("hidKaitouKigenShitei", P_CON_DATE_SHITEI_MULTIPLE)
    aplngTargetShitei           = apRequestDataMap.GetLng("hidTargetShitei", P_CON_TARGET_SHORI_NOT_COMPLETE)
    
    apdateIraiDayDateFrom       = apRequestDataMap.GetStr("hiddateIraiDayDateFrom")
    apdateIraiDayDateTo         = apRequestDataMap.GetStr("hiddateIraiDayDateTo")
    apdateKaitouKigenDateFrom   = apRequestDataMap.GetStr("hiddateKaitouKigenDateFrom")
    apdateKaitouKigenDateTo     = apRequestDataMap.GetStr("hiddateKaitouKigenDateTo")

    aplngKigyoShokuzaiCodeMethod    = apRequestDataMap.GetLng("hidKigyoShokuzaiCodeMethod", P_CON_TARGET_SHORI_NOT_COMPLETE)
    apstrKigyoShokuzaiCodeFrom      = apRequestDataMap.GetStr("hidKigyoShokuzaiCodeFrom")
    apstrKigyoShokuzaiCodeTo        = apRequestDataMap.GetStr("hidKigyoShokuzaiCodeTo")
    apstrKigyoShokuzaiCode          = apRequestDataMap.GetStr("hidKigyoShokuzaiCode")
    apstrKigyoShokuzaiName          = apRequestDataMap.GetStr("hidKigyoShokuzaiName")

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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************

    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apstrSourceId = "" Then
    
        '--------------------------------------------------------
        ' レコード件数が「P_CON_MAX_RECORD_NUMBER」より多いかチェック
        '--------------------------------------------------------
        If CLng(aplngRecordNum) > P_CON_MAX_RECORD_NUMBER Then
            aplngResultCode = P_CON_RESULT_MAX_RECORD_NUMBER_OVER
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 企業略称取得
        '--------------------------------------------------------
        If apblnIsShiire Then
            If apstrKigyoCode = "" Or apstrKigyoCode = "0" Then
                apstrKigyoName = "全ての企業"
            Else
                apstrKigyoName = afSelectKigyoShortName(apstrKigyoCode)
            End If
        Else
            If apstrShiiresakiCode = "" Or apstrShiiresakiCode = "0" Then
                apstrShiiresakiName = "全ての仕入先"
            Else
                apstrShiiresakiName = afSelectShiiresakiShortName(apstrShiiresakiCode)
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

    End If

    '--------------------------------------------------------
    ' 回答区分取得
    '--------------------------------------------------------
    If apblnIsShiire Then
        If Not afSelectMTourokuMitsumoriIraiKaitou(apstrKigyoCode, aplngLogonShiiresakiCd) Then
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


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WJ_食材登録依頼一覧 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_S, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_shokuzai.asp)")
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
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
    xSql = xSql & "INSERT INTO WJ_食材登録依頼一覧( "
    xSql = xSql & "  SESSIONID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , ID "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 仕入先CD "
    xSql = xSql & "  , 企業食材CD "
    xSql = xSql & "  , 企業食材名称 "
    xSql = xSql & "  , 企業食材ｶﾅ名称 "
    xSql = xSql & "  , 規格 "
    xSql = xSql & "  , 依頼日 "
    xSql = xSql & "  , 発注単位CD "
    xSql = xSql & "  , 発注単位 "
    xSql = xSql & "  , メーカー名 "
    xSql = xSql & "  , 大分類CD "
    xSql = xSql & "  , 大分類名 "
    xSql = xSql & "  , 本部単価 "
    xSql = xSql & "  , 店舗単価 "
    xSql = xSql & "  , 依頼取消フラグ "
    xSql = xSql & "  , 回答区分CD "
    xSql = xSql & "  , 回答区分名称 "
    xSql = xSql & "  , コメント必須フラグ "
    xSql = xSql & "  , 仕入先コメント "
    xSql = xSql & "  , 企業コメント "
    xSql = xSql & "  , 依頼取消区分 "
    xSql = xSql & "  , ステータス "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "  ? "
    xSql = xSql & "  , ? "
    xSql = xSql & "  , ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_S, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "    , J_食材登録依頼.ID "
    xSql = xSql & "    , J_食材登録依頼.企業CD "
    xSql = xSql & "    , J_食材登録依頼.仕入先CD "
    xSql = xSql & "    , J_食材登録依頼.企業食材CD "
    xSql = xSql & "    , J_食材登録依頼.企業食材名称 "
    xSql = xSql & "    , J_食材登録依頼.企業食材ｶﾅ名称 "
    xSql = xSql & "    , (Convert(varchar, Substring(Convert(text, J_食材登録依頼.規格 + CASE WHEN IsNull(J_食材登録依頼.規格, '') <> '' And IsNull(J_食材登録依頼.荷姿, '') <> '' THEN '･' ELSE '' END + J_食材登録依頼.荷姿 ), 1, 20))) AS 規格 "
    xSql = xSql & "    , CONVERT(VARCHAR(10), J_食材登録依頼.受付日付, 111) "
    xSql = xSql & "    , TMP_単位.単位CD "
    xSql = xSql & "    , J_食材登録依頼.発注単位 "
    xSql = xSql & "    , J_食材登録依頼.自社管理項目 "
    xSql = xSql & "    , J_食材登録依頼.大分類CD "
    xSql = xSql & "    , M_大分類.大分類名称 "
    xSql = xSql & "    , J_食材登録依頼.本部単価 "
    xSql = xSql & "    , J_食材登録依頼.店舗単価 "
    xSql = xSql & "    , J_食材登録依頼.削除フラグ "
    xSql = xSql & "    , J_食材登録依頼.回答区分CD "
    xSql = xSql & "    , ISNULL(回答名称_専用.回答区分名称, ISNULL(回答名称_基準.回答区分名称, '')) AS 回答区分名称 "
    xSql = xSql & "    , ISNULL(回答名称_専用.コメント必須フラグ, ISNULL(回答名称_基準.コメント必須フラグ, 0)) AS コメント必須フラグ "
    xSql = xSql & "    , J_食材登録依頼.仕入先コメント "
    xSql = xSql & "    , J_食材登録依頼.企業コメント "
    xSql = xSql & "    , J_食材登録依頼.依頼取消区分 "
    xSql = xSql & "    , CASE "
    xSql = xSql & "      WHEN J_食材登録依頼.削除ﾌﾗｸﾞ = 1 "
    xSql = xSql & "      THEN ? "
    xSql = xSql & "      ELSE CASE "
    xSql = xSql & "        WHEN NOT (J_食材登録依頼.登録フラグ = 0 "
    xSql = xSql & "            AND NOT EXISTS ( "
    xSql = xSql & "              SELECT "
    xSql = xSql & "                'X' "
    xSql = xSql & "              FROM "
    xSql = xSql & "                M_業者企業食材 "
    xSql = xSql & "              WHERE "
    xSql = xSql & "                M_業者企業食材.業者CD = J_食材登録依頼.仕入先CD "
    xSql = xSql & "                AND M_業者企業食材.企業CD = J_食材登録依頼.企業CD "
    xSql = xSql & "                AND M_業者企業食材.企業食材CD = J_食材登録依頼.企業食材CD "
    xSql = xSql & "            ) )  "
    xSql = xSql & "        THEN ? "
    xSql = xSql & "        ELSE CASE "
    xSql = xSql & "          WHEN J_食材登録依頼.依頼取消区分 = 2 "
    xSql = xSql & "          THEN ? "
    xSql = xSql & "          ELSE CASE "
    xSql = xSql & "            WHEN J_食材登録依頼.依頼取消区分 = 4 "
    xSql = xSql & "            THEN ? "
    xSql = xSql & "            ELSE ? "
    xSql = xSql & "            END "
    xSql = xSql & "          END "
    xSql = xSql & "        END "
    xSql = xSql & "      END "
    Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH, 8, 0)        '依頼取消確定済
    Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_FINISH_SHORI, 8, 0)                 '処理済
    Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_NOT_FINISH, 8, 0)    '依頼取消
    Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_REJECT, 8, 0)        '依頼取消却下
    Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_NOT_SHORI, 8, 0)                    '未処理

    xSql = xSql & "FROM J_食材登録依頼 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN M_大分類 WITH(NOLOCK) "
    xSql = xSql & "    ON J_食材登録依頼.企業CD = M_大分類.企業CD "
    xSql = xSql & "	  AND J_食材登録依頼.大分類CD = M_大分類.大分類CD "
    xSql = xSql & "   INNER JOIN ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       MIN(単位CD) AS 単位CD "
    xSql = xSql & "       , 単位名称 "
    xSql = xSql & "     FROM M_単位 WITH (NOLOCK) "
    xSql = xSql & "     GROUP BY "
    xSql = xSql & "       単位名称 "
    xSql = xSql & "   ) AS TMP_単位 "
    xSql = xSql & "     ON TMP_単位.単位名称 = J_食材登録依頼.発注単位 "
    xSql = xSql & "  LEFT JOIN M_登録見積依頼回答 AS 回答名称_基準 WITH(NOLOCK) "
    xSql = xSql & "    ON 回答名称_基準.企業CD = J_食材登録依頼.企業CD "
    xSql = xSql & "   AND 回答名称_基準.仕入先CD = J_食材登録依頼.仕入先CD "
    xSql = xSql & "   AND 回答名称_基準.回答区分CD = J_食材登録依頼.回答区分CD "
    xSql = xSql & "  LEFT JOIN M_登録見積依頼回答 AS 回答名称_専用 WITH(NOLOCK) "
    xSql = xSql & "    ON 回答名称_専用.企業CD = 0 "
    xSql = xSql & "   AND 回答名称_専用.仕入先CD = 0 "
    xSql = xSql & "   AND 回答名称_専用.回答区分CD = J_食材登録依頼.回答区分CD "

    xSql = xSql & "WHERE "

    xSql = xSql & afCreateSQL_KensakuWhere_Shokuzai(xParameterList)

    If apblnIsShiire Then
        xSql = xSql & "  AND J_食材登録依頼.企業CD = ? "
        Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)        '企業コード, numeric(8, 0)
    Else
        xSql = xSql & "  AND J_食材登録依頼.仕入先CD = ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCode, 8, 0)   '仕入先コード, numeric(8, 0)
    End If

    xSql = xSql & "    ORDER BY "
    xSql = xSql & "      受付日付 , 企業食材CD "
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_shokuzai.asp)")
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

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22  新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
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
    xSql = xSql & " FROM WJ_食材登録依頼一覧 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_S, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_shokuzai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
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

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  * "
    xSql = xSql & "FROM  ( "
    xSql = xSql & "SELECT "
    xSql = xSql & " ROW_NUMBER() OVER "
    xSql = xSql & "   (ORDER BY ステータス, 依頼日 , 企業食材CD ) AS 行番号"
    xSql = xSql & ", ID "                '1
    xSql = xSql & ", 企業食材CD "         '2
    xSql = xSql & ", 企業食材名称 "       '3
    xSql = xSql & ", 規格 "               '4
    xSql = xSql & ", 依頼日 "             '5
    xSql = xSql & ", 発注単位 "           '6
    xSql = xSql & ", メーカー名 "         '7
    xSql = xSql & ", 大分類名 "           '8
    xSql = xSql & ", 本部単価 "           '9
    xSql = xSql & ", 店舗単価 "           '10
    xSql = xSql & ", 依頼取消フラグ "     '11
    xSql = xSql & ", 回答区分CD "         '12
    xSql = xSql & ", 回答区分名称 "       '13
    xSql = xSql & ", コメント必須フラグ " '14
    xSql = xSql & ", 仕入先コメント "     '15
    xSql = xSql & ", 企業コメント "       '16
    xSql = xSql & ", 依頼取消区分 "       '17
    xSql = xSql & ", ステータス "         '18

    xSql = xSql & " FROM WJ_食材登録依頼一覧 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & "  ) TMP_食材登録依頼 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  行番号 BETWEEN ? AND ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  行番号 "
    
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_S, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
        
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_shokuzai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xStyle
    Dim xArray

    If apblnIsShiire Then
        xStyle = ""
    Else
        xStyle = "border-color:blue;"
    End If

    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin-top : 5px;margin-bottom : 5px;<%cwStr(xStyle)%>">
        <table>
        <tr>
            <td style="width:90px;">
                表示対象
            </td>
            <td>：</td>
            <td style="width:340px;">
                <%
                Select Case aplngTargetShitei
                Case P_CON_TARGET_SHORI_NOT_COMPLETE
                    cwStr("未処理")
                Case P_CON_TARGET_SHORI_COMPLETE
                    cwStr("処理済")
                Case P_CON_TARGET_SHORI_TORIKESHI
                    cwStr("依頼取消")
                Case P_CON_TARGET_SHORI_ALL
                    cwStr("全て")
                End Select
                %>
            </td>
        </tr>
        <tr>
            <% If apblnIsShiire Then %>
                <td>
                    企業名
                </td>
                <td>：</td>
                <td>
                    <% cwStr(apstrKigyoName) %>
                </td>
            <% Else %>
                <td>
                    仕入先名
                </td>
                <td>：</td>
                <td>
                    <% cwStr(apstrShiiresakiName) %>
                </td>
            <% End If %>
            <td style="width:90px;">
                企業食材コード
            </td>
            <td>：</td>
            <td>
                <% Select Case aplngKigyoShokuzaiCodeMethod
                        Case G_CON_SHITEI_METHOD_VALUE
                            If apstrKigyoShokuzaiCodeFrom <> "" Then
                                cwStr(apstrKigyoShokuzaiCodeFrom)
                            Else
                                cwStr("指定無し")
                            End If
                        Case G_CON_SHITEI_METHOD_MULTIPLE
                            If apstrKigyoShokuzaiCode <> "" Then
                                xArray = Split(apstrKigyoShokuzaiCode, vbLf)
                                cwStr(Trim(xArray(0)) & "　他" & CStr(UBound(xArray)) & "つ")
                            Else
                                cwStr("指定無し")
                            End If
                        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
                            If apstrKigyoShokuzaiCodeFrom <> "" Then
                                    cwStr(apstrKigyoShokuzaiCodeFrom & "(前方一致)")
                            Else
                                cwStr("指定無し")
                            End If
                        Case G_CON_SHITEI_METHOD_RANGE
                            If apstrKigyoShokuzaiCodeFrom <> "" And apstrKigyoShokuzaiCodeTo <> "" Then
                                cwStr(apstrKigyoShokuzaiCodeFrom & "～" & apstrKigyoShokuzaiCodeTo)
                            Else
                                cwStr("指定無し")
                            End If
                    End Select %>
            </td>
        </tr>
        <tr>
            <td>
                依頼日
            </td>
            <td>：</td>
            <td>
                <%
                Select Case aplngIraiDayShitei
                Case P_CON_DATE_SHITEI_NOTHING
                    cwStr("指定無し")
                Case P_CON_DATE_SHITEI_MULTIPLE
                    cwStr(cfFormatDateNengappi(apdateIraiDayDateFrom) & afGetYoubi(apdateIraiDayDateFrom) & " ～ " & cfFormatDateNengappi(apdateIraiDayDateTo) & afGetYoubi(apdateIraiDayDateTo))
                End Select
                %>
                    
            </td>
            <td>
                企業食材名称
            </td>
            <td>：</td>
            <td>
                <% 
                If apstrKigyoShokuzaiName <> ""  Then
                    cwStr(apstrKigyoShokuzaiName)
                Else
                    cwStr("指定無し")
                End If
                %>
            </td>
        </tr>
        </table>
    </div>
</div>
<div id="idMessageBlock_Update" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanMessage_Update" style="width:900px; text-align:center;"></div>
</div>
<div id="divResult_ShokuzaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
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
'*  更新履歴    : Rev 16.4.22  新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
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
         onclick="asReDisplay_ShokuzaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_ShokuzaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_ShokuzaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        <span  style="vertical-align: middle;">/<% cwStr(xMaxPage) %>ページ</span>
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_ShokuzaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_ShokuzaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        <span  style="vertical-align: middle;">表示件数</span>
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_ShokuzaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        <span  style="vertical-align: middle;">件</span>
    </td>
</tr>
</table>
    <br />
<div style="width:720px;">
    <b id="idTaishouKbn"><食材登録依頼一覧></b>
    <table style="float:right;">
        <tr>
            <td class="cell_field_pale_orange_lite" style="width:10px;">　　</td>
            <td><span>・・依頼取消却下食材</span></td>
        </tr>
    </table>    
</div>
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
<input type="hidden" id="hidShokuzaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="strWorkCreateDate_S"   value="<% cwStr(apstrWorkCreateDate_S) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidstrKigyoCd"         value="<% cwStr(apstrKigyoCode) %>" />
<input type="hidden" id="hidSelectID"/>
<input type="hidden" id="strSourceId" />


<!-- 検索条件保持用hidden値-->
<input type="hidden" id="hidDisplayCount"               value="<% cwStr(aplngDisplayCount) %>" />
<input type="hidden" id="hidEntryType"                  value="<% cwStr(aplngEntryType) %>" />
<input type="hidden" id="hidIraiDayShitei"              value="<% cwStr(aplngIraiDayShitei) %>" />
<input type="hidden" id="hidKaitouKigenShitei"          value="<% cwStr(aplngKaitouKigenShitei) %>" />
<input type="hidden" id="hidTargetShitei"               value="<% cwStr(aplngTargetShitei) %>" />
<input type="hidden" id="hiddateIraiDayDateFrom"        value="<% cwStr(apdateIraiDayDateFrom) %>" />
<input type="hidden" id="hiddateIraiDayDateTo"          value="<% cwStr(apdateIraiDayDateTo) %>" />
<input type="hidden" id="hiddateKaitouKigenDateFrom"    value="<% cwStr(apdateKaitouKigenDateFrom) %>" />
<input type="hidden" id="hiddateKaitouKigenDateTo"      value="<% cwStr(apdateKaitouKigenDateTo) %>" />
<input type="hidden" id="hidKigyoShokuzaiCodeMethod"    value="<% cwStr(aplngKigyoShokuzaiCodeMethod) %>" />
<input type="hidden" id="hidKigyoShokuzaiCodeFrom"      value="<% cwStr(apstrKigyoShokuzaiCodeFrom) %>" />
<input type="hidden" id="hidKigyoShokuzaiCodeTo"        value="<% cwStr(apstrKigyoShokuzaiCodeTo) %>" />
<input type="hidden" id="hidKigyoShokuzaiCode"          value="<% cwStr(apstrKigyoShokuzaiCode) %>" />
<input type="hidden" id="hidKigyoShokuzaiName"          value="<% cwStr(apstrKigyoShokuzaiName) %>" />

<%
asCreateHtml_IraiTorikeshiLayer() '依頼取消レイヤ作成

End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" style="width:100px" nowrap>ステータス</td>
    <td class="cell_header cell_center" style="width:100px" nowrap>企業食材コード</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>食材名</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>規格</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>依頼日</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>発注単位</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>メーカー名</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>大分類</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>依頼取消</td>
    <td class="cell_header cell_center" style="width:60px"  nowrap>ｺﾒﾝﾄ</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 16.7.28 リンク押下時のspanをaタグへ変更する修正 by 藤本
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Const IDX_ID                      = 1
    Const IDX_KIGYO_SHOKUZAI_CODE     = 2
    Const IDX_SHOKUZAI_NAME           = 3
    Const IDX_KIKAKU                  = 4
    Const IDX_IRAI_DAY                = 5
    Const IDX_HATTYU_TANI             = 6
    Const IDX_MAKER_NAME              = 7
    Const IDX_DAIBUNRUI               = 8
    Const IDX_HONBU_TANKA             = 9
    Const IDX_TENPO_TANKA             = 10
    Const IDX_IRAI_TORIKESHI_FLG      = 11
    Const IDX_KAITOU_KBUN_CODE        = 12
    Const IDX_KAITOU_KUBU_NAME        = 13
    Const IDX_NEED_COMMENT_FLG        = 14
    Const IDX_SHIIRESAKI_COMMENT      = 15
    Const IDX_KIGYO_COMMENT           = 16
    Const IDX_IRAI_TORIKESHI_KUBUN    = 17
    Const IDX_STATUS_KUBUN            = 18

    Dim xIraiTorikeshiFlg
    Dim xGyosyaShokuzaiLinkFlg  'リンク存在ﾌﾗｸﾞ
    Dim xIraiTorikeshiMode      '依頼取消モード
    Dim xStatusCode             'ステータスコード
    Dim xStatusName             'ステータス名
    Dim xBackGroundColorClass   '背景色用クラス名
    
    If apblnIsShiire Then
        xIraiTorikeshiMode = P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_SHOKUZAI
    ElseIf apblnIsTenpo Then
        xIraiTorikeshiMode = P_CON_IRAI_TORIKESHI_MODE_TENPO_SHOKUZAI
    Else
        xIraiTorikeshiMode = P_CON_IRAI_TORIKESHI_MODE_KIGYO_SHOKUZAI
    End If
    
    xStatusCode = Clng(apMeisaiDBResult.RecordTbl(IDX_STATUS_KUBUN, vIdx))
    xStatusName = afGetStatusName(xStatusCode)

    If CLng(apMeisaiDBResult.RecordTbl(IDX_IRAI_TORIKESHI_FLG, vIdx)) = 1 Or CLng(apMeisaiDBResult.RecordTbl(IDX_IRAI_TORIKESHI_KUBUN, vIdx)) <> 1 _
        Or xStatusCode = P_CON_STATUS_KUBUN_FINISH_SHORI Or apblnIsTenpo Then
        If CLng(apMeisaiDBResult.RecordTbl(IDX_IRAI_TORIKESHI_KUBUN, vIdx)) = 4 Or xStatusCode = P_CON_STATUS_KUBUN_FINISH_SHORI Or apblnIsTenpo Then
            xGyosyaShokuzaiLinkFlg = True
        Else
            xGyosyaShokuzaiLinkFlg = False
        End If
        xIraiTorikeshiFlg = True
    Else
        xIraiTorikeshiFlg = False
        xGyosyaShokuzaiLinkFlg = True
    End If

    
    
    If xStatusCode = P_CON_STATUS_KUBUN_IRAI_TORIKESHI_REJECT Then      '依頼取消却下の場合、薄橙色
        xBackGroundColorClass = "cell_field_pale_orange"
    ElseIf xStatusCode = P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH Then  '依頼取消確定済の場合、グレー
        xBackGroundColorClass = "cell_field_gray"
    Else
        xBackGroundColorClass = "cell_field"
    End If

%>
<tr>
    
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <span id="spanStatusName"><% cwStr(xStatusName) %></span>
    </td>

    <% If Not xGyosyaShokuzaiLinkFlg Or Not apblnIsShiire Then %>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <span id="idKigyoShokuzaiCode_<% cwStr(vIdx) %>"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %></span>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <span id="idShokuzaiName_<% cwStr(vIdx) %>"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %></span>
    </td>
    <% Else %>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <div id="idKigyoShokuzaiCode_<% cwStr(vIdx) %>"><a href="javascript:asOpenNewWindowTMF210_Shokuzai('<% cwStr(Session.SessionID)%>', 
            '<% cwStr(apstrWorkCreateDate_S)%>', '<% cwStr(apstrServerName)%>', '<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>')"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %></a></div>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <div id="idShokuzaiName_<% cwStr(vIdx) %>"><a href="javascript:asOpenNewWindowTMF210_Shokuzai('<% cwStr(Session.SessionID)%>', 
            '<% cwStr(apstrWorkCreateDate_S)%>', '<% cwStr(apstrServerName)%>', '<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>')"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %></a></div>
    </td>
    <% End If %>


    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIKAKU, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_IRAI_DAY, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HATTYU_TANI, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MAKER_NAME, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_DAIBUNRUI, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <div style="width: 100%">
        <% If Not xIraiTorikeshiFlg Then %>
            <%If Not apblnIsShiire Then %>
                <img src="<% cwStr(G_CON_IMG_BTN_IRAI_TORIKESHI) %>" name="imgIraiTorikeshi" class="img_button" id="idIraiTorikeshi_<% cwStr(vIdx) %>" 
                    onclick="asIraiTorikeshi_Shokuzai(<%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI) %>, <% cwStr(vIdx) %>)"
                 alt="依頼取消" title="依頼取消" />
            <%Else %>
                <img src="<% cwStr(G_CON_IMG_BTN_IRAI_TORIKESHI) %>" name="imgIraiTorikeshi" class="img_button" id="idIraiTorikeshi_<% cwStr(vIdx) %>" 
                    onclick="asOpenIraiTorikeshiLayer(<% cwStr(vIdx) %>, <% cwStr(xIraiTorikeshiMode) %>)"
                 alt="依頼取消" title="依頼取消" />
            <%End If %>
        <% ElseIf apMeisaiDBResult.RecordTbl(IDX_KAITOU_KUBU_NAME, vIdx) <> "" Then %>
            <span id="spanIraiTorikeshiKaitouName"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_KAITOU_KUBU_NAME, vIdx)) %></span>
        <% Else %>
            －
        <% End If %> 
        </div>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <div style="width: 100%">
        <% If xIraiTorikeshiFlg And apMeisaiDBResult.RecordTbl(IDX_KAITOU_KUBU_NAME, vIdx) <> "" Then %>
        <img src="<% cwStr(G_CON_IMG_BTN_CHECK) %>" name="imgIraiTorikeshiCheck" class="img_button" id="imgIraiTorikeshiCheck_<% cwStr(vIdx) %>" 
            onclick="asOpenIraiTorikeshiLayer(<% cwStr(vIdx) %>, <% cwStr(xIraiTorikeshiMode) %>)"
            alt="確認" title="確認" />
        <span id="spanIraiTorikeshiKakuninMessage_<% cwStr(vIdx) %>" style="display:none">更新済</span>
        <% Else %>
         －
        <% End If %>
        </div>
    </td>
    <input type="hidden" id="hidID_<% cwStr(vIdx) %>"                       value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>" />
    <input type="hidden" id="hidKaitouKubunCode_<% cwStr(vIdx) %>"          value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KAITOU_KBUN_CODE, vIdx)) %>" />
    <input type="hidden" id="hidKigyoShokuzaiCode_<% cwStr(vIdx) %>"        value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %>" />
    <input type="hidden" id="hidKigyoShokuzaiName_<% cwStr(vIdx) %>"        value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %>" />
    <input type="hidden" id="hidNeedCommentFlg_<% cwStr(vIdx) %>"           value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_NEED_COMMENT_FLG, vIdx)) %>" />
    <input type="hidden" id="hidShiiresakiComment_<% cwStr(vIdx) %>"        value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHIIRESAKI_COMMENT, vIdx)) %>" />
    <input type="hidden" id="hidKigyoComment_<% cwStr(vIdx) %>"             value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_COMMENT, vIdx)) %>" />
    <input type="hidden" id="hidKaitouKubunName_<% cwStr(vIdx) %>"          value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KAITOU_KUBU_NAME, vIdx)) %>" />
    <input type="hidden" id="hidIraiTorikeshiFlg_<% cwStr(vIdx) %>"         value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_IRAI_TORIKESHI_FLG, vIdx)) %>" />
    <input type="hidden" id="hidIraiTorikeshiKubun_<% cwStr(vIdx) %>"       value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_IRAI_TORIKESHI_KUBUN, vIdx)) %>" />
    <input type="hidden" id="hidStatusCode_<% cwStr(vIdx) %>"               value="<% cwStr(xStatusCode) %>" />
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidShokuzaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
