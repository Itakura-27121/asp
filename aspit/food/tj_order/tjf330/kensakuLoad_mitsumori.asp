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
'*  ファイル名  : kensakuLoad_mitsumori.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.22  新規作成 by 力久
'*              : Rev 17.5.11  No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim agTankaNotChangeCheckFlg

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
    apstrWorkCreateDate_M       = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate_M", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")

    If apblnIsShiire Then
        apstrKigyoCode              = apRequestDataMap.GetStr("hidstrKigyoCd")
        apblnTankaEndDayAllUpdate   = apRequestDataMap.GetLng("hidTankaEndDayAllUpdate", 0)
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

    aplngAllSelectOrCansel      = apRequestDataMap.GetLng("hidAllSelectOrCansel", 0)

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
    
    '全選択ボタンor全選択解除ボタンが押された場合
    ElseIf apstrSourceId = "imgSelectAll_MeisaiSearch" Or apstrSourceId = "imgSelectAllCancel_MeisaiSearch" Then
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_AllSelect() Then
            Exit Sub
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
    xSql = xSql & "DELETE FROM WJ_見積依頼一覧 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_mitsumori.asp)")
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
'*  更新履歴    : Rev 16.4.22  新規作成 by 力久
'*              : Rev 17.5.11  No.17_021 見積依頼データ連携改修（s-689） by 力久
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
    xSql = xSql & " INSERT INTO WJ_見積依頼一覧( "
    xSql = xSql & "  SESSIONID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , ID "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 仕入先CD "
    xSql = xSql & "  , 企業食材CD "
    xSql = xSql & "  , 食材名 "
    xSql = xSql & "  , 現単価 "
    xSql = xSql & "  , 見積No "
    xSql = xSql & "  , 見積依頼日 "
    xSql = xSql & "  , 見積回答期限 "
    xSql = xSql & "  , 単価開始日 "
    xSql = xSql & "  , 単価終了日 "
    xSql = xSql & "  , メモ "
    xSql = xSql & "  , 単価変更無しフラグ "	
    xSql = xSql & "  , 食材ID "	
    xSql = xSql & "  , 依頼取消フラグ "	
    xSql = xSql & "  , 業者食材CD "	
    xSql = xSql & "  , 業者食材名称 "	
    xSql = xSql & "  , 回答区分CD "
    xSql = xSql & "  , 回答区分名称 "
    xSql = xSql & "  , コメント必須フラグ "
    xSql = xSql & "  , 仕入先コメント "
    xSql = xSql & "  , 企業コメント "
    xSql = xSql & "  , 依頼取消区分 "
    xSql = xSql & "  , ステータス "

    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "  ? "
    xSql = xSql & "  , ? "
    xSql = xSql & "  , ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "    , J_見積依頼.ID "
    xSql = xSql & "    , J_見積依頼.企業CD "
    xSql = xSql & "    , J_見積依頼.仕入先CD "
    xSql = xSql & "    , J_見積依頼.企業食材CD "
    '50バイトを超えたら切り捨て.M_業者企業食材。規格がNullの場合、【】を削除。
    xSql = xSql & "    , Convert(varchar(50), Substring(Convert(text, IsNull(M_業者企業食材.企業食材名称, IsNull(J_食材登録依頼.企業食材名称, '')) + "
    xSql = xSql & "         CASE WHEN IsNull(M_業者企業食材.規格, IsNull(J_食材登録依頼.規格, '')) <> '' THEN '【' + IsNull(M_業者企業食材.規格, J_食材登録依頼.規格) + '】' ELSE '' END ), 1, 50)) "
    
    xSql = xSql & "    , ISNULL(CASE WHEN M_業者企業食材.新単価開始日 <= J_見積依頼.単価期間開始日 "
    xSql = xSql & "             THEN M_業者企業食材.本部新売価 "
    xSql = xSql & "             ELSE M_業者企業食材.本部旧売価 END , 0) "
    xSql = xSql & "    , J_見積依頼.見積No "
    xSql = xSql & "    , J_見積依頼.見積依頼日 "
    xSql = xSql & "    , J_見積依頼.見積回答期限 "
    xSql = xSql & "    , J_見積依頼.単価期間開始日 "
    xSql = xSql & "    , J_見積依頼.単価期間終了日 "
    xSql = xSql & "    , J_見積依頼.見積依頼者 "
    xSql = xSql & "    , 0 "
    xSql = xSql & "    , J_見積依頼.食材ID "
    xSql = xSql & "    , J_見積依頼.削除フラグ "
    xSql = xSql & "    , ISNULL(M_業者企業食材.業者食材CD, 0) "
    xSql = xSql & "    , Convert(varchar(50), Substring(Convert(text, IsNull(M_業者企業食材.業者食材名称, '') + "
    xSql = xSql & "         CASE WHEN IsNull(M_業者企業食材.規格, '') <> '' THEN '【' + IsNull(M_業者企業食材.規格, '') + '】' ELSE '' END ), 1, 50)) "
    xSql = xSql & "    , J_見積依頼.回答区分CD "
    xSql = xSql & "    , ISNULL(回答名称_専用.回答区分名称, ISNULL(回答名称_基準.回答区分名称, '')) AS 回答区分名称 "
    xSql = xSql & "    , ISNULL(回答名称_専用.コメント必須フラグ, ISNULL(回答名称_基準.コメント必須フラグ, 0)) AS コメント必須フラグ "
    xSql = xSql & "    , J_見積依頼.仕入先コメント "
    xSql = xSql & "    , J_見積依頼.企業コメント "
    xSql = xSql & "    , J_見積依頼.依頼取消区分 "
    xSql = xSql & "    , CASE WHEN J_見積依頼.削除ﾌﾗｸﾞ = 1 "
    xSql = xSql & "      THEN ? "
    xSql = xSql & "      ELSE CASE WHEN NOT ( "
    xSql = xSql & "              J_見積依頼.登録フラグ = 0 "
    xSql = xSql & "              AND ( "
    xSql = xSql & "                ( "
    xSql = xSql & "                  J_見積依頼.受付日付 > CASE WHEN M_業者企業食材.企業反映日付 IS NULL "
    xSql = xSql & "                    THEN ISNULL( "
    xSql = xSql & "                      ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) "
    xSql = xSql & "                      , '0000/00/00 00:00:00' "
    xSql = xSql & "                    ) "
    xSql = xSql & "                    ELSE CASE WHEN ISNULL( "
    xSql = xSql & "                        ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) "
    xSql = xSql & "                        , '0000/00/00 00:00:00' "
    xSql = xSql & "                      ) < M_業者企業食材.企業反映日付 "
    xSql = xSql & "                      THEN M_業者企業食材.企業反映日付 "
    xSql = xSql & "                      ELSE ISNULL( "
    xSql = xSql & "                        ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) "
    xSql = xSql & "                        , '0000/00/00 00:00:00' "
    xSql = xSql & "                      ) "
    xSql = xSql & "                      END "
    xSql = xSql & "                    END "
    xSql = xSql & "                  AND EXISTS ( "
    xSql = xSql & "                    SELECT "
    xSql = xSql & "                      'X' "
    xSql = xSql & "                    FROM "
    xSql = xSql & "                      M_業者企業食材_承認履歴 WITH (NOLOCK) "
    xSql = xSql & "                    WHERE "
    xSql = xSql & "                      M_業者企業食材_承認履歴.食材ID = J_見積依頼.食材ID "
    xSql = xSql & "                      AND NOT EXISTS ( "
    xSql = xSql & "                        SELECT "
    xSql = xSql & "                          'X' "
    xSql = xSql & "                        FROM "
    xSql = xSql & "                          M_業者企業食材_承認履歴 AS 履歴判定 WITH (NOLOCK) "
    xSql = xSql & "                        WHERE "
    xSql = xSql & "                          履歴判定.食材ID = M_業者企業食材_承認履歴.食材ID "
    xSql = xSql & "                          AND 履歴判定.更新日時 > M_業者企業食材_承認履歴.更新日時 "
    xSql = xSql & "                      ) "
    xSql = xSql & "                      AND M_業者企業食材_承認履歴.ｽﾃｰﾀｽ IN (2, 3, 8, 9) "
    xSql = xSql & "                  ) "
    xSql = xSql & "                  AND J_見積依頼.単価期間開始日 > CASE WHEN M_業者企業食材.新単価開始日 = '9999/99/99' "
    xSql = xSql & "                    THEN '0000/00/00' "
    xSql = xSql & "                    ELSE M_業者企業食材.新単価開始日 "
    xSql = xSql & "                    END "
    xSql = xSql & "                ) "
    xSql = xSql & "                OR J_見積依頼.食材ID = 0 "
    xSql = xSql & "              ) "
    xSql = xSql & "            )  "
    xSql = xSql & "        THEN ? "
    xSql = xSql & "        ELSE CASE WHEN J_見積依頼.依頼取消区分 = 2 "
    xSql = xSql & "          THEN ? "
    xSql = xSql & "          ELSE CASE WHEN J_見積依頼.依頼取消区分 = 4 "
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

    xSql = xSql & "  FROM J_見積依頼 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & "    ON J_見積依頼.食材ID = M_業者企業食材.食材ID "
    xSql = xSql & "  LEFT JOIN J_食材登録依頼 WITH(NOLOCK) "
    xSql = xSql & "    ON J_見積依頼.企業CD = J_食材登録依頼.企業CD "
    xSql = xSql & "   AND J_見積依頼.企業食材CD = J_食材登録依頼.企業食材CD "
    xSql = xSql & "   AND J_食材登録依頼.削除ﾌﾗｸﾞ = 0 "
    xSql = xSql & "  LEFT JOIN M_登録見積依頼回答 AS 回答名称_基準 WITH(NOLOCK) "
    xSql = xSql & "    ON 回答名称_基準.企業CD = J_見積依頼.企業CD "
    xSql = xSql & "   AND 回答名称_基準.仕入先CD = J_見積依頼.仕入先CD "
    xSql = xSql & "   AND 回答名称_基準.回答区分CD = J_見積依頼.回答区分CD "
    xSql = xSql & "  LEFT JOIN M_登録見積依頼回答 AS 回答名称_専用 WITH(NOLOCK) "
    xSql = xSql & "    ON 回答名称_専用.企業CD = 0 "
    xSql = xSql & "   AND 回答名称_専用.仕入先CD = 0 "
    xSql = xSql & "   AND 回答名称_専用.回答区分CD = J_見積依頼.回答区分CD "
    xSql = xSql & " WHERE "
    
    xSql = xSql & afCreateSQL_KensakuWhere_Mitsumori(xParameterList)
    
    If apblnIsShiire Then
        xSql = xSql & "  AND J_見積依頼.企業CD = ? "
        Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)        '企業コード, numeric(8, 0)
    Else
        xSql = xSql & "  AND J_見積依頼.仕入先CD = ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCode, 8, 0)   '仕入先コード, numeric(8, 0)
    End If

    xSql = xSql & "    ORDER BY "
    xSql = xSql & "      見積回答期限, 見積依頼日, 企業食材CD, 単価期間開始日, 見積No "
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_mitsumori.asp)")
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
'*              : Rev 17.5.11  No.17_021 見積依頼データ連携改修（s-689） by 力久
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
    xSql = xSql & " FROM WJ_見積依頼一覧 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_mitsumori.asp)")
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
    'SQL(表示ページ以外の単価変更無しチェック状態を取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  Count(*) As 件数 "
    xSql = xSql & "FROM  ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "   ROW_NUMBER() OVER "
    xSql = xSql & "   (ORDER BY 見積回答期限, 見積依頼日, 企業食材CD, 単価開始日, 見積No ) AS 行番号 "
    xSql = xSql & "   , 単価変更無しフラグ "
    xSql = xSql & " FROM WJ_見積依頼一覧 WITH(NOLOCK) "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & "  AND 作成日時 = ?"
    xSql = xSql & "  AND サーバー名 = ?"
    xSql = xSql & "  ) TMP_食材登録依頼 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  Not 行番号 BETWEEN ? AND ? "
    xSql = xSql & "  AND 単価変更無しフラグ = 1 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)        '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)          '行番号, numeric(4, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_mitsumori.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) > 0 Then
            agTankaNotChangeCheckFlg = 1
        Else
            agTankaNotChangeCheckFlg = 0
        End If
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
    'SQL(表示するページレコードの取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  * "
    xSql = xSql & "FROM  ( "
    xSql = xSql & "SELECT "
    xSql = xSql & " ROW_NUMBER() OVER "
    xSql = xSql & "   (ORDER BY ステータス, 見積回答期限, 見積依頼日, 企業食材CD, 単価開始日, 見積No ) AS 行番号"
    xSql = xSql & ", ID "                 '1
    xSql = xSql & ", 単価変更無しフラグ " '2
    xSql = xSql & ", 企業食材CD "         '3
    xSql = xSql & ", 食材名 "             '4
    xSql = xSql & ", 現単価 "             '5
    xSql = xSql & ", 見積No "             '6
    xSql = xSql & ", 見積依頼日 "         '7
    xSql = xSql & ", 見積回答期限 "       '8
    xSql = xSql & ", 単価開始日 "         '9
    xSql = xSql & ", 単価終了日 "         '10
    xSql = xSql & ", メモ "               '11
    xSql = xSql & ", 食材ID "             '12
    xSql = xSql & ", 依頼取消フラグ "     '13
    xSql = xSql & ", 業者食材CD "         '14
    xSql = xSql & ", 業者食材名称 "       '15
    xSql = xSql & ", 回答区分CD "         '16
    xSql = xSql & ", 回答区分名称 "       '17
    xSql = xSql & ", コメント必須フラグ " '18
    xSql = xSql & ", 仕入先コメント "     '19
    xSql = xSql & ", 企業コメント "       '20
    xSql = xSql & ", 依頼取消区分 "       '21
    xSql = xSql & ", ステータス "         '22

    xSql = xSql & " FROM WJ_見積依頼一覧 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & "  ) TMP_食材登録依頼 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  行番号 BETWEEN ? AND ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  行番号 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)        '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)          '行番号, numeric(4, 0)
        
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_mitsumori.asp)")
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

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_mitsumori.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xlngDeleteFlg
    Dim xlngID
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    xlngDeleteFlg           = apRequestDataMap.GetLng("blnDeleteFlg_" & vIdx, 0)
    xlngID                  = apRequestDataMap.GetLng("hidID_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WJ_見積依頼一覧 SET "
    xSql = xSql & "単価変更無しフラグ = ?"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND ID = ?"
    Call xParameterList.AddNumeric(xlngDeleteFlg, 1, 0)         '削除フラグ, numeric(1, 0)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngID, 12, 0)               'ID, numeric(12)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_mitsumori.asp)")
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


Function afUpdateWork_AllSelect()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xlngDeleteFlg
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_AllSelect = False
    xlngDeleteFlg           = aplngAllSelectOrCansel
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WJ_見積依頼一覧 SET "
    xSql = xSql & "単価変更無しフラグ = ?"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 依頼取消フラグ = 0"
    Call xParameterList.AddNumeric(xlngDeleteFlg, 1, 0)         '削除フラグ, numeric(1, 0)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_AllSelect(kensakuLoad_mitsumori.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_AllSelect = True
    Case Else
        'SQL_NG
        afUpdateWork_AllSelect = False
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
            <td style="width:90px;">
                見積回答期限
            </td>
            <td>：</td>
            <td>
                <%
                Select Case aplngKaitouKigenShitei
                Case P_CON_DATE_SHITEI_NOTHING
                    cwStr("指定無し")
                Case P_CON_DATE_SHITEI_MULTIPLE
                    cwStr(cfFormatDateNengappi(apdateKaitouKigenDateFrom) & afGetYoubi(apdateKaitouKigenDateFrom) & " ～ " & cfFormatDateNengappi(apdateKaitouKigenDateTo) & afGetYoubi(apdateKaitouKigenDateTo))
                End Select
                %>
                    
            </td>
        </tr>
        <% If apblnIsShiire Then %>
        <tr>
            <td>
                企業名
            </td>
            <td>：</td>
            <td>
                <% cwStr(apstrKigyoName) %>
            </td>
            <td>
                単価終了日一括置換
            </td>
            <td>：</td>
            <td>
                <%
                Select Case apblnTankaEndDayAllUpdate
                Case P_CON_END_DAY_ALL_UPDATE
                    cwStr("置換する")
                Case P_CON_END_DAY_NOT_ALL_UPDATE
                    cwStr("置換しない")
                End Select
                %>
                    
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
                
            </td>
            <td></td>
            <td>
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
        <% Else %>
        <tr>
            <td>
                仕入先名
            </td>
            <td>：</td>
            <td>
                <% cwStr(apstrShiiresakiName) %>
            </td>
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
        <% End If %>
        </table>
    </div>
</div>
<div id="idMessageBlock_Update" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanMessage_Update" style="width:900px; text-align:center;"></div>
</div>
<div id="idMessageBlock_TankaNotChangeAllKaitou" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanMessage_TankaNotChangeAllKaitou" style="width:900px; text-align:center;"></div>
</div>
<div id="divResult_MitsumoriSearch">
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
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
    <%If apblnIsShiire Then %>
        <td width="90px">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
             onclick="asReDisplay_MitsumoriSearch(this);" />
        </td>
        <td width="90px">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
             onclick="asReDisplay_MitsumoriSearch(this);" />
        </td>
    <%End If %>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MitsumoriSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MitsumoriSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MitsumoriSearch(this);">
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
         onclick="asReDisplay_MitsumoriSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MitsumoriSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        <span  style="vertical-align: middle;">表示件数</span>
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MitsumoriSearch(this);">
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
    <b id="idTaishouKbn"><見積依頼一覧></b>
    <table style="float:right;">
        <tr>
            <td class="cell_field_orange_lite" style="width:10px;">　　</td>
            <td><span>・・食材未登録。登録依頼より登録を行ってください</span></td>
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
<input type="hidden" id="hidMitsumoriSearchResult"  value="0" />
<input type="hidden" id="strWorkCreateDate"         value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="strWorkCreateDate_M"       value="<% cwStr(apstrWorkCreateDate_M) %>" />
<input type="hidden" id="lngRecordCnt"              value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"            value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"                value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidstrKigyoCd"             value="<% cwStr(apstrKigyoCode) %>" />
<input type="hidden" id="hidTankaNotChangeFlg"      value="<% cwStr(agTankaNotChangeCheckFlg) %>" />
<input type="hidden" id="hidAllSelectOrCansel"      value="9" />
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
<input type="hidden" id="hidTankaEndDayAllUpdate"       value="<% cwStr(apblnTankaEndDayAllUpdate) %>" />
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
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
<tr>
    <%If apblnIsShiire Then %>
        <td class="cell_header cell_center" style="width:60px" nowrap>単価<br />変更無し</td>
    <%End If %>
    <td class="cell_header cell_center" width="100px" nowrap>ステータス</td>
    <td class="cell_header cell_center" style="width:100px" nowrap>企業食材コード</td>
    <td class="cell_header cell_center" style="width:120px" nowrap>食材名【規格】</td>
    <%If apblnIsShiire Then %>
        <td class="cell_header cell_center" style="width:100px" nowrap>業者食材コード</td>
        <td class="cell_header cell_center" style="width:120px" nowrap>業者食材名【規格】</td>
    <%End If %>
    <td class="cell_header cell_center" style="width:50px" nowrap>現単価</td>
    <td class="cell_header cell_center" style="width:50px" nowrap>見積No.</td>
    <td class="cell_header cell_center" style="width:70px" nowrap>見積依頼日</td>
    <td class="cell_header cell_center" style="width:50px" nowrap>回答期限</td>
    <td class="cell_header cell_center" style="width:70px" nowrap>単価開始日</td>
    <td class="cell_header cell_center" style="width:70px" nowrap>単価終了日</td>
    <td class="cell_header cell_center" style="width:50px" nowrap>メモ</td>
    <td class="cell_header cell_center" style="width:90px" nowrap>依頼取消</td>
    <td class="cell_header cell_center" style="width:60px" nowrap>ｺﾒﾝﾄ</td>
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
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Const IDX_ID                    = 1
    Const IDX_TANKA_NOT_CHANGE      = 2
    Const IDX_KIGYO_SHOKUZAI_CODE   = 3
    Const IDX_SHOKUZAI_NAME         = 4
    Const IDX_TANKA_NOW             = 5
    Const IDX_MITSUMORI_NO          = 6
    Const IDX_MITSUMORI_IRAI_DAY    = 7
    Const IDX_KAITOU_KIGEN          = 8
    Const IDX_TANKA_START_DAY       = 9
    Const IDX_TANKA_END_DAY         = 10
    Const IDX_MEMO                  = 11
    Const IDX_SHOKUZAI_ID           = 12
    Const IDX_IRAI_TORIKESHI_FLG    = 13
    Const IDX_GYOUSHA_SHOKUZAI_CODE = 14
    Const IDX_GYOUSHA_SHOKUZAI_NAME = 15
    Const IDX_KAITOU_KBUN_CODE      = 16
    Const IDX_KAITOU_KUBU_NAME      = 17
    Const IDX_NEED_COMMENT_FLG      = 18
    Const IDX_SHIIRESAKI_COMMENT    = 19
    Const IDX_KIGYO_COMMENT         = 20
    Const IDX_IRAI_TORIKESHI_KUBUN  = 21
    Const IDX_STATUS_KUBUN          = 22

    Dim xIraiTorikeshiFlg
    Dim xGyosyaShokuzaiLinkFlg          'リンク存在ﾌﾗｸﾞ
    Dim xNotRegistShokuzaiFlg           '未登録食材ﾌﾗｸﾞ True:未登録食材　False:登録済み食材
    Dim xBackGroundColorClass           '背景色用クラス名
    Dim xIraiTorikeshiMode              '依頼取消モード
    Dim xStatusCode                     'ステータスコード
    Dim xStatusName                     'ステータス
    
    If apblnIsShiire Then
        xIraiTorikeshiMode = P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_MITSUMORI
    ElseIf apblnIsTenpo Then
        xIraiTorikeshiMode = P_CON_IRAI_TORIKESHI_MODE_TENPO_MITSUMORI
    Else
        xIraiTorikeshiMode = P_CON_IRAI_TORIKESHI_MODE_KIGYO_MITSUMORI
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

    If CStr(apMeisaiDBResult.RecordTbl(IDX_GYOUSHA_SHOKUZAI_CODE, vIdx)) = "0" Then 'M_業者企業食材に登録されていない食材は色を変えて表示
        xNotRegistShokuzaiFlg = True
        xBackGroundColorClass = "cell_field_orange"
    Else
        xNotRegistShokuzaiFlg = False
        xBackGroundColorClass = "cell_field"
    End If

    If xStatusCode = P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH Then     '依頼取消確定済の場合(未登録食材より優先)
        xBackGroundColorClass = "cell_field_gray"
    ElseIf xStatusCode = P_CON_STATUS_KUBUN_IRAI_TORIKESHI_REJECT Then '依頼取消却下の場合(未登録食材より優先)
        xBackGroundColorClass = "cell_field_pale_orange"
    End If
    

%>
<tr>
    
    <% If xNotRegistShokuzaiFlg Then %>
        <% If Not xGyosyaShokuzaiLinkFlg Or Not apblnIsShiire Then %>
            <%If apblnIsShiire Then %>
                <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                    <input type="checkbox" id="blnDeleteFlg_<% cwStr(vIdx) %>" value="1" class="" name="blnDeleteFlg" style="visibility:hidden;" disabled/>
                </td>
            <%End If %>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                <% cwStr(xStatusName) %>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <span id="idKigyoShokuzaiCode_<% cwStr(vIdx) %>"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %></span>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <span id="idShokuzaiName_<% cwStr(vIdx) %>"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %></span>
            </td>
        <% Else %>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                <input type="checkbox" id="blnDeleteFlg_<% cwStr(vIdx) %>" value="1" class="" name="blnDeleteFlg" style="visibility:hidden;" disabled/>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                <% cwStr(xStatusName) %>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <span class="forLinkText" id="idKigyoShokuzaiCode_<% cwStr(vIdx) %>" onclick="asNotRegistShokuzaiAlert(<%cwStr(aplngTargetShitei) %>)">
                    <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %>
                </span>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <span class="forLinkText" id="idShokuzaiName_<% cwStr(vIdx) %>" onclick="asNotRegistShokuzaiAlert(<%cwStr(aplngTargetShitei) %>)">
                    <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %>
                </span>
            </td>
        <% End If %>
    <% Else %>
        <% If Not xGyosyaShokuzaiLinkFlg Or Not apblnIsShiire Then %>
            <%If apblnIsShiire Then %>
                <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                    <input type="checkbox" id="blnDeleteFlg_<% cwStr(vIdx) %>" value="1" class="" name="blnDeleteFlg" disabled/>
                </td>
            <%End If %>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                <% cwStr(xStatusName) %>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <span id="idKigyoShokuzaiCode_<% cwStr(vIdx) %>"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %></span>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <span id="idShokuzaiName_<% cwStr(vIdx) %>"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %></span>
            </td>
        <% Else %>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                <input type="checkbox" id="blnDeleteFlg_<% cwStr(vIdx) %>" value="1" class="blnDeleteFlg" name="blnDeleteFlg" 
                    <% cwStr(cfCompareToChecked(CLng(apMeisaiDBResult.RecordTbl(IDX_TANKA_NOT_CHANGE, vIdx)), 1)) %> />
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
                <% cwStr(xStatusName) %>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <div id="idKigyoShokuzaiCode_<% cwStr(vIdx) %>"><a href="javascript:asOpenNewWindowTMF210_Mitsumori('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_ID, vIdx))%>', '<% cwStr(Session.SessionID)%>', 
                '<% cwStr(apstrWorkCreateDate_M)%>', '<% cwStr(apstrServerName)%>', '<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>')"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %></a></div>
            </td>
            <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
                <div id="idShokuzaiName_<% cwStr(vIdx) %>"><a href="javascript:asOpenNewWindowTMF210_Mitsumori('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_ID, vIdx))%>', '<% cwStr(Session.SessionID)%>', 
                '<% cwStr(apstrWorkCreateDate_M)%>', '<% cwStr(apstrServerName)%>', '<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>')"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %></a></div>
            </td>
        <% End If %>
    <% End If %>
    
    <%If apblnIsShiire Then %>
        <td class="<%cwStr(xBackGroundColorClass) %> cell_left" style="height:28px;" nowrap>
            <% If CStr(apMeisaiDBResult.RecordTbl(IDX_GYOUSHA_SHOKUZAI_CODE, vIdx)) <> "0" Then %>
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOUSHA_SHOKUZAI_CODE, vIdx))  %>
            <% End If %>
        </td>
        <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOUSHA_SHOKUZAI_NAME, vIdx)) %>
        </td>
    <%End If %>

    <td class="<%cwStr(xBackGroundColorClass) %> cell_right" nowrap>
        <% If CStr(apMeisaiDBResult.RecordTbl(IDX_GYOUSHA_SHOKUZAI_CODE, vIdx)) <> "0" Then %>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TANKA_NOW, vIdx))  %>
        <% End If %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MITSUMORI_NO, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MITSUMORI_IRAI_DAY, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KAITOU_KIGEN, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TANKA_START_DAY, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TANKA_END_DAY, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MEMO, vIdx)) %>
    </td>
    <td class="<%cwStr(xBackGroundColorClass) %> cell_center" nowrap>
        <div style="width: 100%">
        <% If Not xIraiTorikeshiFlg Then %>
            <%If Not apblnIsShiire Then %>
                <img src="<% cwStr(G_CON_IMG_BTN_IRAI_TORIKESHI) %>" name="imgIraiTorikeshi" class="img_button" id="idIraiTorikeshi_<% cwStr(vIdx) %>" 
                    onclick="asIraiTorikeshi_Mitsumori(<%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI) %>, <% cwStr(vIdx) %>)"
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
    <!-- レコード毎hidden値-->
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
    <input type="hidden" id="hidShokuzaiID_<% cwStr(vIdx) %>"               value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_ID, vIdx)) %>" />
    <input type="hidden" id="hidMitsumoriNumber_<% cwStr(vIdx) %>"          value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MITSUMORI_NO, vIdx)) %>" />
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
<input type="hidden" id="hidMitsumoriSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
