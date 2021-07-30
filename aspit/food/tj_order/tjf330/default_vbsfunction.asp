<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*				: Rev 21.7.30 【保守対応】 No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
        '"受注基本マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "受注基本")
    Case P_CON_RESULT_CODE_TARGET_KIGYO_NONE
        xMessage = "ソフトメリット連携の対象企業がありません。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_MAX_RECORD_NUMBER_OVER
        '"表示件数が、{0} 件を超えました。<br>条件を絞って検索からやり直してください。"
        xMessage = Replace(MSG_INF024,"{0}",cfFormatCommaNumber(P_CON_MAX_RECORD_NUMBER, 0))
    Case P_CON_RESULT_CODE_TARGET_NONE
        xMessage = "発注基本マスタでソフトメリットを使用しない設定となっています。本画面は利用出来ません。"
    Case P_CON_RESULT_CODE_SHIIRESAKI_NONE
        xMessage = "対象仕入先が存在しません。"
    Case P_CON_RESULT_CODE_IRAI_TORIKESHI_EXECUTE
        xMessage = "依頼取消が完了しました。<BR>取り消した内容を確認するには、<BR>検索条件の表示対象を依頼取消に設定し、<BR>再度検索実行を押してください。"
    Case P_CON_RESULT_CODE_IRAI_TORIKESHI_SHONIN
        xMessage = "依頼取消の承認が完了しました。"
        xMessage = xMessage & P_CON_MESSAGE_AFTER_IRAI_TORIKESHI
    Case P_CON_RESULT_CODE_IRAI_TORIKESHI_REJECT
        xMessage = "依頼取消の却下が完了しました。"
        xMessage = xMessage & P_CON_MESSAGE_AFTER_IRAI_TORIKESHI
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Function afIsExistSoftMeritKigyo()
'************************************************************************
'*  関数名      : Function afExistSoftMeritKigyo
'*  機能概要    : ソフメリ区分 = 1の企業が存在するかチェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afIsExistSoftMeritKigyo = False

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  [M_企業仕入先].企業CD "
    xSql = xSql & "FROM M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "    ON [M_企業仕入先].企業CD = [M_発注ｺﾝﾄﾛｰﾙ].企業CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [M_企業仕入先].仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)      '仕入先CD, numeric(8, 0)
    xSql = xSql & "  AND [M_発注ｺﾝﾄﾛｰﾙ].ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

    Set xDBResult = cfIsExistData(xSql, xParameterList, "(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afIsExistSoftMeritKigyo = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afSelectKigyoShortName(ByVal vKigyoCode)
'************************************************************************
'*  関数名      : Function afSelectKigyoShortName
'*  機能概要    : 企業略称を取得する
'*  引数        : ByVal vKigyoCode   :   企業CD
'*  戻り値      : 企業略称
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  企業略称 "
    xSql = xSql & "FROM M_企業 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)      '企業CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_mitsumori.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afSelectKigyoShortName = CStr(xDBResult.FirstData)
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

End Function

Function afCreateSQL_ProcessTarget()
'************************************************************************
'*  関数名      : Function afCreateSQL_ProcessTarget
'*  機能概要    : 検索条件:「対象」用のSQL作成関数
'*  引数        : なし
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'************************************************************************
    Dim xSql

    xSql = xSql & "( "
    xSql = xSql & "  J_見積依頼.登録フラグ = 0 "
    xSql = xSql & "  AND ( "
    xSql = xSql & "    ( "
    xSql = xSql & "      J_見積依頼.受付日付 > CASE "
    xSql = xSql & "        WHEN M_業者企業食材.企業反映日付 IS NULL "
    xSql = xSql & "        THEN ISNULL( "
    xSql = xSql & "          ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) "
    xSql = xSql & "          , '0000/00/00 00:00:00' "
    xSql = xSql & "        ) "
    xSql = xSql & "        ELSE CASE "
    xSql = xSql & "          WHEN ISNULL( "
    xSql = xSql & "            ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) "
    xSql = xSql & "            , '0000/00/00 00:00:00' "
    xSql = xSql & "          ) < M_業者企業食材.企業反映日付 "
    xSql = xSql & "          THEN M_業者企業食材.企業反映日付 "
    xSql = xSql & "          ELSE ISNULL( "
    xSql = xSql & "            ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) "
    xSql = xSql & "            , '0000/00/00 00:00:00' "
    xSql = xSql & "          ) "
    xSql = xSql & "          END "
    xSql = xSql & "        END "
    xSql = xSql & "      AND EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          'X' "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_業者企業食材_承認履歴 WITH (NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_業者企業食材_承認履歴.食材ID = J_見積依頼.食材ID "
    xSql = xSql & "          AND NOT EXISTS ( "
    xSql = xSql & "            SELECT "
    xSql = xSql & "              'X' "
    xSql = xSql & "            FROM "
    xSql = xSql & "              M_業者企業食材_承認履歴 AS 履歴判定 WITH (NOLOCK) "
    xSql = xSql & "            WHERE "
    xSql = xSql & "              履歴判定.食材ID = M_業者企業食材_承認履歴.食材ID "
    xSql = xSql & "              AND 履歴判定.更新日時 > M_業者企業食材_承認履歴.更新日時 "
    xSql = xSql & "          ) "
    xSql = xSql & "          AND M_業者企業食材_承認履歴.ｽﾃｰﾀｽ IN (2, 3, 8, 9) "
    xSql = xSql & "      ) "
    xSql = xSql & "      AND J_見積依頼.単価期間開始日 > CASE "
    xSql = xSql & "        WHEN M_業者企業食材.新単価開始日 = '9999/99/99' "
    xSql = xSql & "        THEN '0000/00/00' "
    xSql = xSql & "        ELSE M_業者企業食材.新単価開始日 "
    xSql = xSql & "        END "
    xSql = xSql & "    ) "
    xSql = xSql & "    OR J_見積依頼.食材ID = 0 " '業者企業食材マスタに登録されていないもの
    xSql = xSql & "  ) "
    xSql = xSql & ") "
 

    afCreateSQL_ProcessTarget = xSql

End Function

Function afCreateSQL_KensakuWhere_Shokuzai(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSQL_KensakuWhere_Shokuzai
'*  機能概要    : 検索条件(食材登録依頼)のSQL作成関数
'*  引数        : rParameterList : パラメータリスト
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xArray
    Dim xIdx

    xSql = ""
    If apblnIsShiire Then
        xSql = xSql & "      J_食材登録依頼.仕入先CD = ? "
        Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先コード, numeric(8, 0)
    Else
        xSql = xSql & "      J_食材登録依頼.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業コード, numeric(8, 0)
    End If
    '依頼日が範囲指定の場合
    If aplngIraiDayShitei = P_CON_DATE_SHITEI_MULTIPLE Then
        xSql = xSql & "      AND Left(J_食材登録依頼.受付日付, 10) BETWEEN ? AND ? "
        Call rParameterList.AddVarchar(apdateIraiDayDateFrom, 19) '依頼日From, varchar(19)
        Call rParameterList.AddVarchar(apdateIraiDayDateTo, 19)   '依頼日To, varchar(19)
    End If
    '対象が未処理の場合
    If aplngTargetShitei = P_CON_TARGET_SHORI_NOT_COMPLETE Then
        xSql = xSql & "      AND J_食材登録依頼.依頼取消区分 IN (1, 4) "
        xSql = xSql & "      AND J_食材登録依頼.削除フラグ = 0 "
        xSql = xSql & "      AND J_食材登録依頼.登録フラグ = 0 "
        xSql = xSql & "      AND NOT EXISTS ( "
        xSql = xSql & "       SELECT "
        xSql = xSql & "         'X' "
        xSql = xSql & "       FROM M_業者企業食材 WITH(NOLOCK) "
        xSql = xSql & "       WHERE "
        xSql = xSql & "         M_業者企業食材.業者CD = J_食材登録依頼.仕入先CD "
        xSql = xSql & "         AND M_業者企業食材.企業CD = J_食材登録依頼.企業CD "
        xSql = xSql & "         AND M_業者企業食材.企業食材CD = J_食材登録依頼.企業食材CD "
        xSql = xSql & ") "
    '対象が処理済の場合
    ElseIf aplngTargetShitei = P_CON_TARGET_SHORI_COMPLETE Then
        xSql = xSql & "      AND J_食材登録依頼.依頼取消区分 IN (1, 4) "
        xSql = xSql & "      AND J_食材登録依頼.削除フラグ = 0 "
        xSql = xSql & "      AND ( J_食材登録依頼.登録フラグ <> 0 "
        xSql = xSql & "        OR EXISTS ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "           'X' "
        xSql = xSql & "         FROM M_業者企業食材 WITH(NOLOCK) "
        xSql = xSql & "         WHERE "
        xSql = xSql & "           M_業者企業食材.業者CD = J_食材登録依頼.仕入先CD "
        xSql = xSql & "           AND M_業者企業食材.企業CD = J_食材登録依頼.企業CD "
        xSql = xSql & "           AND M_業者企業食材.企業食材CD = J_食材登録依頼.企業食材CD "
        xSql = xSql & "       ) ) "
    ElseIf aplngTargetShitei = P_CON_TARGET_SHORI_TORIKESHI Then
        xSql = xSql & "      AND (J_食材登録依頼.依頼取消区分 IN (2, 3) "
        xSql = xSql & "       OR J_食材登録依頼.削除フラグ = 1) "
    End If

    '企業食材コード絞り込み
    Select Case aplngKigyoShokuzaiCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrKigyoShokuzaiCodeFrom <> "" Then
                xSql = xSql & "AND J_食材登録依頼.企業食材CD = ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)          '企業食材コードFrom, varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrKigyoShokuzaiCode <> "" Then
                xArray = Split(apstrKigyoShokuzaiCode, vbLf)
                xSql = xSql & " AND J_食材登録依頼.企業食材CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call rParameterList.AddVarchar(Trim(xArray(xIdx)), 13)              '企業食材コード, numeric(13)
                Next
                xSql = xSql & ")"

            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrKigyoShokuzaiCodeFrom <> "" Then
                xSql = xSql & "AND J_食材登録依頼.企業食材CD Like ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom & "%", 14)    '企業食材コードFrom, varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrKigyoShokuzaiCodeFrom <> "" Then
                xSql = xSql & "AND J_食材登録依頼.企業食材CD > ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)          '企業食材コードFrom, varchar(13)
            End If
    
            If apstrKigyoShokuzaiCodeTo <> "" Then
                xSql = xSql & "AND J_食材登録依頼.企業食材CD < ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeTo, 13)            '企業食材コードTo, varchar(13)
            End If
    End Select

    '企業食材名称絞り込み
    If apstrKigyoShokuzaiName <> "" Then
        xSql = xSql & "     AND J_食材登録依頼.企業食材名称 Like ? "
        Call rParameterList.AddVarchar("%" & apstrKigyoShokuzaiName & "%", 52) '企業食材名称, varchar(50)
    End If


    afCreateSQL_KensakuWhere_Shokuzai = xSql

End Function

Function afCreateSQL_KensakuWhere_Mitsumori(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSQL_KensakuWhere_Mitsumori
'*  機能概要    : 検索条件(見積依頼)のSQL作成関数
'*  引数        : rParameterList : パラメータリスト
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xArray
    Dim xIdx
    
    xSql = ""
    If apblnIsShiire Then
        xSql = xSql & "      J_見積依頼.仕入先CD = ? "
        Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先コード, numeric(8, 0)
    Else
        xSql = xSql & "      J_見積依頼.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業コード, numeric(8, 0)
    End If
    xSql = xSql & "    AND NOT (J_食材登録依頼.ID IS NULL AND M_業者企業食材.食材ID IS NULL) "
    '依頼日が範囲指定の場合
    If aplngIraiDayShitei = P_CON_DATE_SHITEI_MULTIPLE Then
        xSql = xSql & "      AND J_見積依頼.見積依頼日 BETWEEN ? AND ? "
        Call rParameterList.AddVarchar(apdateIraiDayDateFrom, 19) '依頼日From, varchar(19)
        Call rParameterList.AddVarchar(apdateIraiDayDateTo, 19) '依頼日To, varchar(19)
    End If
    '見積回答期限が範囲指定の場合
    If aplngKaitouKigenShitei = P_CON_DATE_SHITEI_MULTIPLE Then
        xSql = xSql & "      AND J_見積依頼.見積回答期限 BETWEEN ? AND ? "
        Call rParameterList.AddVarchar(apdateKaitouKigenDateFrom, 19) '見積回答期限From, varchar(19)
        Call rParameterList.AddVarchar(apdateKaitouKigenDateTo, 19) '見積回答期限To, varchar(19)
    End If


    If aplngTargetShitei = P_CON_TARGET_SHORI_NOT_COMPLETE Then
        xSql = xSql & "    AND J_見積依頼.依頼取消区分 IN (1, 4) "
        xSql = xSql & "    AND J_見積依頼.削除フラグ = 0 "
        xSql = xSql & "    AND "
        xSql = xSql & afCreateSQL_ProcessTarget()
    ElseIf aplngTargetShitei = P_CON_TARGET_SHORI_COMPLETE Then
        xSql = xSql & "    AND J_見積依頼.依頼取消区分 IN (1, 4) "
        xSql = xSql & "    AND J_見積依頼.削除フラグ = 0 "
        xSql = xSql & "    AND NOT "
        xSql = xSql & afCreateSQL_ProcessTarget()
    ElseIf aplngTargetShitei = P_CON_TARGET_SHORI_TORIKESHI Then
        xSql = xSql & "      AND (J_見積依頼.依頼取消区分 IN (2, 3) "
        xSql = xSql & "       OR J_見積依頼.削除フラグ = 1) "
    End If

    '企業食材コード絞り込み
    Select Case aplngKigyoShokuzaiCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrKigyoShokuzaiCodeFrom <> "" Then
                xSql = xSql & "AND M_業者企業食材.企業食材CD = ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)          '企業食材コードFrom, varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrKigyoShokuzaiCode <> "" Then
                xArray = Split(apstrKigyoShokuzaiCode, vbLf)
                xSql = xSql & " AND M_業者企業食材.企業食材CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call rParameterList.AddVarchar(Trim(xArray(xIdx)), 13)              '企業食材コード, numeric(13)
                Next
                xSql = xSql & ")"

            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrKigyoShokuzaiCodeFrom <> "" Then
                xSql = xSql & "AND M_業者企業食材.企業食材CD Like ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom & "%", 14)    '企業食材コードFrom, varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrKigyoShokuzaiCodeFrom <> "" Then
                xSql = xSql & "AND M_業者企業食材.企業食材CD > ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)          '企業食材コードFrom, varchar(13)
            End If
    
            If apstrKigyoShokuzaiCodeTo <> "" Then
                xSql = xSql & "AND M_業者企業食材.企業食材CD < ? "
                Call rParameterList.AddVarchar(apstrKigyoShokuzaiCodeTo, 13)            '企業食材コードTo, varchar(13)
            End If
    End Select

    '企業食材名称絞り込み
    If apstrKigyoShokuzaiName <> "" Then
        xSql = xSql & "     AND M_業者企業食材.企業食材名称 Like ? "
        Call rParameterList.AddVarchar("%" & apstrKigyoShokuzaiName & "%", 52) '企業食材名称, varchar(50)
    End If

    afCreateSQL_KensakuWhere_Mitsumori = xSql

End Function

Function afCreateSQL_Tenpo_From_For_KigyoLogin(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSQL_Tenpo_From_For_KigyoLogin
'*  機能概要    : 企業ﾛｸﾞｲﾝ用店舗From句
'*  引数        : rParameterList : パラメータリスト
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql

    xSql = " SELECT DISTINCT"
	xSql = xSql & " [M_企業仕入先].[仕入先CD]"
	xSql = xSql & ",[M_企業仕入先].[企業CD]"
	xSql = xSql & ",[M_企業仕入先].[仕入先略称] AS 名称"
	xSql = xSql & ",0 AS 配送店舗CD"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK) "
	If aplngShiiresakiListWhere = 1 Then
		'企業のみで絞り込み
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, "0", "0", rParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業仕入先].[企業CD]"
		xSql = xSql & ")"
	Else
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択] WITH(NOLOCK) "
		xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
		xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	    '店舗ユーザ
	    xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] = ?"
	    xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = ?"
	    Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
		xSql = xSql & ")"
	End If
        
    afCreateSQL_Tenpo_From_For_KigyoLogin = xSql

End Function

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function

Function afIsExistSoftMeritShiiresaki()
'************************************************************************
'*  関数名      : Function afIsExistSoftMeritShiiresaki
'*  機能概要    : ソフメリ区分 = 1の企業が存在するかチェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afIsExistSoftMeritShiiresaki = False

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  [M_企業仕入先].企業CD "
    xSql = xSql & "FROM M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "    ON [M_企業仕入先].企業CD = [M_発注ｺﾝﾄﾛｰﾙ].企業CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [M_企業仕入先].企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [M_発注ｺﾝﾄﾛｰﾙ].ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsExistSoftMeritShiiresaki(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afIsExistSoftMeritShiiresaki = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function
    
Function afIsSoftMeritKigyo()
'************************************************************************
'*  関数名      : Function afIsSoftMeritKigyo
'*  機能概要    : ソフメリ区分 = 1の企業かチェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afIsSoftMeritKigyo = False

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  [M_発注ｺﾝﾄﾛｰﾙ].企業CD "
    xSql = xSql & "FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [M_発注ｺﾝﾄﾛｰﾙ].企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [M_発注ｺﾝﾄﾛｰﾙ].ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsSoftMeritKigyo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afIsSoftMeritKigyo = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

    
Function afSelectShiiresakiShortName(ByVal vShiiresakiCode)
'************************************************************************
'*  関数名      : Function afSelectShiiresakiShortName
'*  機能概要    : 仕入先略称略称を取得する
'*  引数        : ByVal vShiiresakiCode   :   仕入先CD
'*  戻り値      : 仕入先略称
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  仕入先略称 "
    xSql = xSql & "FROM M_仕入先 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  仕入先CD = ? "
    Call xParameterList.AddNumeric(vShiiresakiCode, 8, 0)      '仕入先CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectShiiresakiShortName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afSelectShiiresakiShortName = CStr(xDBResult.FirstData)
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

End Function

    
Function afSelectMTourokuMitsumoriIraiKaitou(vKigyoCode, vShiiresakiCode)
'************************************************************************
'*  関数名      : Function afSelectMTourokuMitsumoriIraiKaitou
'*  機能概要    : [M_登録見積依頼回答]を取得する
'*  引数        : ByVal vShiiresakiCode   :   仕入先CD
'*  戻り値      : 仕入先略称
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT 企業CD "            '0
    xSql = xSql & "  , 仕入先CD "             '1
    xSql = xSql & "  , 回答区分CD "           '2
    xSql = xSql & "  , 回答区分名称 "         '3
    xSql = xSql & "  , コメント必須ﾌﾗｸﾞ "     '4
    xSql = xSql & "FROM M_登録見積依頼回答 WITH(NOLOCK) "
    xSql = xSql & "WHERE (企業CD = 0 AND 仕入先CD = 0) "
    xSql = xSql & "  OR (企業CD = ? AND 仕入先CD = ?) "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)            '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vShiiresakiCode, 8, 0)       '仕入先CD, numeric(8, 0)
    xSql = xSql & "ORDER BY 企業CD DESC "
    xSql = xSql & "  , 仕入先CD DESC "
    xSql = xSql & "  , 回答区分CD "


    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectMTourokuMitsumoriIraiKaitou(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

        apMTourokuMitsumoriIraiKaitouhtml = ""
        If CLng(xDBResult.RecordTbl(0,0)) = 0 Then '専用回答区分が存在しない場合
    
            apMTourokuMitsumoriIraiKaitouhtml = "<select id=" & Chr(34) & "idIraiTorikeshiKaitouKubun" & Chr(34) & " name=" & Chr(34) & "idIraiTorikeshiKaitouKubun" & Chr(34) & " style=" & Chr(34) & "width:90%" & Chr(34) & ">"

            apMTourokuMitsumoriIraiKaitouhtml = apMTourokuMitsumoriIraiKaitouhtml & "<option value="& Chr(34) & Chr(34) &"></option>"

            For xIdx = 0 To UBound(xDBResult.RecordTbl, 2)
                apMTourokuMitsumoriIraiKaitouhtml = apMTourokuMitsumoriIraiKaitouhtml & "<option value=" & Chr(34) & xDBResult.RecordTbl(2, xIdx) & xDBResult.RecordTbl(4, xIdx) & Chr(34) & ">" & xDBResult.RecordTbl(3, xIdx) & "</option>"
            Next
            apMTourokuMitsumoriIraiKaitouhtml = apMTourokuMitsumoriIraiKaitouhtml & "</select>"
        Else
            apMTourokuMitsumoriIraiKaitouhtml = "<select id=" & Chr(34) & "idIraiTorikeshiKaitouKubun" & Chr(34) & " name=" & Chr(34) & "idIraiTorikeshiKaitouKubun" & Chr(34) & " style=" & Chr(34) & "width:90%" & Chr(34) & ">"

            apMTourokuMitsumoriIraiKaitouhtml = apMTourokuMitsumoriIraiKaitouhtml & "<option value="& Chr(34) & Chr(34) &"></option>"

            For xIdx = 0 To UBound(xDBResult.RecordTbl, 2)
                If CLng(xDBResult.RecordTbl(0,xIdx)) <> 0 Then
                    apMTourokuMitsumoriIraiKaitouhtml = apMTourokuMitsumoriIraiKaitouhtml & "<option value=" & Chr(34) & xDBResult.RecordTbl(2, xIdx) & xDBResult.RecordTbl(4, xIdx) & Chr(34) & ">" & xDBResult.RecordTbl(3, xIdx) & "</option>"
                End If
            Next
            apMTourokuMitsumoriIraiKaitouhtml = apMTourokuMitsumoriIraiKaitouhtml & "</select>"
        End If

        afSelectMTourokuMitsumoriIraiKaitou = True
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

End Function

Function afGetYoubi(ByVal vDate)
'************************************************************************
'*  関数名      : Function afGetYoubi
'*  機能概要    : 日付から曜日を返す
'*  引数        : ByVal vDate : 日付(IN)
'*  戻り値      : 曜日
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xlngYoubi

    xlngYoubi = Weekday(vDate)
    Select Case xlngYoubi
    Case 1
        afGetYoubi = "(日)"
    Case 2
        afGetYoubi = "(月)"
    Case 3
        afGetYoubi = "(火)"
    Case 4
        afGetYoubi = "(水)"
    Case 5
        afGetYoubi = "(木)"
    Case 6
        afGetYoubi = "(金)"
    Case 7
        afGetYoubi = "(土)"
    End Select


End Function

Function afGetStatusName(ByVal vStatusKubun)
'************************************************************************
'*  関数名      : Function afGetStatusName
'*  機能概要    : ステータス値から名称を返す
'*  引数        : ByVal vStatusKubun : 日付(IN)
'*  戻り値      : ステータス名
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xstrStatusName

    Select Case CLng(vStatusKubun)
    Case P_CON_STATUS_KUBUN_NOT_SHORI                   '未処理
        xstrStatusName = "未処理"
    Case P_CON_STATUS_KUBUN_FINISH_SHORI                '処理済
        xstrStatusName = "処理済"
    Case P_CON_STATUS_KUBUN_IRAI_TORIKESHI_NOT_FINISH   '依頼取消未確定
        xstrStatusName = "依頼取消"
    Case P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH       '依頼取消確定済
        xstrStatusName = "依頼取消確定済"
    Case P_CON_STATUS_KUBUN_IRAI_TORIKESHI_REJECT       '依頼取消却下
        xstrStatusName = "依頼取消却下"
    End Select

    afGetStatusName = xstrStatusName

End Function

Sub asCreateHtml_IraiTorikeshiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_IraiTorikeshiLayer() 
'*  機能概要    : 依頼取消レイヤhtml
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>

<div id="divIraiTorikeshi" style="height:auto;" class="PopupWrapper">

	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">
            <% If apblnIsShiire Then %>
                依頼取消
            <% Else %>
                依頼取消確認
            <% End If %>
		</div>
		<img id="btnIraiTrikeshiPopupColoser" src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER)%>" class="img_button PopupCloser" alt="閉じる" style="float:right;" onclick="cfClosePopup()">
		<div style="clear:both;">
		</div>
	</div>
    
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_IraiTorikeshi" class="nodisp messageBlock" style="width:100%;text-align:center;padding: 20px 20px 0px 20px;height:auto;">
        <div id="spanMessage_IraiTorikeshi" class="forMessage"></div>
        <p><br /></p>
    </div>
    <div id="divIraiTorikeshiLayerInput">
        <form id="frmIraiTorikeshiLayer" name="frmIraiTorikeshiLayer">
            <table>
                <tr>
                    <td class="cell_header cell_center" style="width:600px;">
                        <span id="idIraiTorikeshiTargetName"></span>
                    </td>
                </tr>
            </table>

            <div style="padding:10px 10px 10px 10px;width:auto;">
                <br />

                <table style="width:100%">
                    <tr style="width:100%">
                        <td class="cell_header cell_center" style="width:20%;">
                            回答区分
                        </td>
                        <td class="cell_field cell_left" style="width:80%;">
                            <% = apMTourokuMitsumoriIraiKaitouhtml %>
                            <span id="spanIraiTorikeshiKaitouKubun"></span>
                        </td>
                    </tr>
                </table>
                <br />

	            <div id="idIraiTorikeshiCommentInputBody" style="width:100%">
                    
                    <span id="spanIraiTorikeshiShiiresakiCommentLabel"style="text-align:left;vertical-align:bottom;font-weight:bold;">
                        
                    </span>
                    <div class="cell_field" style="height:auto;min-height:100px;width:98%;">
                        <div id="divIraiTorikeshiShiiresakiComment" class="left" style="width:100%;padding-top:5px;">
                            <textarea id="strIraiTorikeshiShiiresakiComment" class="txtCode" style="width:100%;"></textarea>
                            <input type="hidden" id="strIraiTorikeshiCommentTemp" />
                            <span id="spanIraiTorikeshiShiiresakiCount">最大全角100文字 ※改行は全角1文字としてカウントします。</span>
                        </div>
                        <span id="spanIraiTorikeshiShiiresakiComment"></span>
                    </div>

                    <br />
                    <span style="text-align:left;vertical-align:bottom;font-weight:bold;">
                        ○企業からのコメント
                    </span>

                    <div id="idIraiTorikeshiKigyoComment" class="cell_field" style="height:auto;min-height:100px;width:98%;">
                        <div id="divIraiTorikeshiKigyoComment" class="left" style="width:100%;padding-top:5px;">
                            <textarea id="strIraiTorikeshiKigyoComment" class="txtCode" style="width:100%;"></textarea>
                            <input type="hidden" id="Hidden1" />
                            <span id="spanIraiTorikeshiKigyoCount">最大全角100文字 ※改行は全角1文字としてカウントします。</span>
                        </div>
                        <span id="spanIraiTorikeshiKigyoComment"></span>
                    </div>
                    
                    <% If apblnIsShiire Then %>
                        <div style="width: 100%" id="divIraiTorikeshi_Button_Shiiresaki">
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_EXECUTE) %>" name="imgInsert_Execute" class="img_button right" style="margin: 10px 10px 0px 0px;"
                            onclick="asIraiTorikeshi_Common(<%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE) %>)" alt="実行" title="実行" />
                        </div>
                    <% Else %>
                        <div style="width: 100%" id="divIraiTorikeshi_Button_Kigyo">
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_REJECT) %>" name="imgInsert_Reject" class="img_button right" style="margin: 10px 10px 0px 0px;"
                            onclick="asIraiTorikeshi_Common(<%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_REJECT) %>)" alt="却下" title="却下" />
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SHONIN) %>" name="imgInsert_Shonin" class="img_button right" style="margin: 10px 10px 0px 0px;"
                            onclick="asIraiTorikeshi_Common(<%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_SHONIN) %>)" alt="承認" title="承認" />
                        </div>
                    <% End If %>
	            </div>
            </div>

            <input type="hidden" id="hidIraiTorikeshiTargetID"              value="" />
            <input type="hidden" id="hidIraiTorikeshiTargetIdx"             value="" />
            <input type="hidden" id="hidIraiTorikeshiMode"                  value="" />

        </form>
    </div>
</div>
<%
End Sub

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub
%>
