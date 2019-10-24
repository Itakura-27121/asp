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
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.22  新規作成 by 力久
'*              : Rev 17.5.11  No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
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
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    If apblnIsShiire Then
        apstrKigyoCode              = apRequestDataMap.GetStr("strKigyoCd")
        apblnTankaEndDayAllUpdate   = apRequestDataMap.GetLng("blnTankaEndDayAllUpdate", 0)
    Else
        apstrShiiresakiCode         = apRequestDataMap.GetStr("lngShiiresaki")
    End If

    aplngEntryType              = apRequestDataMap.GetLng("lngEntryType", P_CON_ENTRY_TYPE_ALL)
    aplngIraiDayShitei          = apRequestDataMap.GetLng("lngIraiDayShitei", P_CON_DATE_SHITEI_MULTIPLE)
    aplngKaitouKigenShitei      = apRequestDataMap.GetLng("lngKaitouKigenShitei", P_CON_DATE_SHITEI_MULTIPLE)
    aplngTargetShitei           = apRequestDataMap.GetLng("lngTargetShitei", P_CON_TARGET_SHORI_NOT_COMPLETE)
    
    apdateIraiDayDateFrom       = apRequestDataMap.GetStr("dateIraiDayDateFrom")
    apdateIraiDayDateTo         = apRequestDataMap.GetStr("dateIraiDayDateTo")
    apdateKaitouKigenDateFrom   = apRequestDataMap.GetStr("dateKaitouKigenDateFrom")
    apdateKaitouKigenDateTo     = apRequestDataMap.GetStr("dateKaitouKigenDateTo")

    aplngKigyoShokuzaiCodeMethod    = apRequestDataMap.GetLng("lngKigyoShokuzaiCodeShiteiMethod", P_CON_TARGET_SHORI_NOT_COMPLETE)
    apstrKigyoShokuzaiCodeFrom      = apRequestDataMap.GetStr("strKigyoShokuzaiCodeFrom")
    apstrKigyoShokuzaiCodeTo        = apRequestDataMap.GetStr("strKigyoShokuzaiCodeTo")
    apstrKigyoShokuzaiCode          = apRequestDataMap.GetStr("strKigyoShokuzaiCode")
    apstrKigyoShokuzaiName          = apRequestDataMap.GetStr("strKigyoShokuzaiName")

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
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    
    Const IDX_SHOKUZAI_IRAI_KENSU   = 4
    Const IDX_MITSUMORI_IRAI_KENSU  = 6
    Dim xIdx
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apstrSourceId = "" Then

    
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
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 明細存在チェック
    '--------------------------------------------------------
    If apstrSourceId = "" Then
        For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If Not apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_IRAI_KENSU, xIdx) = 0 Then
                Exit Sub
            End If
            If Not apMeisaiDBResult.RecordTbl(IDX_MITSUMORI_IRAI_KENSU, xIdx) = 0 Then
                Exit Sub
            End If
        Next
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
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
    xSql = xSql & "DELETE FROM WJ_登録依頼ｻﾏﾘ "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    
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
    xSql = xSql & "INSERT INTO WJ_登録依頼ｻﾏﾘ "
    xSql = xSql & " (SESSIONID "
    xSql = xSql & ", 作成日時 "
    xSql = xSql & ", サーバー名 "
    xSql = xSql & ", 企業CD "
    xSql = xSql & ", 企業略称 "
    xSql = xSql & ", 仕入先CD "
    xSql = xSql & ", 仕入先略称 "
    '種別が食材登録依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_SHOKUZAI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then
        xSql = xSql & ", 食材登録依頼件数 "
        xSql = xSql & ", 食材登録最新依頼日 "
    End If
    '種別が見積依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_MITSUMORI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then
        xSql = xSql & ", 見積依頼件数 "
        xSql = xSql & ", 見積最新依頼日 "
    End If
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "  ? "
    xSql = xSql & "  , ? "
    xSql = xSql & "  , ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    If apblnIsShiire Then
        xSql = xSql & "  , M_企業.企業CD "
        xSql = xSql & "  , M_企業.企業略称 "
        xSql = xSql & "  , 0 "
        xSql = xSql & "  , '' "
    Else
        xSql = xSql & "  , 0 "
        xSql = xSql & "  , '' "
        xSql = xSql & "  , M_仕入先.仕入先CD "
        xSql = xSql & "  , M_仕入先.仕入先略称 "
    End If
    '-------------------------------------------------------------------------------
    '   食材登録依頼
    '-------------------------------------------------------------------------------
    '種別が食材登録依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_SHOKUZAI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then
        xSql = xSql & "  , IsNull(TMP食材登録依頼.食材登録依頼件数, 0) "
        xSql = xSql & "  , IsNull(TMP食材登録依頼.食材登録最新依頼日, '') AS 食材登録最新依頼日 "
    End If
    '種別が見積依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_MITSUMORI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then
        xSql = xSql & "  , IsNull(TMP見積依頼.見積依頼件数, 0) "
        xSql = xSql & "  , IsNull(TMP見積依頼.見積最新依頼日, '') AS 見積最新依頼日 "
    End If
    If apblnIsShiire Then
        xSql = xSql & "FROM M_企業 WITH(NOLOCK) "
        xSql = xSql & "  INNER JOIN M_企業仕入先 WITH(NOLOCK) "
        xSql = xSql & "    ON M_企業.企業CD = M_企業仕入先.企業CD "
        xSql = xSql & "  INNER JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
        xSql = xSql & "    ON M_企業.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
        xSql = xSql & "   AND M_企業仕入先.仕入先CD = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先コード, numeric(8, 0)
    Else
        xSql = xSql & "FROM M_仕入先 WITH(NOLOCK) "
        xSql = xSql & "  INNER JOIN M_企業仕入先 WITH(NOLOCK) "
        xSql = xSql & "    ON M_仕入先.仕入先CD = M_企業仕入先.仕入先CD "
        xSql = xSql & "   AND M_企業仕入先.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業コード, numeric(8, 0)
    
        If Not apblnIsShiire Then
            xSql = xSql & "      INNER JOIN (" & afCreateSQL_Tenpo_From_For_KigyoLogin(xParameterList) & ") AS TMP_店舗選択 "
            xSql = xSql & "        ON M_企業仕入先.企業CD = TMP_店舗選択.企業CD "
            xSql = xSql & "       AND M_企業仕入先.仕入先CD = TMP_店舗選択.仕入先CD "
        End If
    End If
    '種別が食材登録依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_SHOKUZAI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then
        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & "    SELECT "
        If apblnIsShiire Then
            xSql = xSql & "      企業CD "
        Else
            xSql = xSql & "      仕入先CD "
        End If
        xSql = xSql & "      , COUNT(J_食材登録依頼.ID) AS 食材登録依頼件数 "
        xSql = xSql & "      , REPLACE(CAST(MAX(受付日付) AS DATE), '-', '/') AS 食材登録最新依頼日 "
        xSql = xSql & "    FROM J_食材登録依頼 WITH(NOLOCK) "
        xSql = xSql & "    WHERE "
       
        xSql = xSql & afCreateSQL_KensakuWhere_Shokuzai(xParameterList)
    
        xSql = xSql & "    GROUP BY "
        If apblnIsShiire Then
            xSql = xSql & "      企業CD "
            xSql = xSql & "  ) TMP食材登録依頼 "
            xSql = xSql & "    ON M_企業.企業CD = TMP食材登録依頼.企業CD "
        Else
            xSql = xSql & "      仕入先CD "
            xSql = xSql & "  ) TMP食材登録依頼 "
            xSql = xSql & "    ON M_仕入先.仕入先CD = TMP食材登録依頼.仕入先CD "
        End If
    End If

    '-------------------------------------------------------------------------------
    '   見積依頼
    '-------------------------------------------------------------------------------
    '種別が見積依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_MITSUMORI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then
        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & "    SELECT "
        If apblnIsShiire Then
            xSql = xSql & "      J_見積依頼.企業CD "
        Else
            xSql = xSql & "      J_見積依頼.仕入先CD "
        End If
        xSql = xSql & "      , COUNT(J_見積依頼.ID) AS 見積依頼件数 "
        xSql = xSql & "      , MAX(見積依頼日) AS 見積最新依頼日 "
        xSql = xSql & "    FROM J_見積依頼 WITH(NOLOCK) "
        xSql = xSql & "      LEFT JOIN M_業者企業食材 WITH(NOLOCK) "
        xSql = xSql & "        ON J_見積依頼.食材ID = M_業者企業食材.食材ID "
        xSql = xSql & "      LEFT JOIN J_食材登録依頼 WITH(NOLOCK) "
        xSql = xSql & "        ON J_見積依頼.企業CD = J_食材登録依頼.企業CD "
        xSql = xSql & "       AND J_見積依頼.企業食材CD = J_食材登録依頼.企業食材CD "
        xSql = xSql & "       AND J_食材登録依頼.削除ﾌﾗｸﾞ = 0 "
    
        If Not apblnIsShiire Then
            xSql = xSql & "      INNER JOIN (" & afCreateSQL_Tenpo_From_For_KigyoLogin(xParameterList) & ") AS TMP_店舗選択 "
            xSql = xSql & "        ON J_見積依頼.企業CD = TMP_店舗選択.企業CD "
            xSql = xSql & "       AND J_見積依頼.仕入先CD = TMP_店舗選択.仕入先CD "
        End If
        xSql = xSql & "    WHERE "

        xSql = xSql & afCreateSQL_KensakuWhere_Mitsumori(xParameterList)

        xSql = xSql & "    GROUP BY "
        If apblnIsShiire Then
            xSql = xSql & "      J_見積依頼.企業CD "
            xSql = xSql & "  ) TMP見積依頼 "
            xSql = xSql & "    ON M_企業.企業CD = TMP見積依頼.企業CD "
        Else
            xSql = xSql & "      J_見積依頼.仕入先CD "
            xSql = xSql & "  ) TMP見積依頼 "
            xSql = xSql & "    ON M_仕入先.仕入先CD = TMP見積依頼.仕入先CD "
        End If

    End If

    xSql = xSql & "WHERE 1 = 1 "
    If apblnIsShiire Then
        xSql = xSql & "  AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "
        If apstrKigyoCode <> "" And apstrKigyoCode <> "0" Then
            xSql = xSql & "  AND M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
            Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)        '企業コード, numeric(8, 0)
        End If
        xSql = xSql & "ORDER BY "
        xSql = xSql & "  M_企業.企業略称 "
        xSql = xSql & "  , M_企業.企業CD "
    Else
        If apstrShiiresakiCode <> "" And apstrShiiresakiCode <> "0" Then
            xSql = xSql & "  AND M_企業仕入先.仕入先CD = ? "
            Call xParameterList.AddNumeric(apstrShiiresakiCode, 8, 0)   '仕入先コード, numeric(8, 0)
        End If
        xSql = xSql & "ORDER BY "
        xSql = xSql & "  M_仕入先.仕入先略称 "
        xSql = xSql & "  , M_仕入先.仕入先CD "
    End If

    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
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
    afInsertWork_MeisaiSearch = True
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 企業CD "                '0
    xSql = xSql & ", 企業略称 "             '1
    xSql = xSql & ", 仕入先CD "             '2
    xSql = xSql & ", 仕入先略称 "           '3
    xSql = xSql & ", 食材登録依頼件数 "     '4
    xSql = xSql & ", 食材登録最新依頼日 "   '5
    xSql = xSql & ", 見積依頼件数 "         '6
    xSql = xSql & ", 見積最新依頼日 "       '7
    xSql = xSql & " FROM WJ_登録依頼ｻﾏﾘ WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
        
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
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

    If apblnIsShiire Then
        xStyle = ""
    Else
        xStyle = "border-color:blue;"
    End If

    Dim xArray

    If apstrSourceId = "" Then
        '検索ボタン押下時

%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin-top : 5px;margin-bottom : 5px;<%cwStr(xStyle)%>">
        <table>
        <tr>
            <td width="90px">
                表示対象
            </td>
            <td>：</td>
            <td width="340px">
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
            <td width="90px">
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
        <tr>
            <td>
                種別
            </td>
            <td>：</td>
            <td>
                <%
                Select Case aplngEntryType
                Case P_CON_ENTRY_TYPE_SHOKUZAI
                    cwStr("食材登録依頼")
                Case P_CON_ENTRY_TYPE_MITSUMORI
                    cwStr("見積依頼")
                Case P_CON_ENTRY_TYPE_ALL
                    cwStr("全て")
                End Select
                %>
            </td>
            <% If apblnIsShiire Then %>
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
            <% Else %>
            <td>
            </td>
            <td></td>
            <td>
            </td>
            <% End If %>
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
            <td>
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
<div id="divResult_MeisaiSearch">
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
%>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
    'For xIdx = 0 To 5
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult"     value="0" />
<input type="hidden" id="strWorkCreateDate"         value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="hidstrKigyoCd"             value="<% cwStr(apstrKigyoCode) %>" />
<input type="hidden" id="hidstrShiiresakiCd"        value="<% cwStr(apstrShiiresakiCode) %>" />
<input type="hidden" id="hidSelectRecordNum"/>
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
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
<tr>
    <% If apblnIsShiire Then %>
        <td class="cell_header cell_center" width="100px" nowrap>企業名</td>
    <% Else %>
        <td class="cell_header cell_center" width="100px" nowrap>仕入先名</td>
    <% End If %>
    <% '種別が食材登録依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_SHOKUZAI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then %>
        <td class="cell_header cell_center" width="110px" nowrap>食材登録依頼件数</td>
        <td class="cell_header cell_center" width="150px" nowrap>食材登録最新依頼日</td>
    <% End If
    '種別が見積依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_MITSUMORI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then %>
        <td class="cell_header cell_center" width="110px" nowrap>見積依頼件数</td>
        <td class="cell_header cell_center" width="150px" nowrap>見積最新依頼日</td>
    <% End If %>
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
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Const IDX_KIGYO_CODE            = 0
    Const IDX_KIGYO_NAME            = 1
    Const IDX_SHIIRESAKI_CODE       = 2
    Const IDX_SHIIRESAKI_NAME       = 3
    Const IDX_SHOKUZAI_IRAI_KENSU   = 4
    Const IDX_SHOKUZAI_IRAI_DAY     = 5
    Const IDX_MITSUMORI_IRAI_KENSU  = 6
    Const IDX_MITSUMORI_IRAI_DAY    = 7

    Dim xKigyoCode
    Dim xShiiresakiCode
    Dim xName
    
    If apblnIsShiire Then
        xName = apMeisaiDBResult.RecordTbl(IDX_KIGYO_NAME, vIdx)
    Else
        xName = apMeisaiDBResult.RecordTbl(IDX_SHIIRESAKI_NAME, vIdx)
    End If
    xKigyoCode = apMeisaiDBResult.RecordTbl(IDX_KIGYO_CODE, vIdx)
    xShiiresakiCode = apMeisaiDBResult.RecordTbl(IDX_SHIIRESAKI_CODE, vIdx)
%>
<tr>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(xName) %>
    </td>
    <% '種別が食材登録依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_SHOKUZAI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then %>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText"  onclick="asShokuzaiSearch(<% cwStr(xKigyoCode)%>, <% cwStr(xShiiresakiCode)%>, <%cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_IRAI_KENSU, vIdx)) %>)"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_IRAI_KENSU, vIdx)) %></span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_IRAI_DAY, vIdx)) %>
    </td>
    <% End If
    '種別が見積依頼、もしくは全ての場合
    If aplngEntryType = P_CON_ENTRY_TYPE_MITSUMORI Or aplngEntryType = P_CON_ENTRY_TYPE_ALL Then %>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText" onclick="asMitsumoriSearch(<% cwStr(xKigyoCode)%>, <% cwStr(xShiiresakiCode)%>, <%cwStr(apMeisaiDBResult.RecordTbl(IDX_MITSUMORI_IRAI_KENSU, vIdx)) %>)"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_MITSUMORI_IRAI_KENSU, vIdx)) %></span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MITSUMORI_IRAI_DAY, vIdx)) %>
    </td>
    <% End If %>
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
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
