<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb40/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai_itiran.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.2.1   No.17_088 勤怠大改修PJ_2次（s-682） 勤怠2018対応 by 吉村
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) テーブルヘッダ固定 by 吉村
'*              : Rev 22.4.4  No.355 【保守対応】営業コメント照会で表示店舗がおかしい不具合(help-7651) by 松尾
'*              : Rev 22.7.7  No.301_ios15-ipados15対応  スクロール時に列サイズがずれる不具合 by 村山
'************************************************************************
Dim xTenpoArray
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)

    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    
    apintTenpoIndex             = apRequestDataMap.GetStr("intTenpo")
    If apstrSourceId = "" Then
        apintSearchContent          = apRequestDataMap.GetInt("intSearchContent", P_CON_SEARCH_CONTENT_ITIRAN)
        apintSearchCondition        = apRequestDataMap.GetInt("intSearchCondition", P_CON_SEARCH_CONDITION_URIAGE)
        apintTaishoKikan            = apRequestDataMap.GetInt("intTaishoKikan", P_CON_TAISHO_KIKAN_RANGE)
        apdateTaishoKikanFrom       = apRequestDataMap.GetStr("dateTaishoKikanFrom")
        apdateTaishoKikanTo         = apRequestDataMap.GetStr("dateTaishoKikanTo")
        apintCommentState           = apRequestDataMap.GetInt("intCommentState", P_CON_COMMENT_ALL)
        xTenpoArray = Split(apintTenpoIndex, ",")
        If apblnIsTenpo Then
            '店舗起動の場合は、閲覧店舗のみ
            apintTenpoIndex             = apRequestDataMap.GetStr("hidAllTenpo")
        End If
    Else
        apintSearchContent          = apRequestDataMap.GetInt("hidSearchContent", P_CON_SEARCH_CONTENT_ITIRAN)
        apintSearchCondition        = apRequestDataMap.GetInt("hidSearchCondition", P_CON_SEARCH_CONDITION_URIAGE)
        apintTaishoKikan            = apRequestDataMap.GetInt("hidTaishoKikan", P_CON_TAISHO_KIKAN_RANGE)
        apdateTaishoKikanFrom       = apRequestDataMap.GetStr("hidTaishoKikanFrom")
        apdateTaishoKikanTo         = apRequestDataMap.GetStr("hidTaishoKikanTo")
        apintCommentState           = apRequestDataMap.GetInt("hidCommentState", P_CON_COMMENT_ALL)
    End If
    
    apintOutPutKbn              = P_CON_OUTPUT_KUBUN_TENPO
    
    apstrMoveFrom                   = apRequestDataMap.GetStr("hidMoveFromWindow")
    apstrSelUriageDate              = ""
    apintSelTenpoCd                 = 0
    If apstrMoveFrom = P_CON_MOVE_WINDOW Then
        If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
            apstrSelUriageDate          = apRequestDataMap.GetStr("hidMoveSelUriageDate")
        Else
            apintSelTenpoCd             = apRequestDataMap.GetInt("hidMoveSelTenpoIdx", 0)
        End If
    Else
        apstrSelUriageDate          = apRequestDataMap.GetStr("strSelUriageDate_itiran")
        apintSelTenpoCd             = apRequestDataMap.GetInt("intSelTenpoCd_itiran", 0)
    End If
    apintCurrentPage            = apRequestDataMap.GetInt("hidCurrentPage", 0)
 
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    
    '--------------------------------------------------------
    ' ワークテーブルのデータ削除・データ作成
    '--------------------------------------------------------
    If apstrSourceId = "" Then
        ' ワークテーブル内のデータ事前削除
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        ' 検索結果を全てワークテーブルに登録
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    ' 件数取得
    '--------------------------------------------------------
    If Not afGetDataCount() Then
        Exit Sub
    End If

    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 条件指定内容設定
    '--------------------------------------------------------
    '検索条件
    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        ' 売上日リストを取得
        If Not afGetUriageList() Then
            Exit Sub
        End If
        If apstrSourceId = "" And apstrSelUriageDate = "" Then
            apstrSelUriageDate = aparrUriageRecordTbl(0, 0)
        End If
    End If

    ' 店舗リストを取得
    If Not afGetTenpoList() Then
        Exit Sub
    End If
    If apintSearchCondition = P_CON_SEARCH_CONDITION_TENPO Then
        If apstrSourceId = "" And apintSelTenpoCd = 0 Then
            apintSelTenpoCd = aparrTenpoRecordTbl(0, 0)
        End If
    End If
  
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 合計の作成
    '--------------------------------------------------------
    If Not afMakeGokei() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 勤怠入力使用可能フラグを取得
    '--------------------------------------------------------
    apblnUseKintai = True
	If Not cfCheckUseFunction_t("TBF050", False) Then
        apblnUseKintai = False
	End if
    
End Sub

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WTA_営業日報_状況一覧] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.2.1   No.17_088 勤怠大改修PJ_2次（s-682） 勤怠2018対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    Dim xArrayTenpoSelect
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WTA_営業日報_状況一覧] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名称]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗表示順]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[売上予算客数]"
    xSql = xSql & ",[売上予算金額]"
    xSql = xSql & ",[売上実績客数]"
    xSql = xSql & ",[売上実績金額]"
    xSql = xSql & ",[勤怠ﾃﾞｰﾀ区分]"
    xSql = xSql & ",[人件費ﾃﾞｰﾀ区分]"
    xSql = xSql & ",[日報ﾃﾞｰﾀ区分]"
    xSql = xSql & ",[回答者数_店舗]"
    xSql = xSql & ",[未確認者数_店舗]"
    xSql = xSql & ",[未回答者数_店舗]"
    xSql = xSql & ",[回答要求待ち数_自]"
    xSql = xSql & ",[未確認者数_自]"
    xSql = xSql & ",[未回答者数_自]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [ｻｰﾊﾞｰ名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    xSql = xSql & ",[WK_店舗].[企業CD]"
    xSql = xSql & ",[M_企業].[企業略称]"
    xSql = xSql & ",[WK_店舗].[店舗CD]"
    xSql = xSql & ",[WK_店舗].[表示順]"
    xSql = xSql & ",[WK_店舗].[店舗名称]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",ISNULL([A_日別売上予算F].[客数],0) AS [売上予算客数]"
    xSql = xSql & ",ISNULL([A_日別売上予算F].[金額],0) AS [売上予算金額]"
    xSql = xSql & ",ISNULL([A_日別売上F].[客数],0) AS [売上実績客数]"
    '売上実績金額
    xSql = xSql & ",(CASE WHEN [M_売上基本].[分析金額]=0 THEN ISNULL([A_日別売上F].[総売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "  ELSE (CASE WHEN [M_売上基本].[分析金額]=1 THEN ISNULL([A_日別売上F].[総売上],0)"
    xSql = xSql & "        ELSE (CASE WHEN [M_売上基本].[分析金額]=2 THEN ISNULL([A_日別売上F].[純売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "              ELSE ISNULL([A_日別売上F].[純売上],0)"
    xSql = xSql & "              END)"
    xSql = xSql & "        END)"
    xSql = xSql & "  END"
    xSql = xSql & " ) AS [売上実績金額]"
    '勤怠(0：エラー、1：正常、9：データなし)
    xSql = xSql & ",(CASE WHEN (CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠エラー2018.[店舗CD] ELSE [W勤怠ｴﾗｰ].[店舗CD] END) IS NOT NULL THEN 0"
    xSql = xSql & "  ELSE"
    xSql = xSql & "       (CASE WHEN"
    xSql = xSql & "             (CASE WHEN [M_売上基本].[分析金額]=0 THEN ISNULL([A_日別売上F].[総売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "              ELSE (CASE WHEN [M_売上基本].[分析金額]=1 THEN ISNULL([A_日別売上F].[総売上],0)"
    xSql = xSql & "                    ELSE (CASE WHEN [M_売上基本].[分析金額]=2 THEN ISNULL([A_日別売上F].[純売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "                          ELSE ISNULL([A_日別売上F].[純売上],0)"
    xSql = xSql & "                          END)"
    xSql = xSql & "                    END)"
    xSql = xSql & "              END) > 0 THEN"
    xSql = xSql & "              (CASE WHEN (CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠実績2018.[実労働時間] ELSE [W勤怠ﾃﾞｰﾀ].[実労働時間] END) <> 0"
    xSql = xSql & "               THEN 1"
    xSql = xSql & "               ELSE 0"
    xSql = xSql & "               END)"
    xSql = xSql & "        ELSE"
    xSql = xSql & "              (CASE WHEN (CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠実績2018.[実労働時間] ELSE [W勤怠ﾃﾞｰﾀ].[実労働時間] END) <> 0"
    xSql = xSql & "               THEN 1"
    xSql = xSql & "               ELSE 9"
    xSql = xSql & "               END)"
    xSql = xSql & "        END)"
    xSql = xSql & "  END"
    xSql = xSql & " ) AS [勤怠ﾃﾞｰﾀ区分]"
    '人件費(0：エラー、1：正常、9：データなし)
    xSql = xSql & ",(CASE WHEN (CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠エラー2018.[店舗CD] ELSE [W勤怠ｴﾗｰ].[店舗CD] END) IS NOT NULL THEN 0"
    xSql = xSql & "  ELSE"
    xSql = xSql & "       (CASE WHEN"
    xSql = xSql & "             (CASE WHEN [M_売上基本].[分析金額]=0 THEN ISNULL([A_日別売上F].[総売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "              ELSE (CASE WHEN [M_売上基本].[分析金額]=1 THEN ISNULL([A_日別売上F].[総売上],0)"
    xSql = xSql & "                    ELSE (CASE WHEN [M_売上基本].[分析金額]=2 THEN ISNULL([A_日別売上F].[純売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "                          ELSE ISNULL([A_日別売上F].[純売上],0)"
    xSql = xSql & "                          END)"
    xSql = xSql & "                    END)"
    xSql = xSql & "              END) > 0 THEN"
    xSql = xSql & "              (CASE WHEN (CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠実績2018.[実労働時間] ELSE [W勤怠ﾃﾞｰﾀ].[実労働時間] END) <> 0"
    xSql = xSql & "               THEN"
    xSql = xSql & "                   (CASE WHEN ISNULL((CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠人件費2018.[店舗CD] ELSE [W勤怠_人件費].[人件費最新ﾌﾗｸﾞ] END), 0) <> 0"
    xSql = xSql & "                    THEN 1"
    xSql = xSql & "                    ELSE 0"
    xSql = xSql & "                    END)"
    xSql = xSql & "               ELSE 0"
    xSql = xSql & "               END)"
    xSql = xSql & "        ELSE"
    xSql = xSql & "              (CASE WHEN (CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠実績2018.[実労働時間] ELSE [W勤怠ﾃﾞｰﾀ].[実労働時間] END) <> 0"
    xSql = xSql & "               THEN"
    xSql = xSql & "                   (CASE WHEN ISNULL((CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠人件費2018.[店舗CD] ELSE [W勤怠_人件費].[人件費最新ﾌﾗｸﾞ] END), 0) <> 0"
    xSql = xSql & "                    THEN 1"
    xSql = xSql & "                    ELSE 0"
    xSql = xSql & "                    END)"
    xSql = xSql & "               ELSE 9"
    xSql = xSql & "               END)"
    xSql = xSql & "        END)"
    xSql = xSql & "  END"
    xSql = xSql & " ) AS [人件費最新ﾌﾗｸﾞ]"
    '日報(0：エラー、1：正常、9：データなし)
    xSql = xSql & ",(CASE WHEN [A_営業日報_ﾍｯﾀﾞｰF].[店舗CD] IS NOT NULL THEN 1"
    xSql = xSql & "  ELSE"
    xSql = xSql & "       CASE WHEN ("
    xSql = xSql & "                  (CASE WHEN (CASE WHEN [M_勤怠基本].[勤怠使用区分] = 2 THEN 勤怠実績2018.[実労働時間] ELSE [W勤怠ﾃﾞｰﾀ].[実労働時間] END) <> 0"
    xSql = xSql & "                   THEN 1"
    xSql = xSql & "                   ELSE 0"
    xSql = xSql & "                   END)"
    xSql = xSql & "                 +"
    xSql = xSql & "                  ISNULL ( [A_日別売上予算F].[客数], 0 )"
    xSql = xSql & "                 +"
    xSql = xSql & "                  ISNULL ( [A_日別売上予算F].[金額], 0 )"
    xSql = xSql & "                 +"
    xSql = xSql & "                  ISNULL ( [A_日別売上F].[客数], 0 )"
    xSql = xSql & "                 +"
    xSql = xSql & "                  (CASE WHEN [M_売上基本].[分析金額]=0 THEN ISNULL([A_日別売上F].[総売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "                   ELSE (CASE WHEN [M_売上基本].[分析金額]=1 THEN ISNULL([A_日別売上F].[総売上],0)"
    xSql = xSql & "                         ELSE (CASE WHEN [M_売上基本].[分析金額]=2 THEN ISNULL([A_日別売上F].[純売上],0) + ISNULL([A_日別売上F].[消費税],0)"
    xSql = xSql & "                               ELSE ISNULL([A_日別売上F].[純売上],0)"
    xSql = xSql & "                               END)"
    xSql = xSql & "                         END)"
    xSql = xSql & "                   END"
    xSql = xSql & "                  )"
    xSql = xSql & "                 ) = 0 THEN 9"
    xSql = xSql & "       ELSE 0"
    xSql = xSql & "       END"
    xSql = xSql & "  END"
    xSql = xSql & " ) AS [日報ﾌﾗｸﾞ]"
    xSql = xSql & ",ISNULL([ｺﾒﾝﾄ状況].[回答者数],0) AS [回答者数]"
    xSql = xSql & ",ISNULL([ｺﾒﾝﾄ状況].[未確認者数_店舗],0) AS [未確認者数_店舗]"
    xSql = xSql & ",ISNULL([ｺﾒﾝﾄ状況].[未回答者数_店舗],0) AS [未回答者数_店舗]"
    xSql = xSql & ",ISNULL([ｺﾒﾝﾄ状況].[回答要求待ち数_自],0) AS [回答要求待ち数_自]"
    xSql = xSql & ",ISNULL([ｺﾒﾝﾄ状況].[未確認数_自],0) AS [未確認数_自]"
    xSql = xSql & ",ISNULL([ｺﾒﾝﾄ状況].[未回答数_自],0) AS [未回答数_自]"
    
    xSql = xSql & " FROM"
    xSql = xSql & "   [Z_年月日]"

	xSql = xSql & " INNER JOIN ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", "0", xParameterList)
	xSql = xSql & ") AS [WK_店舗]"
    
    xSql = xSql & " ON"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " [Z_年月日].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " [Z_年月日].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   [M_売上基本]"
    xSql = xSql & " ON"
    xSql = xSql & "      [M_売上基本].[企業CD] = [WK_店舗].[企業CD]"

    '-----予算データ
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   [A_日別売上予算F]"
    xSql = xSql & " ON"
    xSql = xSql & "      [A_日別売上予算F].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [A_日別売上予算F].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [A_日別売上予算F].[売上日] = [Z_年月日].[年月日]"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [A_日別売上予算F].[売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [A_日別売上予算F].[売上日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    '-----実績データ
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   [A_日別売上F]"
    xSql = xSql & " ON"
    xSql = xSql & "      [A_日別売上F].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [A_日別売上F].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [A_日別売上F].[売上日] = [Z_年月日].[年月日]"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [A_日別売上F].[売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [A_日別売上F].[売上日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    '-----勤怠基本マスタの結合
    xSql = xSql & " LEFT JOIN [M_勤怠基本] WITH(NOLOCK)"
    xSql = xSql & "   ON [M_勤怠基本].[企業CD] = [WK_店舗].[企業CD]"

    '-----勤怠実績2018
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   ("
    xSql = xSql & "    SELECT"
    xSql = xSql & "      [B_勤怠実績F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[年月日]"
    xSql = xSql & "     ,SUM([B_勤怠実績F].[実労働時間]) AS [実労働時間]"
    xSql = xSql & "    FROM"
    xSql = xSql & "      [B_勤怠実績F] WITH(NOLOCK)"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " WHERE [B_勤怠実績F].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " WHERE [B_勤怠実績F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      [B_勤怠実績F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[年月日]"
    xSql = xSql & "   ) AS 勤怠実績2018"
    xSql = xSql & " ON"
    xSql = xSql & "      勤怠実績2018.[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND 勤怠実績2018.[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND 勤怠実績2018.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & "  AND [M_勤怠基本].[勤怠使用区分] = 2"

    '-----勤怠データ
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   ("
    xSql = xSql & "    SELECT DISTINCT"
    xSql = xSql & "      [B_勤怠F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠F].[年月日]"
    xSql = xSql & "     ,SUM([B_勤怠F].[実労働時間]) AS [実労働時間]"
    xSql = xSql & "    FROM"
    xSql = xSql & "      [B_勤怠F]"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " WHERE [B_勤怠F].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " WHERE [B_勤怠F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      [B_勤怠F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠F].[年月日]"
    xSql = xSql & "   ) AS [W勤怠ﾃﾞｰﾀ]"
    xSql = xSql & " ON"
    xSql = xSql & "      [W勤怠ﾃﾞｰﾀ].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [W勤怠ﾃﾞｰﾀ].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [W勤怠ﾃﾞｰﾀ].[年月日] = [Z_年月日].[年月日]"

    '-----勤怠エラー2018
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   ("
    xSql = xSql & "    SELECT DISTINCT"
    xSql = xSql & "      [B_勤怠実績F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[年月日]"
    xSql = xSql & "    FROM"
    xSql = xSql & "      [B_勤怠実績F] WITH(NOLOCK)"
    xSql = xSql & "    LEFT JOIN"
    xSql = xSql & "      [VM_勤怠基本勤務区分設定]"
    xSql = xSql & "    ON"
    xSql = xSql & "         [B_勤怠実績F].[企業CD] = [VM_勤怠基本勤務区分設定].[企業CD]"
    xSql = xSql & "     AND [B_勤怠実績F].[店舗CD] = [VM_勤怠基本勤務区分設定].[店舗CD]"
    xSql = xSql & "     AND [B_勤怠実績F].[勤務区分] = [VM_勤怠基本勤務区分設定].[区分]"
    xSql = xSql & "    WHERE"
    xSql = xSql & "          (([B_勤怠実績F].[実労働時間] <= 0"
    xSql = xSql & "           AND [VM_勤怠基本勤務区分設定].[種別] = 0)"
    xSql = xSql & "       OR ([B_勤怠実績F].[実労働時間] > 0"
    xSql = xSql & "           AND [VM_勤怠基本勤務区分設定].[種別] = 1))"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [B_勤怠実績F].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [B_勤怠実績F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    xSql = xSql & "   ) AS 勤怠エラー2018"
    xSql = xSql & " ON"
    xSql = xSql & "      勤怠エラー2018.[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND 勤怠エラー2018.[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND 勤怠エラー2018.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & "  AND [M_勤怠基本].[勤怠使用区分] = 2"

    '-----勤怠エラーデータ
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   ("
    xSql = xSql & "    SELECT DISTINCT"
    xSql = xSql & "      [B_勤怠F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠F].[年月日]"
    xSql = xSql & "    FROM"
    xSql = xSql & "      [B_勤怠F]"
    xSql = xSql & "    LEFT JOIN"
    xSql = xSql & "      [VM_勤怠基本勤務区分設定]"
    xSql = xSql & "    ON"
    xSql = xSql & "         [B_勤怠F].[企業CD] = [VM_勤怠基本勤務区分設定].[企業CD]"
    xSql = xSql & "     AND [B_勤怠F].[店舗CD] = [VM_勤怠基本勤務区分設定].[店舗CD]"
    xSql = xSql & "     AND [B_勤怠F].[勤務区分] = [VM_勤怠基本勤務区分設定].[区分]"
    xSql = xSql & "    WHERE"
    xSql = xSql & "          (([B_勤怠F].[実労働時間] <= 0"
    xSql = xSql & "           AND [VM_勤怠基本勤務区分設定].[種別] = 0)"
    xSql = xSql & "       OR ([B_勤怠F].[実労働時間] > 0"
    xSql = xSql & "           AND [VM_勤怠基本勤務区分設定].[種別] = 1))"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [B_勤怠F].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [B_勤怠F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    xSql = xSql & "   ) AS [W勤怠ｴﾗｰ]"
    xSql = xSql & " ON"
    xSql = xSql & "      [W勤怠ｴﾗｰ].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [W勤怠ｴﾗｰ].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [W勤怠ｴﾗｰ].[年月日] = [Z_年月日].[年月日]"

    '-----勤怠人件費2018
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   ("
    xSql = xSql & "    SELECT"
    xSql = xSql & "      [B_勤怠実績F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[年月日]"
    xSql = xSql & "     ,CASE WHEN ISNULL(MAX([B_勤怠実績F].[更新日付]),'9999/99/99') >= ISNULL(MAX([B_日別実働時間F].[更新日付]),'0000/00/00')"
    xSql = xSql & "      THEN 0"
    xSql = xSql & "      ELSE 1 "
    xSql = xSql & "      END AS [人件費最新ﾌﾗｸﾞ]"
    xSql = xSql & "    FROM"
    xSql = xSql & "      [B_勤怠実績F] WITH(NOLOCK)"
    xSql = xSql & "    LEFT JOIN"
    xSql = xSql & "      [B_日別実働時間F] WITH(NOLOCK)"
    xSql = xSql & "    ON"
    xSql = xSql & "         [B_勤怠実績F].[企業CD] = [B_日別実働時間F].[企業CD]"
    xSql = xSql & "     AND [B_勤怠実績F].[店舗CD] = [B_日別実働時間F].[店舗CD]"
    xSql = xSql & "     AND [B_勤怠実績F].[年月日] = [B_日別実働時間F].[年月日]"
    xSql = xSql & "    WHERE "
    xSql = xSql & "      [B_勤怠実績F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [B_勤怠実績F].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [B_勤怠実績F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      [B_勤怠実績F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠実績F].[年月日]"
    xSql = xSql & "   ) AS 勤怠人件費2018"
    xSql = xSql & " ON"
    xSql = xSql & "      勤怠人件費2018.[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND 勤怠人件費2018.[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND 勤怠人件費2018.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & "  AND [M_勤怠基本].[勤怠使用区分] = 2"

    '-----勤怠人件費データ
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   ("
    xSql = xSql & "    SELECT  DISTINCT"
    xSql = xSql & "      [B_勤怠F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠F].[店舗CD]"
    xSql = xSql & "     ,CASE WHEN ISNULL(MAX(B_勤怠F.更新日付),'9999/99/99') >= ISNULL(MAX(B_日別実働時間F.更新日付),'0000/00/00') THEN 0"
    xSql = xSql & "      ELSE 1 "
    xSql = xSql & "      END AS [人件費最新ﾌﾗｸﾞ]"
    xSql = xSql & "     ,[B_勤怠F].[年月日]"
    xSql = xSql & "    FROM"
    xSql = xSql & "      [B_勤怠F]"
    xSql = xSql & "    LEFT JOIN"
    xSql = xSql & "      [B_日別実働時間F]"
    xSql = xSql & "    ON"
    xSql = xSql & "         [B_勤怠F].[企業CD] = [B_日別実働時間F].[企業CD]"
    xSql = xSql & "     AND [B_勤怠F].[店舗CD] = [B_日別実働時間F].[店舗CD]"
    xSql = xSql & "     AND [B_勤怠F].[年月日] = [B_日別実働時間F].[年月日]"
    xSql = xSql & "    WHERE "
    xSql = xSql & "      [B_勤怠F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [B_勤怠F].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [B_勤怠F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      [B_勤怠F].[企業CD]"
    xSql = xSql & "     ,[B_勤怠F].[店舗CD]"
    xSql = xSql & "     ,[B_勤怠F].[年月日]"
    xSql = xSql & "   ) AS [W勤怠_人件費]"
    xSql = xSql & " ON"
    xSql = xSql & "      [W勤怠_人件費].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [W勤怠_人件費].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [W勤怠_人件費].[年月日] = [Z_年月日].[年月日]"
  
    '-----営業日報データ
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   [A_営業日報_ﾍｯﾀﾞｰF]"
    xSql = xSql & " ON"
    xSql = xSql & "      [A_営業日報_ﾍｯﾀﾞｰF].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [A_営業日報_ﾍｯﾀﾞｰF].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [A_営業日報_ﾍｯﾀﾞｰF].[売上日] = [Z_年月日].[年月日]"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [A_営業日報_ﾍｯﾀﾞｰF].[売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [A_営業日報_ﾍｯﾀﾞｰF].[売上日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    '-----コメントデータ
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   ("
    xSql = xSql & "    SELECT DISTINCT"
    xSql = xSql & "      [A_営業日報_回答ｺﾒﾝﾄ状況F].[企業CD]"
    xSql = xSql & "     ,[A_営業日報_回答ｺﾒﾝﾄ状況F].[店舗CD]"
    xSql = xSql & "     ,[A_営業日報_回答ｺﾒﾝﾄ状況F].[売上日]"
    xSql = xSql & "     ,COUNT(DISTINCT [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答者ﾕｰｻﾞID]) AS [回答者数]"
    xSql = xSql & "     ,SUM((CASE WHEN [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答状態]=0 THEN 1 ELSE 0 END)) AS [未回答者数_店舗]"
    xSql = xSql & "     ,SUM((CASE WHEN [A_営業日報_回答ｺﾒﾝﾄ状況F].[確認状態]=0 THEN 1 ELSE 0 END)) AS [未確認者数_店舗]"
    '回答要求待ち
    xSql = xSql & "     ,SUM(CASE WHEN ([A_営業日報_回答ｺﾒﾝﾄ状況F].[回答方向] = 1 AND  [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答者ﾕｰｻﾞID] = ?) AND [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答状態] = 0 THEN 1 ELSE 0 END) +"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID, varchar(10)
    xSql = xSql & "      SUM(CASE WHEN ([A_営業日報_回答ｺﾒﾝﾄ状況F].[回答方向] = 0 AND  [A_営業日報_回答ｺﾒﾝﾄ状況F].[日報入力者ﾕｰｻﾞID] = ?) AND [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答状態] = 0 THEN 1 ELSE 0 END) AS [回答要求待ち数_自]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID, varchar(10)
    '未確認数
    xSql = xSql & "     ,SUM(CASE WHEN ([A_営業日報_回答ｺﾒﾝﾄ状況F].[回答方向] = 0 AND  [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答者ﾕｰｻﾞID] = ?) AND [A_営業日報_回答ｺﾒﾝﾄ状況F].[確認状態] = 0 THEN 1 ELSE 0 END) +"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID, varchar(10)
    xSql = xSql & "      SUM(CASE WHEN ([A_営業日報_回答ｺﾒﾝﾄ状況F].[回答方向] = 1 AND  [A_営業日報_回答ｺﾒﾝﾄ状況F].[日報入力者ﾕｰｻﾞID] = ?) AND [A_営業日報_回答ｺﾒﾝﾄ状況F].[確認状態] = 0 THEN 1 ELSE 0 END) AS [未確認数_自]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID, varchar(10)
    '未回答数
    xSql = xSql & "     ,SUM(CASE WHEN ([A_営業日報_回答ｺﾒﾝﾄ状況F].[回答方向] = 0 AND  [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答者ﾕｰｻﾞID] = ?) AND [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答状態] = 0 THEN 1 ELSE 0 END) +"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID, varchar(10)
    xSql = xSql & "      SUM(CASE WHEN ([A_営業日報_回答ｺﾒﾝﾄ状況F].[回答方向] = 1 AND  [A_営業日報_回答ｺﾒﾝﾄ状況F].[日報入力者ﾕｰｻﾞID] = ?) AND [A_営業日報_回答ｺﾒﾝﾄ状況F].[回答状態] = 0 THEN 1 ELSE 0 END) AS [未回答数_自]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)                 'ﾕｰｻﾞID, varchar(10)
    xSql = xSql & "    FROM"
    xSql = xSql & "      [A_営業日報_回答ｺﾒﾝﾄ状況F]"
    xSql = xSql & "    WHERE "
    xSql = xSql & "      [A_営業日報_回答ｺﾒﾝﾄ状況F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      [A_営業日報_回答ｺﾒﾝﾄ状況F].[企業CD]"
    xSql = xSql & "     ,[A_営業日報_回答ｺﾒﾝﾄ状況F].[店舗CD]"
    xSql = xSql & "     ,[A_営業日報_回答ｺﾒﾝﾄ状況F].[売上日]"
    xSql = xSql & "   ) AS [ｺﾒﾝﾄ状況]"
    xSql = xSql & " ON"
    xSql = xSql & "      [ｺﾒﾝﾄ状況].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [ｺﾒﾝﾄ状況].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [ｺﾒﾝﾄ状況].[売上日] = [Z_年月日].[年月日]"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " AND [ｺﾒﾝﾄ状況].[売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " AND [ｺﾒﾝﾄ状況].[売上日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    
    '企業名称取得
    xSql = xSql & " LEFT JOIN [M_企業] ON"
    xSql = xSql & "   [M_企業].[企業CD] = [WK_店舗].[企業CD]"

    '閉店店舗対応
    '閉店店舗でも実績のある店舗は取得する
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apdateTaishoKikanFrom, "0", "0", xParameterList)
	xSql = xSql & ") AS [WK_閉店店舗]"
    xSql = xSql & "   ON"
    xSql = xSql & "      [WK_閉店店舗].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [WK_閉店店舗].[店舗CD] = [WK_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN ("
    xSql = xSql & "            SELECT"
    xSql = xSql & "                   [A_営業日報_ﾍｯﾀﾞｰF].[企業CD]"
    xSql = xSql & "                  ,[A_営業日報_ﾍｯﾀﾞｰF].[店舗CD]"
    xSql = xSql & "            FROM"
    xSql = xSql & "              [A_営業日報_ﾍｯﾀﾞｰF]"

    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & "        WHERE [A_営業日報_ﾍｯﾀﾞｰF].[売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & "        WHERE [A_営業日報_ﾍｯﾀﾞｰF].[売上日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    xSql = xSql & "            GROUP BY"
    xSql = xSql & "                   [A_営業日報_ﾍｯﾀﾞｰF].[企業CD]"
    xSql = xSql & "                  ,[A_営業日報_ﾍｯﾀﾞｰF].[店舗CD]"
	xSql = xSql & "           ) AS [WK_ﾍｯﾀﾞｰF]"
    xSql = xSql & "   ON"
    xSql = xSql & "      [WK_ﾍｯﾀﾞｰF].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [WK_ﾍｯﾀﾞｰF].[店舗CD] = [WK_店舗].[店舗CD]"

    xSql = xSql & " WHERE "
    'xSql = xSql & "   [WK_店舗].[企業CD] = ?"
    'Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)

    '閉店店舗対応
    '閉店店舗でも実績のある店舗は取得する
    xSql = xSql & "  ([WK_ﾍｯﾀﾞｰF].[企業CD] IS NOT NULL"
    xSql = xSql & "   OR [WK_閉店店舗].[企業CD] IS NOT NULL)"

    If Left(apintTenpoIndex, 1) <> "0" Then
        xArrayTenpoSelect = Split(apintTenpoIndex, ",")
        xSql = xSql & " AND [WK_店舗].[表示順] IN ("
        For xIdx = 0 To Ubound(xArrayTenpoSelect)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
            Call xParameterList.AddNumeric(xArrayTenpoSelect(xIdx), 4, 0)    '店舗CD, numeric(4, 0)
        Next 
        xSql = xSql & ")"
    End If

    'コメント状態
    Select Case apintCommentState
    Case P_CON_COMMENT_NO_KAKUNIN
    '未確認のみ
        xSql = xSql & " AND ISNULL([ｺﾒﾝﾄ状況].[未確認者数_店舗],0) > 0"
    Case P_CON_COMMENT_NO_KAITOU
    '未回答のみ
        xSql = xSql & " AND ISNULL([ｺﾒﾝﾄ状況].[未回答者数_店舗],0) > 0"
    'Case P_CON_COMMENT_ALL
    '全て
    End Select
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertWork_MeisaiSearch = True
    
End Function

Function afGetDataCount()
'************************************************************************
'*  関数名      : Function afGetDataCount
'*  機能概要    : データ件数を取得(WTA_営業日報_状況一覧)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp

    afGetDataCount = False

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WTA_営業日報_状況一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetDataCount(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        aplngDataCount = 0
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select
    Set xParameterList = Nothing
    
    afGetDataCount = True

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得(WTA_営業日報_状況一覧)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        '売上日
        xSql = xSql & " [WTA_営業日報_状況一覧].[店舗CD]"                                      '0
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗名称]"                                    '1
    Else
        '店舗
        xSql = xSql & " [売上日]"                                                              '0
        xSql = xSql & ",0"                                                                     '1
    End If
    xSql = xSql & "     ,SUM([売上予算客数])"                                                  '2
    xSql = xSql & "     ,SUM([売上予算金額])"                                                  '3
    xSql = xSql & "     ,CASE WHEN SUM([売上予算金額]) = 0 THEN 0 "
    xSql = xSql & "      ELSE SUM([売上実績金額]) / SUM([売上予算金額]) * 100" 
    xSql = xSql & "      END AS [予算比]"                                                      '4
    xSql = xSql & "     ,SUM([売上実績客数])"                                                  '5
    xSql = xSql & "     ,SUM([売上実績金額])"                                                  '6
    xSql = xSql & "     ,MAX([勤怠ﾃﾞｰﾀ区分])"                                                  '7
    xSql = xSql & "     ,MAX([人件費ﾃﾞｰﾀ区分])"                                                '8
    xSql = xSql & "     ,MAX([日報ﾃﾞｰﾀ区分])"                                                  '9
    xSql = xSql & "     ,SUM([回答者数_店舗])"                                                 '10
    xSql = xSql & "     ,SUM([未確認者数_店舗])"                                               '11
    xSql = xSql & "     ,SUM([未回答者数_店舗])"                                               '12
    xSql = xSql & "     ,SUM([回答要求待ち数_自])"                                             '13
    xSql = xSql & "     ,SUM([未確認者数_自])"                                                 '14
    xSql = xSql & "     ,SUM([未回答者数_自])"                                                 '15
    xSql = xSql & "     ,MAX([店舗表示順])"                                                    '16
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[企業CD]"                                     '17
    xSql = xSql & "     ,MAX([WTA_営業日報_状況一覧].[企業名称])"                              '18
    xSql = xSql & "     ,MAX([WTA_営業日報_状況一覧].[店舗名称])"                              '19
    xSql = xSql & "     ,CASE WHEN MAX([WK_店舗].企業CD) IS NULL THEN 1 ELSE 0 END"            '20
    xSql = xSql & "     ,MAX([WTA_営業日報_状況一覧].[店舗CD])"                                '21
    xSql = xSql & " FROM [WTA_営業日報_状況一覧] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & " ) AS [WK_店舗]"
    xSql = xSql & "   ON"
    xSql = xSql & "      [WTA_営業日報_状況一覧].[企業CD]     = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [WTA_営業日報_状況一覧].[店舗表示順] = [WK_店舗].[表示順]"

    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    
    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        xSql = xSql & " AND [売上日] = ?"
        Call xParameterList.AddVarchar(apstrSelUriageDate, 10)      '売上日, varchar(10)
    End If

    xSql = xSql & " GROUP BY"
    '検索条件
    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        '売上日
        xSql = xSql & " [WTA_営業日報_状況一覧].[企業CD]"
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗CD]"               
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗名称]"             
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗表示順]"             
    Else
        '店舗
        xSql = xSql & " [WTA_営業日報_状況一覧].[企業CD]"
        xSql = xSql & ",[WTA_営業日報_状況一覧].[売上日]" 
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗表示順]"             
    End If

    If apintSearchCondition = P_CON_SEARCH_CONDITION_TENPO Then
        xSql = xSql & " HAVING "
        xSql = xSql & " MAX([WTA_営業日報_状況一覧].[店舗表示順]) = ?"
        Call xParameterList.AddNumeric(apintSelTenpoCd, 4, 0)       '店舗CD, numeric(4, 0)
    End If

    xSql = xSql & " ORDER BY"
    xSql = xSql & "   [WTA_営業日報_状況一覧].[店舗表示順]"             
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Function afGetUriageList()
'************************************************************************
'*  関数名      : Function afGetUriageList()
'*  機能概要    : 明細部売上日のセレクトボックス用データを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

    afGetUriageList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [売上日]"
    xSql = xSql & " FROM [WTA_営業日報_状況一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)

    xSql = xSql & " GROUP BY"
    xSql = xSql & " [売上日]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngUriageRecordCnt, aparrUriageRecordTbl, "afGetUriageList(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_DATA_NONE,SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGetUriageList = True

End Function

Function afGetTenpoList()
'************************************************************************
'*  関数名      : Function afGetTenpoList()
'*  機能概要    : 明細部店舗のセレクトボックス用データを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

    afGetTenpoList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [店舗表示順]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & " FROM [WTA_営業日報_状況一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)

    xSql = xSql & " GROUP BY"
    xSql = xSql & "   [企業CD]"
    xSql = xSql & "  ,[店舗表示順]"
    xSql = xSql & "  ,[店舗名称]"

    xSql = xSql & " ORDER BY"
    xSql = xSql & "   [店舗表示順]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngTenpoRecordCnt, aparrTenpoRecordTbl, "afGetTenpoList(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_DATA_NONE,SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGetTenpoList = True

End Function

Function afMakeGokei()
'************************************************************************
'*  関数名      : Function afMakeGokei()
'*  機能概要    : 合計データを作成する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

    afMakeGokei = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " SUM([売上予算客数])"                                    '0
    xSql = xSql & ",SUM([売上予算金額])"                                    '1
    xSql = xSql & ",CASE WHEN SUM([売上予算金額]) = 0 THEN 0 "
    xSql = xSql & " ELSE SUM([売上実績金額]) / SUM([売上予算金額]) * 100" 
    xSql = xSql & " END AS [予算比]"                                        '2
    xSql = xSql & ",SUM([売上実績客数])"                                    '3
    xSql = xSql & ",SUM([売上実績金額])"                                    '4
    'SVR、検索条件が「売上」の場合は、企業ごとにヘッダーを入れる
    If (apintFcMode = G_CON_FC_MODE_SVR) And (apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE) Then
        xSql = xSql & ",[企業CD]"                                           '5
        xSql = xSql & ",MAX([企業名称])"                                    '6
    End If
    xSql = xSql & " FROM [WTA_営業日報_状況一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)

    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        xSql = xSql & " AND [売上日] = ?"
        Call xParameterList.AddVarchar(apstrSelUriageDate, 10)      '売上日, varchar(10)
    Else
        xSql = xSql & " AND [店舗表示順] = ?"
        Call xParameterList.AddNumeric(apintSelTenpoCd, 4, 0)       '店舗CD, numeric(4, 0)
    End If

    'SVR、検索条件が「売上」の場合は、企業ごとにヘッダーを入れる
    If (apintFcMode = G_CON_FC_MODE_SVR) And (apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE) Then
        xSql = xSql & " GROUP BY"
        xSql = xSql & "   [企業CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & "   MIN([店舗表示順])"
    End If
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngGokeiRecordCnt, aparrGokeiRecordTbl, "afMakeGokei(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_DATA_NONE,SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afMakeGokei = True

End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xIdx
    Dim xRecCnt
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    
    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        xRecCnt = aplngUriageRecordCnt
        If xRecCnt > 0 Then
            If aparrUriageRecordTbl(0, 0) <> apstrSelUriageDate Then
                xVisibleBtnPrev = "visible" 
            End If
            If aparrUriageRecordTbl(0, xRecCnt - 1) <> apstrSelUriageDate Then
                xVisibleBtnNext = "visible" 
            End If
        End If
    Else
        xRecCnt = aplngTenpoRecordCnt
        If xRecCnt > 0 Then
            If Cstr(aparrTenpoRecordTbl(0, 0)) <> Cstr(apintSelTenpoCd) Then
                xVisibleBtnPrev = "visible" 
            End If
            If Cstr(aparrTenpoRecordTbl(0, xRecCnt - 1)) <> Cstr(apintSelTenpoCd) Then
                xVisibleBtnNext = "visible" 
            End If
        End If
    End If
%>

<div id="divResult_MeisaiSearch">
<%
If xVisibleBtnPrev = "visible" Or xVisibleBtnNext = "visible" Then
%>
</br>
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
</table>
<%
End If
%>

</br>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="width:700px">
        <table>
        <colgroup>
            <col width="50px">
            <col width="*">
            <col width="300px">
            <col width="85px">
            <col width="*">
            <col width="150px">
        </colgroup>
        <tr>
            <td>売上日</td>
            <td>：</td>
            <td>
            <% If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then %>
                <select id="strSelUriageDate_itiran" class="sel_MeisaiTenpo" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
                <%  For xIdx = 0 To aplngUriageRecordCnt - 1 %>
                    <option value="<%= aparrUriageRecordTbl(0, xIdx) %>" <% cwStr(cfCompareToSelected(aparrUriageRecordTbl(0, xIdx), apstrSelUriageDate)) %>>
                        <%= cfFormatDateNengappi(aparrUriageRecordTbl(0, xIdx)) & "(" & Left(WeekdayName(WeekDay(aparrUriageRecordTbl(0, xIdx), 1)),1) & ")" %>
                    </option>
                <%  Next %>
                </select>
            <% Else %>
                <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
                    <%= cfFormatDateNengappi(apdateTaishoKikanFrom) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanFrom, 1)),1) & ")" %>
                <% Else %>
                    <%= cfFormatDateNengappi(apdateTaishoKikanFrom) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanFrom, 1)),1) & ")" %>
                    ～
                    <%= cfFormatDateNengappi(apdateTaishoKikanTo) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanTo, 1)),1) & ")" %>
                <% End If %>
            <% End If %>
            </td>
            <td>コメント状態</td>
            <td>：</td>
            <td>
                <%
                Select Case apintCommentState
                Case P_CON_COMMENT_NO_KAKUNIN
                    cwStr("未確認のみ")
                Case P_CON_COMMENT_NO_KAITOU
                    cwStr("未回答のみ")
                Case P_CON_COMMENT_ALL
                    cwStr("全て")
                End Select
                %>
            </td>
        </tr>
        <tr>
            <td>店舗名</td>
            <td>：</td>
            <td>
            <% If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then %>
                <%= aparrTenpoRecordTbl(1, 0) %>
                <% If aplngTenpoRecordCnt > 1 Then %>
                    　他<%= aplngTenpoRecordCnt - 1 %>店舗
                <% End If %>
            <% Else %>
                <select id="intSelTenpoCd_itiran" class="sel_MeisaiTenpo" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
                    <% Call csMakeTblList(aparrTenpoRecordTbl, aplngTenpoRecordCnt, 0, 1, apintSelTenpoCd) %>
                </select>
            <% End If %>
            </td>
        </tr>
        </table>
    </div>
</div>
</br>
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) テーブルヘッダ固定 by 吉村
'*              : Rev 22.7.7  No.301_ios15-ipados15対応  スクロール時に列サイズがずれる不具合 by 村山
'************************************************************************
    Dim xIdx
    Dim xStyle
    Dim xFixedHead
    
    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        xStyle = "width:990px"
        xFixedHead = "rows: 3; cols: 2; body-header-id:commandContainer; box-shadow:0 0 0 0;"
    Else
        xStyle = "width:680px"
        xFixedHead = "rows: 3; cols: 1; body-header-id:commandContainer; box-shadow:0 0 0 0;"
    End If
%>
<table class="tbl_radius tbl_shadow tbl_border" style="<% cwStr(xStyle) %>" id="detailTable_loadMeisai" _fixedhead="<%= xFixedHead %>">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
aplngGokeiIndex = 0
'SVR、検索条件が「売上」の場合は、企業ごとにヘッダーを入れる
If Not((apintFcMode = G_CON_FC_MODE_SVR) And (apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE)) Then
    Call asCreateHtml_MeisaiSearch_TableGokei()
    apintCompKigyoCd = 99999
End If
If aplngRecordCnt > 0 Then
    For xIdx = 0 To aplngRecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="hidSearchContent"      value="<% cwStr(apintSearchContent) %>" />
<input type="hidden" id="hidSearchCondition"    value="<% cwStr(apintSearchCondition) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidTaishoKikan"        value="<% cwStr(apintTaishoKikan) %>" />
<input type="hidden" id="hidTaishoKikanFrom"    value="<% cwStr(apdateTaishoKikanFrom) %>" />
<input type="hidden" id="hidTaishoKikanTo"      value="<% cwStr(apdateTaishoKikanTo) %>" />
<input type="hidden" id="hidCommentState"       value="<% cwStr(apintCommentState) %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
%>
<colgroup>
    <% If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then %>
        <col width="40px"><%'店舗コード%>
        <col width="200px"><%'店舗名%>
    <% Else %>
        <col width="80px"><%'売上日%>
    <% End If %>
    <col width="60px"><%'予算_売上客数%>
    <col width="60px"><%'予算_売上金額%>
    <col width="60px"><%'実績_売上客数%>
    <col width="60px"><%'実績_売上金額%>
    <col width="60px"><%'予算比%>
    <col width="40px"><%'実績_勤怠%>
    <col width="55px"><%'実績_人件費%>
    <col width="40px"><%'実績_日報%>
    <col width="60px"><%'コメント_店舗_回答者数%>
    <col width="60px"><%'コメント_店舗_未確認客数%>
    <col width="60px"><%'コメント_店舗_未回答者数%>
    <col width="60px"><%'コメント_自_回答要求待ち数%>
    <col width="60px"><%'コメント_自_未確認者数%>
    <col width="60px"><%'コメント_自_未回答者数%>
</colgroup>
<tr>
    <% If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then %>
        <td class="cell_header cell_center" nowrap rowspan="3">店舗<br/>ｺｰﾄﾞ</td>
        <td class="cell_header cell_center" nowrap rowspan="3">店舗名</td>
    <% Else %>
        <td class="cell_header cell_center" nowrap rowspan="3">売上日</td>
    <% End If %>
    <td class="cell_header cell_center" nowrap rowspan="2" colspan="2">予算</td>
    <td class="cell_header cell_center" nowrap rowspan="2" colspan="2">実績</td>
    <td class="cell_header cell_center" nowrap rowspan="3">予算比<br/>(%)</td>
    <td class="cell_header cell_center" nowrap colspan="3">実績</td>
    <td class="cell_header cell_center" nowrap colspan="6">コメント</td>
</tr>
<tr>
    <td class="cell_header cell_center" nowrap rowspan="2">勤怠</td>
    <td class="cell_header cell_center" nowrap rowspan="2">人件費</td>
    <td class="cell_header cell_center" nowrap rowspan="2">日報</td>
    <td class="cell_header cell_center" nowrap colspan="3">店舗</td>
    <td class="cell_header cell_center" nowrap colspan="3">自</td>
</tr>
<tr>
    <td class="cell_header cell_center" nowrap>売上客数</td>
    <td class="cell_header cell_center" nowrap>売上金額</td>
    <td class="cell_header cell_center" nowrap>売上客数</td>
    <td class="cell_header cell_center" nowrap>売上金額</td>
    <td class="cell_header cell_center" nowrap>回答者数</td>
    <td class="cell_header cell_center" nowrap>未確認<br/>者数</td>
    <td class="cell_header cell_center" nowrap>未回答<br/>者数</td>
    <td class="cell_header cell_center" nowrap>回答要求<br/>待ち数</td>
    <td class="cell_header cell_center" nowrap>未確認数</td>
    <td class="cell_header cell_center" nowrap>未回答数</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableGokei()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableGokei()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する(合計部分)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Const IDX_GOKEI_YOSAN_KYAKUSU               = 0
    Const IDX_GOKEI_YOSAN_KINGAKU               = 1
    Const IDX_GOKEI_YOSAN_RATE                  = 2
    Const IDX_GOKEI_JISSEKI_KYAKUSU             = 3
    Const IDX_GOKEI_JISSEKI_KINGAKU             = 4
    Const IDX_GOKEI_KIGYO_CODE                  = 5
    Const IDX_GOKEI_KIGYO_NAME                  = 6

%>
<colgroup>
    <% If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then %>
        <col width="60px"><%'店舗コード%>
        <col width="200px"><%'店舗名%>
    <% Else %>
        <col width="80px"><%'売上日%>

    <% End If %>
    <col width="60px"><%'予算_売上客数%>
    <col width="60px"><%'予算_売上金額%>
    <col width="60px"><%'実績_売上客数%>
    <col width="60px"><%'実績_売上金額%>
    <col width="60px"><%'予算比%>
    <col width="40px"><%'実績_勤怠%>
    <col width="55px"><%'実績_人件費%>
    <col width="40px"><%'実績_日報%>
    <col width="60px"><%'コメント_店舗_回答者数%>
    <col width="60px"><%'コメント_店舗_未確認客数%>
    <col width="60px"><%'コメント_店舗_未回答者数%>
    <col width="60px"><%'コメント_自_回答要求待ち数%>
    <col width="60px"><%'コメント_自_未確認者数%>
    <col width="60px"><%'コメント_自_未回答者数%>
</colgroup>
<tr>
    <% If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then %>
        <%
        'SVR、検索条件が「売上」の場合は、企業ごとにヘッダーを入れる
        If (apintFcMode = G_CON_FC_MODE_SVR) And (apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE) Then
        %>
            <td class="cell_header cell_left" nowrap colspan="2">
                (<% cwStr(aparrGokeiRecordTbl(IDX_GOKEI_KIGYO_CODE, aplngGokeiIndex)) %>)<% cwStr(aparrGokeiRecordTbl(IDX_GOKEI_KIGYO_NAME, aplngGokeiIndex)) %>　計
            </td>
        <%
        Else
        %>
            <td class="cell_header cell_center" nowrap colspan="2">合計</td>
        <%
        End If
        %>
    <% Else %>
        <td class="cell_header cell_center" nowrap>合計</td>
    <% End If %>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrGokeiRecordTbl(IDX_GOKEI_YOSAN_KYAKUSU, aplngGokeiIndex), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrGokeiRecordTbl(IDX_GOKEI_YOSAN_KINGAKU, aplngGokeiIndex), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrGokeiRecordTbl(IDX_GOKEI_JISSEKI_KYAKUSU, aplngGokeiIndex), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrGokeiRecordTbl(IDX_GOKEI_JISSEKI_KINGAKU, aplngGokeiIndex), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfRoundFormatNumber(aparrGokeiRecordTbl(IDX_GOKEI_YOSAN_RATE, aplngGokeiIndex), 1)) %>
    </td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
    <td class="cell_field cell_right" nowrap></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Const IDX_TENPO_CODE                  = 0
    Const IDX_TENPO_NAME                  = 1
    Const IDX_YOSAN_KYAKUSU               = 2
    Const IDX_YOSAN_KINGAKU               = 3
    Const IDX_YOSAN_RATE                  = 4
    Const IDX_JISSEKI_KYAKUSU             = 5
    Const IDX_JISSEKI_KINGAKU             = 6
    Const IDX_JISSEKI_KINTAI              = 7
    Const IDX_JISSEKI_JINKENHI            = 8
    Const IDX_JISSEKI_NIPPOU              = 9
    Const IDX_COMMENT_TENPO_KAITOU        = 10
    Const IDX_COMMENT_TENPO_NO_KAKUNIN    = 11
    Const IDX_COMMENT_TENPO_NO_KAITOU     = 12
    Const IDX_COMMENT_JI_KAITOU           = 13
    Const IDX_COMMENT_JI_NO_KAKUNIN       = 14
    Const IDX_COMMENT_JI_NO_KAITOU        = 15
    Const IDX_TENPO_INDEX                 = 16
    Const IDX_KIGYO_CODE                  = 17
    Const IDX_KIGYO_NAME                  = 18
    Const IDX_TENPO_NAME_WK               = 19
    Const IDX_HEITEN_FLG                  = 20
    Const IDX_TENPO_CD_WK                 = 21

    Const IDX_URIAGE_DATE                 = 0
    
    Dim xUriageDate
    Dim xTenpoCd
    Dim xTenpoIndex
    Dim xKintaiData
    Dim xNippoData
    Dim xTenpoName
    Dim xHeitenFlg
   
    'SVR、検索条件が「売上」の場合は、企業ごとにヘッダーを入れる
    If (apintFcMode = G_CON_FC_MODE_SVR) And (apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE) Then
        If Cstr(apintCompKigyoCd) <> Cstr(aparrRecordTbl(IDX_KIGYO_CODE, vIdx)) Then
            %>
                <td class="common_search_cell_header cell_left" colspan="16" nowrap>
                    (<% cwStr(aparrRecordTbl(IDX_KIGYO_CODE, vIdx)) %>)　<% cwStr(aparrRecordTbl(IDX_KIGYO_NAME, vIdx)) %>
                </td>
            <%
            If Clng(vIdx) <> 0 Then
                aplngGokeiIndex = aplngGokeiIndex + 1
            End If
            Call asCreateHtml_MeisaiSearch_TableGokei()
            apintCompKigyoCd = aparrRecordTbl(IDX_KIGYO_CODE, vIdx)
        End If
    End If
    
    If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
        '売上日
        xUriageDate = apstrSelUriageDate
        xTenpoCd = aparrRecordTbl(IDX_TENPO_CODE, vIdx)
        xTenpoIndex = aparrRecordTbl(IDX_TENPO_INDEX, vIdx)
        xTenpoName = aparrRecordTbl(IDX_TENPO_NAME_WK, vIdx)
        xHeitenFlg = aparrRecordTbl(IDX_HEITEN_FLG, vIdx)
    Else
        '店舗
        xUriageDate = aparrRecordTbl(IDX_URIAGE_DATE, vIdx)
        xTenpoCd = aparrRecordTbl(IDX_TENPO_CD_WK, vIdx)
        xTenpoIndex = aparrRecordTbl(IDX_TENPO_INDEX, vIdx)
        xTenpoName = aparrRecordTbl(IDX_TENPO_NAME_WK, vIdx)
        xHeitenFlg = aparrRecordTbl(IDX_HEITEN_FLG, vIdx)
    End If
%>
<tr>
    <% If apintSearchCondition = P_CON_SEARCH_CONDITION_URIAGE Then
         '売上日
    %>
        <td class="cell_field cell_right" nowrap>
            <span class="forLinkText" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');"><% cwStr(aparrRecordTbl(IDX_TENPO_CODE, vIdx)) %></span>
            <input type="hidden" id="intTenpoCd_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
        </td>
        <td class="cell_field cell_left" nowrap>
            <span class="forLinkText" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');"><% cwStr(aparrRecordTbl(IDX_TENPO_NAME, vIdx)) %></span>
        </td>
    <% Else
         '店舗
    %>
        <td class="cell_field cell_left" nowrap>
            <span class="forLinkText" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');"><% cwStr(aparrRecordTbl(IDX_URIAGE_DATE, vIdx)) %></span>
            <input type="hidden" id="intUriageDate_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_URIAGE_DATE, vIdx)) %>" />
        </td>
    <% End If %>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_YOSAN_KYAKUSU, vIdx), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_YOSAN_KINGAKU, vIdx), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_JISSEKI_KYAKUSU, vIdx), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_JISSEKI_KINGAKU, vIdx), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfRoundFormatNumber(aparrRecordTbl(IDX_YOSAN_RATE, vIdx), 1)) %>
    </td>
    <td class="cell_center <%=cfIIf(aparrRecordTbl(IDX_JISSEKI_KINTAI, vIdx) = "0", "cell_field_error","cell_field") %>" nowrap>
        <%
        xKintaiData = cfIIf(aparrRecordTbl(IDX_JISSEKI_KINTAI, vIdx) = "0", "×", cfIIf(aparrRecordTbl(IDX_JISSEKI_KINTAI, vIdx) = "1", "○", ""))
        %>
        <% If apintFcMode = 3 Or _
              (apintFcMode <> 3 And xKintaiData <> "×") Or _
              Not(apblnUseKintai) Then
                cwStr(xKintaiData) 
        %>
        <% Else %>
            <span class="forLinkText" onclick="asMovePageTBF050();"><% cwStr(xKintaiData) %></span>
        <% End If %>
    </td>
    <td class="cell_center <%=cfIIf(aparrRecordTbl(IDX_JISSEKI_JINKENHI, vIdx) = "0", "cell_field_error","cell_field") %>" nowrap>
        <% cwStr(cfIIf(aparrRecordTbl(IDX_JISSEKI_JINKENHI, vIdx) = "0", "×", cfIIf(aparrRecordTbl(IDX_JISSEKI_JINKENHI, vIdx) = "1", "○", ""))) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <%
        If aparrRecordTbl(IDX_JISSEKI_NIPPOU, vIdx) = "1" Then
            xNippoData = "○"
        Else
            '実績データが存在しない場合
            If aparrRecordTbl(IDX_JISSEKI_NIPPOU, vIdx) = "0" Then
                xNippoData = "×"
            Else
                xNippoData = ""
            End If
        End If
        %>
        <% cwStr(xNippoData) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_TENPO_KAITOU, vIdx), 0)) %>
    </td>
    <td class="cell_right <%=cfIIf(Clng(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAKUNIN, vIdx)) > 0, "cell_field_error","cell_field") %>" nowrap>
        <%
        If Clng(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAKUNIN, vIdx)) > 0 Then
        %>
            <span class="forLinkText" onclick="asMovePageTEFB30(2,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');"><% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAKUNIN, vIdx), 0)) %></span>
        <%
        Else
        %>
            <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAKUNIN, vIdx), 0)) %>
        <%
        End If
        %>
    </td>
    <td class="cell_right <%=cfIIf(Clng(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAITOU, vIdx)) > 0, "cell_field_error","cell_field") %>" nowrap>
        <%
        If Clng(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAITOU, vIdx)) > 0 Then
        %>
            <span class="forLinkText" onclick="asMovePageTEFB30(2,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');"><% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAITOU, vIdx), 0)) %></span>
        <%
        Else
        %>
            <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_TENPO_NO_KAITOU, vIdx), 0)) %>
        <%
        End If
        %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_JI_KAITOU, vIdx), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_JI_NO_KAKUNIN, vIdx), 0)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(aparrRecordTbl(IDX_COMMENT_JI_NO_KAITOU, vIdx), 0)) %>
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
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>

