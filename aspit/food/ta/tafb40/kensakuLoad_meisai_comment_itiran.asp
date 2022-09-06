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
'*  ファイル名  : kensakuLoad_meisai_comment_itiran.asp
'*  機能概要    : 検索処理時のajax処理(コメント一覧)
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'*              : Rev 22.4.4  No.355 【保守対応】営業コメント照会で表示店舗がおかしい不具合(help-7651) by 松尾
'*              : Rev 22.7.7  No.301_ios15-ipados15対応  スクロール時に列サイズがずれる不具合 by 村山
'************************************************************************
    Dim xTenpoArray
    Const IDX_COMMENT_SETTING_1            = 0
    Const IDX_COMMENT_SETTING_2            = 1
    Const IDX_COMMENT_SETTING_3            = 2
    Const IDX_COMMENT_SETTING_4            = 3
    Const IDX_COMMENT_SETTING_5            = 4
    Const IDX_COMMENT_SETTING_6            = 5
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
    apintChikuCd                = apRequestDataMap.GetStr("intChiku")
    apintGyotaiCd               = apRequestDataMap.GetStr("intGyotai")
    If apstrSourceId = "" Then
        apintSearchContent          = apRequestDataMap.GetInt("intSearchContent", P_CON_SEARCH_CONTENT_ITIRAN)
        apintTaishoKikan            = apRequestDataMap.GetInt("intTaishoKikan", P_CON_TAISHO_KIKAN_RANGE)
        apdateTaishoKikanFrom       = apRequestDataMap.GetStr("dateTaishoKikanFrom")
        apdateTaishoKikanTo         = apRequestDataMap.GetStr("dateTaishoKikanTo")
        apintCommentInput           = apRequestDataMap.GetInt("intCommentInput", P_CON_COMMENT_EXIST)
        xTenpoArray = Split(apintTenpoIndex, ",")
        If apblnIsTenpo Then
            '店舗起動の場合は、閲覧店舗のみ
            apintTenpoIndex             = apRequestDataMap.GetStr("hidAllTenpo")
        End If
    Else
        apintSearchContent          = apRequestDataMap.GetInt("hidSearchContent", P_CON_SEARCH_CONTENT_ITIRAN)
        apintTaishoKikan            = apRequestDataMap.GetInt("hidTaishoKikan", P_CON_TAISHO_KIKAN_RANGE)
        apdateTaishoKikanFrom       = apRequestDataMap.GetStr("hidTaishoKikanFrom")
        apdateTaishoKikanTo         = apRequestDataMap.GetStr("hidTaishoKikanTo")
        apintCommentInput           = apRequestDataMap.GetInt("hidCommentInput", P_CON_COMMENT_EXIST)
    End If
    
    apintOutPutKbn              = P_CON_OUTPUT_KUBUN_TENPO
    
    apstrMoveFrom                   = apRequestDataMap.GetStr("hidMoveFromWindow")
    apintSelTenpoCd                 = 0
    If apstrMoveFrom = P_CON_MOVE_WINDOW Then
        If apintTaishoKikan = P_CON_TAISHO_KIKAN_RANGE Then
            apintSelTenpoCd             = apRequestDataMap.GetInt("hidMoveSelTenpoIdx", 0)
        End If
    Else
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
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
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
    ' 店舗リストを取得
    If Not afGetTenpoList() Then
        Exit Sub
    End If
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_RANGE Then
        If apstrSourceId = "" And apintSelTenpoCd = 0 Then
            apintSelTenpoCd = aparrTenpoRecordTbl(0, 0)
        End If
    End If
  
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetCommentSetting() Then
        Exit Sub
    End If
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
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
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
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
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
    xSql = xSql & ",[日次コメント１]"
    xSql = xSql & ",[日次コメント２]"
    xSql = xSql & ",[日次コメント３]"
    xSql = xSql & ",[日次コメント４]"
    xSql = xSql & ",[日次コメント５]"
    xSql = xSql & ",[日次コメント６]"
    xSql = xSql & ",[本部からのコメント]"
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
    xSql = xSql & ",0 AS [勤怠ﾃﾞｰﾀ区分]"
    '人件費(0：エラー、1：正常、9：データなし)
    xSql = xSql & ",0 AS [人件費最新ﾌﾗｸﾞ]"
    '日報(0：エラー、1：正常、9：データなし)
    xSql = xSql & ",0 AS [日報ﾌﾗｸﾞ]"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",[A_営業日報_ｺﾒﾝﾄ_日F].[コメント１]"
    xSql = xSql & ",[A_営業日報_ｺﾒﾝﾄ_日F].[コメント２]"
    xSql = xSql & ",[A_営業日報_ｺﾒﾝﾄ_日F].[コメント３]"
    xSql = xSql & ",[A_営業日報_ｺﾒﾝﾄ_日F].[コメント４]"
    xSql = xSql & ",[A_営業日報_ｺﾒﾝﾄ_日F].[コメント５]"
    xSql = xSql & ",[A_営業日報_ｺﾒﾝﾄ_日F].[コメント６]"
    xSql = xSql & ",[A_日別ｺﾒﾝﾄF].[本部ｺﾒﾝﾄ]"
    
    xSql = xSql & " FROM"
    xSql = xSql & "   [Z_年月日] WITH(NOLOCK)"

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

    xSql = xSql & " LEFT JOIN [M_店舗]"
	xSql = xSql & " ON [WK_店舗].企業CD = [M_店舗].企業CD"
	xSql = xSql & " AND [WK_店舗].店舗CD = [M_店舗].店舗CD"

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
    xSql = xSql & "              [A_営業日報_ﾍｯﾀﾞｰF] WITH(NOLOCK)"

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
    xSql = xSql & " LEFT JOIN [A_営業日報_ｺﾒﾝﾄ_日F]"
    xSql = xSql & "   ON [A_営業日報_ｺﾒﾝﾄ_日F].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [A_営業日報_ｺﾒﾝﾄ_日F].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [A_営業日報_ｺﾒﾝﾄ_日F].[売上日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [A_日別ｺﾒﾝﾄF]"
    xSql = xSql & "   ON [A_日別ｺﾒﾝﾄF].[企業CD] = [WK_店舗].[企業CD]"
    xSql = xSql & "  AND [A_日別ｺﾒﾝﾄF].[店舗CD] = [WK_店舗].[店舗CD]"
    xSql = xSql & "  AND [A_日別ｺﾒﾝﾄF].[売上日] = [Z_年月日].[年月日]"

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

    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
        If apintChikuCd <> "0" Then
            xSql = xSql & "  AND [M_店舗].[地区CD] = ?"
            Call xParameterList.AddNumeric(right(apintChikuCd, 4), 4, 0)             '地区CD, numeric(4, 0)
        End If
        If apintGyotaiCd <> "0" Then
            xSql = xSql & "  AND [M_店舗].[業態CD] = ?"
            Call xParameterList.AddNumeric(right(apintGyotaiCd, 4), 4, 0)             '業態CD, numeric(4, 0)
        End If
    End If

    'コメント入力
    Select Case apintCommentInput
    Case P_CON_COMMENT_EXIST
    '有
        xSql = xSql & "  AND ([A_営業日報_ｺﾒﾝﾄ_日F].[コメント１] IS NOT NULL"
        xSql = xSql & "  OR [A_営業日報_ｺﾒﾝﾄ_日F].[コメント２] IS NOT NULL"
        xSql = xSql & "  OR [A_営業日報_ｺﾒﾝﾄ_日F].[コメント３] IS NOT NULL"
        xSql = xSql & "  OR [A_営業日報_ｺﾒﾝﾄ_日F].[コメント４] IS NOT NULL"
        xSql = xSql & "  OR [A_営業日報_ｺﾒﾝﾄ_日F].[コメント５] IS NOT NULL"
        xSql = xSql & "  OR [A_営業日報_ｺﾒﾝﾄ_日F].[コメント６] IS NOT NULL"
        xSql = xSql & "  OR [A_日別ｺﾒﾝﾄF].[本部ｺﾒﾝﾄ]  IS NOT NULL)"
    Case P_CON_COMMENT_NO_EXIST
    '無
        xSql = xSql & "  AND ([A_営業日報_ｺﾒﾝﾄ_日F].[コメント１] IS NULL"
        xSql = xSql & "  AND [A_営業日報_ｺﾒﾝﾄ_日F].[コメント２] IS NULL"
        xSql = xSql & "  AND [A_営業日報_ｺﾒﾝﾄ_日F].[コメント３] IS NULL"
        xSql = xSql & "  AND [A_営業日報_ｺﾒﾝﾄ_日F].[コメント４] IS NULL"
        xSql = xSql & "  AND [A_営業日報_ｺﾒﾝﾄ_日F].[コメント５] IS NULL"
        xSql = xSql & "  AND [A_営業日報_ｺﾒﾝﾄ_日F].[コメント６] IS NULL"
        xSql = xSql & "  AND [A_日別ｺﾒﾝﾄF].[本部ｺﾒﾝﾄ]  IS NULL)"
    'Case P_CON_COMMENT_INPUT_ALL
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
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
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
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
        '単日指定
        xSql = xSql & " [WTA_営業日報_状況一覧].[店舗CD]"                                      '0
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗名称]"                                    '1
    Else
        '範囲指定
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
    If aplngCommentSettingRecordCnt <> 0 Then
        xSql = xSql & "     ," & aparrCommentSettingRecordTbl(3,0)                             '7～12
    Else
        xSql = xSql & "     ,''"
        xSql = xSql & "     ,''"
        xSql = xSql & "     ,''"
        xSql = xSql & "     ,''"
        xSql = xSql & "     ,''"
        xSql = xSql & "     ,'',"
    End If
    xSql = xSql & "     [WTA_営業日報_状況一覧].[本部からのコメント]"                          '13
    xSql = xSql & "     ,MAX([店舗表示順])"                                                    '14
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[企業CD]"                                     '15
    xSql = xSql & "     ,MAX([WTA_営業日報_状況一覧].[企業名称])"                              '16
    xSql = xSql & "     ,MAX([WTA_営業日報_状況一覧].[店舗名称])"                              '17
    xSql = xSql & "     ,CASE WHEN MAX([WK_店舗].企業CD) IS NULL THEN 1 ELSE 0 END"            '18
    xSql = xSql & "     ,MAX([WTA_営業日報_状況一覧].[店舗CD])"                                '19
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
    
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
        xSql = xSql & " AND [売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)      '売上日, varchar(10)
    End If

    xSql = xSql & " GROUP BY"
    '検索条件
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
        '単日指定
        xSql = xSql & " [WTA_営業日報_状況一覧].[企業CD]"
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗CD]"               
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗名称]"             
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗表示順]"             
    Else
        '範囲指定
        xSql = xSql & " [WTA_営業日報_状況一覧].[企業CD]"
        xSql = xSql & ",[WTA_営業日報_状況一覧].[売上日]" 
        xSql = xSql & ",[WTA_営業日報_状況一覧].[店舗表示順]"             
    End If
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[日次コメント１]"       
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[日次コメント２]"       
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[日次コメント３]"       
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[日次コメント４]"       
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[日次コメント５]"       
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[日次コメント６]"       
    xSql = xSql & "     ,[WTA_営業日報_状況一覧].[本部からのコメント]"   

    If apintTaishoKikan = P_CON_TAISHO_KIKAN_RANGE Then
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

Function afGetTenpoList()
'************************************************************************
'*  関数名      : Function afGetTenpoList()
'*  機能概要    : 明細部店舗のセレクトボックス用データを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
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
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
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
    'SVR、対象期間が「単日指定」の場合は、企業ごとにヘッダーを入れる
    If (apintFcMode = G_CON_FC_MODE_SVR) And (apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE) Then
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

    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
        xSql = xSql & " AND [売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)      '売上日, varchar(10)
    Else
        xSql = xSql & " AND [店舗表示順] = ?"
        Call xParameterList.AddNumeric(apintSelTenpoCd, 4, 0)       '店舗CD, numeric(4, 0)
    End If

    'SVR、対象期間が「単日指定」の場合は、企業ごとにヘッダーを入れる
    If (apintFcMode = G_CON_FC_MODE_SVR) And (apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE) Then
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

Function afGetCommentSetting()
'************************************************************************
'*  関数名      : Function afGetCommentSetting()
'*  機能概要    : 営業コメント入力設定データを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

    afGetCommentSetting = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [行区分]"
    xSql = xSql & " ,[ｺﾒﾝﾄﾀｲﾄﾙ]"
    xSql = xSql & " ,[表示制御ﾌﾗｸﾞ]"
    xSql = xSql & " ,( "
    xSql = xSql & " SELECT '日次コメント' + CONVERT(VARCHAR(1), 行区分) + ',' FROM M_営業日報_ｺﾒﾝﾄ設定"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    xSql = xSql & "   AND 列区分 = 0"
    xSql = xSql & " ORDER BY 表示順,行区分"
    xSql = xSql & " FOR XML PATH('')"
    xSql = xSql & "  ) AS コメント表示順"
    xSql = xSql & " FROM [M_営業日報_ｺﾒﾝﾄ設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    xSql = xSql & " AND [列区分] = 0"
    xSql = xSql & " ORDER BY 表示順,行区分"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngCommentSettingRecordCnt, aparrCommentSettingRecordTbl, "afGetCommentSetting(kensakuLoad_meisai_itiran.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS,SQL_DATA_NONE
    End Select
    Set xParameterList = Nothing

    afGetCommentSetting = True

End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    Dim xIdx
    Dim xRecCnt
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_RANGE Then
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
               <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
                   <%= cfFormatDateNengappi(apdateTaishoKikanFrom) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanFrom, 1)),1) & ")" %>
               <% Else %>
                   <%= cfFormatDateNengappi(apdateTaishoKikanFrom) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanFrom, 1)),1) & ")" %>
                   ～
                   <%= cfFormatDateNengappi(apdateTaishoKikanTo) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanTo, 1)),1) & ")" %>
               <% End If %>
            </td>
            <td>コメント入力</td>
            <td>：</td>
            <td>
                <%
                Select Case apintCommentInput
                Case P_CON_COMMENT_EXIST
                    cwStr("有")
                Case P_CON_COMMENT_NO_EXIST
                    cwStr("無")
                Case P_CON_COMMENT_INPUT_ALL
                    cwStr("全て")
                End Select
                %>
            </td>
        </tr>
        <tr>
            <td>店舗名</td>
            <td>：</td>
            <td>
            <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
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
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'*              : Rev 22.7.7  No.301_ios15-ipados15対応  スクロール時に列サイズがずれる不具合 by 村山
'************************************************************************
    Dim xIdx
    Dim xStyle
    Dim xFixedHead
    Dim xColCount
    
    xColCount = 0
    If aplngCommentSettingRecordCnt <> 0 Then
        For xIdx = 0 To 5
            If aparrCommentSettingRecordTbl(2,xIdx) = True Then
                xColCount = xColCount + 1
            End If
        Next
    End If
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
        xStyle = "width:" & 625 + (xColCount * 335) & "px"
        xFixedHead = "rows: 2; cols: 7; body-header-id:commandContainer; box-shadow:0 0 0 0;"
    Else
        xStyle = "width:" & 496 + (xColCount * 335) & "px"
        xFixedHead = "rows: 2; cols: 6; body-header-id:commandContainer; box-shadow:0 0 0 0;"
    End If
%>
<table class="tbl_radius tbl_shadow tbl_border" style="<% cwStr(xStyle) %>" id="detailTable_loadMeisai" _fixedhead="<%= xFixedHead %>">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
aplngGokeiIndex = 0
'SVR、対象期間が「単日指定」の場合は、企業ごとにヘッダーを入れる
If Not((apintFcMode = G_CON_FC_MODE_SVR) And (apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE)) Then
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
<input type="hidden" id="hidCommentInput"       value="<% cwStr(apintCommentInput) %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    
%>
<colgroup>
    <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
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
    <% If aplngCommentSettingRecordCnt <> 0 Then %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_1) = True Then %>
            <col width="335px"><%'コメント１%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_2) = True Then %>
            <col width="335px"><%'コメント２%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_3) = True Then %>
            <col width="335px"><%'コメント３%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_4) = True Then %>
            <col width="335px"><%'コメント４%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_5) = True Then %>
            <col width="335px"><%'コメント５%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_6) = True Then %>
            <col width="335px"><%'コメント６%>
        <% End If %>
    <% End If %>
    <col width="335px"><%'本部からのコメント%>
    
</colgroup>
<tr>
    <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
        <td class="cell_header cell_center" nowrap rowspan="2">店舗<br/>ｺｰﾄﾞ</td>
        <td class="cell_header cell_center" nowrap rowspan="2">店舗名</td>
    <% Else %>
        <td class="cell_header cell_center" nowrap rowspan="2">売上日</td>
    <% End If %>
    <td class="cell_header cell_center" nowrap  colspan="2">予算</td>
    <td class="cell_header cell_center" nowrap  colspan="2">実績</td>
    <td class="cell_header cell_center" nowrap rowspan="2">予算比<br/>(%)</td>
    <% If aplngCommentSettingRecordCnt <> 0 Then %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_1) = True Then %>
            <td class="cell_header cell_center" nowrap rowspan="2"><% cwStr(aparrCommentSettingRecordTbl(1,IDX_COMMENT_SETTING_1)) %></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_2) = True Then %>
            <td class="cell_header cell_center" nowrap rowspan="2"><% cwStr(aparrCommentSettingRecordTbl(1,IDX_COMMENT_SETTING_2)) %></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_3) = True Then %>
            <td class="cell_header cell_center" nowrap rowspan="2"><% cwStr(aparrCommentSettingRecordTbl(1,IDX_COMMENT_SETTING_3)) %></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_4) = True Then %>
            <td class="cell_header cell_center" nowrap rowspan="2"><% cwStr(aparrCommentSettingRecordTbl(1,IDX_COMMENT_SETTING_4)) %></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_5) = True Then %>
            <td class="cell_header cell_center" nowrap rowspan="2"><% cwStr(aparrCommentSettingRecordTbl(1,IDX_COMMENT_SETTING_5)) %></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_6) = True Then %>
            <td class="cell_header cell_center" nowrap rowspan="2"><% cwStr(aparrCommentSettingRecordTbl(1,IDX_COMMENT_SETTING_6)) %></td>
        <% End If %>
    <% End If %>
    <td class="cell_header cell_center" nowrap rowspan="2">本部からのコメント</td>
</tr>
<tr>
    <td class="cell_header cell_center" nowrap>売上客数</td>
    <td class="cell_header cell_center" nowrap>売上金額</td>
    <td class="cell_header cell_center" nowrap>売上客数</td>
    <td class="cell_header cell_center" nowrap>売上金額</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableGokei()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableGokei()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する(合計部分)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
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
    <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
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
    <% If aplngCommentSettingRecordCnt <> 0 Then %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_1) = True Then %>
            <col min-width="335px"><%'コメント１%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_2) = True Then %>
            <col min-width="335px"><%'コメント２%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_3) = True Then %>
            <col min-width="335px"><%'コメント３%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_4) = True Then %>
            <col min-width="335px"><%'コメント４%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_5) = True Then %>
            <col min-width="335px"><%'コメント５%>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_6) = True Then %>
            <col min-width="335px"><%'コメント６%>
        <% End If %>
    <% End If %>
    <col min-width="335px"><%'本部からのコメント%>
</colgroup>
<tr>
    <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
        <%
        'SVR、対象期間が「単日指定」の場合は、企業ごとにヘッダーを入れる
        If (apintFcMode = G_CON_FC_MODE_SVR) And (apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE) Then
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
    <% If aplngCommentSettingRecordCnt <> 0 Then %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_1) = True Then %>
            <td class="cell_field cell_right"></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_2) = True Then %>
            <td class="cell_field cell_right"></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_3) = True Then %>
            <td class="cell_field cell_right"></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_4) = True Then %>
            <td class="cell_field cell_right"></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_5) = True Then %>
            <td class="cell_field cell_right"></td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_6) = True Then %>
            <td class="cell_field cell_right"></td>
        <% End If %>
    <% End If %>
    <td class="cell_field cell_right"></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    Const IDX_TENPO_CODE                  = 0
    Const IDX_TENPO_NAME                  = 1
    Const IDX_YOSAN_KYAKUSU               = 2
    Const IDX_YOSAN_KINGAKU               = 3
    Const IDX_YOSAN_RATE                  = 4
    Const IDX_JISSEKI_KYAKUSU             = 5
    Const IDX_JISSEKI_KINGAKU             = 6

    Const IDX_COMMENT_1                   = 7
    Const IDX_COMMENT_2                   = 8
    Const IDX_COMMENT_3                   = 9
    Const IDX_COMMENT_4                   = 10
    Const IDX_COMMENT_5                   = 11
    Const IDX_COMMENT_6                   = 12
    Const IDX_COMMENT_HONBU               = 13
    
    Const IDX_TENPO_INDEX                 = 14
    Const IDX_KIGYO_CODE                  = 15
    Const IDX_KIGYO_NAME                  = 16
    Const IDX_TENPO_NAME_WK               = 17
    Const IDX_HEITEN_FLG                  = 18
    Const IDX_TENPO_CD_WK                 = 19

    Const IDX_URIAGE_DATE                 = 0
    
    Dim xUriageDate
    Dim xTenpoCd
    Dim xTenpoIndex
    Dim xKintaiData
    Dim xNippoData
    Dim xTenpoName
    Dim xHeitenFlg

    Dim xCommentOverFlg
   
    'SVR、対象期間が「単日指定」の場合は、企業ごとにヘッダーを入れる
    If (apintFcMode = G_CON_FC_MODE_SVR) And (apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE) Then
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
    
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
        '単日指定
        xUriageDate = apdateTaishoKikanFrom
        xTenpoCd = aparrRecordTbl(IDX_TENPO_CODE, vIdx)
        xTenpoIndex = aparrRecordTbl(IDX_TENPO_INDEX, vIdx)
        xTenpoName = aparrRecordTbl(IDX_TENPO_NAME_WK, vIdx)
        xHeitenFlg = aparrRecordTbl(IDX_HEITEN_FLG, vIdx)
    Else
        '範囲指定
        xUriageDate = aparrRecordTbl(IDX_URIAGE_DATE, vIdx)
        xTenpoCd = aparrRecordTbl(IDX_TENPO_CD_WK, vIdx)
        xTenpoIndex = aparrRecordTbl(IDX_TENPO_INDEX, vIdx)
        xTenpoName = aparrRecordTbl(IDX_TENPO_NAME_WK, vIdx)
        xHeitenFlg = aparrRecordTbl(IDX_HEITEN_FLG, vIdx)
    End If
%>
<tr style="height:60px;">
    <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
         '単日指定
    %>
        <td class="cell_field cell_right" nowrap>
            <span class="forLinkText" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');"><% cwStr(aparrRecordTbl(IDX_TENPO_CODE, vIdx)) %></span>
            <input type="hidden" id="intTenpoCd_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
        </td>
        <td class="cell_field cell_left" nowrap>
            <span class="forLinkText" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');"><% cwStr(aparrRecordTbl(IDX_TENPO_NAME, vIdx)) %></span>
        </td>
    <% Else
         '範囲指定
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
    <% If aplngCommentSettingRecordCnt <> 0 Then %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_1) = True Then %>
            <td class="cell_field cell_left" style="position: relative"> 
                <%= afEditComment(aparrRecordTbl(IDX_COMMENT_1, vIdx), xCommentOverFlg) %>
                <% If xCommentOverFlg = True Then%>
                    <img src="<% cwStr(P_CON_IMG_ICON_TRANSITION) %>" class="img_button img_right" style="position: absolute; right: 0px; bottom: 0px;" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');" />
                <% End If %>
            </td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_2) = True Then %>
            <td class="cell_field cell_left" style="position: relative"> 
                <%= afEditComment(aparrRecordTbl(IDX_COMMENT_2, vIdx), xCommentOverFlg) %>
                <% If xCommentOverFlg = True Then%>
                    <img src="<% cwStr(P_CON_IMG_ICON_TRANSITION) %>" class="img_button img_right" style="position: absolute; right: 0px; bottom: 0px;" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');" />
                <% End If %>
            </td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_3) = True Then %>
            <td class="cell_field cell_left" style="position: relative"> 
                <%= afEditComment(aparrRecordTbl(IDX_COMMENT_3, vIdx), xCommentOverFlg) %>
                <% If xCommentOverFlg = True Then%>
                    <img src="<% cwStr(P_CON_IMG_ICON_TRANSITION) %>" class="img_button img_right" style="position: absolute; right: 0px; bottom: 0px;" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');" />
                <% End If %>
            </td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_4) = True Then %>
            <td class="cell_field cell_left" style="position: relative"> 
                <%= afEditComment(aparrRecordTbl(IDX_COMMENT_4, vIdx), xCommentOverFlg) %>
                <% If xCommentOverFlg = True Then%>
                    <img src="<% cwStr(P_CON_IMG_ICON_TRANSITION) %>" class="img_button img_right" style="position: absolute; right: 0px; bottom: 0px;" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');" />
                <% End If %>
            </td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_5) = True Then %>
            <td class="cell_field cell_left" style="position: relative"> 
                <%= afEditComment(aparrRecordTbl(IDX_COMMENT_5, vIdx), xCommentOverFlg) %>
                <% If xCommentOverFlg = True Then%>
                    <img src="<% cwStr(P_CON_IMG_ICON_TRANSITION) %>" class="img_button img_right" style="position: absolute; right: 0px; bottom: 0px;" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');" />
                <% End If %>
            </td>
        <% End If %>
        <% If aparrCommentSettingRecordTbl(2,IDX_COMMENT_SETTING_6) = True Then %>
            <td class="cell_field cell_left" style="position: relative"> 
                <%= afEditComment(aparrRecordTbl(IDX_COMMENT_6, vIdx), xCommentOverFlg) %>
                <% If xCommentOverFlg = True Then%>
                    <img src="<% cwStr(P_CON_IMG_ICON_TRANSITION) %>" class="img_button img_right" style="position: absolute; right: 0px; bottom: 0px;" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');" />
                <% End If %>
            </td>
        <% End If %>
    <% End If %>
    <td class="cell_field cell_left" style="position: relative"> 
        <%= afEditComment(aparrRecordTbl(IDX_COMMENT_HONBU, vIdx), xCommentOverFlg) %>
        <% If xCommentOverFlg = True Then%>
            <img src="<% cwStr(P_CON_IMG_ICON_TRANSITION) %>" class="img_button img_right" style="position: absolute; right: 0px; bottom: 0px;" onclick="asMovePageTEFB30(1,'<% cwStr(xUriageDate) %>','<% cwStr(xTenpoIndex) %>','<% cwStr(xTenpoCd) %>','<% cwStr(xTenpoName) %>','<% cwStr(xHeitenFlg) %>');" />
        <% End If %>
    </td>

</tr>
<%
End Sub

Function afEditComment(ByVal vComment, ByRef rCommentOverFlg)
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : コメントを25文字での折り返し文字列にする
'*  引数        : ByVal vComment：編集対象コメント
'*  戻り値      : 編集後コメント
'*              : ByRef rCommentOverFlg : 表示可能文字数超過フラグ(OUT)
'*  備考        :
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    Const X_CON_COMMENT_LENGTH = 25
    Const X_CON_ROW_LENGTH = 4
    Dim xComment
    Dim xResult
    Dim xIdx
    
    rCommentOverFlg = False
    If Not IsNull(vComment) Then
        vComment = Replace(vComment, vbCrLf, "")
	    vComment = Replace(vComment, vbCr, "")
	    vComment = Replace(vComment, vbLf, "")
    End If
    If Mid(vComment,101) <> "" Then 
        '文字数が101文字以上の場合表示可能文字数超過
        rCommentOverFlg = True
    End If

    For xIdx = 0 To X_CON_ROW_LENGTH - 1
        xComment = Mid(vComment,(xIdx * X_CON_COMMENT_LENGTH) + 1, X_CON_COMMENT_LENGTH)
        If xComment <> "" Then
            If xIdx <> 0 Then
                xResult = xResult & "<br>"
            End If
            xResult = xResult & xComment
        End If
    Next
    afEditComment = xResult

End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>

