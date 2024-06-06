<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_JishaKanriCodeMeisai.asp
'*  機能概要    : 自社管理コード検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

    Dim apstrLogName
    Dim aplngRecordFrom
    Dim aplngRecordTo
    Dim aplngMaxPage
    Dim aparrWorkJishaKanri()
    Dim apintWorkJishaKanriPageCnt
    Dim apintWorkJishaKanriAllCnt
    Dim apblnIsRedisplay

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
    apstrLogName = SESSION("PROCID")
    aplngCurrentPage = apRequestDataMap.GetLng("hidJishaKanriCodeSettingCurrentPage", 1)
    aplngDisplayCount = apRequestDataMap.GetLng("lngJishaKanriCodeSettingDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("hidStrJishKanriSettingWorkCreateDate", cfSetDatetime())
    apblnIsRedisplay = apRequestDataMap.GetBool("blnRedisplayFlg")
    apstrSourceId = apRequestDataMap.GetStr("strSourceId")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    aplngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    aplngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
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
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

    ''--------------------------------------------------------
    '' ワークデータ登録処理
    ''--------------------------------------------------------

    objConn.BeginTrans 'トランザクション開始

    If Not apblnIsRedisplay Then

        If Not afDeleteWork_MeisaiSearch() Then
            objConn.RollbackTrans 'ロールバック
            Call cfCloseDatabase
            Exit Sub
        End If
        
        If Not afInsertWork_MeisaiSearch() Then
            objConn.RollbackTrans 'ロールバック
            Call cfCloseDatabase
            Exit Sub
        End If
        
        If Not afUpdateWork_RowNumber() Then
            objConn.RollbackTrans 'ロールバック
            Call cfCloseDatabase
            Exit Sub
        End If

    Else

        If Not afUpdateWork_Pagination() Then
            objConn.RollbackTrans 'ロールバック
            Call cfCloseDatabase
            Exit Sub
        End If

    End If

    If Not afUpdateWork_ValidSetting() Then
        objConn.RollbackTrans 'ロールバック
        Call cfCloseDatabase
        Exit Sub
    End If

    objConn.CommitTrans 'コミット

    If Not afGetWorkDataList() Then
        Call cfCloseDatabase
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_JishaKanri()
    Else
        Call asCreateHtml_JishaKanri_Error()
    End If
    Set apRequestDataMap = Nothing

End Sub

Sub asCreateHtml_JishaKanri()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanrii()
'*  機能概要    : 処理結果HTMLの出力処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xIdx
    Dim xstrBgColor
    Dim xSettingTani
    Dim xstrCode
    Dim xValidSetting
    Dim xstrInputJishaCode

    ' 総ページ数の計算
    aplngMaxPage = (apintWorkJishaKanriAllCnt + aplngDisplayCount - 1) \ aplngDisplayCount

%>

    <%'▼ページネーション部▼ %>
    <table id="tblJishaKanriCodePageButtons">
        <tr>
            <td style="width:45px">
                <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_JishaKanriCodeSettingMeisaiSearch"class="img_button <%=afCreateClassName("Prev") %>" alt="先頭ページに戻る" title="先頭ページに戻る"
                 onclick="asReDisplay_JishaKanriCodeSettingMeisaiSearch(this);" />
            </td>
            <td style="width:45px">
                <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_JishaKanriCodeSettingMeisaiSearch" class="img_button <%=afCreateClassName("Prev") %>" alt="前ページに戻る" title="前ページに戻る"
                 onclick="asReDisplay_JishaKanriCodeSettingMeisaiSearch(this);" />
            </td>
            <td style="width:140px" class="cell_right">
                <select id="lngJishaKanriCodeSettingCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_JishaKanriCodeSettingMeisaiSearch(this);">
                <% If apintWorkJishaKanriAllCnt > 0 Then %>
                <%  For xIdx = 1 To aplngMaxPage %>
                    <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
                <%  Next %>
                <% Else %>
                    <option value="0" selected>0</option>
                <% End If %>
                </select>
                /<% cwStr(aplngMaxPage) %>ページ
            </td>
            <td style="width:60px" class="cell_left">
                （<% cwStr(apintWorkJishaKanriAllCnt) %>件）
            </td>
            <td style="width:45px">
                <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_JishaKanriCodeSettingMeisaiSearch" class="img_button <%=afCreateClassName("Next") %>" alt="次ページに進む" title="次ページに進む"
                 onclick="asReDisplay_JishaKanriCodeSettingMeisaiSearch(this);" />
            </td>
            <td style="width:45px">
                <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_JishaKanriCodeSettingMeisaiSearch" class="img_button <%=afCreateClassName("Next") %>" alt="最終ページに進む" title="最終ページに進む"
                 onclick="asReDisplay_JishaKanriCodeSettingMeisaiSearch(this);" />
            </td>
            <td style="width:140px; padding-right: 10px;" class="cell_right">
                表示件数
                <select id="hidJishaKanriCodeSettingDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_JishaKanriCodeSettingMeisaiSearch(this);">
                <% For xIdx = 0 To UBound(aparrJishaKanriCodeSearchMaxCount) %>
                    <option value="<% cwStr(aparrJishaKanriCodeSearchMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrJishaKanriCodeSearchMaxCount(xIdx))) %>><% cwStr(aparrJishaKanriCodeSearchMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
            </td>
        </tr>
    </table>
    <%'▲ページネーション部▲ %>
    <%'▼明細部▼ %>
    <table>
        <thead>
            <tr style="width:720px;">
                <td class="cell_header cell_center" style="width:10%;white-space:nowrap;">設定単位</td>
                <td class="cell_header cell_center" style="width:20%;white-space:nowrap;">コード</td>
                <td class="cell_header cell_center" style="width:40%;white-space:nowrap;">名称</td>
                <td class="cell_header cell_center" style="width:10%;white-space:nowrap;">有効設定</td>
                <td class="cell_header cell_center" style="width:20%;white-space:nowrap;">自社管理コード</td>
            </tr>
        </thead>
        <tbody>
            <% For xIdx = 0 to apintWorkJishaKanriPageCnt - 1 %>
                <% '背景色クラスをセット
                Select Case CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_TANNIKUBUN, xIdx))
                Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_KIGYO
                    xstrBgColor = "cell_field_kigyo"
                Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_TENPO
                    xstrBgColor = "cell_field_tenpo"
                Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_BUMON
                    xstrBgColor = "cell_field_bumon"
                End Select  
                %>
                <tr>
                    <td class="<% cwStr(xstrBgColor) %>" style="text-align:center;">
                        <%'設定単位 
                        Select Case CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_TANNIKUBUN, xIdx))
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_KIGYO
                            xSettingTani = "企業"
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_TENPO
                            xSettingTani = "店舗"
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_BUMON
                            xSettingTani = "部門"
                        End Select  
                        %>
                        <% CwStr(xSettingTani) %>
                    </td>
                    <td class="<% cwStr(xstrBgColor) %>" style="text-align:right;">
                        <%'コード %>
                        <%
                        Select Case CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_TANNIKUBUN, xIdx))
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_KIGYO
                            xstrCode = CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_KIGYOCD, xIdx))
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_TENPO
                            xstrCode = CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_TENPOCD, xIdx))
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_BUMON
                            xstrCode = CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_BUMONCD, xIdx))
                        End Select
                        %>
                        <% cwStr(xstrCode) %>
                    </td>
                    <td class="<% cwStr(xstrBgColor) %>" style="text-align:left;">
                        <%'名称 %>
                        <% cwStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_MEISHO, xIdx)) %>
                    </td>
                    <td class="<% cwStr(xstrBgColor) %>" style="text-align:center;">
                        <%'有効設定
                        Select Case CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_VALIDKUBUN, xIdx))
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_KIGYO
                            xValidSetting = "企業"
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_TENPO
                            xValidSetting = "店舗"
                        Case P_CON_IDX_JISHAKANRICODE_SETTINGTANI_BUMON
                            xValidSetting = "部門"
                        End Select
                        %>
                        <% CwStr(xValidSetting) %>
                    </td>
                    <td class="<% cwStr(xstrBgColor) %>">
                        <%
                        If CBool(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_EMPTY, xIdx)) Then
                            xstrInputJishaCode = ""
                        Else
                            xstrInputJishaCode = CStr(aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_JISHAKANRICD, xIdx))
                        End If
                        %>
        
                        <%'自社管理コード %>
                        <input type="text" id="idInputJishaKanriCode_<%=aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_ROWNUMBER, xIdx) %>" class="inputJishaKanriCode" style="width:100%;ime-mode:disabled;" maxlength="8" value="<% cwStr(xstrInputJishaCode) %>" />
                        <input type="hidden" id="idJishaKanriCodeOriginal_<%=aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_ROWNUMBER, xIdx) %>" value="<% cwStr(xstrInputJishaCode) %>" />
                    </td>
                </tr>
            <% Next %>
        </tbody>
    </table>
    <%'▲明細部▲ %>

    <input type="hidden" id="hidJishaKanriSettingMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
    <input type="hidden" id="strWorkCreateDate_jishaKanri" value="<%=apstrWorkCreateDate %>" />
    <input type="hidden" id="hidRowCount_jishaKanri" value="<%=apintWorkJishaKanriAllCnt %>" />
    <input type="hidden" id="hidRowNumberFrom" value="<%=aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_ROWNUMBER, 0) %>" />
    <input type="hidden" id="hidRowNumberTo" value="<%=aparrWorkJishaKanri(P_CON_IDX_JISHAKANRICODE_SETTING_ROWNUMBER, apintWorkJishaKanriPageCnt - 1) %>" />
    <input type="hidden" id="hidJishaKanriCodeSettingCurrentPage" value="<%=aplngCurrentPage %>" />
    <input type="hidden" id="hidJishaKanriCodeSettingMaxPage" value="<%=aplngMaxPage %>" />
<%
End Sub

Function afCreateClassName(vButton)
'************************************************************************
'*  関数名      : Function afCreateClassName
'*  機能概要    : ページネーション用ボタン表示可否判断用のクラスを付与する
'*  引数        : vButton ボタン名
'*  戻り値      : クラス名
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xClass

    afCreateClassName = ""

    Select Case vButton
    Case "Prev"
        If aplngCurrentPage > 1 Then
            xClass = "visibilityVisible"
        Else
            xClass = "visibilityHidden"
        End If
    Case "Next"
        If aplngCurrentPage < aplngMaxPage Then
            xClass = "visibilityVisible"
        Else
            xClass = "visibilityHidden"
        End If
    Case Else
        xClass = ""
    End Select

    afCreateClassName = xClass

End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xCnt
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "WHERE [作成日時] = ? "
    xSql = xSql & "  AND [SESSIONID] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "  AND [仕入先CD] = ? "
    xSql = xSql & "  AND [一時保存ﾌﾗｸﾞ] = 0 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) '仕入先CD, numeric(8, 0)
    
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDeleteWork_MeisaiSearch(kensakuLoad_JishaKanriCodeMeisai.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afDeleteWork_MeisaiSearch = True
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 一時保存レコードを考慮する
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xCnt

    aplngSelectedKigyoCode = apRequestDataMap.GetLng("hidLngSelectedKigyoCode_JishaKanri", 0)
    aplngTenpoCode = apRequestDataMap.GetLng("idTenpoSelector", 0)
    aplngBumonCode = apRequestDataMap.GetLng("idBumonSelector", 0)
    
    afInsertWork_MeisaiSearch = False
    Set xParameterList = New ParameterList

    xSql = ""

    '一時保存ワークとマージして登録する
    xSql = xSql & "INSERT "
    xSql = xSql & "INTO [WM_仕入先自社管理コード] ( "
    xSql = xSql & "    [作成日時] "
    xSql = xSql & "    , [SESSIONID] "
    xSql = xSql & "    , [サーバー名] "
    xSql = xSql & "    , [仕入先CD] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [一時保存ﾌﾗｸﾞ] " '1:一時保存 0:明細表示用
    xSql = xSql & "    , [自社管理CD] "
    xSql = xSql & "    , [設定単位区分] " '1:企業 2:店舗 3:部門
    xSql = xSql & "    , [名称] "         '企業名称 or 店舗名称 or 部門名称
    xSql = xSql & "    , [空欄ﾌﾗｸﾞ] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "    ? AS [作成日時] "
    xSql = xSql & "    , ? AS [SESSIONID] "
    xSql = xSql & "    , ? AS [サーバー名] "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & "    , [TMP_仕入先自社管理コード].[仕入先CD] "
    xSql = xSql & "    , [TMP_仕入先自社管理コード].[企業CD] "
    xSql = xSql & "    , [TMP_仕入先自社管理コード].[店舗CD] "
    xSql = xSql & "    , [TMP_仕入先自社管理コード].[部門CD] "
    xSql = xSql & "    , 0 AS [一時保存ﾌﾗｸﾞ] "
    xSql = xSql & "    , COALESCE([WK_一時保存].[自社管理CD], [TMP_仕入先自社管理コード].[自社管理CD]) AS [自社管理CD] "
    xSql = xSql & "    , [TMP_仕入先自社管理コード].[設定単位区分] "
    xSql = xSql & "    , [TMP_仕入先自社管理コード].[名称] "
    xSql = xSql & "    , COALESCE([WK_一時保存].[空欄ﾌﾗｸﾞ], [TMP_仕入先自社管理コード].[空欄ﾌﾗｸﾞ]) AS [空欄ﾌﾗｸﾞ] "
    xSql = xSql & "FROM ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "        [M_仕入先自社管理コード].[仕入先CD] "
    xSql = xSql & "        , [M_仕入先自社管理コード].[企業CD] "
    xSql = xSql & "        , [M_仕入先自社管理コード].[店舗CD] "
    xSql = xSql & "        , [M_仕入先自社管理コード].[部門CD] "
    xSql = xSql & "        , 0 AS [一時保存ﾌﾗｸﾞ] "
    xSql = xSql & "        , [M_仕入先自社管理コード].[自社管理CD] "
    xSql = xSql & "        , CASE WHEN [M_仕入先自社管理コード].[部門CD] > 0 THEN 3 "
    xSql = xSql & "              ELSE CASE WHEN [M_仕入先自社管理コード].[店舗CD] > 0 THEN 2 "
    xSql = xSql & "                  ELSE 1 END "
    xSql = xSql & "            END AS [設定単位区分] "
    xSql = xSql & "        , COALESCE([M_部門].[部門名称], [M_店舗].[店舗名称], [M_企業].[企業名称]) AS [名称] "
    xSql = xSql & "        , 0 AS [空欄ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "        INNER JOIN [M_企業] WITH (NOLOCK) "
    xSql = xSql & "            ON [M_仕入先自社管理コード].[企業CD] = [M_企業].[企業CD] "
    xSql = xSql & "        LEFT JOIN [M_店舗] WITH (NOLOCK)"
    xSql = xSql & "            ON [M_仕入先自社管理コード].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[店舗CD] = [M_店舗].[店舗CD] "
    xSql = xSql & "        LEFT JOIN [M_部門] WITH (NOLOCK) "
    xSql = xSql & "            ON [M_仕入先自社管理コード].[企業CD] = [M_部門].[企業CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[店舗CD] = [M_部門].[店舗CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[部門CD] = [M_部門].[部門CD] "
    xSql = xSql & "    WHERE [M_仕入先自社管理コード].[仕入先CD] = ? "
    xSql = xSql & "      AND [M_仕入先自社管理コード].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    If aplngTenpoCode > 0 Then
        xSql = xSql & "  AND [M_仕入先自社管理コード].[店舗CD] IN (0, ?) "
        Call xParameterList.AddNumeric(aplngTenpoCode, 8,0)                 '店舗CD, numeric(8, 0)
        If aplngBumonCode > 0 Then
            xSql = xSql & " AND [M_仕入先自社管理コード].[部門CD] IN (0, ?) "
            Call xParameterList.AddNumeric(aplngBumonCode, 8,0)             '部門CD, numeric(8, 0)
        End If
    End If
    '未設定(企業)
    xSql = xSql & "    UNION ALL "
    xSql = xSql & "    SELECT "
    xSql = xSql & "        ? AS [仕入先CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    xSql = xSql & "        , [M_企業仕入先].[企業CD] "
    xSql = xSql & "        , 0 AS [店舗CD] "
    xSql = xSql & "        , 0 AS [部門CD] "
    xSql = xSql & "        , 0 AS [一時保存ﾌﾗｸﾞ] "
    xSql = xSql & "        , 0 AS [自社管理CD] "
    xSql = xSql & "        , 1 AS [設定単位区分] "
    xSql = xSql & "        , [M_企業].[企業名称] AS [名称] "
    xSql = xSql & "        , 1 AS [空欄ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "        INNER JOIN [M_企業] WITH (NOLOCK) "
    xSql = xSql & "            ON [M_企業仕入先].[企業CD] = [M_企業].[企業CD] "
    xSql = xSql & "    WHERE [M_企業仕入先].[仕入先CD] = ? "
    xSql = xSql & "      AND [M_企業仕入先].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & "        AND NOT EXISTS ( "
    xSql = xSql & "            SELECT * "
    xSql = xSql & "            FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "            WHERE [M_仕入先自社管理コード].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "              AND [M_仕入先自社管理コード].[企業CD] = [M_企業].[企業CD] "
    xSql = xSql & "              AND [M_仕入先自社管理コード].[店舗CD] = 0 "
    xSql = xSql & "              AND [M_仕入先自社管理コード].[部門CD] = 0 "
    xSql = xSql & "        ) "
    '未設定(店舗)
    xSql = xSql & "    UNION ALL "
    xSql = xSql & "    SELECT "
    xSql = xSql & "        ? AS [仕入先CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    xSql = xSql & "        , [M_企業仕入先].[企業CD] AS [企業CD] "
    xSql = xSql & "        , [TMP_店舗].[店舗CD] AS [店舗CD] "
    xSql = xSql & "        , 0 AS [部門CD] "
    xSql = xSql & "        , 0 AS [一時保存ﾌﾗｸﾞ] "
    xSql = xSql & "        , 0 AS [自社管理CD] "
    xSql = xSql & "        , 2 AS [設定単位区分] "
    xSql = xSql & "        , [TMP_店舗].[店舗名称] AS [名称] "
    xSql = xSql & "        , 1 AS [空欄ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "        INNER JOIN ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonShiiresakiCd, Session("LogonID"), G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngSelectedKigyoCode, "0", xParameterList)
    xSql = xSql & "        ) AS [TMP_店舗]"
    xSql = xSql & "            ON [M_企業仕入先].[企業CD] = [TMP_店舗].[企業CD] "
    If aplngTenpoCode > 0 Then
        xSql = xSql & "       AND [TMP_店舗].[店舗CD] IN (0, ?) "
        Call xParameterList.AddNumeric(aplngTenpoCode, 8,0)                 '店舗CD, numeric(8, 0)
    End If
    xSql = xSql & "    WHERE [M_企業仕入先].[仕入先CD] = ? "
    xSql = xSql & "      AND [M_企業仕入先].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & "      AND NOT EXISTS ( "
    xSql = xSql & "          SELECT * "
    xSql = xSql & "          FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "          WHERE [M_仕入先自社管理コード].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[店舗CD] = [TMP_店舗].[店舗CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[部門CD] = 0 "
    xSql = xSql & "      ) "
    '未設定(部門)
    xSql = xSql & "    UNION ALL "
    xSql = xSql & "    SELECT "
    xSql = xSql & "        ? AS [仕入先CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    xSql = xSql & "        , [M_企業仕入先].[企業CD] AS [企業CD] "
    xSql = xSql & "        , [TMP_店舗].[店舗CD] AS [店舗CD] "
    xSql = xSql & "        , [M_部門].[部門CD] AS [部門CD] "
    xSql = xSql & "        , 0 AS [一時保存ﾌﾗｸﾞ] "
    xSql = xSql & "        , 0 AS [自社管理CD] "
    xSql = xSql & "        , 3 AS [設定単位区分] "
    xSql = xSql & "        , [M_部門].[部門名称] AS [名称] "
    xSql = xSql & "        , 1 AS [空欄ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "        INNER JOIN ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonShiiresakiCd, Session("LogonID"), G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngSelectedKigyoCode, "0", xParameterList)
    xSql = xSql & "        ) AS [TMP_店舗]"
    xSql = xSql & "            ON [M_企業仕入先].[企業CD] = [TMP_店舗].[企業CD] "
    If aplngTenpoCode > 0 Then
        xSql = xSql & "       AND [TMP_店舗].[店舗CD] IN (0, ?) "
        Call xParameterList.AddNumeric(aplngTenpoCode, 8,0)                 '店舗CD, numeric(8, 0)
    End If
    xSql = xSql & "        INNER JOIN [M_部門] WITH (NOLOCK) "
    xSql = xSql & "            ON [TMP_店舗].[企業CD] = [M_部門].[企業CD] "
    xSql = xSql & "            AND [TMP_店舗].[店舗CD] = [M_部門].[店舗CD] "
    If aplngBumonCode > 0 Then
        xSql = xSql & "        AND [M_部門].[部門CD] IN (0, ?) "
        Call xParameterList.AddNumeric(aplngBumonCode, 8,0)                 '部門CD, numeric(8, 0)
    End If
    xSql = xSql & "    WHERE [M_企業仕入先].[仕入先CD] = ? "
    xSql = xSql & "      AND [M_企業仕入先].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & "      AND NOT EXISTS ( "
    xSql = xSql & "          SELECT * "
    xSql = xSql & "          FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "          WHERE [M_仕入先自社管理コード].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[店舗CD] = [TMP_店舗].[店舗CD] "
    xSql = xSql & "            AND [M_仕入先自社管理コード].[部門CD] = [M_部門].[部門CD] "
    xSql = xSql & "      ) "
    xSql = xSql & ") AS [TMP_仕入先自社管理コード] "

    xSql = xSql & "LEFT JOIN [WM_仕入先自社管理コード] AS [WK_一時保存] WITH (NOLOCK) "
    xSql = xSql & "    ON [TMP_仕入先自社管理コード].[仕入先CD] = [WK_一時保存].[仕入先CD] "
    xSql = xSql & "   AND [TMP_仕入先自社管理コード].[企業CD] = [WK_一時保存].[企業CD] "
    xSql = xSql & "   AND [TMP_仕入先自社管理コード].[店舗CD] = [WK_一時保存].[店舗CD] "
    xSql = xSql & "   AND [TMP_仕入先自社管理コード].[部門CD] = [WK_一時保存].[部門CD] "
    xSql = xSql & "   AND [WK_一時保存].[作成日時] = ? "
    xSql = xSql & "   AND [WK_一時保存].[SESSIONID] = ? "
    xSql = xSql & "   AND [WK_一時保存].[サーバー名] = ? "
    xSql = xSql & "   AND [WK_一時保存].[一時保存ﾌﾗｸﾞ] = 1 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertWork_MeisaiSearch(kensakuLoad_JishaKanriCodeMeisai.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afInsertWork_MeisaiSearch = True
    
End Function

Function afUpdateWork_ValidSetting()
'************************************************************************
'*  関数名      : Function afUpdateWork_ValidSetting
'*  機能概要    : 有効設定区分を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 1:企業 2:店舗 3:部門
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xCnt
    
    afUpdateWork_ValidSetting = False 
    Set xParameterList = New ParameterList  
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_仕入先自社管理コード] "
    xSql = xSql & "SET [有効設定区分] = TMP.[有効設定区分] "
    xSql = xSql & "FROM ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            [作成日時] "
    xSql = xSql & "            , [SESSIONID] "
    xSql = xSql & "            , [サーバー名] "
    xSql = xSql & "            , [仕入先CD] "
    xSql = xSql & "            , [企業CD] "
    xSql = xSql & "            , [店舗CD] "
    xSql = xSql & "            , [部門CD] "
    xSql = xSql & "            , CASE [設定単位区分] "
    xSql = xSql & "                WHEN 1 THEN 1 "
    xSql = xSql & "                WHEN 2 THEN CASE WHEN [空欄ﾌﾗｸﾞ] = 0 THEN 2 ELSE 1 END "
    xSql = xSql & "                WHEN 3 THEN CASE WHEN [空欄ﾌﾗｸﾞ] = 0 THEN 3 "
    xSql = xSql & "                    ELSE CASE WHEN EXISTS ( "
    xSql = xSql & "                            SELECT * "
    xSql = xSql & "                            FROM [WM_仕入先自社管理コード] AS [WK_店舗単位設定] "
    xSql = xSql & "                            WHERE [WK_店舗単位設定].[空欄ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "                              AND [WK_店舗単位設定].[部門CD] = 0 "
    xSql = xSql & "                              AND [WK_店舗単位設定].[一時保存ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "                              AND [WM_仕入先自社管理コード].[仕入先CD] = [WK_店舗単位設定].[仕入先CD] "
    xSql = xSql & "                              AND [WM_仕入先自社管理コード].[企業CD] = [WK_店舗単位設定].[企業CD] "
    xSql = xSql & "                              AND [WM_仕入先自社管理コード].[店舗CD] = [WK_店舗単位設定].[店舗CD] "
    xSql = xSql & "                      ) THEN 2 ELSE 1 END "
    xSql = xSql & "                    END "
    xSql = xSql & "                END AS [有効設定区分] "
    xSql = xSql & "        FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "        WHERE [作成日時] = ? "
    xSql = xSql & "          AND [SESSIONID] = ? "
    xSql = xSql & "          AND [サーバー名] = ? "
    xSql = xSql & "          AND [仕入先CD] = ? "
    xSql = xSql & "          AND [一時保存ﾌﾗｸﾞ] = 0 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "    ) AS TMP "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [WM_仕入先自社管理コード].[作成日時] = TMP.[作成日時] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[SESSIONID] = TMP.[SESSIONID] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[サーバー名] = TMP.[サーバー名] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[企業CD] = TMP.[企業CD] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[店舗CD] = TMP.[店舗CD] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[部門CD] = TMP.[部門CD] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[一時保存ﾌﾗｸﾞ] = 0 "
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateWork_ValidSetting(kensakuLoad_JishaKanriCodeMeisai.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateWork_ValidSetting = True
    
End Function

Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xCnt

    
    afUpdateWork_RowNumber = False 
    Set xParameterList = New ParameterList  
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_仕入先自社管理コード] "
    xSql = xSql & "SET [行番号] = TMP.[行番号] "
    xSql = xSql & "FROM ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            [作成日時] "
    xSql = xSql & "            , [SESSIONID] "
    xSql = xSql & "            , [サーバー名] "
    xSql = xSql & "            , [仕入先CD] "
    xSql = xSql & "            , [企業CD] "
    xSql = xSql & "            , [店舗CD] "
    xSql = xSql & "            , [部門CD] "
    xSql = xSql & "            , ROW_NUMBER() OVER (ORDER BY [企業CD], [店舗CD], [部門CD]) AS [行番号] "
    xSql = xSql & "        FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "        WHERE [作成日時] = ? "
    xSql = xSql & "            AND [SESSIONID] = ? "
    xSql = xSql & "            AND [サーバー名] = ? "
    xSql = xSql & "            AND [仕入先CD] = ? "
    xSql = xSql & "            AND [一時保存ﾌﾗｸﾞ] = 0 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "    ) AS TMP "
    xSql = xSql & "WHERE [WM_仕入先自社管理コード].[作成日時] = TMP.[作成日時] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[SESSIONID] = TMP.[SESSIONID] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[サーバー名] = TMP.[サーバー名] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[企業CD] = TMP.[企業CD] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[店舗CD] = TMP.[店舗CD] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[部門CD] = TMP.[部門CD] "
    xSql = xSql & "    AND [WM_仕入先自社管理コード].[一時保存ﾌﾗｸﾞ] = 0 "
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateWork_RowNumber(kensakuLoad_JishaKanriCodeMeisai.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateWork_RowNumber = True
    
End Function

Function afUpdateWork_Pagination()
'************************************************************************
'*  関数名      : Function afUpdateWork_Pagination
'*  機能概要    : ページネーション時にワークに画面の入力を反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xIdx '行番号
    Dim xRowNumFrom
    Dim xRowNumTo

    afUpdateWork_Pagination = False

    xRowNumFrom = apRequestDataMap.GetLng("hidRowNumberFrom", 0)
    xRowNumTo =   apRequestDataMap.GetLng("hidRowNumberTo", 0)

    For xIdx = xRowNumFrom to xRowNumTo
        If Not afUpdateWork_Pagination_Sub(xIdx) Then
            Exit Function
        End If
    Next

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    afUpdateWork_Pagination = True

End Function

Function afUpdateWork_Pagination_Sub(vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Pagination_Sub
'*  機能概要    : ページネーション時に画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行番号
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode
    Dim xJishaKanriCode
    
    afUpdateWork_Pagination_Sub = False

    xJishaKanriCode = apRequestDataMap.GetStr("idInputJishaKanriCode_" & vIdx)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_仕入先自社管理コード] "
    xSql = xSql & "SET "
    If xJishaKanriCode <> "" Then
        xSql = xSql & "[自社管理CD] = ? "
        xSql = xSql & ", [空欄ﾌﾗｸﾞ] = 0 "
        Call xParameterList.AddNumeric(xJishaKanriCode, 8,0)      '自社管理CD, numeric(8, 0)
    Else
        xSql = xSql & "[自社管理CD] = 0 "
        xSql = xSql & ", [空欄ﾌﾗｸﾞ] = 1 "
    End If
    xSql = xSql & "WHERE [作成日時] = ? "
    xSql = xSql & "  AND [SESSIONID] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "  AND [仕入先CD] = ? "
    xSql = xSql & "  AND [行番号] = ? "
    xSql = xSql & "  AND [一時保存ﾌﾗｸﾞ] = 0 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)       '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)         'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)           'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)  '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vIdx, 3, 0)                    '行番号, numeric(3, 0)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateWork_Pagination_Sub(kensakuLoad_JishaKanriCodeMeisai.asp)", apstrLogName, true)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateWork_Pagination_Sub = True
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    
    afGetWorkDataList = False

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT COUNT(*) AS [件数] "
    xSql = xSql & "FROM [WM_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "WHERE [作成日時] = ? "
    xSql = xSql & "  AND [SESSIONID] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "  AND [仕入先CD] = ? "
    xSql = xSql & "  AND [一時保存ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "  AND [行番号] > 0 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apintWorkJishaKanriAllCnt, "afGetWorkDataList(kensakuLoad_JishaKanriCodeMeisai.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintWorkJishaKanriAllCnt = CLng(apintWorkJishaKanriAllCnt) 
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [自社管理CD] "
    xSql = xSql & "    , [設定単位区分] "
    xSql = xSql & "    , [有効設定区分] "
    xSql = xSql & "    , [名称] "
    xSql = xSql & "    , [空欄ﾌﾗｸﾞ] "
    xSql = xSql & "    , [行番号] "
    xSql = xSql & "FROM [WM_仕入先自社管理コード] WITH (NOLOCK)"
    xSql = xSql & "WHERE [作成日時] = ? "
    xSql = xSql & "  AND [SESSIONID] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "  AND [仕入先CD] = ? "
    xSql = xSql & "  AND [一時保存ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "  AND [行番号] >= ? "
    xSql = xSql & "  AND [行番号] <= ? "
    xSql = xSql & "ORDER BY [行番号]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngRecordFrom, 3, 0)            '行番号(FROM), numeric(4, 0)
    Call xParameterList.AddNumeric(aplngRecordTo, 3, 0)              '行番号(TO), numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintWorkJishaKanriPageCnt, aparrWorkJishaKanri, "afGetWorkDataList(kensakuLoad_JishaKanriCodeMeisai.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case SQL_DATA_NONE
        Erase aparrWorkJishaKanri
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Sub asCreateHtml_JishaKanri_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : 処理結果HTMLの出力処理（エラー時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
    Case Else
        '"サーバーエラーです。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG)
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
    <div class="forMessage" style="width:100%; text-align:center;"><% Response.Write xMessage %></div>
</div>
<input type="hidden" id="hidJishaKanriCodeSettingMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
