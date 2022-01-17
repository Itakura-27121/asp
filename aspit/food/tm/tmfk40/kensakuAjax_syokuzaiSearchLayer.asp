<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk40/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_syokuzaiSearchLayer.asp
'*  機能概要    : 食材検索レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'*              : Rev 22.1.17  No.268 生産計画発注リスト出力条件の追加 by 鈴木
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
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount_SyokuzaiSearch", 10)
    aplngCurrentPage            = apRequestDataMap.GetInt("hidCurrentPage_SyokuzaiSearch", 1)
    aplngSelTenpoCd             = apRequestDataMap.GetLng("lngTenpoCode_SyokuzaiSearch",aplngLogonTenpoCd)
    apstrSyokuzaiCodeFrom       = apRequestDataMap.GetStr("strSyokuzaiCodeFrom")
    apstrSyokuzaiCodeTo         = apRequestDataMap.GetStr("strSyokuzaiCodeTo")
    apstrSyokuzaiCode           = apRequestDataMap.GetStr("strSyokuzaiCode")
    aplngSyokuzaiCodeMethod     = apRequestDataMap.GetInt("lngSyokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrSyokuzaiName           = apRequestDataMap.GetStr("strSyokuzaiName")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
        Call asCreateHtml_SyokuzaiSearch()
    Else
        Call asCreateHtml_SyokuzaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Function asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'************************************************************************
    
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    Dim xDBResult
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xArray
    Dim xblnJoken
       
    asAjaxMain = False
    xlngRecordFrom = apintDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * aplngCurrentPage
    
    If apblnIsTenpo = True Then
        aplngTenpoCode = aplngLogonTenpoCd
    Else
        '店舗インデックスより、店舗コードを取得する
        aplngTenpoCode = cfGetTenpoCd_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", aplngLogonKigyoCd, aplngSelTenpoCd, agblnDebugMode)
    End If

    Set xParameterList = New ParameterList    

    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & "  FROM [VM_企業店舗食材] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN WITH(NOLOCK)"
    xSql = xSql & "       [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & "    ON [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = [VM_企業店舗食材].[企業CD]"
    xSql = xSql & " WHERE [VM_企業店舗食材].[企業CD] = ?"
    xSql = xSql & "   AND [VM_企業店舗食材].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                    '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)                       '店舗CD, numeric(4, 0)
    xSql = xSql & "   AND ',' + [MNT_生産管理ｺﾝﾄﾛｰﾙ].[焼成持込用大分類CD] + ',' like '%,' + Convert(Varchar, [VM_企業店舗食材].[大分類CD]) + ',%'"
    xSql = xSql & "   AND ("
    xSql = xSql & "     ([VM_企業店舗食材].[半製品区分] = 0)"
    xSql = xSql & "     OR "
    xSql = xSql & "     ([VM_企業店舗食材].[半製品区分] = 1 AND [VM_企業店舗食材].[配送部門CD] <> 0)"
    xSql = xSql & "   )"

    '食材ｺｰﾄﾞ指定時
    Select Case aplngSyokuzaiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrSyokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD = ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)                   '企業食材CD, varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrSyokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, VM_企業店舗食材.企業食材CD) LIKE ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom & "%", 14)             '企業食材CD, varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrSyokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD >= ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)                   '企業食材CD, varchar(13)
        End If
        If apstrSyokuzaiCodeTo <> "" Then
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD <= ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)                     '企業食材CD, varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrSyokuzaiCode <> "" Then
            xArray = Split(apstrSyokuzaiCode, vbLf)
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)                  '企業食材CD, varchar(13)
            Next
            xSql = xSql & ")"
        End If
    End Select
    '食材名指定時
    If apstrSyokuzaiName <> "" Then
        xSql = xSql & "  AND VM_企業店舗食材.企業食材名称 LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrSyokuzaiName & "%", 52)               '食材名称, varchar(50)
    End If

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asAjaxMain(kensakuAjax_syokuzaiSearchLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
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

    xblnJoken = False
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM ( SELECT"
    xSql = xSql & " [企業食材CD]"            '0
    xSql = xSql & ",[企業食材名称]"          '1
    xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY [VM_企業店舗食材].[企業CD] ORDER BY [企業食材CD]) 行番号"
    xSql = xSql & "  FROM [VM_企業店舗食材] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN WITH(NOLOCK)"
    xSql = xSql & "       [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & "    ON [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = [VM_企業店舗食材].[企業CD]"
    xSql = xSql & " WHERE [VM_企業店舗食材].[企業CD] = ?"
    xSql = xSql & "   AND [VM_企業店舗食材].[店舗CD] = ?" 
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)                                '店舗CD, numeric(4, 0)
    xSql = xSql & "   AND ',' + [MNT_生産管理ｺﾝﾄﾛｰﾙ].[焼成持込用大分類CD] + ',' like '%,' + Convert(Varchar, [VM_企業店舗食材].[大分類CD]) + ',%'"
    xSql = xSql & "   AND ("
    xSql = xSql & "     ([VM_企業店舗食材].[半製品区分] = 0)"
    xSql = xSql & "     OR "
    xSql = xSql & "     ([VM_企業店舗食材].[半製品区分] = 1 AND [VM_企業店舗食材].[配送部門CD] <> 0)"
    xSql = xSql & "   )"

    '食材ｺｰﾄﾞ指定時
    Select Case aplngSyokuzaiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrSyokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD = ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)                   '企業食材CD, varchar(13)
            xblnJoken = True
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrSyokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, VM_企業店舗食材.企業食材CD) LIKE ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom & "%", 14)             '企業食材CD, varchar(13)
            xblnJoken = True
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrSyokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD >= ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)                   '企業食材CD, varchar(13)
            xblnJoken = True
        End If
        If apstrSyokuzaiCodeTo <> "" Then
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD <= ?"
            Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)                     '企業食材CD, varchar(13)
            xblnJoken = True
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrSyokuzaiCode <> "" Then
            xArray = Split(apstrSyokuzaiCode, vbLf)
            xSql = xSql & " AND VM_企業店舗食材.企業食材CD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)                  '企業食材CD, varchar(13)
            Next
            xSql = xSql & ")"
            xblnJoken = True
        End If
    End Select
    '食材名指定時
    If apstrSyokuzaiName <> "" Then
        xSql = xSql & "  AND VM_企業店舗食材.企業食材名称 LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrSyokuzaiName & "%", 52)               'ﾒﾆｭｰ名称, varchar(50)
        xblnJoken = True
    End If
    xSql = xSql & " ) WK"
    xSql = xSql & " WHERE [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuAjax_syokuzaiSearchLayer.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        If xblnJoken = True Then
            '検索条件指定時→検索データはありませんでした。
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Else
            '検索条件未指定時→持込み食材データはありませんでした。<br>食材マスタより、登録設定を行ってください。
            aplngResultCode = P_CON_RESULT_CODE_NO_DATA_SHOKUZAIMASTER
        End If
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
    xParameterList.Clear()
 
    Set xParameterList = Nothing
    
    asAjaxMain = False
    
End Function



Sub asCreateHtml_SyokuzaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SyokuzaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>
<table class="tbl_radius tbl_shadow" width="750px">
<%
Call asCreateHtml_SyokuzaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_SyokuzaiSearch_TableField(xIdx)
    Next
End If
%>
</table>

<input type="hidden" id="hidMeisaiSearchResult_SyokuaiSearch"   value="0" />
<input type="hidden" id="lngRecordCnt_SyokuzaiSearch"           value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidDisplayCount_SyokuzaiSearch"        value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="hidSyokuzaiCodeFrom"                   value="<% cwStr(apstrSyokuzaiCodeFrom) %>" />
<input type="hidden" id="hidSyokuzaiCodeTo"                     value="<% cwStr(apstrSyokuzaiCodeTo) %>" />
<input type="hidden" id="hidSyokuzaiCode"                       value="<% cwStr(apstrSyokuzaiCode) %>" />
<input type="hidden" id="hidSyokuzaiCodeShiteiMethod"           value="<% cwStr(aplngSyokuzaiCodeMethod) %>" />
<input type="hidden" id="hidSyokuzaiName"                       value="<% cwStr(apstrSyokuzaiName) %>" />
<input type="hidden" id="strSourceId_SyokuzaiSearch" />
<%
End Sub


Sub asCreateHtml_SyokuzaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SyokuzaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
   

    ' 総ページ数
    xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<tr>
    <td class="" colspan="2" nowrap>
        <table width="100%">
            <tr>
                <td width="185px"></td>
                <td width="45px">
                    <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_SyokuzaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
                     onclick="asReDisplay_SyokuzaiSearch(this);" />
                </td>
                <td width="45px">
                    <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_SyokuzaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
                     onclick="asReDisplay_SyokuzaiSearch(this);" />
                </td>
                <td width="140px" class="cell_right">
                    <select id="intCurrentPage_SyokuzaiSearch" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_SyokuzaiSearch(this);">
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
                    <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_SyokuzaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
                     onclick="asReDisplay_SyokuzaiSearch(this);" />
                </td>
                <td width="45px">
                    <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_SyokuzaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
                     onclick="asReDisplay_SyokuzaiSearch(this);" />
                </td>
                <td width="185px"></td>
            </tr>
        </table>


        <input type="hidden" id="hidMaxPage_SyokuzaiSearch"            value="<% cwStr(xMaxPage) %>" />
    </td>
</tr>
<tr>
    <td class="cell_header cell_center" width="100px" nowrap>食材コード</td>
    <td class="cell_header cell_center" width="*" nowrap>食材名称</td>
</tr>
<%
End Sub


Sub asCreateHtml_SyokuzaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_SyokuzaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Const IDX_SYOKUZAI_CODE             = 0
    Const IDX_SYOKUZAI_NAME             = 1
   
%>
    
<tr>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="afOnClickLink_SyokuzaiSearch('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_NAME, vIdx)) %>');">
			<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_CODE, vIdx)) %>
		</span>
        <input type="hidden" id="lngSyokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="afOnClickLink_SyokuzaiSearch('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_NAME, vIdx)) %>');">
			<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_NAME, vIdx)) %>
		</span>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_SyokuzaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SyokuzaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_SyokuaiSearch" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

