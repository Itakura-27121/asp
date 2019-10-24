<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
    aplngDisplayCount           = apRequestDataMap.GetLng("lngMeisaiDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage            = apRequestDataMap.GetLng("lngMeisaiCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngPageHoukou             = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber              = apRequestDataMap.GetLng("lngRcdNumber", 1)

    If apstrSourceId = "" Then
        apstrKigyoCodeFrom          = apRequestDataMap.GetStr("strKigyoCodeFrom")
        apstrKigyoCodeTo            = apRequestDataMap.GetStr("strKigyoCodeTo")
        aplngKigyoCodeShiteiMethod  = apRequestDataMap.GetLng("lngKigyoCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apstrKigyoName              = apRequestDataMap.GetStr("strKigyoName")
        aplngKigyoNameShiteiMethod  = apRequestDataMap.GetLng("intKigyoNameShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
        aplngSettingMethod          = apRequestDataMap.GetLng("lngSettingShiteiMethod", P_CON_SETTING_ALLSETTING)
        apblnPrecedence             = apRequestDataMap.GetBool("blnPrecedence")
    Else
        apstrKigyoCodeFrom          = apRequestDataMap.GetStr("hidKigyoCodeFrom")
        apstrKigyoCodeTo            = apRequestDataMap.GetStr("hidKigyoCodeTo")
        aplngKigyoCodeShiteiMethod  = apRequestDataMap.GetLng("hidKigyoCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apstrKigyoName              = apRequestDataMap.GetStr("hidKigyoName")
        aplngKigyoNameShiteiMethod  = apRequestDataMap.GetLng("hidKigyoNameShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
        aplngSettingMethod          = apRequestDataMap.GetLng("hidSettingMethod", P_CON_SETTING_ALLSETTING)
        apblnPrecedence             = apRequestDataMap.GetBool("hidblnPrecedence")
    End If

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
        Call asCreateHtml()
    Else
        Call asCreateHtml_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    '--------------------------------------------------------
    ' 企業仕入先マスタの存在を確認
    '--------------------------------------------------------
    If Not afGetMasterCount() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetMeisaiDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And apMeisaiDBResult.RecordCnt = 0 Then
    
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afGetMasterCount()
'************************************************************************
'*  関数名      : Function afGetMasterCount
'*  機能概要    : M_企業仕入先登録件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetMasterCount = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = " SELECT COUNT(企業CD) FROM M_企業仕入先 WITH(NOLOCK) WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetMasterCount(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        IF CLng(xDBResult.FirstData) <= 0 Then
            aplngResultCode = P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
            Set xParameterList = Nothing
            Exit Function
        END IF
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
    
    afGetMasterCount = True
    
End Function


Function afGetMeisaiDataList()
'************************************************************************
'*  関数名      : Function afGetMeisaiDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetMeisaiDataList = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 	 WK_企業.企業CD "
    xSql = xSql & " 	,M_企業.企業名称 "
    xSql = xSql & " 	,M_企業.企業略称 "
    xSql = xSql & " 	,CASE WHEN M_取引設定.企業CD IS NULL  "
    xSql = xSql & " 	   THEN '　'   "
    xSql = xSql & " 	   ELSE '済'  "
    xSql = xSql & " 	 END AS 設定 "
    xSql = xSql & " 	,ROW_NUMBER() OVER( "
    xSql = xSql & " 		 ORDER BY "
    IF apblnPrecedence = false Then
    xSql = xSql & "              WK_企業.企業CD "
    else
    xSql = xSql & "              CASE WHEN M_取引設定.企業CD IS NULL THEN 1 ELSE 0 END "
    xSql = xSql & "             ,WK_企業.企業CD "
    End If
    xSql = xSql & "      ) AS 行番号 "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "
    xSql = xSql & "         SELECT 企業CD FROM M_取引設定 WITH(NOLOCK) WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)
    xSql = xSql & "         UNION "
    xSql = xSql & "         SELECT 企業CD FROM M_企業仕入先 WITH(NOLOCK) WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)
    xSql = xSql & "     ) WK_企業 "
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "     M_企業 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     WK_企業.企業CD = M_企業.企業CD "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_取引設定 WITH(NOLOCK) "
    xSql = xSql & " ON  "
    xSql = xSql & "     WK_企業.企業CD = M_取引設定.企業CD "
    xSql = xSql & " AND M_取引設定.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)
    xSql = xSql & " WHERE  "
    xSql = xSql & "     1 = 1  "
    Select Case aplngKigyoCodeShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrKigyoCodeFrom <> "" Then
                xSql = xSql & " AND WK_企業.企業CD = ?"
                Call xParameterList.AddNumeric(apstrKigyoCodeFrom, 8, 0)    '企業CD, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrKigyoCodeFrom <> "" Then
                xSql = xSql & " AND WK_企業.企業CD >= ?"
                Call xParameterList.AddNumeric(apstrKigyoCodeFrom, 8, 0)    '企業CD, numeric(8, 0)
            End If
            If apstrKigyoCodeTo <> "" Then
                xSql = xSql & " AND WK_企業.企業CD <= ?"
                Call xParameterList.AddNumeric(apstrKigyoCodeTo, 8, 0)      '企業CD, numeric(8, 0)
            End If
    End Select
    Select Case aplngKigyoNameShiteiMethod
        Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
            If apstrKigyoName <> "" Then
                xSql = xSql & " AND ( M_企業.企業名称 LIKE ? OR M_企業.企業略称 LIKE ? OR M_企業.企業ｶﾅ名称 LIKE ? ) "
                Call xParameterList.AddVarchar("%" & apstrKigyoName & "%", 52)      '企業名称, varchar(50)
                Call xParameterList.AddVarchar("%" & apstrKigyoName & "%", 52)      
                Call xParameterList.AddVarchar("%" & apstrKigyoName & "%", 52)      
            End If
        Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
            If apstrKigyoName <> "" Then
                xSql = xSql & " AND ( M_企業.企業名称 = ? OR M_企業.企業略称 = ? OR M_企業.企業ｶﾅ名称 = ? ) "
                Call xParameterList.AddVarchar(apstrKigyoName, 50)      '企業名称, varchar(50)
                Call xParameterList.AddVarchar(apstrKigyoName, 50)      
                Call xParameterList.AddVarchar(apstrKigyoName, 50)      
            End If
        Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
            If apstrKigyoName <> "" Then
                xSql = xSql & " AND ( M_企業.企業名称 LIKE ? OR M_企業.企業略称 LIKE ? OR M_企業.企業ｶﾅ名称 LIKE ? ) "
                Call xParameterList.AddVarchar(apstrKigyoName & "%", 51)      '企業名称, varchar(50)
                Call xParameterList.AddVarchar(apstrKigyoName & "%", 51)      
                Call xParameterList.AddVarchar(apstrKigyoName & "%", 51)      
            End If
        Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
            If apstrKigyoName <> "" Then
                xSql = xSql & " AND ( M_企業.企業名称 LIKE ? OR M_企業.企業略称 LIKE ? OR M_企業.企業ｶﾅ名称 LIKE ? ) "
                Call xParameterList.AddVarchar("%" & apstrKigyoName, 51)      '企業名称, varchar(50)
                Call xParameterList.AddVarchar("%" & apstrKigyoName, 51)      
                Call xParameterList.AddVarchar("%" & apstrKigyoName, 51)      
            End If
    End Select
    Select Case aplngSettingMethod
        Case P_CON_SETTING_EXISTS
            xSql = xSql & " AND M_取引設定.企業CD IS NOT NULL "
        Case P_CON_SETTING_NONE
            xSql = xSql & " AND M_取引設定.企業CD IS NULL "
    End Select
    
    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetMeisaiDataList(kensakuLoad_meisai.asp)", aplngPageHoukou, aplngDisplayCount, aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_DEL
        aplngResultCode = P_CON_RESULT_CODE_OTHER_DEL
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
    
    afGetMeisaiDataList = True
    
End Function


Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml()
'*  機能概要    : 処理結果HTMLの出力処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div id="divResult_MeisaiSearch" style="margin-top:10px;">
<% Call asCreateHtml_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_Result()
    End If
End Sub

Sub asCreateHtml_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Result()
'*  機能概要    : 処理結果HTMLの出力処理(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (apMeisaiDBResult.RecordCnt + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblMeisaiPageButtons">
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
        <select id="lngMeisaiCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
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
        （<% cwStr(apMeisaiDBResult.RecordCnt) %>件）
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
        <select id="hidMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<div class="divMeisaiMain">
<table class="tbl_radius tbl_shadow tbl_border" id="tblMeisaiSearchResult">
<%
Call asCreateHtml_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        Call asCreateHtml_TableField(xIdx)
    Next
End If
%>
</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"     value="0" />
<input type="hidden" id="lngMeisaiRecordCnt"        value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidMeisaiCurrentPage"      value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"                value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />

<% '検索条件を保存(ワークテーブルを使わないため)' %>
<input type="hidden" id="hidRcdNumber"                       value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="hidKigyoCodeFrom"                   value="<% cwStr(apstrKigyoCodeFrom) %>" />
<input type="hidden" id="hidKigyoCodeTo"                     value="<% cwStr(apstrKigyoCodeTo) %>" />
<input type="hidden" id="hidKigyoCodeShiteiMethod"           value="<% cwStr(aplngKigyoCodeShiteiMethod) %>" />
<input type="hidden" id="hidKigyoName"                       value="<% cwStr(apstrKigyoName) %>" />
<input type="hidden" id="hidKigyoNameShiteiMethod"           value="<% cwStr(aplngKigyoNameShiteiMethod) %>" />
<input type="hidden" id="hidSettingMethod"                   value="<% cwStr(aplngSettingMethod) %>" />
<input type="hidden" id="hidblnPrecedence"                   value="<% cwStr(cfIIf(apblnPrecedence,1,0)) %>" />
<%
End Sub


Sub asCreateHtml_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableHeader()
'*  機能概要    : 処理結果HTMLの出力処理（テーブルヘッダ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="70px" nowrap>企業コード</td>
    <td class="cell_header cell_center" width="220px" nowrap>企業名称（正式名称）</td>
    <td class="cell_header cell_center" width="220px" nowrap>企業略称</td>
    <td class="cell_header cell_center" width="70px" nowrap>設定</td>
</tr>
<%
End Sub


Sub asCreateHtml_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableField()
'*  機能概要    : 処理結果HTMLの出力処理（テーブル明細）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Const IDX_KIGYO_CODE      = 0
    Const IDX_KIGYO_NAME      = 1
    Const IDX_KIGYO_RYAKUSYO  = 2
    Const IDX_SETTING_KUBUN   = 3
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <span class="linkKigyoCode forLinkText">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_CODE, vIdx)) %>
        </span>
        <input type="hidden" class="hidKigyoCode" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_CODE, vIdx)) %>" />
        <input type="hidden" class="hid_kigyo_meisai_index" value="<% cwStr(vIdx) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_RYAKUSYO, vIdx)) %>
    </td>
    <td class="cell_field cell_center" id="tdKigyoMeisaiSettingFlg_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SETTING_KUBUN, vIdx)) %>
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : 処理結果HTMLの出力処理（エラー時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        '"企業仕入先マスタが登録されていません。"
        xMessage = Replace(MSG_INF005,"{0}","企業仕入先")
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case P_CON_RESULT_CODE_OTHER_DEL
        '"ユーザによりデータが削除されています。<br>検索をやり直してください。"
        xMessage = MSG_ERR002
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
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
