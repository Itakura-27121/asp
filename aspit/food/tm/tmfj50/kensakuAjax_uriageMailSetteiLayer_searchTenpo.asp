<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_uriageMailSetteiLayer_searchTenpo.asp
'*  機能概要    : 店舗設定(売上報告メール)レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
Dim apDBResult_Tenpo
Dim apstrUriageSetteiTenpoCd
Dim apstrUriageSetteiTenpoCd_Select

Dim aplngPageHoukou
Dim aplngDisplayCount     
Dim aplngRcdNumber
Dim aplngCurrentPage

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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    apstrUriageSetteiTenpoCd = apRequestDataMap.GetStr("strSetteiTenpoCd")
    apstrUriageSetteiTenpoCd_Select = apRequestDataMap.GetStr("strSetteiTenpoCd_Select")

    aplngPageHoukou         = apRequestDataMap.GetLng("idUriageMailTenpoLayer_lngPageHoukou", 0)
    aplngDisplayCount       = apRequestDataMap.GetLng("idUriageMailTenpoLayer_lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngRcdNumber          = apRequestDataMap.GetLng("idUriageMailTenpoLayer_lngRcdNumber", 0)
    aplngCurrentPage        = apRequestDataMap.GetLng("idUriageMailTenpoLayer_lngCurrentPage", 1)

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    If aplngPageHoukou = 0 Then
        Call csCollectOperationLog("売上報告メール送信設定_店舗設定")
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
        apintResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_Layer()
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
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    
    '--------------------------------------------------
    ' 店舗情報の取得
    '--------------------------------------------------
    If Not afGetTenpoData() Then
        Exit Sub
    End If

End Sub


Function afGetTenpoData()
'************************************************************************
'*  関数名      : Function afGetTenpoData
'*  機能概要    : 対象店舗情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xArray
    Dim xIdx

    afGetTenpoData = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [M_店舗].[店舗CD]"
    xSql = xSql & " ,[M_店舗].[店舗名称]"
    xSql = xSql & " ,ISNULL([M_売上報告ﾒｰﾙ設定_対象店舗].[店舗CD],0) "

    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK) "

    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonShiiresakiCd, apstrLogonUserId, G_CON_TENPO_KBN_TENPO, Left(cfSetDatetime(),10), 0, "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"

    xSql = xSql & " LEFT JOIN [M_売上報告ﾒｰﾙ設定_対象店舗] WITH(NOLOCK) "
    xSql = xSql & " ON [M_店舗].[企業CD]=[M_売上報告ﾒｰﾙ設定_対象店舗].[企業CD] "
    xSql = xSql & " AND [M_店舗].[店舗CD]=[M_売上報告ﾒｰﾙ設定_対象店舗].[店舗CD] "

    xSql = xSql & " WHERE [M_店舗].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)

    xSql = xSql & " AND [M_店舗].[店舗CD] BETWEEN ? AND ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("idUriageMail_TenpoSearch_txtCodeFrom", 0), 4, 0)    '店舗CD…Numeric(4, 0)
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("idUriageMail_TenpoSearch_txtCodeTo", 9999), 4, 0)   '店舗CD…Numeric(4, 0)

    If (apRequestDataMap.GetStr("idUriageMail_TenpoSearch_txtName") <> "") Then
        xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apRequestDataMap.GetStr("idUriageMail_TenpoSearch_txtName") & "%", 32)    '店舗名称…Varchar(30)
    End If

    xArray = Split(apstrUriageSetteiTenpoCd, ",")

    Select Case apRequestDataMap.GetLng("lngUriageMail_Select",P_CON_KBN_SELECT_ALL)
    Case P_CON_KBN_SELECT_ON
        '有り
        If (apstrUriageSetteiTenpoCd <> "") Then
            xSql = xSql & " AND [M_店舗].[店舗CD] IN ( "

            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 4)        '店舗CD
            Next
            xSql = xSql & "  ) "
        Else
            xSql = xSql & " AND [M_店舗].[店舗CD] = ? "
            Call xParameterList.AddNumeric(99999, 5, 0)   '店舗CD…Numeric(4, 0)
        End If
                   
    Case P_CON_KBN_SELECT_OFF
        '無し
        If (apstrUriageSetteiTenpoCd <> "") Then
            xSql = xSql & " AND [M_店舗].[店舗CD] NOT IN ( "
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 4)        '店舗CD
            Next
            xSql = xSql & "  ) "
        End If


    End Select

    xSql = xSql & " ORDER BY WK_店舗.表示順"

    Set apDBResult_Tenpo = cfSelectPageData(xSql, xParameterList, "afGetTenpoData(kensakuAjax_uriageMailSetteiLayer_searchTenpo.asp)", aplngPageHoukou, aplngDisplayCount, aplngRcdNumber)
    Select Case apDBResult_Tenpo.Code
    Case SQL_SUCCESS
        'OK

    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apDBResult_Tenpo.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetTenpoData = True
    
End Function
Sub asCreateHtml_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Layer()
'*  機能概要    : レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
Dim xIdx
Dim xIdx_Tenpo
Dim xCheck

Dim xMaxPage            '総ページ数
Dim xPage               'ページ数
Dim xVisibleBtnPrev     '前ページボタン表示スタイル
Dim xVisibleBtnNext     '次ページボタン表示スタイル

Const X_CON_IDX_TENPO_CD	= 0		'店舗CD
Const X_CON_IDX_TENPO_NAME	= 1		'店舗名称
Const X_CON_IDX_SETTEI_TENPO= 2		'選択済みフラグ

    xMaxPage = (apDBResult_Tenpo.RecordCnt + aplngDisplayCount - 1) \ aplngDisplayCount
    xPage = (apDBResult_Tenpo.RecordNumber/aplngDisplayCount) + 1
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apDBResult_Tenpo.EnablePrevButton Then
        xVisibleBtnPrev = "visible"
    End If
    If apDBResult_Tenpo.EnableNextButton Then
        xVisibleBtnNext = "visible"
    End If

%>

<div id="divMain_UriageMailSetteiTenpoLayer_Meisai" style="margin-top: 10px;width:450px;">

<div id="divCopyChoriKouteihyoAllLayer_PageButtons">
    <%'画面遷移ボタン部分'%>
    <table style="width:450px;margin-bottom:10px;"" id="tblUriageMailSetteiTenpoLayer_PageButtons">
    <tr>
        <td class="cell_center" style="width:50%">
        <% If (xVisibleBtnPrev = "visible") Then %>
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgUriageMailSetteiTenpoLayer_PagePrev"
             class="img_button" alt="前ページに戻る" title="前ページに戻る" />
        <% End If %>
        </td>
        <td class="cell_center" style="width:50%">
        <% If (xVisibleBtnNext = "visible") Then %>
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgUriageMailSetteiTenpoLayer_PageNext"
             class="img_button" alt="次ページに進む" title="次ページに進む" />
        <% End If %>
        </td>
    </tr>
    </table>
</div>

	<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE%>" class="img_button" onclick="afTenpoMultiSelectCheckBox_AllCheck();" alt="ページ内全選択" title="ページ内全選択">
	<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE%>" class="img_button" onclick="afTenpoMultiSelectCheckBox_AllCheckOff();" alt="ページ内全選択解除" title="ページ内全選択解除">
    
    <table style="padding: 0px;width:450px;" id="idUriageMailTenpoSearchArea_MeisaiTable">
    <tr>
        <td class="common_search_cell_header" style="text-align:center;" colspan="3">
            件数：<strong><% cwStr(apDBResult_Tenpo.RecordCnt) %></strong>件（
            <select id="lngUriageMailSetteiTenpoLayer_CurrentPage" class="selNum4" onfocus="this.prevValue=this.value;">
                <% For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, xPage)) %>><% cwStr(xIdx) %></option>
                <% Next %>
            </select>
             / <% cwStr(xMaxPage) %>ページ）
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" style="width:30px">
             
        </td>
        <td class="cell_header cell_center" style="width:50px">
             コード
        </td>
        <td class="cell_header cell_center" style="width:250px">
             名称
        </td>
    </tr>
    <% For xIdx = 0 To UBound(apDBResult_Tenpo.RecordTbl, 2) %>

    <%
        xCheck = False

        If (apstrUriageSetteiTenpoCd_Select <> "") And (apstrUriageSetteiTenpoCd_Select <> "null") Then
            For xIdx_Tenpo = 0 To Ubound(Split(apstrUriageSetteiTenpoCd_Select,","))
                If (Clng(apDBResult_Tenpo.RecordTbl(X_CON_IDX_TENPO_CD,xIdx)) = Clng(Split(apstrUriageSetteiTenpoCd_Select,",")(xIdx_Tenpo))) Then
                    xCheck = True
                    Exit For 
                End If
            Next
        End If

     %>

    <tr>
        <td class="common_search_cell_field cell_center">

            <input type="checkbox" id="idUriageMailSetteiTenpoLayer_chkItemFlg_<% cwStr(xIdx) %>" value="<% cwStr(apDBResult_Tenpo.RecordTbl(X_CON_IDX_TENPO_CD,xIdx)) %>" 
                name="idUriageMailSetteiTenpoLayer_chkItemFlg_<% cwStr(xIdx)%>" class="idUriageMailSetteiTenpoLayer_chkItemFlg"
             <% cwStr(cfIIf(xCheck, "checked", "")) %> 
            onclick="afOnChangeTenpoMultiSelectCheckBox(this);"    />
       </td>

        <td class="common_search_cell_field cell_right">
            <% cwStr(apDBResult_Tenpo.RecordTbl(X_CON_IDX_TENPO_CD, xIdx)) %>
        </td>
        <td class="common_search_cell_field cell_left">
            <% cwStr(apDBResult_Tenpo.RecordTbl(X_CON_IDX_TENPO_NAME, xIdx)) %>
        </td>

    </tr>
    <% Next %>

    </table>

    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_TEMPSAVE) %>" name="imgUriageMailSetteiTenpoLayer_Save" id="imgUriageMailSetteiTenpoLayer_Save" class="img_button right" style="margin: 0px 0px 0px 0px;"
            alt="一時保存" title="一時保存" />
    </div>
</div>
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_Result" value="<% cwStr(apintResultCode) %>" />
<input type="hidden" id="hidlngUriageSetteiTenpoRecordCnt" value="<% cwStr(apDBResult_Tenpo.RecordCnt) %>" />

<input type="hidden" id="hidUriageMailSetteiTenpoLayer_MeisaiResult"        value="<% cwStr(apintResultCode) %>" />
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_lngDisplayCount"     value="<% cwStr(aplngDisplayCount) %>" />
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_lngRcdNumber"        value="<% cwStr(apDBResult_Tenpo.RecordNumber) %>" />
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_MaxPage"             value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_strTenpoCodeFrom"    value="<% cwStr(apRequestDataMap.GetStr("idUriageMail_TenpoSearch_txtCodeFrom")) %>" />
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_strTenpoCodeTo"      value="<% cwStr(apRequestDataMap.GetStr("idUriageMail_TenpoSearch_txtCodeTo")) %>" />
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_strTenpoName"        value="<% cwStr(apRequestDataMap.GetStr("idUriageMail_TenpoSearch_txtName")) %>" />
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_lngSelect"           value="<% cwStr(apRequestDataMap.GetStr("lngUriageMail_Select")) %>" />

<%
End Sub
Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidUriageMailSetteiTenpoLayer_Result" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
