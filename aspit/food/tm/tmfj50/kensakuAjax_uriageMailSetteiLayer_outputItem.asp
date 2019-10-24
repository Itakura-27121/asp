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
'*  ファイル名  : kensakuAjax_uriageMailSetteiLayer_outputItem.asp
'*  機能概要    : 出力項目設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
Dim apDBResult_OutputItem
Dim apstrUriageSetteiItemId
       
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
    apstrUriageSetteiItemId = apRequestDataMap.GetStr("strOutputItemId")

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("売上報告メール送信設定_出力項目設定")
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
    ' 出力項目情報の取得
    '--------------------------------------------------
    If Not afGetOutputItem() Then
        Exit Sub
    End If
    
End Sub


Function afGetOutputItem()
'************************************************************************
'*  関数名      : Function afGetOutputItem
'*  機能概要    : 対象出力項目情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    'Dim xDBResult

    afGetOutputItem = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [MNT_環境設定_出力可能項目].[項目ID]"
    xSql = xSql & " ,[MNT_環境設定_出力可能項目].[表示項目名]"
    xSql = xSql & " ,[M_環境設定_売上_日報設定].[表示順]"

    xSql = xSql & " FROM [MNT_環境設定_出力可能項目] WITH(NOLOCK) "

    xSql = xSql & " INNER JOIN [M_環境設定_売上_日報設定] "
    xSql = xSql & " ON  [MNT_環境設定_出力可能項目].[項目ID] = [M_環境設定_売上_日報設定].[項目ID]"
    xSql = xSql & " AND [M_環境設定_売上_日報設定].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)

    xSql = xSql & " LEFT JOIN [M_売上報告ﾒｰﾙ設定_出力項目] "
    xSql = xSql & " ON  [MNT_環境設定_出力可能項目].[項目ID] = [M_売上報告ﾒｰﾙ設定_出力項目].[項目ID]"
    xSql = xSql & " AND [M_売上報告ﾒｰﾙ設定_出力項目].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)

    xSql = xSql & " WHERE [MNT_環境設定_出力可能項目].[ｼｽﾃﾑID] = " & SYS_PORTAL_ID_URIAGE
    xSql = xSql & " ORDER BY [M_環境設定_売上_日報設定].[表示順]"
   
    Set apDBResult_OutputItem = cfSelectArrayData(xSql, xParameterList, "afGetOutputItem(kensakuAjax_uriageMailSetteiLayer.asp)")
    Select Case apDBResult_OutputItem.Code
    Case SQL_SUCCESS
        'OK

    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apDBResult_OutputItem.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetOutputItem = True
    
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
Dim xIdx_Item
Dim xCheck

Const X_CON_IDX_ITEM_ID	    = 0		'項目ID
Const X_CON_IDX_ITEM_NAME	= 1		'表示項目名
Const X_CON_IDX_ITEM_SORT	= 2		'表示順

%>

<div id="divMain_UriageMailSetteiItemLayer" style="margin-top: 10px;width:400px;">
<div class="forMessage" style="padding-top: 5px;padding-bottom: 5px;">
    ※出力設定できる項目は<% cwStr(P_CON_OUTPUT_MAX) %>項目までです。<br />
&nbsp;&nbsp;&nbsp;それ以上の項目はメール/PDFへの出力が出来ません。
</div>
    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgUriageMailSetteiItemLayer_All" class="img_button" alt="全選択" title="全選択"
        onclick="afItemSelectCheckBox_AllCheck();" />
    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgUriageMailSetteiItemLayer_AllCancel" class="img_button" alt="全選択解除" title="全選択解除"
        onclick="afItemSelectCheckBox_AllCheckOff();" />

    <table style="padding: 0px;width:400px;">
    <tr>
        <td class="cell_header cell_center" style="width:50px">
             選択
        </td>
        <td class="cell_header cell_center" style="width:200px">
             出力項目名
        </td>
        <td class="cell_header cell_center" style="width:50px">
             表示順
        </td>
    </tr>

    <% For xIdx = 0 To apDBResult_OutputItem.RecordCnt -1 %>
    <%
        xCheck = False
        For xIdx_Item = 0 To Ubound(Split(apstrUriageSetteiItemId,","))
            If (Clng(apDBResult_OutputItem.RecordTbl(X_CON_IDX_ITEM_ID,xIdx)) = Clng(Split(apstrUriageSetteiItemId,",")(xIdx_Item))) Then
                xCheck = True
                Exit For 
            End If
        Next
     %>

    <tr>
        <td class="cell_field cell_center">
            <input type="checkbox" id="chkItemFlg_<% cwStr(xIdx)%>" name="chkItemFlg_<% cwStr(xIdx)%>" class="chkItemFlg"
                value="<% cwStr(apDBResult_OutputItem.RecordTbl(X_CON_IDX_ITEM_ID,xIdx)) %>" <% cwStr(cfIIf(xCheck, "checked", "")) %> 
                onclick ="afOnChangeItemSelectCheckBox(this);"/>
        </td>
        <td class="cell_field">
            <div id="strItemName_<% cwStr(xIdx)%>"><% cwStr(apDBResult_OutputItem.RecordTbl(X_CON_IDX_ITEM_NAME,xIdx)) %></div>
            <input type="hidden" id="lngItemId_<% cwStr(xIdx) %>" value="<% cwStr(apDBResult_OutputItem.RecordTbl(X_CON_IDX_ITEM_ID,xIdx)) %>" />
        </td>
        <td class="cell_field cell_center">
            <% cwStr(apDBResult_OutputItem.RecordTbl(X_CON_IDX_ITEM_SORT,xIdx)) %>
        </td>
    </tr>
    <% Next %>
    </table>

    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_TEMPSAVE) %>" name="imgUriageMailSetteiItemLayer_Save" id="imgUriageMailSetteiItemLayer_Save" class="img_button right" style="margin: 0px 0px 0px 0px;"
            alt="一時保存" title="一時保存" />
    </div>
</div>
<input type="hidden" id="hidUriageMailSetteiItemLayer_Result" value="<% cwStr(apintResultCode) %>" />
<input type="hidden" id="hidlngUriageSetteiItemRecordCnt" value="<% cwStr(apDBResult_OutputItem.RecordCnt) %>" />
<input type="hidden" id="strUriageSetteiItemId_After" value="<% cwStr(apstrUriageSetteiItemId) %>" />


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
<input type="hidden" id="hidUriageMailSetteiItemLayer_Result" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
