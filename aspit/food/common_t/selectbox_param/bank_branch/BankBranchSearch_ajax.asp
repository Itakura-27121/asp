<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bank_branch/BankBranchSelect.asp"-->
<%
'************************************************************************
'*  ファイル名  : BankBranchSearch_ajax.asp
'*  機能概要    : 銀行支店検索レイヤーの検索処理を行う
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xlngFlgNoSelect     '選択無し表示フラグ(0:表示しない 1:表示する、2:連動の直近の親(銀行)が選択無しの場合選択無しのみ)
    Dim xlngValueType       '値の持ち方（0:銀行支店CD、その他:エラー）
    Dim xlngSelBankCd       '選択銀行CD(選択無し時0)
    Dim xlngDispMaxCnt      '1ページ最大表示件数
    Dim xstrCodeFrom        '検索条件 - 銀行支店CD From
    Dim xstrCodeTo          '検索条件 - 銀行支店CD To
    Dim xstrName            '検索条件 - 銀行支店名称
    Dim xlngPageHoukou      '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber       '検索開始レコード位置
    Dim xblnMultipleFlg     'マルチ選択フラグ
    Dim xstrSelectedVal     'セレクトボックスの選択値
    '・その他
    Dim xRequestDataMap
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Call asMain()
    
Sub asMain()
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t_Select_Param()) Then
        Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(BankBranchSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set xRequestDataMap = New RequestDataMap
    xlngFlgNoSelect             = xRequestDataMap.GetLng("lngFlgNoSelect", 0)
    xlngValueType               = xRequestDataMap.GetLng("lngValueType", G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE)
    xlngSelBankCd               = xRequestDataMap.GetLng("lngSelBankCd", 0)
    xlngDispMaxCnt              = xRequestDataMap.GetLng("lngDispMaxCnt", 10)
    xstrCodeFrom                = xRequestDataMap.GetStr("strCodeFrom")
    xstrCodeTo                  = xRequestDataMap.GetStr("strCodeTo")
    xstrName                    = xRequestDataMap.GetStr("strName")
    xlngPageHoukou              = xRequestDataMap.GetLng("lngPageHoukou", 0)
    xlngRcdNumber               = xRequestDataMap.GetLng("lngRcdNumber", 0)
    xblnMultipleFlg             = (xRequestDataMap.GetStr("blnMultipleFlg") = "true")
    xstrSelectedVal             = "," & xRequestDataMap.GetStr("strSelectedVal") & ","
    agblnDebugMode              = (xRequestDataMap.GetStr("blnDebugMode") = "true")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    agstrLogName                = "selectbox_param"
    Set xRequestDataMap = Nothing
    If xstrCodeFrom = "" Then
        xstrCodeFrom = "0"
    End If
    If xstrCodeTo = "" Then
        xstrCodeTo = "9999"
    End If
    
    '--------------------------------------------------------
    ' 表示銀行支店リスト取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(BankBranchSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
    End If
    
    Set xParameterList = New ParameterList
    xSql = cfGetBankBranchListQuery_Param(xlngSelBankCd, xlngValueType, xstrCodeFrom, xstrCodeTo, xstrName, xParameterList)
    
    'SQL実行
    Set xDBResult = cfSelectPageData(xSql, xParameterList, "(BankBranchSearch_ajax.asp)", xlngPageHoukou, xlngDispMaxCnt, xlngRcdNumber)
    Set xParameterList = Nothing
    'DB接続解除
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '明細HTMLを出力
        Call asCreateHtml()
    Case SQL_DATA_NONE
        '検索データはありませんでした。
        Call asCreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call asCreateMessageHtml(MSG_ERR002)
    Case Else
        'SQL_NG
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call asCreateMessageHtml(MSG_ERR001)
    End Select
    
End Sub

Sub asCreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><% Response.Write vMessage %></td>
</tr>
</table>
<%
End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml
'*  機能概要    : 処理結果HTMLの出力処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xIdx
    xCurrentPage = xDBResult.RecordNumber/xlngDispMaxCnt + 1
    xMaxPage = (xDBResult.RecordCnt + xlngDispMaxCnt - 1) \ xlngDispMaxCnt
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If xDBResult.EnablePrevButton Then %>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" class="img_button" onclick="csExecuteSearch_BankBranchSearch(2, <% cwStr(xDBResult.RecordNumber) %>);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If xDBResult.EnableNextButton Then %>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" class="img_button" onclick="csExecuteSearch_BankBranchSearch(1, <% cwStr(xDBResult.RecordNumber) %>);">
        <% End If %>
    </td>
</tr>
</table>

<% If xblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
    <td align="left">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL)        %>" class="img_button" onclick="cfChangeAllCheckbox_BankBranchSearch(true);">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" class="img_button" onclick="cfChangeAllCheckbox_BankBranchSearch(false);">
    </td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idPopupLayer_tblMeisai_BankBranchSearch" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="<% cwStr(cfIIf(xblnMultipleFlg, 3, 2)) %>">
        件数：<strong><% cwStr(xDBResult.RecordCnt) %></strong>件（
        <select onchange="csExecuteSearch_BankBranchSearch(1, (<% cwStr(xlngDispMaxCnt) %> * (this.value - 2)));">
            <% For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, xCurrentPage)) %>><% cwStr(xIdx) %></option>
            <% Next %>
        </select>
         / <% cwStr(xMaxPage) %>ページ）
    </td>
</tr>
<tr>
    <% If xblnMultipleFlg Then %>
    <td class="common_search_cell_header" width="5%"></td>
    <td class="common_search_cell_header" width="15%">コード</td>
    <td class="common_search_cell_header" width="*">名称</td>
    <% Else %>
    <td class="common_search_cell_header" width="20%">コード</td>
    <td class="common_search_cell_header" width="*">名称</td>
    <% End If %>
</tr>
<% For xIdx = 0 To UBound(xDBResult.RecordTbl, 2) %>
<tr>
    <% If xblnMultipleFlg Then %>
    <td class="common_search_cell_field">
        <input type="checkbox" class="chk_BankBranchSearch" value="<% cwStr(xDBResult.RecordTbl(1, xIdx)) %>"
         onclick="cfOnChangeCheckBox_BankBranchSearch(this.checked, this.value);"
         <% cwStr(cfCompareToChecked(InStr(xstrSelectedVal, "," & xDBResult.RecordTbl(1, xIdx) & ",") <> 0, True)) %> />
    </td>
    <td class="common_search_cell_field cell_right" nowrap>
        <% cwStr(xDBResult.RecordTbl(1, xIdx)) %>
    </td>
    <td class="common_search_cell_field cell_left">
        <% cwStr(xDBResult.RecordTbl(2, xIdx)) %>
    </td>
    <% Else %>
    <td class="common_search_cell_field cell_right" nowrap>
        <span class="forLinkText" onclick="cfOnClickLink_BankBranchSearch('<% cwStr(xDBResult.RecordTbl(1, xIdx)) %>');">
            <% cwStr(xDBResult.RecordTbl(1, xIdx)) %>
        </span>
    </td>
    <td class="common_search_cell_field cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_BankBranchSearch('<% cwStr(xDBResult.RecordTbl(1, xIdx)) %>');">
            <% cwStr(xDBResult.RecordTbl(2, xIdx)) %>
        </span>
    </td>
    <% End If %>
</tr>
<% Next %>
<%
End Sub
%>
