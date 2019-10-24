<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bank_branch/BankBranchSelect.asp"-->
<%
'************************************************************************
'*  ファイル名  : BankBranchSelect_ajax.asp
'*  機能概要    : 銀行支店セレクトボックスの中身を変更する
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xlngFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する、2:連動の直近の親(銀行)が選択無しの場合選択無しのみ)
    Dim xlngNoSelectLabelType   '選択無し項目のラベル区分
    Dim xlngValueType           '値の持ち方（0:銀行支店CD、その他:エラー）
    Dim xlngSelBankCd           '選択銀行CD(選択無し時0)
    '・その他
    Dim xRequestDataMap
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set xRequestDataMap = New RequestDataMap
    xstrSelectId                = xRequestDataMap.GetStr("strSelectId")
    xlngFlgNoSelect             = xRequestDataMap.GetLng("lngFlgNoSelect", 0)
    xlngNoSelectLabelType       = xRequestDataMap.GetLng("lngNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xlngValueType               = xRequestDataMap.GetLng("lngValueType", G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE)
    xlngSelBankCd               = xRequestDataMap.GetLng("lngSelBankCd", 0)
    agblnDebugMode              = (xRequestDataMap.GetStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    agstrLogName                = "selectbox_param"
    Set xRequestDataMap = Nothing
    
    '--------------------------------------------------------
    ' 表示銀行支店リスト取得
    '--------------------------------------------------------
    If xlngFlgNoSelect = 2 And xlngSelBankCd = 0 Then
        '選択無しのみ
        Set xDBResult = New DBResult
        Call xDBResult.SetValues(SQL_DATA_NONE, 0, Nothing, 0)
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(BankBranchSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetBankBranchListQuery_Param(xlngSelBankCd, xlngValueType, "0", "9999", "", xParameterList)
        
        'SQL実行
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "(BankBranchSelect_ajax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Call cfCloseDatabase
            Response.End()
        End Select
        Set xParameterList = Nothing
        'DB接続解除
        Call cfCloseDatabase
    End If
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    If xlngFlgNoSelect > 0 Then
        '先頭の選択無し<option>を作成
            xValue = "0"
            xText  = cfGetNoSelectLabelName(xlngNoSelectLabelType)
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDBResult.RecordCnt > 0 Then
        For xIdx = 0 To xDBResult.RecordCnt - 1
            Select Case xlngValueType
            Case G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE
                xValue = xDBResult.RecordTbl(1, xIdx)
                xText  = xDBResult.RecordTbl(2, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
