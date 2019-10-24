<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bank/BankSelect.asp"-->
<%
'************************************************************************
'*  ファイル名  : BankSelect_ajax.asp
'*  機能概要    : 銀行セレクトボックスの中身を変更する
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xlngFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する)
    Dim xlngNoSelectLabelType   '選択無し項目のラベル区分
    Dim xlngValueType           '値の持ち方（0:銀行CD、その他:エラー）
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
    xlngValueType               = xRequestDataMap.GetLng("lngValueType", G_CON_BANK_SELECT_VALUE_TYPE_CODE)
    agblnDebugMode              = (xRequestDataMap.GetStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    agstrLogName                = "selectbox_param"
    Set xRequestDataMap = Nothing
    
    '--------------------------------------------------------
    ' 表示銀行リスト取得
    '--------------------------------------------------------
    If True Then
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(BankSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetBankListQuery_Param(xlngValueType, "0", "9999", "", xParameterList)
        
        'SQL実行
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "(BankSelect_ajax.asp)")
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
    
    If xlngFlgNoSelect = 1 Then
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
            Case G_CON_BANK_SELECT_VALUE_TYPE_CODE
                xValue = xDBResult.RecordTbl(0, xIdx)
                xText  = xDBResult.RecordTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
