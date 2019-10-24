<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : bankSelect_ajax.asp
'*  機能概要        : 銀行セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xlngFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xlngValueType           '値の持ち方（0:銀行CD、その他:エラー）
    Dim xblnDebugMode           'デバッグモードフラグ
    '・その他
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xlngFlgNoSelect             = cfRequestToCLng("lngFlgNoSelect", 0)
	xlngValueType               = cfRequestToCLng("lngValueType", "0")
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示銀行リスト取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(bankSelect_ajax.asp):" & err.Description, "Error", "gmf110")
        Response.End()
    End If
    
		Set xParameterList = New ParameterList
		xSql = "SELECT"
		xSql = xSql & " [M_銀行].[銀行CD]"
		xSql = xSql & ",[M_銀行].[銀行名]"
		xSql = xSql & " FROM [M_銀行] WITH(NOLOCK)"
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [M_銀行].[銀行CD]"
    
    'SQL実行
    If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(bankSelect_ajax.asp)", "gmf110", xblnDebugMode) = SQL_NG Then
        Set xParameterList = Nothing
        Call cfCloseDatabase
        Response.End()
    End If
    Set xParameterList = Nothing
    'DB接続解除
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    If xlngFlgNoSelect > 0 Then
        '先頭の選択無し<option>を作成
            xValue = "NOSELECT"
            xText  = "選択なし"
            xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% cwStr(xstrSelectId) %>" id="<% cwStr(xOptionId) %>" value="<% cwStr(xValue) %>"><% cwStr(xText) %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            Select Case xlngValueType
            Case "0"
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
		    %><option class="opt_<% cwStr(xstrSelectId) %>" id="<% cwStr(xOptionId) %>" value="<% cwStr(xValue) %>"><% cwStr(xText) %></option><%
        Next
    End If
%>
