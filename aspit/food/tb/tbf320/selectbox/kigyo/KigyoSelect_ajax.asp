<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../kigyo/KigyoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : KigyoSelect_ajax.asp
'*  機能概要        : 企業セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xintFlgNoSelect         '『全て』表示フラグ(0:表示しない 1:表示する)
    Dim xintValueType           '値の持ち方（0:企業CD、その他:エラー）
    Dim xintDataFilterKubun     'データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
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
    xintMode                    = cfRequestToCInt("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCInt("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintValueType               = cfRequestToCInt("intValueType", G_CON_KIGYO_SELECT_VALUE_TYPE_CODE)
    xintDataFilterKubun         = cfRequestToCInt("intDataFilterKubun", G_CON_KIGYO_DATA_FILTER_NONE)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示企業リスト取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(KigyoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
    End If
    
    Set xParameterList = New ParameterList
    xSql = afGetKigyoListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, _
                                     xintValueType, xParameterList)
    
    'SQL実行
    If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(KigyoSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
    
    If xintFlgNoSelect = 1 Then
        '先頭の選択無し<option>を作成
            xValue = "0"
            xText  = "全て"
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    '直営店のみ<option>を作成
    xValue = xlngLogonKigyoCd
    xText  = "直営店のみ"
    xOptionId = "idOption_" & xstrSelectId & "_" & xValue
    %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            Select Case xintValueType
            Case G_CON_KIGYO_SELECT_VALUE_TYPE_CODE
                xValue = xDataListTbl(2, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
