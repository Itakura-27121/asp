<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/shiiresaki_haisou_pattern_thf040/ShiiresakiHaisouPattern_thf040_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiHaisouPattern_thf040_Select_ajax.asp
'*  機能概要        : 仕入先配送パターンセレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xstrShiiresaki          '選択仕入先(選択無し時"0")
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する)
    Dim xintSpecialValueType    '特殊値オプション(0:使用しない 1:最先頭項目に値=-999の"選択無し"を追加)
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
    xstrShiiresaki              = cfRequestToCStr("strShiiresaki")
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintSpecialValueType        = cfRequestToCInt("intSpecialValueType", 0)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示仕入先配送パターンリスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xstrShiiresaki = "0" Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHaisouPattern_thf040_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetShiiresakiHaisouPattern_thf040_ListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, _
                                                                   xstrShiiresaki, "0", "9999", "", xParameterList)
        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShiiresakiHaisouPattern_thf040_Select_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
            Set xParameterList = Nothing
            Call cfCloseDatabase
            Response.End()
        End If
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
    
    If xintSpecialValueType = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT Then
        '最先頭の-999選択無し<option>を作成
            xValue = "-999"
            xText  = "選択無し"
            xOptionId = "idOption_" & xstrSelectId & "_999NOSELECT"
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            xValue = xDataListTbl(0, xIdx)
            xText  = xDataListTbl(1, xIdx)
            xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
