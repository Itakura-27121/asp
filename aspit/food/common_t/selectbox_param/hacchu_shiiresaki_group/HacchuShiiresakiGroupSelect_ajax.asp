<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/hacchu_shiiresaki_group/HacchuShiiresakiGroupSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuShiiresakiGroupSelect_ajax.asp
'*  機能概要        : 発注用仕入先グループセレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xlngMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xlngTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xlngSelKigyoCd          '選択企業CD(選択無し時0)
    Dim xstrSelTenpo            '選択店舗(選択無し時0)
    Dim xlngKigyoCd             '企業CD(未指定時0)
    Dim xlngTenpoCd             '店舗CD(未指定時0)
    Dim xlngFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する、2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
    Dim xlngNoSelectLabelType   '選択無し項目のラベル区分
    Dim xlngValueType           '値の持ち方（0:発注用仕入先グループCD、1:企業CD8桁+発注用仕入先グループCD4桁、その他:エラー）
    Dim xblnDebugMode           'デバッグモードフラグ
    '・その他
    Dim xRequestDataMap
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set xRequestDataMap = New RequestDataMap
    xstrSelectId                = xRequestDataMap.GetStr("strSelectId")
    xlngMode                    = xRequestDataMap.GetLng("lngMode", 0)
    xlngLogonKigyoCd            = xRequestDataMap.GetLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = xRequestDataMap.GetStr("strLogonUserId")
    xlngTenpoKubun              = xRequestDataMap.GetLng("lngTenpoKubun", 9)
    xstrKitenDay                = xRequestDataMap.GetStr("strKitenDay")
    xlngSelKigyoCd              = xRequestDataMap.GetLng("lngSelKigyoCd", 0)
    xstrSelTenpo                = xRequestDataMap.GetStr("strSelTenpo")
    xlngKigyoCd                 = xRequestDataMap.GetLng("lngKigyoCd", 0)
    xlngTenpoCd                 = xRequestDataMap.GetLng("lngTenpoCd", 0)
    xlngFlgNoSelect             = xRequestDataMap.GetLng("lngFlgNoSelect", 0)
    xlngNoSelectLabelType       = xRequestDataMap.GetLng("lngNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xlngValueType               = xRequestDataMap.GetLng("lngValueType", G_CON_HACCHU_SHIIRESAKI_GROUP_SELECT_VALUE_TYPE_CODE)
    xblnDebugMode               = (xRequestDataMap.GetStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    Set xRequestDataMap = Nothing
    
    '--------------------------------------------------------
    ' 表示発注用仕入先グループリスト取得
    '--------------------------------------------------------
    If xlngFlgNoSelect = 2 And xstrSelTenpo = "0" Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuShiiresakiGroupSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetHacchuShiiresakiGroupListQuery_Param(xlngMode, xlngLogonKigyoCd, xstrLogonUserId, xlngTenpoKubun, xstrKitenDay, _
                                                         xlngSelKigyoCd, xstrSelTenpo, xlngKigyoCd, xlngTenpoCd, _
                                                         xlngValueType, "0", "9999", "", xParameterList)
        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuShiiresakiGroupSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
    
    If xlngFlgNoSelect = 1 Then
        '先頭の選択無し<option>を作成
            xValue = "0"
            xText  = cfGetNoSelectLabelName(xlngNoSelectLabelType)
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            Select Case xlngValueType
            Case G_CON_HACCHU_SHIIRESAKI_GROUP_SELECT_VALUE_TYPE_CODE
                xValue = xDataListTbl(0, xIdx)
                xText  = cfHtmlEncode(xDataListTbl(1, xIdx))
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
