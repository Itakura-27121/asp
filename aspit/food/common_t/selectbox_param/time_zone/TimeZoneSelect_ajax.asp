<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/time_zone/TimeZoneSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : TimeZoneSelect_ajax.asp
'*  機能概要        : 時間帯セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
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
    Dim xlngSelGyotaiCd         '選択業態(選択無し時"0")
    Dim xblnExistsGyotai        '業態セレクト有無
    Dim xlngFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する、2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
    Dim xlngNoSelectLabelType   '選択無し項目のラベル区分
    Dim xlngValueType           '値の持ち方（0:時間帯出力順、1:企業CD8桁+時間帯出力順2桁、その他:エラー）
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
    xlngSelGyotaiCd             = xRequestDataMap.GetLng("lngSelGyotaiCd", 0)
    xblnExistsGyotai            = xRequestDataMap.GetBool("blnExistsGyotai")
    xlngFlgNoSelect             = xRequestDataMap.GetLng("lngFlgNoSelect", 0)
    xlngNoSelectLabelType       = xRequestDataMap.GetLng("lngNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xlngValueType               = xRequestDataMap.GetLng("lngValueType", G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE)
    xblnDebugMode               = xRequestDataMap.GetBool("blnDebugMode")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    Set xRequestDataMap = Nothing
    
    '--------------------------------------------------------
    ' 表示時間帯リスト取得
    '--------------------------------------------------------
    If xlngFlgNoSelect = 2 And ((xblnExistsGyotai And xlngSelGyotaiCd = 0) Or (Not xblnExistsGyotai And xlngSelKigyoCd = 0)) Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(TimeZoneSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetTimeZoneListQuery_Param(xlngMode, xlngLogonKigyoCd, xstrLogonUserId, xlngTenpoKubun, xstrKitenDay, _
                                            xlngSelKigyoCd, xlngSelGyotaiCd, xlngValueType, "0", "99", "", xParameterList)
        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(TimeZoneSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
    
    If xlngFlgNoSelect > 0 Then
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
            Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_KIGYO_TIME_ZONE
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
