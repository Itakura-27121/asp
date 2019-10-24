<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/tenpo_tmfk10/Tenpo_tmfk10_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : Tenpo_tmfk10_Select_ajax.asp
'*  機能概要        : 店舗セレクトボックスの中身を変更する
'*  備考            : selectbox/tenpoより流用
'*  更新履歴        : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId                'セレクトボックスのID
    Dim xintMode                    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd            'ログオン企業CD
    Dim xstrLogonUserId             'ログオンユーザID
    Dim xintTenpoKubun              '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay                '基点日
    Dim xlngSelKigyoCd              '選択企業CD(選択無し時0)
    Dim xstrSelGyotai               '選択業態(選択無し時0)
    Dim xintFlgNoSelect             '選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
    Dim xintNoSelectLabelType	    '選択無し項目のラベル区分
    Dim xintSearchType              '0：全店検索、1：新規登録可店舗のみ検索、2：登録済み店舗のみ検索
    Dim xintValueType               '値の持ち方（0:店舗INDEX、その他:エラー）
    Dim xblnDebugMode               'デバッグモードフラグ
    '・その他
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    Dim xFlg
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCInt("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCInt("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xstrSelGyotai               = cfRequestToCStr("strSelGyotai")
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xintSearchType              = cfRequestToCInt("intSearchType", 0)
    xintValueType               = cfRequestToCInt("intValueType", G_CON_TENPO_SELECT_VALUE_TYPE_INDEX)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示店舗リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xlngSelKigyoCd = 0 Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(Tenpo_tmfk10_Select_ajax.asp):" & err.Description, "Error", "selectbox_special")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetTenpo_tmfk10_ListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, _
                                         xlngSelKigyoCd, xstrSelGyotai, _
                                         xintValueType, "0", "9999", "", xintSearchType, xParameterList)
        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(Tenpo_tmfk10_Select_ajax.asp)", "selectbox_special", xblnDebugMode) = SQL_NG Then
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
    
    If xintFlgNoSelect > 0 Then
        '先頭の選択無し<option>を作成
            xValue = "-1"
            xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            xValue = xDataListTbl(2, xIdx)
            xText  = xDataListTbl(1, xIdx)
            Select Case xintValueType
            Case G_CON_TENPO_SELECT_VALUE_TYPE_INDEX
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
