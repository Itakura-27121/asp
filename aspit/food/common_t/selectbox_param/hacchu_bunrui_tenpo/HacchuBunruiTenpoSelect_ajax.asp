<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuBunruiTenpoSelect_ajax.asp
'*  機能概要        : 店舗発注分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.18 FlagMaintenanceOnly対応追加 by 吉村
'*                  : Rev 15.2.10  SQLの共通化 by 吉村
'*                  : Rev 18.4.17  「NoSelectLabelType」オプションを追加 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xblnFlagMaintenanceOnly 'メンテナンス企業限定フラグ
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xlngSelKigyoCd          '選択企業CD(選択無し時0)
    Dim xstrSelTenpo            '選択店舗(選択無し時0)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(0:"選択無し"、23:"全ての発注分類")
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
    Dim xintValueType           '値の持ち方（0:発注分類CD、1:発注分類CD4桁+発注分類名称、2:業態CD4桁+店舗CD4桁+発注分類CD4桁、その他:エラー）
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
    xblnFlagMaintenanceOnly     = (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCInt("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xstrSelTenpo                = cfRequestToCStr("strSelTenpo")
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintNoSelectLabelType       = cfRequestToCLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xintValueType               = cfRequestToCInt("intValueType", G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示店舗発注分類リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xstrSelTenpo = "0" Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunruiTenpoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetHacchuBunruiTenpoListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, _
                                                     xblnFlagMaintenanceOnly, xintValueType, "0", "9999", "", xParameterList)
        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuBunruiTenpoSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
            xValue = "0"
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
            Case G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            Case G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            Case G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
