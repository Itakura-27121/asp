<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : HaisouRouteGroupSelect_ajax.asp
'*  機能概要        : 配送ルートグループセレクトボックス(仕入先ログイン用)の中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMstReferType        'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
    Dim xblnFlagMaintenanceOnly 'メンテナンス配送ルートグループ限定フラグ
    Dim xlngLogonShiiresakiCd   'ログオン仕入先CD
    Dim xintEigyoshoCd          'ログオン営業所CDまたは、選択営業所CD
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(営業所)が"全ての営業所"の場合"全ての配送ルートグループ"のみ)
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
    xintMstReferType            = cfRequestToCInt("intMstReferType", 0)
    xblnFlagMaintenanceOnly     = (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
    xlngLogonShiiresakiCd       = cfRequestToCLng("lngLogonShiiresakiCd", 0)
    xintEigyoshoCd              = cfRequestToCLng("intEigyoshoCd", 0)
    xintTenpoKubun              = cfRequestToCInt("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示配送ルートグループリスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And CStr(xintEigyoshoCd) = G_CON_S_ALL_EIGYOSHO Then
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(HaisouRouteGroupSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
        xSql = xSql & ",[配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称]"
        xSql = xSql & " FROM [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [仕入先CD] = ?"
        Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
        If CStr(xintEigyoshoCd) <> G_CON_S_ALL_EIGYOSHO Then
            xSql = xSql & " AND [営業所CD] = ?"
            Call xParameterList.AddNumeric(xintEigyoshoCd, 4, 0)     '営業所CD:Numeric(4, 0)
        End If
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HaisouRouteGroupSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
            xText  = "全ての配送ルートグループ"
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            xValue = xDataListTbl(0, xIdx)
            xText  = xDataListTbl(1, xIdx)
            xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
        Next
    End If
%>
