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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/tenpo_tur050/Tenpo_tur050_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : Tenpo_tur050_Select_ajax.asp
'*  機能概要        : 店舗セレクトボックス(仕入先ログイン用)の中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 16.8.31  No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*                  : Rev 16.12.7  絞込みボタンをなくすなど、全面修正 by 吉村
'*                  : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMstReferType        'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
    Dim xblnFlagMaintenanceOnly 'メンテナンス企業限定フラグ
    Dim xlngLogonShiiresakiCd   'ログオン仕入先CD
    Dim xintLogonEigyoshoCd     'ログオン営業所CD
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xlngEigyoshoCd          '選択営業所CD(『全ての営業所』時：0、営業所設定なし：-1)
    Dim xstrKigyoCd             '選択企業CD(『全ての企業』時0) ※複数企業にも対応しているが、JavaScript側で封印
    Dim xintNoSelectLabelType   '選択なし項目のラベル区分(7:"全ての店舗"固定)
    Dim xblnDebugMode           'デバッグモードフラグ
    Dim xblnInitFlag            '初期化フラグ
    Dim xstrSetValue            '指定値
    Dim xintIsChoai             '帳合先フラグ（帳合先モジュールの場合1）
    '・その他
    Dim xRequestDataMap
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xResultCd
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xSelected
    Dim xIdx
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set xRequestDataMap = New RequestDataMap
    xstrSelectId                = xRequestDataMap.GetStr("strSelectId")
    xintMstReferType            = xRequestDataMap.GetLng("intMstReferType", 0)
    xblnFlagMaintenanceOnly     = (xRequestDataMap.GetLng("intFlagMaintenanceOnly", 0) = 1)
    xlngLogonShiiresakiCd       = xRequestDataMap.GetLng("lngLogonShiiresakiCd", 0)
    xintLogonEigyoshoCd         = xRequestDataMap.GetLng("intLogonEigyoshoCd", 0)
    xintTenpoKubun              = xRequestDataMap.GetLng("intTenpoKubun", 9)
    xstrKitenDay                = xRequestDataMap.GetStr("strKitenDay")
    xlngEigyoshoCd              = xRequestDataMap.GetLng("lngEigyoshoCd", 0)
    xstrKigyoCd                 = xRequestDataMap.GetStr("strKigyoCd")
    xintNoSelectLabelType       = G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO
    xblnDebugMode               = (xRequestDataMap.GetStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    xblnInitFlag                = (xRequestDataMap.GetStr("blnInitFlag") = "true")
    xstrSetValue                = cfNullToDefault(xRequestDataMap.GetStr("strSetValue"), "0")
    xintIsChoai                 = xRequestDataMap.GetLng("intIsChoai", 0)
    Set xRequestDataMap = Nothing
    
    
    '--------------------------------------------------------
    ' 表示店舗リスト取得
    '--------------------------------------------------------
    xDataListCnt = 0
    xSelected = " selected"
    If InStr("," & xstrKigyoCd & ",", ",0,") > 0 Then
        '『全ての企業』が選択されている場合、「全ての店舗」だけを表示する。
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(Tenpo_tur050_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        If xintIsChoai = 1 Then
            Call csCreateSql_Tenpo_tur050_choai(xSql, xParameterList, xlngLogonShiiresakiCd, xstrKigyoCd, "", "", "")
        Else
            Call csCreateSql_Tenpo_tur050(xSql, xParameterList, xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, _
                                          xlngEigyoshoCd, xstrKigyoCd, "", "", "")
        End If
        
        'SQL実行
        xResultCd = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(Tenpo_tur050_Select_ajax.asp)", "selectbox_param", xblnDebugMode)
        Select Case xResultCd
        Case SQL_SUCCESS
            If xDataListCnt > 0 And xstrSetValue > "" And xstrSetValue <> "0" Then
                For xIdx = 0 To UBound(xDataListTbl, 2)
                    If InStr("," & xstrSetValue & ",", "," & xDataListTbl(0, xIdx) & ",") > 0 Then
                        xSelected = ""
                        xDataListTbl(2, xIdx) = " selected"
                    End If
                Next
            End If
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
    
    '先頭の選択無し<option>を作成
    xValue = "0"
    xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
    xOptionId = "idOption0_" & xstrSelectId
    %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"<% = xSelected %>><% = xText %></option><%
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            xValue = xDataListTbl(0, xIdx)
            xText  = xDataListTbl(1, xIdx)
            xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            xSelected = xDataListTbl(2, xIdx)
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"<% = xSelected %>><% = cfHtmlEncode(xText) %></option><%
        Next
    End If
%>
