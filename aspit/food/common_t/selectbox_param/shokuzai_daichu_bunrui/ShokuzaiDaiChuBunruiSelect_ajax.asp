<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSelect.asp"-->

<%
'************************************************************************
'*  モジュール名    : ShokuzaiDaiChuBunruiSelect_ajax.asp
'*  機能概要        : 食材分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.12.8  新規作成 by 末永
'*                  : Rev 15.4.14  「IdTenpoSelect」オプションを追加 by 吉村
'*                  : Rev 17.2.6  「NoSelectLabelType」オプションを追加 by 森川
'************************************************************************

    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xlngSelKigyoCd          '選択企業CD(選択無し時0)
    Dim xstrSelTenpo            '選択店舗(SVR以外、及び選択無し時0)
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(大分類)が選択無しの場合選択無しのみ)
    Dim xintNoSelectLabelType	'選択なし項目のラベル区分(0:"選択無し"、19:"全ての食材大分類")
    Dim xintValueType           '値の持ち方（0:中分類CD、1:大分類CD4桁+中分類CD4桁、その他:エラー）
    Dim xblnDebugMode           'デバッグモードフラグ
    
    Dim xIdx
    Dim xSql
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xParameterList
    Dim xstrInitSelected
    Dim xOptionId
    Dim xValue
    Dim xText
    'オプション配列
    ' 列0:企業CD + 食材分類CD
    ' 列1:表示名称
    ' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
    Dim xintOptionIdx
    Dim xarrOptionTbl()
    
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
    xstrSelTenpo                = cfRequestToCStr("strSelTenpo")
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintNoSelectLabelType		= cfRequestToCLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xintValueType               = cfRequestToCInt("intValueType", G_CON_SHOKUZAI_DAI_CHU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_CHU_BUNRUI)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)    
    
    '--------------------------------------------------------
    ' 表示食材分類リスト取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(ShokuzaiChuBunruiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
    End If
        
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT M_食材分類.企業CD"
    xSql = xSql & "     , M_食材分類.食材分類CD"
    xSql = xSql & "     , M_食材分類.食材分類名称"
    xSql = xSql & "  FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " M_大分類.企業CD"
    xSql = xSql & ",M_大分類.大分類CD * 10000 AS 食材分類CD"
    xSql = xSql & ",M_大分類.大分類名称 AS 食材分類名称"
    xSql = xSql & " FROM M_大分類"
    xSql = xSql & " UNION"
    xSql = xSql & " SELECT"
    xSql = xSql & " M_中分類.企業CD"
    xSql = xSql & ",M_中分類.大分類CD * 10000 + M_中分類.中分類CD AS 食材分類CD"
    xSql = xSql & ",M_大分類.大分類名称 + '　【' + M_中分類.中分類名称 + '】' AS 食材分類名称"
    xSql = xSql & " FROM M_中分類"
    xSql = xSql & " INNER JOIN M_大分類"
    xSql = xSql & " ON M_大分類.企業CD = M_中分類.企業CD"
    xSql = xSql & " AND M_大分類.大分類CD = M_中分類.大分類CD"
    xSql = xSql & ") AS M_食材分類"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",MIN(表示順) AS 表示順"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " GROUP BY "
    xSql = xSql & " 企業CD"
    xSql = xSql & ") AS WK_企業"
    xSql = xSql & "    ON M_食材分類.企業CD = WK_企業.企業CD"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "       WK_企業.表示順"
    xSql = xSql & "     , M_食材分類.企業CD"
    xSql = xSql & "     , M_食材分類.食材分類CD"
    'SQL実行
    If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShokuzaiDaiChuBunruiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
            Select Case xintValueType
            Case G_CON_SHOKUZAI_DAI_CHU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_CHU_BUNRUI
                xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("00000000" & xDataListTbl(1, xIdx), 8)
                xText  = xDataListTbl(2, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If  
%>
