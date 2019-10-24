<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : KanriKubunSelect_ajax.asp
'*  機能概要        : 管理区分セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*                  : Rev 14.11.5  No.14_003 勤怠シフト改修 xintValueType=1時の実装ミス修正 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId        'セレクトボックスのID
    Dim xintMode            'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xstrLogonUserId     'ログオンユーザID
    Dim xintTenpoKubun      '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay        '基点日
    Dim xlngSelKigyoCd      '選択企業CD(選択無し時0)
    Dim xintFlgNoSelect     '選択無し表示フラグ(0:表示しない 1:表示する)
    Dim xintValueType       '値の持ち方（0:管理区分CD、1:企業CD8桁+管理区分CD2桁、その他:エラー）
    Dim xblnDebugMode       'デバッグモードフラグ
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
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintValueType               = cfRequestToCInt("intValueType", G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示管理区分リスト取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(KanriKubunSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
    End If
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    Select Case xintValueType
    Case G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE
        xSql = xSql & " DISTINCT"
        xSql = xSql & " [M_管理区分].[管理区分CD]"
        xSql = xSql & ",[M_管理区分].[管理区分名称]"
    Case G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN
        xSql = xSql & " [M_管理区分].[企業CD]"
        xSql = xSql & ",[M_管理区分].[管理区分CD]"
        xSql = xSql & ",[M_管理区分].[管理区分名称]"
    End Select
    xSql = xSql & " FROM [M_管理区分]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",MIN(表示順) AS 表示順"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " GROUP BY "
    xSql = xSql & " 企業CD"
    xSql = xSql & ") AS WK_企業"
    xSql = xSql & " ON WK_企業.企業CD = [M_管理区分].[企業CD]"
    xSql = xSql & " ORDER BY"
    Select Case xintValueType
    Case G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE
        xSql = xSql & " [M_管理区分].[管理区分CD]"
        xSql = xSql & ",[M_管理区分].[管理区分名称]"
    Case G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN
        xSql = xSql & " WK_企業.表示順"
        xSql = xSql & ",[M_管理区分].[企業CD]"
        xSql = xSql & ",[M_管理区分].[管理区分CD]"
    End Select
    
    'SQL実行
    If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(KanriKubunSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
            xText  = "選択無し"
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            Select Case xintValueType
            Case G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            Case G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN
                xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("00" & xDataListTbl(1, xIdx), 2)
                xText  = xDataListTbl(2, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
