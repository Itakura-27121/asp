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
'*  モジュール名    : BushoSelect_ajax.asp
'*  機能概要        : 部署セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/bushoより) by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'*                  : Rev 18.9.20  No.18_037 レスポンス改善(s-867) by 鈴木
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
    Dim xlngSelTenpoCd          '選択店舗CD(選択無し時0)
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する)
    Dim xintValueType           '値の持ち方（0:部署CD、1:企業CD8桁+部署CD4桁、その他:エラー）
    Dim xintFlagManageBusho     'M_勤怠基本.部署管理単位
    Dim xintShiborikomiKbn      '絞り込み区分
    Dim xblnDebugMode           'デバッグモードフラグ
    '・その他
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xWhereStr
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    Dim xarrSelTenpoCd          '選択店舗(マルチセレクトの場合、店舗が複数入る)
    Dim xRow
    Dim xFCTenpoSetting
    Dim xResultCode
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCLng("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCLng("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xlngSelTenpoCd              = cfNullToDefault(cfRequestToCStr("lngSelTenpoCd"), "0")
    xintShiborikomiKbn          = cfNullToDefault(cfRequestToCStr("intShiborikomiKbn"), "")
    xintFlgNoSelect             = cfRequestToCLng("intFlgNoSelect", 0)
    xintValueType               = cfRequestToCLng("intValueType", G_CON_BUSHO_SELECT_VALUE_TYPE_CODE)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    'ジーログインの場合、店舗セレクトのValue値が選択無し以外は「企業CD：店舗CD」となっているので、分解する
    If xintMode = G_CON_FC_MODE_SEE Then
        If xlngSelTenpoCd <> "NOSELECT" AND xlngSelTenpoCd <> "NOSELECT2" Then
            If UBound(Split(xlngSelTenpoCd,":")) > 0 Then
                xlngSelKigyoCd    = Split(xlngSelTenpoCd,":")(0)
                xlngSelTenpoCd    = Split(xlngSelTenpoCd,":")(1)
            Else
                xlngSelTenpoCd    = xlngSelTenpoCd
            End If
        End If
    End If

    '店舗が選択無しだった場合(固有値"NOSELECT"または"NOSELECT2"のVALUE値)は、店舗CDを０にする
    If xlngSelTenpoCd = "NOSELECT" OR xlngSelTenpoCd = "NOSELECT2" Then
        xlngSelTenpoCd = 0
    End If

    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(BushoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
    End If
    
    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' 部署管理単位取得
    '--------------------------------------------------------
    If Right(Trim(CStr(SESSION("PROCID"))), 1) = "1" Then
        'ジーログインの場合
        'ログインジー企業の準拠
        xSql = ""
	    xSql = "SELECT"
	    xSql = xSql & " ISNULL([ＦＣ店舗設定], 0)"
	    xSql = xSql & " FROM [M_企業修正]"
	    xSql = xSql & " WHERE"
	    xSql = xSql & "  [M_企業修正].[企業CD] = ?"
	    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)						'企業CD, Numeric(8)
        'SQL実行
        xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xFCTenpoSetting, "(BushoSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Call cfCloseDatabase
            Response.End()
        End Select

        xParameterList.Clear()

        If CLng(xFCTenpoSetting) = 0 Then
            'FC準拠でない
            If xlngSelKigyoCd = 0 Then
                xintFlagManageBusho = 0
            Else
                xSql = ""
	            xSql = "SELECT"
	            xSql = xSql & " [部署管理単位]"
	            xSql = xSql & " FROM [M_勤怠基本]"
	            xSql = xSql & " WHERE [企業CD] = ?"
	            Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)						'企業CD, Numeric(8)

               'SQL実行
                xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xintFlagManageBusho, "(BushoSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case SQL_DATA_NONE
                Case Else
                    'SQL_NG
                    Set xParameterList = Nothing
                    Call cfCloseDatabase
                    Response.End()
                End Select

                xParameterList.Clear()
            End If
        Else
            'FC準拠
            xSql = ""
	        xSql = "SELECT"
	        xSql = xSql & " [部署管理単位]"
	        xSql = xSql & " FROM [M_勤怠基本]"
	        xSql = xSql & " WHERE [企業CD] = ?"
	        Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  						'企業CD, Numeric(8)

            'SQL実行
            xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xintFlagManageBusho, "(BushoSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Call cfCloseDatabase
                Response.End()
            End Select

            xParameterList.Clear()

        End If

    Else
        If (xlngSelTenpoCd <> "0") And (InStr(1, xlngSelTenpoCd, ",") = 0) Then
            '店舗ごとの設定を見るのは1店舗が選択されたときのみ
            xSql = ""
	        xSql = "SELECT"
	        xSql = xSql & " [部署管理単位]"
	        xSql = xSql & " FROM [VM_店舗別勤怠設定]"
            xSql = xSql & " INNER LOOP JOIN ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
            xSql = xSql & " ) AS [WK_店舗]"
            xSql = xSql & " ON [VM_店舗別勤怠設定].[企業CD] = [WK_店舗].[企業CD]"
            xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WK_店舗].[店舗CD]"
	        xSql = xSql & " WHERE"
            xSql = xSql & "  [WK_店舗].[店舗CD] = ?"
            Call xParameterList.AddNumeric(xlngSelTenpoCd, 4, 0)						'店舗CD, Numeric(4)

           'SQL実行
            xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xintFlagManageBusho, "(BushoSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Call cfCloseDatabase
                Response.End()
            End Select

            xParameterList.Clear()
        Else
            xintFlagManageBusho = 0
        End If
    End If

    If xintShiborikomiKbn = "0" Then
        xlngSelTenpoCd = 0
    End If

    '--------------------------------------------------------
    ' 表示部署リスト取得
    '--------------------------------------------------------
    xSql = ""
    '--部署管理単位が0(企業単位)
    If CLng(xintFlagManageBusho) = 0 Then
        xSql = xSql & "SELECT"
        Select Case xintValueType
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_CODE
            xSql = xSql & " DISTINCT"
            xSql = xSql & " [M_部署].[部署CD]"
            xSql = xSql & ",[M_部署].[部署名称]"
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO
            xSql = xSql & " [M_部署].[企業CD]"
            xSql = xSql & ",[M_部署].[部署CD]"
            xSql = xSql & ",[M_部署].[部署名称]"
        End Select
        xSql = xSql & " FROM [M_部署]"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & " SELECT"
        xSql = xSql & " 企業CD"
        xSql = xSql & ",MIN(表示順) AS [表示順]"
        xSql = xSql & " FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
        xSql = xSql & ") AS [WK_店舗]"
        xSql = xSql & " GROUP BY "
        xSql = xSql & " [企業CD]"
        xSql = xSql & ") AS WK_企業"
        xSql = xSql & " ON WK_企業.企業CD = [M_部署].[企業CD]"
        xSql = xSql & " ORDER BY"
        Select Case xintValueType
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_CODE
            xSql = xSql & " [M_部署].[部署CD]"
            xSql = xSql & ",[M_部署].[部署名称]"
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO
            xSql = xSql & " [WK_企業].[表示順]"
            xSql = xSql & ",[M_部署].[企業CD]"
            xSql = xSql & ",[M_部署].[部署CD]"
        End Select
    Else
    '--部署管理単位が1(店舗単位)
        xSql = xSql & "SELECT"
        Select Case xintValueType
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_CODE
            xSql = xSql & " [M_部署].[部署CD]"
            xSql = xSql & ",[M_部署].[部署名称]"
            xSql = xSql & ",[WK_店舗部署設定].[部署表示順]"
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO
            xSql = xSql & " [M_部署].[企業CD]"
            xSql = xSql & ",[M_部署].[部署CD]"
            xSql = xSql & ",[M_部署].[部署名称]"
            xSql = xSql & ",[WK_店舗部署設定].[部署表示順]"
        End Select

        xSql = xSql & " FROM [M_部署]"
        xSql = xSql & " INNER JOIN( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "        企業CD"
        xSql = xSql & "       ,MIN(表示順) AS [表示順]"
        If xlngSelTenpoCd <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & "     FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
        xSql = xSql & ") AS [WK_店舗]"
        xSql = xSql & "     GROUP BY "
        xSql = xSql & "        [企業CD]"
        If xlngSelTenpoCd <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & ") AS [WK_企業]"
        xSql = xSql & " ON [WK_企業].[企業CD] = [M_部署].[企業CD]"
        '店舗選択
        If xlngSelTenpoCd = "0" Then
            'M_勤怠基本を紐付け
            xSql = xSql & " LEFT JOIN [M_勤怠基本]"
            xSql = xSql & "  ON [M_勤怠基本].[企業CD] = [M_部署].[企業CD]"
        Else
            'VM_店舗別勤怠設定を紐付け
            xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定]"
            xSql = xSql & "  ON [VM_店舗別勤怠設定].[企業CD] = [M_部署].[企業CD]"
            xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WK_企業].[店舗CD]"
        End If
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & "   ("
        xSql = xSql & "     SELECT"
        xSql = xSql & "        MIN(部署表示順) AS [部署表示順]"
        xSql = xSql & "       ,[企業CD]"
        xSql = xSql & "       ,[部署CD]"
        If xlngSelTenpoCd <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & "     FROM [M_店舗部署設定]"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "        [企業CD]"
        xSql = xSql & "       ,[部署CD]"
        If xlngSelTenpoCd <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & "   ) [WK_店舗部署設定]"
        xSql = xSql & "  ON [WK_店舗部署設定].[企業CD] = [M_部署].[企業CD]"
        xSql = xSql & " AND [WK_店舗部署設定].[部署CD] = [M_部署].[部署CD]"
        If xlngSelTenpoCd <> "0" Then
            xSql = xSql & " AND [WK_店舗部署設定].[店舗CD] = [VM_店舗別勤怠設定].[店舗CD]"
        End If

        xWhereStr = ""
        'M_勤怠基本.部署管理単位が1(店舗単位)
        If xlngSelTenpoCd <> "0"  Then
            xWhereStr = xWhereStr & " CASE [VM_店舗別勤怠設定].[部署管理単位] WHEN 1 THEN"
            xWhereStr = xWhereStr & " CASE "
            xWhereStr = xWhereStr & "      WHEN [WK_店舗部署設定].[部署表示順] IS NOT NULL THEN 1"
            xWhereStr = xWhereStr & "      ELSE 0 END"
            xWhereStr = xWhereStr & " ELSE 1"
            xWhereStr = xWhereStr & " END = 1"

            If Trim(Session("wk_ComType")) = 4 Then
                If xWhereStr <> "" Then
                    xWhereStr = xWhereStr & " AND "
                End If
                xWhereStr = xWhereStr & "[WK_店舗部署設定].[店舗CD] = ?"
		        Call xParameterList.AddNumeric(xlngSelTenpoCd, 4, 0)						'店舗CD, Numeric(4)
            Else
                If xlngSelTenpoCd <> "0" Then
                    If InStr(1, xlngSelTenpoCd, ",") <> 0 Then
                        xarrSelTenpoCd = Split(xlngSelTenpoCd, ",")
                    Else
                        Redim xarrSelTenpoCd(0)
                        xarrSelTenpoCd(0) = xlngSelTenpoCd
                    End If           
                    If xWhereStr <> "" Then
                        xWhereStr = xWhereStr & " AND "
                    End If
                    xWhereStr = xWhereStr & "[WK_企業].[店舗CD] IN ("
                    For xRow = 0 To Ubound(xarrSelTenpoCd)
                        If xRow <> 0 Then
                            xWhereStr = xWhereStr & ","
                        End If
                        xWhereStr = xWhereStr & "?"
		                Call xParameterList.AddNumeric(xarrSelTenpoCd(xRow), 4, 0)						'店舗CD, Numeric(4)
                    Next
                    xWhereStr = xWhereStr & ")"
                End If
            End If
        End If
    
        If xWhereStr <> "" Then
            xSql = xSql & " WHERE " & xWhereStr
        End If       

        xSql = xSql & " ORDER BY"
        Select Case xintValueType
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_CODE
            If xlngSelTenpoCd = "0" Then
                xSql = xSql & " CASE WHEN [M_勤怠基本].[部署管理単位] = 1 THEN ISNULL([WK_店舗部署設定].[部署表示順],9999)"
            Else
                xSql = xSql & " CASE WHEN [VM_店舗別勤怠設定].[部署管理単位] = 1 THEN ISNULL([WK_店舗部署設定].[部署表示順],9999)"
            End If
            xSql = xSql & "         ELSE 0"
            xSql = xSql & "    END"
            xSql = xSql & ",[M_部署].[部署CD]"
            xSql = xSql & ",[M_部署].[部署名称]"
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO
            xSql = xSql & " [WK_企業].[表示順]"
            If xlngSelTenpoCd = "0" Then
                xSql = xSql & ",CASE WHEN [M_勤怠基本].[部署管理単位] = 1 THEN ISNULL([WK_店舗部署設定].[部署表示順],9999)"
            Else
                xSql = xSql & ",CASE WHEN [VM_店舗別勤怠設定].[部署管理単位] = 1 THEN ISNULL([WK_店舗部署設定].[部署表示順],9999)"
            End If
            xSql = xSql & "         ELSE 0"
            xSql = xSql & "    END"
            xSql = xSql & ",[M_部署].[企業CD]"
            xSql = xSql & ",[M_部署].[部署CD]"
        End Select
    End If

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(BushoSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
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
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    If xintFlgNoSelect = 1 Or xintFlgNoSelect = 2 Then
        '先頭の選択無し<option>を作成
            xValue = "0"
            If xintFlgNoSelect = 1 Then
                xText  = "選択無し"
            Else
                xText = ""
            End If
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            Select Case xintValueType
            Case G_CON_BUSHO_SELECT_VALUE_TYPE_CODE
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            Case G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO
                xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
                xText  = xDataListTbl(2, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="Option1" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
<script type="text/javascript">
<!--
    $("#" + '<% = xstrSelectId %>' + "_FlagManageBusho").val('<% = xintFlagManageBusho %>');

    //-->
</script>