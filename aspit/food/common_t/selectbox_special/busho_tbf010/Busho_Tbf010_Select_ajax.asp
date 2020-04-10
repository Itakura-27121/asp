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
'*  モジュール名    : Busho_Tbf010_Select_ajax.asp
'*  機能概要        : 部署セレクトボックスの中身を変更する
'*  備考            : 応援先の部署に使用(店舗ログオンでも、自企業CDを加味しない)
'*  　　            : ※※※※※※※※※※※※※※※※※※※※
'*  　　            : ※検索条件の部署などには使用しないこと※
'*  　　            : ※※※※※※※※※※※※※※※※※※※※
'*  　　            : 「~food\common_t\selectbox_param\busho\BushoSelect_ajax.asp」をコピーして作成
'*  　　            : 修正は関数名を変更したのみ
'*  更新履歴        : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xSelKigyoCd             '選択企業CD(選択無し時0)
    Dim xstrSelTenpo            '選択店舗(選択無し時0)
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する)
    Dim xintValueType           '値の持ち方（0:部署CD、1:企業CD8桁+部署CD4桁、その他:エラー）
    Dim xFlagManageBusho        'M_勤怠基本.部署管理単位
    Dim xstrShiborikomiKbn      '絞り込み区分(0:全表示、1:絞込み、"":絞込み無し)
    Dim xblnDebugMode           'デバッグモードフラグ
    Dim xResultCode             '関数戻り値
    Dim xarrTenpoKigyoCd()      '選択された店舗の企業CD
    Dim xTenpoKigyoCnt          '選択された店舗の企業CD件数
    '・その他
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    Dim xarrSelTenpo          '選択店舗(マルチセレクトの場合、店舗が複数入る)
    Dim xRow
    Dim xFCTenpoSetting       'FC準拠判定
    Dim xIsMultiTenpo         '店舗セレクトがマルチか
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCLng("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCLng("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xSelKigyoCd                 = cfRequestToCLng("lngSelKigyoCd", 0)
    xstrSelTenpo                = cfNullToDefault(cfRequestToCStr("strSelTenpo"), "0")
    xstrShiborikomiKbn          = cfNullToDefault(cfRequestToCStr("strShiborikomiKbn"), "")
    xintFlgNoSelect             = cfRequestToCLng("intFlgNoSelect", 0)
    xintValueType               = cfRequestToCLng("intValueType", G_CON_BUSHO_SELECT_VALUE_TYPE_CODE)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    xIsMultiTenpo               = cfRequestToCStr("blnIsMultiTenpo")

    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(Busho_Tbf010_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
    End If
    
    Set xParameterList = New ParameterList

    '店舗起動の場合    
    If Trim(Session("wk_ComType")) = CON_TENPO Then
        If xstrSelTenpo = "0" Then
            xSql = ""
	        xSql = "SELECT"
	        xSql = xSql & " [WK_店舗].[表示順]"
	        xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"
            xSql = xSql & " INNER JOIN ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xSelKigyoCd, "0", xParameterList)
            xSql = xSql & " ) AS [WK_店舗]"
            xSql = xSql & " ON [M_店舗].[企業CD] = [WK_店舗].[企業CD]"
            xSql = xSql & " AND [M_店舗].[店舗CD] = [WK_店舗].[店舗CD]"
	        xSql = xSql & " WHERE"
	        xSql = xSql & "  [WK_店舗].[店舗CD] = ?"
	        Call xParameterList.AddNumeric(cfTryCLng(Trim(Session("wk_BrcCD")), 0), 4, 0)						'店舗CD, Numeric(4)

            xResultCode = cfGetSearchData_Param(xSql, xParameterList, xstrSelTenpo, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode) 
            Select Case xResultCode
            Case SQL_SUCCESS
                xstrSelTenpo = CStr(xstrSelTenpo)
            Case SQL_DATA_NONE
                xstrSelTenpo = 0
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Call cfCloseDatabase
                Response.End()
            End Select
            xParameterList.Clear()
        End If
        xstrShiborikomiKbn = "1"
    End If

    '--------------------------------------------------------
    ' 部署管理単位取得
    '--------------------------------------------------------
    If xintMode = 1 Then
        'ジーログインの場合
        'ログインジー企業の準拠
        xSql = ""
	    xSql = "SELECT"
	    xSql = xSql & " ISNULL([ＦＣ店舗設定], 0)"
	    xSql = xSql & " FROM [M_企業修正] WITH (NOLOCK)"
	    xSql = xSql & " WHERE"
	    xSql = xSql & "  [M_企業修正].[企業CD] = ?"
	    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)						'企業CD, Numeric(8)

        xResultCode = cfGetSearchData_Param(xSql, xParameterList, xFCTenpoSetting, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode) 
        Select Case xResultCode
        Case SQL_SUCCESS
            xFCTenpoSetting = CLng(xFCTenpoSetting)
        Case SQL_DATA_NONE
            xFCTenpoSetting = 0
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Call cfCloseDatabase
            Response.End()
        End Select
        xParameterList.Clear()

        If xFCTenpoSetting = 0 Then
            'FC準拠でない
            If xSelKigyoCd = 0 Then
                '1店舗が選択されている場合、店舗から企業CDを取得
                If ((xstrSelTenpo <> "0") And (InStr(1, xstrSelTenpo, ",") = 0)) Then
                    xSql = ""
	                xSql = "SELECT"
	                xSql = xSql & " [表示企業CD]"
	                xSql = xSql & " FROM [MT_店舗選択表示_See] WITH (NOLOCK)"
	                xSql = xSql & " WHERE [ﾛｸﾞｵﾝ企業CD] = ?"
	                Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)						'企業CD, Numeric(8)
	                xSql = xSql & "   AND [表示順] = ?"
	                Call xParameterList.AddNumeric(xstrSelTenpo, 3, 0)						    '店舗Index, Numeric(3)

                   'SQL実行
                    xResultCode = cfGetSearchData_Param(xSql, xParameterList, xSelKigyoCd, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                    Case SQL_DATA_NONE
                        xSelKigyoCd = 0
                    Case Else
                        'SQL_NG
                        Set xParameterList = Nothing
                        Call cfCloseDatabase
                        Response.End()
                    End Select
                    xParameterList.Clear()

                Else
                    xFlagManageBusho = 0
                End If
            End If

            If CLng(xSelKigyoCd) <> 0 Then
                xSql = ""
	            xSql = "SELECT"
	            xSql = xSql & " [部署管理単位]"
	            xSql = xSql & " FROM [M_勤怠基本] WITH (NOLOCK)"
	            xSql = xSql & " WHERE [企業CD] = ?"
	            Call xParameterList.AddNumeric(xSelKigyoCd, 8, 0)						'企業CD, Numeric(8)

               'SQL実行
                xResultCode = cfGetSearchData_Param(xSql, xParameterList, xFlagManageBusho, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case SQL_DATA_NONE
                    xFlagManageBusho = 0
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
	        xSql = xSql & " FROM [M_勤怠基本] WITH (NOLOCK)"
	        xSql = xSql & " WHERE [企業CD] = ?"
	        Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  						'企業CD, Numeric(8)

            'SQL実行
            xResultCode = cfGetSearchData_Param(xSql, xParameterList, xFlagManageBusho, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                xFlagManageBusho = 0
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Call cfCloseDatabase
                Response.End()
            End Select
            xParameterList.Clear()

        End If

    Else

        If xstrSelTenpo <> "0" Then
            If InStr(1, xstrSelTenpo, ",") <> 0 Then
                xarrSelTenpo = Split(xstrSelTenpo, ",")
            Else
                Redim xarrSelTenpo(0)
                xarrSelTenpo(0) = xstrSelTenpo
            End If   
        End If 

        If (xstrSelTenpo = "0") or (left(xstrSelTenpo,2) = "0,") Then
        '選択なしor選択なしを含む場合は、企業単位とする
            xFlagManageBusho = 0
        Else

            xSql = ""
	        xSql = "SELECT"
	        xSql = xSql & " Top 1 [部署管理単位]"
	        xSql = xSql & " FROM [VM_店舗別勤怠設定] WITH (NOLOCK)"
            xSql = xSql & " INNER LOOP JOIN ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xSelKigyoCd, "0", xParameterList)
            xSql = xSql & " ) AS [WK_店舗]"
            xSql = xSql & " ON [VM_店舗別勤怠設定].[企業CD] = [WK_店舗].[企業CD]"
            xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WK_店舗].[店舗CD]"
	        xSql = xSql & " WHERE"
            xSql = xSql & "[WK_店舗].[表示順] IN (?"
	        Call xParameterList.AddNumeric(xarrSelTenpo(0), 4, 0)						'店舗(表示順), Numeric(4)
            For xRow = 1 To Ubound(xarrSelTenpo)
                xSql = xSql & ",?"
		        Call xParameterList.AddNumeric(xarrSelTenpo(xRow), 4, 0)					'店舗(表示順), Numeric(4)
            Next
            xSql = xSql & ")"

	        xSql = xSql & " ORDER BY [部署管理単位] DESC"


           'SQL実行
            xResultCode = cfGetSearchData_Param(xSql, xParameterList, xFlagManageBusho, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS

            Case SQL_DATA_NONE
                xFlagManageBusho = 0
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Call cfCloseDatabase
                Response.End()
            End Select
            xParameterList.Clear()

        End If
    End If

    If xstrSelTenpo <> "0" Then
        '選択店舗の企業を取得
        xSql = ""
	    xSql = "SELECT"
	    xSql = xSql & " [M_店舗].[企業CD]"
	    xSql = xSql & "  FROM [M_店舗] WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xSelKigyoCd, "0", xParameterList)
        xSql = xSql & " ) AS [WK_店舗]"
        xSql = xSql & " ON [M_店舗].[企業CD]  = [WK_店舗].[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = [WK_店舗].[店舗CD]"
	    xSql = xSql & " WHERE"
        If xstrSelTenpo <> "0" Then
            If InStr(1, xstrSelTenpo, ",") <> 0 Then
                xarrSelTenpo = Split(xstrSelTenpo, ",")
            Else
                Redim xarrSelTenpo(0)
                xarrSelTenpo(0) = xstrSelTenpo
            End If           
            xSql = xSql & "[WK_店舗].[表示順] IN (?"
		    Call xParameterList.AddNumeric(xarrSelTenpo(0), 4, 0)						    '店舗(表示順), Numeric(4)
            For xRow = 1 To Ubound(xarrSelTenpo)
                xSql = xSql & ",?"
		        Call xParameterList.AddNumeric(xarrSelTenpo(xRow), 4, 0)					'店舗(表示順), Numeric(4)
            Next
            xSql = xSql & ")"
        End If

        'SQL実行
        xResultCode = cfMkArraySearchData_Param(xSql, xParameterList, xTenpoKigyoCnt, xarrTenpoKigyoCd, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            Redim xarrTenpoKigyoCd(0)
            xTenpoKigyoCnt = 0
            xarrTenpoKigyoCd(0) = 0
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Call cfCloseDatabase
            Response.End()
        End Select
        xParameterList.Clear()
    Else
        Redim xarrTenpoKigyoCd(0)
        xTenpoKigyoCnt = 0
        xarrTenpoKigyoCd(0) = 0
    End If

    '--------------------------------------------------------
    ' 表示部署リスト取得
    '--------------------------------------------------------
    xSql = ""
    '--部署管理単位が0(企業単位)
    If CLng(xFlagManageBusho) = 0 Then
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
        xSql = xSql & " FROM [M_部署] WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " 企業CD"
        xSql = xSql & ",MIN(表示順) AS [表示順]"
        xSql = xSql & " FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xSelKigyoCd, "0", xParameterList)
        xSql = xSql & ") AS [WK_店舗]"
        xSql = xSql & " GROUP BY "
        xSql = xSql & " [企業CD]"
        xSql = xSql & ") AS WK_企業"
        xSql = xSql & " ON WK_企業.企業CD = [M_部署].[企業CD]"

        '選択された店舗の企業CDが条件となる
        If xTenpoKigyoCnt > 0 Then
            xSql = xSql & " WHERE "
            xSql = xSql & "[M_部署].[企業CD] IN (?"
		    Call xParameterList.AddNumeric(xarrTenpoKigyoCd(0, 0), 8, 0)						    '企業CD, Numeric(8)
            For xRow = 1 To Ubound(xarrTenpoKigyoCd, 2)
                xSql = xSql & ",?"
		        Call xParameterList.AddNumeric(xarrTenpoKigyoCd(0, xRow), 8, 0)					    '企業CD, Numeric(8)
            Next
            xSql = xSql & ")"
        End If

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
  '          xSql = xSql & ",[WK_店舗部署設定].[部署表示順]"
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO
            xSql = xSql & " [M_部署].[企業CD]"
            xSql = xSql & ",[M_部署].[部署CD]"
            xSql = xSql & ",[M_部署].[部署名称]"
   '         xSql = xSql & ",[WK_店舗部署設定].[部署表示順]"
        End Select

        xSql = xSql & " FROM [M_部署] WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "    (SELECT"
        xSql = xSql & "        企業CD"
        xSql = xSql & "       ,MIN(表示順) AS [表示順]"
        If xstrSelTenpo <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & "     FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xSelKigyoCd, "0", xParameterList)
        xSql = xSql & ") AS [WK_店舗]"
        xSql = xSql & "     GROUP BY "
        xSql = xSql & "        [企業CD]"
        If xstrSelTenpo <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & ") AS [WK_企業]"
        xSql = xSql & " ON [WK_企業].[企業CD] = [M_部署].[企業CD]"
        '店舗選択
        If xstrSelTenpo = "0" Then
            'M_勤怠基本を紐付け
            xSql = xSql & " LEFT JOIN [M_勤怠基本] WITH (NOLOCK)"
            xSql = xSql & "  ON [M_勤怠基本].[企業CD] = [M_部署].[企業CD]"
        Else
            'VM_店舗別勤怠設定を紐付け
            xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] WITH (NOLOCK)"
            xSql = xSql & "  ON [VM_店舗別勤怠設定].[企業CD] = [M_部署].[企業CD]"
            xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WK_企業].[店舗CD]"
        End If
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & "   ("
        xSql = xSql & "     SELECT"
        xSql = xSql & "        MIN(部署表示順) AS [部署表示順]"
        xSql = xSql & "       ,[企業CD]"
        xSql = xSql & "       ,[部署CD]"
        If xstrSelTenpo <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & "     FROM [M_店舗部署設定] WITH (NOLOCK)"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "        [企業CD]"
        xSql = xSql & "       ,[部署CD]"
        If xstrSelTenpo <> "0" Then
            xSql = xSql & "   ,[店舗CD]"
        End If
        xSql = xSql & "   ) [WK_店舗部署設定]"
        xSql = xSql & "  ON [WK_店舗部署設定].[企業CD] = [M_部署].[企業CD]"
        xSql = xSql & " AND [WK_店舗部署設定].[部署CD] = [M_部署].[部署CD]"
        If xstrSelTenpo <> "0" Then
            xSql = xSql & " AND [WK_店舗部署設定].[店舗CD] = [VM_店舗別勤怠設定].[店舗CD]"
        End If

        '店舗が選択されている場合(店舗起動の場合含む)
        If xstrSelTenpo <> "0"  Then
            xSql = xSql & " WHERE "

            If InStr(1, xstrSelTenpo, ",") <> 0 Then
                xarrSelTenpo = Split(xstrSelTenpo, ",")
            Else
                Redim xarrSelTenpo(0)
                xarrSelTenpo(0) = xstrSelTenpo
            End If           
            xSql = xSql & "[WK_企業].[表示順] IN (?"
		    Call xParameterList.AddNumeric(xarrSelTenpo(0), 4, 0)						    '店舗(表示順), Numeric(4)
            For xRow = 1 To Ubound(xarrSelTenpo)
                xSql = xSql & ",?"
		        Call xParameterList.AddNumeric(xarrSelTenpo(xRow), 4, 0)					'店舗(表示順), Numeric(4)
            Next
            xSql = xSql & ")"

            '絞込みボタン押下時
            If xstrShiborikomiKbn = "1" Or Not xIsMultiTenpo Then
                xSql = xSql & " AND "
                xSql = xSql & " (   (ISNULL([VM_店舗別勤怠設定].[部署管理単位],0) = 1 AND [WK_店舗部署設定].[部署表示順] IS NOT NULL)"
                xSql = xSql & "  OR (ISNULL([VM_店舗別勤怠設定].[部署管理単位],0) = 0 )) "
            End If

        Else
            '絞り込みボタンを押す前は、選択された店舗企業の部署を全表示
            If xstrShiborikomiKbn = "0" Then
                If xTenpoKigyoCnt > 0 Then
                    xSql = xSql & " WHERE "
                    xSql = xSql & "[M_部署].[企業CD] IN (?"
		            Call xParameterList.AddNumeric(xarrTenpoKigyoCd(0, 0), 8, 0)						    '企業CD, Numeric(8)
                    For xRow = 1 To Ubound(xarrTenpoKigyoCd, 2)
                        xSql = xSql & ",?"
		                Call xParameterList.AddNumeric(xarrTenpoKigyoCd(0, xRow), 8, 0)					    '企業CD, Numeric(8)
                    Next
                    xSql = xSql & ")"
                End If
            End If
        End If
    
        If InStr(1, xstrSelTenpo, ",") <> 0 Then
            xSql = xSql & " GROUP BY"
            xSql = xSql & "     [M_部署].[部署CD],"
            xSql = xSql & "     [M_部署].[部署名称],"
            xSql = xSql & "     [M_部署].[企業CD]"
        End If

        xSql = xSql & " ORDER BY"
        Select Case xintValueType
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_CODE
            '選択なしor複数選択時
            If xstrSelTenpo = "0" or InStr(1, xstrSelTenpo, ",") <> 0 Then
                xSql = xSql & " [M_部署].[部署CD]"
                xSql = xSql & ",[M_部署].[部署名称]"
            Else
                xSql = xSql & " CASE WHEN [VM_店舗別勤怠設定].[部署管理単位] = 1 THEN ISNULL(CONVERT(numeric,[WK_店舗部署設定].[部署表示順]),99999)"
                xSql = xSql & "      ELSE 0"
                xSql = xSql & " END"
                xSql = xSql & ",[M_部署].[部署CD]"
                xSql = xSql & ",[M_部署].[部署名称]"
            End If
        Case G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO
            If InStr(1, xstrSelTenpo, ",") = 0 Then
                xSql = xSql & " [WK_企業].[表示順]"
            Else
                xSql = xSql & " MIN([WK_企業].[表示順])"
            End If
            If xstrSelTenpo = "0" or InStr(1, xstrSelTenpo, ",") <> 0 Then
            '選択なしor複数選択時
                xSql = xSql & ",[M_部署].[企業CD]"
                xSql = xSql & ",[M_部署].[部署CD]"
            Else
                xSql = xSql & ",CASE WHEN [VM_店舗別勤怠設定].[部署管理単位] = 1 THEN ISNULL(CONVERT(numeric,[WK_店舗部署設定].[部署表示順]),99999)"
                xSql = xSql & "      ELSE 0"
                xSql = xSql & " END"
                xSql = xSql & ",[M_部署].[企業CD]"
                xSql = xSql & ",[M_部署].[部署CD]"
            End If
        End Select
    End If

    'SQL実行
    xResultCode = cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(Busho_Tbf010_Select_ajax.asp)", "selectbox_param", xblnDebugMode)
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
    ' 結果JSON作成
    '--------------------------------------------------------
    Dim xstrOptionsHtml
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    xstrOptionsHtml = ""

    If xintFlgNoSelect > 0 Then
        '先頭の選択無し<option>を作成
        xstrOptionsHtml = xstrOptionsHtml & "<option class='opt_" & xstrSelectId & "' id='idOption0_" & xstrSelectId & "' value='0'>選択無し</option>"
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

            xstrOptionsHtml = xstrOptionsHtml & "<option class='opt_" & xstrSelectId & "' id='idOption_" & xstrSelectId & "_" & xIdx & "' value='" & xValue & "'>" & xText & "</option>"
        Next
    End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "strManageBushoValue" : "<% = xFlagManageBusho %>"
,"strOptionsHtml"      : "<% = xstrOptionsHtml %>"
}
