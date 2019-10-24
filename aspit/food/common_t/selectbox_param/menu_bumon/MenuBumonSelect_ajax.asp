<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : MenuBumonSelect_ajax.asp
'*  機能概要        : メニュー部門セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 16.2.4   業態店舗区分に区分値３を追加 by 吉村
'*                  : Rev 16.2.18  メニューグループ連動追加 by 末永
'*                  : Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加 G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT追加 by 吉村
'*                  : Rev 17.2.3   「(ID名)_NoSelectLabelType」オプションを追加
'*                  :              「(ID名)_IdGyotaiSelect」オプションの実装 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMode				'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xstrLogonUserId			'ログオンユーザID
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xstrSelGyotai			'選択業態(選択無し時0)
	Dim xstrSelTenpo			'選択店舗(選択無し時0)
	Dim xstrSelBumon			'選択部門(選択無し時0)
    Dim xstrSelMenuGroup        '選択メニューグループ(選択無し時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分
	Dim xintValueType			'値の持ち方（0:ﾒﾆｭｰ部門CD、1:ﾒﾆｭｰ部門CD4桁+ﾒﾆｭｰ部門名称、2:ﾒﾆｭｰ部門CD（名称をまとめる）、3:企業CD8桁+ﾒﾆｭｰ部門CD4桁（名称をまとめる）、その他:エラー）
	Dim xintGyotaiTenpoKubun	'業態店舗区分（0:業態メニュー部門と店舗メニュー部門のUNION、1:業態メニュー部門、2:店舗メニュー部門、3:店舗メニュー使用か業態メニュー使用かを判断）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
    Dim xDBResult
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelGyotai				= cfRequestToCStr("strSelGyotai")
	xstrSelTenpo				= cfRequestToCStr("strSelTenpo")
	xstrSelBumon				= cfRequestToCStr("strSelBumon")
    xstrSelMenuGroup            = cfRequestToCStr("strSelMenuGroup")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintGyotaiTenpoKubun		= cfRequestToCInt("intGyotaiTenpoKubun", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	If xstrSelBumon <> "0" And CInt(xintGyotaiTenpoKubun) <> G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI Then
		xintGyotaiTenpoKubun = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI
	End if
    agstrLogName = "selectbox_param"
    agblnDebugMode = xblnDebugMode
	
	'--------------------------------------------------------
	' 表示メニュー部門リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(MenuBumonSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
    If xintGyotaiTenpoKubun = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_ANALYZE Then
        If (Trim(Session("wk_ComType")) <> CON_TENPO) And xstrSelTenpo = "0" Then
            xintGyotaiTenpoKubun = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION
        Else
            'SQL文(店舗メニュー使用有無を判定)
            xSql = ""
            xSql = xSql & "SELECT * FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
            If xintMode = G_CON_FC_MODE_NORMAL And (Trim(Session("wk_ComType")) = CON_TENPO) Then
                xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = ?"
                xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[店舗CD] = ?"
                Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
                Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
            Else
                xSql = xSql & " WHERE EXISTS "
                xSql = xSql & "(SELECT * FROM ("
                xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
                xSql = xSql & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗ﾒﾆｭｰ].[企業CD]"
                xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗ﾒﾆｭｰ].[店舗CD]"
                xSql = xSql & ")"
            End If
            
            Set xDBResult = cfIsExistData(xSql, xParameterList, "(MenuBumonSelect_ajax.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                '店舗メニュー使用
                xintGyotaiTenpoKubun = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_TENPO
            Case SQL_DATA_NONE
                '業態メニュー使用
                xintGyotaiTenpoKubun = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Call cfCloseDatabase
                Response.End()
            End Select
        End If
        xParameterList.Clear()
    End If
	xSql = "SELECT DISTINCT"
	xSql = xSql & " [ﾒﾆｭｰ部門CD]"
	xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & " FROM "
	xSql = xSql & "("
	If CInt(xintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION Or CInt(xintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI Then
		xSql = xSql & "SELECT "
		xSql = xSql & " [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xSql = xSql & ",[M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称]"
		xSql = xSql & ",[M_ﾒﾆｭｰ部門].[企業CD]"
		xSql = xSql & " FROM [M_ﾒﾆｭｰ部門] WITH(NOLOCK)"
		xSql = xSql & " WHERE EXISTS"
		xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
		xSql = xSql & " AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"
		If CInt(xintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
			'店舗ユーザ
			xSql = xSql & " AND [M_店舗].[企業CD] = ?"
			xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
			Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
		Else
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
        If xstrSelGyotai <> "0" Then
            xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[業態CD] = ?"
            Call xParameterList.AddNumeric(xstrSelGyotai, 4, 0) '業態CD…Numeric(4, 0)
        End If
		If xstrSelBumon <> "0" Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_部門別売上設定] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_部門別売上設定].[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
			xSql = xSql & " AND [M_部門別売上設定].[業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"
			xSql = xSql & " AND [M_部門別売上設定].[ﾒﾆｭｰ部門CD] = [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
			xSql = xSql & " AND [M_部門別売上設定].[部門CD] = ?"
			xSql = xSql & ")"
			Call xParameterList.AddNumeric(xstrSelBumon, 4, 0)	'部門CD…Numeric(4, 0)
		End If
        If xstrSelMenuGroup <> "0" Then
            xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = ?"
            Call xParameterList.AddNumeric(xstrSelMenuGroup, 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
        End If
	End If
	If CInt(xintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION Then
		xSql = xSql & " "
		xSql = xSql & "UNION"
		xSql = xSql & " "
	End If
	If CInt(xintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION Or CInt(xintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_TENPO Then
		xSql = xSql & "SELECT "
		xSql = xSql & " [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xSql = xSql & ",[M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称]"
		xSql = xSql & ",[M_店舗ﾒﾆｭｰ部門].[企業CD]"
		xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ部門] WITH(NOLOCK)"
		If CInt(xintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
			'店舗ユーザ
			xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ部門].[企業CD] = ?"
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[店舗CD] = ?"
			Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
		Else
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗ﾒﾆｭｰ部門].[店舗CD]"
			xSql = xSql & ")"
		End If
        If xstrSelGyotai <> "0" Then
            xSql = xSql & " AND EXISTS"
            xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
            xSql = xSql & " AND [M_店舗].[店舗CD] = [M_店舗ﾒﾆｭｰ部門].[店舗CD]"
            xSql = xSql & " AND [M_店舗].[業態CD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(xstrSelGyotai, 4, 0) '業態CD…Numeric(4, 0)
        End If
        If xstrSelMenuGroup <> "0" Then
            xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = ?"
            Call xParameterList.AddNumeric(xstrSelMenuGroup, 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
        End If
	End If
	xSql = xSql & ") AS メニュー部門"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
	xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(MenuBumonSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
			xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT, G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT
				Dim xTempValue
				Select Case xintValueType
				Case G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT
					xTempValue = CStr(xDataListTbl(0, xIdx)) 
				Case G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT
					xTempValue = Right("00000000" & xDataListTbl(2, xIdx), 8) & Right("0000" & xDataListTbl(0, xIdx), 4)
				End Select
				If xValue <> xTempValue Then
					xValue = xTempValue
					xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
					xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
					If xIdx < UBound(xDataListTbl, 2) Then
						If CLng(xDataListTbl(0, xIdx)) = CLng(xDataListTbl(0, xIdx + 1)) And CLng(xDataListTbl(2, xIdx)) = CLng(xDataListTbl(2, xIdx + 1)) Then
							xText = xText & "　他"
						End If
					End If
					%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
				End If
			Case Else
				Select Case xintValueType
				Case G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE
					xValue = xDataListTbl(0, xIdx)
					xText  = xDataListTbl(1, xIdx)
					xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
				Case G_CON_MENU_BUMON_SELECT_VALUE_TYPE_NAME
					xValue = Right("0000" & xDataListTbl(0, xIdx), 4) & xDataListTbl(1, xIdx)
					xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
					xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
				End Select
				'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
				%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
			End Select
		Next
	End If
%>
