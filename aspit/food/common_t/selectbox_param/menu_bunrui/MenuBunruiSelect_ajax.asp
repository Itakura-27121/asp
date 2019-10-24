<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : MenuBunruiSelect_ajax.asp
'*  機能概要        : メニュー分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 14.11.26 企業CD8桁 + ﾒﾆｭｰ分類4桁 の値を追加 by 末永
'*                  : Rev 17.2.6  「NoSelectLabelType」オプションを追加 by 森川
'*                  : Rev 17.2.6   Textに(ﾒﾆｭｰ分類CD)を追加 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		    'セレクトボックスのID
	Dim xintMode			    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	    'ログオン企業CD
	Dim xstrLogonUserId		    'ログオンユーザID
	Dim xintTenpoKubun		    '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		    '基点日
	Dim xlngSelKigyoCd		    '選択企業CD(選択無し時0)
	Dim xintFlgNoSelect		    '選択無し表示フラグ(0:表示しない 18："全てのメニュー分類")
    Dim xintNoSelectLabelType	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintMenuBunruiKubun	    '1:分類1のみ、2:分類2のみ、その他:エラー
	Dim xintValueType		    '値の持ち方（0:ﾒﾆｭｰ分類CD、1:企業CD8桁+ﾒﾆｭｰ分類CD4桁、その他:エラー）
	Dim xblnDebugMode		    'デバッグモードフラグ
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
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
    xintNoSelectLabelType		= cfRequestToCLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintMenuBunruiKubun			= cfRequestToCInt("intMenuBunruiKubun", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示メニュー分類リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(MenuBunruiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [ﾒﾆｭｰ分類CD]"
	xSql = xSql & ",[ﾒﾆｭｰ分類名称]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & " FROM [M_ﾒﾆｭｰ分類]"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_ﾒﾆｭｰ分類].[企業CD]"
	xSql = xSql & ")"
	Select Case xintMenuBunruiKubun
	Case 1
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 1"
	Case 2
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 2"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [ﾒﾆｭｰ分類CD]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(MenuBunruiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
            If xintNoSelectLabelType = G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI Then
                '「全てのメニュー分類1」or「全てのメニュー分類2」となるようセット
                xText = xText & xintMenuBunruiKubun
            End If
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_CODE
				xValue = Right("00000000" & xDataListTbl(2, xIdx), 8) & Right("0000" & xDataListTbl(0, xIdx), 4)
				xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
