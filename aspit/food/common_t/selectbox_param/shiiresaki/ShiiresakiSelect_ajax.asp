<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiSelect_ajax.asp
'*  機能概要        : 仕入先セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.10 「(ID名)_FlagRefineOnlyKigyo」の追加 by 吉村
'*                  : Rev 13.12.17 「(ID名)_ExcludeAutoKenpinKubun」の追加 by 吉村
'*                  : Rev 13.12.20 「FlgNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 14.3.20  「(ID名)_ReferTorihikiSetting」の追加 by 吉村
'*                  : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'*                  : Rev 17.8.18  「M_取引設定にレコードが無い仕入先を抽出」の条件不足バグ修正 by 吉村
'*                  : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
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
	Dim xstrSelTenpoIndex		'選択店舗INDEX(選択無し時)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintValueType			'値の持ち方（0:仕入先CD、2:仕入先CD8桁+配送店舗CD4桁、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	Dim xintFlagRefineOnlyKigyo	'絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)
	Dim xstrExcludeAutoKenpinKubun	'除外する自動検品区分の設定（※現在は1の場合だけ、自動検品区分<>1とする…当面は自動検品が有効な仕入先は仕入伝票を作らせないためのオプション）
	Dim xintReferTorihikiSetting	'取引設定参照区分(0:参照無し 1:[M_取引設定].[企業営業所設定区分] = 1で絞り込み)
    Dim xintShowNotTraded       '未取引表示フラグ（0:未取引の場合表示しない、1:未取引でも表示する）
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
	xstrSelTenpoIndex			= cfRequestToCStr("strSelTenpoIndex")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xintFlagRefineOnlyKigyo		= cfRequestToCInt("intFlagRefineOnlyKigyo", 0)
	xstrExcludeAutoKenpinKubun	= cfRequestToCStr("strExcludeAutoKenpinKubun")
	xintReferTorihikiSetting	= cfRequestToCInt("intReferTorihikiSetting", 0)
    xintShowNotTraded           = cfRequestToCInt("intShowNotTraded", 0)
	
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xstrSelTenpoIndex = "0" Then
		'選択無しのみ
		xDataListCnt = 0
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		xSql = "SELECT DISTINCT"
		xSql = xSql & " [M_企業仕入先].[仕入先CD]"
		xSql = xSql & ",[M_企業仕入先].[仕入先略称] AS 名称"
		xSql = xSql & ",0 AS 配送店舗CD"
		xSql = xSql & " FROM [M_企業仕入先]"
		If xintFlagRefineOnlyKigyo = 1 Then
			'企業のみで絞り込み
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業仕入先].[企業CD]"
			xSql = xSql & ")"
            If xintShowNotTraded = 0 Then
                xSql = xSql & " AND ( EXISTS "
		        xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
		        xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
		        xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
                xSql = xSql & ")"
                xSql = xSql & "OR NOT EXISTS"
                xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
                xSql = xSql & " WHERE　[M_店舗仕入先選択].[取引終了日] < ?"
                xSql = xSql & " AND [企業CD] = ?"
                Call xParameterList.AddVarchar(xstrKitenDay,10)	'基点日
                Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
                xSql = xSql & ")"
                xSql = xSql & ")"
            End If
		Else
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
			xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
			xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
			If CInt(xintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
				'店舗ユーザ
				xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] = ?"
				xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = ?"
				Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
				Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
			Else
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM ("
				xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpoIndex, xParameterList)
				xSql = xSql & ") AS WK_店舗"
				xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗仕入先選択].[企業CD]"
				xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗仕入先選択].[店舗CD]"
				xSql = xSql & ")"
			End If
			If xstrExcludeAutoKenpinKubun = "1" Then
				'自動検品が有効な仕入先は仕入伝票を作らせないためのオプション
				xSql = xSql & " AND [M_店舗仕入先選択].[自動検品区分] <> 1"
			End If
			xSql = xSql & ")"
            If xintShowNotTraded = 0 Then
                xSql = xSql & "OR NOT EXISTS"
                xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
                xSql = xSql & " WHERE　[M_店舗仕入先選択].[取引終了日] < ?"
                xSql = xSql & " AND [企業CD] = ?"
                Call xParameterList.AddVarchar(xstrKitenDay,10)	'基点日
                Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
                xSql = xSql & ")"
            End If
		End If
		If xintReferTorihikiSetting = 1 Then
			xSql = xSql & " AND (EXISTS "
			xSql = xSql & "(SELECT * FROM [M_取引設定]"
			xSql = xSql & " WHERE [M_取引設定].[企業CD] = [M_企業仕入先].[企業CD]"
			xSql = xSql & " AND [M_取引設定].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
			xSql = xSql & " AND [M_取引設定].[企業営業所設定区分] = 1"
			xSql = xSql & ")"
			xSql = xSql & " OR NOT EXISTS "
			xSql = xSql & "(SELECT * FROM [M_取引設定]"
			xSql = xSql & " WHERE [M_取引設定].[企業CD] = [M_企業仕入先].[企業CD]"
			xSql = xSql & " AND [M_取引設定].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
			xSql = xSql & ")"
			xSql = xSql & ")"
		End If
		If xintValueType = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU Then
			xSql = xSql & " "
			xSql = xSql & "UNION"
			xSql = xSql & " "
			xSql = xSql & "SELECT"
			xSql = xSql & " 0 AS 仕入先CD"
			xSql = xSql & ",WK_店舗.店舗名称 AS 名称"
			xSql = xSql & ",WK_店舗.店舗CD AS 配送店舗CD"
			xSql = xSql & " FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, G_CON_TENPO_KBN_HAISOU, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
		End If
		xSql = xSql & " ORDER BY"
		xSql = xSql & " 配送店舗CD"
		xSql = xSql & ",仕入先CD"
		xSql = xSql & ",名称"
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShiiresakiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
			Select Case xintValueType
			Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_NAME
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & xDataListTbl(1, xIdx)
				xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(2, xIdx), 4)
				If CStr(xDataListTbl(2, xIdx)) = "0" Then
					xText  = xDataListTbl(1, xIdx)
				Else
					xText  = "(配送)" & xDataListTbl(1, xIdx)
				End If
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
