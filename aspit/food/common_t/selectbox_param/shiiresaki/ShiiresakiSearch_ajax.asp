<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiSearch_ajax.asp
'*  機能概要        : 仕入先検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.10 「(ID名)_FlagRefineOnlyKigyo」の追加 by 吉村
'*                  : Rev 13.12.17 「(ID名)_ExcludeAutoKenpinKubun」の追加 by 吉村
'*                  : Rev 13.12.20 「FlgNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 14.3.20  「(ID名)_ReferTorihikiSetting」の追加 by 吉村
'*                  : Rev 14.9.8   「(ID名)_FlagRefineOnlyKigyo」=0の場合に検索条件が無効となっていたバグの修正 by 吉村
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
	Dim xintFlgNoSelect			'選択無し表示フラグ(※2の場合、xstrSelTenpoIndex＝0ならば常にデータ無し)
	Dim xintDispMaxCnt			'1ページ最大表示件数
	Dim xintValueType			'値の持ち方（0:仕入先CD、1:仕入先CD4桁+仕入先略称、2:仕入先CD8桁+配送店舗CD4桁、その他:エラー）
	Dim xintDataType			'検索条件 - 表示対象
	Dim xstrCodeFrom			'検索条件 - 仕入先CD From
	Dim xstrCodeTo				'検索条件 - 仕入先CD To
	Dim xintTenpoCodeFrom		'検索条件 - 配送店舗CD From
	Dim xintTenpoCodeTo			'検索条件 - 配送店舗CD To
	Dim xstrName				'検索条件 - 仕入先名称
	Dim xintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			'検索開始レコード位置
	Dim xblnMultipleFlg			'マルチ選択フラグ
	Dim xstrSelectedVal			'選択仕入先の表示順番号
	Dim xstrSecond				'二番目のレイヤの場合"Second"
	Dim xblnDebugMode			'デバッグモードフラグ
	Dim xintFlagRefineOnlyKigyo	'絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)
	Dim xstrExcludeAutoKenpinKubun	'除外する自動検品区分の設定（※現在は1の場合だけ、自動検品区分<>1とする…当面は自動検品が有効な仕入先は仕入伝票を作らせないためのオプション）
	Dim xintReferTorihikiSetting	'取引設定参照区分(0:参照無し 1:[M_取引設定].[企業営業所設定区分] = 1で絞り込み)
    Dim xintShowNotTraded       '未取引表示フラグ（0:未取引の場合表示しない、1:未取引でも表示する）
	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xParameterList
	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t_Select_Param()) Then
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(ShiiresakiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", G_CON_TENPO_KBN_ALL)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelTenpoIndex			= cfRequestToCStr("strSelTenpoIndex")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
	xintDataType				= cfRequestToCInt("intDataType", G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI)
	xstrCodeFrom				= cfRequestToCStr("strCodeFrom")
	xstrCodeTo					= cfRequestToCStr("strCodeTo")
	xstrName					= cfRequestToCStrWithBASP("strName", objBASP)
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xblnMultipleFlg				= (cfRequestToCStr("blnMultipleFlg") = "true")
	xstrSelectedVal				= "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond					= cfRequestToCStr("strSecond")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xintFlagRefineOnlyKigyo		= cfRequestToCInt("intFlagRefineOnlyKigyo", 0)
	xstrExcludeAutoKenpinKubun	= cfRequestToCStr("strExcludeAutoKenpinKubun")
	xintReferTorihikiSetting	= cfRequestToCInt("intReferTorihikiSetting", 0)
    xintShowNotTraded           = cfRequestToCInt("intShowNotTraded", 0)
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
		xintTenpoCodeFrom = 0
	Else
		xintTenpoCodeFrom = cfTryCLng(xstrCodeFrom, 0)
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "99999999"
		xintTenpoCodeTo = 9999
	Else
		xintTenpoCodeTo = cfTryCLng(xstrCodeTo, 9999)
	End If
	If xintTenpoCodeFrom > 9999 Then
		xintTenpoCodeFrom = -1
		xintTenpoCodeTo = -1
	ElseIf xintTenpoCodeTo > 9999 Then
		xintTenpoCodeTo = 9999
	End If
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xstrSelTenpoIndex = "0" Then
		'選択無しのみ
		xResult = SQL_DATA_NONE
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		xSql = ""
		If xintDataType = G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI Or xintDataType = G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL Then
			xSql = xSql & "SELECT DISTINCT"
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
                    xSql = xSql & " AND EXISTS "
		            xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
		            xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
		            xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
                    xSql = xSql & " AND [M_店舗仕入先選択].[取引終了日] > ?"
                    Call xParameterList.AddVarchar(xstrKitenDay,10)	'基点日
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
                If xintShowNotTraded = 0 Then
                    xSql = xSql & " AND ( [M_店舗仕入先選択].[取引終了日] > ?"
                    xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] = ?"
                    xSql = xSql & ")"
                    Call xParameterList.AddVarchar(xstrKitenDay,10)	'基点日
				    Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
                End If
			    xSql = xSql & ")"
			End If
			xSql = xSql & " AND [M_企業仕入先].[仕入先CD] BETWEEN ? AND ?"
			Call xParameterList.AddNumeric(xstrCodeFrom, 8, 0)	'仕入先CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(xstrCodeTo, 8, 0)	'仕入先CD…Numeric(8, 0)
			If xstrName <> "" Then
				xSql = xSql & " AND [M_企業仕入先].[仕入先略称] LIKE ?"
				Call xParameterList.AddVarchar("%" & xstrName & "%", 32)	'仕入先略称…Varchar(30)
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
		End If
		If xintDataType = G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL Then
			xSql = xSql & " "
			xSql = xSql & "UNION"
			xSql = xSql & " "
		End If
		If xintDataType = G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU Or xintDataType = G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL Then
			xSql = xSql & "SELECT"
			xSql = xSql & " 0 AS 仕入先CD"
			xSql = xSql & ",WK_店舗.店舗名称 AS 名称"
			xSql = xSql & ",WK_店舗.店舗CD AS 配送店舗CD"
			xSql = xSql & " FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, G_CON_TENPO_KBN_HAISOU, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.店舗CD BETWEEN ? AND ?"
			Call xParameterList.AddNumeric(xintTenpoCodeFrom, 4, 0)	'店舗CD…Numeric(4, 0)
			Call xParameterList.AddNumeric(xintTenpoCodeTo, 4, 0)	'店舗CD…Numeric(4, 0)
			If xstrName <> "" Then
				xSql = xSql & " AND WK_店舗.店舗名称 LIKE ?"
				Call xParameterList.AddVarchar("%" & xstrName & "%", 32)	'表示名称…Varchar(100)
			End If
		End If
		xSql = xSql & " ORDER BY"
		xSql = xSql & " 配送店舗CD"
		xSql = xSql & ",仕入先CD"
		xSql = xSql & ",名称"
		'SQL実行
		xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(ShiiresakiSearch_ajax.asp)", "selectbox_param", xblnDebugMode)		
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
	Select Case xResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call csShiiresakiSearch_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csShiiresakiSearch_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csShiiresakiSearch_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csShiiresakiSearch_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xintValueType, xstrSelectId, xstrSecond)
	End Select
	
End Sub

Sub csShiiresakiSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csShiiresakiSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csShiiresakiSearch_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vintValueType, ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csShiiresakiSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*              : ByVal vintValueType   : 値の持ち方(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xValue
	Dim xCode
	Dim xText
	Dim xCheckId
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteShiiresakiSearch<% = vSecond %>(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteShiiresakiSearch<% = vSecond %>(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_ShiiresakiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_ShiiresakiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idShiiresakiSearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteShiiresakiSearch<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_header" width="5%"></td>
	<td class="common_search_cell_header" width="15%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% Else %>
	<td class="common_search_cell_header" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% End If %>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
	Select Case vintValueType
	Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE
		xValue = vDataListTbl(0, xIdx)
		xCode  = vDataListTbl(0, xIdx)
		xText  = vDataListTbl(1, xIdx)
		xCheckId = "idCheck_" & vSelectId & "_" & xValue
	Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_NAME
		xValue = Right("00000000" & vDataListTbl(0, xIdx), 8) & vDataListTbl(1, xIdx)
		xCode  = vDataListTbl(0, xIdx)
		xText  = vDataListTbl(1, xIdx)
		xCheckId = "idCheck_" & vSelectId & "_" & xIdx
	Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU
		xValue = Right("00000000" & vDataListTbl(0, xIdx), 8) & Right("0000" & vDataListTbl(2, xIdx), 4)
		If CStr(vDataListTbl(2, xIdx)) = "0" Then
			xCode  = vDataListTbl(0, xIdx)
			xText  = vDataListTbl(1, xIdx)
		Else
			xCode  = vDataListTbl(2, xIdx)
			xText  = "(配送)" & vDataListTbl(1, xIdx)
		End If
		xCheckId = "idCheck_" & vSelectId & "_" & xValue
	End Select
%>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" id="<% = xCheckId %>" class="chk_<% = vSelectId %>" value="<% = xValue %>"
		 onclick="cfOnChangeCheckBox_ShiiresakiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & xValue & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_right">
		<% = xCode %>
	</td>
	<td class="common_search_cell_field cell_left">
		<% = xText %>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_ShiiresakiSearch<% = vSecond %>('<% = vSelectId %>', '<% = xValue %>');">
			<% = xCode %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_ShiiresakiSearch<% = vSecond %>('<% = vSelectId %>', '<% = xValue %>');">
			<% = xText %>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
