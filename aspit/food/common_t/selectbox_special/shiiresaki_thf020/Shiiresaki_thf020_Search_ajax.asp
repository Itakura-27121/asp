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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf020_Search_ajax.asp
'*  機能概要        : 仕入先検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 13.12.26 新規作成 by 田坂
'*                  : Rev 16.5.11  No.16_007 ホンダ開発 無効なオプションの廃止と「(ID名)_DataType」の追加 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
'*                  : Rev 19.11.1  No.19_035  ios12,android9対応(s-978) by 川浪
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
	Dim xlngShiiresakiGroup		'選択発注用仕入先グループCD(選択無し時0)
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

    Dim xWorkCreateDateTime_THF100      'ワーク作成日時
    Dim xTenpoCD                        '店舗CD
    Dim xKijunbi                        '基点日

	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xSql_Where
	Dim xParameterList
	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t_Select_Param()) Then
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(Shiiresaki_thf020_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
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
	xlngShiiresakiGroup			= cfRequestToCLng("lngShiiresakiGroup", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_CODE)
	xintDataType				= cfRequestToCInt("intDataType", G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL)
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
'	If xstrCodeFrom = "" Then
'		xstrCodeFrom = "0"
'		xintTenpoCodeFrom = 0
'	Else
'		xintTenpoCodeFrom = cfTryCLng(xstrCodeFrom, 0)
'	End If
'	If xstrCodeTo = "" Then
'		xstrCodeTo = "99999999"
'		xintTenpoCodeTo = 9999
'	Else
'		xintTenpoCodeTo = cfTryCLng(xstrCodeTo, 9999)
'	End If
'	If xintTenpoCodeFrom > 9999 Then
'		xintTenpoCodeFrom = -1
'		xintTenpoCodeTo = -1
'	ElseIf xintTenpoCodeTo > 9999 Then
'		xintTenpoCodeTo = 9999
'	End If
	Set objBASP = Nothing

    xWorkCreateDateTime_THF100    = cfRequestToCStr("strWorkCreateDateTime_THF100")
    xTenpoCD                      = cfRequestToCInt("intTenpoCD",0)
    xKijunbi                      = cfRequestToCStr("strKijunbi")
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(Shiiresaki_thf020_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If

	Dim xTempTenpoCD
	If xstrSelTenpoIndex = "0" Then
        xTempTenpoCD = xTenpoCD
    Else
        '店舗セレクトの選択店舗表示順から店舗CDを取得する
        xTempTenpoCD = cfGetTenpoCd_Param(xintMode,xlngLogonKigyoCd,xstrLogonUserId,xintTenpoKubun,xstrKitenDay,xlngLogonKigyoCd,xstrSelTenpoIndex,xblnDebugMode)
    End If
    
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      *  "
    xSql = xSql & "FROM "
    xSql = xSql & "    ( "

    'SQL生成
    Call afCreateSqlShiiresaki_thf020(xSql _
                                     ,xParameterList _
                                     ,xintDataType _
                                     ,xWorkCreateDateTime_THF100 _
                                     ,xTempTenpoCD _
                                     ,xlngShiiresakiGroup _
                                     ,xKijunbi _
                                     ,True _
                                     ,False)

    xSql = xSql & "    ) TMP_仕入先  "

    xSql_Where = ""
    If Len(xstrCodeFrom) Then
        xSql_Where = xSql_Where & "    TMP_仕入先.表示用仕入先CD >= ? "
        Call xParameterList.AddNumeric(xstrCodeFrom, 8, 0)
    End If

    If Len(xstrCodeTo) Then
        If Len(xSql_Where) Then
            xSql_Where = xSql_Where & " AND "
        End If
        xSql_Where = xSql_Where & " TMP_仕入先.表示用仕入先CD <= ? "
        Call xParameterList.AddNumeric(xstrCodeTo, 8, 0)
    End If

    If Len(xstrName) Then
        If Len(xSql_Where) Then
            xSql_Where = xSql_Where & " AND "
        End If
        xSql_Where = xSql_Where & " TMP_仕入先.仕入先略称 LIKE ? "
        Call xParameterList.AddVarchar("%" & xstrName & "%", 32)
    End If

    If Len(xSql_Where) Then
        xSql = xSql & " WHERE "
        xSql = xSql & xSql_Where
    End If

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    表示順 "
    xSql = xSql & "    , 優先順位 "
    xSql = xSql & "    , 仕入先CD "

	'SQL実行
	xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(Shiiresaki_thf020_Search_ajax.asp)", "selectbox_param", xblnDebugMode)		
	Set xParameterList = Nothing
		
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case xResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call csShiiresaki_thf020_Search_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csShiiresaki_thf020_Search_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csShiiresaki_thf020_Search_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csShiiresaki_thf020_Search_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xintValueType, xstrSelectId, xstrSecond)
	End Select
	
End Sub

Sub csShiiresaki_thf020_Search_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csShiiresaki_thf020_Search_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csShiiresaki_thf020_Search_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vintValueType, ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csShiiresaki_thf020_Search_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*              : ByVal vintValueType   : 値の持ち方(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 19.11.1  No.19_035  ios12,android9対応(s-978) by 川浪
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
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteShiiresaki_thf020_Search<% = vSecond %>(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteShiiresaki_thf020_Search<% = vSecond %>(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_Shiiresaki_thf020_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_Shiiresaki_thf020_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idShiiresaki_thf020_SearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteShiiresaki_thf020_Search<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
	<td class="common_search_cell_header" width="80px">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% End If %>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
	Select Case vintValueType
	Case G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_CODE
		xValue = vDataListTbl(0, xIdx)
		xCode  = vDataListTbl(2, xIdx)
		xText  = vDataListTbl(1, xIdx)
		xCheckId = "idCheck_" & vSelectId & "_" & xValue
	Case G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_NAME
		xValue = Right("00000000" & vDataListTbl(0, xIdx), 8) & vDataListTbl(1, xIdx)
		xCode  = vDataListTbl(0, xIdx)
		xText  = vDataListTbl(1, xIdx)
		xCheckId = "idCheck_" & vSelectId & "_" & xIdx
	Case G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_WITH_HAISOU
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
		 onclick="cfOnChangeCheckBox_Shiiresaki_thf020_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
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
		<span class="forLinkText" onclick="cfOnClickLink_Shiiresaki_thf020_Search<% = vSecond %>('<% = vSelectId %>', '<% = xValue %>');">
			<% = xCode %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_Shiiresaki_thf020_Search<% = vSecond %>('<% = vSelectId %>', '<% = xValue %>');">
			<% = xText %>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
