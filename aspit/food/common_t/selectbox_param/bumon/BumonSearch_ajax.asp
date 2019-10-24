<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : BumonSearch_ajax.asp
'*  機能概要        : 部門検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 14.12.8  新規作成 by 末永
'*                  : Rev 15.1.29  いろいろ考慮漏れバグ改修・「OneDataAutoSelected」オプションを追加 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「(ID名)_ValueKigyoCd」「(ID名)_ValueTenpoCd」オプションを追加 by 吉村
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
	Dim xstrSelTenpo			'選択店舗(選択無し時0)
    Dim xlngKigyoCd             '企業CD(未指定時0)
    Dim xlngTenpoCd             '店舗CD(未指定時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
	Dim xintEnableNoConfig		'未設定有効化フラグ(0:「未設定」を表示しない 1:「未設定」を表示する)
	Dim xintNoDataToNoConfig	'データ無し時未設定フラグ(0:設定OFF 1:データ無し時「未設定」のみを表示する)
	Dim xintOneDataAutoSelected	'単一時自動セレクトフラグ(0:設定OFF 1:データが１つの場合はそのデータのみになる)
	Dim xstrBumonKitenDate		'部門基点日(M_部門.終了日付≧部門基点日…を表示する・未指定時は共通の起点日を使用する)
	Dim xintValueType			'値の持ち方（0:部門CD、1:部門CD4桁+部門名称、その他:エラー）
	Dim xintDispMaxCnt		'1ページ最大表示件数
	Dim xstrCodeFrom		'検索条件 - 部門CD From
	Dim xstrCodeTo			'検索条件 - 部門CD To
	Dim xstrName			'検索条件 - 部門名称
	Dim xintPageHoukou		'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber		'検索開始レコード位置
	Dim xblnMultipleFlg		'マルチ選択フラグ
	Dim xstrSelectedVal		'選択店舗の表示順番号
	Dim xstrSecond			'二番目のレイヤの場合"Second"
	Dim xblnDebugMode		'デバッグモードフラグ
	'・その他
    Dim xRequestDataMap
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
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(BumonSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
    Set xRequestDataMap = New RequestDataMap
	xstrSelectId				= xRequestDataMap.GetStr("strSelectId")
	xintMode					= xRequestDataMap.GetLng("intMode", 0)
	xlngLogonKigyoCd			= xRequestDataMap.GetLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= xRequestDataMap.GetStr("strLogonUserId")
	xintTenpoKubun				= xRequestDataMap.GetLng("intTenpoKubun", 9)
	xstrKitenDay				= xRequestDataMap.GetStr("strKitenDay")
	xlngSelKigyoCd				= xRequestDataMap.GetLng("lngSelKigyoCd", 0)
	xstrSelTenpo				= xRequestDataMap.GetStr("strSelTenpo")
    xlngKigyoCd                 = xRequestDataMap.GetLng("lngKigyoCd", 0)
    xlngTenpoCd                 = xRequestDataMap.GetLng("lngTenpoCd", 0)
	xintDispMaxCnt				= xRequestDataMap.GetLng("intDispMaxCnt", 10)
	xintFlgNoSelect				= xRequestDataMap.GetLng("intFlgNoSelect", 0)
	xintEnableNoConfig			= xRequestDataMap.GetLng("intEnableNoConfig", 0)
	xintNoDataToNoConfig		= xRequestDataMap.GetLng("intNoDataToNoConfig", 0)
	xintOneDataAutoSelected		= xRequestDataMap.GetLng("intOneDataAutoSelected", 0)
	xstrBumonKitenDate			= xRequestDataMap.GetStr("strBumonKitenDate")
	xintValueType				= xRequestDataMap.GetLng("intValueType", G_CON_BUMON_SELECT_VALUE_TYPE_CODE)
	xstrCodeFrom				= xRequestDataMap.GetStr("strCodeFrom")
	xstrCodeTo					= xRequestDataMap.GetStr("strCodeTo")
	xstrName					= xRequestDataMap.GetStr("strName")
	xintPageHoukou				= xRequestDataMap.GetLng("intPageHoukou", 0)
	xlngRcdNumber				= xRequestDataMap.GetLng("lngRcdNumber", 0)
	xblnMultipleFlg				= (xRequestDataMap.GetStr("blnMultipleFlg") = "true")
	xstrSelectedVal				= "," & xRequestDataMap.GetStr("strSelectedVal") & ","
	xstrSecond					= xRequestDataMap.GetStr("strSecond")
	xblnDebugMode				= (xRequestDataMap.GetStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "9999"
	End If
    Set xRequestDataMap = Nothing
	
	'--------------------------------------------------------
	' 表示部門リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xstrSelTenpo = "0" Then
		'選択無しのみ
		xResult = SQL_DATA_NONE
		xlngRcdNumber = 0
		xDataListCnt = 0
		Erase xDataListTbl
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(BumonSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
        xSql = cfGetBumonListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xstrBumonKitenDate, _
                                         xlngSelKigyoCd, xstrSelTenpo, xlngKigyoCd, xlngTenpoCd, _
                                         xintEnableNoConfig, xintValueType, xstrCodeFrom, xstrCodeTo, xstrName, xParameterList)
		
		'SQL実行
		xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,	"(BumonSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
		Set xParameterList = Nothing
		'DB接続解除
		Call cfCloseDatabase
		
		If xintOneDataAutoSelected = 1 Then
			If xintEnableNoConfig = 1 Then
				If xDataListCnt = 2 Then
					xDataListTbl(0, 0) = xDataListTbl(0, 1)
					xDataListTbl(1, 0) = xDataListTbl(1, 1)
					xDataListTbl(2, 0) = xDataListTbl(2, 1)
					xDataListCnt = 1
					ReDim Preserve xDataListTbl(2, 0)
				End If
			End If
		End If
	End If
	
	If xintNoDataToNoConfig = 1 And xResult = SQL_DATA_NONE And xDataListCnt = 0 And xintFlgNoSelect <> 2 Then
		'"未設定"を追加
		xResult = BUTTON_NONE
		xlngRcdNumber = 0
		xDataListCnt = 1
		Redim Preserve xDataListTbl(2, 0)
		xDataListTbl(0, 0) = -1
		xDataListTbl(1, 0) = "未設定"
		xDataListTbl(2, 0) = -1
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
		Call csBumonSearch_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csBumonSearch_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csBumonSearch_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csBumonSearch_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
	End Select
	
End Sub

Sub csBumonSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csBumonSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csBumonSearch_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csBumonSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteBumonSearch<% = vSecond %>(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteBumonSearch<% = vSecond %>(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL		   %>" class="img_button" onclick="cfChangeAllCheckbox_BumonSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_BumonSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idBumonSearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteBumonSearch<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
<% For xIdx = 0 To UBound(vDataListTbl, 2) %>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" id="idCheck_<% = vSelectId & "_" & vDataListTbl(0, xIdx) %>" class="chk_<% = vSelectId %>" value="<%=vDataListTbl(2, xIdx)%>"
		 onclick="cfOnChangeCheckBox_BumonSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & vDataListTbl(2, xIdx) & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_right">
		<%= cfIIf(vDataListTbl(0, xIdx) = "-1" ,"",vDataListTbl(0, xIdx))%>
	</td>
	<td class="common_search_cell_field cell_left">
		<%= vDataListTbl(1, xIdx)%>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_BumonSearch<% = vSecond %>('<% = vSelectId %>', '<%= vDataListTbl(2, xIdx)%>');">
			<%= cfIIf(vDataListTbl(0, xIdx) = "-1" ,"",vDataListTbl(0, xIdx))%>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_BumonSearch<% = vSecond %>('<% = vSelectId %>', '<%= vDataListTbl(2, xIdx)%>');">
			<%= vDataListTbl(1, xIdx)%>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
