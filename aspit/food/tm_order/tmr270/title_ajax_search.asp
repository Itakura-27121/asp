<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../tmr270/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : title_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	'■変数宣言
	Dim xintKensaku				'検索処理結果
	Dim apintResult
	
	Dim xstrTitle_From          'タイトルコード（FROM）
    Dim xstrTitle_To            'タイトルコード（TO)
    Dim xintTitleRange          'タイトル検索範囲
    Dim xstrTitleName           'タイトル名称
	Dim xintMaxCount			'表示件数
	Dim xintHoukou              'ページ方向	
	Dim xintRcdNum              '開始レコード位置
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	Dim xResultTbl()
	Dim xRcdCount
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName    = cfRequestToCStr("strLogName")
	xstrTitle_From  = cfRequestToCStr("strTitle_From")
	xstrTitle_To    = cfRequestToCStr("strTitle_To")
	xintTitleRange  = cfRequestToCInt("intTitleRange", P_CON_RANGE_DEFAULT)
	xstrTitleName   = cfRequestToCStrWithBASP("strTitleName", objBASP)
	xintMaxCount    = cfRequestToCInt("intMaxCount", P_CON_MAXCOUNT_DEFAULT)
	xintHoukou      = cfRequestToCInt("intPageHoukou",0)
    xintRcdNum      = cfRequestToCInt("lngRcdNum",0)
	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------	
	Call asTitle_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Call asCreateHtml_TitleList()
	End Select
	
'************************************************************************
'*  関数名　　: Sub asTitle_Search_ajaxMain()
'*  機能概要　: タイトル検索メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Sub asTitle_Search_ajaxMain()
    xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
    
    '--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	Call asTitle_Search()
	
End Sub

'************************************************************************
'*  関数名　　: Sub asTitle_Search()
'*  機能概要　: タイトル検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Function asTitle_Search()
    Dim xArray
    
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     ﾀｲﾄﾙCD, "
	xSql = xSql & "     ﾀｲﾄﾙ略称, "
	xSql = xSql & "     ﾀｲﾄﾙ1, "
	xSql = xSql & "     ﾀｲﾄﾙ2 "
	xSql = xSql & " FROM "
	xSql = xSql & "     M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ"
	xSql = xSql & " WHERE "
	xSql = xSql & "     企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	
	Select Case xintTitleRange
	Case P_CON_RANGE_VALUE  '値指定
		If xstrTitle_From <> "" Then
			xSql = xSql & " AND [ﾀｲﾄﾙCD] = ?"
			Call xParameterList.AddNumeric(xstrTitle_From, 4, 0)	'ﾀｲﾄﾙCD, numeric(4, 0)
		End If
	Case P_CON_RANGE_FRONTMATCH
		If xstrTitle_From <> "" Then
			xSql = xSql & " AND CONVERT(Varchar, [ﾀｲﾄﾙCD]) LIKE ?"
			Call xParameterList.AddVarchar(xstrTitle_From & "%", 5)	'ﾀｲﾄﾙCD, numeric(4, 0)
		End If
	Case P_CON_RANGE_FANGE
		If xstrTitle_From <> "" Then
			xSql = xSql & " AND [ﾀｲﾄﾙCD] >= ?"
			Call xParameterList.AddNumeric(xstrTitle_From, 4, 0)	'ﾀｲﾄﾙCD, numeric(4, 0)
		End If
		If xstrTitle_To <> "" Then
			xSql = xSql & " AND [ﾀｲﾄﾙCD] <= ?"
			Call xParameterList.AddNumeric(xstrTitle_To, 4, 0)		'ﾀｲﾄﾙCD, numeric(4, 0)
		End If
	Case P_CON_RANGE_MULTI
		If xstrTitle_From <> "" Then
			xArray = Split(xstrTitle_From, ",")
			xSql = xSql & " AND [ﾀｲﾄﾙCD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)    'ﾀｲﾄﾙCD, numeric(4, 0)
			Next
			xSql = xSql & ")"
		End If
	End Select
	
	If xstrTitleName <> "" Then
		xSql = xSql & " AND( [ﾀｲﾄﾙ1] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrTitleName & "%", 62)	'ﾀｲﾄﾙ名称, varchar(60)
		
		xSql = xSql & " OR [ﾀｲﾄﾙ2] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrTitleName & "%", 62)	'ﾀｲﾄﾙ名称, varchar(60)
		
		xSql = xSql & " OR [ﾀｲﾄﾙ略称] LIKE ? )"
		Call xParameterList.AddVarchar("%" & xstrTitleName & "%", 62)	'ﾀｲﾄﾙ名称, varchar(60)
	End If		
	
	'[並び順]
	xSql = xSql & " ORDER BY [ﾀｲﾄﾙCD] "
	
	'■SQL実行       
    apintResult = cfMkSearchTbl_Param(xSql, xParameterList, xintHoukou, xintMaxCount, xintRcdNum, xRcdCount, xResultTbl, "asTitle_Search(title_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case SQL_NG
        xintKensaku = P_CON_MEISAI_KENSAKU_ERROR        
    Case SQL_DATA_NONE
        xintKensaku = P_CON_MEISAI_KENSAKU_NONE        
    Case Else
        xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
    End Select
    
    Set xParameterList = Nothing
End Function
%>


<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_TitleList()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TitleList()
'*  機能概要    : タイトルリスト表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

	'xintMaxCount           'データ表示件数
	'xintRcdNum             'データレコード位置（指定ページNo）
	'xRcdCount              'データ数
	'xintKensaku            'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル

	'現在ページ
	xPage = xintRcdNum/xintMaxCount + 1
	
	'総ページ数
	xPageMax = (xRcdCount + xintMaxCount - 1) \ xintMaxCount
	
    'ボタン表示制御
	If apintResult = BUTTON_BACK Or apintResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apintResult = BUTTON_NEXT Or apintResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisaiMain" class="divMeisaiMain">
<form name="frmMeisai" id="idFrmMeisai">
<div id="divPageButtons">
	<table style="width:500px;">
	<tr>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			onclick="asPageButton(this.id);"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" 
			onclick="asPageButton(this.id);"/>
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asPageChange(this.value);">
			<% If xRcdCount > 0 Then %>
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = xRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			onclick="asPageButton(this.id);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			onclick="asPageButton(this.id);"/>
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="selKensu" onchange="asKensuChange();">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>

<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
<colgroup>
	<col width="100px">
	<col width="*">
</colgroup>
<tr>
	<td class="common_search_cell_header cell_center">
		タイトルコード
	</td>
	<td class="common_search_cell_header cell_center">
		タイトル略称
	</td>
</tr>
<%
For xIdx = 0 To Ubound(xResultTbl, 2)%>
	<tr>
	    <!--タイトルコード-->
	    <td class="cell_field cell_right">	        
	        <a href="javascript:asBeforePopup2('<%= xResultTbl(P_CON_TITLE_TITLECODE,xIdx) %>','<%= xResultTbl(P_CON_TITLE_TITLERYAKU,xIdx) %>','<%= xResultTbl(P_CON_TITLE_TITLE1,xIdx) %>','<%= xResultTbl(P_CON_TITLE_TITLE2,xIdx) %>');"><%= xResultTbl(P_CON_TITLE_TITLECODE,xIdx) %></a>
	    </td>
	    <!--タイトル略称-->
	    <td class="cell_field cell_left">
	        <a href="javascript:asBeforePopup2('<%= xResultTbl(P_CON_TITLE_TITLECODE,xIdx) %>','<%= xResultTbl(P_CON_TITLE_TITLERYAKU,xIdx) %>','<%= xResultTbl(P_CON_TITLE_TITLE1,xIdx) %>','<%= xResultTbl(P_CON_TITLE_TITLE2,xIdx) %>');"><%= xResultTbl(P_CON_TITLE_TITLERYAKU,xIdx) %></a>	        
	    </td>
	</tr>
<% Next %>
</table>
</form>
</div>

<div>

<!--ページ切替関連-->
<input type="hidden" id="hidRcdNum"  name="hidRcdNum"  value="<%=xintRcdNum%>">                 <!--検索開始位置（Ajax受け渡し) -->
<input type="hidden" id="hidMaxPage" name="hidMaxPage" value="<%=xPageMax%>">                   <!--最大ページ数-->
</div>

<%
End Sub
%>
