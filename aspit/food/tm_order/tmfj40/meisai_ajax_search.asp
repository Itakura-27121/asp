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
<!--#INCLUDE FILE="../tmfj40/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
	'■変数宣言
	Dim apintResult				'SQLの結果を返す
	Dim apListTbl()				'SQL,SELECTの結果が格納される配列
	Dim aplngHaisouPatternCdF	'配送パターンコードFROM
	Dim aplngHaisouPatternCdT	'配送パターンコードTO
	Dim apstrHaisouPatternName	'配送パターン名称
	Dim apintRcdCount			'検索結果全レコード数	
	Dim apintPageHoukou			'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	Dim apintMaxCount			'1ページ最大表示件数
	Dim aplngRcdNumber			'レコード位置
	Dim objBASP
	
	
	'POSTされた値を取得
	On Error Resume Next
		Set objBASP 			= Server.CreateObject("BASP21")
		apstrLogName     		= cfRequestToCStr("strLogName")								'ログイン企業コード
		apstrHaisouPatternName	= cfRequestToCStrWithBASP("strHaisouPatternName", objBASP)	'配送パターン名称
		aplngHaisouPatternCdF 	= cfRequestToCInt("lngHaisouPatternCdF",0)					'配送パターンコードFROM
		aplngHaisouPatternCdT 	= cfRequestToCInt("lngHaisouPatternCdT",9999)				'配送パターンコードTO
		apintPageHoukou        	= cfRequestToCInt("intPageHoukou", 0)						'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
		apintMaxCount 			= cfRequestToCInt("OnePageKensu",0)							'1ページ最大表示件数
		aplngRcdNumber			= cfRequestToCInt("lngRcdNumber", 0)						'レコード位置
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
		
	'----------------------------------------------
	' 明細表示
	'----------------------------------------------	        
	If Not(afMeisai_Hyouji()) Then
	    Call asSetErrResult()	
	End If
	
	Response.Clear()
	Call asCreateHtml_Meisai_Search()

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

Sub asSetErrResult()
'************************************************************************
'*  関数名　　: asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.12.4 新規作成 by安田
'************************************************************************

	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Response.End
	End Select

End Sub


function afMeisai_Hyouji()
'************************************************************************
'*  関数名      : function afMeisai_Hyouji()
'*  機能概要    : 明細表示
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 13.12.4 新規作成 by安田
'************************************************************************	

	afMeisai_Hyouji = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & " SELECT "
   	xSql = xSql & "		  配送ﾊﾟﾀｰﾝCD "
   	xSql = xSql & "		 ,配送ﾊﾟﾀｰﾝ名称 "
   	xSql = xSql & " FROM  M_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND( 配送ﾊﾟﾀｰﾝCD >= ? "
		Call xParameterList.AddNumeric(aplngHaisouPatternCdF, 4, 0)
	xSql = xSql & "	AND 配送ﾊﾟﾀｰﾝCD <= ? ) "
		Call xParameterList.AddNumeric(aplngHaisouPatternCdT, 4, 0)
	'◆科目名称指定あり
	If (apstrHaisouPatternName <> "") Then
		xSql = xSql & " AND (配送ﾊﾟﾀｰﾝ名称 like ? ) "
		Call xParameterList.AddVarchar("%" & apstrHaisouPatternName & "%", 22)
	End If
	
	xSql = xSql & "	ORDER BY 配送ﾊﾟﾀｰﾝCD "
	
	apintResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintMaxCount,aplngRcdNumber, xListCnt, apListTbl,"afMeisai_Hyouji(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG Or apintResult = SQL_DATA_NONE Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	apintRcdCount = xListCnt 
	Set xParameterList = Nothing    
	afMeisai_Hyouji = true

End function
%>


<%
Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*明細表示
'************************************************************************	

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<%

	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置（指定ページNo）
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	
	xMaxCount = apintMaxCount
	xRcdNumber = aplngRcdNumber
	xRcdCount = apintRcdCount
	xSearchResult = apintResult
	
' 現在ページ
	xPage = xRcdNumber/xMaxCount + 1
' 総ページ数
	xPageMax = (xRcdCount + xMaxCount - 1) \ xMaxCount
' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>

<div id="divMeisaiMain" class="divMeisaiMain">
<form name="frmMeisai" id="idFrmMeisai">
	<div id="divPageButtons">
	<table style="width:500px;">
		<tr>
			<td width="40px" class="cell_right">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
				 onclick="asPageMove(this);" />
			</td>
			<td width="40px">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
				 onclick="asPageMove(this);" />
			</td>
			<td width="130px" class="cell_right">
				<select id="selPage" class="selNum4" onchange="asPageMove(this);" style="vertical-align:middle;">
				<%	For xIdx = 1 To xPageMax %>
					<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
				<%	Next %>
				</select>
				/<% = xPageMax %>ページ
			</td>
			<td width="50px" class="cell_left">
				（<% = xRcdCount %>件）
			</td>
			<td width="40px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
				 onclick="asPageMove(this);" />
			</td>
			<td width="40px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
				 onclick="asPageMove(this);" />
			</td>
			<td width="140px" class="cell_right">
				表示件数
				<select id="selMeisai_MaxCount" class="selNum3" onchange="onChange_MaxCount(this.value);">
				<% For xIdx = 0 To UBound(aparrMaxCount) %>
					<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
				<% Next %>
				</select>	件
			</td>
		</tr>
	</table>

	<input type="hidden" id="hidMaxCount"      			value="<% = apintMaxCount %>" />
	<input type="hidden" id="hidRcdNumber"     			value="<% = aplngRcdNumber %>" />
	<input type="hidden" id="hidPageMax"       			value="<% = xPageMax %>" />
	<input type="hidden" id="hidHaisouPatternCdF"      	value="<% = aplngHaisouPatternCdF %>" />
	<input type="hidden" id="hidHaisouPatternCdT"     	value="<% = aplngHaisouPatternCdT %>" />
	<input type="hidden" id="hidHaisouPatternName"     	value="<% = apstrHaisouPatternName %>" />
	</div>

	<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
		<colgroup>
			<col width="100px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header cell_center">
				コード
			</td>
			<td class="cell_header cell_center">
				配送パターン名称
			</td>
		</tr>
		<%
		for xIdx = 0 to ubound(apListTbl, 2)%>
			<tr>
				<td class="cell_field cell_right">
					<a  href="javascript:asOpenPopupMeisaiTestLayer('<%= apListTbl(P_CON_HAISOU_PATTERN_CD,xIdx)%>','<%= apListTbl(P_CON_HAISOU_PATTERN_NAME,xIdx)%>');"><%= apListTbl(P_CON_HAISOU_PATTERN_CD,xIdx)%></a>
				</td>
				<td class="cell_field cell_left">
					<a  href="javascript:asOpenPopupMeisaiTestLayer('<%= apListTbl(P_CON_HAISOU_PATTERN_CD,xIdx)%>','<%= apListTbl(P_CON_HAISOU_PATTERN_NAME,xIdx)%>');"><%= apListTbl(P_CON_HAISOU_PATTERN_NAME,xIdx)%></a>
				</td>
			</tr>
		<%NEXT%>
	</table>
</form>
</div>
<%
End Sub
%>
