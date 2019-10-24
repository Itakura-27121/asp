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
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf080/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
	'■変数宣言
	Dim apintResult				'SQLの結果を返す
	Dim apListTbl()				'SQL,SELECTの結果が格納される配列
	
	Dim apintKamokuCdF			'科目コードFROM
	Dim apintKamokuCdT			'科目コードTO
	Dim apstrKamokuNm			'科目名称
	
	Dim apintRcdCount			'検索結果全レコード数	
	Dim apintPageHoukou			'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	Dim apintMaxCount			'1ページ最大表示件数
	Dim aplngRcdNumber			'レコード位置

    Dim apintShukeiNashiCd     '集計なし科目CD

	Dim objBASP
	
	
	'POSTされた値を取得
On Error Resume Next
	Set objBASP 			= Server.CreateObject("BASP21")
	apstrLogName     		= cfRequestToCStr("strLogName")						'ログイン企業コード
	apstrKamokuNm			= cfRequestToCStrWithBASP("hidKamokuNm", objBASP)	'科目名
	apintKamokuCdF 			= cfRequestToCInt("hidKamokuCdF",0)					'科目コードFROM
	apintKamokuCdT 			= cfRequestToCInt("hidKamokuCdT",9999)				'科目コードTO
	apintPageHoukou        	= cfRequestToCInt("intPageHoukou", 0)				'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	apintMaxCount 	= cfRequestToCInt("OnePageKensu",0)							'1ページ最大表示件数
	aplngRcdNumber	= cfRequestToCInt("lngRcdNumber", 0)						'レコード位置
	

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
	'　明細表示
	'----------------------------------------------	        

	If Not(afMeisai_Hyouji()) Then      '明細表示データ作成
	    Call asSetErrResult()	
	End If
	
	'集計なし科目CDの最小値を取得
    Call afGetShukeinashiKamokuCd()
	
	
	Response.Clear()
	Call asCreateHtml_Meisai_Search()

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
%>

<%
Sub asSetErrResult()
'************************************************************************
'*  関数名　　: asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.9.11 新規作成 by安田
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
%>	


<%
function afMeisai_Hyouji()
'************************************************************************
'*  関数名      : function afMeisai_Hyouji()
'*  機能概要    : 明細表示
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfMkSearchTbl_Paramの戻り値
'*              : (SQL_NG,SQL_DATA_NONE,SQL_DATA_DEL(他ユーザにより削除等),
'*              : BUTTON_NONE:成功(ボタン表示無し),BUTTON_NEXT:成功(次ページボタン要),
'*              : BUTTON_BACK:成功(戻ページボタン要),BUTTON_BOTH:成功(次戻ページボタン要)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afMeisai_Hyouji = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 科目CD "
   	xSql = xSql & "		,科目名称 "
   	xSql = xSql & "		,1 As 順番1 " 
   	xSql = xSql & "		,科目CD As 順番2 " 
   	xSql = xSql & "		,0 As 順番3 " 
   	xSql = xSql & "FROM M_科目 "
	xSql = xSql & "WHERE M_科目.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "AND( M_科目.科目CD >= ? "
		Call xParameterList.AddNumeric(apintKamokuCdF, 4, 0)
	xSql = xSql & "		and M_科目.科目CD <= ? ) "
		Call xParameterList.AddNumeric(apintKamokuCdT, 4, 0)
	xSql = xSql & "AND (M_科目.集計区分 = 1) "
	'◆科目名称指定あり
	If (apstrKamokuNm <> "") Then
		xSql = xSql & " AND (M_科目.科目名称 like ? ) "
		Call xParameterList.AddVarchar("%" & apstrKamokuNm & "%", 52)
	End If
	
   	xSql = xSql & "UNION "
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 科目CD "
   	xSql = xSql & "		,科目名称 "
   	xSql = xSql & "		,1 As 順番1 " 
   	xSql = xSql & "		,集計科目CD As 順番2 " 
   	xSql = xSql & "		,科目CD As 順番3 " 
   	xSql = xSql & "FROM M_科目 "
	xSql = xSql & "WHERE EXISTS( "
	xSql = xSql & "				SELECT 'X' "
	xSql = xSql & "				FROM M_科目 WM "
	xSql = xSql & "				WHERE M_科目.企業CD = WM.企業CD "
	xSql = xSql & "				AND M_科目.集計科目CD = WM.科目CD "
	xSql = xSql & "				AND WM.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "				AND (WM.集計区分 = 1) "

	xSql = xSql & " ) "
	
	xSql = xSql & "				AND( M_科目.科目CD >= ? "
		Call xParameterList.AddNumeric(apintKamokuCdF, 4, 0)
	xSql = xSql & "					and M_科目.科目CD <= ? ) "
		Call xParameterList.AddNumeric(apintKamokuCdT, 4, 0)

	'◆科目名称指定あり
	If (apstrKamokuNm <> "") Then
		xSql = xSql & " AND (M_科目.科目名称 like ? ) "
		Call xParameterList.AddVarchar("%" & apstrKamokuNm & "%", 52)
	End If	
	
	xSql = xSql & "UNION "
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 M_科目.科目CD "
   	xSql = xSql & "		,M_科目.科目名称 "
   	xSql = xSql & "		,2 As 順番1 " 
   	xSql = xSql & "		,0 As 順番2 " 
   	xSql = xSql & "		,科目CD As 順番3 " 
   	xSql = xSql & "FROM M_科目 "
	xSql = xSql & "WHERE M_科目.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "AND( M_科目.科目CD >= ? "
		Call xParameterList.AddNumeric(apintKamokuCdF, 4, 0)
	xSql = xSql & "		and M_科目.科目CD <= ? ) "
		Call xParameterList.AddNumeric(apintKamokuCdT, 4, 0)
	xSql = xSql & "AND (M_科目.集計科目CD = 0) "
	xSql = xSql & "AND (M_科目.集計区分 <> 1) "
	'◆科目名称指定あり
	If (apstrKamokuNm <> "") Then
		xSql = xSql & " AND (M_科目.科目名称 like ? ) "
		Call xParameterList.AddVarchar("%" & apstrKamokuNm & "%", 52)
	End If
	
	xSql = xSql & "ORDER BY  順番1 "
	xSql = xSql & "			,順番2 "
	xSql = xSql & "			,順番3"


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
Sub afGetShukeinashiKamokuCd()
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 集計なし科目CDの最小値を取得
'*  引数　　　: 集計なし科目CDの最小値
'*  備考　　　:
'*  更新履歴　: Rev 14.5.22 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xintResult

    
    '集計なし科目CDの最小値を取得
	Set xParameterList = New ParameterList

   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 Top 1 科目CD "
   	xSql = xSql & "FROM M_科目 "
	xSql = xSql & "WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "AND( 科目CD >= ? "
		Call xParameterList.AddNumeric(apintKamokuCdF, 4, 0)
	xSql = xSql & "		and 科目CD <= ? ) "
		Call xParameterList.AddNumeric(apintKamokuCdT, 4, 0)
	xSql = xSql & "AND (集計科目CD = 0) "
	xSql = xSql & "AND (集計区分 <> 1) "
	
	'◆科目名称指定あり
	If (apstrKamokuNm <> "") Then
		xSql = xSql & " AND (科目名称 like ? ) "
		Call xParameterList.AddVarchar("%" & apstrKamokuNm & "%", 52)
	End If	

	xSql = xSql & "ORDER BY 科目CD"
		
	xintResult = cfGetSearchData_Param(xSql, xParameterList, apintShukeiNashiCd, "afGetShukeinashiKamokuCd(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	

End Sub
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
	Dim xintCount
	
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
			</select>
			件
		</td>
	</tr>
	</table>

	<input type="hidden" id="hidMaxCount"      value="<% = apintMaxCount %>" />
	<input type="hidden" id="hidRcdNumber"     value="<% = aplngRcdNumber %>" />
	<input type="hidden" id="hidPageMax"       value="<% = xPageMax %>" />
	<input type="hidden" id="hidapintKamokuCdF"      value="<% = apintKamokuCdF %>" />
	<input type="hidden" id="hidapintKamokuCdT"     value="<% = apintKamokuCdT %>" />
	<input type="hidden" id="hidapintKamokuNm"     value="<% = apstrKamokuNm %>" />
	
</div>

<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
<colgroup>
	<col width="150px">
	<col width="*">
</colgroup>
<tr>
	<td class="cell_header cell_center">
		コード
	</td>
	<td class="cell_header cell_center">
		科目名称
	</td>
</tr>
<%
xintCount = 0
for xIdx = 0 to ubound(apListTbl, 2)%>
    <%If (cint(apintShukeiNashiCd) = cint(apListTbl(P_CON_COL_KAMOKU_CD,xIdx))) Then%>
        <!-- ダミーの集計なし科目行 -->
	    <tr>
		    <td class="cell_header3 sub_cell_header3 cell_left cell_left" colspan="2">
			    集計科目なし
		    </td>
	    </tr>
    <%End If%>        
    

	<%If clng(apListTbl(P_CON_COL_KAI_KAMOKU,xIdx)) = 0 then%>
	    <!-- 集計科目 -->
		<tr>
			<td class="cell_header3 sub_cell_header3 cell_left" colspan="2">
				<a  href="javascript:asOpenPopupMeisaiTestLayer('<%= apListTbl(P_CON_COL_KAMOKU_CD,xIdx)%>');">（集計科目）<%= apListTbl(P_CON_COL_KAMOKU_CD,xIdx)%></a>&nbsp;
				<a  href="javascript:asOpenPopupMeisaiTestLayer('<%= apListTbl(P_CON_COL_KAMOKU_CD,xIdx)%>');"><%= apListTbl(P_CON_COL_KAMOKU_Nm,xIdx)%></a>
			</td>
		</tr>
	<%Else%>
	    <!-- 通常科目 -->
		<tr>
			<td class="cell_field cell_right">
				<a  href="javascript:asOpenPopupMeisaiTestLayer('<%= apListTbl(P_CON_COL_KAMOKU_CD,xIdx)%>');"><%= apListTbl(P_CON_COL_KAMOKU_CD,xIdx)%></a>
			</td>
			<td class="cell_field cell_left">
				<a  href="javascript:asOpenPopupMeisaiTestLayer('<%= apListTbl(P_CON_COL_KAMOKU_CD,xIdx)%>');"><%= apListTbl(P_CON_COL_KAMOKU_Nm,xIdx)%></a>
			</td>
		</tr>
	<%End If%>
	
<%NEXT%>
</table>
</form>
</div>
表示順：集計科目コード、科目コード
<%
End Sub
%>
