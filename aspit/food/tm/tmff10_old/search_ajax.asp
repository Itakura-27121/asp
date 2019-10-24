<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="search_js.asp"-->
<%
'************************************************************************
'*  ファイル名　: search_ajax.asp
'*  機能概要　　: 検索結果画面表示
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%

	Call asSeachMain()

	If aplngErrorCd = 0 Then
		Call asMakeHtml_SearchResult()
	Else
		Call asMakeHtml_Error()
	End If


Sub asSeachMain()

Dim objBASP

	'セッションチェック
	If Not cfSessionCheck_t Then Exit Sub

	'DB接続
	If Not(cfConnectDatabase()) Then
		aplngErrorCd = 99
		Exit Sub
	End If

	'エラーCD初期化
	aplngErrorCd = 0

	'値設定
	aplngKigyoCode = CLng(Session("wk_ComCD"))	'企業CD

	'検索部
	Set objBASP = Server.CreateObject("BASP21")
	apstrSearchDispMaxCnt = Trim(CStr(Request("DispMaxCnt")))				'表示件数
	apstrSearchCdFrom     = Trim(CStr(Request("CodeFrom")))					'パターンCD(From)
	apstrSearchCdTo       = Trim(CStr(Request("CodeTo")))					'パターンCD(To)
	apstrSearchCdType     = Trim(CStr(Request("CodeType")))					'0:値指定/1:範囲指定
	apstrSearchPatternNm  = objBASP.Base64(Trim(CStr(Request("Name"))), 5)	'パターン名称
	apstrSearchNmType     = Trim(CStr(Request("NameType")))					'0:曖昧/1:完全一致/2:前方一致/3:後方一致
	apstrSearchTime       = Trim(CStr(Request("Time")))						'時間[hh:mm]
	apstrSearchHoukou     = Trim(CStr(Request("Houkou")))					'検索方向
	apstrSearchRcdNumber  = Trim(CStr(Request("RcdNumber")))				'レコードナンバー
	Set objBASP = Nothing


	'データ取得
	Call afGetSearchPatternData()

	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Function afGetSearchPatternData()
'************************************************************************
'*  関数名　　: Function afGetSearchPatternData() 
'*  機能概要　: シフトパターンデータを取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetSearchPatternData = False

	xSql = ""
	xSql = xSql & " SELECT ﾊﾟﾀｰﾝCD,ﾊﾟﾀｰﾝ名称,開始時刻,終了時刻 "
	xSql = xSql & "   FROM M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCode
	If apstrSearchCdFrom <> "" Then
		xSql = xSql & "    AND ﾊﾟﾀｰﾝCD >= " & apstrSearchCdFrom
	End If
	If apstrSearchCdTo <> "" Then
		xSql = xSql & "    AND ﾊﾟﾀｰﾝCD <= " & apstrSearchCdTo
	End If
	If apstrSearchPatternNm <> "" Then
		Select Case CStr(apstrSearchNmType)
			Case "0"
				xSql = xSql & "    AND ﾊﾟﾀｰﾝ名称 LIKE " & "'%" & apstrSearchPatternNm & "%'"
			Case "1"
				xSql = xSql & "    AND ﾊﾟﾀｰﾝ名称 = " & "'" & apstrSearchPatternNm & "'"
			Case "2"
				xSql = xSql & "    AND ﾊﾟﾀｰﾝ名称 LIKE " & "'" & apstrSearchPatternNm & "%'"
			Case "3"
				xSql = xSql & "    AND ﾊﾟﾀｰﾝ名称 LIKE " & "'%" & apstrSearchPatternNm & "'"
		End Select
	End If
	If apstrSearchTime <> "" Then
		xSql = xSql & "    AND "
		xSql = xSql & "       (CASE WHEN 開始時刻 < 終了時刻 "
		xSql = xSql & "             THEN (CASE WHEN 開始時刻 <= '" &  apstrSearchTime & "' AND 終了時刻 >= '" &  apstrSearchTime & "' THEN 'OK' ELSE 'NG' END)"
		xSql = xSql & "             ELSE (CASE WHEN 開始時刻 > '" &  apstrSearchTime & "' AND 終了時刻 < '" &  apstrSearchTime & "' THEN 'NG' ELSE 'OK' END)"
		xSql = xSql & "        END) = 'OK'"
	End If
	xSql = xSql & " ORDER BY ﾊﾟﾀｰﾝCD"
	'検索データの取得
	apstrSearchResultFlg = cfMkSearchTbl(xSql, apstrSearchHoukou, CInt(apstrSearchDispMaxCnt), apstrSearchRcdNumber, aplngSearchResultCnt, apstrSearchResultData, False)
	Select Case apstrSearchResultFlg
		Case SQL_NG
		'DBエラー時の処理
			Call csOutputLogTxt(err.number, "afGetSearchPatternData(search_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			aplngErrorCd = P_CON_ERR_DB_ERROR	'DBｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'データ無し処理
			aplngErrorCd = P_CON_ERR_DATA_NONE	'データ無し
			Exit Function
		Case Else
		'HTML文作成

	End Select

	afGetSearchPatternData = True

End Function
%>

<%
Sub asMakeHtml_SearchResult()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_SearchResult() 
'*  機能概要　: 検索結果シフトパターンデータを表示
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xIdx
	
	' 現在ページ
	xPage = apstrSearchRcdNumber/CInt(apstrSearchDispMaxCnt)+1
	' 総ページ数
	xPageMax = (aplngSearchResultCnt + CInt(apstrSearchDispMaxCnt) - 1) \ CInt(apstrSearchDispMaxCnt)

	'ボタン表示非表示制御
	If apstrSearchResultFlg = BUTTON_BACK Or apstrSearchResultFlg = BUTTON_BOTH Then
		xVisibleBtnPrev = ""
	Else
		xVisibleBtnPrev = "img_hidden"
	End If
	If apstrSearchResultFlg = BUTTON_NEXT Or apstrSearchResultFlg = BUTTON_BOTH Then
		xVisibleBtnNext = ""
	Else
		xVisibleBtnNext = "img_hidden"
	End If
%>
<div id="divSearchResult">
	<%'ナビゲーション %>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="sub_cell_header" valign="middle">
			<table width="100%" style="color: white">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="100px" class="common_search_cell_title">検　索　結　果</td>
				<td width="10px" class="common_search_cell_title">&nbsp;</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSearchPrev" alt="前のデータ" class="img_button <%=xVisibleBtnPrev%>"
					 onclick="asSearchBegin(2, <%=apstrSearchRcdNumber%>)" />
				</td>
				<td class="common_search_cell_title">
					件数   <strong><%= aplngSearchResultCnt %></strong>件（
					<select size="1" id="selSearchPage" onchange="asMovePage('<%=apstrSearchDispMaxCnt%>', this.value)" style="width: 45px">
<%					For xIdx = 1 To xPageMax %>
						<option value="<%= xIdx %>" <%If xIdx = xPage Then Response.Write "selected"%> ><%= xIdx %></option>
<%					Next %>
					</select>
					 / <% = xPageMax %>頁 ）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchNext" alt="次のデータ" class="img_button <%=xVisibleBtnNext%>"
					 onclick="asSearchBegin(1, <%=apstrSearchRcdNumber%>)" />
				</td>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>

	<%'明細 %>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="80px" />
		<col width="*"/>
		<col width="120px" />
	</colgroup>
	<tr>
		<td class="sub_cell_header cell_center">パターンCD</td>
		<td class="sub_cell_header cell_center">パ　タ　ー　ン　名　称</td>
		<td class="sub_cell_header cell_center">パターン時刻</td>
	</tr>
	</table>

	<div style="width: 597px; height:345px; overflow:auto; padding:0; margin-left:10px; text-align:left;">
		<table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0">
		<colgroup>
			<col width="80px" />
			<col width="*"/>
			<col width="120px" />
		</colgroup>
<%	For xIdx = 0 To UBound(apstrSearchResultData, 2)%>
		<tr>
			<td class="sub_cell_field cell_right">
				<a href="javascript:asSelectCode('<%= apstrSearchResultData(0,xIdx) %>');"><%= apstrSearchResultData(0,xIdx) %></a>
			</td>
			<td class="sub_cell_field">
				<a href="javascript:asSelectCode('<%= apstrSearchResultData(0,xIdx) %>');"><%= apstrSearchResultData(1,xIdx) %></a>
			</td>
			<td class="sub_cell_field cell_center">
				<%= apstrSearchResultData(2,xIdx) %>～<%= apstrSearchResultData(3,xIdx) %>
			</td>
		</tr>
<%	Next%>
		</table>
	</div>
</div>
<%
End Sub
%>