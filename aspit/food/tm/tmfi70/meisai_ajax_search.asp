<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tmfi70/const.asp"-->
<!--#INCLUDE FILE="../tmfi70/default_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名	: meisai_ajax_search.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************

	'■変数宣言
	
	'--- 検索条件で選択
	Dim apstrSelKigyo				'企業CD
	Dim apstrSelTenpo				'店舗CD
	Dim apstrSelBumon				'部門CD
	Dim apstrSelDaibunrui			'大分類CD
	Dim apstrSelChubunrui			'中分類CD
	Dim apstrSelKamoku1				'選択前科目CD
	Dim apstrSelKamoku2				'選択後科目CD
	Dim apstrHyojiKensu				'表示件数
	Dim apstrHyojiJyun				'表示順
	Dim apstrHoukou					'ページ方向[初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)]
	Dim apstrRcdNumber				'検索開始レコード位置
	Dim apstrResultFlg				'検索結果
	
	Dim apintMeisai_MeisaiCnt		'明細件数
	Dim aparrMeisai_MeisaiList()	'明細リスト
	
	Dim aparrSelectData
	
'On Error Resume Next
	
	'POSTされた値を取得
	apstrLogName       = cfRequestToCStr("strLogName")
	apstrSelKigyo      = cfRequestToCStr("hidSelKigyo")
	apstrSelTenpo      = cfRequestToCStr("hidSelTenpo")
	apstrSelBumon      = cfRequestToCStr("hidSelBumon")
	apstrSelDaibunrui  = cfRequestToCStr("hidSelDaibunrui")
	apstrSelChubunrui  = cfRequestToCStr("hidSelChubunrui")
	apstrSelKamoku1    = cfRequestToCStr("hidSelKamoku1")
	apstrSelKamoku2    = cfRequestToCStr("hidSelKamoku2")
	apstrHyojiKensu    = cfRequestToCStr("hidHyojiKensu")
	apstrHyojiJyun     = cfRequestToCStr("hidHyojiJyun")
	
	apstrHoukou        = Trim(CStr(Request("hidHoukou")))
	If apstrHoukou = "" Then
		apstrHoukou = "0"
	End If
	apstrRcdNumber     = Trim(CStr(Request("hidRcdNumber")))
	If apstrRcdNumber = "" Then
		apstrRcdNumber = "0"
	End If
	
	
	'--------------------------------------------------
	' セッションチェック
	'--------------------------------------------------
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
	' データ取得処理実行
	'--------------------------------------------------
	'エラーコードクリア	
	apintDefault_ErrCd = 0
	
	'SQL実行
	Call asCreateSql_Meisai
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------
	Response.Clear()
	Select Case apintDefault_ErrCd
	Case SQL_SUCCESS
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		'明細表示
		Call asCreateHtml_Meisai
	Case SQL_DATA_NONE
		'データなし
		Response.Write("data_none")
	Case SQL_NG
		'エラー
		Response.Write("err")
	End Select
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xIdx
	Dim xstrSelected		'表示件数選択文字列("SELECTED")
	Dim xstrSelectKey		'対象行のキー項目(カンマ区切り)
	Dim xblnNextBtn			'次ページボタン制御用
	Dim xblnBackBtn			'前ページボタン制御用
	Dim xintMaxPage			'最大ページ数
	Dim xNowPage			'現在ページ
	Dim xarrHyojiKensu()	'表示件数

	'ページ判定処理
	Select Case apstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xblnNextBtn="display:none;"
		xblnBackBtn="display:none;"
	Case BUTTON_BACK
	'最後のページのときの処理
		xblnNextBtn="display:none;"
		xblnBackBtn=""
	Case BUTTON_BOTH
	'途中のページのときの処理
		xblnNextBtn=""
		xblnBackBtn=""
	Case BUTTON_NEXT
	'最初のページのときの処理
		xblnNextBtn=""
		xblnBackBtn="display:none;"
	End Select
	
	'ページ数を取得
	xintMaxPage = cfRoundNumberFormat(0, apintMeisai_MeisaiCnt / CInt(apstrHyojiKensu))
	xNowPage = CLng(apstrRcdNumber / CInt(apstrHyojiKensu) + 1)
	
	Redim xarrHyojiKensu(6)
	xarrHyojiKensu(0) = "5"
	xarrHyojiKensu(1) = "10"
	xarrHyojiKensu(2) = "15"
	xarrHyojiKensu(3) = "20"
	xarrHyojiKensu(4) = "25"
	xarrHyojiKensu(5) = "50"
	xarrHyojiKensu(6) = "100"
%>
<br>
<table style="width:1000px;">
	<colgroup>
		<col width="400px">
		<col width="45px">
		<col width="45px">
		<col width="120px">
		<col width="50px">
		<col width="45px">
		<col width="45px">
		<col width="100px">
		<col width="70px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_left">&nbsp;</td>
		<td class="cell_left">
			<img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPage" alt="先頭ページに戻る" style="<%=xblnBackBtn%>">
		</td>
		<td class="cell_left">
			<img src="<%= G_CON_IMG_BTN_PAGE_PREV %>" class="img_button" name="imgPrevPage" alt="前ページに戻る" style="<%=xblnBackBtn%>">
		</td>
		<td class="cell_center">
			<select id="selPage" name="selPage" class="selNum3" onchange="asjMoveSelPage('1', '<%=apstrHyojiKensu%>', this.value);">
<%
				For xIdx = 1 To xintMaxPage
					xstrSelected = ""
					If xIdx = CLng(xNowPage) Then	
						xstrSelected = "selected"
					End If
%>			
					<option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
<%
				Next
%>			
			</select> / <%=xintMaxPage%>ページ
			<td class="cell_left">&nbsp;（<%=apintMeisai_MeisaiCnt%>件）</td>
		</td>
		<td class="cell_right">
			<img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPage" alt="次ページに進む" style="<%=xblnNextBtn%>">
		</td>
		<td class="cell_right">
			<img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPage" alt="最終ページに進む" style="<%=xblnNextBtn%>">
		</td>
		<td>&nbsp;
		</td>
		<td class="cell_right">
			表示件数&nbsp;
		</td>
		<td class="cell_right">
			<select id="selKensu" name="selHyojiKensu" class="selNum3" onchange="asjSetHyojiKensu(this.value);asjMoveSelPage('0', this.value, '0');">
<%
				For xIdx = 0 To Ubound(xarrHyojiKensu)
					xstrSelected = ""
					If CInt(apstrHyojiKensu) = CInt(xarrHyojiKensu(xIdx)) Then
						xstrSelected = "selected"
					End If
%>
					<option value="<%=xarrHyojiKensu(xIdx)%>" <%=xstrSelected%>><%=xarrHyojiKensu(xIdx)%></option>
<%
				Next
%>
			</select>&nbsp;件
		</td>
	</tr>
</table>

<table width="1500px" class="tbl_radius tbl_shadow tbl_center">
	<colgroup>
		<col width="45px">
		<col width="200px">
		<col width="45px">
		<col width="130px">
		<col width="45px">
		<col width="130px">
		<col width="45px">
		<col width="130px">
		<col width="45px">
		<col width="130px">
		<col width="45px">
		<col width="130px">
		<col width="50px">
		<col width="50px">
	</colgroup>
	<!-- タイトル部 -->
	<tr>
		<td class="cell_header cell_center" colspan="2">
			店舗
		</td>
		<td class="cell_header cell_center" colspan="2">
			部門
		</td>
	    <td class="cell_header cell_center" colspan="2">
	      　大分類
	    </td>
	    <td class="cell_header cell_center" colspan="2">
	      　中分類
	    </td>
	    <td class="cell_header cell_center" colspan="2">
	      　変換前科目
	    </td>
	    <td class="cell_header cell_center" colspan="2">
	      　変換後科目
	    </td>
	    <td class="cell_header cell_center" rowspan="2">
	      　設定
	    </td>
	    <td class="cell_header cell_center" rowspan="2">
	      　削除
	    </td>
	</tr>
	<tr>
		<td class="cell_header cell_center">
			CD
		</td>
		<td class="cell_header cell_center">
			名称
		</td>
		<td class="cell_header cell_center">
			CD
		</td>
		<td class="cell_header cell_center">
			名称
		</td>
		<td class="cell_header cell_center">
			CD
		</td>
		<td class="cell_header cell_center">
			名称
		</td>
		<td class="cell_header cell_center">
			CD
		</td>
		<td class="cell_header cell_center">
			名称
		</td>
		<td class="cell_header cell_center">
			CD
		</td>
		<td class="cell_header cell_center">
			名称
		</td>
		<td class="cell_header cell_center">
			CD
		</td>
		<td class="cell_header cell_center">
			名称
		</td>
	</tr>
<%
	For xIdx = 0 To Ubound(aparrMeisai_MeisaiList, 2)
		'引き継ぎ用文字列を作成(企業CD＋店舗CD＋部門CD＋大分類CD＋中分類CD＋変換後科目CD)
		xstrSelectKey = apstrSelKigyo & "," & _
		                aparrMeisai_MeisaiList(P_CON_COL_TENPO_CD, xIdx) & "," & _
						aparrMeisai_MeisaiList(P_CON_COL_BUMON_CD, xIdx) & "," & _
						aparrMeisai_MeisaiList(P_CON_COL_DAIBUNRUI_CD, xIdx) & "," & _
						aparrMeisai_MeisaiList(P_CON_COL_CHUBUNRUI_CD, xIdx) & "," & _
						aparrMeisai_MeisaiList(P_CON_COL_KAMOKU2_CD, xIdx)
%>
		<tr>
			<td class="cell_field cell_right">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_TENPO_CD, xIdx)%>
			</td>
			<td class="cell_field cell_left">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_TENPO_NAME, xIdx)%>
			</td>
			<td class="cell_field cell_right">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_BUMON_CD, xIdx)%>
			</td>
			<td class="cell_field cell_left">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_BUMON_NAME, xIdx)%>
			</td>
			<td class="cell_field cell_right">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_DAIBUNRUI_CD, xIdx)%>
			</td>
			<td class="cell_field cell_left">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_DAIBUNRUI_NAME, xIdx)%>
			</td>
			<td class="cell_field cell_right">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_CHUBUNRUI_CD, xIdx)%>
			</td>
			<td class="cell_field cell_left">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_CHUBUNRUI_NAME, xIdx)%>
			</td>
			<td class="cell_field cell_right">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_KAMOKU1_CD, xIdx)%>
			</td>
			<td class="cell_field cell_left">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_KAMOKU1_NAME, xIdx)%>
			</td>
			<td class="cell_field cell_right">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_KAMOKU2_CD, xIdx)%>
			</td>
			<td class="cell_field cell_left">
			   <%=aparrMeisai_MeisaiList(P_CON_COL_KAMOKU2_NAME, xIdx)%>
			</td>
			<td class="cell_field cell_center">
			   <img src="<% = G_CON_IMG_BTN_PDF_SETTEI %>" name="imgSet" alt="設定" 
			        class="img_right img_button"
					  onclick="asjSetCd('<%=xstrSelectKey%>','<%= aparrMeisai_MeisaiList(P_CON_COL_DAIBUNRUI_CD, xIdx) %>');
					           asjLayerShow('<%=P_CON_LAYER_MODE_UPDATE%>');">
			</td>
			<td class="cell_field cell_center">
			   <img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" name="imgDelete" alt="削除" 
			        class="img_right img_button"
					onclick="asjSetCd('<%=xstrSelectKey%>','<%= aparrMeisai_MeisaiList(P_CON_COL_DAIBUNRUI_CD, xIdx) %>');">
			</td>
		</tr>
<%
	Next
%>
</table>

<input type="hidden" name="hidHyojiKensu"    value="<%= apstrHyojiKensu%>">
<input type="hidden" name="hidHoukou"        value="<%= apstrHoukou%>">
<input type="hidden" name="hidRcdNumber"     value="<%= apstrRcdNumber%>">
<input type="hidden" name="hidMaxpage"       value="<%= xintMaxPage%>">
<input type="hidden" name="hidKeyCd">
<input type="hidden" name="hidSelDaiBunrui">
<input type="hidden" name="hidSelKigyo"      value="<%= apstrSelKigyo%>">
<input type="hidden" name="hidKessanDay"     value="<%= apstrKitenDay%>">

<%
End Sub
%>

<%
Sub asCreateSql_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateSql_Meisai() 
'*  機能概要    : 明細表示画面のSQLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "           M_科目変換設定.店舗CD "
	xSql = xSql & "          ,CASE WHEN M_科目変換設定.店舗CD = 0 THEN "
	xSql = xSql & "                     '全店舗' "
	xSql = xSql & "                ELSE M_店舗.店舗名称 "
	xSql = xSql & "           END AS 店舗名称 "
	xSql = xSql & "          ,M_科目変換設定.部門CD "
	xSql = xSql & "          ,CASE WHEN M_科目変換設定.店舗CD = 0 THEN "
	xSql = xSql & "                     M_部門_全店舗.部門名称 "
	xSql = xSql & "                ELSE M_部門.部門名称 "
	xSql = xSql & "           END AS 部門名称 "
	xSql = xSql & "          ,M_科目変換設定.大分類CD "
	xSql = xSql & "          ,M_大分類.大分類名称 "
	xSql = xSql & "          ,M_科目変換設定.中分類CD "
	xSql = xSql & "          ,CASE WHEN M_科目変換設定.中分類CD = 0 THEN "
	xSql = xSql & "                     '全中分類' "
	xSql = xSql & "                ELSE M_中分類.中分類名称 "
	xSql = xSql & "           END AS 中分類名称 "
	xSql = xSql & "          ,変換前科目.科目CD AS 変換前科目CD "
	xSql = xSql & "          ,変換前科目.科目名称 AS 変換前科目名称 "
	xSql = xSql & "          ,M_科目変換設定.変換後科目CD "
	xSql = xSql & "          ,M_科目.科目名称 AS 変換後科目名称 "
	xSql = xSql & "      FROM "
	xSql = xSql & "           M_科目変換設定 "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_店舗 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_店舗.企業CD "
	xSql = xSql & "           AND M_科目変換設定.店舗CD       = M_店舗.店舗CD "

	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           (SELECT "
	xSql = xSql & "                   企業CD "
	xSql = xSql & "                  ,部門CD "
	xSql = xSql & "                  ,MAX(部門名称) AS 部門名称 "
	xSql = xSql & "              FROM M_部門 " 
	xSql = xSql & "             WHERE M_部門.企業CD = ? "
	Call xParameterList.AddNumeric(apstrSelKigyo, 8, 0)
	xSql = xSql & "          GROUP BY "
	xSql = xSql & "                   企業CD "
	xSql = xSql & "                  ,部門CD "

	xSql = xSql & "           ) "
	xSql = xSql & "           M_部門_全店舗 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_部門_全店舗.企業CD "
	xSql = xSql & "           AND M_科目変換設定.部門CD       = M_部門_全店舗.部門CD "
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_部門 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_部門.企業CD "
	xSql = xSql & "           AND M_科目変換設定.店舗CD       = M_部門.店舗CD "
	xSql = xSql & "           AND M_科目変換設定.部門CD       = M_部門.部門CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_大分類 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_大分類.企業CD "
	xSql = xSql & "           AND M_科目変換設定.大分類CD     = M_大分類.大分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_中分類 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_中分類.企業CD "
	xSql = xSql & "           AND M_科目変換設定.大分類CD     = M_中分類.大分類CD "
	xSql = xSql & "           AND M_科目変換設定.中分類CD     = M_中分類.中分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           (    SELECT "
	xSql = xSql & "                       M_大分類.企業CD "
	xSql = xSql & "                      ,M_大分類.大分類CD "
	xSql = xSql & "                      ,M_科目.科目CD "
	xSql = xSql & "                      ,M_科目.科目名称 "
	xSql = xSql & "                  FROM "
	xSql = xSql & "                         M_大分類 "
	xSql = xSql & "               LEFT JOIN "
	xSql = xSql & "                         M_科目 "
	xSql = xSql & "                      ON "
	xSql = xSql & "                             M_大分類.企業CD = M_科目.企業CD "
	xSql = xSql & "                         AND M_大分類.科目CD = M_科目.科目CD "
	xSql = xSql & "           ) 変換前科目   "	
	xSql = xSql & "        ON     M_科目変換設定.企業CD   = 変換前科目.企業CD "
	xSql = xSql & "           AND M_科目変換設定.大分類CD = 変換前科目.大分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_科目 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_科目.企業CD "
	xSql = xSql & "           AND M_科目変換設定.変換後科目CD = M_科目.科目CD "

	xSql = xSql & "     WHERE M_科目変換設定.企業CD = ?"
	Call xParameterList.AddNumeric(apstrSelKigyo, 8, 0)
	
	'店舗
	If InStr(1, apstrSelTenpo, P_CON_NO_SELECT) = 0 Then
		Call asCreate_Param(apstrSelTenpo)
		xSql = xSql & "       AND M_科目変換設定.店舗CD IN ("
		For xIdx = 0 To Ubound(aparrSelectData)
			If xIdx <> 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
		Next
		xSql = xSql & " ) "
		For xIdx = 0 To Ubound(aparrSelectData)
			Call xParameterList.AddNumeric(aparrSelectData(xIdx), 4, 0)
		Next
	End If
	'部門
	If InStr(1, apstrSelBumon, P_CON_NO_SELECT) = 0 Then
		Call asCreate_Param(apstrSelBumon)
		xSql = xSql & "       AND M_科目変換設定.部門CD IN ("
		For xIdx = 0 To Ubound(aparrSelectData)
			If xIdx <> 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
		Next
		xSql = xSql & " ) "
		For xIdx = 0 To Ubound(aparrSelectData)
			Call xParameterList.AddNumeric(aparrSelectData(xIdx), 4, 0)
		Next
	End If
	'大分類
	If InStr(1, apstrSelDaibunrui, P_CON_NO_SELECT) = 0 Then
		Call asCreate_Param(apstrSelDaibunrui)
		xSql = xSql & "       AND M_科目変換設定.大分類CD IN ("
		For xIdx = 0 To Ubound(aparrSelectData)
			If xIdx <> 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
		Next
		xSql = xSql & " ) "
		For xIdx = 0 To Ubound(aparrSelectData)
			Call xParameterList.AddNumeric(aparrSelectData(xIdx), 4, 0)
		Next
	End If
	'中分類
	If InStr(1, apstrSelChubunrui, P_CON_NO_SELECT) = 0 Then
		Call asCreate_Param(apstrSelChubunrui)
		xSql = xSql & "       AND M_科目変換設定.中分類CD IN ("
		For xIdx = 0 To Ubound(aparrSelectData)
			If xIdx <> 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
		Next
		xSql = xSql & " ) "
		For xIdx = 0 To Ubound(aparrSelectData)
			Call xParameterList.AddNumeric(aparrSelectData(xIdx), 4, 0)
		Next
	End If
	'科目
	If InStr(1, apstrSelKamoku1, P_CON_NO_SELECT) = 0 Then
		Call asCreate_Param(apstrSelKamoku1)
		xSql = xSql & "       AND M_大分類.科目CD IN ("
		For xIdx = 0 To Ubound(aparrSelectData)
			If xIdx <> 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
		Next
		xSql = xSql & " ) "
		For xIdx = 0 To Ubound(aparrSelectData)
			Call xParameterList.AddNumeric(aparrSelectData(xIdx), 4, 0)
		Next
	End If
	'変換後科目
	If InStr(1, apstrSelKamoku2, P_CON_NO_SELECT) = 0 Then
		Call asCreate_Param(apstrSelKamoku2)
		xSql = xSql & "       AND M_科目変換設定.変換後科目CD IN ("
		For xIdx = 0 To Ubound(aparrSelectData)
			If xIdx <> 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
		Next
		xSql = xSql & " ) "
		For xIdx = 0 To Ubound(aparrSelectData)
			Call xParameterList.AddNumeric(aparrSelectData(xIdx), 4, 0)
		Next
	End If

	'並び替え
	If CInt(apstrHyojiJyun) = P_CON_MEISAI_NONE_HENKAN Then
		'部門、店舗、大分類、中分類
		xSql = xSql & " ORDER BY "
		xSql = xSql & "          M_科目変換設定.部門CD "
		xSql = xSql & "         ,M_科目変換設定.店舗CD "
		xSql = xSql & "         ,M_科目変換設定.大分類CD "
		xSql = xSql & "         ,M_科目変換設定.中分類CD "
	Else
		'変換前科目、部門、店舗、大分類、中分類
		xSql = xSql & " ORDER BY "
		xSql = xSql & "          変換前科目CD "
		xSql = xSql & "         ,M_科目変換設定.部門CD "
		xSql = xSql & "         ,M_科目変換設定.店舗CD "
		xSql = xSql & "         ,M_科目変換設定.大分類CD "
		xSql = xSql & "         ,M_科目変換設定.中分類CD "
	End If

	'SQL実行
	apstrResultFlg = cfMkSearchTbl_Param(xSql, xParameterList, _
										 apstrHoukou, apstrHyojiKensu, apstrRcdNumber, _
										 apintMeisai_MeisaiCnt, aparrMeisai_MeisaiList, _
										 "asCreateSql_Meisai(meisai_ajax_search.asp)",apstrLogName ,apblnConst_DebugMode)
	Select Case apstrResultFlg
		Case SQL_DATA_NONE
			apintDefault_ErrCd = SQL_DATA_NONE
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
			Exit Sub
	End Select

End Sub
%>

<%
Sub asCreate_Param(vStrMoji)
'************************************************************************
'*  関数名      : Sub asCreate_Param() 
'*  機能概要    : パラメータ作成
'*  引数        : vStrMoji:対象文字列
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xRetMoji
	
	If IsArray(aparrSelectData) Then
		Erase aparrSelectData
	End If

	If InStr(1, vStrMoji, ",") > 0 Then
		aparrSelectData = Split(vStrMoji, ",")
	Else
		Redim aparrSelectData(0)
		aparrSelectData(0) = vStrMoji
	End If

End Sub
%>
