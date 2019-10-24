<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->
<%
'************************************************************************
'*  ファイル名	: fcCK_KigyoSearch_Ajax.asp
'*  版数		: 001
'*  機能概要	: FCｻﾞｰ選択の検索処理を行う
'*  備考		: 
'*  更新履歴	: Rev 11.11.11 新規作成 By 高木
'************************************************************************
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xstrMode			'動作モード(0:通常、1:ｼﾞｰ、2:ｻﾞｰ、3:SVR)
	Dim xblnFlagMultiple	'マルチ選択フラグ
	Dim xstrLogonKigyoCd	'ﾛｸﾞｵﾝ企業CD
	Dim xstrLogonTenpoCd	'ﾛｸﾞｵﾝ店舗CD
	Dim xstrLogonId			'ﾛｸﾞｵﾝID
	Dim xstrKitenDay		'基点日
	Dim xstrKigyoKbn		'企業区分
	Dim xstrTenpoKbn		'店舗区分
	Dim xstrCodeFrom		'検索条件 - FCｻﾞｰ企業CD From
	Dim xstrCodeTo			'検索条件 - FCｻﾞｰ企業CD To
	Dim xstrName			'検索条件 - FCｻﾞｰ名称
	Dim xstrSelKigyoCd		'画面情報 - 選択企業CD
	Dim xstrSelectedVal		'画面情報 - 選択FCｻﾞｰ企業CD
	Dim xResult
	Dim xTempTbl()
	Dim xintDispMaxCnt
	Dim xintKensakuHoukou
	Dim xintStartNum
	Dim xSearchCK_KigyoCount	'検索結果FCｻﾞｰ件数
	
	Dim xstrTenpoTankaFlg
	Dim xstrWK_SelectedVal
	Dim xstrSelectedVal_2

	Call asMain()


Sub asMain()

On Error Resume Next


	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t_Select) Then
		Exit Sub
	End If

	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrMode          = Trim(CStr(Request("Mode")))
	xstrSelKigyoCd    = Trim(CStr(Request("SelKigyoCd")))
	xstrLogonKigyoCd  = Trim(CStr(Request("LogonKigyoCd")))
	xstrLogonTenpoCd  = Trim(CStr(Request("LogonTenpoCd")))
	xstrLogonId       = Trim(CStr(Request("LogonId")))
	xstrKitenDay      = Trim(CStr(Request("KintnDay")))
	xstrKigyoKbn      = Trim(CStr(Request("hidKigyoKbn")))
	xstrTenpoKbn	  = Trim(CStr(Request("hidTenpoKbn")))
	xstrCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xstrCodeTo        = Trim(CStr(Request("CodeTo")))
	xstrName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xintDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xintKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xintStartNum      = CInt(Trim(CStr(Request("StartNum"))))
	xblnFlagMultiple  = (Trim(CStr(Request("FlagMultiple"))) = "true")

	xstrSelectedVal_2 = ""
	xstrWK_SelectedVal   = Split(Trim(CStr(Request("SelectedVal"))),",")
	For xIdx = 0 to Ubound(xstrWK_SelectedVal)
		xstrSelectedVal_2 = xstrSelectedVal_2 & "," & Clng(right(xstrWK_SelectedVal(xIdx),8)) & "," 
	Next
	xstrSelectedVal   = xstrSelectedVal_2

	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "99999999"
	End If
	Set objBASP = Nothing

	xstrTenpoTankaFlg= Trim(CStr(Request("hidTenpoTankaFlg")))


	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT M_取引設定.企業CD"
	If xstrMode = "2" Then
		xSql = xSql & "     , CASE WHEN M_取引設定.企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "            THEN '(自企業)' ELSE M_企業.企業略称 END AS 企業略称"
	Else
		xSql = xSql & "     , M_企業.企業略称"
	End If
	xSql = xSql & "  FROM M_取引設定"
	xSql = xSql & " INNER JOIN M_企業"
	xSql = xSql & "    ON M_取引設定.企業CD = M_企業.企業CD"
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸"
	xSql = xSql & "    ON M_取引設定.企業CD = M_食材在庫情報_卸.企業CD"
	xSql = xSql & "   AND M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD"

	xSql = xSql & " WHERE M_取引設定.仕入先CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND M_取引設定.卸在庫管理使用区分 = 1"
	xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql & "   AND M_企業.企業CD >= " & xstrCodeFrom
	xSql = xSql & "   AND M_企業.企業CD <= " & xstrCodeTo
	If xstrName <> "" Then
		xSql = xSql & "   AND M_企業.企業略称 Like '%" & xstrName & "%'"
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & "		  M_取引設定.企業CD"
	If xstrMode = "2" Then
		xSql = xSql & "     , CASE WHEN M_取引設定.企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "            THEN '(自企業)' ELSE M_企業.企業略称 END AS 企業略称"
	Else
		xSql = xSql & "     , M_企業.企業略称"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "		  M_取引設定.企業CD"

	'SQL実行
	xResult = cfMkSearchTbl(xSql, xintKensakuHoukou, xintDispMaxCnt, xintStartNum, xSearchCK_KigyoCount, xTempTbl, True)
	
	'結果出力
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case xResult
		Case SQL_DATA_NONE
			Call asCreateMessageHtml(0)
		Case SQL_DATA_DEL
			Call asCreateMessageHtml(1)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(CK_KigyoSearch_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "CK_KigyoSelect")	
			Call asCreateMessageHtml(2)
		Case Else
			If xblnFlagMultiple Then
				'FCｻﾞｰセレクトボックスが複数選択の場合
				Call asCreateMultipleMeisaiHtml()
			Else
				Call asCreateMeisaiHtml()
			End If
	End Select

End Sub
%>


<%
Sub asCreateMultipleMeisaiHtml()
'************************************************************************
'*  関数名		: Sub asCreateMultipleMeisaiHtml()
'*  版数		: 001
'*  機能概要	: 複数選択用明細HTMLを出力
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: Rev 11.11.11 新規作成 By 高木
'************************************************************************
	Dim xIdx
	Dim xCurrentPage
	Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xintStartNum)/CInt(xintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchCK_KigyoCount + xintDispMaxCnt - 1) \ xintDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteCK_KigyoSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteCK_KigyoSearch(1, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button" onclick="cfCK_KigyoMultiSelectCheckBox_AllCheck();">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button" onclick="cfCK_KigyoMultiSelectCheckBox_AllCheckOff();">
	</td>
<tr>
<table>

<%'明細部%>
<table id="idCK_KigyoSecondSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><%= xSearchCK_KigyoCount%></strong>件（
		<select size="1" onchange="cfExecuteCK_KigyoSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="5%"></td>
	<td class="common_search_cell_header" width="15%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
</tr>
<%For xIdx = 0 To UBound(xTempTbl, 2)%>
<tr>
	<td class="common_search_cell_field">
		<%If InStr(xstrSelectedVal, "," & xTempTbl(0, xIdx) & ",") <> 0 Then%>
		<input type="checkbox" value="<%= xTempTbl(0, xIdx)%>" onclick="cfOnChangeCK_KigyoMultiSelectCheckBox(this);" checked>
		<%Else%>
		<input type="checkbox" value="<%= xTempTbl(0, xIdx)%>" onclick="cfOnChangeCK_KigyoMultiSelectCheckBox(this);">
		<%End If%>
	</td>
	<td class="common_search_cell_field" style="text-align:right;">
		<%= xTempTbl(0, xIdx)%>
	</td>
	<td class="common_search_cell_field">
		<%= xTempTbl(1, xIdx)%>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub
%>

<%
Sub asCreateMeisaiHtml()
'************************************************************************
'*  関数名		: Sub asCreateMeisaiHtml()
'*  版数		: 001
'*  機能概要	: 明細HTMLを出力
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: Rev 11.11.11 新規作成 By 高木
'************************************************************************
	Dim xIdx
	Dim xCurrentPage
	Dim xMaxPage

	' 現在ページ
	xCurrentPage = CInt(xintStartNum)/CInt(xintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchCK_KigyoCount + xintDispMaxCnt - 1) \ xintDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteCK_KigyoSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteCK_KigyoSearch(1, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idCK_KigyoSecondSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= xSearchCK_KigyoCount%></strong>件（
		<select size="1" onchange="cfExecuteCK_KigyoSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
</tr>
<%For xIdx = 0 To UBound(xTempTbl, 2)%>
<tr>
	<td class="common_search_cell_field" style="text-align:right;">
		<span class="forLinkText" 
			onclick="cfOnClickSelectedCK_KigyoLink('<%= xTempTbl(0, xIdx) %>');">
			<%= xTempTbl(0, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field">
		<span class="forLinkText" 
			onclick="cfOnClickSelectedCK_KigyoLink('<%= xTempTbl(0, xIdx) %>');">
			<%= xTempTbl(1, xIdx)%>
		</span>
	</td>
</tr>
<%Next%>
</table>
<%

End Sub
%>



<%
Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*  関数名		: Sub asCreateMessageHtml()
'*  版数		: 001
'*  機能概要	: メッセージ表示HTMLを出力
'*  引数		: xMsgCode ： メッセージコード
'*  備考		:
'*  更新履歴	: Rev 11.11.11 新規作成 By 高木
'************************************************************************
	Dim xMsg
	
	Select Case xMsgCode
		Case 0
			xMsg = "検索データはありませんでした"
		Case 1
			xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case 2
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
	
	
%>
<br>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><font color="red"><%= xMsg%><font></td>
</tr>
</table>
<br>
<%
End Sub
%>
