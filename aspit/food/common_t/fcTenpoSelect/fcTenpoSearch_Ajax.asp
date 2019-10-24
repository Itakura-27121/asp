<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: fcTenpoSearch_Ajax.asp
'*  版数		: 001
'*  機能概要	: 店舗マルチ選択の検索処理を行う
'*  備考		:
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xstrMode			'動作モード(0:通常、1:ｼﾞｰ、2:ｻﾞｰ、3:SVR)
	Dim xblnFlagMultiple	'マルチ選択フラグ
	Dim xstrLogonKigyoCd	'ﾛｸﾞｵﾝ企業CD
	Dim xstrLogonId			'ﾛｸﾞｵﾝID
	Dim xstrKitenDay		'基点日
	Dim xstrTenpoKbn		'店舗区分
	Dim xstrCodeFrom		'検索条件 - 店舗CD From
	Dim xstrCodeTo			'検索条件 - 店舗CD To
	Dim xstrName			'検索条件 - 店舗名称
	Dim xstrSelKigyoCd		'画面情報 - 選択企業CD
	Dim xstrSelectedVal		'画面情報 - 選択店舗の表示順番号
	Dim xResult
	Dim xTempTbl()
	Dim xintDispMaxCnt
	Dim xintKensakuHoukou
	Dim xintStartNum
	Dim xSearchTenpoCount	'検索結果店舗件数
	
	
On Error Resume Next
	
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrMode          = Trim(CStr(Request("Mode")))
	xstrSelKigyoCd    = Trim(CStr(Request("SelKigyoCd")))
	xstrLogonKigyoCd  = Trim(CStr(Request("LogonKigyoCd")))
	xstrLogonId       = Trim(CStr(Request("LogonId")))
	xstrKitenDay      = Trim(CStr(Request("KintnDay")))
	xstrTenpoKbn      = Trim(CStr(Request("hidTenpoKbn")))
	xstrCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xstrCodeTo        = Trim(CStr(Request("CodeTo")))
	xstrName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xintDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xintKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xintStartNum      = CInt(Trim(CStr(Request("StartNum"))))
	xblnFlagMultiple  = (Trim(CStr(Request("FlagMultiple"))) = "true")
	xstrSelectedVal   = "," & Trim(CStr(Request("SelectedVal"))) & ","
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "9999"
	End If
	Set objBASP = Nothing
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示企業CD"
	xSql = xSql & "     , 表示店舗CD"
	xSql = xSql & "     , 表示名称"
	xSql = xSql & "     , 表示順"
	Select Case xstrMode
		Case "0"
			xSql = xSql & "  FROM MT_店舗選択表示"
		Case "1"
			xSql = xSql & "  FROM MT_店舗選択表示_See"
		Case "2"
			xSql = xSql & "  FROM MT_店舗選択表示_Sor"
		Case "3"
			xSql = xSql & "  FROM MT_店舗選択表示_Svr"
	End Select
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xstrMode = "3" Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
	End If
	xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
	If xstrSelKigyoCd <> "0" Then
		xSql = xSql & "   AND 表示企業CD = " & xstrSelKigyoCd
	End If
	Select Case xstrTenpoKbn
		Case "0" '店舗
			xSql = xSql & "   AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "   AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "   AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "   AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "   AND 表示店舗区分 = 2"
	End Select
	xSql = xSql & "   AND 表示店舗CD >= " & xstrCodeFrom
	xSql = xSql & "   AND 表示店舗CD <= " & xstrCodeTo
	If xstrName <> "" Then
		xSql = xSql & "   AND 表示名称 Like '%" & xstrName & "%'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	'SQL実行
	xResult = cfMkSearchTbl(xSql, xintKensakuHoukou, xintDispMaxCnt, xintStartNum, xSearchTenpoCount, xTempTbl, True)
	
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
			Call csOutputLogTxt(err.number, "(fcTenpoSearch_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")	
			Call asCreateMessageHtml(2)
		Case Else
			If xblnFlagMultiple Then
				'店舗セレクトボックスが複数選択の場合
				Call asCreateMultipleMeisaiHtml()
			Else
				Call asCreateMeisaiHtml()
			End If
	End Select
	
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
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xCurrentPage
	Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xintStartNum)/CInt(xintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchTenpoCount + xintDispMaxCnt - 1) \ xintDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch(1, <%= xintStartNum%>);">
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
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button" onclick="cfTenpoMultiSelectCheckBox_AllCheck();">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button" onclick="cfTenpoMultiSelectCheckBox_AllCheckOff();">
	</td>
<tr>
<table>

<%'明細部%>
<table id="idTenpoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><%= xSearchTenpoCount%></strong>件（
		<select size="1" onchange="cfExecuteTenpoSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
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
		<%If InStr(xstrSelectedVal, "," & xTempTbl(3, xIdx) & ",") <> 0 Then%>
		<input type="checkbox" value="<%= xTempTbl(3, xIdx)%>" onchange="cfOnChangeTenpoMultiSelectCheckBox(this);" checked />
		<%Else%>
		<input type="checkbox" value="<%= xTempTbl(3, xIdx)%>" onchange="cfOnChangeTenpoMultiSelectCheckBox(this);" />
		<%End If%>
	</td>
	<td class="common_search_cell_field" style="text-align:right;">
		<%= xTempTbl(1, xIdx)%>
	</td>
	<td class="common_search_cell_field">
		<%= xTempTbl(2, xIdx)%>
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
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xCurrentPage
	Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xintStartNum)/CInt(xintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchTenpoCount + xintDispMaxCnt - 1) \ xintDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch(1, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idTenpoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= xSearchTenpoCount%></strong>件（
		<select size="1" onchange="cfExecuteTenpoSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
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
		<a href="javascript:void(0);" onclick="cfOnClickSelectedTenpoLink(<%= xTempTbl(3, xIdx)%>);">
			<%= xTempTbl(1, xIdx)%>
		</a>
	</td>
	<td class="common_search_cell_field">
		<a href="javascript:void(0);" onclick="cfOnClickSelectedTenpoLink(<%= xTempTbl(3, xIdx)%>);">
			<%= xTempTbl(2, xIdx)%>
		</a>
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
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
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
<table align="center" width="100%">
<tr>
	<td align="center"><font color="red"><%= xMsg%><font></td>
</tr>
</table>
<%
End Sub
%>
