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
'*  ファイル名	: TenpoCopySakiSecondSearch_Ajax.asp
'*  機能概要	: 店舗マルチ選択の検索処理を行う(２重目の複写元用)
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 by 井上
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

	Dim xstrTenpoTankaFlg

	Dim xstrCopyMotoSettingMode
	Dim xstrCopyMotoSelTenpo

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
	
	xstrTenpoTankaFlg= Trim(CStr(Request("hidTenpoTankaFlg")))

	xstrCopyMotoSettingMode = Trim(CStr(Request("hidCopyMotoSettingMode")))
	xstrCopyMotoSelTenpo    = Trim(CStr(Request("hidCopyMotoSelTenpo")))

	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示企業CD"
	xSql = xSql & "     , 表示店舗CD"
	xSql = xSql & "     , 表示名称"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "  FROM MT_店舗選択表示 WITH(NOLOCK)"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
	xSql = xSql & "   AND 表示店舗CD >= " & xstrCodeFrom
	xSql = xSql & "   AND 表示店舗CD <= " & xstrCodeTo
	If xstrName <> "" Then
		xSql = xSql & "   AND 表示名称 Like '%" & xstrName & "%'"
	End If
	IF xstrCopyMotoSettingMode = "3" Then
		xSql = xSql & "   AND 表示順 <> '" & xstrCopyMotoSelTenpo & "'"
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
			Call csOutputLogTxt(err.number, "(TenpoCopySakiSecondSearch_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Call asCreateMessageHtml(2)
		Case Else
			Call asCreateMultipleMeisaiHtml()
	End Select

End Sub
%>

<%
Sub asCreateMultipleMeisaiHtml()
'************************************************************************
'*  関数名		: Sub asCreateMultipleMeisaiHtml()
'*  機能概要	: 複数選択用明細HTMLを出力
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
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
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteTenpoCopySakiSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteTenpoCopySakiSearch(1, <%= xintStartNum%>);">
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
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button" onclick="cfTenpoCopySakiMultiSelectCheckBox_AllCheck();">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button" onclick="cfTenpoCopySakiMultiSelectCheckBox_AllCheckOff();">
	</td>
<tr>
<table>

<%'明細部%>
<table id="idTenpoCopySakiSecondSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><%= xSearchTenpoCount%></strong>件（
		<select size="1" onchange="cfExecuteTenpoCopySakiSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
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
		<input type="checkbox" value="<%= xTempTbl(3, xIdx)%>" onclick="cfOnChangeTenpoCopySakiMultiSelectCheckBox(this);" checked>
		<%Else%>
		<input type="checkbox" value="<%= xTempTbl(3, xIdx)%>" onclick="cfOnChangeTenpoCopySakiMultiSelectCheckBox(this);">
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
Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*  関数名		: Sub asCreateMessageHtml()
'*  機能概要	: メッセージ表示HTMLを出力
'*  引数		: xMsgCode ： メッセージコード
'*  備考		:
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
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
