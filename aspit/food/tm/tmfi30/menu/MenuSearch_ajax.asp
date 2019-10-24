<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
'************************************************************************
'*  ファイル名	: MenuSearch_Ajax.asp
'*  機能概要	: メニューマルチ選択の検索処理を行う
'*  備考		: 
'*  更新履歴	: Rev 12.5.25 新規作成 by 佐藤
'************************************************************************
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xCnt
	Dim xstrMode			'動作モード(0:通常、1:ｼﾞｰ、2:ｻﾞｰ、3:SVR)
	Dim xblnFlagMultiple	'マルチ選択フラグ
	Dim xstrLogonKigyoCd	'ﾛｸﾞｵﾝ企業CD
	Dim xstrLogonId			'ﾛｸﾞｵﾝID
	Dim xstrKitenDay		'基点日
	Dim xstrCodeFrom		'検索条件 - メニューCD From
	Dim xstrCodeTo			'検索条件 - メニューCD To
	Dim xstrName			'検索条件 - メニュー名称
	Dim xstrSelKigyoCd		'画面情報 - 選択企業CD
	Dim xstrSelTenpoCd		'画面情報 - 選択店舗CD
	Dim xResult
	Dim xMenuTbl()
	Dim xintDispMaxCnt
	Dim xintKensakuHoukou
	Dim xintStartNum
	Dim xSearchMenuCount	'検索結果メニュー件数
	Dim xNotInMenuCd		'親画面に表示しているメニューCD
	Dim xstrTenpoTankaFlg
	Dim xTableName
	Dim xMenuBumonCd
	Dim xstrStartDay
	Dim xstrEndDay
	Dim xChkMenuCd
	Dim xArrMenuCd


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
	xstrSelTenpoCd   = Trim(CStr(Request("SelTenpoCd")))
	xstrLogonKigyoCd  = Trim(CStr(Request("LogonKigyoCd")))
	xstrLogonId       = Trim(CStr(Request("LogonId")))
	xstrName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xintDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xintKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xintStartNum      = CInt(Trim(CStr(Request("StartNum"))))
	xstrStartDay      = Trim(CStr(Request("StartDay")))
	xstrEndDay        = Trim(CStr(Request("EndDay")))
	xstrCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xstrCodeTo        = Trim(CStr(Request("CodeTo")))

	Set objBASP = Nothing

	xNotInMenuCd      = Trim(CStr(Request("NotInMenuCd")))
	xArrMenuCd		  = Split(xNotInMenuCd, ",")
	
	
	xMenuBumonCd      = Trim(CStr(Request("MenuBumonCd")))
	If Request("hidChkMenuCd") <> "" Then
		xChkMenuCd     = Split(Trim(CStr(Request("hidChkMenuCd"))),",")
	End If
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT COUNT(企業CD)"
	xSql = xSql & " FROM"
	xSql = xSql & " M_店舗ﾒﾆｭｰ"
	xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
	xSql = xSql & " AND 店舗CD = " & xstrSelTenpoCd
	'xSql = xSql & " AND 予約日 <= '" & xstrStartDay & "'"
	'xSql = xSql & " AND 終了日 > '" & xstrEndDay & "'"
	xSql = xSql & " AND NOT (予約日 > '" & xstrEndDay & "'"
	xSql = xSql & " OR       終了日 < '" & xstrStartDay & "')"
	
	'SQL実行
	Select Case cfGetSearchData(xSql, xCnt, True)
	Case SQL_NG
   		Call csOutputLogTxt(err.number, "(MenuBumonSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
   		Response.End()
	End Select
	
	'抽出SQL作成
	If xCnt > 0 Then
		xSql = ""
		xSql = xSql & "SELECT ﾒﾆｭｰCD,"
		xSql = xSql & " CASE WHEN 新予約日 <= '" & xstrStartDay & "' THEN"
		xSql = xSql & " 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END"
		xSql = xSql & " FROM M_店舗ﾒﾆｭｰ"
		xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & " AND 店舗CD = " & xstrSelTenpoCd
	Else
		xSql = ""
		xSql = xSql & "SELECT ﾒﾆｭｰCD,"
		xSql = xSql & " CASE WHEN 新予約日 <= '" & xstrStartDay & "' THEN"
		xSql = xSql & " 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END"
		xSql = xSql & " FROM M_ﾒﾆｭｰ"
		xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & " AND 業態CD = "
		xSql = xSql & " (SELECT 業態CD "
		xSql = xSql & "  FROM M_店舗 WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & " AND 店舗CD = " & xstrSelTenpoCd & ")"
	End If
	'xSql = xSql & " AND 予約日 <= '" & xstrStartDay & "'"
	'xSql = xSql & " AND 終了日 > '" & xstrEndDay & "'"
	xSql = xSql & " AND NOT (予約日 > '" & xstrEndDay & "'"
	xSql = xSql & " OR       終了日 < '" & xstrStartDay & "')"
	If xMenuBumonCd <> "0" Then
		xSql = xSql & "   AND ﾒﾆｭｰ部門CD = " & xMenuBumonCd
	End If
	
	if (xstrCodeFrom <> "") then
		xSql = xSql & "   AND ﾒﾆｭｰCD >= '" & xstrCodeFrom & "'"
	end if
		
	if (xstrCodeTo <> "") then
		xSql = xSql & "   AND ﾒﾆｭｰCD <= '" & xstrCodeTo & "'"
	end if
	
	
	If xNotInMenuCd <> "" Then
		xSql = xSql & "   AND ﾒﾆｭｰCD NOT IN ( "
		
 		for xIdx = 0 to UBound(xArrMenuCd)
			if (xIdx = 0) then
				xSql = xSql & "'" & xArrMenuCd(xIdx) & "'"
			else
			    xSql = xSql & ",'" & xArrMenuCd(xIdx) & "'"
			end if
		next 	
	
		xSql = xSql & " )"
	End If
	
	
	If xstrName <> "" Then
		xSql = xSql & "   AND ﾒﾆｭｰ名称 Like '%" & xstrName & "%'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " ﾒﾆｭｰCD"
	
	'SQL実行
	xResult = cfMkSearchTbl(xSql, xintKensakuHoukou, xintDispMaxCnt, xintStartNum, xSearchMenuCount, xMenuTbl, True)
	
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
			Call csOutputLogTxt(err.number, "(MenuSearch_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")	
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
'*  更新履歴	: Rev 12.5.25 新規作成 by 佐藤
'************************************************************************
	Dim xIdx
	Dim xIdy
	Dim xCurrentPage
	Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xintStartNum)/CInt(xintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchMenuCount + xintDispMaxCnt - 1) \ xintDispMaxCnt
	
%>
<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="afExecuteMenuSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="afExecuteMenuSearch(1, <%= xintStartNum%>);">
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
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button" onclick="afMenuMultiSelectCheckBox_AllCheck();">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button" onclick="afMenuMultiSelectCheckBox_AllCheckOff();">
	</td>
<tr>
<table>

<%'明細部%>
<table id="idMenuSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><%= xSearchMenuCount%></strong>件（
		<select size="1" onchange="afExecuteMenuSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="5%"></td>
	<td class="common_search_cell_header" width="25%">メニューCD</td>
	<td class="common_search_cell_header" width="*">メニュー名</td>
</tr>
<%For xIdx = 0 To UBound(xMenuTbl, 2)%>
<tr>
	<td class="common_search_cell_field">
		<input type="checkbox" id="menuChkBox<%=xIdx%>" value="<%= xMenuTbl(0, xIdx)%>:<%= xMenuTbl(1, xIdx)%>"
		<% If Request("hidChkMenuCd") <> "" Then 
		       For xIdy = 0 To Ubound(xChkMenuCd)
		           If CStr(xChkMenuCd(xIdy)) = CStr(xMenuTbl(0, xIdx)) Then
		               Response.Write("checked")
		               Exit For
		           End If
		       Next
		   End If %>>
	</td>
	<td class="common_search_cell_field" style="text-align:right;">
		<%= xMenuTbl(0, xIdx)%>
	</td>
	<td class="common_search_cell_field">
		<%= xMenuTbl(1, xIdx)%>
	</td>
</tr>
<%Next%>
</table>
<script language="javascript">
<!--
	$("#idBtnMenuHanei").show();
-->
</script>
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
'*  更新履歴	: Rev 12.5.25 新規作成 by 佐藤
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
<script language="javascript">
<!--
	$("#idBtnMenuHanei").hide();
-->
</script>
<%
End Sub
%>
