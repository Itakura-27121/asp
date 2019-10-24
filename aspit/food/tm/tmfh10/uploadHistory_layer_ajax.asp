<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfh10/const.asp"-->
<!--#INCLUDE FILE="../tmfh10/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadHistory_layer_ajax.asp
'*  機能概要    : アップロード履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim apstrShoriId
	Dim aparrHistoryTbl()	'履歴リスト配列
	Dim apintHistoryCnt		'履歴リスト件数
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("strLogName")
	apstrShoriId		= cfRequestToCStr("strShoriId")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' 履歴取得処理
	'--------------------------------------------------
	If afGetHistory(aparrHistoryTbl, apintHistoryCnt) Then
		If apintHistoryCnt > 0 Then
			'アップロード履歴画面表示
			Call asCreateHistoryHtml
		Else
			Call asCreateMessageHtml("アップロード履歴はありません。")
		End If
	Else
		Call asCreateMessageHtml(MSG_ERR001)
	End If
	
Function afGetHistory(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetHistory
'*  機能概要    : 履歴取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetHistory = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 100"
	xSql = xSql & " [処理ID]"			'0
	xSql = xSql & ",[実行日時]"			'1
	xSql = xSql & ",[実行ﾕｰｻﾞID]"		'2
	xSql = xSql & ",[仕入先CD]"			'3
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"		'4
	xSql = xSql & ",[対象件数]"			'5
	xSql = xSql & ",[処理件数]"			'6
	xSql = xSql & ",[ｴﾗｰ件数]"			'7
	xSql = xSql & ",[処理対象ﾌｧｲﾙ名]"	'8
	xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"	'9
	xSql = xSql & ",ISNULL([ｴﾗｰﾌｧｲﾙ名], '') AS ｴﾗｰﾌｧｲﾙ名"
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_登録申請_仕入先ユーザ_取引営業所] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY [実行日時] DESC"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetHistory(uploadHistory_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		afGetHistory = True
	Case Else
		'SQL_SUCCESS
		afGetHistory = True
	End Select
	Set xParameterList = Nothing
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Function

Sub asCreateHistoryHtml()
'************************************************************************
'*  関数名      : Sub asCreateHistoryHtml()
'*  機能概要    : アップロード履歴画面のHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
Dim xReloadFlg
Dim xExistBackup
Dim xExistError
Dim xDownloadBackup
Dim xDownloadError
Dim xStatus
Dim xIdx
	
	xReloadFlg = False
	If apstrShoriId <> "0" Then
		For xIdx = 0 To ubound(aparrHistoryTbl,2)
			If CStr(aparrHistoryTbl(0, xIdx)) = apstrShoriId Then
				If CInt(aparrHistoryTbl(4, xIdx)) < 100 Then
					xReloadFlg = True
				End If
			End If
		Next
	End If
	
'レイヤ内HTMLを作成
Response.Clear()
%>
<div class="right">直近<% = apintHistoryCnt %>件分を表示</div>
<br>
<table class="tbl_radius tbl_shadow tbl_border">
<colgroup>
	<col width="130px">
	<col width="130px">
	<col width="75px">
	<col width="90px">
	<col width="95px">
	<col width="95px">
	<col width="100px">
	<col width="70px">
</colgroup>
<tr>
	<td class="sub_cell_header cell_center" nowrap>ULﾌｧｲﾙ</td>
	<td class="sub_cell_header cell_center" nowrap>実行日時</td>
	<td class="sub_cell_header cell_center" nowrap>実行ﾕｰｻﾞID</td>
	<td class="sub_cell_header cell_center" nowrap>処理ｽﾃｰﾀｽ</td>
	<td class="sub_cell_header cell_center" nowrap>対象営業所件数</td>
	<td class="sub_cell_header cell_center" nowrap>処理営業所件数</td>
	<td class="sub_cell_header cell_center" nowrap>ｴﾗｰ営業所件数</td>
	<td class="sub_cell_header cell_center" nowrap>ｴﾗｰ情報</td>
</tr>
<% For xIdx = 0 To UBound(aparrHistoryTbl, 2)
	xStatus = cfTryCInt(aparrHistoryTbl(4, xIdx), 0)
	xExistBackup = (aparrHistoryTbl(9, xIdx) <> "")
	xExistError = (xStatus > 100) And (aparrHistoryTbl(10, xIdx) <> "")
	xDownloadBackup = "asDownloadFile(" & aparrHistoryTbl(0, xIdx) & ", 1);"
	xDownloadError = "asDownloadFile(" & aparrHistoryTbl(0, xIdx) & ", 2);"
%>
<tr>
	<td class="sub_cell_field cell_center" nowrap>
		<% If xExistBackup Then %>
		<span class="forLinkText" onclick="<% = xDownloadBackup %>"><% = aparrHistoryTbl(8, xIdx) %></span>
		<% Else %>
		<% = aparrHistoryTbl(8, xIdx) %>
		<% End If %>
	</td>
	<td class="sub_cell_field cell_center" nowrap><% = aparrHistoryTbl(1, xIdx) %></td>
	<td class="sub_cell_field cell_center" nowrap><% = aparrHistoryTbl(2, xIdx) %></td>
	<td class="sub_cell_field cell_center" nowrap><% = afGetStatusName(xStatus) %></td>
	<td class="sub_cell_field cell_right" nowrap><% = cfIIf(xStatus < 100, "&nbsp;", aparrHistoryTbl(5, xIdx)) %></td>
	<td class="sub_cell_field cell_right" nowrap><% = cfIIf(xStatus < 100, "&nbsp;", aparrHistoryTbl(6, xIdx)) %></td>
	<td class="sub_cell_field cell_right" nowrap><% = cfIIf(xStatus < 100, "&nbsp;", aparrHistoryTbl(7, xIdx)) %></td>
	<td class="sub_cell_field cell_center" nowrap>
		<% If xExistError Then %>
		<img src="<% = G_CON_IMG_BTN_FILE %>" name="imgFileObRegistResult" class="img_button" alt="ｴﾗｰ情報" title="ｴﾗｰ情報"
		 onclick="<% = xDownloadError %>">
		<% Else %>
		&nbsp;
		<% End If %>
	</td>
</tr>
<% Next %>
</table>
<% If xReloadFlg Then %>
<input type="hidden" id="hidUploadHistoryLayer_ReloadShoriId" value="<% = apstrShoriId %>" />
<% Else %>
<input type="hidden" id="hidUploadHistoryLayer_ReloadShoriId" value="0" />
<% End If %>
<%'ファイルダウンロード用フォーム%>
<form name="frmUploadHistoryLayer_DownloadFile" action="uploadHistory_downloadFile.asp" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName"	value="<% = apstrLogName %>" />
	<input type="hidden" name="hidShoriId"	id="hidUploadHistoryLayer_DownloadFile_ShoriId" />
	<input type="hidden" name="hidFileType"	id="hidUploadHistoryLayer_DownloadFile_FileType" />
</form>
<%
End Sub

Sub asCreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateMessageHtml()
'*  機能概要    : メッセージ表示HTMLを作成する
'*  引数        : ByVal vMessage : メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'レイヤ内HTMLを作成
Response.Clear()
%>
<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<%
		Response.Write(vMessage)
		%>
	</td>
</tr>
</table>
<input type="hidden" id="hidUploadHistoryLayer_ReloadShoriId" value="0" />
<%
End Sub


Function afGetStatusName(ByVal vintStatus)
'************************************************************************
'*  関数名      : Function afGetStatusName()
'*  機能概要    : 処理ｽﾃｰﾀｽの名称を返却する
'*  引数        : ByVal vintStatus : 処理ｽﾃｰﾀｽ
'*  戻り値      : 処理ｽﾃｰﾀｽの名称
'*  備考        : 
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	If vintStatus < 100 Then
		afGetStatusName = "<span style='color:blue'>処理中(" & vintStatus & "/5)</span>"
	Else
		Select Case vintStatus
		Case 100
			afGetStatusName = "正常終了"
		Case 101
			afGetStatusName = "<span style='color:red'>ｴﾗｰﾃﾞｰﾀあり</span>"
		Case 102
			afGetStatusName = "<span style='color:red'>ﾌｫｰﾏｯﾄｴﾗｰ</span>"
		Case Else
			afGetStatusName = "<span style='color:red'>異常終了</span>"
		End Select
	End If
	
End Function
%>

