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
<!--#INCLUDE FILE="../tnf090/default_const.asp"-->
<!--#INCLUDE FILE="../tnf090/default_dim.asp"-->

<%
'************************************************************************
'*  ファイル名  : uploadHistory_layer_ajax.asp
'*  機能概要    : アップロード履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	'■変数宣言
	Dim apstrShoriId
	Dim aparrHistoryTbl()	'履歴リスト配列
	Dim apintHistoryCnt		'履歴リスト件数
	Dim apstrSystemDate

	'POSTされた値を取得
	agstrLogName		= cfRequestToCStr("strLogName")
	apstrShoriId		= cfRequestToCStr("strShoriId")
    apstrSystemDate     = cfSetDatetime()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
	
	'--------------------------------------------------
	' 履歴取得処理
	'--------------------------------------------------
	If afGetHistory(aparrHistoryTbl, apintHistoryCnt) Then
		If apintHistoryCnt > 0 Then
			'アップロード履歴画面表示
			Call asCreateHistoryHtml
		Else
			Call asCreateMessageHtml("対象データがありませんでした。")
		End If
	Else
        If aplngResultCode = G_CON_RESULT_CODE_NG Then
    		Call asCreateMessageHtml(MSG_ERR057)    
        Else
            Call asCreateMessageHtml(MSG_ERR001)    
        End If
	End If
	
Function afGetHistory(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetHistory
'*  機能概要    : 履歴取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult
	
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
	xSql = xSql & "SELECT"
	xSql = xSql & " [処理ID]"			'0
	xSql = xSql & ",[実行日時]"			'1
	xSql = xSql & ",[実行ﾕｰｻﾞID]"		'2
	xSql = xSql & ",[仕入先CD]"			'3
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"		'4
	xSql = xSql & ",[CSV行数]"			'5
	xSql = xSql & ",[登録行数_新規]"	'6
	xSql = xSql & ",[登録行数_追加]"	'7
    xSql = xSql & ",[登録行数_更新]"	'8
    xSql = xSql & ",[エラー行数]"	    '9
	xSql = xSql & ",[処理対象ﾌｧｲﾙ名]"	'10
	xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"	'11
	xSql = xSql & ",ISNULL([ｴﾗｰﾌｧｲﾙ名], '') AS ｴﾗｰﾌｧｲﾙ名" '12
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入先発注代行] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    If aplngLogonEigyoshoCd <> 0 Then
        xSql = xSql & " AND [営業所CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 3, 0)	'営業所CD:Numeric(3, 0)
    End If
    xSql = xSql & " AND [実行日時] > ?"
    Call xParameterList.AddVarchar(DateAdd("d", "-7",cfFormatDateYMD(apstrSystemDate)), 19)	'実行日時:Varchar(19)
	xSql = xSql & " ORDER BY [実行日時] DESC"
	'SQL実行

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHistory(uploadHistory_layer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetHistory = True
        Call xDBResult.CopyRecordTbl(rListTbl)
        rListCnt = xDBResult.RecordCnt
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		afGetHistory = True   
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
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
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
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
<div id="divUploadHistoryMeisai">
<div class="right">直近一週間分を表示</div>
<br>

<table class="tbl_radius tbl_shadow tbl_border">
<tr>
	<td class="sub_cell_header cell_center" width="200px" rowspan="2" >ULﾌｧｲﾙ</td>
	<td class="sub_cell_header cell_center" width="130px" rowspan="2" nowrap>実行日時</td>
	<td class="sub_cell_header cell_center" width="75px"  rowspan="2" nowrap>実行ﾕｰｻﾞ</td>
	<td class="sub_cell_header cell_center" width="105px" rowspan="2" nowrap>処理ｽﾃｰﾀｽ</td>
	<td class="sub_cell_header cell_center" width="60px"  rowspan="2" nowrap>CSV行数</td>
	<td class="sub_cell_header cell_center" width="150px" colspan="3" nowrap>登録行数</td>
	<td class="sub_cell_header cell_center" width="60px"  rowspan="2" nowrap>ｴﾗ-行数</td>
	<td class="sub_cell_header cell_center" width="60px"  rowspan="2" nowrap>ｴﾗｰ情報</td>
</tr>
<tr>
    <td class="sub_cell_header cell_center" width="50px" nowrap>新規</td>
    <td class="sub_cell_header cell_center" width="50px" nowrap>追加</td>
    <td class="sub_cell_header cell_center" width="50px" nowrap>更新</td>
</tr>

<% For xIdx = 0 To UBound(aparrHistoryTbl, 2)
	xStatus = cfTryCInt(aparrHistoryTbl(4, xIdx), 0)
	xExistBackup = (aparrHistoryTbl(11, xIdx) <> "")
	xExistError = (xStatus = 101) And (aparrHistoryTbl(12, xIdx) <> "")
	xDownloadBackup = "asDownloadFile(" & aparrHistoryTbl(0, xIdx) & ", 1);"
	xDownloadError = "asDownloadFile(" & aparrHistoryTbl(0, xIdx) & ", 2);"
%>

<tr>
	<td class="sub_cell_field cell_center" width="200px">
		<% If xExistBackup Then %>
		<div class="forLinkText" onclick="<% = xDownloadBackup %>" style="word-break:break-all;"><% = aparrHistoryTbl(10, xIdx) %></div>
		<% Else %>
        <div style="word-break:break-all;">
		<% = aparrHistoryTbl(10, xIdx) %>
        </div>
		<% End If %>
	</td>
	<td class="sub_cell_field cell_center" width="130px" nowrap><% = aparrHistoryTbl(1, xIdx) %></td>
	<td class="sub_cell_field cell_center" width="75px"  nowrap><% = aparrHistoryTbl(2, xIdx) %></td>
	<td class="sub_cell_field cell_center" width="105px" nowrap><% = afGetStatusName(xStatus) %></td>
	<td class="sub_cell_field cell_center" width="60px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(5, xIdx),0), "&nbsp;") %></td>
	<td class="sub_cell_field cell_center" width="50px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(6, xIdx),0), "&nbsp;") %></td>
	<td class="sub_cell_field cell_center" width="50px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(7, xIdx),0), "&nbsp;") %></td>
    <td class="sub_cell_field cell_center" width="50px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(8, xIdx),0), "&nbsp;") %></td>
    <td class="sub_cell_field cell_center" width="60px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(9, xIdx),0), "&nbsp;") %></td>
	<td class="sub_cell_field cell_center" width="60px"  nowrap>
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
	<input type="hidden" name="hidLogName"	value="<% = agstrLogName %>" />
	<input type="hidden" name="hidShoriId"	id="hidUploadHistoryLayer_DownloadFile_ShoriId" />
	<input type="hidden" name="hidFileType"	id="hidUploadHistoryLayer_DownloadFile_FileType" />
</form>
</div>
<%
End Sub

Sub asCreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateMessageHtml()
'*  機能概要    : メッセージ表示HTMLを作成する
'*  引数        : ByVal vMessage : メッセージ
'*  備考        : 
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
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
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	If vintStatus < 100 Then
        If vintStatus = 0 Then
    		afGetStatusName = "<span style='color:blue'>処理開始</span>"
        Else
    		afGetStatusName = "<span style='color:blue'>処理中(" & vintStatus & "/9)</span>"
	    End If
    Else
		Select Case vintStatus
		Case 100
			afGetStatusName = "正常終了"
		Case 101
			afGetStatusName = "<span style='color:red'>ｴﾗｰﾃﾞｰﾀあり</span>"
		Case 102
			afGetStatusName = "<span style='color:red'>ﾌｫｰﾏｯﾄｴﾗｰ</span>"
		Case 103
			afGetStatusName = "<span style='color:red'>締め時間跨ぎｴﾗｰ</span>"
		Case 104
			afGetStatusName = "<span style='color:red'>他ユーザ更新ｴﾗｰ</span>"
		Case Else
			afGetStatusName = "<span style='color:red'>異常終了</span>"
		End Select
	End If
	
End Function
%>

