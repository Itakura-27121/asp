<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf280/default_const.asp"-->
<!--#INCLUDE FILE="../tsf280/default_dim.asp"-->

<%
'************************************************************************
'*  ファイル名  : uploadHistory_layer_ajax.asp
'*  機能概要    : アップロード履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.4   新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 在庫締済、買掛締済を追加 by 江崎
'************************************************************************
	'■変数宣言
	Dim aparrHistoryTbl()	'履歴リスト配列
	Dim apintHistoryCnt		'履歴リスト件数
	Dim apstrSystemDate

    Call csMonitorLog("uploadHistory_layer_ajax.asp", "uploadHistory_layer_ajax:START")

	'POSTされた値を取得
	agstrLogName		= cfRequestToCStr("strLogName")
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

    Call csMonitorLog("uploadHistory_layer_ajax.asp", "uploadHistory_layer_ajax:END" & vbCrLf)
	
Function afGetHistory(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetHistory
'*  機能概要    : 履歴取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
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
	xSql = xSql & "SELECT TOP 30"
	xSql = xSql & " [処理ID]"			'0
	xSql = xSql & ",[実行日時]"			'1
    xSql = xSql & ",[処理終了日時]"		'2
	xSql = xSql & ",[実行ﾕｰｻﾞID]"		'3
	xSql = xSql & ",[企業CD]"			'4
    xSql = xSql & ",[店舗CD]"			'5
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"		'6
	xSql = xSql & ",[対象件数]"			'7
	xSql = xSql & ",[伝票件数]"	        '8
	xSql = xSql & ",[明細行数]"	        '9
    xSql = xSql & ",[エラー行数]"	    '10
	xSql = xSql & ",[処理対象ﾌｧｲﾙ名]"	'11
	xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"	'12
	xSql = xSql & ",ISNULL([更新結果ﾌｧｲﾙ名], '') AS 更新結果ﾌｧｲﾙ名" '13
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入データ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'仕入先CD:Numeric(8, 0)

	xSql = xSql & " ORDER BY [実行日時] DESC, [処理ID] DESC"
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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 by 江崎
'************************************************************************
Dim xReloadFlg
Dim xExistBackup
Dim xExistResultFile
Dim xDownloadBackup
Dim xDownloadResult
Dim xStatus
Dim xIdx
	
	xReloadFlg = False
	For xIdx = 0 To ubound(aparrHistoryTbl,2)

		If CInt(aparrHistoryTbl(6, xIdx)) < 100 Then
			xReloadFlg = True
            Exit For
		End If

	Next
	
'レイヤ内HTMLを作成
Response.Clear()
%>
<div id="divUploadHistoryMeisai">
<div class="right">直近３０回分を表示</div>
<br>

<table class="tbl_radius tbl_shadow tbl_border">
<tr>
	<td class="sub_cell_header cell_center" width="200px" rowspan="2" >ULﾌｧｲﾙ</td>
	<td class="sub_cell_header cell_center" width="130px" rowspan="2" nowrap>UL実行日時</td>
	<td class="sub_cell_header cell_center" width="75px"  rowspan="2" nowrap>UL実行ﾕｰｻﾞ</td>
	<td class="sub_cell_header cell_center" width="170px" rowspan="2" nowrap>処理ｽﾃｰﾀｽ</td>
	<td class="sub_cell_header cell_center" width="60px"  rowspan="2" nowrap>UL行数</td>
	<td class="sub_cell_header cell_center" width="120px" colspan="2" nowrap>登録結果</td>
	<td class="sub_cell_header cell_center" width="60px"  rowspan="2" nowrap>ｴﾗ-行数</td>
	<td class="sub_cell_header cell_center" width="60px"  rowspan="2" nowrap>処理結果</td>
</tr>
<tr>
    <td class="sub_cell_header cell_center" width="60px" nowrap>伝票数</td>
    <td class="sub_cell_header cell_center" width="60px" nowrap>明細行数</td>
</tr>

<% For xIdx = 0 To UBound(aparrHistoryTbl, 2)
	xStatus = cfTryCInt(aparrHistoryTbl(6, xIdx), 0)
	xExistBackup = (aparrHistoryTbl(12, xIdx) <> "")
	xExistResultFile = (xStatus = 100 Or xStatus = 101) And (aparrHistoryTbl(13, xIdx) <> "")
	xDownloadBackup = "asDownloadFile(" & aparrHistoryTbl(0, xIdx) & ", 1);"
	xDownloadResult = "asDownloadFile(" & aparrHistoryTbl(0, xIdx) & ", 2);"
%>

<tr>
	<td class="sub_cell_field cell_center" width="200px">
		<% If xExistBackup Then %>
		<div class="forLinkText" onclick="<% = xDownloadBackup %>" style="word-break:break-all;"><% = aparrHistoryTbl(11, xIdx) %></div>
		<% Else %>
        <div style="word-break:break-all;">
		<% = aparrHistoryTbl(11, xIdx) %>
        </div>
		<% End If %>
	</td>
	<td class="sub_cell_field cell_center" width="130px" nowrap><% = aparrHistoryTbl(1, xIdx) %></td>
	<td class="sub_cell_field cell_center" width="75px"  nowrap><% = aparrHistoryTbl(3, xIdx) %></td>
	<td class="sub_cell_field cell_center" width="105px" nowrap><% = afGetStatusName(xStatus) %></td>
	<td class="sub_cell_field cell_center" width="60px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(7, xIdx),0), "&nbsp;") %></td>
	<td class="sub_cell_field cell_center" width="50px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(8, xIdx),0), "&nbsp;") %></td>
	<td class="sub_cell_field cell_center" width="50px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(9, xIdx),0), "&nbsp;") %></td>
    <td class="sub_cell_field cell_center" width="50px"  nowrap><% = cfIIf(xStatus = 100 Or xStatus = 101, cfFormatCommaNumber(aparrHistoryTbl(10, xIdx),0), "&nbsp;") %></td>

	<td class="sub_cell_field cell_center" width="60px"  nowrap>
		<% If xExistResultFile Then %>
		<img src="<% = G_CON_IMG_BTN_FILE %>" name="imgFileObRegistResult" class="img_button" alt="処理結果" title="処理結果"
		 onclick="<% = xDownloadResult %>">
		<% Else %>
		&nbsp;
		<% End If %>
	</td>
</tr>
<% Next %>
</table>

<input type="hidden" id="hidReloadFlg" value="<% cwStr(cfIIf(xReloadFlg,1,0)) %>" />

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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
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
'*  更新履歴    : Rev 16.4.4   新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 在庫締済、買掛締済を追加 by 江崎
'************************************************************************
	If vintStatus < 100 Then
        If vintStatus = 0 Then
    		afGetStatusName = "<span style='color:blue'>処理開始</span>"
        Else
    		afGetStatusName = "<span style='color:blue'>処理中</span>"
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
			afGetStatusName = "<span style='color:red'>他ﾕｰｻﾞによる在庫締のため<br>処理をｷｬﾝｾﾙ</span>"
		Case 104
			afGetStatusName = "<span style='color:red'>他ﾕｰｻﾞによる買掛締のため<br>処理をｷｬﾝｾﾙ</span>"
		Case Else
			afGetStatusName = "<span style='color:red'>異常終了</span>"
		End Select
	End If
	
End Function
%>

