<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf460/const.asp"-->
<!--#INCLUDE FILE="../tgf460/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf460/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgf460/downloadHistory_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadHistory_layer_ajax.asp
'*  機能概要    : 定期出力実行履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	'■変数宣言
	Dim apstrShoriId
	Dim aparrHistoryTbl()	'履歴リスト配列
	Dim apintHistoryCnt		'履歴リスト件数
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("strLogName")
	apstrShoriId		= cfRequestToCStr("strShoriId")
	apintPatternCd      = cfRequestToCInt("intPatternCd",0)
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
			'定期出力実行履歴画面表示
		    Call asCreateHistoryHtml_Header
			Call asCreateHistoryHtml
		Else
			Call asCreateMessageHtml("定期出力実行履歴はありません。")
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
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	afGetHistory = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	'--------------------------------------------------
	' ダウンロードパターン取得処理
	'--------------------------------------------------
	If Not afGetDLPatternList(aparrDownloadPatternTbl,aparrDownloadPatternCnt,2) Then
	    apintDefault_ErrCd = 7
	    afGetHistory = True
	    Exit Function
	End If	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP " & P_CON_MAX_COUNT_DEFAULT 
	xSql = xSql & " [ﾊﾟﾀｰﾝ名称]"			'0
	xSql = xSql & ",[処理開始日時]"			'1
	xSql = xSql & ",[処理終了日時]"			'2
	xSql = xSql & ",[処理結果区分]"		'3
	xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ]"			'4
	xSql = xSql & ",[L_在庫DL定期出力結果].[ﾊﾟﾀｰﾝCD]"			'5
	xSql = xSql & " FROM [M_在庫DLﾊﾟﾀｰﾝ] WITH(NOLOCK), L_在庫DL定期出力結果 WITH(NOLOCK)"
	xSql = xSql & " WHERE [L_在庫DL定期出力結果].[ﾊﾟﾀｰﾝCD] = [M_在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.企業CD = ?"
	xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.店舗CD IN(0,?)"
	xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.特定ﾕｰｻﾞID IN('',?)"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD
    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
    Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID
	xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = ?"	
	If apintPatternCd = 0 Then
		Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,0),4,0)   'ﾊﾟﾀｰﾝCD
	    For xIdx = 2 To aparrDownloadPatternCnt
	        xSql = xSql & " UNION SELECT TOP " & P_CON_MAX_COUNT_DEFAULT
	        xSql = xSql & " [ﾊﾟﾀｰﾝ名称]"			'0
	        xSql = xSql & ",[処理開始日時]"			'1
	        xSql = xSql & ",[処理終了日時]"			'2
	        xSql = xSql & ",[処理結果区分]"		'3
	        xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ]"			'4
	        xSql = xSql & ",[L_在庫DL定期出力結果].[ﾊﾟﾀｰﾝCD]"			'5
	        xSql = xSql & " FROM [M_在庫DLﾊﾟﾀｰﾝ] WITH(NOLOCK), L_在庫DL定期出力結果 WITH(NOLOCK)"
	        xSql = xSql & " WHERE [L_在庫DL定期出力結果].[ﾊﾟﾀｰﾝCD] = [M_在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
	        xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.企業CD = ?"
	        xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.店舗CD IN(0,?)"
	        xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.特定ﾕｰｻﾞID IN('',?)"
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD
            Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
            Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID
	        xSql = xSql & " AND M_在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = ?"	
	        Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,xIdx-1),4,0)   'ﾊﾟﾀｰﾝCD	    
	    Next 
	Else
	    Call xParameterList.AddNumeric(apintPatternCd,4,0)   'ﾊﾟﾀｰﾝCD
	End If
	xSql = xSql & " ORDER BY [処理開始日時] DESC"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetHistory(downloadHistory_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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

Sub asCreateHistoryHtml_Header()
'************************************************************************
'*  関数名      : Sub asCreateHistoryHtml_Header()
'*  機能概要    : 定期出力実行履歴画面のHTMLヘッダーを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
'レイヤ内HTMLを作成
Response.Clear()
%>
<div class="left" >
    表示対象ダウンロードパターン：
    <select id="idPatternList"> <% Call csMakeTblList3(aparrDownloadPatternTbl, aparrDownloadPatternCnt, 0, 1, apintPatternCd, 0, "全パターン")%></select> 
</div>
<%
End Sub

Sub asCreateHistoryHtml()
'************************************************************************
'*  関数名      : Sub asCreateHistoryHtml()
'*  機能概要    : 定期出力実行履歴画面のHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xReloadFlg
Dim xExistBackup
Dim xExistError
Dim xDownloadBackup
Dim xDownload
Dim xStatus
Dim xIdx
	
	xReloadFlg = False
	
%>
<div class="right" id="divDownloadHistory">パターン毎に直近<% = P_CON_MAX_COUNT_DEFAULT %>件まで表示</div>
<br>
<table class="tbl_radius tbl_shadow tbl_border">
<colgroup>
	<col width="220px">
	<col width="130px">
	<col width="130px">
	<col width="90px">
	<col width="80px">
</colgroup>
<tr>
	<td class="sub_cell_header cell_center" nowrap>ダウンロードパターン</td>
	<td class="sub_cell_header cell_center" nowrap>処理開始日時</td>
	<td class="sub_cell_header cell_center" nowrap>処理終了日時</td>
	<td class="sub_cell_header cell_center" nowrap>実行結果</td>
	<td class="sub_cell_header cell_center" nowrap>ﾀﾞｳﾝﾛｰﾄﾞ</td>
</tr>
<% For xIdx = 0 To UBound(aparrHistoryTbl, 2)
    xStatus = cfTryCInt(aparrHistoryTbl(3, xIdx), 0)
    xDownload = "asDownloadFile(" & aparrHistoryTbl(5, xIdx) & ", '" & aparrHistoryTbl(1, xIdx) & "');"
%>
<tr>
	<td class="cell_field cell_center" nowrap><% = aparrHistoryTbl(0, xIdx) %></td>
	<td class="cell_field cell_center" nowrap><% = aparrHistoryTbl(1, xIdx) %></td>
	<td class="cell_field cell_center" nowrap><% = aparrHistoryTbl(2, xIdx) %></td>
	<td class="cell_field cell_center" nowrap><% = afGetStatusName(xStatus) %></td>
	<td class="cell_field cell_center" nowrap>
		<% If xStatus = 9 Then %>
		<img src="<% = G_CON_IMG_BTN_FILE %>" name="imgFileObRegistResult" class="img_button" alt="ﾀﾞｳﾝﾛｰﾄﾞ" title="ﾀﾞｳﾝﾛｰﾄﾞ"
		 onclick="<% = xDownload %>">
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
<form name="frmDownload" action="downloadHistory_downloadFile.asp" method="post">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName"	value="<% = apstrLogName %>" />
	<input type="hidden" name="hidPatternCd"	id="hidUploadHistoryLayer_DownloadFile_ShoriId" />
	<input type="hidden" name="hidDate"	id="hidUploadHistoryLayer_DownloadFile_FileType" />
</form>
<%
    Call asCreateJavascriptHtml_HistoryLayer()
End Sub

Sub asCreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateMessageHtml()
'*  機能概要    : メッセージ表示HTMLを作成する
'*  引数        : ByVal vMessage : メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************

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
    Call asCreateJavascriptHtml_HistoryLayer()
End Sub


Function afGetStatusName(ByVal vintStatus)
'************************************************************************
'*  関数名      : Function afGetStatusName()
'*  機能概要    : 処理ｽﾃｰﾀｽの名称を返却する
'*  引数        : ByVal vintStatus : 処理ｽﾃｰﾀｽ
'*  戻り値      : 処理ｽﾃｰﾀｽの名称
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Select Case vintStatus
	Case 0
	    afGetStatusName = "<span style='color:blue'>処理中</span>"
	Case 1
		afGetStatusName = "<span style='color:red'>失敗</span>"
	Case 8
		afGetStatusName = "データ無し"	
	Case 9
		afGetStatusName = "成功"
	Case Else
		afGetStatusName = "<span style='color:red'>異常終了</span>"
	End Select
	
End Function
%>

