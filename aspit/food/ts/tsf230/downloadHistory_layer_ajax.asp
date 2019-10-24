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
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<!--#INCLUDE FILE="../tsf230/downloadHistory_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadHistory_layer_ajax.asp
'*  機能概要    : 定期出力実行履歴レイヤのajax処理
'*  備考        : 
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) FCｼﾞｰ対応 by 岩武
'************************************************************************
	'■変数宣言
	Dim apstrShoriId
	Dim aparrHistoryTbl()	'履歴リスト配列
	Dim apintHistoryCnt		'履歴リスト件数
	Dim aparrDownloadPatternTbl()
	Dim aparrDownloadPatternCnt
	Dim apstrLogName
	Dim apintPatternCd
	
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
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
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
	    afGetHistory = True
	    Exit Function
	End If	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT WK_1.* "
	xSql = xSql & " FROM("
	        xSql = xSql & " SELECT "
	        xSql = xSql & " [ﾊﾟﾀｰﾝ名称]"			'0
	        xSql = xSql & ",WK2_1.[処理開始日時]"	'1
	        xSql = xSql & ",[処理終了日時]"			'2
	        xSql = xSql & ",[処理結果区分]"			'3
	        xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ]"				'4
	        xSql = xSql & ",[L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD]"			'5
			xSql = xSql & ",[M_会計連携DLﾊﾟﾀｰﾝ].[企業CD]"       
	        xSql = xSql & " FROM [M_会計連携DLﾊﾟﾀｰﾝ] WITH(NOLOCK), [L_会計連携DL履歴] WITH(NOLOCK)"
	        xSql = xSql & " , ( SELECT DISTINCT TOP " & P_CON_MAX_COUNT_DEFAULT
	        xSql = xSql & "		[処理開始日時]"
	        xSql = xSql & "		FROM [M_会計連携DLﾊﾟﾀｰﾝ] WITH(NOLOCK), [L_会計連携DL履歴] WITH(NOLOCK)"
	        xSql = xSql & "		WHERE [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = [M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
			xSql = xSql & "		AND [L_会計連携DL履歴].[企業CD] = [M_会計連携DLﾊﾟﾀｰﾝ].[企業CD]"
	        xSql = xSql & "		AND [L_会計連携DL履歴].[企業CD] = ?"
	        Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,0),8,0)   '企業CD
	        xSql = xSql & "		AND [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = ?"	
	        If apintPatternCd  = 0 Then
				Call xParameterList.AddNumeric(aparrDownloadPatternTbl(1,0),4,0)   'ﾊﾟﾀｰﾝCD	    
	        Else
		        Call xParameterList.AddNumeric(apintPatternCd,4,0)   'ﾊﾟﾀｰﾝCD	    
			End If
	        xSql = xSql & "		ORDER BY [処理開始日時] DESC"
	        xSql = xSql & " ) WK2_1"
	        	        
	        xSql = xSql & " WHERE [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = [M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
			xSql = xSql & "	AND [L_会計連携DL履歴].[企業CD] = [M_会計連携DLﾊﾟﾀｰﾝ].[企業CD]"
	        xSql = xSql & " AND [L_会計連携DL履歴].[企業CD] = ?"
	        Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,0),8,0)   '企業CD
	        xSql = xSql & " AND [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = ?"	

			xSql = xSql & "	AND WK2_1.[処理開始日時] = [L_会計連携DL履歴].[処理開始日時]"
	   
	xSql = xSql & " ) WK_1"
	If apintPatternCd = 0 Then
		Call xParameterList.AddNumeric(aparrDownloadPatternTbl(1,0),4,0)   'ﾊﾟﾀｰﾝCD
	    For xIdx = 2 To aparrDownloadPatternCnt
			xSql = xSql & " UNION " 
			xSql = xSql & " SELECT WK_" & xIdx & ".* "
			xSql = xSql & " FROM("	    
	        xSql = xSql & " SELECT "
	        xSql = xSql & " [ﾊﾟﾀｰﾝ名称]"			'0
	        xSql = xSql & ",WK2_" & xIdx & ".[処理開始日時]"	'1
	        xSql = xSql & ",[処理終了日時]"			'2
	        xSql = xSql & ",[処理結果区分]"			'3
	        xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ]"				'4
	        xSql = xSql & ",[L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD]"			'5
			xSql = xSql & ",[M_会計連携DLﾊﾟﾀｰﾝ].[企業CD]"       
	        xSql = xSql & " FROM [M_会計連携DLﾊﾟﾀｰﾝ] WITH(NOLOCK), [L_会計連携DL履歴] WITH(NOLOCK)"
	        xSql = xSql & " , ( SELECT DISTINCT TOP " & P_CON_MAX_COUNT_DEFAULT
	        xSql = xSql & "		[処理開始日時]"
	        xSql = xSql & "		FROM [M_会計連携DLﾊﾟﾀｰﾝ] WITH(NOLOCK), [L_会計連携DL履歴] WITH(NOLOCK)"
	        xSql = xSql & "		WHERE [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = [M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
	        xSql = xSql & "		AND [L_会計連携DL履歴].[企業CD] = ?"
	        Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,0),8,0)   '企業CD
	        xSql = xSql & "		AND [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = ?"	
	        Call xParameterList.AddNumeric(aparrDownloadPatternTbl(1,xIdx-1),4,0)   'ﾊﾟﾀｰﾝCD	    
	        xSql = xSql & "		ORDER BY [処理開始日時] DESC"
	        xSql = xSql & " ) WK2_" & xIdx
	        	        
	        xSql = xSql & " WHERE [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = [M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
			xSql = xSql & "	AND [L_会計連携DL履歴].[企業CD] = [M_会計連携DLﾊﾟﾀｰﾝ].[企業CD]"
	        xSql = xSql & " AND [L_会計連携DL履歴].[企業CD] = ?"
	        Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,0),8,0)   '企業CD
	        xSql = xSql & " AND [L_会計連携DL履歴].[ﾊﾟﾀｰﾝCD] = ?"	
	        Call xParameterList.AddNumeric(aparrDownloadPatternTbl(1,xIdx-1),4,0)   'ﾊﾟﾀｰﾝCD	  
			xSql = xSql & "	AND WK2_" & xIdx & ".[処理開始日時] = [L_会計連携DL履歴].[処理開始日時]"
	        
	        xSql = xSql & " ) WK_" & xIdx
	    Next 
	Else
	    Call xParameterList.AddNumeric(apintPatternCd,4,0)   'ﾊﾟﾀｰﾝCD
	End If
	xSql = xSql & " ORDER BY [処理開始日時] DESC, [ﾊﾟﾀｰﾝCD] DESC"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetHistory(downloadHistory_layer_ajax.asp)", apstrLogName, apblnDegugMode)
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

Function afGetDLPatternList(ByRef rListTbl(), ByRef rListCnt, ByVal rGetConfig)
'************************************************************************
'*	関数名			: Function afGetDLPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl        ：リストデータ(OUT)
'*					: ByRef rListCnt        ：検索結果レコード数(OUT)
'*					: ByVal rGetConfig		：パターンリスト取得設定 0:全取得 1:選択データ種別のみ 2:履歴存在パターンのみ
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	
	Dim xParameterList
	afGetDLPatternList = False
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 企業CD"
	xStr = xStr & ",ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",DLﾌｧｲﾙ名"
	xStr = xStr & ",圧縮形式"
	xStr = xStr & " FROM M_会計連携DLﾊﾟﾀｰﾝ WITH(NOLOCK)"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND 機能区分 IN (9,?)"

	Call xParameterList.AddNumeric(Session("wk_ComCd"),8,0)   '企業CD
	Call xParameterList.AddNumeric(Right(Session("PROCID"),1),1,0)  '機能区分

	If rGetConfig = 2 Then
        xStr = xStr & " AND EXISTS ( "
        xStr = xStr & " SELECT * FROM L_会計連携DL履歴"
        xStr = xStr & " WHERE L_会計連携DL履歴.ﾊﾟﾀｰﾝCD = M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
		xStr = xStr & "	AND L_会計連携DL履歴.企業CD = M_会計連携DLﾊﾟﾀｰﾝ.企業CD)"
    End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " 企業CD,ﾊﾟﾀｰﾝCD"
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetDLPatternList(downloadHistory_layer_ajax.asp)", apstrLogName, apblnDegugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	
	afGetDLPatternList = True
	
End Function

Sub asCreateHistoryHtml_Header()
'************************************************************************
'*  関数名      : Sub asCreateHistoryHtml_Header()
'*  機能概要    : 定期出力実行履歴画面のHTMLヘッダーを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
'レイヤ内HTMLを作成
Response.Clear()
%>
<div class="left" >
    表示対象ダウンロードパターン：
    <select id="idPatternList"> <% Call csMakeTblList3(aparrDownloadPatternTbl, aparrDownloadPatternCnt, 1, 2, apintPatternCd, 0, "全パターン")%></select> 
</div>
<%
End Sub

Sub asCreateHistoryHtml()
'************************************************************************
'*  関数名      : Sub asCreateHistoryHtml()
'*  機能概要    : 定期出力実行履歴画面のHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) FCｼﾞｰ対応 by 岩武
'************************************************************************
Dim xReloadFlg
Dim xExistBackup
Dim xExistError
Dim xDownloadBackup
Dim xDownload
Dim xStatus
Dim xPath
Dim xIdx
	
	xReloadFlg = False
	
%>
<div class="right" id="divDownloadHistory">パターン毎に直近<% = P_CON_MAX_COUNT_DEFAULT %>件まで表示</div>
<br>
<table class="tbl_radius tbl_shadow tbl_border">
<tr>
	<td width="220px" class="sub_cell_header cell_center" nowrap>ダウンロードパターン</td>
	<td width="120px" class="sub_cell_header cell_center" nowrap>処理開始日時</td>
	<td width="120px" class="sub_cell_header cell_center" nowrap>処理終了日時</td>
	<td width="80px"  class="sub_cell_header cell_center" nowrap>実行結果</td>
	<td width="70px"  class="sub_cell_header cell_center" nowrap>ﾀﾞｳﾝﾛｰﾄﾞ</td>
</tr>
<% For xIdx = 0 To UBound(aparrHistoryTbl, 2)
    xStatus = cfTryCInt(aparrHistoryTbl(3, xIdx), 0)
    xDownload = "asDownloadFile(" & aparrHistoryTbl(5, xIdx) & ", '" & aparrHistoryTbl(1, xIdx) & "');"
	xPath = cfNullToDefault(aparrHistoryTbl(4, xIdx),"")
%>
<tr>
	<td class="cell_field cell_left"   nowrap><% = aparrHistoryTbl(0, xIdx) %></td>
	<td class="cell_field cell_center" nowrap><% = aparrHistoryTbl(1, xIdx) %></td>
	<td class="cell_field cell_center" nowrap><% = aparrHistoryTbl(2, xIdx) %></td>
	<td class="cell_field cell_center" nowrap><% = afGetStatusName(xStatus) %></td>
	<td class="cell_field cell_center" nowrap>
		<% If xStatus = 9 And xPath <> "" Then %>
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
<form name="frmDownload" action="../tsf230/downloadHistory_downloadFile.asp" method="post">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName" id="hidLogName" value="<% = apstrLogName %>" />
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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

