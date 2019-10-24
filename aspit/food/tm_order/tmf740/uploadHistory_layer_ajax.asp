<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<!--#INCLUDE FILE="../tmf740/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadHistory_layer_ajax.asp
'*  機能概要    : アップロード履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 16.6.1  No.16_010 複数店舗対象オーダーブックアップロード(#224) 対応 エラーデータあり時も発注分類別の結果件数を表示できるように修正 by 吉村
'************************************************************************
	'■変数宣言
	Dim apstrShoriId
	Dim aparrHistoryTbl()	'履歴リスト配列
	Dim apintHistoryCnt		'履歴リスト件数
    Dim xstrDateTime        'ｼｽﾃﾑ日付
    Dim xintSearchResult    '検索結果
    Dim xintHoukou          'ページ方向	
	Dim xintRcdNum          '開始レコード位置    
    
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("strLogName")
	apstrShoriId		= cfRequestToCStr("strShoriId")
	xintHoukou          = cfRequestToCInt("intPageHoukou",0)
    xintRcdNum          = cfRequestToCInt("lngRcdNum",0)
    
	'値取得	
	xstrDateTime = cfSetDatetime()
	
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
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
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
	
	'取得処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 100"
	xSql = xSql & " [実行日時]"			        '0
	xSql = xSql & ",[実行ﾕｰｻﾞID]"			    '1
	xSql = xSql & ",[ULモード]"			        '2
	xSql = xSql & ",[業態店舗区分] AS UL対象"	'3
	xSql = xSql & ",[発注分類件数]"			    '4
	xSql = xSql & ",[対象件数] AS 明細件数"	    '5
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"			    '6	
	xSql = xSql & ",[処理対象ﾌｧｲﾙ名] AS ULﾌｧｲﾙﾊﾟｽ"  '7
	xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"			'8
	xSql = xSql & ",[ｴﾗｰﾌｧｲﾙ名]"			    '9
	xSql = xSql & ",[処理ID]"			        '10
	xSql = xSql & ",[処理件数]"			        '11
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_OB] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD:Numeric(8, 0)
	xSql = xSql & " AND [実行日時] >= ? "
	Call xParameterList.AddVarchar(DateAdd("m", -3, xstrDateTime),19)	    'システム日付-3ヵ月…Varchar(19) 
	
	xSql = xSql & " ORDER BY [実行日時] DESC"
	'SQL実行
	xintSearchResult = cfMkSearchTbl_Param(xSql, xParameterList, xintHoukou, P_CON_RIREKI_MAX, xintRcdNum, rListCnt, rListTbl, "afGetHistory(uploadHistory_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)	
	Select Case xintSearchResult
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
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 16.6.1  No.16_010 複数店舗対象オーダーブックアップロード(#224) 対応 エラーデータあり時も発注分類別の結果件数を表示できるように修正 by 吉村
'************************************************************************

Dim xReloadFlg
Dim xIdx
Dim xExistBackup
Dim xExistError
Dim xDownloadBackup
Dim xDownloadError
Dim xStatus
Dim xPage				    '現在ページ
Dim xPageMax			    '総ページ数
Dim xblnNextBtn			    '次ページボタン制御用
Dim xblnBackBtn			    '前ページボタン制御用
Dim xstrSelected
Dim aparrDisplayCount(6)	'-- 表示件数セレクト

	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100   
	
	' 現在ページ
	xPage = xintRcdNum/P_CON_RIREKI_MAX + 1
	
	' 総ページ数
	xPageMax = (apintHistoryCnt + P_CON_RIREKI_MAX - 1) \ P_CON_RIREKI_MAX

	'ページ判定処理
	Select Case xintSearchResult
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
	
'レイヤ内HTMLを作成
Response.Clear()
%>
<!--ページ部-->
<table style="width:700; margin-left:20px; margin-top:5px; margin-bottom:5px;">
    <colgroup>
		<col width="60px"> <!--先頭へ-->
		<col width="60px">  <!--前へ-->
		<col width="200px"> <!--ページ切替-->		
		<col width="60px">  <!--次へ-->
		<col width="60px"> <!--最終ページへ-->		
		<col width="120px"> <!--直近-->	
	</colgroup>
	<tr>	    	    
		<td >
            <!--先頭へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPageL" alt="先頭ページに戻る" style="<%= xblnBackBtn%>">
        </td>
		<td>
		    <!--前へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV %>"  class="img_button" name="imgPrevPageL"  alt="前ページに戻る"   style="<%= xblnBackBtn%>">
        </td>
		<td class="cell_center">
            <!--ページ切替-->
            <select id="selPage" name="selPage" onchange="asPageChangeL(this.value);">
            <% For xIdx = 1 To xPageMax
                xstrSelected = ""
                If xIdx = CLng(xPage) Then	
                    xstrSelected = "selected"
                End If %>			
                <option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
            <% Next %>   
            </select> / <%=xPageMax%>ページ&nbsp（<%=apintHistoryCnt%>件）
		</td>		
		<td>
            <!--次へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPageL" alt="次ページに進む" style="<%=xblnNextBtn%>">
        </td>
		<td>
            <!--最終ページへ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPageL" alt="最終ページに進む" style="<%=xblnNextBtn%>">
        </td>
        <td class="cell_center">
		    直近<% = apintHistoryCnt %>件分を表示
		</td>		
	</tr>
</table>

<table class="tbl_radius tbl_shadow tbl_border" style="width:auto">
<tr>	
	<td class="sub_cell_header cell_center" nowrap>実行日時</td>
	<td class="sub_cell_header cell_center" nowrap>実行ﾕｰｻﾞID</td>
	<td class="sub_cell_header cell_center" nowrap>ULモード</td>
	<td class="sub_cell_header cell_center" nowrap>UL対象</td>
	<td class="sub_cell_header cell_center" nowrap>発注分類数</td>
	<td class="sub_cell_header cell_center" nowrap>処理件数</td>
	<td class="sub_cell_header cell_center" nowrap>処理ｽﾃｰﾀｽ</td>
	<td class="sub_cell_header cell_center" nowrap>ULﾌｧｲﾙ</td>
	<td class="sub_cell_header cell_center" nowrap>ｴﾗｰ情報</td>
</tr>
<% For xIdx = 0 To UBound(aparrHistoryTbl, 2)
	xStatus = cfTryCInt(aparrHistoryTbl(P_CON_SYORISTATUS, xIdx), 0)
	xExistBackup = (aparrHistoryTbl(P_CON_BACKUP_FILENM, xIdx) <> "")
	xExistError = (xStatus > 100) And (aparrHistoryTbl(P_CON_ERR_FILENM, xIdx) <> "" AND NOT ISNULL(aparrHistoryTbl(P_CON_ERR_FILENM, xIdx)))
	xDownloadBackup = "asDownloadFile( " & aparrHistoryTbl(P_CON_SHORI_ID, xIdx) & ", 1);"
	xDownloadError = "asDownloadFile( " & aparrHistoryTbl(P_CON_SHORI_ID, xIdx) & ", 2);"
%>
<tr>
    <!--実行日時-->	
	<td class="sub_cell_field cell_center" nowrap>
	<% IF (xStatus = 100 OR xStatus = 101) AND Clng(aparrHistoryTbl(11, xIdx)) <> 0 Then %>
	    <span class="forLinkText" id="<% = aparrHistoryTbl(P_CON_SHORI_ID, xIdx) %>" onclick="asHacchuAjax(this.id)">	   
	        <% = aparrHistoryTbl(P_CON_JIKONITIJI, xIdx) %>     
	    </span>
	<% Else %>
	    <% = aparrHistoryTbl(P_CON_JIKONITIJI, xIdx) %>     
	<% ENd If %>		
	</td>
	
	<!--実行ﾕｰｻﾞID-->
	<td class="sub_cell_field cell_center" nowrap><% = aparrHistoryTbl(P_CON_USERID, xIdx) %></td>
	<!--ULモード-->
	<td class="sub_cell_field cell_center" nowrap><% = afGetULModeName(aparrHistoryTbl(P_CON_ULMODE, xIdx)) %></td>
	<!--UL対象-->
	<td class="sub_cell_field cell_center" nowrap><% = afGetULTaishoName(aparrHistoryTbl(P_CON_ULTAISHO, xIdx)) %></td>
	<!--発注分類件数-->
	<td class="sub_cell_field cell_center" nowrap><% = aparrHistoryTbl(P_CON_HACCHUKENSU, xIdx) %></td>
	<!--明細件数-->
	<td class="sub_cell_field cell_center" nowrap><% = aparrHistoryTbl(11, xIdx) %></td>
	<!--処理ｽﾃｰﾀｽ-->
	<td class="sub_cell_field cell_center" nowrap><% = afGetStatusName(xStatus) %></td>
	<!--ULﾌｧｲﾙ-->	
	<td class="sub_cell_field cell_center" nowrap>
		<% If xExistBackup Then %>
		<span class="forLinkText" onclick="<%= xDownloadBackup %>"><% = aparrHistoryTbl(P_CON_FILENM, xIdx) %></span>
		<% Else %>
		<% = aparrHistoryTbl(P_CON_FILENM, xIdx) %>
		<% End If %>
	</td>
	<!--ｴﾗｰ情報-->
	<td class="sub_cell_field cell_center" nowrap>
		<% 
		If xExistError Then %>
		<img src="<% = G_CON_IMG_BTN_FILE %>" name="imgFileObRegistResult" class="img_button" alt="ｴﾗｰ情報" onclick="<% = xDownloadError %>">
		<% Else %>
		&nbsp;
		<% End If %>
	</td>
</tr>
<% Next %>
</table>
<% 
xReloadFlg = False
If apstrShoriId <> "0" Then
    For xIdx = 0 To ubound(aparrHistoryTbl,2)
        If CStr(aparrHistoryTbl(10, xIdx)) = apstrShoriId Then
            If (CInt(aparrHistoryTbl(6, xIdx)) < 100) Then
		        xReloadFlg = True		        
	        End If
        End If
    Next
End If
    
If xReloadFlg Then %>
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

<input type="hidden" id="hidRcdNumL"  name="hidRcdNumL"  value="<%=xintRcdNum%>">     <!--検索開始位置（Ajax受け渡し) -->
<input type="hidden" id="hidMaxPageL" name="hidMaxPageL" value="<%=xPageMax%>">       <!--最大ページ数-->
<input type="hidden" id="hidShoriId"  name="hidShoriId">                              <!--処理ID-->
<%
End Sub

Sub asCreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateMessageHtml()
'*  機能概要    : メッセージ表示HTMLを作成する
'*  引数        : ByVal vMessage : メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14.2.7  新規作成 by 原田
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

Function afGetULModeName(ByVal vintMode)
'************************************************************************
'*  関数名      : Function afGetULModeName()
'*  機能概要    : ULモードの名称を返却する
'*  引数        : ByVal vintMode : ULモード
'*  戻り値      : ULモードの名称
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Select Case CInt(vintMode)
	Case P_CON_ULMODE_UWAGAKI
		afGetULModeName = "再作成"
	Case P_CON_ULMODE_TUIKI
		afGetULModeName = "追記"	
	End Select
End Function


Function afGetULTaishoName(ByVal vintTaisho)
'************************************************************************
'*  関数名      : Function afGetULTaishoName()
'*  機能概要    : UL対象の名称を返却する
'*  引数        : ByVal vintTaisho : UL対象
'*  戻り値      : UL対象の名称
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Select Case CInt(vintTaisho)
	Case P_CON_UNIT_GYOTAI
		afGetULTaishoName = "業態"
	Case P_CON_UNIT_TENPO
		afGetULTaishoName = "店舗"
	Case Else
	    afGetULTaishoName = "指定無し"
	End Select
End Function


Function afGetStatusName(ByVal vintStatus)
'************************************************************************
'*  関数名      : Function afGetStatusName()
'*  機能概要    : 処理ｽﾃｰﾀｽの名称を返却する
'*  引数        : ByVal vintStatus : 処理ｽﾃｰﾀｽ
'*  戻り値      : 処理ｽﾃｰﾀｽの名称
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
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

