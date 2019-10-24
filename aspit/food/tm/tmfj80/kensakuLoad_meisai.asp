<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************

    '--------------------------------------------------------
    ' 定数宣言
    '--------------------------------------------------------
    Const IDX_KIGYO_CODE                = 0     '企業CD
    Const IDX_KIGYO_NAME                = 1     '企業名称
    Const IDX_CONNECT_CODE              = 2     '接続先CD
    Const IDX_CONNECT_NAME              = 3     '接続先名

    '--------------------------------------------------------
    ' 変数宣言
    '--------------------------------------------------------
    Dim xlngRecordFrom                          '検索行番号開始
    Dim xlngRecordTo                            '検索行番号終了
	Dim apintModeFlug				            '1:登録、2:更新、3:削除
	Dim aparrGaibuFtpList()	                    '外部連携先リスト配列
	Dim apintGaibuFtpListCnt	                '外部連携先リスト配列件数
	Dim apKosinListTbl()                        '更新前存在チェック用リスト
	Dim strConnectCode                          '接続先CD
    Dim uIdx                                    'ポップアップレイヤ用カウンタ
    Dim aplngStartCnt                           '明細用開始位置カウンタ
    Dim apintMeisaiIdx                          '明細行
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrKigyoCodeFrom          = apRequestDataMap.GetStr("strKigyoCodeFrom")
    apstrKigyoCodeTo            = apRequestDataMap.GetStr("strKigyoCodeTo")
    apstrKigyoCode              = apRequestDataMap.GetStr("strKigyoCode")
    apintKigyoCodeMethod        = apRequestDataMap.GetInt("intKigyoCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apintFtpCodeMethod          = apRequestDataMap.GetInt("intFtpCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrKigyoName              = apRequestDataMap.GetStr("strKigyoName")
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
	apintModeFlug		        = apRequestDataMap.GetInt("intModeFlug",0)
	aplngLinkCode	            = apRequestDataMap.GetLng("lngLinkCode", 0)
    apintMeisaiIdx              = apRequestDataMap.GetLng("intMeisaiIdx", 0)

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

	if apintModeFlug = 1 then        
	    '----------------------------------------------
	    ' セレクトボックス(外部連携先リスト)
	    '----------------------------------------------	
    	Call asCreate_GaibuSelectBox

	    '----------------------------------------------
	    ' マッチデータ取得
	    '----------------------------------------------
        Call afGetKigyoMatchDataList()

	End if


    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

	Select Case apintModeFlug
	    Case 1
		    '企業詳細内容表示
            If aplngRecordCnt > 0 Then
		        Call asCreateHtml_MeisaiKosin_layer()
            End If
		    
    	Case Else
		    '検索結果内容表示
            If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
                Call asCreateHtml_MeisaiSearch()
            Else
                Call asCreateHtml_MeisaiSearch_Error()
            End If
	End Select
    
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    
    '--------------------------------------------------------
    ' 企業明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetKigyoDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afGetKigyoDataList()
'************************************************************************
'*  関数名      : Function afGetKigyoDataList
'*  機能概要    : 企業明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    Dim xArray
    
    afGetKigyoDataList = False
    
    aplngDataCount = 0
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' 企業明細表示用データ取得SQL文(表示用リスト取得)
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[企業CD]"
    xSql = xSql & ",[M_企業].[企業名称]"
    xSql = xSql & ",[M_外部ｻｰﾊﾞｰ連携].[接続先CD]"
    xSql = xSql & ",[MNT_外部FTPサーバ接続情報].[接続先名]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_外部ｻｰﾊﾞｰ連携] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [M_外部ｻｰﾊﾞｰ連携].[企業CD]"
    xSql = xSql & " LEFT JOIN [MNT_外部FTPサーバ接続情報] WITH(NOLOCK)"
    xSql = xSql & " ON [M_外部ｻｰﾊﾞｰ連携].[接続先CD] = [MNT_外部FTPサーバ接続情報].[接続先CD]"
    xSql = xSql & " WHERE 1 = 1"
	Select Case apintKigyoCodeMethod
	    Case G_CON_SHITEI_METHOD_VALUE
	        if apstrKigyoCodeFrom <> "" then
                xSql = xSql & " AND [M_企業].[企業CD] = ?"
                Call xParameterList.AddNumeric(apstrKigyoCodeFrom, 8, 0)
            End if
	    Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrKigyoCode <> "" Then
                xArray = Split(apstrKigyoCode, vbLf)
                xSql = xSql & " AND [M_企業].[企業CD] IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)
                Next
                xSql = xSql & ")"
            End If
	    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	        If (apstrKigyoCodeFrom <> "") Then
                xSql = xSql & " AND [M_企業].[企業CD] LIKE ?"
                Call xParameterList.AddVarchar(apstrKigyoCodeFrom & "%", 9)
            End If
	    Case G_CON_SHITEI_METHOD_RANGE
	        If (apstrKigyoCodeFrom <> "") Then
                xSql = xSql & " AND [M_企業].[企業CD] >= ?"
                Call xParameterList.AddNumeric(apstrKigyoCodeFrom, 8, 0)
	        End If
	        If (apstrKigyoCodeTo <> "") Then
                xSql = xSql & " AND [M_企業].[企業CD] <= ?"
                Call xParameterList.AddNumeric(apstrKigyoCodeTo, 8, 0)
	        End If
	End Select
	if apstrKigyoName <> "" then
            xSql = xSql & " AND [M_企業].[企業名称] LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrKigyoName & "%", 52)
	End If
	Select Case apintFtpCodeMethod
	    Case G_CON_SETTEIZUMI_METHOD_VALUE
            xSql = xSql & " AND [M_外部ｻｰﾊﾞｰ連携].[接続先CD] IS NOT NULL"
	    Case G_CON_MISETTEI_METHOD_VALUE
            xSql = xSql & " AND [M_外部ｻｰﾊﾞｰ連携].[接続先CD] IS NULL"
	End Select
    xSql = xSql & " ORDER BY [M_企業].[企業CD]"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetKigyoDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)

    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(aplngRecordCnt)
    End Select
    
    Set xParameterList = Nothing
    
    afGetKigyoDataList = True
    
End Function


Function afGetKigyoMatchDataList()
'************************************************************************
'*  関数名      : Function afGetKigyoDataList
'*  機能概要    : 企業明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetKigyoMatchDataList = False
    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' 企業明細表示用データ取得SQL文(表示用リスト取得)
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[企業CD]"
    xSql = xSql & ",[M_企業].[企業名称]"
    xSql = xSql & ",[M_外部ｻｰﾊﾞｰ連携].[接続先CD]"
    xSql = xSql & ",[MNT_外部FTPサーバ接続情報].[接続先名]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_外部ｻｰﾊﾞｰ連携] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [M_外部ｻｰﾊﾞｰ連携].[企業CD]"
    xSql = xSql & " LEFT JOIN [MNT_外部FTPサーバ接続情報] WITH(NOLOCK)"
    xSql = xSql & " ON [M_外部ｻｰﾊﾞｰ連携].[接続先CD] = [MNT_外部FTPサーバ接続情報].[接続先CD]"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLinkCode, 8, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, apKosinListTbl, "afGetKigyoMatchDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)

    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
        '接続先CDセット
        If isNull(apKosinListTbl(IDX_CONNECT_CODE, P_CON_NO_SELECT_INIT)) = true then
            strConnectCode = "0"
        Else
            strConnectCode = apKosinListTbl(IDX_CONNECT_CODE, P_CON_NO_SELECT_INIT)
        End If
    End Select

    Set xParameterList = Nothing
    afGetKigyoMatchDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="intCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If aplngRecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, apintCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="intMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%

Call asCreateHtml_MeisaiSearch_TableHeader()
If aplngRecordCnt > 0 Then
    if xlngRecordTo > aplngRecordCnt Then
        xlngRecordTo = aplngRecordCnt
    End If
    For xIdx = xlngRecordFrom -1 To xlngRecordTo - 1 
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
    aplngRecordCnt = xlngRecordTo -1 
    aplngStartCnt = xlngRecordFrom -1
End If


%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="lngStartCnt"           value="<% cwStr(aplngStartCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidKigyoCodeFrom"      value="<% cwStr(apstrKigyoCodeFrom) %>" />
<input type="hidden" id="hidKigyoCodeTo"        value="<% cwStr(apstrKigyoCodeTo) %>" />
<input type="hidden" id="hidKigyoCode"          value="<% cwStr(apstrKigyoCode) %>" />
<input type="hidden" id="hidKigyoName"          value="<% cwStr(apstrKigyoName) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
<colgroup>
    <col width="70px"><%'企業CD%>
    <col width="350px"><%'企業名称%>
    <col width="*"><%'接続先名%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap>企業コード</td>
    <td class="cell_header cell_center" nowrap>企業名称</td>
    <td class="cell_header cell_center" nowrap>外部FTPサーバー</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <a href="javascript:asOpenPopupInsertLayerFtp('<%= aparrRecordTbl(IDX_KIGYO_CODE, vIdx)%>', '<%= vIdx %>');"><%= aparrRecordTbl(IDX_KIGYO_CODE, vIdx)%></a>
    </td>
    <td class="cell_field cell_left" nowrap>

        <a href="javascript:asOpenPopupInsertLayerFtp('<%= aparrRecordTbl(IDX_KIGYO_CODE, vIdx)%>', '<%= vIdx %>');"><%= aparrRecordTbl(IDX_KIGYO_NAME, vIdx)%></a>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label id="lblGaibuFtp_<% cwStr(vIdx) %>"><% cwStr(aparrRecordTbl(IDX_CONNECT_NAME, vIdx)) %></label>
        
    </td>
    <input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_KIGYO_CODE, vIdx)) %>" />
    <input type="hidden" id="strKigyoName_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_KIGYO_NAME, vIdx)) %>" />
    <input type="hidden" id="strConnectCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_CONNECT_CODE, vIdx)) %>" />
</tr>
<%
End Sub
%>

<%
Sub asCreateHtml_MeisaiKosin_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiKosin_layer() 
'*  機能概要    : ポップアップレイヤー生成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Const IDX_KIGYO_CODE                = 0
    Const IDX_KIGYO_NAME                = 1
    Const IDX_CONNECT_CODE              = 2
    Const IDX_CONNECT_NAME              = 3

%>
    <%'レイヤメイン領域'%>
    <form id="frmInsert" name="frmInsert">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header">
                    企業コード
            </td>
            <td class="cell_field" nowrap>
				<label type="text" id="lblKigyoCode_Layer" name="lblKigyoCode_Layer"><% =aplngLinkCode %></label>
            	<input type="hidden" id="hidKigyoCode_Layer" name="hidKigyoCode_Layer" value="<% =aplngLinkCode %>" >
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    企業名称
            </td>
            <td class="cell_field" nowrap>
				<label type="text" id="lblKigyoName_Layer" name="lblKigyoName_Layer"><% cwStr(apKosinListTbl(IDX_KIGYO_NAME, uIdx)) %></label>
            	<input type="hidden" id="hidKigyoName_Layer" name="hidKigyoName_Layer" value="<% cwStr(apKosinListTbl(IDX_KIGYO_NAME, uIdx)) %>" >
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    外部連携先
            </td>
            <td class="cell_field" nowrap>
			    <select id="selectGaibu_Layer" name="selectGaibu_Layer" style="width:180px">
    		    <%If strConnectCode = "0" Then%>
				    <%Call csMakeTblList3(aparrGaibuFtpList, apintGaibuFtpListCnt, 0, 1, 0, 0 ,"" )%>
			    <%Else%>
				    <%Call csMakeTblList3(aparrGaibuFtpList, apintGaibuFtpListCnt, 0, 1, strConnectCode, 0 ,"" )%>
			    <%End If%>
			    </select>
            </td>
        	<input type="hidden" id="hidConnectCode_Layer" name="hidConnectCode_Layer" value="<% cwStr(apKosinListTbl(IDX_CONNECT_CODE, uIdx)) %>" >
        </tr>
        </table>
        <div style="width: 100%">
		    <%If strConnectCode = "0" Then%>
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgCmdInsert" class="img_button right" style="margin: 10px 10px 0px 0px;"
                 alt="登録" title="登録" />
		    <%Else%>
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgCmdUpdate" class="img_button right" style="margin: 10px 10px 0px 0px;"
                 alt="更新" title="更新" />
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgCmdDelete" class="img_button right" style="margin: 10px 10px 0px 0px;"
                 alt="削除" title="削除" />
		    <%End If%>
        </div>
    <input type="hidden" id="hidGaibuNm">
    <input type="hidden" id="hidMeisaiIdx" value="<% cwStr(apintMeisaiIdx) %>">

    </form>

<%
End Sub
%>

<%
Sub asCreate_GaibuSelectBox()
'************************************************************************
'*  関数名      : Sub asCreate_GaibuSelectBox() 
'*  機能概要    : 外部連携先セレクトボックス用データの取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xParameterList
	
	Set xParameterList = New ParameterList

	'--------------------------------------------------
	' 外部連携先セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     MNT_外部FTPサーバ接続情報.接続先CD "
	xSql = xSql & "    ,MNT_外部FTPサーバ接続情報.接続先名 "
	xSql = xSql & " FROM MNT_外部FTPサーバ接続情報 "
	xSql = xSql & " ORDER BY "
	xSql = xSql & "     MNT_外部FTPサーバ接続情報.接続先CD "

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintGaibuFtpListCnt, aparrGaibuFtpList,"（asCreate_GaibuSelectBox(kensakuLoad_meisai.asp)）",SESSION("PROCID"),apblnConst_DebugMode)
		case SQL_NG
			Set xParameterList = Nothing
			Response.End
			Exit Sub
	End Select
	
	Set xParameterList = Nothing
End Sub
%>

<%
Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>

