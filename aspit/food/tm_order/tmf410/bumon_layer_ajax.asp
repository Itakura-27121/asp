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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf410/const.asp"-->
<!--#INCLUDE FILE="../tmf410/default_html.asp"-->
<!--#INCLUDE FILE="../tmf410/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf410/function_tourokucopy_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : bumon_layer_ajax.asp
'*  機能概要    : 部門別設定レイヤーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.6.6 新規作成 by 原田
'************************************************************************
	'■定数宣言    
    Const P_CON_MEISAI_BUMONCD  = 0 '部門CD
    Const P_CON_MEISAI_BUMONNM  = 1 '部門名称
    Const P_CON_MEISAI_KUBUN_F  = 2 '制御区分(FROM)
    Const P_CON_MEISAI_KUBUN_T  = 3 '制御区分(TO)    
    
	'■変数宣言
	Dim aparrMeisaiData()       '明細表示データ
	Dim apMeisaiListCnt         '明細表示データ件数 
		
	Dim apstrSessionID          'セッションID
	Dim apintShoriMode          '処理モード
	Dim xResult				    '登録処理結果
	Dim xstrSystemdate          'システム日付    
	Dim xintHacchuCD_F          '発注分類コード（複写元）
	Dim xintColumnCD_F          '業態・店舗コード（複写元）
	Dim xintHacchuCD_T          '発注分類コード（複写先）
	Dim xintColumnCD_T          '業態・店舗コード（複写先）
	Dim xstrInitialTime         '初期表示時刻（通常時・ワーク登録時刻）
	Dim xintInitiaFlg           '一時保存データ有無フラグ
	Dim xintDirection           'ページ遷移方向【0:そのまま -1:前のページ 1:次のページ】
	Dim xlngRcdNum              '選択レコード
	Dim xintMaxCount            '表示件数
	Dim xintMode                '処理ﾓｰﾄﾞ（0:複写元表示 1:複写先比較）
	Dim xintUnit                '設定単位 (0;業態 1:店舗)
    		
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx
	
	'■値をセット	
	apstrSessionID = Session.SessionID  'SESSIONID	
	xstrSystemdate = cfSetDatetime()    'システム日付
	xResult        = "SQL_NG"             '処理結果
	
	'■POSTされた値を取得	
On Error Resume Next    
	apstrLogName    = cfRequestToCStr("strLogName")
	apstrKitenday   = cfRequestToCStr("strKitenDay")
	xstrInitialTime = cfRequestToCStr("strInitialTime")
	xintHacchuCD_F  = cfRequestToCInt("intHacchuCD_F", 0)
	xintColumnCD_F  = cfRequestToCInt("intColumnCD_F", 0)
	xintHacchuCD_T  = cfRequestToCInt("intHacchuCD_T", 0)
	xintColumnCD_T  = cfRequestToCInt("intColumnCD_T", 0)	
	xintDirection   = cfRequestToCInt("intDirection", 0)
	xlngRcdNum      = cfRequestToCLng("lngRcdNumber", 0)
	xintMaxCount    = cfRequestToCInt("intMaxCount", 15)
	xintMode        = cfRequestToCInt("intMode", 0)
	xintUnit        = cfRequestToCInt("intUnit", 1)
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
		
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asBumon_layer_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
    Select Case xResult
    Case SQL_NG
        'エラー表示
        Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
    Case SQL_DATA_NONE
        '検索結果無し
	    Call asCreateHtml_CreateMessageHtml(MSG_INF007)
    Case Else
        '処理成功
        If xintMode = 0 Then
            Call asCreateHtml_BumonSetting_layer_F()
        Else
            Call asCreateHtml_BumonSetting_layer_T()
        End If
    End Select 
	
Sub asBumon_layer_ajaxMain()
'************************************************************************
'*  関数名      : Sub asBumon_layer_ajaxMain() 
'*  機能概要    : 仕入先別設定画面メイン処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 14.6.6 新規作成 by 原田
'************************************************************************
	
	'一時保存データのデータ有無取得	
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_BUMON,xintInitiaFlg, xstrInitialTime) Then
        xResult = SQL_NG
        Exit Sub
    End If
 	
 	'明細表示データの取得
 	If xintMode = 0 Then
 	'複写元の明細から呼ばれた場合 		    
        Call asGetBumonMeisaiData_F()
    Else
    '複写先の明細から呼ばれた場合        	    
        Call asGetBumonMeisaiData_T() 
    End If
    
    
End Sub

Sub asGetBumonMeisaiData_F
'************************************************************************
'*  関数名      : Sub asGetBumonMeisaiData_F()
'*  機能概要    : 部門別設定データの取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        : 複写元から呼び出された場合
'*  更新履歴    : Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xMaster
    
    If xintInitiaFlg = 1 Then
        xMaster = "WM_部門発注分類選択_一時保存"
    Else
        xMaster = "M_部門発注分類選択"
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT " & xMaster & ".部門CD,M_部門.部門名称,M_発注分類.発注分類名称," & xMaster & ".規定値ﾌﾗｸﾞ"        
    xSql = xSql & " FROM " & xMaster
    xSql = xSql & " INNER JOIN M_部門 " 
    xSql = xSql & " ON  " & xMaster & ".部門CD = M_部門.部門CD "    
    xSql = xSql & " AND " & xMaster & ".企業CD = M_部門.企業CD "
    xSql = xSql & " AND " & xMaster & ".店舗CD = M_部門.店舗CD "
    xSql = xSql & " LEFT JOIN M_発注分類 "
    xSql = xSql & "  ON M_発注分類.企業CD = " & xMaster & ".企業CD "
    xSql = xSql & " AND M_発注分類.発注分類CD = " & xMaster & ".発注分類CD "
    xSql = xSql & " AND M_発注分類.店舗CD = " & xMaster & ".店舗CD "
    xSql = xSql & " AND " & xMaster & ".規定値ﾌﾗｸﾞ = 1 "
    xSql = xSql & " WHERE " & xMaster & ".企業CD = ? "        
    xSql = xSql & " AND " & xMaster & ".店舗CD = ?"
    xSql = xSql & " AND " & xMaster & ".発注分類CD = ?"
    xSql = xSql & " AND " & xMaster & ".業店判断ﾌﾗｸﾞ = 1"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    Call xParameterList.AddNumeric(xintColumnCD_F,4,0)	    '店舗CD…Numeric(4,0)
    Call xParameterList.AddNumeric(xintHacchuCD_F,4,0)	    '発注分類CD…Numeric(4,0)
    If xintInitiaFlg = 1 Then
        xSql = xSql & " AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
        xSql = xSql & " AND " & xMaster & ".作成日時 = ?"        
        Call xParameterList.AddVarchar(xstrInitialTime,19)	'一時保存データ作成日付…Varchar(19) 
    End If    
    xSql = xSql & " ORDER BY " & xMaster & ".部門CD"
    
    xResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"asGetBumonMeisaiData_F(siire_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) 
    Set xParameterList = Nothing
    
End Sub

Sub asGetBumonMeisaiData_T
'************************************************************************
'*  関数名      : Sub asGetBumonMeisaiData_T()
'*  機能概要    : 部門別設定データの取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        : 複写先から呼び出された場合
'*  更新履歴    : Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xMaster

    If xintInitiaFlg = 1 Then
        xMaster = "WM_部門発注分類選択_一時保存"
    Else
        xMaster = "M_部門発注分類選択"
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT M_部門.部門CD "
    xSql = xSql & "      , M_部門.部門名称"
    xSql = xSql & "      , CASE WHEN M_COPY_F.部門CD IS NOT NULL THEN '設定済' ELSE '' END "
    xSql = xSql & "      , CASE WHEN M_COPY_T.部門CD IS NOT NULL THEN '設定済' ELSE '' END "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT 企業CD, 部門CD, 部門名称 "
    xSql = xSql & "     FROM M_部門 "
    xSql = xSql & "     WHERE 企業CD = ? "
    xSql = xSql & "     AND 店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    Call xParameterList.AddNumeric(xintColumnCD_T,4,0)	    '複写先.店舗CD…Numeric(4,0)
    xSql = xSql & "     GROUP BY 企業CD, 部門CD, 部門名称 "
    xSql = xSql & " ) AS M_部門 "
    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT " & xMaster & ".企業CD "
    xSql = xSql & "               ," & xMaster & ".部門CD "
    xSql = xSql & "               , M_部門.部門名称 "
    xSql = xSql & "         FROM " & xMaster
    xSql = xSql & "         LEFT JOIN M_部門 "
    xSql = xSql & "            ON  " & xMaster & ".企業CD = M_部門.企業CD "
    xSql = xSql & "            AND " & xMaster & ".店舗CD = M_部門.店舗CD "
    xSql = xSql & "            AND " & xMaster & ".部門CD = M_部門.部門CD "    
    xSql = xSql & "         WHERE " & xMaster & ".企業CD = ? "
    xSql = xSql & "         AND " & xMaster & ".発注分類CD = ? "
    xSql = xSql & "         AND " & xMaster & ".業店判断ﾌﾗｸﾞ = 1 " '(店舗)
    xSql = xSql & "         AND " & xMaster & ".店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    Call xParameterList.AddNumeric(xintHacchuCD_F,4,0)	    '複写元.発注分類CD…Numeric(4,0)
    Call xParameterList.AddNumeric(xintColumnCD_F,4,0)	    '複写元.店舗CD…Numeric(4,0)
    If xintInitiaFlg = 1 Then
        xSql = xSql & "     AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
        xSql = xSql & "     AND " & xMaster & ".作成日時 = ?"        
        Call xParameterList.AddVarchar(xstrInitialTime,19)	'一時保存データ作成日付…Varchar(19) 
    End If    
    xSql = xSql & "     ) AS M_COPY_F "
    xSql = xSql & "     ON M_部門.企業CD = M_COPY_F.企業CD "
    xSql = xSql & "     AND M_部門.部門CD = M_COPY_F.部門CD "
    xSql = xSql & "     AND M_部門.部門名称 = M_COPY_F.部門名称 "
    
    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT M_部門発注分類選択.企業CD "
    xSql = xSql & "               ,M_部門発注分類選択.部門CD "
    xSql = xSql & "               ,M_部門.部門名称 "
    xSql = xSql & "         FROM M_部門発注分類選択 "
    xSql = xSql & "         LEFT JOIN M_部門 "
    xSql = xSql & "            ON  M_部門発注分類選択.企業CD = M_部門.企業CD "
    xSql = xSql & "            AND M_部門発注分類選択.店舗CD = M_部門.店舗CD "
    xSql = xSql & "            AND M_部門発注分類選択.部門CD = M_部門.部門CD "    
    xSql = xSql & "         WHERE M_部門発注分類選択.企業CD = ? "
    xSql = xSql & "         AND M_部門発注分類選択.発注分類CD = ? "
    xSql = xSql & "         AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = ? "
    xSql = xSql & "         AND M_部門発注分類選択.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    Call xParameterList.AddNumeric(xintHacchuCD_T,4,0)	    '複写先.発注分類CD…Numeric(4,0)
    Call xParameterList.AddNumeric(xintUnit,1,0)	        '複写先.発注分類設定単位…Numeric(1,0)
    Call xParameterList.AddNumeric(xintColumnCD_T,4,0)	    '複写先.店舗CD…Numeric(4,0)
    xSql = xSql & "     ) AS M_COPY_T "
    xSql = xSql & "     ON M_部門.企業CD = M_COPY_T.企業CD "
    xSql = xSql & "     AND M_部門.部門CD = M_COPY_T.部門CD "
    xSql = xSql & "     AND M_部門.部門名称 = M_COPY_T.部門名称 "
    xSql = xSql & " WHERE M_部門.企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND ( "
    xSql = xSql & "     M_COPY_F.企業CD IS NOT NULL "
    xSql = xSql & "     OR M_COPY_T.企業CD IS NOT NULL "
    xSql = xSql & " ) "
    xSql = xSql & " ORDER BY 部門CD "  
    
    xResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"asGetBumonMeisaiData_T(siire_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) 
    Set xParameterList = Nothing
    
End Sub

Sub asCreateHtml_BumonSetting_layer_F()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BumonSetting_layer_F() 
'*  機能概要    : 部門別設定画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        : 複写元
'*  更新履歴    : Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	
' 現在ページ
	xPage = xlngRcdNum/xintMaxCount + 1
' 総ページ数
	xPageMax = (apMeisaiListCnt + xintMaxCount - 1) \ xintMaxCount
' ボタン表示制御
	If xResult = BUTTON_BACK Or xResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xResult = BUTTON_NEXT Or xResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<%
'--------------------------------------------------
' ページ切替部
'--------------------------------------------------
%>
<div id="divPageButtons">
	<table style="width:500px;">
	<tr>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			onclick="asPageButton(this.id,1,0);"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" 
			onclick="asPageButton(this.id,1,0);"/>
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asPageChange(this.value,1,0);">
			<% If apMeisaiListCnt > 0 Then %>
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = apMeisaiListCnt %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			onclick="asPageButton(this.id,1,0);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			onclick="asPageButton(this.id,1,0);"/>
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="selKensu_Bumon" onchange="asRecordChange(this.value,1,0);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="idDisplayMeisai">
    <table class="tbl_radius tbl_shadow tbl_border" style="width:480px">
	    <colgroup>
		    <col width="100px"><!--部門コード-->
		    <col width="180px"><!--部門名称-->	   
	    </colgroup>

	    <!-- ヘッダ部 -->
	    <tr>
		    <td class="common_search_cell_header cell_center" nowrap>部門コード</td>
		    <td class="common_search_cell_header cell_center" nowrap>部門名称</td>
	    </tr>

	    <!-- データ部 -->
	    <% For xIdx = 0 To ubound(aparrMeisaiData,2) %>
            <tr>
                <td class="cell_field cell_right" nowrap> 
                    <%= aparrMeisaiData(0,xIdx) %>
                </td>
                <td class="cell_field cell_left" nowrap> 
                    <%= aparrMeisaiData(1,xIdx) %>
                </td>
            </tr>            
        <% Next %>
    </table>
    <!--hidden項目-->
    <input type="hidden" id="hidMaxPage_B_To" value="<%=xPageMax%>" /> <!--最大ページ数-->
    <input type="hidden" id="hidRcdNum_B_To"  value="<%=xlngRcdNum%>" /> <!--表示開始レコード-->
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_BumonSetting_layer_T()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BumonSetting_layer_T() 
'*  機能概要    : 部門別設定画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        : 複写先
'*  更新履歴    : Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xClass
	
' 現在ページ
	xPage = xlngRcdNum/xintMaxCount + 1
' 総ページ数
	xPageMax = (apMeisaiListCnt + xintMaxCount - 1) \ xintMaxCount
' ボタン表示制御
	If xResult = BUTTON_BACK Or xResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xResult = BUTTON_NEXT Or xResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<%
'--------------------------------------------------
' ページ切替部
'--------------------------------------------------
%>
<div id="divPageButtons">
	<table style="width:500px;">
	<tr>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			onclick="asPageButton(this.id,1,1);"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" 
			onclick="asPageButton(this.id,1,1);"/>
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asPageChange(this.value,1,1);">
			<% If apMeisaiListCnt > 0 Then %>
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = apMeisaiListCnt %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			onclick="asPageButton(this.id,1,1);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			onclick="asPageButton(this.id,1,1);"/>
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="selKensu_Bumon" onchange="asRecordChange(this.value,1,1);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="idDisplayMeisai">
    <table class="tbl_radius tbl_shadow tbl_border" style="width:560px">
	    <colgroup>
		    <col width="100px"><!--部門コード-->
		    <col width="180px"><!--部門名称-->
		    <col width="120px"><!--表示制御-->
		    <col width="120px"><!--複写元-->
		    <col width="120px"><!--複写先-->		   
	    </colgroup>

	    <!-- ヘッダ部 -->
	    <tr>
		    <td rowspan="2" class="common_search_cell_header cell_center" nowrap>部門コード</td>
		    <td rowspan="2" class="common_search_cell_header cell_center" nowrap>部門名称</td>
		    <td colspan="2" class="common_search_cell_header cell_center" nowrap>表示制御</td>
		</tr>
		<tr>
		    <td             class="common_search_cell_header cell_center" nowrap>複写元</td>
		    <td             class="common_search_cell_header cell_center" nowrap>複写先</td>
	    </tr>

	    <!-- データ部 -->
	    <% 
	    For xIdx = 0 To ubound(aparrMeisaiData,2) %>
            <tr>
                <td class="cell_field cell_right" nowrap> 
                    <%= aparrMeisaiData(P_CON_MEISAI_BUMONCD,xIdx) %>
                </td>
                <td class="cell_field cell_left" nowrap> 
                    <%= aparrMeisaiData(P_CON_MEISAI_BUMONNM,xIdx) %>
                </td>
                <td class="cell_field cell_center" nowrap> 
                    <%= aparrMeisaiData(P_CON_MEISAI_KUBUN_F,xIdx) %>
                </td>
                <%If aparrMeisaiData(P_CON_MEISAI_KUBUN_F,xIdx) <> aparrMeisaiData(P_CON_MEISAI_KUBUN_T,xIdx) Then
                    xClass = "cell_ChangeColumn"
                  Else
                    xClass = "cell_field"
                  End If%>
                <td class="<%=xClass %> cell_center" nowrap> 
                    <%= aparrMeisaiData(P_CON_MEISAI_KUBUN_T,xIdx) %>
                </td>
            </tr>            
        <% Next %>
    </table>
    <!--hidden項目-->
    <input type="hidden" id="hidMaxPage_B" value="<%=xPageMax%>" /> <!--最大ページ数-->
    <input type="hidden" id="hidRcdNum_B"  value="<%=xlngRcdNum%>" /> <!--表示開始レコード-->
    <input type="hidden" id="hidHacchuCd_B_To" value="<%=xintHacchuCD_T %>" /> <!--発注分類コード（複写先）-->
    <input type="hidden" id="hidColumnCD_B_To" value="<%=xintColumnCD_T %>" /> <!--業態・店舗コード（複写先）-->	
</div>
<%
End Sub
%>