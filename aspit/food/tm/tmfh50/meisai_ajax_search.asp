<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfh50/const.asp"-->
<!--#INCLUDE FILE="../tmfh50/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfh50/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*              : Rev 21.6.2  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
'************************************************************************
	'■変数宣言
	Dim apintWkCreate                   'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	Dim apintListCnt
	Dim apstrListTbl()                  'ワーク取得結果テーブル
	Dim apblnOyaExistFlg                '親存在フラグ
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
'	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName		= cfRequestToCStr("strLogName")
    apstrSessionId      = cfRequestToCStr("strSessionId")
    apstrSakuseiDate    = cfRequestToCStr("strSakuseiDate")
    apintWkCreate       = cfRequestToCInt("intWkCreate", 0)

    apstrData_SinseiId  = cfRequestToCStr("strData_SinseiId")
    apstrData_HuyoCd    = cfRequestToCStr("strData_HuyoCd")
    apstrData_Kyakka    = cfRequestToCStr("strData_Kyakka")
    apstrData_OyaCd     = cfRequestToCStr("strData_OyaCd")
    
    apintPageHoukou     = cfRequestToCInt("intPageHoukou", 0)
    aplngRcdNumber	    = cfRequestToCInt("lngRcdNumber", 0)
	apintMaxCount       = cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	
'	Set objBASP = Nothing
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
	
	'----------------------------------------------
	'　ワークテーブル・明細表示
	'----------------------------------------------
    apintReturn = SQL_SUCCESS
    
    '初期検索時
    If Cint(apintWkCreate) = 1 Then
        'ワークテーブル削除
        Call asDelete_WkTable

        If CInt(apintReturn) <> SQL_NG Then
            'ワークテーブル作成
            Call asMake_WkTable
        End If
    Else
        'ワークテーブル更新
        Call asUpdate_WkTable
    End If
    
    If CInt(apintReturn) <> SQL_NG Then
        'ワークテーブルデータ取得
        Call asSelectList_WkTable
    End If
	

	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintReturn
	Case SQL_NG		    'エラー発生
	    Response.Write("err")
	    Response.End
	Case SQL_DATA_NONE	'検索結果無し
	    Response.Write("data_none")
	    Response.End
	Case ELSE	'検索成功
		Call asCreateHtml_Meisai_Search()
	    Response.End
	End Select

	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	
Sub asDelete_WkTable()
'************************************************************************
'*  関数名      : Sub asDelete_WkTable()
'*  機能概要    : ワークテーブルの削除
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
    
    Set xParameterList = New ParameterList

	'--------------------------------------------------------
	' データ削除処理を実行
	'--------------------------------------------------------
	xSql = " DELETE FROM "
	xSql = xSql & " WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & " WHERE "
	xSql = xSql & "       SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	xSql = xSql & "   AND 作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSakuseiDate, 19)
	
	If Not(cfExecSql_Param(xSql, xParameterList, apintListCnt, "afDelete_WkTable(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBエラー
		apintReturn = SQL_NG
	End If
	
	Set xParameterList = Nothing   
End Sub

Sub asMake_WkTable()
'************************************************************************
'*  関数名      : Sub asMake_WkTable()
'*  機能概要    : ワークテーブルの作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*              : Rev 21.6.2  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
'************************************************************************

    'セッションID
    apstrSessionId = Session.sessionid
    '作成日時
    apstrSakuseiDate = cfSetDatetime()

    Set xParameterList = New ParameterList

	'--------------------------------------------------------
	' データ登録処理を実行
	'--------------------------------------------------------
	xSql = " INSERT INTO "
	xSql = xSql & " WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[申請ID]"
    xSql = xSql & ",[ステータス]"
    xSql = xSql & ",[申請者企業CD]"
    xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",[申請仕入先CD]"
    xSql = xSql & ",[申請営業所名]"
    xSql = xSql & ",[申請営業所カナ名]"
	xSql = xSql & ",[付与営業所CD]"
    xSql = xSql & ",[却下フラグ]"
    xSql = xSql & ",[確認結果区分]"
    xSql = xSql & ",[取引仕入先自社管理CD]"
    xSql = xSql & ") "

    'SELECT文
	xSql = xSql & " SELECT "
	xSql = xSql & "       '" & apstrSakuseiDate & "'"              '作成日時
	xSql = xSql & "       ,'" & apstrSessionId & "'"                'SESSIONID
	xSql = xSql & "       ,TS_KANRI.申請ID"                         '申請ID
	xSql = xSql & "       ,TS_KANRI.ｽﾃｰﾀｽ"                          'ステータス
	xSql = xSql & "       ,TS_KANRI.申請者企業CD"                   '申請者企業CD
	xSql = xSql & "       ,M_SIRE.仕入先名称"                       '仕入先名称	
	xSql = xSql & "       ,NULL"                                    '申請仕入先CD
	xSql = xSql & "       ,TS_SIREUSER.取引営業所名称"              '申請営業所名
	xSql = xSql & "       ,TS_MASTER.営業所ｶﾅ名称"                  '申請営業所カナ名
	xSql = xSql & "       ,NULL"                                    '付与営業所CD
	xSql = xSql & "       ,0"                                       '却下フラグ
	xSql = xSql & "       ,0"                                       '確認結果区分
	xSql = xSql & "       ,TS_SIREUSER.取引仕入先自社管理CD"        '取引仕入先自社管理CD
	xSql = xSql & "   FROM "
	xSql = xSql & "        M_登録申請管理 TS_KANRI "
	xSql = xSql & "  INNER JOIN M_登録申請管理_仕入先ﾕｰｻﾞ_取引営業所 TS_SIREUSER "
	xSql = xSql & "     ON TS_KANRI.申請ID = TS_SIREUSER.申請ID"
	xSql = xSql & "  INNER JOIN M_登録申請_仕入先営業所マスタ TS_MASTER "
	xSql = xSql & "     ON TS_KANRI.申請ID = TS_MASTER.申請ID"
	xSql = xSql & "  LEFT JOIN M_仕入先 M_SIRE "
	xSql = xSql & "     ON TS_KANRI.申請者企業CD =  M_SIRE.仕入先CD "

    'WHERE文
	xSql = xSql & "  WHERE "
	xSql = xSql & "        TS_KANRI.ｽﾃｰﾀｽ = 1 "

	If Not(cfExecSql_Param(xSql, xParameterList, apintListCnt, "afMake_WkTable(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBエラー
		apintReturn = SQL_NG
	End If
	
	Set xParameterList = Nothing   
End Sub

Sub asSelectList_WkTable()
'************************************************************************
'*  関数名      : Sub asSelectList_WkTable()
'*  機能概要    : ワークテーブルの取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*              : Rev 21.6.2  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
'************************************************************************

    Set xParameterList = New ParameterList

	'--------------------------------------------------------
	' データ取得処理を実行
	'--------------------------------------------------------
	xSql = " SELECT "
	xSql = xSql & "      申請ID"

    'ステータスを文字列に変換
	xSql = xSql & "     ,CASE "
	xSql = xSql & "      WHEN ステータス = 1 THEN "
	xSql = xSql & "           '申請中' "
	xSql = xSql & "      WHEN ステータス = 2 THEN "
	xSql = xSql & "           '取下げ' "
	xSql = xSql & "      WHEN ステータス = 9 THEN "
	xSql = xSql & "           '登録済み' "
	xSql = xSql & "      ELSE "
	xSql = xSql & "           'エラー' "
	xSql = xSql & "      END AS ステータス "

	xSql = xSql & "     ,申請仕入先CD"
	xSql = xSql & "     ,申請営業所名"
	xSql = xSql & "     ,付与営業所CD"
	xSql = xSql & "     ,却下フラグ"
	xSql = xSql & "     ,取引仕入先自社管理CD"
	xSql = xSql & "     ,申請者企業CD"
	xSql = xSql & "     ,仕入先名称"
	
	xSql = xSql & " FROM WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & " WHERE "
	xSql = xSql & "       SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	xSql = xSql & "   AND 作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSakuseiDate, 19)
	xSql = xSql & " ORDER BY "
	xSql = xSql & "          申請者企業CD"
	xSql = xSql & "         ,取引仕入先自社管理CD"
	xSql = xSql & "         ,申請営業所カナ名"
	xSql = xSql & "         ,申請ID"

	'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
	apintReturn = cfMkSearchTbl_Param(xSql, _
									  xParameterList, _
									  apintPageHoukou, _
									  apintMaxCount, _
									  aplngRcdNumber, _
									  apintRcdCount, _
									  apstrListTbl, _
									  "asSelectList_WkTable(meisai_ajax_search.asp)", _
									  apstrLogName, _
									  apblnConst_DebugMode)
	
	'データ検索結果
	apintSearchResult = apintReturn

	Set xParameterList = Nothing   
End Sub
	
Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索処理結果HTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*              : Rev 21.6.2  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
'************************************************************************
Dim xMaxCount			'データ表示件数
Dim xRcdNumber			'データレコード位置
Dim xRcdCount			'データ数
Dim xSearchResult		'データ検索結果
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前ページボタン表示スタイル
Dim xVisibleBtnNext		'次ページボタン表示スタイル

Dim xCheckFlg           '却下チェックフラグ
Dim xSireKigyoCd		'申請者企業CD
Dim xSireName			'仕入先名称

	xMaxCount = apintMaxCount
	xRcdNumber = aplngRcdNumber
	xRcdCount = apintRcdCount
	xSearchResult = apintSearchResult
	xSireKigyoCd = 0

	' 現在ページ
	xPage = xRcdNumber/xMaxCount + 1
	' 総ページ数
	xPageMax = (xRcdCount + xMaxCount - 1) \ xMaxCount
	' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

<div id="divPatternPageButtons">
	<table>
	<tr>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_MEISAI %>');" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_MEISAI %>');" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selPage" class="selNum4" onchange="asPageMove(this, '<%=P_CON_SHORI_MODE_MEISAI %>');" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = xRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_MEISAI %>');" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_MEISAI %>');" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selMaxCount" class="selNum3" onchange="asOnChange_MaxCount(this.value, '<%=P_CON_SHORI_MODE_MEISAI %>');">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidMaxCount"      value="<% = apintMaxCount %>" />
	<input type="hidden" id="hidRcdNumber"     value="<% = aplngRcdNumber %>" />
	<input type="hidden" id="hidPageMax"       value="<% = xPageMax %>" />
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisaiMain" class="divMeisaiMain">
    <table class="tbl_radius tbl_shadow tbl_border" style="width:700px;">
    <colgroup>
	    <col width="80px">
	    <col width="180px">
	    <col width="250px">
	    <col width="100px">
	    <col width="*">
    </colgroup>
    <tr>
	    <td class="sub_cell_header cell_center">
		    ステータス
	    </td>
	    <td class="sub_cell_header cell_center">
		    申請仕入先名
	    </td>
	    <td class="sub_cell_header cell_center">
		    申請営業所名
	    </td>
	    <td class="sub_cell_header cell_center">
		    付与営業所CD
	    </td>
	    <td class="sub_cell_header cell_center">
		    却下
	    </td>
    </tr>
<%
    For xIdx = 0 To Ubound(apstrListTbl, 2)
	    If CLng(xSireKigyoCd) <> CLng(apstrListTbl(P_CON_COL_SEARCH_SIRE_CD, xIdx)) Then
	        xSireKigyoCd = apstrListTbl(P_CON_COL_SEARCH_SIRE_CD, xIdx)
	        xSireName = apstrListTbl(P_CON_COL_SEARCH_SIRE_NM, xIdx)
%>
		    <tr>
			    <td colspan="5" bgcolor="#FF6600" height="25px">
			    	<font color="White">
			    		<% = "　申請元仕入先：（" & xSireKigyoCd & ")" & xSireName %>
			    	</font>
			    </td>
		    </tr>
<%
        End If
%>
        <tr>
	        <td class="sub_cell_field cell_center">
		        <% = apstrListTbl(P_CON_COL_SEARCH_STATUS, xIdx) %>
	        </td>
	        <td class="sub_cell_field cell_left">
		        <%  '親リスト取得
		            Call asGet_OyaList(xIdx)
		        %>
	        </td>
	        <td class="sub_cell_field cell_left">
		        <% = apstrListTbl(P_CON_COL_SEARCH_SINSEI_NM, xIdx) %>
	        </td>
	        <td class="sub_cell_field cell_center">
	            <%
	            If apblnOyaExistFlg = True Then
	            %>
		        <input type="text" name="txtHuyoCd" id="txtHuyoCd_<% = xIdx %>" maxlength="3" style="width:95%;"
                       onchange="$('#hidHuyoCd_<% = xIdx %>').val(this.value);"
		               class="txtNum3 txt_left 
                       <%
                       If CInt(apstrListTbl(P_CON_COL_SEARCH_KYAKKA, xIdx)) = 1 Then
                       %>
                       txtDisabled
                       <%
                       End If
                       %>"
		               value="<% = apstrListTbl(P_CON_COL_SEARCH_HUYO_CD, xIdx) %>"
                       <%
                       If CInt(apstrListTbl(P_CON_COL_SEARCH_KYAKKA, xIdx)) = 1 Then
                       %>
                       disabled
                       <%
                       End If
                       %>
		        />
	            <input type="hidden" name="HuyoCd" id="hidHuyoCd_<% = xIdx %>" value="<% = apstrListTbl(P_CON_COL_SEARCH_HUYO_CD, xIdx) %>">
	            <%
	            Else
	            %>
	            <input type="hidden" name="HuyoCd" id="hidHuyoCd_<% = xIdx %>" value="">
	            <%
	            End If
	            %>
	        </td>
	        <td class="sub_cell_field cell_center">
		        <input type="checkbox" id="chkKyakka_<% = xIdx %>" value="1" onclick="asOnClick_chkKyakka('<% = xIdx %>');"
				<%= cfCompareToChecked(CInt(apstrListTbl(P_CON_COL_SEARCH_KYAKKA, xIdx)), 1) %>
				/>
	        </td>
	        <input type="hidden" namd="SinseiId" id="hidSinseiId_<% = xIdx %>" value="<% = apstrListTbl(P_CON_COL_SEARCH_SINSEI_ID, xIdx) %>">
        </tr>
<%
    Next
%>
    </table>
</div>
<input type="hidden" id="hidSessionId"            value="<% = apstrSessionId %>" />
<input type="hidden" id="hidSakuseiDate"          value="<% = apstrSakuseiDate %>" />
<input type="hidden" id="hidDataListCnt"          value="<% = Ubound(apstrListTbl, 2) %>" />
<input type="hidden" id="hidInputMeisaiModify" />

<%
End Sub

Sub asGet_OyaList(vSelIndex)
'************************************************************************
'*  関数名      : Sub asGet_OyaList()
'*  機能概要    : 親の申請リストを取得し、セレクトボックス表示する
'*  引数        : vSelIndex : 選択行
'*  　　        : vDefaultValue : 初期選択行
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
Dim xintListCnt
Dim xstrList()
Dim xIdy
Dim xDefaultValue

    apblnOyaExistFlg = False

    Set xParameterList = New ParameterList

	xSql = " SELECT "
	xSql = xSql & "       M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先CD"
	xSql = xSql & "      ,M_仕入先.仕入先名称"
	xSql = xSql & "  FROM M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先"
	xSql = xSql & " INNER JOIN M_仕入先 ON "
	xSql = xSql & "       M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & "  LEFT JOIN M_登録申請_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所 ON "
	xSql = xSql & "       M_登録申請_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所.仕入先CD = M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.仕入先CD"

	xSql = xSql & " WHERE "
	xSql = xSql & "        M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD  = ?"
	Call xParameterList.AddVarchar(apstrListTbl(P_CON_COL_SEARCH_KANRI_CD, vSelIndex), 20)
	xSql = xSql & "   AND M_登録申請_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所.申請ID  = ?"
	Call xParameterList.AddNumeric(apstrListTbl(P_CON_COL_SEARCH_SINSEI_ID, vSelIndex), 32, 0)
	

	'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
	apintReturn = cfMkArraySearchData_Param(xSql, _
	                                        xParameterList, _
	                                        xintListCnt, _
	                                        xstrList, _
	                                        "asGet_OyaList(meisai_ajax_search.asp)", _
	                                        apstrLogName, _
	                                        apblnConst_DebugMode)
	
	Set xParameterList = Nothing

    If apintReturn = SQL_SUCCESS Then
        apblnOyaExistFlg = True
    
        If Ubound(xstrList, 2) > 0 Then
%>
	        <select id="selOyaCd_<% = vSelIndex %>" class="sel_100per" onchange="$('#hidOyaCd_<% = vSelIndex %>').val(this.value);"
               <%
               If CInt(apstrListTbl(P_CON_COL_SEARCH_KYAKKA, vSelIndex)) = 1 Then
               %>
               disabled
               <%
               End If
               %>
	        >
                <option value="<% = P_CON_OYA_OUTSIDE %>"></option>
<%
                For xIdy = 0 To Ubound(xstrList, 2)
%>
	                <option value="<% = xstrList(0, xIdy) %>" 
				    <%= cfCompareToSelected(cfNullToDefault(apstrListTbl(P_CON_COL_SEARCH_OYA_CD, vSelIndex),P_CON_OYA_OUTSIDE), xstrList(0, xIdy)) %>>
				    <% = xstrList(1, xIdy) %></option>
<%
                Next
%>
	        </select>
<%
            xDefaultValue = apstrListTbl(P_CON_COL_SEARCH_OYA_CD, vSelIndex)
        Else
%>
            <label><% = xstrList(1, 0) %></label>
<%
            xDefaultValue = xstrList(0, 0)
        End If
%>
        <input type="hidden" id="hidOyaCd_<%=vSelIndex %>" value="<%=xDefaultValue %>"/>
<%
    Else
%>
        <font color="red"><%=P_CON_OYANONE_MSG %></font>
        <input type="hidden" id="hidOyaCd_<%=vSelIndex %>" value=""/>
<%
    End If	
     
End Sub
%>