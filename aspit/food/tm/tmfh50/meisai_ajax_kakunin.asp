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
'*  ファイル名  : meisai_ajax_kakunin.asp
'*  機能概要    : 確認処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*              : Rev 21.6.2  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
'************************************************************************
	'■変数宣言

	Dim apintWkUpdate                   'Wk更新ﾌﾗｸﾞ【0:更新しない 1:更新する】
	Dim apintListCnt
	Dim apstrListTbl()                  'ワーク取得結果テーブル
	Dim apintTaisyoDataCnt              '対象データカウント(背景色グレーの明細は除く)
		
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
'	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName		= cfRequestToCStr("strLogName")
    apstrSessionId      = cfRequestToCStr("strSessionId")
    apstrSakuseiDate    = cfRequestToCStr("strSakuseiDate")
    apintWkUpdate       = cfRequestToCInt("intWkUpdate", 0)

    apstrData_SinseiId  = cfRequestToCStr("strData_SinseiId")
    apstrData_HuyoCd    = cfRequestToCStr("strData_HuyoCd")
    apstrData_Kyakka    = cfRequestToCStr("strData_Kyakka")
    apstrData_OyaCd     = cfRequestToCStr("strData_OyaCd")
    
    apintPageHoukou     = cfRequestToCInt("intPageHoukou", 0)
    aplngRcdNumber	    = cfRequestToCInt("lngRcdNumber", 0)
	apintMaxCount       = cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	
'	Set objBASP = Nothing
On Error GoTo 0

    apintTaisyoDataCnt = 0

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
	'　ワークテーブル更新
	'----------------------------------------------
    '初期表示時
    If Cint(apintWkUpdate) = 1 Then
    	Call asUpdate_WkTable
    End If
				        
	
	'----------------------------------------------
	'　ワークテーブル登録データのチェック
	'----------------------------------------------
    If CInt(apintReturn) <> SQL_NG Then
	    Call asCheckData_WkTable
	End If
				        
	
	'----------------------------------------------
	'　ワークテーブルの取得
	'----------------------------------------------
    If CInt(apintReturn) <> SQL_NG Then
	    Call asSelectList_WkTable
	End If
				        
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	

	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintReturn
	Case SQL_NG		    'エラー発生
		Call asCreateHtml_Meisai_Disp(MSG_ERR001)
	    Response.End
	Case SQL_DATA_NONE	'検索結果無し
		Call asCreateHtml_Meisai_Disp(P_CON_KAKUTEI_ERROR)
	    Response.End
	Case ELSE	'検索成功
		Call asCreateHtml_Meisai_Kakunin()
	    Response.End
	End Select
	

Sub asCheckData_WkTable()
'************************************************************************
'*  関数名      : Sub asCheckData_WkTable()
'*  機能概要    : ワークテーブル登録データのチェック
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************

	'--------------------------------------------------------
	' 確認対象データの存在チェック
	'--------------------------------------------------------
    Call asSelectKakutei_WkTable

    If apintReturn <> SQL_SUCCESS Then
	    Set xParameterList = Nothing   
        Exit Sub
    End If

    Set xParameterList = New ParameterList

	'--------------------------------------------------------------
	' 付与コードが既に使用済みの場合、確認結果区分を「1」に更新
	'--------------------------------------------------------------

    'マスタに登録済み
	xSql = " UPDATE WTM_登録申請一覧_仕入先営業所マスタ SET "
	xSql = xSql & " 確認結果区分 =?"
	Call xParameterList.AddNumeric(1, 1, 0)
	xSql = xSql & "  FROM WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & " INNER JOIN M_仕入先営業所 ON "
	xSql = xSql & "       WTM_登録申請一覧_仕入先営業所マスタ.申請仕入先CD = M_仕入先営業所.仕入先CD"
	xSql = xSql & "   AND WTM_登録申請一覧_仕入先営業所マスタ.付与営業所CD = M_仕入先営業所.営業所CD"
	xSql = xSql & " WHERE "
	xSql = xSql & "       SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	xSql = xSql & "   AND 作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSakuseiDate, 19)

    If Not(cfExecSql_Param(xSql, _
                           xParameterList, _
                           apintListCnt, _
                           "asCheckData_WkTable(meisai_ajax_kakunin.asp)", _
                           apstrLogName, _
                           apblnConst_DebugMode)) Then
	    'DBエラー
    	apintReturn = SQL_NG
	    Set xParameterList = Nothing   
        Exit Sub
    End If
	
	xParameterList.Clear()

    '画面で同じ付与コードを入力
	xSql = " UPDATE WTM_登録申請一覧_仕入先営業所マスタ SET "
	xSql = xSql & " 確認結果区分 =?"
	Call xParameterList.AddNumeric(1, 1, 0)
	xSql = xSql & "  FROM WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "            (SELECT "
	xSql = xSql & "                    COUNT(*) 件数 "
	xSql = xSql & "                   ,申請仕入先CD "
	xSql = xSql & "                   ,MAX(付与営業所CD) AS 付与営業所CD "
	xSql = xSql & "               FROM WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & "              WHERE "
	xSql = xSql & "                    SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	xSql = xSql & "                AND 作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSakuseiDate, 19)
	xSql = xSql & "                AND 付与営業所CD IS NOT NULL "
	xSql = xSql & "              GROUP BY 申請仕入先CD, 付与営業所CD ) 付与CD件数取得 ON "
	xSql = xSql & "       WTM_登録申請一覧_仕入先営業所マスタ.申請仕入先CD = 付与CD件数取得.申請仕入先CD"
	xSql = xSql & "   AND WTM_登録申請一覧_仕入先営業所マスタ.付与営業所CD = 付与CD件数取得.付与営業所CD"
	xSql = xSql & " WHERE "
	xSql = xSql & "       SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	xSql = xSql & "   AND 作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSakuseiDate, 19)
	xSql = xSql & "   AND 付与CD件数取得.件数 > 1 "

    If Not(cfExecSql_Param(xSql, _
                           xParameterList, _
                           apintListCnt, _
                           "asCheckData_WkTable(meisai_ajax_kakunin.asp)", _
                           apstrLogName, _
                           apblnConst_DebugMode)) Then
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
	xSql = xSql & "     ,M_仕入先.仕入先名称 AS 申請仕入先名"
	xSql = xSql & "     ,申請営業所名"
	xSql = xSql & "     ,付与営業所CD"
	xSql = xSql & "     ,却下フラグ"

    '確認結果区分を文字列に変換
	xSql = xSql & "     ,CASE "
	xSql = xSql & "      WHEN 確認結果区分 = 1 THEN "
	xSql = xSql & "           '" & P_CON_HUYO_ERROR & "' "
	xSql = xSql & "      ELSE "
	xSql = xSql & "           '' "
	xSql = xSql & "      END AS メッセージ "

	xSql = xSql & "     ,申請者企業CD"
	xSql = xSql & "     ,WTM_登録申請一覧_仕入先営業所マスタ.仕入先名称"

	xSql = xSql & " FROM WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & " LEFT JOIN M_仕入先"
	xSql = xSql & "        ON WTM_登録申請一覧_仕入先営業所マスタ.申請仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & " WHERE "
	xSql = xSql & "       SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	xSql = xSql & "   AND 作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSakuseiDate, 19)
	xSql = xSql & "   AND 確認結果区分  <> ?"
	Call xParameterList.AddNumeric(0, 1, 0)
	xSql = xSql & " ORDER BY "
	xSql = xSql & "          申請者企業CD"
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
									  "asSelectList_WkTable(meisai_ajax_kakunin.asp)", _
									  apstrLogName, _
									  apblnConst_DebugMode)

	'データ検索結果
	apintSearchResult = apintReturn

	Set xParameterList = Nothing   
End Sub
	
Sub asCreateHtml_Meisai_Kakunin()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Kakunin()
'*  機能概要    : 確認画面表示結果HTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*              : Rev 21.6.2  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
'************************************************************************
Dim xIdx
Dim xMaxCount			'データ表示件数
Dim xRcdNumber			'データレコード位置
Dim xRcdCount			'データ数
Dim xSearchResult		'データ検索結果
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前ページボタン表示スタイル
Dim xVisibleBtnNext		'次ページボタン表示スタイル
Dim xFieldColor         '背景色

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
<div id="divKakuteiMsg">
	<table height="25px">
	<tr>
		<td>
			<table class="tbl_radius tbl_shadow tbl_border">
			<tr><td class="cell_field cell_field_gray cell_left" width="45px"></td></tr>
			</table>
		</td>
		<td width="300px">
			・・・確定対象外
		</td>
	</tr>
	</table>
</div>

<div id="divPatternPageButtons">
	<table>
	<tr>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_KAKUNIN %>');" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_KAKUNIN %>');" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selPage" class="selNum4" onchange="asPageMove(this, '<%=P_CON_SHORI_MODE_KAKUNIN %>');" style="vertical-align:middle;">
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
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_KAKUNIN %>');" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove(this, '<%=P_CON_SHORI_MODE_KAKUNIN %>');" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selMaxCount" class="selNum3" onchange="asOnChange_MaxCount(this.value, '<%=P_CON_SHORI_MODE_KAKUNIN %>');">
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
    <table class="tbl_radius tbl_shadow tbl_border" style="width:1100px;">
    <colgroup>
	    <col width="300px">
	    <col width="300px">
	    <col width="100px">
	    <col width="50px">
	    <col width="*">
    </colgroup>
    <tr>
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
	    <td class="sub_cell_header cell_center">
		    メッセージ
	    </td>
    </tr>
<%
    For xIdx = 0 To Ubound(apstrListTbl, 2)
        'メッセージが表示される場合は背景色はグレー
        xFieldColor = ""
        If apstrListTbl(P_CON_COL_KAKUNIN_MESSAGE, xIdx) <> "" Then
            xFieldColor = "cell_field_gray"
        Else
            apintTaisyoDataCnt = apintTaisyoDataCnt + 1
        End If

        If CLng(xSireKigyoCd) <> CLng(apstrListTbl(P_CON_COL_KAKUNIN_SIRE_CD, xIdx)) Then
            xSireKigyoCd = apstrListTbl(P_CON_COL_KAKUNIN_SIRE_CD, xIdx)
            xSireName = apstrListTbl(P_CON_COL_KAKUNIN_SIRE_NM, xIdx)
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
	        <td class="cell_field <%=xFieldColor %> cell_left">
		        <% = apstrListTbl(P_CON_COL_KAKUNIN_SINSEI_OYA_NM, xIdx) %>
	        </td>
	        <td class="cell_field <%=xFieldColor %> cell_left">
		        <% = apstrListTbl(P_CON_COL_KAKUNIN_SINSEI_NM, xIdx) %>
	        </td>
	        <td class="cell_field <%=xFieldColor %> cell_left">
		        <% = apstrListTbl(P_CON_COL_KAKUNIN_HUYO_CD, xIdx) %>
	        </td>
	        <td class="cell_field <%=xFieldColor %> cell_center">
		        <input type="checkbox" name="chkKyakka_<% = xIdx %>" value="1"
				<%If Cint(apstrListTbl(P_CON_COL_KAKUNIN_KYAKKA, xIdx)) = 1 Then %>
				checked
				<%End If%> disabled/>
	        </td>
	        <td class="cell_field <%=xFieldColor %> cell_left">
		        <% = apstrListTbl(P_CON_COL_KAKUNIN_MESSAGE, xIdx) %>
	        </td>
	        <input type="hidden" namd="Sinsei_Id"  value="<% = apstrListTbl(P_CON_COL_KAKUNIN_SINSEI_ID, xIdx) %>">
        </tr>
<%
    Next
%>
    </table>
</div>
<input type="hidden" id="hidSessionId"      value="<% = apstrSessionId %>" />
<input type="hidden" id="hidSakuseiDate"    value="<% = apstrSakuseiDate %>" />
<input type="hidden" id="hidTaisyoDataCnt"  value="<% = apintTaisyoDataCnt %>" />
<%
End Sub
%>

<%	
Sub asCreateHtml_Meisai_Disp(vMsg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Disp()
'*  機能概要    : 確認画面表示結果HTMLを作成
'*  引数        : vMsg：表示メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<table style="width:1300px; height:600px;">
<tr>
	<td class="cell_center" align="center">
		<span class="forMessage">
			<%
		    Response.Write(vMsg)
			%>
		</span>
	</td>
</tr>
</table>

<input type="hidden" id="hidSessionId"      value="<% = apstrSessionId %>" />
<input type="hidden" id="hidSakuseiDate"    value="<% = apstrSakuseiDate %>" />
<%
End Sub
%>
