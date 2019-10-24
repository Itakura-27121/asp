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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/default_html.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_layer_MenuSearch.asp
'*  機能概要	: メニュー検索レイヤーの再読込み
'*  備考		:
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*				: Rev 15.12.3 タイムアウト対応(VM_店舗使用ﾒﾆｭｰ廃止) by tamura
'************************************************************************
	Dim objBASP
	Dim xintResult
	Dim xblnTenpoCdExist        'True：[M_店舗ﾒﾆｭｰ]を使用　False：[M_ﾒﾆｭｰ]を使用
	Dim xGyoutaiCdCnt           '業態CD情報件数
	Dim xGyoutaiCdTbl()         '業態CD情報格納
	Dim xGyoutaiCd
	
	'ﾒﾆｭｰ検索情報保持配列
	' 列0 : 企業ﾒﾆｭｰCD
	' 列1 : 企業ﾒﾆｭｰ名
    ' 列2 : 単価
	Dim apMenuSearchTbl()       'ﾒﾆｭｰ情報格納
	Dim apMenuSearchCnt         'ﾒﾆｭｰ情報レコード件数
	
	Dim aplngTenpoCd
	Dim xstrTenpoNm
	
	' 【パラメータ格納変数】
    '-- ページング関連変数
	Dim apintPageHoukou			    '初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	Dim aplngRcdNumber			    'レコード位置
	Dim apintMaxCount			    '1ページ最大表示件数
	
	Dim xlngLogonKigyoCd            'ログイン企業CD
	Dim xstrFurikaeMotoTenpoCd      '振替元店舗CD
	Dim xstrFurikaeMotoBumonCd      '振替元部門CD
	
	'-- 検索条件情報
	Dim xstrFurikaebi               '振替日
	Dim xintMenuCd_kbn              '-- ﾒﾆｭｰｺｰﾄﾞFromの指定区分（1：値指定　2：複数指定　3：前方一致　4：範囲指定）
	Dim xstrMenuCodeFrom            '-- ﾒﾆｭｰｺｰﾄﾞ指定（From）
	Dim xstrMenuCodeTo              '-- ﾒﾆｭｰｺｰﾄﾞ指定（To）
	Dim xstrMenuNm                  '-- ﾒﾆｭｰ名称
	
	Dim xstrFurikaeYM
	Dim xstrStartUpDateTime
	
	Dim xintBumonbetsuKubun     '部門別売上使用区分

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	Set objBASP = Server.CreateObject("BASP21")

    xlngLogonKigyoCd       = cfTryCLng(Trim(Session("wk_ComCd")), 0)    'ログオン企業CD
    apintFcMode			= G_CON_FC_MODE_NORMAL
	'--------------------------------------------------
	' POSTされた値を取得
	'　※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'--------------------------------------------------
	apintPageHoukou        = cfRequestToCLng("intPageHoukou", 0)
	aplngRcdNumber         = cfRequestToCLng("lngRcdNumber", 0)	
	apintMaxCount          = cfRequestToCLng("intMaxCount", 0)

	xstrFurikaeMotoTenpoCd = cfRequestToCStr("strFurikaeMotoTenpoCd")
	xstrFurikaeMotoBumonCd = cfRequestToCStr("strFurikaeMotoBumonCd")
	xstrFurikaebi          = cfRequestToCStrWithBASP("strFurikaebi", objBASP)
	xstrFurikaeYM          = cfRequestToCStrWithBASP("xstrFurikaeYM", objBASP)

	xintMenuCd_kbn     = cfRequestToCLng("MenuCd_kbn", 0)
	xstrMenuCodeFrom   = Trim(CStr(Request("strMenuCode_From")))
	xstrMenuCodeTo     = Trim(CStr(Request("strMenuCode_To")))
	xstrMenuNm         = cfRequestToCStrWithBASP("strMenuNm", objBASP)


	xstrStartUpDateTime     = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP) '-- アプリケーション起動日時
    apstrLogName            = cfRequestToCStr("strLogName")
    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
    Call asMain()	

	'--------------------------------------------------------
	' DB接続解除
	'--------------------------------------------------------
	Call cfCloseDatabase
	
	
    '--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Select Case xintResult
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
		Response.End
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
		Response.Write("timeout")
		Response.End
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
		Response.End
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
	    Call asCreateHtml_Menu_Search_Header
        Call asCreateHtml_Menu_Search
	End Select

Sub asMain()
'************************************************************************
'*  ファイル名  : Sub asMain
'*  機能概要    : メイン処理
'*  備考        : 
'*  更新履歴	: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*				: Rev 15.12.3 タイムアウト対応(VM_店舗使用ﾒﾆｭｰ廃止) by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xParameterList
    Dim xResultCode

    Set xParameterList = New ParameterList
	'--------------------------------------------------
	' 部門別売上使用区分取得
	'--------------------------------------------------
	If Not afGetBumonbetuKubun() Then
        Exit Sub
    End If
	
	'----------------------------------------------
	'　店舗名称取得
	'----------------------------------------------				
	If Not(afGetTenpo(aplngTenpoCd, xstrTenpoNm)) Then 
        Exit Sub  
	End If
	
	' --検索前処理--
	' 振替元店舗の業態CDを取得
	xSql = ""	
	xSql = xSql & "SELECT [M_店舗].[業態CD]"
	xSql = xSql & "  FROM [M_店舗] WITH (NOLOCK) "
	xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
	xSql = xSql & "   AND [M_店舗].[店舗CD] = ?"
    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,0, 5,0, xGyoutaiCdCnt, xGyoutaiCdTbl,"asMain(ajax_reload_layer_MenuSearch.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		If xGyoutaiCdCnt > 0 Then
			xGyoutaiCd = xGyoutaiCdTbl(0,0)
		End If
    Case SQL_DATA_NONE
		xintResult = P_CON_MEISAI_KENSAKU_ERROR
        Set xParameterList = New ParameterList
		Exit Sub
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
        Set xParameterList = New ParameterList
        Exit Sub
    End Select

	xParameterList.Clear()
	
	' 店舗ﾒﾆｭｰの所在確認
	xSql = ""	
	xSql = xSql & "SELECT [M_店舗ﾒﾆｭｰ].[店舗CD]"
	xSql = xSql & "  FROM [M_店舗ﾒﾆｭｰ] WITH (NOLOCK)  "
	xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = ?"
	xSql = xSql & "   AND [M_店舗ﾒﾆｭｰ].[店舗CD] = ?"
    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	
	xblnTenpoCdExist = False
	'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "asMain(ajax_reload_layer_MenuSearch.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		' 所在が確認できたので「店舗ﾚｼﾋﾟ」を使用する
		xblnTenpoCdExist = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
        Set xParameterList = New ParameterList
        Exit Sub
    End Select

	xParameterList.Clear()
	
	
	' ﾒﾆｭｰ情報の取得
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       [店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
	xSql = xSql & "     , CASE WHEN [店舗使用ﾒﾆｭｰ].[新予約日] <= '" & xstrFurikaebi & "' THEN [店舗使用ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] ELSE [店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰ名称] END AS [ﾒﾆｭｰ名称]"
	xSql = xSql & "     , CASE WHEN [店舗使用ﾒﾆｭｰ].[新予約日] <= '" & xstrFurikaebi & "' THEN [店舗使用ﾒﾆｭｰ].[新売価] ELSE [店舗使用ﾒﾆｭｰ].[売価] END AS [売価] "
	xSql = xSql & "     , ISNULL([WTS_振替伝票MF_ﾒﾆｭｰ].[ﾒﾆｭｰCD], '')"
	xSql = xSql & "  FROM "
	If xblnTenpoCdExist = True Then
	    xSql = xSql & " [M_店舗ﾒﾆｭｰ] "
	Else
		xSql = xSql & " [M_ﾒﾆｭｰ] "
	End If
	xSql = xSql & "  AS [店舗使用ﾒﾆｭｰ] WITH(NOLOCK)  "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       ("
	If xblnTenpoCdExist = True Then
		' [M_店舗ﾚｼﾋﾟ]を参照
		xSql = xSql & "SELECT [M_店舗ﾚｼﾋﾟ].[企業CD] "
		xSql = xSql & "     , [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] "
		xSql = xSql & "  FROM [M_店舗ﾚｼﾋﾟ] WITH (NOLOCK) "
		xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = " & xlngLogonKigyoCd
		xSql = xSql & "   AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = " & aplngTenpoCd
		xSql = xSql & "   AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0 "
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT [M_ﾚｼﾋﾟ].[企業CD]"
		xSql = xSql & "     , [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] "
		xSql = xSql & "  FROM [M_ﾚｼﾋﾟ] WITH (NOLOCK) "
		xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = " & xlngLogonKigyoCd
		xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[業態CD] = " & xGyoutaiCd
		xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0 "
		xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 1 "
	Else
		'[M_ﾚｼﾋﾟ]を参照
		xSql = xSql & "SELECT [M_ﾚｼﾋﾟ].[企業CD]"
		xSql = xSql & "     , [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] "
		xSql = xSql & "  FROM [M_ﾚｼﾋﾟ] WITH (NOLOCK) "
		xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = " & xlngLogonKigyoCd
		xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[業態CD] = " & xGyoutaiCd
		xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0 "
		xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 1 "
	End If
	xSql = xSql & "       ) WK_ﾚｼﾋﾟ "
	xSql = xSql & "    ON [店舗使用ﾒﾆｭｰ].[企業CD] =  [WK_ﾚｼﾋﾟ].[企業CD]"
	xSql = xSql & "   AND CONVERT(varchar,[店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰCD]) = [WK_ﾚｼﾋﾟ].[ﾒﾆｭｰCD]"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [WTS_振替伝票MF_ﾒﾆｭｰ] WITH (NOLOCK) "
	xSql = xSql & "    ON [WTS_振替伝票MF_ﾒﾆｭｰ].[SESSIONID] =  '" & Session.SessionID & "'" 
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ].[作成日時] =  '" & xstrStartUpDateTime & "'"
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ].[企業CD] = " & xlngLogonKigyoCd
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [WK_ﾚｼﾋﾟ].[ﾒﾆｭｰCD]"
	xSql = xSql & " WHERE [店舗使用ﾒﾆｭｰ].[企業CD] = " & xlngLogonKigyoCd
	If xblnTenpoCdExist = True Then
		xSql = xSql & "   AND [店舗使用ﾒﾆｭｰ].[店舗CD] = " & aplngTenpoCd
	Else
		xSql = xSql & "   AND [店舗使用ﾒﾆｭｰ].[業態CD] = " & xGyoutaiCd
	End If
	xSql = xSql & "   AND [店舗使用ﾒﾆｭｰ].[予約日] <= '" & xstrFurikaebi & "'"
	xSql = xSql & "   AND [店舗使用ﾒﾆｭｰ].[終了日] >= '" & xstrFurikaebi & "'"
	
	'▼▼▼検索条件▼▼▼
	'【ﾒﾆｭｰｺｰﾄﾞ】
	Select Case xintMenuCd_kbn
	    Case P_CON_MEISAI_SYOKUZAI_VALUE
	        If xstrMenuCodeFrom <> "" Then
	            xSql = xSql & " AND [店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰCD] = '" & xstrMenuCodeFrom & "'"
	        End If
	    Case P_CON_MEISAI_SYOKUZAI_VALUES
	        If xstrMenuCodeFrom <> "" Then    
	            xSql = xSql & " AND	[店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰCD] IN (" & xstrMenuCodeFrom &")"
	        End If
	    Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
	        xSql = xSql & " AND	[店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰCD] LIKE '" & xstrMenuCodeFrom &"%'"
	    Case P_CON_MEISAI_SYOKUZAI_FANGE
	        If xstrMenuCodeFrom <> "" then
	        xSql = xSql & " AND	[店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰCD] >= '" & xstrMenuCodeFrom & "'"
	        end If
	        If xstrMenuCodeTo <> "" then
	        xSql = xSql & " AND	[店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰCD] <= '" & xstrMenuCodeTo & "'"
	        end If
	End Select
    
    If CLng(xintBumonbetsuKubun) = 1 And Clng(xstrFurikaeMotoBumonCd) <> -1 Then
        xSql = xSql & " AND [店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] in (SELECT ﾒﾆｭｰ部門CD FROM M_部門別売上設定 WITH (NOLOCK) "
        xSql = xSql & " WHERE 企業CD = " & xlngLogonKigyoCd
	    xSql = xSql & " AND 業態CD = " & xGyoutaiCd
		if Clng(xstrFurikaeMotoBumonCd)<>0 then
	    	xSql = xSql & " AND 部門CD = " & Clng(xstrFurikaeMotoBumonCd)
        end if
		xSql = xSql & " )"
    End if
    
    ' 【ﾒﾆｭｰ名称】
    If xstrMenuNm <> "" Then
        xSql = xSql & " AND [店舗使用ﾒﾆｭｰ].[ﾒﾆｭｰ名称] LIKE '%" & xstrMenuNm & "%'"
    End If
    '▲▲▲検索条件▲▲▲

	
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,apintPageHoukou, apintMaxCount,aplngRcdNumber, apMenuSearchCnt, apMenuSearchTbl,"asMain(ajax_reload_layer_MenuSearch.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        xintResult = P_CON_MEISAI_KENSAKU_SUCCESS
    Case SQL_DATA_NONE
		xintResult = P_CON_MEISAI_KENSAKU_NONE
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
    End Select
    Set xParameterList = New ParameterList

End Sub
    
Sub asCreateHtml_Menu_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Menu_Search()
'*  機能概要    : 明細部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xIdx
%>
<br>

<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header cell_left" width="20%" nowrap>メニューコード</td>
		<td class="cell_header cell_left" width="60%" nowrap>メニュー名称</td>
		<td class="cell_header cell_center" width="20%" nowrap>選択</td>
	</tr>
	<%For xIdx = 0 To UBound(apMenuSearchTbl,2)%>
	<tr>
		<%' 【ﾒﾆｭｰｰﾄﾞ】 %>
		<td class="cell_field" id="idMenuSearch_MenuCd_<%= xIdx %>" name="<%= xIdx %>"><% = apMenuSearchTbl(0, xIdx) %></td>
		<%' 【ﾒﾆｭｰ名称】 %>
		<td class="cell_field" id="idMenuSearch_MenuNm_<%= xIdx %>" name="<%= xIdx %>"><% = apMenuSearchTbl(1, xIdx) %></td>
		<%' 【追加ボタン】 %>
		<% If cStr(apMenuSearchTbl(3,xIdx)) = "" Then %>
		<td class="cell_field" id="idMenuSearch_MenuSentaku_<% = xIdx %>" name="<%= xIdx %>"><img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" name="<%= xIdx %>" alt="ﾒﾆｭｰ追加" class="img_button img_center MenuSentaku" style="margin-top:5px;" id="idMenuSesrch_MenuSentaku_<% = xIdx %>"/></td>
		<% else %>
		<td class="cell_field" id="idMenuSearch_MenuSentaku_<% = xIdx %>" name="<%= xIdx %>"><img src="<%= G_CON_IMG_BTN_SUB_NOADDTION %>" name="<%= xIdx %>" alt="ﾒﾆｭｰ追加済" class="img_button img_center" style="margin-top:5px;"/></td>
		<% end If %>
		<%' 【ﾒﾆｭｰ売価・原価（非表示）】 %>
		<input type="hidden" id="idMenuSearch_MenuBaika_<% = xIdx %>" name="<%= xIdx %>" value="<% = apMenuSearchTbl(2, xIdx) %>" />
	</tr>
	<% Next %>
	<input type="hidden" id="hideMenuTenpoCD" value="<%=aplngTenpoCd%>">
	<input type="hidden" id="hideMenuBumonCD" value="<%=xstrFurikaeMotoBumonCd%>">
</table>
<%
End Sub
 %>


<%
Sub asCreateHtml_Menu_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Menu_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル

	'--- 現在ページ
	xPage = aplngRcdNumber/apintMaxCount + 1
	'--- 総ページ数
	xPageMax = (clng(apMenuSearchCnt) + clng(apintMaxCount) - 1) \ clng(apintMaxCount)
	'xPageMax = 5
	If xPage > 1 Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xPage < xPageMax Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

%>
	<div id="divPageButtons">

		<table style="width:100%;">
		<tr>
			<td class="cell_center">
				<table>
				<tr>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="asMenuSearchPageMove(this);" />
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
							onclick="asMenuSearchPageMove(this);" />
					</td>
					<td class="cell_center" nowrap>
						<select id="selPage" class="selNum3" onchange="asMenuSearchPageMove(this);">
						<%
						For xIdx = 1 To xPageMax
						%>	
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
						<%
						Next
						%>
						</select>
						/ <%=xPageMax%>ページ&nbsp;&nbsp;（<%=apMenuSearchCnt%>件）
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="asMenuSearchPageMove(this);" />
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="asMenuSearchPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>

		</tr>
		</table>

		<%'ページ遷移用hidden項目 %>
		<input type="hidden" id="hidPageMaxMenu"			value="<%= xPageMax %>">

		<input type="hidden" id="hidMaxCountMenu"      value="<% = apintMaxCount %>" />
	    <input type="hidden" id="hidRcdNumberMenu"     value="<% = aplngRcdNumber %>" />


	</div>
<%
End Sub
%>

<%

Function afGetBumonbetuKubun()
'************************************************************************
'*  ファイル名  : Function afGetBumonbetuKubun
'*  機能概要    : 部門別売上使用区分取得処理
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
    afGetBumonbetuKubun = False
	Set xParameterList = New ParameterList
	
    xSql = "SELECT "
	xSql = xSql & "  [M_在庫ｺﾝﾄﾛｰﾙ].[部門別売上使用区分]"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetBumonbetuKubun(ajax_reload_layer_MenuSearch.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		xintBumonbetsuKubun = xTempTbl(0,0)
    Case SQL_DATA_NONE
	    Call csOutputSqlLogError_Param("afGetBumonbetuKubun(ajax_reload_layer_MenuSearch.asp):SQL_DATA_NONE", xSql, xParameterList)
        xintResult = P_CON_MEISAI_KENSAKU_ERROR
        Set xParameterList = New ParameterList
        Exit Function
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
        Set xParameterList = New ParameterList
        Exit Function
    End Select

	Set xParameterList = Nothing
    afGetBumonbetuKubun = True
End Function

Function afGetTenpo(ByRef rTenpoCd, ByRef rTenpoNm)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗名称を取得
'*  引数        : ByRef rTenpoCd  : 選択店舗CD(OUT)
'*		        : ByRef rTenpoNm  : 選択店舗名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------

	apintFcMode			= G_CON_FC_MODE_NORMAL
	
	apintResult			= ""

	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", xstrFurikaeMotoTenpoCd, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rTenpoCd	= xTempTbl(0,0)
		rTenpoNm	= xTempTbl(1,0)
    	afGetTenpo = True
    Case SQL_DATA_NONE
		xintResult = P_CON_MEISAI_KENSAKU_ERROR
        Set xParameterList = New ParameterList
        Exit Function
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
        Set xParameterList = New ParameterList
        Exit Function
    End Select

	Set xParameterList = Nothing
	
End Function


 %>