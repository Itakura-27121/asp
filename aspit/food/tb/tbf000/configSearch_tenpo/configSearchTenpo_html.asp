<!-- configSearchTenpo_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : configSearchTenpo_html.asp
'*  機能概要    : 勤怠ポータル（環境設定（セキュリティ設定））
'*  備考        : 
'*  更新履歴    : Rev 12.9.4 新規作成　by 高木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************
%>

<%
Sub asConfigSearchTenpoHtml()
'************************************************************************
'*  関数名      : Sub asConfigSearchTenpoHtml() 
'*  機能概要    : セキュリティ設定画面の検索レイヤー（検索条件）HTMLを生成する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 12.9.4 新規作成 by 高木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************
Dim xIdx
Dim xTitle
Dim xKigyoNm
Dim xKigyoList()
Dim xKigyoCnt

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	select case apintPortal_SearchMode
	case 3
		xTitle = "セキュリティ設定"
	case 7
		xTitle = "警告詳細設定"
	End select

	'-- javascript読み込み
	Call asConfigSearchTenpoJavascript()


%>
<form name="frmConfigSearchTenpo">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;"><% = xTitle %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<table width="610px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="sub_cell_header" valign="middle">
				<table width="100%" style="color: white; text-align: center;">
				<tr>
					<td width="20px" class="common_search_cell_title">
						&nbsp;
					</td>
					<td width="97px" class="common_search_cell_title">
						&nbsp;
					</td>
					<td class="common_search_cell_title">
						検　索　条　件
					</td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" id="imgSearchTenpoSearchAgain" alt="戻る" class="img_nodisp img_button"
						 onclick="asjSearchTenpo_ShowCondition();" />
					</td>
					<td width="20px" class="common_search_cell_title">
						&nbsp;
					</td>
				</tr>
				</table>
			</td>
		</tr>
	</table>
	<div id="search_tenpo_div_search_condition_tbl">
		<table width="610px" class="tbl_shadow tbl_border common_search_tbl_margin">
			<colgroup>
				<col width="20%" />
				<col width="80%" />
			</colgroup>
			<tr>
				<td class="common_search_cell_header" nowrap>表示件数</td>
				<td class="common_search_cell_field" nowrap>
					<select id="selSearchTenpo_DispMaxCnt" name="selSearchTenpo_DispMaxCnt" style="width:10%;">
					    <option value="5" selected>5</option>
					    <option value="10">10</option>
					    <option value="15">15</option>
					    <option value="20">20</option>
					    <option value="25">25</option>
					</select>
				</td>
			</tr>

			<%
			'-- ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、企業ｾﾚｸﾄ表示（警告詳細設定時は表示しない） 
			if apintPortal_FcMode = 1 OR (apintPortal_SearchMode = 3 and apintPortal_FcMode = 2) then
				
				if apintPortal_FcMode = 1 then
					'-- FCｻﾞｰ
					xKigyoNm = "企業名(R)"
				else
					'-- FCｼﾞｰ
					xKigyoNm = "企業名(E)"
				end if
				
				IF Not afGetKigyoList(xKigyoCnt, xKigyoList) then exit sub

				%>
				<tr>
					<td class="common_search_cell_header" nowrap><% = xKigyoNm %></td>
					<td class="common_search_cell_field" nowrap>
						<select id="idKigyoList" name="idKigyoList" style="width:300px;">
							<%
							For xIdx = 0 To UBound(xKigyoList, 2)
							%>
								<option value="<%= xKigyoList(0, xIdx) %>"><%= xKigyoList(1, xIdx)%></option>
							<%
							Next
							%>
						</select>
					</td>	
				</tr>
			<%
			else
			%>
				<input type="hidden" id="idKigyoList" name="idKigyoList" value="<% = apstrPortal_LogonKigyoCD %>">
			<%
			end if
			%>
			<tr>
				<td class="common_search_cell_header" nowrap>店舗CD</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					<input type="text" id="txtSearchTenpo_CodeFrom" name="txtSearchTenpo_CodeFrom" class="txtNum4" maxlength="4" />
					～
					<input type="text" id="txtSearchTenpo_CodeTo" name="txtSearchTenpo_CodeTo" class="txtNum4 txtDisabled" maxlength="4" disabled />
					
					<input type="radio" name="rdoSearchTenpo_CodeType" id="rdoSearchTenpo_CodeType_0" value="0" onclick="asjOnChangeCodeType(0)" checked>
					<label for="rdoSearchTenpo_CodeType_0">値指定</label>
					<input type="radio" name="rdoSearchTenpo_CodeType" id="rdoSearchTenpo_CodeType_1" value="1" onclick="asjOnChangeCodeType(1)">
					<label for="rdoSearchTenpo_CodeType_1">範囲指定</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>店舗名</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					<input type="text" id="txtSearchTenpo_Name" name="txtSearchTenpo_Name" style="width:200px;" maxlength="50" />
					
					<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_0" value="0" checked>
					<label for="rdoSearchTenpo_NameType_0">曖昧</label>
					<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_1" value="1">
					<label for="rdoSearchTenpo_NameType_1">完全一致</label>
					<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_2" value="2">
					<label for="rdoSearchTenpo_NameType_2">前方一致</label>
					<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_3" value="3">
					<label for="rdoSearchTenpo_NameType_3">後方一致</label>
				</td>
			</tr>
			<%
			select case apintPortal_SearchMode
			case 3	'-- セキュリティ設定
			%>
				<tr>
					<td class="common_search_cell_header" nowrap>パスワード設定</td>
					<td class="common_search_cell_field" colspan="3" nowrap>
						<input type="radio" name="rdoPWConfig" id="rdoPWConfig_0" value="0"><label for="rdoPWConfig_0">設定済み</label>
						<input type="radio" name="rdoPWConfig" id="rdoPWConfig_1" value="1"><label for="rdoPWConfig_1">未設定</label>
						<input type="radio" name="rdoPWConfig" id="rdoPWConfig_2" value="2" checked><label for="rdoPWConfig_2">全て</label>
					</td>
				</tr>
				<tr>
					<td class="common_search_cell_header" nowrap>機能設定</td>
					<td class="common_search_cell_field" colspan="3" nowrap>
						<input type="radio" name="rdoFncConfig" id="rdoFncConfig_0" value="0"><label for="rdoFncConfig_0">設定済み</label>
						<input type="radio" name="rdoFncConfig" id="rdoFncConfig_1" value="1"><label for="rdoFncConfig_1">未設定</label>
						<input type="radio" name="rdoFncConfig" id="rdoFncConfig_2" value="2" checked><label for="rdoFncConfig_2">全て</label>
					</td>
				</tr>
			<%
			case 7	'-- 警告詳細設定
			%>
				<tr>
					<td class="common_search_cell_header" nowrap>警告詳細設定</td>
					<td class="common_search_cell_field" colspan="3" nowrap>
						<input type="radio" name="rdoWDConfig" id="rdoWDConfig_0" value="0"><label for="rdoWDConfig_0">設定済み</label>
						<input type="radio" name="rdoWDConfig" id="rdoWDConfig_1" value="1"><label for="rdoWDConfig_1">未設定</label>
						<input type="radio" name="rdoWDConfig" id="rdoWDConfig_2" value="2" checked><label for="rdoWDConfig_2">全て</label>
					</td>
				</tr>
			<%
			End select
			%>
		</table>
		<%
		'ボタン
		%>
		<div id="search_tenpo_divButtonBlock" style="width: 95%; margin-top:10px;">
		    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
			 onclick="asjSearchTenpo_Begin(0, 0);" />
		    <img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button"
			 onclick="asjSearchTenpo_Clear();" />
		</div>
	</div>
	<%
	'明細部
	%>
	<div id="search_tenpo_divMeisaiBlock" style="margin-top:10px;">
	</div>
	<%
	'待ち画像
	Call csCommonAjaxWaitHtml()

	'hidden項目
	%>
	<input  type="hidden" id="hidSearchType"	value="<%= apintPortal_SearchMode %>">
	<input  type="hidden" id="hidKitenDay"		value="<%= apstrMeisai_KitenDay %>">
	
</form>

<%
End Sub
%>


<%
Function afGetKigyoList(rListCnt, rList())
'************************************************************************
'*	関数名			: Function afGetKigyoList
'*	機能概要		: 企業のリストを取得
'*	引数			: なし
'*  戻り値			: SQL_DATA_NONE : 検索結果なし
'*					: SQL_DATA_DEL  : 他ユーザによる削除
'*					: SQL_NG        : SQLエラー
'*					: その他        : 取得成功
'*	備考			:
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xstrTenpoKbn

	afGetKigyoList = false

	xstrTenpoKbn = 9
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	If apintPortal_FcMode = "2" Then
		xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & apstrPortal_LogonKigyoCD
		xSql = xSql & "            THEN '(自企業)' ELSE M_企業.企業略称 END AS 企業略称"
	Else
		xSql = xSql & "     , M_企業.企業略称"
	End If
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 表示企業CD AS 企業CD"
	xSql = xSql & "             , MIN(表示順) AS 表示順"
	xSql = xSql & "          FROM " & cfGetTargetMasterTableName(apintPortal_FcMode)
	xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & apstrPortal_LogonKigyoCD
	If apintPortal_FcMode = "3" Then
		xSql = xSql & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrPortal_UserID & "'"
	End If
	xSql = xSql & "           AND 表示切替日 >= '" & apstrMeisai_KitenDay & "'"
	Select Case xstrTenpoKbn
		Case "0" '店舗
			xSql = xSql & "           AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "           AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "           AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "           AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "           AND 表示店舗区分 = 2"
	End Select
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               表示企業CD"
	xSql = xSql & "       ) WK_表示企業"
	xSql = xSql & "    ON M_企業.企業CD = WK_表示企業.企業CD"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       WK_表示企業.表示順"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, rListCnt, rList, True)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetKigyoList(configSearchTenpo_html.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apintPortal_ErrorCd = 1
		Exit Function
	End Select
	
	afGetKigyoList = true
	
End Function
%>