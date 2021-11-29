<!-- configSearchPattern_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : configSearchPattern_html.asp
'*  機能概要    : 勤怠ポータル（環境設定（セキュリティ設定））
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************
%>

<%
Sub asConfigSearchPatternHtml()
'************************************************************************
'*  関数名      : Sub asConfigSearchPatternHtml() 
'*  機能概要    : セキュリティ設定画面の検索レイヤー（検索条件）HTMLを生成する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************
Dim xIdx
Dim xKigyoNm
Dim xKigyoList()
Dim xKigyoCnt

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'-- javascript読み込み
	Call asConfigSearchPatternJavascript()
%>
<form name="frmconfigSearchPattern">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">警告詳細設定</div>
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
						<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" id="imgSearchPatternSearchAgain" alt="戻る" class="img_nodisp img_button"
						 onclick="asjSearchPattern_ShowCondition();" />
					</td>
					<td width="20px" class="common_search_cell_title">
						&nbsp;
					</td>
				</tr>
				</table>
			</td>
		</tr>
	</table>
	<div id="search_pattern_div_search_condition_tbl">
		<table width="610px" class="tbl_shadow tbl_border common_search_tbl_margin">
			<colgroup>
				<col width="20%" />
				<col width="80%" />
			</colgroup>
			<tr>
				<td class="common_search_cell_header" nowrap>表示件数</td>
				<td class="common_search_cell_field" nowrap>
					<select id="selSearchPattern_DispMaxCnt" name="selSearchPattern_DispMaxCnt" style="width:10%;">
					    <option value="5">5</option>
					    <option value="10">10</option>
					    <option value="15" selected>15</option>
					    <option value="20">20</option>
					    <option value="25">25</option>
					</select>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>ﾊﾟﾀｰﾝCD</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					<input type="text" id="txtSearchPattern_CodeFrom" name="txtSearchPattern_CodeFrom" class="txtNum4" maxlength="4" />
					～
					<input type="text" id="txtSearchPattern_CodeTo" name="txtSearchPattern_CodeTo" class="txtNum4 txtDisabled" maxlength="4" disabled />
					
					<input type="radio" name="rdoSearchPattern_CodeType" id="rdoSearchPattern_CodeType_0" value="0" onclick="asjOnChangeCodeType(0)" checked>
					<label for="rdoSearchPattern_CodeType_0">値指定</label>
					<input type="radio" name="rdoSearchPattern_CodeType" id="rdoSearchPattern_CodeType_1" value="1" onclick="asjOnChangeCodeType(1)">
					<label for="rdoSearchPattern_CodeType_1">範囲指定</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>ﾊﾟﾀｰﾝ名称</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					<input type="text" id="txtSearchPattern_Name" name="txtSearchPattern_Name" style="width:200px;" maxlength="50" />
					
					<input type="radio" name="rdoSearchPattern_NameType" id="rdoSearchPattern_NameType_0" value="0" checked>
					<label for="rdoSearchPattern_NameType_0">部分一致</label>
					<input type="radio" name="rdoSearchPattern_NameType" id="rdoSearchPattern_NameType_1" value="1">
					<label for="rdoSearchPattern_NameType_1">完全一致</label>
					<input type="radio" name="rdoSearchPattern_NameType" id="rdoSearchPattern_NameType_2" value="2">
					<label for="rdoSearchPattern_NameType_2">前方一致</label>
					<input type="radio" name="rdoSearchPattern_NameType" id="rdoSearchPattern_NameType_3" value="3">
					<label for="rdoSearchPattern_NameType_3">後方一致</label>
				</td>
			</tr>
		</table>
		<%
		'ボタン
		%>
		<div id="search_pattern_divButtonBlock" style="width: 95%; margin-top:10px;">
			<img src="<% = P_CON_IMG_PATTERN_TOUROKU %>" id="imgSubNewPattern" alt="ﾊﾟﾀｰﾝ新規登録" class="img_left img_button"
			 onclick="asjChoicePattern(<%=apstrPortal_LogonKigyoCD%>, 0, '', 7,0)" />
		    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
			 onclick="asjSearchPattern_Begin(0, 0);" />
		    <img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button"
			 onclick="asjSearchPattern_Clear();" />
		</div>
	</div>
	<%
	'明細部
	%>
	<div id="search_pattern_divMeisaiBlock" style="margin-top:10px;">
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
