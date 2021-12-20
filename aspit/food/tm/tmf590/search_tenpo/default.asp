<!-- search_tenpo Revision 15.11.10 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 店舗検索の検索画面を作成
'*  備考        :
'*  更新履歴    : 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*              : Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*              : Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<%	If False Then %>
<!--

☆ MEMO！！

○ファイル一覧

・default.asp		：店舗検索画面のHTMLを記述したこのファイルです
・search_sql.asp	：店舗検索の制御処理とSQLを記述したASPファイルです
・search_result.asp	：店舗検索結果画面のHTMLを記述したASPファイルです
・search_tenpo.js	：店舗検索画面（検索結果含む）のJavaScript関数を記述したjsファイルです
-->
<%	End If %>
<%
Sub csSearchTenpo_makeHtml(vSearchType, vKigyoCd)
'************************************************************************
'*  関数名      : Sub csSearchTenpo_makeHtml
'*  機能概要    : HTML作成
'*  引数        : vSearchType：検索タイプ
'*              : vKigyoCd：企業CD
'*  備考        :
'*  更新履歴    : 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*              : Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*              : Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xTitle
Dim xSetteiTitle
	If vSearchType = "TMF590-1" Then
		xTitle = "カウント単価設定"
		xSetteiTitle = "単価設定"
	ElseIf vSearchType = "TMF590-2" Then
		xTitle = "単価時間帯設定"
		xSetteiTitle = "単価設定"
	ElseIf vSearchType = "TMF590-3" Then
		xTitle = "勤怠入力制御"
		xSetteiTitle = "制御設定"
	ElseIf vSearchType = "TMF590-4" Then
		xTitle = "ﾀｲﾑﾚｺｰﾀﾞｰ入力制御"
		xSetteiTitle = "制御設定"
	ElseIf vSearchType = "TMF590-5" Then
		xTitle = "勤怠・シフト時間帯設定"
		xSetteiTitle = "時間帯設定"
	Else
		xTitle = "店舗検索"
		xSetteiTitle = "制御設定"
	End If
    
    Call csCollectOperationLog("初期表示")

%>
<script type="text/javascript">
<!--
var xSearchType = "<% = vSearchType %>";
var xKigyoCd = <% = vKigyoCd %>;
-->
</script>
<form name="frmSearchTenpo">
	<div class="common_search_div_title" style="max-width: 620px">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;"><% = xTitle %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<table width="620px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="common_search_cell_header common_search_cell_title">検　索　条　件</td>
	</tr>
	</table>
	<table width="620px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">

	<tr>
		<td width="65px" class="common_search_cell_header" nowrap>表示件数</td>
		<td width="44px" class="common_search_cell_field" nowrap>
			<select id="selSearchTenpo_DispMaxCnt" style="width:100%;">
			    <option value="5" selected>5</option>
			    <option value="10">10</option>
			    <option value="15">15</option>
			    <option value="20">20</option>
			    <option value="25">25</option>
			</select>
		</td>
		<td width="44px" class="common_search_cell_header" nowrap>表示順</td>
		<td width="420px" class="common_search_cell_field" nowrap>
			<input type="radio" name="rdoSearchTenpo_SortOrder" id="rdoSearchTenpo_SortOrder_1" value="1" checked>
			<label for="rdoSearchTenpo_SortOrder_1">業態CD</label>
			<input type="radio" name="rdoSearchTenpo_SortOrder" id="rdoSearchTenpo_SortOrder_2" value="2">
			<label for="rdoSearchTenpo_SortOrder_2">地区CD</label>
			<input type="radio" name="rdoSearchTenpo_SortOrder" id="rdoSearchTenpo_SortOrder_3" value="3">
			<label for="rdoSearchTenpo_SortOrder_3">店舗CD</label>
		</td>
	</tr>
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
			<label for="rdoSearchTenpo_NameType_0">部分一致</label>
			<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_1" value="1">
			<label for="rdoSearchTenpo_NameType_1">完全一致</label>
			<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_2" value="2">
			<label for="rdoSearchTenpo_NameType_2">前方一致</label>
			<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_3" value="3">
			<label for="rdoSearchTenpo_NameType_3">後方一致</label>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header"><% = xSetteiTitle %></td>
		<td class="common_search_cell_field" colspan="3" nowrap>
			<input type="radio" name="rdoSearchTenpo_ConfigStatus" id="rdoSearchTenpo_ConfigStatus_1" value="1">
			<label for="rdoSearchTenpo_ConfigStatus_1">設定済</label>
			<input type="radio" name="rdoSearchTenpo_ConfigStatus" id="rdoSearchTenpo_ConfigStatus_2" value="2">
			<label for="rdoSearchTenpo_ConfigStatus_2">未設定</label>
			<input type="radio" name="rdoSearchTenpo_ConfigStatus" id="rdoSearchTenpo_ConfigStatus_3" value="3" checked>
			<label for="rdoSearchTenpo_ConfigStatus_3">全て</label>
		</td>
	</tr>
	</table>
	<%'隠し項目%>
	<input type="hidden" name="hidProcId" id="hidProcId" value="<%cwStr(SESSION("PROCID"))%>">
	<%'ボタン%>
	<div id="search_tempo_divButtonBlock" style="width: 95%; max-width: 620px; margin-top:10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
		 onclick="asjSearchTenpo_Begin(0, 0);" />
		<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button"
		 onclick="asjSearchTenpo_Clear();" />
	</div>
	<%'明細部%>
	<div id="search_tempo_divMeisaiBlock" style="margin-top:10px; max-width: 620px">
	</div>
	<% '待ち画像 %>
	<%	Call csCommonAjaxWaitHtml() %>
</form>
<%
End Sub
%>