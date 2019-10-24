<!-- download_View.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateDownloadHtml()
'************************************************************************
'*  ファイル名	: Sub asCreateDownloadHtml
'*  版数		: 001
'*  機能概要	: ダウンロードの処理画面作成
'*  備考		:
'*	更新履歴	: Rev 11.11.14 新規作成 by 高木
'************************************************************************
Dim xRowspan
	
	If CStr(Session("wk_ComType")) = CON_SIIRE Then
	'--- 仕入先	
		xRowspan = "16"
	Else
	'--- 本部・店舗
		xRowspan = "17"
	End If
	
%>
<form name="frmDownLoad" id="idfrmDownLoad" action="default.asp" target="_self" method="post">

<div style="width:600px; margin-left:10px; ">
	
	<div id="idStatusMessage" style="width:100%">
	</div>
	
	<table class="tbl_radius tbl_border" style="width:100%">
		<tr>
			<td class="cell_header" style="width:20%" rowspan="<%= xRowspan %>">
				ダウンロード条件
			</td>
<%	'--- 仕入先ﾛｸﾞｲﾝ時
	If CStr(Session("wk_ComType")) = CON_SIIRE Then
%>			<td class="cell_field" style="width:*">
				営業所名：<%= afGetDispInfo_Eigyosyo() %>
			</td>
		</tr>
		<tr><td class="cell_field">企業名：<%= afGetDispInfo_Kigyo() %></td></tr>
		
<%	'--- 本部、店舗ﾛｸﾞｲﾝ時
	Else
%>			<td class="cell_field" style="width:*">
				仕入先名：<%= afGetDispInfo_Shiire() %>
			</td>
		</tr>
		<tr><td class="cell_field">営業所名：<%= afGetDispInfo_Eigyosyo() %>		</td></tr>
		<tr><td class="cell_field">食材大分類：<%= afGetDispInfo_DaiBunrui() %>		</td></tr>
<%	End If
%>		<tr><td class="cell_field">食材コード：<%= afGetDispInfo_SyokuzaiCD() %>	</td></tr>
		<tr><td class="cell_field">食材名：<%= afGetDispInfo_SyokuzaiNm() %>		</td></tr>
		<tr><td class="cell_field">出力条件：<%= afGetDispInfo_OutputJyoken() %>	</td></tr>
		<tr><td class="cell_field">基点日：<%= afGetDispInfo_DateFeild(0) %>		</td></tr>
<%	'--- DLﾊﾟﾀｰﾝ：食材、賞味期限の場合表示
	If apintDLPatternKbn = 0 Or apintDLPatternKbn = 1 Then
%>		<tr><td class="cell_field">アラート条件：<%= afGetDispInfo_AlertJyoken() %>	</td></tr>
		<tr><td class="cell_field">％指定：<%= afGetDispInfo_DateFeild(1) %>		</td></tr>
		<tr><td class="cell_field">期間指定：<%= afGetDispInfo_DateFeild(2) %>		</td></tr>
<%	End If
	'--- DLﾊﾟﾀｰﾝ：賞味期限、入出庫区分の場合表示
	If apintDLPatternKbn = 1 Or apintDLPatternKbn = 2 Then
%>		<tr><td class="cell_field">入出庫日：<%= afGetDispInfo_DateFeild(3) %>		</td></tr>
<%	End If
%>		<tr><td class="cell_field">賞味期限：<%= afGetDispInfo_DateFeild(4) %>		</td></tr>
		<tr><td class="cell_field">ロット番号：<%= afGetDispInfo_LotNum() %>		</td></tr>
<%	'--- DLﾊﾟﾀｰﾝ：食材、賞味期限の場合表示
	If apintDLPatternKbn = 2 Then
%>		<tr><td class="cell_field">入出庫区分：<%= afGetDispInfo_NyushukkoKbn() %>	</td></tr>
<%	End If
%>		<tr><td class="cell_field">DLパターン：<%= afGetDispInfo_DlPattern() %>	</td></tr>
		<tr><td class="cell_field">DLファイル名：<%= afGetDispInfo_DlFileName() %>	</td></tr>
		<tr><td class="cell_field">圧縮形式：<%= afGetDispInfo_ArchiveType() %>		</td></tr>
	</table>
	
	<%'戻るボタン%>
	<div id="idReturn">
		<img src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button" onclick="asjBackToSelect();" style="margin-top:5px; float:right;" />
	</div>
</div>

	<%'hidden項目%>
	<input type="hidden" name="hidDispMode"   value="0">
	<input type="hidden" name="hidShoriMode"  value="0">
	<input type="hidden" name="hidReturnFlg"  value="0">

	<%'hidden項目（画面項目）%>
	<input type="hidden" name="selCK_ShiireList"			value="<%= Request("selCK_ShiireList") %>">
	<input type="hidden" name="selCK_KigyoList"				value="<%= Request("selCK_KigyoList") %>">
	<input type="hidden" name="selCK_EigyosyoList"			value="<%= Request("selCK_EigyosyoList") %>">
	<input type="hidden" name="selDaiBunruiList"			value="<%= Request("selDaiBunruiList") %>">
	<input type="hidden" name="txtSyokuzaiCd"				value="<%= Request("txtSyokuzaiCd") %>">
	<input type="hidden" name="rdoSyokuzaiCD"				value="<%= Request("rdoSyokuzaiCD") %>">
	<input type="hidden" name="txtSyokuzaiNm"				value="<%= Request("txtSyokuzaiNm") %>">
	<input type="hidden" name="rdoSyokuzaiNm"				value="<%= Request("rdoSyokuzaiNm") %>">
	<input type="hidden" name="rdoOutputJyoken"				value="<%= Request("rdoOutputJyoken") %>">
	<input type="hidden" name="chkOutputJyoken_1"			value="<%= Request("chkOutputJyoken_1") %>">
	<input type="hidden" name="chkOutputJyoken_2"			value="<%= Request("chkOutputJyoken_2") %>">
	<input type="hidden" name="selBase_Year_From"			value="<%= Request("selBase_Year_From") %>">
	<input type="hidden" name="selBase_Month_From"			value="<%= Request("selBase_Month_From") %>">
	<input type="hidden" name="selBase_Day_From"			value="<%= Request("selBase_Day_From") %>">
	<input type="hidden" name="selBase_Year_To"				value="<%= Request("selBase_Year_To") %>">
	<input type="hidden" name="selBase_Month_To"			value="<%= Request("selBase_Month_To") %>">
	<input type="hidden" name="selBase_Day_To"				value="<%= Request("selBase_Day_To") %>">
	<input type="hidden" name="rdoAlertJyoken"				value="<%= Request("rdoAlertJyoken") %>">
	<input type="hidden" name="selPer_Year"					value="<%= Request("selPer_Year") %>">
	<input type="hidden" name="selPer_Month"				value="<%= Request("selPer_Month") %>">
	<input type="hidden" name="selPer_Day"					value="<%= Request("selPer_Day") %>">
	<input type="hidden" name="txtPercentFrom"				value="<%= Request("txtPercentFrom") %>">
	<input type="hidden" name="txtPercentTo"				value="<%= Request("txtPercentTo") %>">
	<input type="hidden" name="selKikanY_From"				value="<%= Request("selKikanY_From") %>">
	<input type="hidden" name="selKikanM_From"				value="<%= Request("selKikanM_From") %>">
	<input type="hidden" name="selKikanD_From"				value="<%= Request("selKikanD_From") %>">
	<input type="hidden" name="selKikanY_To"				value="<%= Request("selKikanY_To") %>">
	<input type="hidden" name="selKikanM_To"				value="<%= Request("selKikanM_To") %>">
	<input type="hidden" name="selKikanD_To"				value="<%= Request("selKikanD_To") %>">
	<input type="hidden" name="selNyushukkoYear_From"		value="<%= Request("selNyushukkoYear_From") %>">
	<input type="hidden" name="selNyushukkoMonth_From"		value="<%= Request("selNyushukkoMonth_From") %>">
	<input type="hidden" name="selNyushukkoDay_From"		value="<%= Request("selNyushukkoDay_From") %>">
	<input type="hidden" name="selNyushukkoYear_To"			value="<%= Request("selNyushukkoYear_To") %>">
	<input type="hidden" name="selNyushukkoMonth_To"		value="<%= Request("selNyushukkoMonth_To") %>">
	<input type="hidden" name="selNyushukkoDay_To"			value="<%= Request("selNyushukkoDay_To") %>">
	<input type="hidden" name="selSyoumikigenYear_From"		value="<%= Request("selSyoumikigenYear_From") %>">
	<input type="hidden" name="selSyoumikigenMonth_From"	value="<%= Request("selSyoumikigenMonth_From") %>">
	<input type="hidden" name="selSyoumikigenDay_From"		value="<%= Request("selSyoumikigenDay_From") %>">
	<input type="hidden" name="selSyoumikigenYear_To"		value="<%= Request("selSyoumikigenYear_To") %>">
	<input type="hidden" name="selSyoumikigenMonth_To"		value="<%= Request("selSyoumikigenMonth_To") %>">
	<input type="hidden" name="selSyoumikigenDay_To"		value="<%= Request("selSyoumikigenDay_To") %>">
	<input type="hidden" name="txtLotNum_From"				value="<%= Request("txtLotNum_From") %>">
	<input type="hidden" name="txtLotNum_To"				value="<%= Request("txtLotNum_To") %>">
	<input type="hidden" name="rdoLotNum"					value="<%= Request("rdoLotNum") %>">
	<input type="hidden" name="selNyushukkoKbn"				value="<%= Request("selNyushukkoKbn") %>">
	<input type="hidden" name="selDLPattern"				value="<%= Request("selDLPattern") %>">
	<input type="hidden" name="txtDlFileName"				value="<%= Request("txtDlFileName") %>">

</form>


<script type="text/javascript">
<!--
	$("#idReturn").hide();
	agIntervalExec = setInterval("cfCheckDownloadProcess()", 5000);
	cfCheckDownloadProcess();

-->
</script>

<%
End Sub
%>
