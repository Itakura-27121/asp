<!-- config_work_kbn_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_work_kbn_main.asp
'*	版数			: 001
'*	機能概要		: 勤務区分設定画面表示
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
%>
<form action="config_work_kbn.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<table id="tblMain" class="tbl_radius tbl_shadow tbl_border">

	<tr>
		<td width="50px" class="cell_header cell_center" nowrap>区分</td>
		<td width="170px" class="cell_header cell_center" nowrap>勤務区分名</td>
		<td width="130px" class="cell_header cell_center" nowrap>種別</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>0</td>
		<td class="cell_field" nowrap>通常勤務</td>
		<td class="cell_field" nowrap>出勤</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>1</td>
		<td class="cell_field" nowrap>休日出勤</td>
		<td class="cell_field" nowrap>出勤</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>2</td>
		<td class="cell_field" nowrap>公休</td>
		<td class="cell_field" nowrap>休暇</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>3</td>
		<td class="cell_field" nowrap>有給休暇</td>
		<td class="cell_field" nowrap>休暇</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>4</td>
		<td class="cell_field" nowrap>代替休暇</td>
		<td class="cell_field" nowrap>休暇</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>5</td>
		<td class="cell_field" nowrap>欠勤</td>
		<td class="cell_field" nowrap>休暇</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>6</td>
		<td class="cell_field" nowrap>忌引</td>
		<td class="cell_field" nowrap>休暇</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>7</td>
		<td class="cell_field" nowrap>
			<input type="text" id="txtWorkKbnNm_7" name="txtWorkKbnNm_7" class="txt_left txt_100per"
			 value="<% = apstrWorkKbnNm_7 %>" maxlength="20" />
		</td>
		<td class="cell_field" nowrap>
			<input type="radio" name="rdoShubetsu_7" id="rdoShubetsu_7_0"
			 value="0" <% = cfCompareToChecked(apintShubetsu_7, 0) %>>
			<label for="rdoShubetsu_7_0">出勤</label>
			<input type="radio" name="rdoShubetsu_7" id="rdoShubetsu_7_1"
			 value="1" <% = cfCompareToChecked(apintShubetsu_7, 1) %>>
			<label for="rdoShubetsu_7_1">休暇</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>8</td>
		<td class="cell_field" nowrap>
			<input type="text" id="txtWorkKbnNm_8" name="txtWorkKbnNm_8" class="txt_left txt_100per"
			 value="<% = apstrWorkKbnNm_8 %>" maxlength="20" />
		</td>
		<td class="cell_field" nowrap>
			<input type="radio" name="rdoShubetsu_8" id="rdoShubetsu_8_0"
			 value="0" <% = cfCompareToChecked(apintShubetsu_8, 0) %>>
			<label for="rdoShubetsu_8_0">出勤</label>
			<input type="radio" name="rdoShubetsu_8" id="rdoShubetsu_8_1"
			 value="1" <% = cfCompareToChecked(apintShubetsu_8, 1) %>>
			<label for="rdoShubetsu_8_1">休暇</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field cell_right" nowrap>9</td>
		<td class="cell_field" nowrap>
			<input type="text" id="txtWorkKbnNm_9" name="txtWorkKbnNm_9" class="txt_left txt_100per"
			 value="<% = apstrWorkKbnNm_9 %>" maxlength="20" />
		</td>
		<td class="cell_field" nowrap>
			<input type="radio" name="rdoShubetsu_9" id="rdoShubetsu_9_0"
			 value="0" <% = cfCompareToChecked(apintShubetsu_9, 0) %>>
			<label for="rdoShubetsu_9_0">出勤</label>
			<input type="radio" name="rdoShubetsu_9" id="rdoShubetsu_9_1"
			 value="1" <% = cfCompareToChecked(apintShubetsu_9, 1) %>>
			<label for="rdoShubetsu_9_1">休暇</label>
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidUpdate" name="hidUpdate" value="false" />
</form>
