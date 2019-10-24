<!-- jyoken_View.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateDLjyokenHtml()
'************************************************************************
'*  関数名　　: Sub asCreateDLjyokenHtml() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.11.15 新規作成 by 高木
'************************************************************************
Dim xIdx
Dim xYear
Dim xMonth
Dim xDay

	xYear  = Year(Now)
	xMonth = Month(Now)
	xDay   = Day(Now)
%>
<form name="frmJyoken" id="idfrmJyoken" action="default.asp" target="_self" method="post">
	
	<div style="width:750px; margin-left:10px; ">
	
		<table class="tbl_radius tbl_border" style="width:100%">
		<colgroup>
			<col width= "90px">
			<col width= "60px">
			<col width="570px">
		</colgroup>
		
<%	If CStr(Session("wk_ComType")) <> CON_SIIRE Then
	'--- 本部・店舗ﾛｸﾞｲﾝ時
%>		<tr id="idAreaCK_ShiiresakiSelect">
			<td class="cell_header_search CK_ShiiresakiSearchAreaOpener" colspan="2">仕入先名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgCK_ShiiresakiSearch" class="img_button" width="20px" height="20px">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_CK_Shiiresaki_InitValue" name="Select_CK_Shiiresaki_InitValue" value="<%= apSelShiireList %>">
				<input type="hidden" id="idSelect_CK_Shiiresaki_FlagNoSelect" name="Select_CK_Shiiresaki_FlagNoSelect" value="0">
				<select id="idCK_ShiiresakiSelector" name="selCK_ShiireList" style="width:50%;"></select>
			</td>
		</tr>
<%	End If
%>		<tr>
			<td class="cell_header" colspan="2">
				営業所名
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_CK_Eigyosyo_InitValue" name="Select_CK_Eigyosyo_InitValue" value="<%= apSelEigyosyoList %>">
				<input type="hidden" id="idSelect_CK_Eigyosyo_FlagNoSelect" name="Select_CK_Eigyosyo_FlagNoSelect" value="1">
				<select id="idCK_EigyosyoSelector" name="selCK_EigyosyoList" style="width:50%;"></select>
			</td>
		</tr>		
<%	If CStr(Session("wk_ComType")) = CON_SIIRE Then
	'--- 仕入先ﾛｸﾞｲﾝ時
%>		<tr id="idAreaCK_KigyoSelect">
			<td class="cell_header_search CK_KigyoSecondSearchAreaOpener" colspan="2">企業名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgCK_KigyoSearch" class="img_button" width="20px" height="20px">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_CK_Kigyo_InitValue" name="Select_CK_Kigyo_InitValue" value="<%= apSelKigyoList %>">
				<input type="hidden" id="idSelect_CK_Kigyo_FlagNoSelect" name="Select_CK_Kigyo_FlagNoSelect" value="1">
				<select id="idCK_KigyoSelector" name="selCK_KigyoList" style="width:50%;"></select>
			</td>
		</tr>
<%	Else
	'--- 本部・店舗ﾛｸﾞｲﾝ時
%>		<tr>
			<td class="cell_header" colspan="2">
				食材大分類
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_DaiBunrui_InitValue" name="Select_DaiBunrui_InitValue" value="<%= apstrSelDaiBunrui %>">
				<input type="hidden" id="idSelect_DaiBunrui_FlagNoSelect" name="Select_DaiBunrui_FlagNoSelect" value="1">
				<select id="idDaiBunruiSelector" name="selDaiBunruiList" style="width:50%;"></select>
			</td>
		</tr>
<%	End If
%>		
		<tr>
			<td class="cell_header" colspan="2">
				食材コード
			</td>
			<td class="cell_field">
				<input type="text" name="txtSyokuzaiCd" class="txtNum13" maxlength="13" value="<%= apstrSyokuzaiCD %>">
				<input type="radio" name="rdoSyokuzaiCD" id="rdoSyokuzaiCD_2" value="2"	<%If apintrdoSyokuzaiCD = "2" Then Response.Write("checked") End If%>><label for="rdoSyokuzaiCD_2">完全一致</label>
				<input type="radio" name="rdoSyokuzaiCD" id="rdoSyokuzaiCD_3" value="3"	<%If apintrdoSyokuzaiCD = "3" Then Response.Write("checked") End If%>><label for="rdoSyokuzaiCD_3">前方一致</label>
				<input type="radio" name="rdoSyokuzaiCD" id="rdoSyokuzaiCD_4" value="4"	<%If apintrdoSyokuzaiCD = "4" Then Response.Write("checked") End If%>><label for="rdoSyokuzaiCD_4">後方一致</label>
			</td>
		</tr>		
		<tr>
			<td class="cell_header" colspan="2">
				食材名
			</td>
			<td class="cell_field" nowrap>
				<input type="text" name="txtSyokuzaiNm" style="width:250px;" maxlength="50" value="<%= apstrSyokuzaiNm %>">
				<input type="radio" name="rdoSyokuzaiNm" id="rdoSyokuzaiNm_1" value="1"	<%If apintradSyokuzaiNm = "1" Then Response.Write("checked") End If%>><label for="rdoSyokuzaiNm_1">曖昧</label>
				<input type="radio" name="rdoSyokuzaiNm" id="rdoSyokuzaiNm_2" value="2"	<%If apintradSyokuzaiNm = "2" Then Response.Write("checked") End If%>><label for="rdoSyokuzaiNm_2">完全一致</label>
				<input type="radio" name="rdoSyokuzaiNm" id="rdoSyokuzaiNm_3" value="3"	<%If apintradSyokuzaiNm = "3" Then Response.Write("checked") End If%>><label for="rdoSyokuzaiNm_3">前方一致</label>
				<input type="radio" name="rdoSyokuzaiNm" id="rdoSyokuzaiNm_4" value="4"	<%If apintradSyokuzaiNm = "4" Then Response.Write("checked") End If%>><label for="rdoSyokuzaiNm_4">後方一致</label>
			</td>
		</tr>		
		<tr class="idOutputJokenArea_All">
			<td class="cell_header" rowspan="2" colspan="2">
				出力条件
			</td>
			<td class="cell_field">
				<input type="radio" name="rdoOutputJyoken" id="rdoOutputJyoken_1" value="1"	<%If apintrdoOutputJyoken = "1" Then Response.Write("checked") End If%>><label for="rdoOutputJyoken_1">全て</label>
				<input type="radio" name="rdoOutputJyoken" id="rdoOutputJyoken_2" value="2"	<%If apintrdoOutputJyoken = "2" Then Response.Write("checked") End If%>><label for="rdoOutputJyoken_2">在庫数「0以下」を含まない</label>
				<input type="radio" name="rdoOutputJyoken" id="rdoOutputJyoken_3" value="3"	<%If apintrdoOutputJyoken = "3" Then Response.Write("checked") End If%>><label for="rdoOutputJyoken_3">在庫数「0」以下</label>
				<input type="radio" name="rdoOutputJyoken" id="rdoOutputJyoken_4" value="4"	<%If apintrdoOutputJyoken = "4" Then Response.Write("checked") End If%>><label for="rdoOutputJyoken_4">警告数以下</label>
			</td>
		</tr>
		<tr class="idOutputJokenArea_All">
			<td class="cell_field">
				<input type="checkbox" name="chkOutputJyoken_1" id="chkOutputJyoken_1" value="1" <%If apintchkOutputJyoken_1 = "1" Then Response.Write("checked") End If%>><label for="chkOutputJyoken_1">在庫管理期間外食材を含む</label>
				<input type="checkbox" name="chkOutputJyoken_2" id="chkOutputJyoken_2" value="1" <%If apintchkOutputJyoken_2 = "1" Then Response.Write("checked") End If%>><label for="chkOutputJyoken_2">特売品のみ表示</label>
			</td>
		</tr>
		<tr class="idOutputJokenArea_Bottom">
			<td class="cell_header cell_header_noborder" colspan="2">
				出力条件
			</td>
			<td class="cell_field">
				<input type="checkbox" name="chkOutputJyoken_1" id="chkOutputJyoken_3" value="1" <%If apintchkOutputJyoken_1 = "1" Then Response.Write("checked") End If%>><label for="chkOutputJyoken_3">在庫管理期間外食材を含む</label>
				<input type="checkbox" name="chkOutputJyoken_2" id="chkOutputJyoken_4" value="1" <%If apintchkOutputJyoken_2 = "1" Then Response.Write("checked") End If%>><label for="chkOutputJyoken_4">特売品のみ表示</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">
				基点日
			</td>
			<td class="cell_field">
<%				Call asSetDateFeild(0)
%>			</td>
		</tr>
		<tr class="idAlertJyokenArea" style=" display:none">
			<td class="cell_header" rowspan="4">
				アラート条件
			</td>
			<td class="cell_header">
				条件選択
			</td>
			<td class="cell_field">
				<input type="radio" name="rdoAlertJyoken" id="rdoAlertJyoken_1" value="1" <%If apintrdoAlertJyoken = "1" Then Response.Write("checked") End If%>><label for="rdoAlertJyoken_1">出荷可能期限</label>
				<input type="radio" name="rdoAlertJyoken" id="rdoAlertJyoken_2" value="2" <%If apintrdoAlertJyoken = "2" Then 
				Response.Write("checked") 
				End If%>><label for="rdoAlertJyoken_2">賞味期限</label>
			</td>
		</tr>
		<tr class="idAlertJyokenArea" style=" display:none">
			<td class="cell_header">
				％指定
			</td>
			<td class="cell_field">
<%				Call asSetDateFeild(1)
%>			</td>
		</tr>
		<tr class="idAlertJyokenArea" style=" display:none">
			<td class="cell_header" rowspan="2">
				期間指定
			</td>
			<td class="cell_field">
<%				Call asSetDateFeild(2)
%>			</td>
		</tr>
		<tr class="idAlertJyokenArea" style=" display:none">
			<td class="cell_field">
				※上記期間内に期限切れとなる食材を表示
			</td>
		</tr>
		<tr class="idNyushukkobiArea" style=" display:none">
			<td class="cell_header" colspan="2">
				入出庫日
			</td>
			<td class="cell_field">
<%				Call asSetDateFeild(3)
%>			</td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">
				賞味期限
			</td>
			<td class="cell_field">
<%				Call asSetDateFeild(4)
%>			</td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">
				ロット番号
			</td>
			<td class="cell_field">
				<input type="text"	name="txtLotNum_From"	id="idLotNum_From"	style="width:150px; ime-mode:disabled;" maxlength="20" value="<%= apstrLotNumFrom %>">
				&nbsp;～&nbsp;
				<input type="text"	name="txtLotNum_To"		id="idLotNum_To"	style="width:150px; ime-mode:disabled;" maxlength="20" value="<%= apstrLotNumTo %>">
				<input type="radio" name="rdoLotNum" id="rdoLotNum_1" value="1"	<%If apintrdoLotNum = "1" Then Response.Write("checked") End If%>><label for="rdoLotNum_1">値指定	</label>
				<input type="radio" name="rdoLotNum" id="rdoLotNum_2" value="2"	<%If apintrdoLotNum = "2" Then Response.Write("checked") End If%>><label for="rdoLotNum_2">範囲指定	</label>
			</td>
		</tr>		
		<tr id="idNyushukkoKbnArea" style=" display:none">
			<td class="cell_header cell_header_noborder" colspan="2">
				入出庫区分
			</td>
			<td class="cell_field">
				<select name="selNyushukkoKbn" id="idNyushukkoKbn" style="width:50%; display:none">
					<option value= "0" <% If apintNyushukkoKbn = "0" Then Response.Write("selected") End If%>>選択無し		</option>
					<option value= "1" <% If apintNyushukkoKbn = "1" Then Response.Write("selected") End If%>>通常入庫		</option>
					<option value= "2" <% If apintNyushukkoKbn = "2" Then Response.Write("selected") End If%>>引当変更入庫	</option>
					<option value= "3" <% If apintNyushukkoKbn = "3" Then Response.Write("selected") End If%>>返品入庫		</option>
					<option value= "4" <% If apintNyushukkoKbn = "4" Then Response.Write("selected") End If%>>その他入庫	</option>
					<option value= "6" <% If apintNyushukkoKbn = "6" Then Response.Write("selected") End If%>>引当出庫		</option>
					<option value= "7" <% If apintNyushukkoKbn = "7" Then Response.Write("selected") End If%>>メーカー返品	</option>
					<option value= "8" <% If apintNyushukkoKbn = "8" Then Response.Write("selected") End If%>>廃棄			</option>
					<option value= "9" <% If apintNyushukkoKbn = "9" Then Response.Write("selected") End If%>>その他出庫	</option>
					<option value="10" <% If apintNyushukkoKbn = "10" Then Response.Write("selected") End If%>>帳残調整		</option>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">
				DLパターン
			</td>
			<td class="cell_field">

<%			If apintJyoken_DLPatternCnt <> 0 Then
%>				<select name="selDLPattern" id="idDLPattern" style="width:50%;">
<%					For xIdx = 0 To UBound(aparrJyoken_DLPatternTbl, 2)
					'value = 企業CD(8桁0埋め) + ﾊﾟﾀｰﾝCD(4桁0埋め) + 企業区分(1桁)
%>					<option value="<%= Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4) & aparrJyoken_DLPatternTbl(5, xIdx)%>"
<%						If Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4) & aparrJyoken_DLPatternTbl(5, xIdx) = apintDLPatternCD Then Response.Write("selected") End If
%>						><%= aparrJyoken_DLPatternTbl(1, xIdx)%>
					</option>
<%					Next
					apstrSelDLPatternTop = Right("0000000" & aparrJyoken_DLPatternTbl(4, 0),8) & Right("000" & aparrJyoken_DLPatternTbl(0, 0),4) & aparrJyoken_DLPatternTbl(5, 0)
%>				</select>
<%			Else
				apstrSelDLPatternTop = "0"
			End If
%>			
			</td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">
				DLファイル名（任意）
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" name="txtDlFileName" style="width:250px;" maxlength="30" value="<%= apstrDLFileName %>"/>
				<span id="idDlInitFileName"></span>
			</td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">
				圧縮形式
			</td>
			<td class="cell_field" colspan="3">
				<input type="radio" name="rdoArchiveType"id="rdoArchiveType_1"  value="1" <%If Left(Trim(CStr(Request.Cookies("rdoArchiveType"))) & "1", 1) = "1" Then Response.Write("checked") End If%> /><label for="rdoArchiveType_1">圧縮（CAB形式）</label>
				<!--
				<input type="radio" name="rdoArchiveType"id="rdoArchiveType_2"  value="2" <%If Left(Trim(CStr(Request.Cookies("rdoArchiveType"))) & "1", 1) = "2" Then Response.Write("checked") End If%> /><label for="rdoArchiveType_2">圧縮（ZIP形式）</label>
				-->
				<input type="radio" name="rdoArchiveType"id="rdoArchiveType_3"  value="3" <%If Left(Trim(CStr(Request.Cookies("rdoArchiveType"))) & "1", 1) = "3" Then Response.Write("checked") End If%> /><label for="rdoArchiveType_3">非圧縮（指定出力形式）</label>
			</td>
		</tr>
		</table>
		
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_button" onclick="afOnClickResetButton();" style="margin-top:5px; float:right;" />
		
	</div>
	
<%	'hidden項目
%>
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"	   name="Select_Common_KitenDay"	 value="<%= apstrDefault_KitenDay%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintDefault_FcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("wk_ComCd")%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= Session("wk_BrcCd")%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonId")%>">
	<input type="hidden" id="idSelect_Common_KigyoKubun"   name="Select_Common_KigyoKubun"   value="<%= Session("wk_ComType")%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId"	   name="Select_Common_FormId"		 value="idfrmJyoken">
	<input type="hidden" id="idSelect_Common_TenpoTankaFlg"name="Select_Common_TenpoTankaFlg">

	<input type="hidden" name="hidDispMode"   value="0">
	<input type="hidden" name="hidShoriMode"  value="1">
	<input type="hidden" name="hidReturnFlg"  value="<%= apintReturnFlg %>">

	<input type="hidden" name="hidFcMode"     value="<%= apintDefault_FcMode%>">
	<input type="hidden" name="hidKitenDay"   value="<%= apstrDefault_KitenDay%>">
	<input type="hidden" name="hidShimeDay"   value="<%= apstrDefault_ShimeDay%>">
	<input type="hidden" name="hidGatsudoFlg" value="<%= apintDefault_GatsudoFlg%>">
	<input type="hidden" name="hidKigyoKubun" value="<%= CStr(Session("wk_ComType"))%>">

	<input type="hidden" name="hidSelEigyosyoIniVal"value="<%= apSelEigyosyoList %>">
	<input type="hidden" name="hidSelDLPatternTop"	value="<%= apstrSelDLPatternTop %>">
	<input type="hidden" name="hidYear"				value="<%= xYear %>">
	<input type="hidden" name="hidMonth"			value="<%= cfZeroFmt(xMonth,2) %>">
	<input type="hidden" name="hidDay"				value="<%= cfZeroFmt(xDay,2) %>">

<%	If apintJyoken_DLPatternCnt <> 0 Then
		For xIdx = 0 To UBound(aparrJyoken_DLPatternTbl, 2)
		'--- ﾊﾟﾀｰﾝ名
%>		<input type="hidden" name="hidDlFileName_<%= Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4) & aparrJyoken_DLPatternTbl(5, xIdx)%>"
		 value="<%= aparrJyoken_DLPatternTbl(2, xIdx)%>" />
<%		'--- ﾊﾟﾀｰﾝ区分
%>		<input type="hidden" name="hidDLpatternKbn_<%= Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4) & aparrJyoken_DLPatternTbl(5, xIdx)%>"
		 value="<%= aparrJyoken_DLPatternTbl(3, xIdx)%>" />
<%
		Next
	End If
	
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub
%>

<%
Sub asSetDateFeild(xintHyojiKubun)
'************************************************************************
'*  関数名　　	: asSetDateFeild() 
'*  機能概要　	: 日付項目のｾｯﾄ
'*  引数　　　	: xintHyojiKubun：表示内容の制御用区分
'*				:（0:基点日、1:％指定、2:期間指定、3:入出庫日、4:賞味期限）
'*  戻り値　　	: 無し
'*  備考　　　	:
'*	更新履歴	: Rev 11.11.15 新規作成 by 高木
'************************************************************************
Dim xSysDate	'ｼｽﾃﾑ日付
Dim xYear		'年
Dim xMonth		'月
Dim xDay		'日
Dim xIdx		'ｶｳﾝﾀ
	
	'年月日ｾｯﾄ
	xSysDate	= cfSetDatetime
	xYear		= Year(xSysDate)
	xMonth		= Month(xSysDate)
    xDay		= Day(xSysDate)

	'■基点日
	if xintHyojiKubun = 0 then
%>	<span id="idKitenbiArea_Start"  style=" display:none">
<%		'--- 開始年セット
%>		<select id="selBase_Year_From" name="selBase_Year_From">
<%		for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(apstrBaseYearFrom) then %>
			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=xIdx%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>年
<%		'---開始月セット-->
%>		<select id="selBase_Month_From" name="selBase_Month_From">
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrBaseMonthFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'---開始日セット-->
%>		<select id="selBase_Day_From" name="selBase_Day_From">
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrBaseDayFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idKitenbiStartYoubi"></font>&nbsp;
		<img id="idCalender_Kitenbi_S" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selBase_Year_From', 'selBase_Month_From', 'selBase_Day_From', '基点日From', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Kitenbi_S_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
	<span id="idKitenbiArea_End"  style=" display:none">
		&nbsp;～&nbsp;
<%		'--- 終了年セット
%>		<select id="selBase_Year_To" name="selBase_Year_To">
			<option <%If apstrBaseYearTo = "" Then Response.Write("selected"):apstrBaseYearTo = 0 End If%> value=""></option>
<%		for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(apstrBaseYearTo) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%			Else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If
		next
%>		</select>年
<%		'--- 終了月セット
%>		<select id="selBase_Month_To" name="selBase_Month_To">	
			<option <%If apstrBaseMonthTo = "" Then Response.Write("selected"):apstrBaseMonthTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrBaseMonthTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'--- 終了日セット
%>		<select id="selBase_Day_To" name="selBase_Day_To">		
			<option <%If apstrBaseDayTo = "" Then Response.Write("selected"):apstrBaseDayTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrBaseDayTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idKitenbiEndYoubi"></font>&nbsp;
		<img id="idCalender_Kitenbi_E" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selBase_Year_To', 'selBase_Month_To', 'selBase_Day_To', '基点日To', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Kitenbi_E_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>

<%	'■％指定
	elseif xintHyojiKubun = 1 then
		'--- 開始年セット
%>		<select  id="selPer_Year" name="selPer_Year" class="idAlertJyokenArea" style=" display:none">
			<option <%If apstrPerYear = "" Then Response.Write("selected"):apstrPerYear = 0 End If%> value=""></option>
<%		for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(apstrPerYear) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%			Else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If
		next
%>		</select>年
<%		'---開始月セット-->
%>		<select  id="selPer_Month" name="selPer_Month" class="idAlertJyokenArea" style=" display:none">
			<option <%If apstrPerMonth = "" Then Response.Write("selected"):apstrPerMonth = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrPerMonth) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'---開始日セット-->
%>		<select  id="selPer_Day" name="selPer_Day" class="idAlertJyokenArea" style=" display:none">
			<option <%If apstrPerDay = "" Then Response.Write("selected"):apstrPerDay = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrPerDay) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idPercentYoubi"></font>&nbsp;
		<img id="idCalender_Percent" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selPer_Year', 'selPer_Month', 'selPer_Day', '％指定', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Percent_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

		&nbsp;&nbsp;時点で
		<input type="text" name="txtPercentFrom" class="txtNum3" maxlength="3" value="<%= apintPercentFrom %>">
		％&nbsp;～&nbsp;
		<input type="text" name="txtPercentTo"	 class="txtNum3" maxlength="3" value="<%= apintPercentTo %>">
		％&nbsp;内にある食材を表示

<%	'■期間指定
	elseif xintHyojiKubun = 2 then
		'--- 開始年セット
%>		<select  id="selKikanY_From" name="selKikanY_From" class="idAlertJyokenArea" style=" display:none">
			<option <%If apstrKikanYFrom = "" Then Response.Write("selected"):apstrKikanYFrom = 0 End If%> value=""></option>
<%		for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(apstrKikanYFrom) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%			Else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If
		next
%>		</select>年
<%		'---開始月セット
%>		<select  id="selKikanM_From" name="selKikanM_From" class="idAlertJyokenArea" style=" display:none">		
			<option <%If apstrKikanMonthFrom = "" Then Response.Write("selected"):apstrKikanMonthFrom = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrKikanMonthFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'---開始日セット
%>		<select  id="selKikanD_From" name="selKikanD_From" class="idAlertJyokenArea" style=" display:none">		
			<option <%If apstrKikanDayFrom = "" Then Response.Write("selected"):apstrKikanDayFrom = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrKikanDayFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idKikanStartYoubi"></font>&nbsp;
		<img id="idCalender_Kikan_S" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selKikanY_From', 'selKikanM_From', 'selKikanD_From', '期間指定From', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Kikan_S_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

		&nbsp;～&nbsp;
<%		'--- 終了年セット
%>		<select  id="selKikanY_To" name="selKikanY_To" class="idAlertJyokenArea" style=" display:none">
			<option <%If apstrKikanYearTo = "" Then Response.Write("selected"):apstrKikanYearTo = 0 End If%> value=""></option>
<%		for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(apstrKikanYearTo) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%			Else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If
		next
%>		</select>年
<%		'--- 終了月セット
%>		<select  id="selKikanM_To" name="selKikanM_To" class="idAlertJyokenArea" style=" display:none">	
			<option <%If apstrKikanMonthTo = "" Then Response.Write("selected"):apstrKikanMonthTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrKikanMonthTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'--- 終了日セット
%>		<select  id="selKikanD_To" name="selKikanD_To" class="idAlertJyokenArea" style=" display:none">		
			<option <%If apstrKikanDayTo = "" Then Response.Write("selected"):apstrKikanDayTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrKikanDayTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idKikanEndYoubi"></font>&nbsp;
		<img id="idCalender_Kikan_E" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selKikanY_To', 'selKikanM_To', 'selKikanD_To', '期間指定To', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Kikan_E_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

<%	'■入出庫日
	elseif xintHyojiKubun = 3 then
%>		<span class="idNyushukkobiArea" style=" display:none">
<%		'--- 開始年セット
%>		<select  id="selNyushukkoYear_From" name="selNyushukkoYear_From">
			<option <%If apstrNyushukkoYearFrom = "" Then Response.Write("selected"):apstrNyushukkoYearFrom = 0 End If%> value=""></option>
<%		for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(apstrNyushukkoYearFrom) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%			Else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If
		next
%>		</select>年
<%		'---開始月セット
%>		<select  id="selNyushukkoMonth_From" name="selNyushukkoMonth_From" class="idNyushukkobiArea" style=" display:none">		
			<option <%If apstrNyushukkoMonthFrom = "" Then Response.Write("selected"):apstrNyushukkoMonthFrom = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrNyushukkoMonthFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'---開始日セット
%>		<select  id="selNyushukkoDay_From" name="selNyushukkoDay_From" class="idNyushukkobiArea" style=" display:none">		
			<option <%If apstrNyushukkoDayFrom = "" Then Response.Write("selected"):apstrNyushukkoDayFrom = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrNyushukkoDayFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idNyushukkoStartYoubi"></font>&nbsp;
		<img id="idCalender_Nyushukkoi_S" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selNyushukkoYear_From', 'selNyushukkoMonth_From', 'selNyushukkoDay_From', '入出庫日From', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Nyushukko_S_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

		&nbsp;～&nbsp;
<%		'--- 終了年セット
%>		<select  id="selNyushukkoYear_To" name="selNyushukkoYear_To" class="idNyushukkobiArea" style=" display:none">
			<option <%If apstrNyushukkoYearTo = "" Then Response.Write("selected"):apstrNyushukkoYearTo = 0 End If%> value=""></option>
<%		for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(apstrNyushukkoYearTo) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%			Else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If
		next
%>		</select>年
<%		'--- 終了月セット
%>		<select  id="selNyushukkoMonth_To" name="selNyushukkoMonth_To" class="idNyushukkobiArea" style=" display:none">	
			<option <%If apstrNyushukkoMonthTo = "" Then Response.Write("selected"):apstrNyushukkoMonthTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrNyushukkoMonthTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'--- 終了日セット
%>		<select  id="selNyushukkoDay_To" name="selNyushukkoDay_To" class="idNyushukkobiArea" style=" display:none">		
			<option <%If apstrNyushukkoDayTo = "" Then Response.Write("selected"):apstrNyushukkoDayTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrNyushukkoDayTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idNyushukkoEndYoubi"></font>&nbsp;
		<img id="idCalender_Nyushukko_E" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selNyushukkoYear_To', 'selNyushukkoMonth_To', 'selNyushukkoDay_To', '入出庫日To', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Nyushukko_E_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		</span>
		
<%	'■賞味期限
	elseif xintHyojiKubun = 4 then
		'--- 開始年セット
%>		<input type="text" id="selSyoumikigenYear_From" name="selSyoumikigenYear_From" class="txtNum7" maxlength="4" value="<%= apstrSyoumikigenYearFrom %>">年
<%		'---開始月セット
%>		<select  id="selSyoumikigenMonth_From" name="selSyoumikigenMonth_From">		
			<option <%If apstrSyoumikigenMonthFrom = "" Then Response.Write("selected"):apstrSyoumikigenMonthFrom = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrSyoumikigenMonthFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'---開始日セット
%>		<select  id="selSyoumikigenDay_From" name="selSyoumikigenDay_From">		
			<option <%If apstrSyoumikigenDayFrom = "" Then Response.Write("selected"):apstrSyoumikigenDayFrom = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrSyoumikigenDayFrom) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idSyoumikigenStartYoubi"></font>&nbsp;
		<img id="idCalender_Syoumikigen_S" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selSyoumikigenYear_From', 'selSyoumikigenMonth_From', 'selSyoumikigenDay_From', '賞味期限From', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Syoumikigen_S_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

		&nbsp;～&nbsp;
<%		'--- 終了年セット
%>		<input type="text" id="selSyoumikigenYear_To" name="selSyoumikigenYear_To" class="txtNum7" maxlength="4" value="<%= apstrSyoumikigenYearTo %>">年
<%		'--- 終了月セット
%>		<select  id="selSyoumikigenMonth_To" name="selSyoumikigenMonth_To">	
			<option <%If apstrSyoumikigenMonthTo = "" Then Response.Write("selected"):apstrSyoumikigenMonthTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  12
			if cint(xIdx) = cint(apstrSyoumikigenMonthTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>月
<%		'--- 終了日セット
%>		<select  id="selSyoumikigenDay_To" name="selSyoumikigenDay_To">		
			<option <%If apstrSyoumikigenDayTo = "" Then Response.Write("selected"):apstrSyoumikigenDayTo = 0 End If%> value=""></option>
<%		for xIdx = 1 to  31
			if cint(xIdx) = cint(apstrSyoumikigenDayTo) then
%>			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			else
%>		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
<%			end if
		next
%>		</select>日
		<font id="idSyoumikigenEndYoubi"></font>&nbsp;
		<img id="idCalender_Syoumikigen_E" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			onclick="csSetCalender('selSyoumikigenYear_To', 'selSyoumikigenMonth_To', 'selSyoumikigenDay_To', '賞味期限To', null, null, '<%= Year(Now)-1 %>', '<%= Year(Now)+1 %>', 100, 180);">
		<img id="idCalender_Syoumikigen_E_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

<%	end if

End Sub
%>