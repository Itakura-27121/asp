<%
'************************************************************************
'*	ファイル名		: kensaku_html.asp
'*	版数			: 001
'*	機能概要		: 検索画面関連の表示処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>

<%
Sub asMake_Header_Kensaku()
'************************************************************************
'*	関数名			: Sub asMake_Header_Kensaku
'*	版数			: 001
'*	機能概要		: HTMLヘッダの中身作成（検索画面用・フレーム用）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_HEADER_TITLE %></title>
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script src="../../common/javascript/calender.js"></script>
<script src="../../common/javascript/jquery.js"></script>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//onload処理関連
<%
	Call as_asjOnloadKensaku
	Call as_asjResetKensaku
	Call as_asjInitializeKensaku
%>

//クッキーから値を取得して画面に設定
<%	Call as_asjLoadCookieData %>

//画面の値をクッキーに保存
<%	Call as_asjSaveCookieData %>

//曜日設定処理（最終更新日）
<%	Call as_asjSetWeekdayName %>

//管理単位変更処理
<%	Call as_asjOnChangeControlTani %>

//カレンダーボタン押下処理（最終更新日）
<%	Call as_asjSetCalender %>

//日付のクリア
<%	Call as_asjClearDate %>

//-->
</script>
<%	'クッキー操作関数 %>
<%	Call csGetCookie %>
<%	Call csSetCookie %>
<%
	If Not(afIsKigyoLogin()) Then
		'企業プルダウンと大分類プルダウンを連動
		Call csChgSecondListValue
		
		'第２リストVALUE値格納配列名
		cgstrSecondValueNm	= "valDaibunrui"
		'第２リスト名称格納配列名
		cgstrSecondTextNm = "txtDaibunrui"
		'第２リスト(第１毎)の件数格納配列名
		cgstrSecondCountNm	= "cntDaibunrui"
		'配列セット(第１リスト:企業)
		call csMoveArray(apstrKigyoListTbl, cgintFirst)
		'配列セット(第２リスト:大分類)
		call csMoveArray(apstrDaibunruiListTbl, cgintSecond)
		'JavaScript配列セット
		call csMakeSecondArray(SQL_SUCCESS, apintKigyoListCnt, 0, 0, 1, 2)
	End If
End Sub
%>

<%
Sub asMake_Html_Kensaku()
'************************************************************************
'*	関数名			: Sub asMake_Html_Kensaku
'*	版数			: 001
'*	機能概要		: 検索画面のHTML作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xintYearFrom	'system日付の年 - 2
Dim xintYearTo		'system日付の年
Dim xstrUpdateYear	'最終更新日の規定値（年）
Dim xstrUpdateMonth	'最終更新日の規定値（月）
Dim xstrUpdateDay	'最終更新日の規定値（日）
Dim xIdx
	xintYearFrom = Year(Now) - 2
	xintYearTo = Year(Now)
	xstrUpdateYear  = cfZeroFmt(Year(CDate(apstrUpdateDate)), 4)
	xstrUpdateMonth = cfZeroFmt(Month(CDate(apstrUpdateDate)), 2)
	xstrUpdateDay   = cfZeroFmt(Day(CDate(apstrUpdateDate)), 2)
%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px;left:400px; background-color:white;">
</div>
<form name="frmKensaku" action="meisai.asp" method="post" target="fraMeisai" onsubmit="return false">
	<table border="1" cellspacing="1" cellpadding="2"
	 width="98%" align="center"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup>
		<col style="color:white; background-color:<% = MASTER_TABLE_TITLE %>" width="100px" />
		<col style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" />
		<col style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" width="80px" />
	</colgroup>
	<tr height="22px">
		<td nowrap>
			表示件数
		</td>
		<td nowrap>
			<select name="selKensu" style="width:45px">
				<%	For xIdx = 5 To 25 Step 5 %>
				<option value="<% = xIdx %>"><% = xIdx %></option>
				<%	Next %>
			</select>件
		</td>
		<td nowrap>
			<input type="button" name="btnReset" id="btnReset"
			 value="入力リセット" style="WIDTH: 90px"
			 onclick="asjResetKensaku();" />
		</td>
	</tr>
	<%	If afIsKigyoLogin() Then %>
	<tr height="22px">
		<td nowrap>
			仕入先名
		</td>
		<td colspan="2" nowrap>
			<select name="selShiiresaki" id="selShiiresaki" style="width: 100%">
				<%	Call csMakeList(apstrShiiresakiListTbl, 0, 1, null, True, apintShiiresakiListCnt) %>
			</select>
			<input type="hidden" name="rdoControlTani" value="1" />
		</td>
	</tr>
	<%	Else %>
	<tr height="22px">
		<td nowrap>
			企業名
		</td>
		<td colspan="2" nowrap>
			<select name="selKigyo" id="selKigyo" style="width: 100%"
			 onchange="csChgSecondListValue(frmKensaku.selDaibunrui, frmKensaku.selKigyo.selectedIndex, null, true, true, valDaibunrui, txtDaibunrui, cntDaibunrui, null)">
				<%	Call csMakeList(apstrKigyoListTbl, 0, 1, null, True, apintKigyoListCnt) %>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap>
			管理単位
		</td>
		<td colspan="2" nowrap>
			<input type="radio" name="rdoControlTani" id="rdoControlTani_1" value="<% =P_CON_KANRI_TANI_KIGYO %>"
			 onclick="asjOnChangeControlTani();" checked>
			<label for="rdoControlTani_1">企業単位</label>
			<input type="radio" name="rdoControlTani" id="rdoControlTani_2" value="<% =P_CON_KANRI_TANI_SYOKUZAI %>"
			 onclick="asjOnChangeControlTani();">
			<label for="rdoControlTani_2">食材単位</label>
		</td>
	</tr>
	<%	End If  %>
	<tr height="22px">
		<td nowrap>
			大分類名
		</td>
		<td colspan="2" nowrap>
			<select name="selDaibunrui" id="selDaibunrui" style="width: 100%">
				<%	If afIsKigyoLogin() Then %>
				<%		Call csMakeList(apstrDaibunruiListTbl, 0, 1, null, True, apintDaibunruiListCnt) %>
				<%	End if %>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap>
			最終更新日
		</td>
		<td nowrap>
			<table width="240px" cellpadding="0" cellspacing="0">
			<tr>
				<td width="220px;">
					<select id="selUpdateYear" name="selUpdateYear" size="1" style="height: 15px; width: 60px;"
					 onchange="asjSetWeekdayName();">
						<%	Call asMakeCalendarList(xintYearFrom, xintYearTo, 4, xstrUpdateYear, "0000") %>
					</select>年
					<select id="selUpdateMonth" name="selUpdateMonth" size="1" style="height: 15px; width: 40px;"
					 onchange="asjSetWeekdayName();">
						<%	Call asMakeCalendarList(1, 12, 2, xstrUpdateMonth, "00") %>
					</select>月
					<select id="selUpdateDay" name="selUpdateDay" size="1" style="height: 15px; width: 40px;"
					 onchange="asjSetWeekdayName();">
						<%	Call asMakeCalendarList(1, 31, 2, xstrUpdateDay, "00") %>
					</select>日
					<span id="lblUpdateWeekday">(■)</span>
				</td>
				<td>
					<img src="../images/calender.gif" style="width:15px;height:14px;" width="15" height="14"
					 onclick="asjSetCalender();">
				</td>
			</tr>
			</table>


		</td>
		<td nowrap>
			<input type="button" name="btnClearDate" id="btnClearDate"
			 value="指定なし" style="WIDTH: 90px;"
			 onclick="asjClearDate();" />
		</td>
	</tr>
	<tr height="22px">
		<td nowrap>
			食材コード
		</td>
		<td colspan="2" nowrap>
			<input type="text" name="txtCodeFrom" id="txtCodeFrom" maxlength="13"
			 value="" style="ime-mode: disabled; height: 18px; width: 100px; text-align: right;">
			～
			<input type="text" name="txtCodeTo" id="txtCodeTo" maxlength="13"
			 value="" style="ime-mode: disabled; height: 18px; width: 100px; text-align: right;">
		</td>
	</tr>
	<tr height="22px">
		<td nowrap>
			食材名
		</td>
		<td colspan="2" nowrap>
			＊
			<input type="text" name="txtName" id="txtName" maxlength="50"
			 value="" style="height: 18px; width: 90%;">
			＊
		</td>
	</tr>
	<tr height="22px">
		<td nowrap>
			在庫管理対象
		</td>
		<td colspan="2" nowrap>
			<input type="radio" name="rdoZaikoKanriTaisho" id="rdoZaikoKanriTaisho_0" value="<% =P_CON_ZAIKO_KANRI_TAISHO_ALL %>" checked>
			<label for="rdoZaikoKanriTaisho_0">全て</label>
			<input type="radio" name="rdoZaikoKanriTaisho" id="rdoZaikoKanriTaisho_1" value="<% =P_CON_ZAIKO_KANRI_TAISHO_YES %>">
			<label for="rdoZaikoKanriTaisho_1">対象分</label>
			<input type="radio" name="rdoZaikoKanriTaisho" id="rdoZaikoKanriTaisho_2" value="<% =P_CON_ZAIKO_KANRI_TAISHO_NO %>">
			<label for="rdoZaikoKanriTaisho_2">対象外分</label>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap>
			警告数
		</td>
		<td colspan="2" nowrap>
			<input type="radio" name="rdoKeikokuNum" id="rdoKeikokuNum_0" value="<% = P_CON_KEIKOKU_NUM_ALL %>" checked>
			<label for="rdoKeikokuNum_0">全て</label>
			<input type="radio" name="rdoKeikokuNum" id="rdoKeikokuNum_1" value="<% = P_CON_KEIKOKU_NUM_INPUT %>">
			<label for="rdoKeikokuNum_1">入力値</label>
			<input type="radio" name="rdoKeikokuNum" id="rdoKeikokuNum_2" value="<% = P_CON_KEIKOKU_NUM_ZERO %>">
			<label for="rdoKeikokuNum_2">未入力</label>
		</td>
	</tr>
	</table>
	<%'ページ制御パラメータ %>
	<input type="hidden" name="hidRcdNumber" value="0" />
	<input type="hidden" name="hidPageHoukou" value="0" />
	<%'キー項目 %>
	<input type="hidden" name="hidSessionID" value="<% = agstrSessionID %>" />
	<input type="hidden" name="hidCreateDate" value="" />
	<%'処理制御パラメータ %>
	<input type="hidden" name="hidCreateWork" value="true" />
	<input type="hidden" name="hidUpdateWork" value="false" />
	<input type="hidden" name="hidUpdateMeisai" value="false" />
</form>
<%
End Sub
%>
