<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.6.20  新規作成 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************

'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrSysDate				'ｼｽﾃﾑ日付

Dim apintKbn					'店舗区分(0:店舗 1:本部 2:配送部門)
Dim apstrGetudo					'月度

Dim apstrKitenbi				'基点日

Dim apstrShitei					'対象期間(単日/範囲)

Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

dim apintYear
dim apintMonth
dim apintDate


Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.6.20  新規作成 by 佐藤
'************************************************************************
	
	'HTML作成
	call asKensakuMakeHTML

End Sub


function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.6.20  新規作成 by 佐藤
'*              : Rev 15.9.1   No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック対応 by 江崎
'************************************************************************

	Select Case cfGetKijunbi(aplngKigyoCd,apstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & Err.Description, "Error", Session("PROCID"))
		call asEditError(99)
		'call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditError(1)
		'call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select	
	
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    apstrSysDate = Left(cfSetDatetime(), 10)
    
	apintYear = CLng(left(apstrSysDate,4))
	apintMonth = CLng(mid(apstrSysDate,6,2))
	apintDate = CLng(right(apstrSysDate,2))
		
    
	afGetHiduke = true

End function


Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.6.20  新規作成 by 佐藤
'*              : Rev 15.8.20  No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
Dim aplngIdx
Dim xKigyoNm


%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
	<table width="715px" align="left" class="tbl_radius tbl_border">
	
	<!-- 期間指定 -->
	<tr>
		<td class="cell_header" width="120px">検索条件</td>

		<td class="cell_field">
			<input type="radio" value="0" name="rdoSearch" id="rdoSearch_0" checked>
			<label for="rdoSearch_0">日別</label>
			<input type="radio" value="1" name="rdoSearch" id="rdoSearch_1">
			<label for="rdoSearch_1">従業員別</label>
		</td>			

	</tr>
	<tr>
		<td class="cell_header" width="120px">対象期間</td>
		<td class="cell_field cell_select_field">
			<!-- ■FROM■ -->
			<span id="idTargetKikanArea_From">
				<!-- 年 -->
				<% '管理者の場合はテキストボックス%>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value='<%=apintYear%>' maxlength="4" onchange="afGetYoubi_F();">
				<%else%>
				    <select size="1" id="idFromYear" name="selFromYear" style="HEIGHT: 20px; WIDTH: 60px" onchange="afGetYoubi_F();">
					<%
					for aplngIdx = apintYear - 2 to  apintYear + 2
						if aplngIdx = apintYear then%>
							<option value="<%= aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if
					next 
					%>
					</select>

				<%end if%>				
				年
				
				<!--月-->
				<select size="1" id="idFromMonth" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
				<%
				for aplngIdx = 1 to  12
					if aplngIdx = apintMonth then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				月
				
				<!--日-->
				<select size="1" id="idFromDay" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
				<%
				for aplngIdx = 1 to 31
					if aplngIdx = apintDate then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				日
				<!-- カレンダー -->	
				<!--曜日-->
				<span id="idFromYoubi"></span>&nbsp;
				<!-- カレンダー -->
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象期間From', '', afGetYoubi_F, '1900', '2999', 200, 100);">
				<%else%>	
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象期間From', '', afGetYoubi_F, '<%= apintYear - 2%>', '<%= apintYear + 2%>', 200, 100);">
				<%end if%>	
				<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			
			<!-- ■TO■ -->
			<span id="idTargetKikanArea_To" style="display:none">
			～
				<!-- 年 -->
				<% '管理者の場合はテキストボックス%>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<input type="text" id="idToYear" name="selToYear" class="txtNum4" value='<%=apintYear%>' maxlength="4" onchange="afGetYoubi_T();">
				<%else%>
				    <select size="1" id="idToYear" name="selToYear" style="HEIGHT: 20px; WIDTH: 60px" onchange="afGetYoubi_T();">
					<%
					for aplngIdx = apintYear - 2 to  apintYear + 2
						if aplngIdx = apintYear then%>
							<option value="<%= aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if
					next 
					%>
					</select>

				<%end if%>				
				年				
				
				<!--月-->
				<select size="1" id="idToMonth" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_T();">
				<%
		
				for aplngIdx = 1 to  12
					if aplngIdx = apintMonth then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				月
				<!--日-->
				<select size="1" id="idToDay" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_T();">
				<%
				for aplngIdx = 1 to 31
					if aplngIdx = apintDate then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				日
				<!--曜日-->
				<span id="idToYoubi"></span>&nbsp;
				<!-- カレンダー -->
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '対象期間To', '', afGetYoubi_T, '1900', '2999', 200, 100);">
				<%else%>
					<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '対象期間To', '', afGetYoubi_T, '<%= apintYear - 2%>', '<%= apintYear + 2%>', 200, 100);">
				<%end if%>
				<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			
		</td>
	</tr>
	<% if (apintFcKbn = 1) or (apintFcKbn = 2) then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、店舗のﾏﾙﾁｾﾚｸﾄ表示 %>
	<tr>
		<% if apintFcKbn = 1 then	
			'FCｻﾞｰ
				xKigyoNm = "企業名(R)"
			elseIf apintFcKbn = 2 then	
			'FCｼﾞｰ
				xKigyoNm = "企業名(E)"
			end if
		 %>		 		
		<!-- 企業名 -->
		<td class="cell_header"><% = xKigyoNm %></td>
		<td class="cell_field">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
		</td>	
	</tr>
	<% elseif (apintFcKbn = 0) then %>
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngKigyoCd %>">
	
	<% else %>
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
	<% end if %>	
	
	<% if (apintKbn <> CON_TENPO) then '店舗ﾛｸﾞｲﾝ時ﾏﾙﾁｾﾚｸﾄ非表示 %>
		<tr>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener">
			  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_select_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
				</select>
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">

			</td>	
		</tr>
	<% else %>
		<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
	
	<% end if %>
	
	<!-- 従業員区分 -->
	<tr>
		<td class="cell_header">従業員区分</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoJugyoin" id="rdoJugyoin_0">
			<label for="rdoJugyoin_0">社員</label>
			<input type="radio" value="1" name="rdoJugyoin" id="rdoJugyoin_1">
			<label for="rdoJugyoin_1">PA</label>
			<input type="radio" value="2" name="rdoJugyoin" id="rdoJugyoin_2" checked>
			<label for="rdoJugyoin_2">全員</label>
		</td>
	</tr>
	
	<!-- 従業員 -->
	<tr>
		<td class="cell_header_search JugyoinSearchAreaOpener_Param">
			従業員
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<%'従業員検索レイヤー用hidden項目 %>
			<input type="hidden" class="Id_Label"	value="idJyugyoinName">
			<input type="hidden" class="Id_Value"	value="txtJyugyoin">
			<input type="hidden" class="Id_Kigyo"	value="idKigyoSelector">
			<input type="hidden" class="Id_Tenpo"	value="idTenpoSelector">
			<input type="hidden" class="LayerTop"	value="100">
			<input type="hidden" class="LayerLeft"	value="100">
		</td>
		<td class="cell_field">
			<div id="idJyugyoinArea">
				<input type="text" id="txtJyugyoin" name="txtJyugyoin" maxlength="8" class="txtNum8" />
				<span id="idJyugyoinName"></span><% 'TODO%>
			</div>

			<select id="idBusho2Selector" name="selBusho" class="sel_100per" size="4" style="margin:2px 0px;display:none">
			</select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" id="idSelect_Busho2_InitValue">

		</td>	
	</tr>
	
	<!-- 申請/予定表示 -->
	<tr>
		<td class="cell_header">申請/予定表示</td>
		<td class="cell_field">
			<input type="radio" name="rdoShinseiYotei" id="rdoShinseiYotei_0" value="1" checked>
				<label for="rdoShinseiYotei_0">有</label>
			<input type="radio" name="rdoShinseiYotei" id="rdoShinseiYotei_1" value="0">
				<label for="rdoShinseiYotei_1">無</label>
		</td>
	</tr>
	
	<!-- 従業員表示区分 -->
	<tr>
		<td class="cell_header">従業員表示区分</td>
		<td class="cell_field">
		<span id="idTargetDispKbn">
		
			<input type="radio" name="rdoDispKbn" id="rdoDispKbn_0" value="0" checked>
				<label for="rdoDispKbn_0">シフト入力済み従業員(出勤者のみ)</label>
			<input type="radio" name="rdoDispKbn" id="rdoDispKbn_1" value="1">
				<label for="rdoDispKbn_1">シフト入力済み従業員</label>
			<input type="radio" name="rdoDispKbn" id="rdoDispKbn_2" value="2">
				<label for="rdoDispKbn_2">全従業員</label>
		</span>
		
		</td>
	</tr>		
	</table>
</td></tr>
<tr><td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asjClearSubWin();" />
			</td>
		</tr>
	</table>	
</td></tr>
</table>


	<input type="hidden" name="hidTenpoKbn" value="<%=apintKbn%>">
	<input type="hidden" name="hidKitenbi" value="<%=apstrKitenbi%>">

	<input type="hidden" id="hidJyugyoinDefaultYear">
	<input type="hidden" id="hidJyugyoinDefaultMonth">
	<input type="hidden" id="hidJyugyoinDefaultDay">

<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPOALL%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensaku">
	<%'カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="idDivMain">
	
	<%'従業員検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Jyugyoin2_LayerTop"    value="100">
	<input type="hidden" id="idSearch_Jyugyoin2_LayerLeft"   value="100">
	<input type="hidden" id="idSearch_Jyugyoin2ValueFieldId" value="txtJyugyoin">
	<input type="hidden" id="idSearch_Jyugyoin2NameFieldId"  value="idJyugyoinName">
	<input type="hidden" id="idSearch_Jyugyoin2_HideIdName"  value="divKensaku">
	
	<input type="hidden" id="idSearch_Jyugyoin2DefaultYearFieldId"  value="hidJyugyoinDefaultYear">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultMonthFieldId" value="hidJyugyoinDefaultMonth">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultDayFieldId"   value="hidJyugyoinDefaultDay">

<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
</form>
<%
End Sub
%>
