<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　		: Rev12.7.9 新規作成 by 佐藤
'*                  : Rev15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*                  : Rev15.10.13 №15_035 スマホ版従業員検索レイヤ位置調整 by 西野
'*                  : Rev 24.7.2  V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
%>
<%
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

dim apintYear
dim apintMonth
dim apintDate

dim apintSelYear
dim apintSelMonth
dim apintSelDate

Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue


%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　	: Rev12.7.9 新規作成 by 佐藤
'*              : Rev15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
	
	
	if (aplngShiftMode = "2") then
	'スマートフォン/従業員固定モード
		apintSelYear = CLng(left(apstrShiftYMD,4))
		apintSelMonth = CLng(mid(apstrShiftYMD,5,2))
		apintSelDate = CLng(right(apstrShiftYMD,2))
	else
	'PC,スマートフォン/通常モード
		apintSelYear = apintYear
		apintSelMonth = apintMonth
		apintSelDate = apintDate
	end if
	
	
	'HTML作成
	call asKensakuMakeHTML

End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: Rev12.7.9 新規作成 by 佐藤
'*              : Rev15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************

	Select Case cfGetKijunbi(aplngKigyoCd,apstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & Err.Description, "Error", Session("PROCID"))
		call asEditError(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditError(1)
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
%>
<%
Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: Rev12.7.9 新規作成 by 佐藤
'*              : Rev15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応、従業員検索対応 by 佐藤
'*              : Rev15.10.13 №15_035 スマホ版従業員検索レイヤ位置調整 by 西野
'************************************************************************
Dim aplngIdx
Dim xKigyoNm
Dim xWidth			 '年の幅指定(スマートフォンの場合表示が切れてしまうため)
Dim xJugyoinLayerTop '従業員検索レイヤ縦位置指定
Dim xJugyoinLayerLeft'従業員検索レイヤ横位置指定

if (aplngShiftMode = "0") then
	xWidth = 60
    xJugyoinLayerTop =  100
    xJugyoinLayerLeft = 100
else
	xWidth = 70
    xJugyoinLayerTop =  50
    xJugyoinLayerLeft = 10
end if

%>

<!--HTML本文開始-->
<br>
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
	<table width="100%" align="left" class="tbl_radius tbl_border">

	<!-- 期間指定 -->
	
	<%if aplngShiftMode = "1" then %>
	<% 'スマートフォン/通常モードのみ表示%>
	<tr>
		<td class="cell_header" style="width:20%;">検索条件</td>

		<td class="cell_field">
			<input type="radio" value="0" name="rdoSearch" id="rdoSearch_0" checked>
			<label for="rdoSearch_0">日別</label>
			<input type="radio" value="1" name="rdoSearch" id="rdoSearch_1">
			<label for="rdoSearch_1">従業員別</label>
		</td>			

	</tr>
	
	<%else%>
	<% 'スマートフォン/従業員固定モード時は従業員別固定(それ以外はダミーで使用)%>
		<input type="hidden" name="rdoSearch" value="1">
	<%end if%>
	
	
	<tr>
		<td class="cell_header">対象日</td>
		<td class="cell_field cell_select_field">
			<span id="idTargetKikanArea_From">
				<!-- 年 -->
				<% '管理者の場合はテキストボックス%>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value='<%=apintYear%>' maxlength="4" onchange="afGetYoubi_F();">
				<%else%>
					<select size="1" name="selFromYear" id="idFromYear" onchange="afGetYoubi_F();">
					<%
					for aplngIdx = apintYear - 2 to  apintYear + 2
						if aplngIdx = apintSelYear then%>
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
				<select name="selFromMonth" id="idFromMonth" size="1" onchange="afGetYoubi_F();">
				<%
				for aplngIdx = 1 to  12
					if aplngIdx = apintSelMonth then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				月
				
				<!--日-->
				<select name="selFromDay" id="idFromDay" size="1" onchange="afGetYoubi_F();">
				<%
				for aplngIdx = 1 to 31
					if aplngIdx = apintSelDate then%>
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
				<span id="idFromYoubi"></span>
				<!-- カレンダー -->
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象日', '', afGetYoubi_F, '1900', '2999', 200, 100);">
				<%else%>
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象日', '', afGetYoubi_F, '<%= apintYear - 2%>', '<%= apintYear + 2%>', 200, 100);">
				<%end if%>
				
				<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			
		</td>
	</tr>
	
	<% if aplngShiftMode <> "2" then %>
	<% 'スマートフォン/従業員固定モード時は非表示%>
	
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
				
				<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=aplngShiftKigyoCd%>">
				<% if aplngShiftMode = "0" then %>
				<!-- 選択なしを表示 -->
					<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
				<% else %>
				<!-- 選択なしを非表示 -->
					<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
				<% end if %>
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
					
					
					<% if aplngShiftMode = "0" then %>
					<!-- 選択なしを表示 -->
						<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
					<% else %>
					<!-- 選択なしを非表示 -->
						<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
					<% end if %>

					<% if aplngShiftMode = "2" then  %>
						<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" 
							value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngShiftTenpoCd, apstrLogonId, True)%>">
					<% end if %>

				</td>	
			</tr>
		<% else %>
			<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
		<% end if %>

		<!-- 部署名 -->
		<tr>
			<td class="cell_header">部署名</td>
			<td class="cell_field">
				<select id="idBusho2Selector" name="selBusho" class="sel_100per">
				</select>
				<%'部署セレクト用hidden項目%>
                <input type="hidden" id="idBusho2Selector_InitValue">
		        <input type="hidden" id="idBusho2Selector_FlagNoSelect"  value="1">
		        <input type="hidden" id="idBusho2Selector_ValueType"     value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
		        <input type="hidden" id="idBusho2Selector_IdKigyoSelect" value="idKigyoSelector">

                <% If apblnOnlyKigyoBusho Then %>
 		            <input type="hidden" aspitignore="true" id="idBusho2Selector_IdTenpoSelect" value="">
                <% Else %>
 		            <input type="hidden" aspitignore="true" id="idBusho2Selector_IdTenpoSelect" value="idTenpoSelector">
                <% End If %>
                <input type="hidden" id="idBusho2Selector_FlagManageBusho" name="idBusho2Selector_FlagManageBusho">
                <input type="hidden" aspitignore="true" id="idBusho2Selector_ShiborikomiKbn" value="1">

			</td>
		</tr>
	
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
				従業員<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
                <input type="hidden" class="Id_Label"   value="idJyugyoinName">
                <input type="hidden" class="Id_Value"   value="txtJyugyoin">
                <input type="hidden" class="Id_Kigyo"   value="idKigyoSelector">
                <input type="hidden" class="Id_Tenpo"   value="idTenpoSelector">
                <input type="hidden" class="Id_Busho"   value="idBusho2Selector">
                <input type="hidden" class="Id_KijunDate"   value="hidJyugyoinDefaultDate">
                <input type="hidden" class="LayerTop"   value="<%=xJugyoinLayerTop %>">
                <input type="hidden" class="LayerLeft"  value="<%=xJugyoinLayerLeft%>">
			</td>
			<td class="cell_field">
				<div id="idJyugyoinArea">
					<input type="text" id="txtJyugyoin" name="txtJyugyoin" maxlength="8" class="txtNum8" />
					<span id="idJyugyoinName"></span>
				</div>
			</td>	
		</tr>
	
	<%else%>
	
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngShiftKigyoCd %>">
		<input type="hidden" name="selTenpo" value="<%= aplngShiftTenpoCd %>">
		<input type="hidden" name="selBusho" value="0">
		<input type="hidden" id="txtJyugyoin" name="txtJyugyoin" value="<%= aplngShiftJugyoinCd %>">
	
	<%end if%>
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

	
	<input type="hidden" name="hidKitenbi" value="<%=apstrKitenbi%>">
	<input type="hidden" name="hidShiftMode" value="<%=aplngShiftMode%>">

	<input type="hidden" id="hidJyugyoinDefaultDate">

<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPOALL%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensaku">
	<%'カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="idDivMain">
	
	<%'従業員検索レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
</form>

<%
End Sub
%>




