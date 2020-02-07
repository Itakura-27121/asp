<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　　　  : Rev 12.4.10 新規作成 by 佐藤
'*  　　　　　　    : Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrSysDate				'ｼｽﾃﾑ日付

Dim apintKbn					'店舗区分
Dim apstrGetudo					'月度

Dim apstrKitenbi		'基点日


%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.4.10 新規作成 by 佐藤
'************************************************************************
	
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
'*  更新履歴　　: Rev 12.4.10 新規作成 by 佐藤
'************************************************************************
	
	Select Case cfGetKijunbi(aplngKigyoCd,apstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & Err.Description, "Error", Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select	
	
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    apstrSysDate = Left(cfSetDatetime(), 10)
    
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
'*  更新履歴    : Rev 12.4.10 新規作成 by 佐藤
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Dim xKigyoNm
Dim aplngIdx
dim apintYear
dim apintMonth

%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
  <table width="100%" align="left" class="tbl_radius tbl_border">
	<!-- 年月 -->
	<tr>
		<td width="100px" class="cell_header">年月</td>
		<td nowrap height="20px" class="cell_field">
			
			<% '管理者の場合はテキストボックス%>
			<% if Trim(CStr(Session("ComType"))) = 1 then %>
				<input type="text" class="txtNum4" id="Taisho_Year" name="Taisho_Year" value='<%=datepart("yyyy",apstrSysDate)%>' 
				maxlength="4">
			<%else%>
				<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 60px">
				<%
				apintYear = left(apstrSysDate,4)
				for aplngIdx = apintYear - 2 to  apintYear + 2
					if aplngIdx = CLng(left(apstrSysDate,4)) then	'システム年か？%>
						<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
					end if			
				next 
				%>
				</select>
			<%end if%>
			年
			<!--月-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 50px">
			<%
			apintMonth = CLng(mid(apstrSysDate,6,2))
			for aplngIdx = 1 to  12
				
				if aplngIdx = apintMonth then	'システム月か？%>
					<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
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
	<% end if %>	
	<!-- 店舗 -->
	<% if (apintKbn = "1") then '店舗ﾛｸﾞｲﾝ時ﾏﾙﾁｾﾚｸﾄ非表示 %>
		<tr>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" style="height:100px;">
			  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_select_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
				</select>
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
				<% if (apintFcKbn = 0) then '本部・店舗ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ企業CD %>	
					<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
				<% Elseif (apintFcKbn = 3) then 'SVRログイン時は企業CDは0 %>	
					<input type="hidden" name="selKigyoList" value="0">
				<% End If %>	
			</td>	
		</tr>
	<% end if %>

	</table>
</td></tr>
<tr><td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="frmKensaku.reset();" />
			</td>
		</tr>
	</table>	
</td></tr>
</table>

<!-- いらなさそう -->

	<input type="hidden" name="hidTenpoKbn" value="<%=apintKbn%>">
	<input type="hidden" name="hidBaseDate" value="<%=apstrKitenbi%>">
	
<!-- 検索条件Cookie保存用hidden -->
	<input type="hidden" name="hidSelTenpo"		value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidSelKigyo"		value="<%=aplngKigyoCd%>">
	
<!-- 店舗ﾛｸﾞｲﾝ時のみ設定 -->
<% If CLng(apintKbn) <> 1 Then %>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
	<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
<% End If %>
		
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPOALL%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">

	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">

<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
 </form>
<%
End Sub
%>
