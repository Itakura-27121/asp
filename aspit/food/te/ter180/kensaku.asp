<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　　　  : Rev 12.5.14 新規作成 by 小川
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd	          	'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd	          	'店舗ｺｰﾄﾞ
Dim apintInitHiduke	          	'売上初期日付
Dim apstrTaisyoKikan            '対象期間
Dim apstrKikanType              '対象期間タイプ
Dim apstrOutputType		        '出力区分タイプ
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.5.14 新規作成 by 小川
'************************************************************************
	
	'初期値設定
	'対象期間
	If apstrKikanType = "" Then
	    apstrKikanType = 0
	End If
	'出力区分
	If apstrOutputType = "" Then
	    apstrOutputType = 2
	End If

	'HTML作成
	call asKensakuMakeHTML

End Sub
%>
<%
Function afGetInitHiduke()
'************************************************************************
'*  関数名　　: Function afGetInitHiduke() 
'*  版数　　　: 001
'*  機能概要　: 売上初期日付を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************
	Dim xSql		'SQL文

	afGetInitHiduke = False
	
	'対象期間に表示する日付を判断
	xSql = "SELECT 売上初期日付 FROM M_企業修正" & _
		   " WHERE 企業CD = " & aplngKigyoCd 
 
	Select Case cfGetSearchData(xSql,apintInitHiduke,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetInitHiduke(kensaku.asp):" & _
							    err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			exit function
		Case SQL_SUCCESS
	End Select

	afGetInitHiduke = True

End Function
%>

<%
Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.5.14 新規作成 by 小川
'************************************************************************
Dim xintYearRangeFrom	   '対象期間ｾﾚｸﾄ値(FROM)
Dim xintYearRangeTo		   '対象期間ｾﾚｸﾄ値(TO)
Dim xIdx

    '対象期間範囲設定
	xintYearRangeFrom = CInt(left(apstrTaisyoKikan,4)) - URIAGE_YEARRANGE_PREV
	xintYearRangeTo = CInt(left(apstrTaisyoKikan,4)) + 1
		
	'対象期間について、管理者ログイン時は1900～2999指定
	If Trim(CStr(Session("ComType"))) = CON_ASPIT Then
		xintYearRangeFrom	= "1900"
		xintYearRangeTo = "2999"
	End If
%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self" method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
  <table width="100%" align="left" class="tbl_radius tbl_border">
	<colgroup>
	  <col width="100px" />
	  <col />
	</colgroup>
	<!-- 年月 -->
	<tr>
		<td rowspan="2" class="cell_header">対象期間</td>
		<td nowrap height="20px" class="cell_field">
		    <input type="radio" name="rdoKikan_Type" id="idRdoKikan_Type_0" value="0" onclick="asjOnChangeKikanType(0)"
		        <% If apstrKikanType = "0" Then %> checked <% End If %>>
			<label for="idRdoKikan_Type_0">単日指定</label>
			
			<input type="radio" name="rdoKikan_Type" id="idRdoKikan_Type_1" value="1" onclick="asjOnChangeKikanType(1)"
			    <% If apstrKikanType = "1" Then %> checked <% End If %>>
			<label for="idRdoKikan_Type_1">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td nowrap height="20px" class="cell_field">
		    <div id="divDispKikanTan" style="display:none;">
				<!--年-->
				<% '管理者の場合はテキストボックス %>
				<% if Trim(CStr(Session("ComType"))) = CON_ASPIT then %>
					<input type="text" class="txtNum4" id="idYear" name="Taisho_Year" 
						   value='<%=datepart("yyyy",apstrTaisyoKikan)%>' maxlength="4" onchange="cfGetYoubi();">
				<% else %>
					<select id="idYear" size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 60px" onchange="cfGetYoubi();">
					<%
					for xIdx = xintYearRangeFrom to  xintYearRangeTo
						if xIdx = cint(left(apstrTaisyoKikan,4)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<% else %>
							<option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next
					%>
					</select>
				<% end if %>年
				<!--月-->
				<select id="idMonth" size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 50px" onchange="cfGetYoubi();">
				<%
				for xIdx = 1 to  12
					if xIdx = cint(mid(apstrTaisyoKikan,6,2)) then %>
						<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<% else %>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
					end if
				next 
				%>
				</select>月
				<!--日-->
				<select id="idDay" size="1" name="Taisho_Day" style="HEIGHT: 20px; WIDTH: 50px" onchange="cfGetYoubi();">
				<%
				for xIdx = 1 to  31
					if xIdx = cint(mid(apstrTaisyoKikan,9,2)) then %>
						<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<% else %>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
					end if
				next
				%>
				</select>日
				<font id="idYoubi"></font>&nbsp;
				<%'カレンダー%>
			    <img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					 onclick="csSetCalender('idYear', 'idMonth', 'idDay', '対象期間', '', cfGetYoubi, <%=xintYearRangeFrom %>, <%= xintYearRangeTo %>, 10, 100);">
   				<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

			</div>
			<div id="divDispKikanHani" style="display:none;">
			    <!--年-->
				<% '管理者の場合はテキストボックス %>
				<% if Trim(CStr(Session("ComType"))) = CON_ASPIT then %>
					<input type="text" class="txtNum4" id="idFromYear" name="Taisho_YearFrom" 
					    value='<%=datepart("yyyy",apstrTaisyoKikan)%>' maxlength="4" onchange="cfGetYoubi_From();">
				<% else %>
					<select id="idFromYear" size="1" name="Taisho_YearFrom" style="HEIGHT: 20px; WIDTH: 60px" onchange="cfGetYoubi_From();">
					<%
					for xIdx = xintYearRangeFrom to  xintYearRangeTo
						if xIdx = cint(left(apstrTaisyoKikan,4)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<% else %>
							<option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next
					%>
					</select>
				<% end if %>年
				<!--月-->
				<select id="idFromMonth" size="1" name="Taisho_MonthFrom" style="HEIGHT: 20px; WIDTH: 50px" onchange="cfGetYoubi_From();">
				<% 
				for xIdx = 1 to  12
					if xIdx = cint(mid(apstrTaisyoKikan,6,2)) then %>
						<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<% else %>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
					end if
				next 
				%>
				</select>月
				<!--日-->
				<select id="idFromDay" size="1" name="Taisho_DayFrom" style="HEIGHT: 20px; WIDTH: 50px" onchange="cfGetYoubi_From();">
				<%
				for xIdx = 1 to  31
					if xIdx = cint(mid(apstrTaisyoKikan,9,2)) then %>
						<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<% else %>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
					end if
				next
				%>
				</select>日
				<font id="idFromYoubi"></font>&nbsp;
				<%'カレンダー%>
				<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					 onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象期間From', '', cfGetYoubi_From, <%=xintYearRangeFrom %>, <%= xintYearRangeTo %>, 10, 100);">
   				<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
				～ 			    
				<!--年-->
				<% '管理者の場合はテキストボックス %>
				<% if Trim(CStr(Session("ComType"))) = CON_ASPIT then %>
					<input type="text" class="txtNum4" id="idToYear" name="Taisho_YearTo" 
						   value='<%=datepart("yyyy",apstrTaisyoKikan)%>' maxlength="4" onchange="cfGetYoubi_To();">
				<% else %>
					<select id="idToYear" size="1" name="Taisho_YearTo" style="HEIGHT: 20px; WIDTH: 60px" onchange="cfGetYoubi_To();">
					<%
					for xIdx = xintYearRangeFrom to  xintYearRangeTo
						if xIdx = cint(left(apstrTaisyoKikan,4)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<% else %>
							<option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next
					%>
					</select>
				<% end if %>年
				<!--月-->
				<select id="idToMonth" size="1" name="Taisho_MonthTo" style="HEIGHT: 20px; WIDTH: 50px" onchange="cfGetYoubi_To();">
				<%
				for xIdx = 1 to  12
					if xIdx = cint(mid(apstrTaisyoKikan,6,2)) then %>
						<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<% else %>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
					end if
				next 
				%>
				</select>月
				<!--日-->
				<select id="idToDay" size="1" name="Taisho_DayTo" style="HEIGHT: 20px; WIDTH: 50px" onchange="cfGetYoubi_To();">
				<%
				for xIdx = 1 to  31
					if xIdx = cint(mid(apstrTaisyoKikan,9,2)) then %>
						<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<% else %>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
					end if
				next
				%>
				</select>日
				<font id="idToYoubi"></font>&nbsp;
				<%'カレンダー%>
				<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					 onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '対象期間To', '', cfGetYoubi_To, <%=xintYearRangeFrom %>, <%= xintYearRangeTo %>, 10, 100);">
   				<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			</div>
		</td>
	</tr>
	<tr>
	    <td class="cell_header">出力区分</td>
		<td nowrap height="20px" class="cell_field">
		    <input type="radio" name="rdoOutput_Type" id="idRdoOutput_Type_0" value="0" onclick='asKbnChange(0)'
		        <% If apstrOutputType = "0" Then %> checked <% End If %>>
			<label for="idRdoOutput_Type_0">地区別</label>
			<input type="radio" name="rdoOutput_Type" id="idRdoOutput_Type_1" value="1" onclick='asKbnChange(1)'
			    <% If apstrOutputType = "1" Then %> checked <% End If %>>
			<label for="idRdoOutput_Type_1">業態別</label>
			<input type="radio" name="rdoOutput_Type" id="idRdoOutput_Type_2" value="2" onclick='asKbnChange(2)'
			    <% If apstrOutputType = "2" Then %> checked <% End If %>>
			<label for="idRdoOutput_Type_2">店舗別</label>
		</td>
	</tr>
	<% if apintFcKbn = 1 then 'FCｼﾞｰﾛｸﾞｲﾝ時のみ店舗のﾏﾙﾁｾﾚｸﾄ表示 %>
	<tr>
		<!-- 企業名 -->
		<td class="cell_header">企業名(R)</td>
		<td nowrap height="20px" class="cell_field">
		    <input type="hidden" id="idSel_KigyoList"name="Sel_KigyoList" value="0">
		    <select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
		    <input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
		</td>
	<% else 
		   '企業ログイン時はログイン企業CD %>
		   <input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
	<%   end if
	%>
	</tr>

	<!-- 出力区分により切替 -->
    <tr>
      <td class="cell_nomargin cell_nopadding cell_field" colspan="2">
	    <!-- 選択 = "地区別" -->
		<div id="areaTiku" style="display:none;">
		  <table width="100%" height="70px">
		    <colgroup>
			    <col width="99px" />
			    <col />
			</colgroup>
			<tr>
			  <td class='cell_header'>地区名</td>
			  <td nowrap class='cell_field'>
			    <input type="hidden" id="idSel_ChikuList"name="Sel_ChikuList" value="0">
			    <select name='selChikuList' id="idChikuSelector" class='sel_100per' multiple size='4'></select>

			  </td>
			</tr>
		   </table>
		 </div>

		 <!-- 選択 = "業態別" -->
		 <div id="areaGyotai" style="display:none">
		   <table width="100%" height="70px">
		     <colgroup>
			     <col width="99px" />
				 <col />
		     </colgroup>
		     <tr>
			   <td class='cell_header'>業態名</td>
			   <td class='cell_field'>
				 <input type="hidden" id="idSel_GyotaiList" name="Sel_GyotaiList" value="0">
				 <select name='selGyotaiList' id='idGyotaiSelector' class='sel_100per' multiple size='4'></select>

			   </td>
			 </tr>
		   </table>
		 </div>

		 <!-- 選択 = "店舗別" -->
	     <div id="areaTenpo" style="display:none">
	       <table width="100%" height="70px">
			 <colgroup>
			     <col width="99px" />
				 <col />
			  </colgroup>
			  <tr>
			    <td class="cell_header_search cell_select_header TenpoSearchAreaOpener">店舗名
			      <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
				       class="img_button" width="20px" height="20px">
			    </td>
			    <td class="cell_field">
			      <input type="hidden" id="idSel_TenpoList" name="Sel_TenpoList" value="0">
			      <select name="selTenpoList" id="idTenpoSelector" class="sel_100per" multiple size='4'></select>
			      <input type="hidden" name="selKigyo" value="<%=aplngKigyoCd%>">
			    </td>
		      </tr>
	       </table>
	     </div>
	</td></tr>

    </table>
</td></tr>

  <tr><td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asjFrmKensakuReset();" />
			</td>
		</tr>
	</table>
  </td></tr>
</table>
	
<!-- マルチセレクト値保存用hidden -->    
    <input type="hidden" name="hidSelChiku"  value="0">
    <input type="hidden" name="hidSelGyotai" value="0">
    <input type="hidden" name="hidSelTenpo"  value="0">

<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"          value="<%=apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd"  value="<%=aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"   value="<%=apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"    value="<%=P_CON_TENPOALL%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"      value="<%=apstrSysDate%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd"  value="<%=aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">
<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml() %>
    
 </form>
<%
End Sub
%>