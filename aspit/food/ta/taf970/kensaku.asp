<!-- kensaku.asp -->
<%
'************************************************************************
'*  ﾌｧｲﾙ名　　　: kesaku.asp
'*  機能概要　　: 検索画面を表示
'*  備考　　　　:
'*  更新履歴　  : Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

'■変数宣言
Dim apstrDefMonth			'初期値(システム日付)-xTemp日(月)
Dim apstrDefDay				'初期値(システム日付)-xTemp日(日)

' --- 検索条件 ---
Dim apintEstimateRange      '検索条件(0:月度 / 1:期間)
Dim apstrTaisyoY	        '対象期間(月度時・年)
Dim apstrTaisyoM   			'対象期間(月度時・月度)
Dim apstrTaiFromY			'対象期間(FROM)年(期間)
Dim apstrTaiFromM			'対象期間(FROM)月(期間)
Dim apstrTaiFromD			'対象期間(FROM)日(期間)
Dim apstrTaiToY				'対象期間(TO)年(期間)
Dim apstrTaiToM				'対象期間(TO)月(期間)
Dim apstrTaiToD				'対象期間(TO)日(期間)
Dim apstrGatsudoY			'予測期間(月度時・年)
Dim apstrGatsudoM			'予測期間(月度時・月)
Dim apstrPastRange			'予測期間(過去xか月)
Dim apstrYosFromY			'予測期間(FROM)年(期間)
Dim apstrYosFromM			'予測期間(FROM)月(期間)
Dim apstrYosFromD			'予測期間(FROM)日(期間)
Dim apstrYosToY				'予測期間(TO)年(期間)
Dim apstrYosToM				'予測期間(TO)月(期間)
Dim apstrYosToD				'予測期間(TO)日(期間)
Dim aplngIncludeHolidaySale '(1:祝日の売上を予測期間に含める / 0:含めない)
Dim apstrKigyoInit          '企業選択初期値
Dim apstrTenpoInit			'店舗選択初期値

'-- リセット処理用検索条件(初期値) --
Dim apstrResetTaisyoY		'対象期間(月度時・年)
Dim apstrResetTaisyoM		'対象期間(月度時・月)
Dim apstrResetGatsudoY		'予測期間(月度時・年)
Dim apstrResetGatsudoM		'予測期間(月度時・月)
Dim apstrResetTenpoInit		'店舗CD(初期表示)
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql		'SQL文字列
Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xGetudo     '月度
Dim xTemp
Dim xCol
Dim xTo
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql =     "Select 決算日,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngKigyoCd & "" 
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "asGetData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		apintErrorCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		apintErrorCd = 1
		Exit Function
	Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	apstrKessanD = right("00" & clng(xData(0,0)),2)  '決算日
	apintGetudoFlg = cint(xData(1,0))		         '月度ﾌﾗｸﾞ
	

	'月度を検索
	Call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,xGetudo)

	'初期表示日付を算出
	If apintKbn = "1" Then
		'本部の場合=売上初期日付
		xCol = 2
	Else
		'店舗の場合=店舗売上初期日付
		xCol = 3
	End If
	
	If xData(xCol,0)="" Or isNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	apstrDefDay = Format(DateAdd("d",-1*CInt(xTemp),apstrSysDate),"yyyy/mm/dd")
	
	'初期表示月度を検索
	Call csGetGetudo(apstrDefDay,apstrKessanD,apintGetudoFlg,apstrDefMonth)

	afGetHiduke = True

End Function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************

	'処理フェーズが検索、または更新の場合、検索条件はRequestパラメータより取得
	If apstrPhase = P_CON_SEARCH or apstrPhase = P_CON_UPDATE Then
		apintEstimateRange = Request("rdoEstimateRange")
		apstrTaisyoY = Request("selTaisyo_Year")
		apstrTaisyoM = Request("selTaisyo_Month")
		apstrTaiFromY = Request("selFromYearT")
		apstrTaiFromM = Request("selFromMonthT")
		apstrTaiFromD = Request("selFromDayT")
		apstrTaiToY = Request("selToYearT")
		apstrTaiToM = Request("selToMonthT")
		apstrTaiToD = Request("selToDayT")
		apstrGatsudoY = Request("selGatsudoY")
		apstrGatsudoM = Request("selGatsudoM")
		apstrPastRange = Request("selPastRange")
		apstrYosFromY = Request("selFromYearY")
		apstrYosFromM = Request("selFromMonthY")
		apstrYosFromD = Request("selFromDayY")
		apstrYosToY = Request("selToYearY")
		apstrYosToM = Request("selToMonthY")
		apstrYosToD = Request("selToDayY")
        aplngIncludeHolidaySale = cfTryCLng(Request("rdoIncludeHolidaySale"), 1)
		
		If apintFcKbn = 1 Then
			apstrKigyoInit = Request("selKigyoList")
		End If
		
		If apintKbn = 1 Then
			apstrTenpoInit = Request("selTenpoList")
		End If
	End If	
	
	'予測期間(対象期間の前月度)
	Dim xEstimateY	'予測期間(月度時・年)
	Dim xEstimateM	'予測期間(月度時・月)
	Dim xTempArr
	
	xTempArr = split(apstrDefMonth, "/")
	xEstimateY = xTempArr(0)
	xEstimateM = xTempArr(1)

	If CInt(xEstimateM) = 1 Then
		xEstimateY = CStr(CInt(xEstimateY) - 1)
		xEstimateM = "12"
	Else
		xEstimateY = xEstimateY
		xEstimateM = CStr(CInt(xEstimateM) - 1)
		xEstimateM = right("00" & xEstimateM, 2) '2桁0埋め
	End If
	
	'設定値が空の場合、初期値を設定
	If apintEstimateRange = ""      Then apintEstimateRange = 0	        End If '検索条件(0:月度 / 1:期間)
	If apstrTaisyoY = ""	        Then apstrTaisyoY = xTempArr(0)     End If '対象期間(年)
	If apstrTaisyoM = ""	        Then apstrTaisyoM = xTempArr(1)     End If '対象期間(月)
	If apstrGatsudoY = ""	        Then apstrGatsudoY = xEstimateY     End If '予測期間(月度時・年)
	If apstrGatsudoM = ""	        Then apstrGatsudoM = xEstimateM	    End If '予測期間(月度時・月)
	If apstrPastRange = ""	        Then apstrPastRange = "3"		    End If '予測期間(過去xか月)
    If aplngIncludeHolidaySale = "" Then aplngIncludeHolidaySale = 1    End if '(1:祝日の売上を予測期間に含める / 0:含めない)
	
	'初期値設定(リセット用項目)
	apstrResetTaisyoY = xTempArr(0)
	apstrResetTaisyoM = xTempArr(1)
	apstrResetGatsudoY = xEstimateY
	apstrResetGatsudoM = xEstimateM
End Sub
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xIdx
Dim xSelected			'ｾﾚｸﾄﾎﾞｯｸｽ表示時文言
Dim xKigyoTitle		    '企業ｾﾚｸﾄﾀｲﾄﾙ
Dim xYearRangeFromT	'対象期間ｾﾚｸﾄ値(FROM)
Dim xYearRangeToT	'対象期間ｾﾚｸﾄ値(TO)
Dim xYearRangeFromY	'予測期間ｾﾚｸﾄ値(FROM)
Dim xYearRangeToY	'予測期間ｾﾚｸﾄ値(TO)

Dim xDivGatsudoDispT	'対象期間(月度)表示スタイル
Dim xDivKikanDispT		'対象期間(期間)表示スタイル
Dim xDivGatsudoDispY	'予測期間(月度)表示スタイル
Dim xDivKikanDispY		'予測期間(期間)表示スタイル
		
		
	xKigyoTitle = "企業名"
	If apintFcKbn = 1 Then
		'ｼﾞｰﾛｸﾞｲﾝ時、「企業名(R)」を表示
		xKigyoTitle = xKigyoTitle & "(R)"
	End If
	
	'対象期間範囲設定
	xYearRangeFromT = CInt(left(apstrSysDate,4))
	xYearRangeToT = CInt(left(apstrSysDate,4)) + URIAGE_YEARRANGE_INPUT
	
	'対象期間について、管理者ログイン時は1900～2999指定
	If Trim(CStr(Session("ComType"))) = CON_ASPIT Then
		xYearRangeFromT	= "1900"
		xYearRangeToT = "2999"
	End If
	
	'予測期間範囲設定
	xYearRangeFromY = CInt(left(apstrSysDate,4)) - URIAGE_YEARRANGE_INPUT
	xYearRangeToY = CInt(left(apstrSysDate,4)) + URIAGE_YEARRANGE_INPUT
	
	'検索条件を設定
	Call asSetSearchItem()
	
	'対象期間、予測期間の表示スタイル設定
	xDivGatsudoDispT = ""
	xDivKikanDispT = "display:none"
	xDivGatsudoDispY = ""
	xDivKikanDispY = "display:none"
	
	If apintEstimateRange = 1 Then
		'検索条件 = 期間
		xDivGatsudoDispT = "display:none"
		xDivKikanDispT = ""
		xDivGatsudoDispY = "display:none"
		xDivKikanDispY = ""
	End If
%>
<!--HTML本文開始-->
    <form name="frmKensaku" id="idFrmKensaku" action="../<%=LCase(apstrPGID)%>/default.asp" target="_self"
		  method="POST" onsubmit="return false">
  <!--検索条件ヘッダ-->
  <table width="100%">
  <tr><td>
      <table align="left" class="tbl_radius tbl_border" style="width:100%;">
        <colgroup>
	      <col width="130px"  />
	      <col />
	    </colgroup>
	    
	  <!-- 検索条件 -->
	  <tr>
	    <td class="common_search_cell_header">検索条件</td>
		<td class="cell_field">
		  <input type="radio" value="0" name="rdoEstimateRange" 
			     id="rdoEstimateRange_0" <% If apintEstimateRange = 0 Then %> checked <% end if %>
			     onclick="asjSetItemForEstimateRange(0);">
		  <label for="rdoEstimateRange_0">月度</label>
		  <input type="radio" value="1" name="rdoEstimateRange" 
		       id="rdoEstimateRange_1" <% If apintEstimateRange = 1 Then %> checked <% end if %>
		       onclick="asjSetItemForEstimateRange(1);">
		  <label for="rdoEstimateRange_1">期間</label>
		</td>
	  </tr>
	
	<!-- 対象期間 -->
	  <tr>
	    <td class="common_search_cell_header">対象期間</td>
		<td class="cell_field">
			<div id="divGatsudoTai" style="<%=xDivGatsudoDispT%>">
				<% '管理者ログインの場合はテキスト表示 %>
				<% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
					<input type="text" name="selTaisyo_Year" id="idTaisyo_Year" class="txtNum4"
				           maxlength="4" value="<%=apstrTaisyoY%>">
				<% Else%>
					<select size="1" name="selTaisyo_Year" id="idTaisyo_Year" style="HEIGHT: 20px;">
						<% For xIdx = xYearRangeFromT To xYearRangeToT 
						       xSelected = ""
						       If CStr(xIdx) = apstrTaisyoY Then xSelected = "selected" %>
						   <option value="<%=xIdx%>" <%=xSelected%>><%=xIdx%></option>
						<% Next %>	
					</select>
				<%End If%>
				<label>年</label>
				<select size="1" name="selTaisyo_Month" id="idTaisyo_Month" style="HEIGHT: 20px;">
					<% For xIdx = 1 To 12 
					       xSelected = "" 
					       If right("00" & xIdx,2) = apstrTaisyoM Then xSelected = "selected" %>
					   <option value="<% = right("00" & xIdx,2) %>" <%=xSelected%>><%=xIdx%></option>
					<% Next %>
				</select>
				<label>月度</label>
			</div>
			<div>
			<!-- 検索条件="期間"時  -->
			<div id="divKikanTai" style="<%=xDivKikanDispT%>">
				<%'▽▽▽ From年 ▽▽▽ %>
				<% '管理者ログインの場合はテキスト表示 %>
				<% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
					<input type="text" name="selFromYearT" id="idFromYearT" class="txtNum4" maxlength="4" 
						   value="<%=apstrTaiFromY%>" onchange="asjSetYoubiForTaiFrom();">
				<% Else %>
					<select size="1" name="selFromYearT" id="idFromYearT" style="HEIGHT: 20px;" onchange="asjSetYoubiForTaiFrom();">
						<option value=""></option>
						<%  For xIdx = xYearRangeFromT To xYearRangeToT
								xSelected = "" 
								If CStr(xIdx) = apstrTaiFromY Then xSelected = "selected" %>
							<option value="<% = xIdx %>" <%=xSelected%>><%=xIdx%></option>
						<%	Next %>	
					</select>
				<% End If %>
				<label>年</label>
				<%'▽▽▽ From月 ▽▽▽%>
				<select id="idFromMonthT" name="selFromMonthT" onchange="asjSetYoubiForTaiFrom();">
					<option value=""></option>
					<% For xIdx = 1 To 12
						   xSelected = "" 
						   If Right("0" & xIdx, 2) = apstrTaiFromM Then xSelected = "selected" %>
					   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
					<% Next%>
				</select>
				<label>月</label>
				<%'▽▽▽ From日 ▽▽▽%>
					<select id="idFromDayT" name="selFromDayT" onchange="asjSetYoubiForTaiFrom();">
						<option value=""></option>
						<% For xIdx = 1 To 31
						       xSelected = "" 
							   If Right("0" & xIdx, 2) = apstrTaiFromD Then xSelected = "selected" %>
						   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
						<% Next%>
					</select>日
					<font id="idFromYoubiT"></font>&nbsp;
					<%'カレンダー%>
					<img id="idCalenderFromT" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						 onclick="csSetCalender('idFromYearT', 'idFromMonthT', 'idFromDayT', '対象期間From', '', asjSetYoubiForTaiFrom, <%=xYearRangeFromT %>, <%= xYearRangeToT %>, 10, 100);">
					<img id="idCalenderFromT2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
				～
				<%'▽▽▽ To年 ▽▽▽%>
				<% '管理者ログインの場合はテキスト表示 %>
				<% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
					<input type="text" name="selToYearT" id="idToYearT" class="txtNum4" maxlength="4" 
						   value="<%=apstrTaiToY%>" onchange="asjSetYoubiForTaiTo();">
				<% Else %>
					<select size="1" name="selToYearT" id="idToYearT" style="HEIGHT: 20px;" onchange="asjSetYoubiForTaiTo();">
						<option value=""></option>
						<%  For xIdx = xYearRangeFromT To xYearRangeToT
								xSelected = "" 
								If CStr(xIdx) = apstrTaiToY Then xSelected = "selected" %>
							<option value="<% = xIdx %>" <%=xSelected%>><%=xIdx%></option>
						<%	Next %>	
					</select>
				<% End If %>
				<label>年</label>
				<%'▽▽▽ To月 ▽▽▽%>
				<select id="idToMonthT" name="selToMonthT" onchange="asjSetYoubiForTaiTo();">
					<option value=""></option>
					<% For xIdx = 1 To 12
						   xSelected = "" 
						   If Right("0" & xIdx, 2) = apstrTaiToM Then xSelected = "selected" %>
					   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
					<% Next%>
				</select>
				<label>月</label>
				<%'▽▽▽ To日 ▽▽▽%>
					<select id="idToDayT" name="selToDayT" onchange="asjSetYoubiForTaiTo();">
						<option value=""></option>
						<% For xIdx = 1 To 31
						       xSelected = "" 
							   If Right("0" & xIdx, 2) = apstrTaiToD Then xSelected = "selected" %>
						   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
						<% Next%>
					</select>日
					<font id="idToYoubiT"></font>&nbsp;
				<%'カレンダー%>
				<img id="idCalenderToT" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					 onclick="csSetCalender('idToYearT', 'idToMonthT', 'idToDayT', '対象期間To', '', asjSetYoubiForTaiTo, <%=xYearRangeFromT %>, <%= xYearRangeToT %>, 10, 100);">
				<img id="idCalenderToT2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</div>
		</td>
	  </tr>
	  
	<!-- 予測期間 -->
	  <tr>
	    <td class="common_search_cell_header" rowspan="2">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'TAF970_YosokuKikan')">予測期間</span>
	    </td>

		<td class="cell_field">
			<div id="divGatsudoYos" style="<%=xDivGatsudoDispY%>">
				<select size="1" name="selGatsudoY" id="selGatsudoY" style="HEIGHT: 20px;">
					<%  For xIdx = xYearRangeFromY To xYearRangeToY
							xSelected = "" 
							If CStr(xIdx) = apstrGatsudoY Then xSelected = "selected" %>
						<option value="<%=xIdx%>" <%=xSelected%>><%=xIdx%></option>
					<%	Next %>	
				</select>
				<label>年</label>
				<select size="1" name="selGatsudoM" id="selGatsudoM" style="HEIGHT: 20px;">
					<%	For xIdx = 1 To 12
						    xSelected = "" 
							If right("00" & xIdx,2) = apstrGatsudoM Then xSelected = "selected" %>
						<option value="<% = right("00" & xIdx,2) %>" <%=xSelected%>><%=xIdx%></option>
					<%	Next %>
				</select>
				<label>月度を含む過去</label>
				<select size="1" name="selPastRange" id="selPastRange" class="selNum1">
	                <%	For xIdx = 1 To 6 %>
		                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(apstrPastRange, xIdx)) %>>
                            <% cwStr(xIdx) %>
		                </option>
	                <%	Next %>
                </select>
				<label>ヶ月</label>
			</div>
			
			<!-- 予測期間="期間"時  -->
			<div id="divKikanYos" style="<%=xDivKikanDispY%>">
				<%'▽▽▽ From年 ▽▽▽ %>
				<select size="1" name="selFromYearY" id="idFromYearY" style="HEIGHT: 20px;" onchange="asjSetYoubiForYosFrom();">
					<option value=""></option>
					<%  For xIdx = xYearRangeFromY To xYearRangeToY
							xSelected = "" 
							If CStr(xIdx) = apstrYosFromY Then xSelected = "selected" %>
						<option value="<% = xIdx %>" <%=xSelected%>><%=xIdx%></option>
					<%	Next %>	
				</select>
				<label>年</label>
				<%'▽▽▽ From月 ▽▽▽%>
				<select id="idFromMonthY" name="selFromMonthY" onchange="asjSetYoubiForYosFrom();">
					<option value=""></option>
					<% For xIdx = 1 To 12
						   xSelected = "" 
						   If Right("0" & xIdx, 2) = apstrYosFromM Then xSelected = "selected" %>
					   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
					<% Next%>
				</select>
				<label>月</label>
				<%'▽▽▽ From日 ▽▽▽%>
					<select id="idFromDayY" name="selFromDayY" onchange="asjSetYoubiForYosFrom();">
						<option value=""></option>
						<% For xIdx = 1 To 31
						       xSelected = "" 
							   If Right("0" & xIdx, 2) = apstrYosFromD Then xSelected = "selected" %>
						   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
						<% Next%>
					</select>日
					<font id="idFromYoubiY"></font>&nbsp;
					<%'カレンダー%>
					<img id="idCalenderFromY" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						 onclick="csSetCalender('idFromYearY', 'idFromMonthY', 'idFromDayY', '予測期間From', '', asjSetYoubiForYosFrom, <%=xYearRangeFromY %>, <%= xYearRangeToY %>, 10, 100);">
					<img id="idCalenderFromY2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
				～
				<%'▽▽▽ To年 ▽▽▽%>
				<% '管理者ログインの場合はテキスト表示 %>
				<select size="1" name="selToYearY" id="idToYearY" style="HEIGHT: 20px;" onchange="asjSetYoubiForYosTo();">
					<option value=""></option>
					<%  For xIdx = xYearRangeFromY To xYearRangeToY
							xSelected = "" 
							If CStr(xIdx) = apstrYosToY Then xSelected = "selected" %>
						<option value="<% = xIdx %>" <%=xSelected%>><%=xIdx%></option>
					<%	Next %>	
				</select>
				<label>年</label>
				<%'▽▽▽ To月 ▽▽▽%>
				<select id="idToMonthY" name="selToMonthY" onchange="asjSetYoubiForYosTo();">
					<option value=""></option>
					<% For xIdx = 1 To 12
						   xSelected = "" 
						   If Right("0" & xIdx, 2) = apstrYosToM Then xSelected = "selected" %>
					   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
					<% Next%>
				</select>
				<label>月</label>
				<%'▽▽▽ To日 ▽▽▽%>
					<select id="idToDayY" name="selToDayY" onchange="asjSetYoubiForYosTo();">
						<option value=""></option>
						<% For xIdx = 1 To 31
						       xSelected = "" 
							   If Right("0" & xIdx, 2) = apstrYosToD Then xSelected = "selected" %>
						   <option value="<%=Right("0" & xIdx, 2)%>" <%=xSelected%>><%=xIdx%></option>
						<% Next%>
					</select>日
					<font id="idToYoubiY"></font>&nbsp;
				<%'カレンダー%>
				<img id="idCalenderToY" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					 onclick="csSetCalender('idToYearY', 'idToMonthY', 'idToDayY', '予測期間To', '', asjSetYoubiForYosTo, <%=xYearRangeFromY %>, <%= xYearRangeToY %>, 10, 100);">
				<img id="idCalenderToY2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			</div>
		</td>
	  </tr>

    <!-- 祝日の売上を予測期間に含める／含めない -->
      <tr>
          <td class="cell_field">
          <input type="radio" value="1" name="rdoIncludeHolidaySale" 
			     id="rdoIncludeHolidaySale_1" <% cwStr(cfCompareToChecked(aplngIncludeHolidaySale, 1)) %>>
		  <label for="rdoIncludeHolidaySale_1">祝日の売上を予測期間に含める</label>
		  <input type="radio" value="0" name="rdoIncludeHolidaySale" 
		         id="rdoIncludeHolidaySale_0" <% cwStr(cfCompareToChecked(aplngIncludeHolidaySale, 0)) %>>
		  <label for="rdoIncludeHolidaySale_0">祝日の売上を予測期間に含めない</label>
          </td>
      </tr>
<% If apintFcKbn = 1 Then %>
    <!-- 企業名(ｼﾞ-ﾛｸﾞｲﾝ時のみ) -->
      <tr>
		<td class="common_search_cell_header"><%=xKigyoTitle%></td>
		<td class="cell_field">
		  <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrKigyoInit%>">
	      <select id="idKigyoSelector" name='selKigyoList' class='sel_100per' style="display:none;"></select>
	      <input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
		</td>
      </tr>
<% ElseIf apintFcKbn = 0 Then %>
	<!-- 本部ログイン時：ログイン企業CD -->
	<input type="hidden" name="selKigyoList" value="<%=aplngKigyoCd%>">
<% ElseIf apintFcKbn = 3 Then %>
	<!-- 店舗ログイン時：0 -->
	<input type="hidden" name="selKigyoList" value="0">
<% End If %>

	<!-- 店舗名 -->
	<%'本部ログイン時のみ表示 %>
	<% If apintKbn = 1 Then %>
	  <tr>
	    <td class="cell_header_search TenpoSearchAreaOpener">店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle; width:40px; height:20px;">
        </td>
		<td class="cell_field">
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
	        <select id="idTenpoSelector" name='selTenpoList' class='sel_100per' style="display:none;"></select>
		</td>
	  </tr>
	<% Else %>
	  <input type="hidden" name="selTenpoList" 
		     value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">  
	<% End If %>
	
	</tr>
	</table>
  </td></tr>
  <tr><td>

<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="asjSetInitSearchItem();" />
		</td></tr>
	</table>
  </td></tr>
  </table>
<%  '隠し項目作成
	Call asMakeCommonHiddenHTML() %>
</form>
<%
End Sub
%>

<%
Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: 隠し項目HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
%>
	<input type="hidden" name="hidPhase">
<!-- リセット用検索項目 -->
	<input type="hidden" name="hidResetTaisyoYear"    value="<%=apstrResetTaisyoY%>">
	<input type="hidden" name="hidResetTaisyoMonth"   value="<%=apstrResetTaisyoM%>">
	<input type="hidden" name="hidResetGatsudoY"      value="<%=apstrResetGatsudoY%>">
	<input type="hidden" name="hidResetGatsudoM"      value="<%=apstrResetGatsudoM%>">
<% '店舗CDの設定(店舗ﾛｸﾞｲﾝ時以外は"0")
   If apintKbn = 1 Then %>
		<input type="hidden" name="hidSelTenpo" value="0">
<% Else %>
		<input type="hidden" name="hidSelTenpo" 
		       value="<%=cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
<% End If%>
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
	
	<input type="hidden" name="hidInputChkFlg"   value="0">
	
<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
End Sub
%>