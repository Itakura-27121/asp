<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : シフト予定実績表の検索画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
'■変数宣言
' --- 検索条件 ---
Dim apstrTenpoInit			'店舗選択初期値


Function afGetHiduke()
'************************************************************************
'*  関数名      : Function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 成功時 true / 失敗時 false
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xSql		'SQL文字列
Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xDefMonth   '初期表示月
Dim xDefDay	    '初期表示日付
Dim xGatudo     '月度
Dim xKessanD	'決算日
Dim xGatsudoFlg '月度ﾌﾗｸﾞ
Dim xSysDate	'ｼｽﾃﾑ日付
Dim xTo
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql =  " SELECT "
	xSql = xSql & " 決算日 "
	xSql = xSql & ",月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業 "
	xSql = xSql & " WHERE M_企業.企業CD=" & aplngKigyoCd & "" 
	Call csOutputSqlLogDebug("afGetHiduke(kensaku.asp)", xSql, apblnConst_DebugMode)
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & _
											"【SQL】" & xSql, "Error",apstrPGID)
			apintErrorCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrorCd = SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	xKessanD = right("00" & clng(xData(0,0)),2)  '決算日
	xGatsudoFlg = CLng(xData(1,0))		         '月度ﾌﾗｸﾞ
	
	'初期表示月度を検索
	Call csGetGetudo(xSysDate,xKessanD,xGatsudoFlg,xDefMonth)

	'閉店の基点日を取得
    Call csGetGetudoDate(xDefMonth,xKessanD,xGatsudoFlg,apstrKiten,xTo)
	
	afGetHiduke = True

End Function


Function afGetGatsudoDay(ByVal vKigyoCd, ByVal vNengappi, ByVal vShowShainKbn, _
			ByRef rShimeDay, ByRef rGatsudoFlg, ByRef rGetsudoYM, ByRef rBeginDay, ByRef rEndDay)
'************************************************************************
'*  関数名      : Function afGetGatsudoDay
'*  機能概要    : 締日・月度フラグ・月度・月度開始日・月度終了日の取得処理
'*  引数        : ByVal vKigyoCd     :企業CD(IN)
'*              : ByVal vNengappi    :年月日(IN)
'*              : ByVal vShowShainKbn:表示従業員(0:社員,1:PA,9:全て)(IN)
'*              : ByRef rShimeDay    :締日(OUT)
'*              : ByRef rGatsudoFlg  :月度フラグ(OUT)
'*              : ByRef rGetsudoYM   :月度(OUT)
'*              : ByRef rBeginDay    :月度開始日(OUT)
'*              : ByRef rEndDay      :月度終了日(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ
	
	afGetGatsudoDay = False
	
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(vKigyoCd, 0, xKintaiKihonCnt, xKintaiKihonTbl)) Then
		Exit Function
	End If
	
	If vShowShainKbn = 1 Then
		rShimeDay	= Right("00" & xKintaiKihonTbl(2,0),2)	'締日PA
		rGatsudoFlg	= CLng(xKintaiKihonTbl(3,0))			'月度ﾌﾗｸﾞPA
	Else
		rShimeDay	= Right("00" & xKintaiKihonTbl(0,0),2)	'締日
		rGatsudoFlg	= CLng(xKintaiKihonTbl(1,0))			'月度ﾌﾗｸﾞ
	End If
	
	If Len(vNengappi) <> 7 Then
		'月度の取得
		Call csGetGetudo(vNengappi, rShimeDay ,rGatsudoFlg, rGetsudoYM)
	Else
		'月度の設定
		rGetsudoYM = vNengappi
	End If
	'月度開始日、終了日の取得
	Call csGetGetudoDate(rGetsudoYM, rShimeDay, rGatsudoFlg, rBeginDay, rEndDay)
	
	afGetGatsudoDay = True
	
End Function

Function afGetKintaiKihon(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*  関数名      : Function afGetKintaiKihon
'*  機能概要    : 勤怠基本マスタデータの取得処理
'*  引数        : ByVal vKigyoCd     :企業CD(IN)
'*              : ByVal vTenpoCd     :店舗CD(IN)
'*              : ByRef rListCnt     :リストデータ数(OUT)
'*              : ByRef rListTbl     :リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************
Dim xKigyoCd
	
	afGetKintaiKihon = False
	
	If vTenpoCd = "0" Then
		If apintFcKbn = 1 Then
			xStr = "SELECT"
			xStr = xStr & " [企業CD]"
			xStr = xStr & " FROM [M_企業修正]"
			xStr = xStr & " WHERE [企業CD] = " & Session("WK_ComCd")
			xStr = xStr & " AND ＦＣ店舗設定 = 1"
			Select Case cfGetSearchData(xStr, xKigyoCd, False)
			Case SQL_NG
				apintErrorCd = SQL_NG
				Call csOutputLogTxt(err.number, "afGetKintaiKihon(kensaku.asp):" & err.Description & _
											"【SQL】" & xStr, "Error",apstrPGID)
				Exit Function
			Case SQL_DATA_NONE
				xKigyoCd = 0
			Case Else
				'SQL_SUCCESS
			End Select
		End If
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 締日"
	xStr = xStr & ",月度ﾌﾗｸﾞ"
	xStr = xStr & ",締日PA"
	xStr = xStr & ",月度ﾌﾗｸﾞPA"
	xStr = xStr & ",出勤時間"
	xStr = xStr & ",WEB修正区分"
	xStr = xStr & ",人件費適用区分"
	xStr = xStr & ",退勤時間"
	xStr = xStr & ",日付切替時刻"
	xStr = xStr & ",日付切替区分"
	xStr = xStr & " FROM M_勤怠基本"
	If vTenpoCd = "0" Then
		If apintFcKbn = 1 And CLng(xKigyoCd) = 0 Then
			xStr = xStr & " WHERE EXISTS ("
			xStr = xStr & " SELECT * FROM ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcKbn, Session("WK_ComCd"), Session("LogonId"))
			xStr = xStr & ") TMP_店舗"
			xStr = xStr & " LEFT JOIN M_店舗"
			xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
			xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
			xStr = xStr & " AND 表示切替日 >= '" & LEFT(cfSetDatetime(),10) & "'"
			xStr = xStr & " WHERE M_店舗.企業CD=M_勤怠基本.企業CD"
			xStr = xStr & " AND FCｵｰﾅｰ企業CD=" & CStr(SESSION("WK_ComCD"))
			xStr = xStr & ")"
			xStr = xStr & " ORDER BY M_勤怠基本.企業CD"
		Else
			xStr = xStr & " WHERE M_勤怠基本.企業CD = " & vKigyoCd
		End If
	Else
		xStr = xStr & " WHERE EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
		xStr = xStr & "  WHERE M_勤怠基本.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
		xStr = xStr & "    AND M_店舗.企業CD = " & vKigyoCd
		xStr = xStr & "    AND M_店舗.店舗CD = " & vTenpoCd
		xStr = xStr & ")"
	End if
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apintErrorCd = SQL_NG
		Call csOutputLogTxt(err.number, "afGetKintaiKihon(kensaku.asp):" & err.Description & _
									"【SQL】" & xStr, "Error",apstrPGID)
		Exit Function
	Case SQL_DATA_NONE
        '勤怠基本マスタなし
        apintErrorCd = 5
		Call csOutputLogTxt(err.number, "afGetKintaiKihon(kensaku.asp):" & err.Description & _
									"【SQL】" & xStr, "Error",apstrPGID)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKintaiKihon = True
	
End Function


Sub asMakeSearchHTML()
'************************************************************************
'*  関数名      : Sub asMakeSearchHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.6.27  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
Dim xIdx		'インデックス
Dim xKigyoNm	'企業名
Dim xColWidth_A
Dim xColWidth_B

%>
<!--HTML本文開始-->
    <form name="frmKensaku" id="idFrmKensaku" action="../<%=LCase(apstrPGID)%>/default.asp" target="_self"
		  method="POST" onsubmit="return false">
  <!--検索条件ヘッダ-->
  <table width="100%">
  <tr><td>
      <table align="left" class="tbl_radius tbl_border" style="width:100%;">
<%        
          If cfEqDeviceType(G_CON_DEVICE_PC) Then
            xColWidth_A = "70"
            xColWidth_B = "200"
	      Else
            xColWidth_A = "70"
            xColWidth_B = "300"
	      End If
%>

		<!-- 検索条件 -->
		<tr>
			<td class="cell_header">表示条件</td>

			<td class="cell_field" colspan="3">
				<input type="radio" value="0" name="rdoHyojiJoken" id="rdoHyojiJoken_0" checked>
				<label for="rdoHyojiJoken_0">日別</label>
				<input type="radio" value="1" name="rdoHyojiJoken" id="rdoHyojiJoken_1">
				<label for="rdoHyojiJoken_1">従業員別</label>
				<label >（<input type="checkbox" value="1" name="chkChakuchi" id="chkChakuchi">労働時間着地予測を表示する）</label>
				<label ><input type="checkbox" value="1" name="chkKairiTime" id="chkKairiTime">予実の乖離時間を表示する</label>
			</td>			
		</tr>
	    <!-- 対象期間 -->
		<tr>
			<td class="cell_header" rowspan="2"><span id="idDate">対象期間</span></td>

			<td class="cell_field" colspan="3">
				<input type="radio" value="0" name="rdoSearch" id="rdoSearch_0" checked>
				<label for="rdoSearch_0" id="lblrdoSearch_0">日付指定</label>
				<input type="radio" value="1" name="rdoSearch" id="rdoSearch_1">
				<label for="rdoSearch_1">期間指定</label>
			</td>			
		</tr>
	    <!-- 年月日 -->
		<tr>
			<td class="cell_field cell_select_field" colspan="3" style="white-space:nowrap">
				<!-- ■FROM■ -->
				<span id="idTargetKikanArea_From">
					<!-- 年 -->
					<% '管理者の場合はテキストボックス%>
					<% if Trim(CStr(Session("ComType"))) = 1 then %>
						<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value='<%=aplngDefaultYear%>' maxlength="4" onchange="afGetYoubi_F();">
					<%else%>
						<select size="1" id="idFromYear" name="selFromYear" style="HEIGHT: 20px; WIDTH: 60px" onchange="afGetYoubi_F();">
						<%
						for xIdx = aplngDefaultYear - 2 to  aplngDefaultYear + 2
							if xIdx = aplngDefaultYear then%>
								<option value="<%= xIdx%>" selected><%=xIdx%></option>
							<%else%>
								<option value="<%=xIdx%>"><%=xIdx%></option><%
							end if
						next 
						%>
						</select>

					<%end if%>				
					年
				
					<!--月-->
					<select size="1" id="idFromMonth" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 45px" onchange="afGetYoubi_F();">
					<%
					for xIdx = 1 to  12
						if xIdx = aplngDefaultMonth then%>
							<option value="<%= right("00" & xIdx,2)%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
						end if
					next 
					%>
					</select>
					月
				
					<!--日-->
					<select size="1" id="idFromDay" name="selFromDay" style="HEIGHT: 20px; WIDTH: 45px" onchange="afGetYoubi_F();">
					<%
					for xIdx = 1 to 31
						if xIdx = aplngDefaultDay then%>
							<option value="<%= right("00" & xIdx,2)%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
						end if
					next 
					%>
					</select>
					日
					<!-- カレンダー -->	
					<!--曜日-->
					<span id="idFromYoubi"></span>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="afCalOnClick_From('<%=aplngDefaultYear - 2%>', '<%=aplngDefaultYear + 2%>');">
					<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			        
			        <input type="hidden" id="idKijunDate" value="">
				</span>
			
				<!-- ■TO■ -->
				<span id="idTargetKikanArea_To" style="display:none">
					～
					<!-- 年 -->
					<% '管理者の場合はテキストボックス%>
					<% if Trim(CStr(Session("ComType"))) = 1 then %>
						<input type="text" id="idToYear" name="selToYear" class="txtNum4" value='<%=aplngDefToYear%>' maxlength="4" onchange="afGetYoubi_T();">
					<%else%>
					    <select size="1" id="idToYear" name="selToYear" style="HEIGHT: 20px; WIDTH: 60px" onchange="afGetYoubi_T();">
						<%
						for xIdx = aplngDefToYear - 2 to  aplngDefToYear + 2
							if xIdx = aplngDefToYear then%>
								<option value="<%= xIdx%>" selected><%=xIdx%></option>
							<%else%>
								<option value="<%=xIdx%>"><%=xIdx%></option><%
							end if
						next 
						%>
						</select>

					<%end if%>				
					年				
				
					<!--月-->
					<select size="1" id="idToMonth" name="selToMonth" style="HEIGHT: 20px; WIDTH: 45px" onchange="afGetYoubi_T();">
					<%
		
					for xIdx = 1 to  12
						if xIdx = aplngDefToMonth then%>
							<option value="<%= right("00" & xIdx,2)%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
						end if
					next 
					%>
					</select>
					月
					<!--日-->
					<select size="1" id="idToDay" name="selToDay" style="HEIGHT: 20px; WIDTH: 45px" onchange="afGetYoubi_T();">
					<%
					for xIdx = 1 to 31
						if xIdx = aplngDefToDay then%>
							<option value="<%= right("00" & xIdx,2)%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
						end if
					next 
					%>
					</select>
					日
					<!--曜日-->
					<span id="idToYoubi"></span>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="afCalOnClick_To('<%=aplngDefToYear - 2%>', '<%=aplngDefToYear + 2%>');">
					<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
				</span>
				
				<!-- ■月度■ -->
				<span id="idTargetKikanArea_Getudo">
					<!-- 年 -->
					<% '管理者の場合はテキストボックス%>
					<% if Trim(CStr(Session("ComType"))) = 1 then %>
						<input type="text" id="idGetudoYear" name="selGetudoYear" class="txtNum4" value='<%=aplngDefGatudoYear%>' maxlength="4">
					<%else%>
						<select size="1" id="idGetudoYear" name="selGetudoYear" style="HEIGHT: 20px; WIDTH: 60px">
						<%
						for xIdx = aplngDefGatudoYear - 2 to  aplngDefGatudoYear + 2
							if xIdx = aplngDefGatudoYear then%>
								<option value="<%= xIdx%>" selected><%=xIdx%></option>
							<%else%>
								<option value="<%=xIdx%>"><%=xIdx%></option><%
							end if
						next 
						%>
						</select>

					<%end if%>				
					年
				
					<!--月-->
					<select size="1" id="idGetudoMonth" name="selGetudoMonth" style="HEIGHT: 20px; WIDTH: 50px">
					<%
					for xIdx = 1 to  12
						if xIdx = aplngDefGatudoMonth then%>
							<option value="<%= right("00" & xIdx,2)%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
						end if
					next 
					%>
					</select>
					月度
				</span>
			</td>
		</tr>

	    <!-- 企業名 -->
		<% if (apintFcKbn = 1) or (apintFcKbn = 2) then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、企業ｾﾚｸﾄ表示 %>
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
			<td class="cell_field" colspan="3">
				<select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
				<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<% = aplngDefaultKigyoCd%>">
			</td>	
		</tr>
		<% elseif (apintFcKbn = 0) then %>
			<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngKigyoCd %>">
	
		<% else %>
			<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
		<% end if %>	

	    <!-- 店舗名 -->
		<% if (apintKbn = 1) then '店舗ﾛｸﾞｲﾝ時ﾏﾙﾁｾﾚｸﾄ非表示 %>
		<tr>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" style="height:100px;">
				店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_select_field" colspan="3">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size='5'>
				</select>
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<% = aplngDefaultTenpoCd%>">
			</td>
		</tr>
		<% else %>
			<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
	
		<% end if %>

	    <!-- 部署名 -->
		<tr>
			<td class="cell_header" style="height:50px;">
                <div class="BushoNarrowArea" id ="idBushoNarrowArea">
                    <img src="<%= G_CON_IMG_BTN_NARROW%>" id="imgNarrow" class="img_button"　width="30px" height="20px" style="display: none;">
                    <img src="<%= G_CON_IMG_BTN_ALL_DISP%>" id="imgAllDisp" class="img_button"　width="30px" height="20px" style="display: none;">
                </div>
                <div>部署名</div>
			</td>
			<td class="cell_field cell_select_field" colspan="3">
				<select id="idBushoSelector" name="selBushoList" class="sel_100per"></select>
				<input type="hidden" aspitignore="true" id="idBushoSelector_InitValue"                value="<% = aplngDefaultBusyoCd %>">
				<input type="hidden" aspitignore="true" id="idBushoSelector_FlagNoSelect"             value="1">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ValueType"                value="<%= G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
                <% If Not apblnOnlyKigyoBusho Then %>
				<input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"            value="idTenpoSelector">
                <% End If %>
				<input type="hidden" aspitignore="true" id="idBushoSelector_IdKigyoSelect"            value="idKigyoSelector">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn">
				<input type="hidden" aspitignore="true" id="idBushoSelector_IdBushoNarrowArea"        value="idBushoNarrowArea">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ImgNarrow"                value="imgNarrow">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ImgAllDisp"               value="imgAllDisp">
     			<input type="hidden" aspitignore="true" id="idBushoSelector_OnlyKigyoBusho"           value="<% = apblnOnlyKigyoBusho %>">
			    <input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho"/>
			</td>
		</tr>

	    <!-- 従業員区分 -->
		<tr>
			<td width="120px" class="cell_header">従業員区分</td>

			<td class="cell_field">
				<input type="radio" value="0" name="rdoEmployee" id="rdoEmployee_0">
				<label for="rdoEmployee_0">社員</label>
				<input type="radio" value="1" name="rdoEmployee" id="rdoEmployee_1">
				<label for="rdoEmployee_1">PA</label>
				<input type="radio" value="2" name="rdoEmployee" id="rdoEmployee_2" checked>
				<label for="rdoEmployee_2">全員</label>
			</td>	
			<td width="<%=xColWidth_A%>px" class="cell_header_search JugyoinSearchAreaOpener_Param" nowrap>
				従業員
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<%'従業員検索レイヤー用hidden項目 %>
				<input type="hidden" class="Id_Label"	value="idEmployeeNm">
				<input type="hidden" class="Id_Value"	value="txtEmployeeKensaku">
				<input type="hidden" class="Id_Kigyo"	value="idKigyoSelector">
				<input type="hidden" class="Id_Tenpo"	value="idTenpoSelector">
                <input type="hidden" class="Id_Busho"   value="idBushoSelector">
                <input type="hidden" class="Id_KijunDate" value="idKijunDate">
				<input type="hidden" class="LayerTop"	value="100">
				<input type="hidden" class="LayerLeft"	value="100">
			</td>
			<td width="<%=xColWidth_B%>px" class="cell_field">
				<input type="text" value="" name="txtEmployeeKensaku" id="txtEmployeeKensaku" class="txtNum8" maxlength="8" onchange="asjEmployeeChange();">
				&nbsp;<span id="idEmployeeNm"></span>
			</td>			
		</tr>

	    <!-- 応援元表示区分 -->
		<tr>
			<td class="cell_header">応援元表示区分</td>

			<td class="cell_field" colspan="3">
				<input type="radio" value="0" name="rdoOuenDisp" id="rdoOuenDisp_0" checked>
				<label for="rdoOuenDisp_0">表示</label>
				<input type="radio" value="1" name="rdoOuenDisp" id="rdoOuenDisp_1">
				<label for="rdoOuenDisp_1">非表示</label>
			</td>			
		</tr>

	    <!-- 予実検索 -->
		<tr>
			<td class="cell_header" rowspan="4">予実検索</td>

			<td class="cell_field" colspan="3">
				<input type="radio" value="0" name="rdoBudRet" id="rdoBudRet_0" onclick="asjYojituChange(0);" checked>
				<label for="rdoBudRet_0">全て</label>
			</td>			
		</tr>
		<tr>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoBudRet" id="rdoBudRet_1" onclick="asjYojituChange(1);" >
				<label for="rdoBudRet_1">合計勤務時間差異</label><br>
				<input type="checkbox" value="1" name="chkJitudoTimeChoka" id="chkJitudoTimeChoka">
				<label for="chkJitudoTimeChoka">実働時間超過データ</label><br>
				<input type="checkbox" value="1" name="chkJitudoTimeHusoku" id="chkJitudoTimeHusoku">
				<label for="chkJitudoTimeHusoku">実働時間不足データ</label><br>
				
			</td>			
			<td class="cell_field" rowspan="2" colspan="2">
				<input type="text" name="txtWorkTimeDiff" id="idWorkTimeDiff" style="width:40px; ime-mode:disabled; text-align:right;" maxlength="3">
				分以上シフトと実績に差異有り
			</td>			
		</tr>
		<tr>
			<td class="cell_field">
				<input type="radio" value="2" name="rdoBudRet" id="rdoBudRet_2" onclick="asjYojituChange(2);" >
				<label for="rdoBudRet_2">出退勤時間差異</label>
				<br>&nbsp;&nbsp;&nbsp;&nbsp;
				<input type="checkbox" name="chkWorkOn" id="idWorkOn" value="1">
				<label for="idWorkOn">出勤</label>
				<input type="checkbox" name="chkWorkOut" id="idWorkOut" value="1">
				<label for="idWorkOut">退勤</label>
			</td>			
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<input type="radio" value="3" name="rdoBudRet" id="rdoBudRet_3" onclick="asjYojituChange(3);" >
				<label for="rdoBudRet_3">差異有り</label>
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
<%  '隠し項目作成
	Call asMakeCommonHiddenHTML() %>
</form>
<%
End Sub


Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名      : Sub asMakeCommonHiddenHTML() 
'*  機能概要    : 隠し項目HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.6.27  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
%>
<!-- 検索部固有hidden項目 -->
	<input type="hidden" name="hidPhase">

<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="9">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
	<%'従業員検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Jyugyoin2ValueFieldId"        value="txtEmployeeKensaku">
	<input type="hidden" id="idSearch_Jyugyoin2NameFieldId"         value="idEmployeeNm">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultYearFieldId"  value="idYearFrom">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultMonthFieldId" value="idMonthFrom">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultDayFieldId"   value="idDateFrom">
	<input type="hidden" id="idSearch_Jyugyoin2_HideIdName"         value="divKensakuMeisai">
	<%'カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="idDivMain">

<!-- 検索条件Cookie保存用hidden -->
	<input type="hidden" name="hidSelTenpo"		value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidSelKigyo"		value="<%=aplngKigyoCd%>">
		
<!-- 次画面遷移用hidden -->
	<input type="hidden" name="hidTenpoKbn"		value="<%=apintKbn%>">
	<input type="hidden" name="hidKitenbi"		value="<%=apstrKiten%>">

<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	
	<input type="hidden" id="hidYjtTaishoKikan"     name="hidYjtTaishoKikan"      value="">	<%'対象期間 %>
	<input type="hidden" id="hidYjtEX_TaishoKikan"  name="hidYjtEX_TaishoKikan"   value="">	<%'前対象期間 ※検索時とリンク時の対象期間を保持するため%>
	<input type="hidden" id="hidYjtEX_wkCreateDate" name="hidYjtEX_wkCreateDate"  value="">	<%'前WK作成日時 %>	
	<input type="hidden" id="hidYjtLinkEmployeeCD"  name="hidYjtLinkEmployeeCD"   value="">	<%'リンク押下時社員CD %>
	<input type="hidden" id="hidKensakuPageMove"    name="hidKensakuPageMove"     value="<% = apintPageMove%>"><%'遷移元情報 %>
	<input type="hidden" id="hidYjReturnBtnFlg"     name="hidYjReturnBtnFlg"     value="0"><%'戻るボタン表示判断 %>
	
	<%  'セッションチェック用hidden
	Call csSessionCheck_hiddenHtml()%>
	
<%	
End Sub
%>