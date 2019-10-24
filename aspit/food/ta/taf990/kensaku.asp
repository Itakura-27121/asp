<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Function afKensakuMain()
'************************************************************************
'*  関数名　　　: Function afKensakuMain()
'*  機能概要　　: 検索部データ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xKitenDayTo
Dim xLogonTenpoIdx


	afKensakuMain = False


	'決算日取得
	If Not afGetHiduke() Then Exit Function

	'■閉店の基点日を取得
	Call csGetGetudoDate(Mid(apstrSysDate,1,7) , apstrKessanDate , apingGetsudoFlg , apstrKitenDay , xKitenDayTo)

	If Not cfCheckSelectBoxMaster(apintFcMode, aplngKigyoCd, apstrLogonUserId, False) Then
		apintErrCd = 2
		Exit Function	
	End If

	'■店舗一覧を登録
	If Not cfIsExsistTenpoList(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
		apintErrCd = 2
		Exit Function
	End If


	'店舗ログイン時、閉店店舗か判断
	If Cstr(Session("wk_ComType")) = Cstr(CON_TENPO) Then
		'ログイン店舗CDからIndexを取得
		xLogonTenpoIdx   = cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngTenpoCd, apstrLogonUserId, False)	'選択店舗Index

		'ログイン店舗が閉店店舗かどうかチェック
		Select Case cfJudgeHeitenTenpo(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, xLogonTenpoIdx, False)
			Case SQL_NG
				'エラー
				apintErrCd = P_CON_ERR_DATABASE_ERROR
				Exit Function
			Case SQL_DATA_NONE
				'閉店店舗でログイン
				apintErrCd = 7
				Exit Function
			Case SQL_SUCCESS
				'閉店店舗でない
		End Select
	End If

	afKensakuMain = True

End Function

Function afGetHiduke()
'************************************************************************
'*  関数名　　　: Function afGetHiduke()
'*  機能概要　　: 決算日を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xSql			'SQL文字列
Dim xSystemDate		'システム日付
Dim xBeforeDate		'先月
Dim xCnt			'件数
Dim xData()			'検索データ
Dim xNendo			'年度
Dim xGetsudo		'月度
Dim xDateNendoFrom	'対象期間FROM
Dim xDateNendoTo	'対象期間TO

	
	afGetHiduke = False
	
	'システム日付取得(yyyy/mm/dd)
	xSystemDate = Left(cfSetDatetime(),10)
	'先月
	xBeforeDate = DateAdd("m",-1,xSystemDate)
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = 1
			Exit Function
		Case SQL_SUCCESS
	End Select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	apintNendoFlg = xData(2,0)
	apingGetsudoFlg = xData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	apstrKessanMonth = Right("00" & Clng(xData(0,0)),2)
	apstrKessanDate = Right("00" & Clng(xData(1,0)),2)
	
	'月度を検索
	Call csGetGetudo(Format(xSystemDate,"yyyy/mm/dd") , apstrKessanDate , apingGetsudoFlg , xGetsudo)
	'先月度
	Call csGetGetudo(Format(xBeforeDate,"yyyy/mm/dd") , apstrKessanDate , apingGetsudoFlg , xBeforeDate)

	'年度を検索
	xNendo = cfGetNendo(xGetsudo , apstrKessanMonth , apintNendoFlg)

	Call csChangeNendo(xNendo , Right("00" & apstrKessanMonth,2) , Right("00" & apstrKessanDate,2) , apintNendoFlg , apingGetsudoFlg , xDateNendoFrom , xDateNendoTo)
	Call csGetGetudoDate(xGetsudo , apstrKessanDate , apingGetsudoFlg , apstrDateGetsudoFrom , apstrDateGetsudoTo)
	'先月度の開始日付
	Call csGetGetudoDate(xBeforeDate , apstrKessanDate , apingGetsudoFlg , apstrDatePastFrom , apstrDatePastTo)


	afGetHiduke = True

End Function

Sub asMakeKensakuHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeKensakuHtml()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xIdx
Dim xTable
Dim xTitle
Dim xField

	xTable = "width:100%;"
	xTitle = ""
	xField = ""
	xTable = "width:450px;"
	xTitle = "width:100px;"
	xField = "width:350px;"

%>
<form action="default.asp" method="POST" name="frmKensaku" onsubmit="return false" target="_self">

<table width="100%">
<tr><td>

<table align="left" class="tbl_radius tbl_border" style="<%=xTable%>">
	<!-- 売上日 -->
    <tr>
		<td nowrap class="common_search_cell_header" style="<%=xTitle%>">
			<font color="white">売上日</font>
		</td>
		<td class="cell_field" style="<%=xField%>">

	    <%If Cstr(Session("ComType")) <> CON_ASPIT Then
	      '管理者以外%>
		    <select size="1" name="Taisyo_Year" id="idFromYear" class="selNum4" onchange="afGetYoubi();">
		        <%For xIdx = Cint(Left(apstrDateGetsudoFrom,4)) - URIAGE_YEARRANGE_INPUT To Cint(Left(apstrDateGetsudoTo,4))%>
			        <%If xIdx = Cint(Left(apstrSelUriage,4)) Then%>
				        <option value='<% = xIdx %>' selected><%=xIdx%></option>
			        <%Else%>
				        <option value='<% = xIdx %>'><%=xIdx%></option>
			        <%End If%>
		        <%Next%>	
		    </select>
	    <%Else
	      '管理者ログイン%>
		    <input type="text" name="Taisyo_Year" id="idFromYear" maxlength="4" class="txtNum4" onchange="afGetYoubi();" value="<%=Cint(Left(apstrSelUriage,4))%>">
	    <%End If%>
		&nbsp;年&nbsp;

		<select name="Taisyo_Month" id="idFromMonth" size="1" class="selNum2" onchange="afGetYoubi();">
		    <%For xIdx = 1 To 12%>
			    <%If xIdx = Cint(Mid(apstrSelUriage,6,2)) Then%>
				    <option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
			    <%Else%>
				    <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
			    <%End If%>
		    <%Next%>		
		</select>&nbsp;月&nbsp;

		<select name="Taisyo_Day" id="idFromDay" size="1" class="selNum2" onchange="afGetYoubi();">
		    <%For xIdx = 1 To 31%>
			    <%If xIdx = Cint(Right(apstrSelUriage,2)) Then%>
				    <option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
			    <%Else%>
				    <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
			    <%End If%>
		    <%Next%>
		</select>&nbsp;日&nbsp;
		<font id='Youbi'></font>&nbsp;&nbsp;
        <%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
		    <img id="idCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idFromYear','idFromMonth','idFromDay','売上日','',afGetYoubi,'<%= Cint(Left(apstrDateGetsudoFrom,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apstrDateGetsudoTo,4)) %>',document.body.scrollTop+this.getBoundingClientRect().top,document.body.scrollLeft+this.getBoundingClientRect().left);">
        <%Else%>
		    <img id="idCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idFromYear','idFromMonth','idFromDay','売上日','',afGetYoubi,'<%= Cint(Left(apstrDateGetsudoFrom,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apstrDateGetsudoTo,4)) %>');">
        <%End If%>
    <%	If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
		    </td>
	    </tr>
	    <!-- 店舗名 -->
	    <tr>
		    <td nowrap class="cell_header_search TenpoSearchAreaOpener" style="<%=xTitle%>">
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" alt="店舗検索" width="20px" height="20px">
		    </td>
		    <td class="cell_field cell_select_field" style="<%=xField%>">
			    <select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
			    <input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= aplngSelIndx%>">
			    <input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
    <%	Else%>
			    <input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
    <%	End If%>
		</td>
	</tr>
</table>



</td></tr>
<tr><td>

<table align="right">
	<!-- リセットボタン -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="afClickReset();afGetYoubi();" alt="入力リセット" style="margin-top:5px;" align="right">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<!-- 店舗セレクトボックス用hidden項目 -->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">
	<!-- 処理モード -->
	<input type="hidden" name="hidShoriMode">
	<!-- 店舗名称 -->
	<input type="hidden" name="hidSelTenpoName">
	<!-- Reset用hidden項目 -->
	<input type="hidden" name="hidResetTenpoIdx" value="<%= aplngResetTenpoIdx %>">
	<input type="hidden" name="hidResetUriage"   value="<%= apstrResetUriage %>">
	<input type="hidden" name="hidResetYear"     value="<%= Left(apstrResetUriage,4) %>">
	<input type="hidden" name="hidResetMonth"    value="<%= Mid(apstrResetUriage,6,2) %>">
	<input type="hidden" name="hidResetDay"      value="<%= Right(apstrResetUriage,2) %>">
	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<script type="text/javascript">
<!--

	//曜日取得
	afGetYoubi();

//-->
</script>
<%
End Sub
%>
