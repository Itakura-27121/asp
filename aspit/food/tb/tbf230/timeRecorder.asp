<!-- timeRecorder.asp -->
<%
'************************************************************************
'*	ファイル名  : timeRecorder.asp
'*  機能概要    : タイムレコーダー画面のデータ取得・画面作成
'*  備考        :
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 12.8.2 ボタン名称改善＆800×600サイズ対応 by 神田
'*              : Rev 12.11.21 iOS6,Android4対応 by 高木
'*              : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 17.9.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 吉村み
'*              : Rev 18.2.11 No.17_053  -ボタン長押しによるスクロール対応 by 高木
'*              : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'*              : Rev 21.12.16 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No1 by 吉村
'************************************************************************
%>

<%
Function afGetData_timeRecorder()
'************************************************************************
'*  関数名　　: Function afGetData_timeRecorder()
'*  機能概要　: タイムレコーダーのデータ取得メイン処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*  　　　　　: Rev 14.5.9 日付切替区分対応 by 樋野
'************************************************************************
Dim xData()
Dim xCnt

	afGetData_timeRecorder = False

	'0-1.日付切替時間・日付切替区分を取得
	Select Case cfGetKintaiMaster_ChangeoverTime(aplngFcKigyoCd, xCnt, xData)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_KINTAI_MASTER_NON
			Exit Function
	End Select
	apstrChangeoverTime = xData(0,0)  '日付切替時刻
	apstrChangeoverKbn  = cstr(xData(1,0))  '日付切替区分
	'0-2.本日日付を取得
	Select Case  cfGetKintaiToday2(apstrChangeoverTime, apstrChangeoverKbn, apstrToDay)
	    Case SQL_NG         'DBｴﾗｰ
	        aplngErrorCd = P_CON_ERR_DB_ERROR
	        Exit Function
	End Select
	'0-3.前日日付を取得
	apstrZenjituToday = DateAdd("d", -1, apstrToDay)
	apstrZenjituToday = Format(apstrZenjituToday,"yyyy/mm/dd")
	'0-4.翌日日付を取得
	apstrTomorrowDate = DateAdd("d", 1, apstrToDay)
	apstrTomorrowDate = Format(apstrTomorrowDate,"yyyy/mm/dd")

	'①M_ﾀｲﾑﾚｺｰﾀﾞｰから表示区分取得
	Select Case cfGetTimeRecorderMaster(aplngKigyoCd, aplngTenpoCd, xCnt, xData)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_TIMERECORD_MASTER_NONE
			Exit Function
	End Select
	'従業員表示区分をセット
	apintJugyouinDisplayKbn = CInt(xData(0,0))
	apintPassWordDisplayKbn = CInt(xData(1,0))
	'M_ﾀｲﾑﾚｺｰﾀﾞｰの各値をセット
	apstrNyutenBtnName  = CStr(xData(2,0))			'入店ﾎﾞﾀﾝ名称
	apstrTaitenBtnName  = CStr(xData(3,0))			'退店ﾎﾞﾀﾝ名称
	apblnNyutenBtnFlg   = CBool(CInt(xData(4,0))=1)	'入店ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
	apblnTaitenBtnFlg   = CBool(CInt(xData(5,0))=1)	'退店ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
	apblnCount1BtnFlg   = CBool(CInt(xData(6,0))=1)	'ｶｳﾝﾄ1ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
	apblnCount2BtnFlg   = CBool(CInt(xData(7,0))=1)	'ｶｳﾝﾄ2ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
	apblnCount3BtnFlg   = CBool(CInt(xData(8,0))=1)	'ｶｳﾝﾄ3ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
	apintDisplaySizeFlg = CInt(xData(9,0))			'WEB画面ｻｲｽﾞ区分[0:通常/1:800×600]

	If CInt(xData(1,0)) <> 1 Then
		'静脈・静脈(常時)の場合は、0:無しにする
		apintPassWordDisplayKbn = 0
	End If


	'②社員一覧を取得
	If apintJugyouinDisplayKbn = 1 Then
		Select Case cfGetJugyouinMaster_Ichiran(aplngKigyoCd, aplngTenpoCd, apstrToDay, aplngJugyouinIchiranCnt, apstrJugyouinIchiranData)
			Case SQL_NG
			'DBｴﾗｰ
				aplngErrorCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				aplngErrorCd = P_CON_ERR_SHAIN_MASTER_NONE
				Exit Function
		End Select
	End If


	'③出退勤ボタン情報取得
	Select Case cfGetKintaiMaster_ForButtonName(aplngFcKigyoCd, aplngKintaiMasterCnt, apstrKintaiMasterData)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_KINTAI_MASTER_NON
			Exit Function
	End Select



	afGetData_timeRecorder = True

End Function
%>

<%
Sub asMakeHtml_TimeRecorder()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_TimeRecorder()
'*  機能概要　: タイムレコーダー画面HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*			  : Rev 12.11.21 iOS6,Android4対応 by 高木
'*            : Rev 17.9.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 吉村み
'*            : Rev 18.2.11 No.17_053  -ボタン長押しによるスクロール対応 by 高木
'************************************************************************
Dim xTableWidth

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PCの場合
		xTableWidth = 98
	Else
	'タブレットの場合
		xTableWidth = 95
	End If
%>
<div id="idViewHeight">
<%'●年月日時刻　yyyy年mm月dd日 ○曜日 hh時mm分ss秒%>
<div style="680px; height:180px; clear:both;" class="TitleBackGroundGradation">

	<%'○時計表示[デジタル]%>
	<div class="DateTitleFont DateTitleBack">
		<span class="DateTitleDate DateTitleFont">
			<span id="title_year"></span>年
			<span id="title_month"></span>月
			<span id="title_date"></span>日
			<span id="title_day"></span>
		</span>
		<span nowrap class="DateTitleTime DateTitleFont">
			<span id="title_hour"></span>時
			<span id="title_minute"></span>分
			<span id="title_second"></span>秒
		</span>
	</div>
	<%'○従業員検索 or 従業員一覧%>
	<div class="left">
		<div style="padding:10px;">
			<%Call asMakeHtml_TimeRecorder_Jugyouin()%>
		</div>
	</div>
    <%'○従業員一覧を上下にスクロール(※iPadのみ)%>
    <%If apintJugyouinDisplayKbn = 1 And cfEqDeviceType(G_CON_DEVICE_IPAD) Then%>
        <% Call asMakeHtml_TimeRecorder_Scroll() %>
    <%End If%>
	<%'○時計表示[アナログ]%>
	<div class="left" style="width:auto; padding-left:30px; padding-top:10px;">
		<div class="clock_face">
			<div class="clock_hours"><img src="images/clock_hour.gif" id="clock_hours_hand" / WIDTH="152" HEIGHT="152"></div>
			<div class="clock_minutes"><img src="images/clock_minute.gif" id="clock_minutes_hand" / WIDTH="152" HEIGHT="152"></div>
			<div class="clock_seconds"><img src="images/clock_second.gif" id="clock_seconds_hand" / WIDTH="152" HEIGHT="152"></div>
			<div class="clock_center"><img src="images/clock_center.gif" id="clock_center_hand" / WIDTH="152" HEIGHT="152"></div>
		</div>
	</div>
</div>

<%'●メッセージ表示%>
<div id="divMessage" style="height:15px; clear:both;"></div>

<%'●出退勤一覧%>
<div style="width:100%; clear:both;">
	<%Call asMakeHtml_TimeRecorder_InfoJugyouin()%>
</div>

<%'●出退勤ボタン%>
<div style="width:100%; clear:both; position:relative;" id="divButton">
	<%Call asMakeHtml_TimeRecorder_InputButton()%>
</div>


<%'●hidden項目
	Call asMakeHtml_TimeRecorder_Hidden()
%>
</div>
<%
End Sub
%>

<%
Sub asMakeHtml_TimeRecorder_800_600()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_TimeRecorder_800_600()
'*  機能概要　: タイムレコーダー画面HTML作成(800×600サイズ)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*            : Rev 18.2.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 高木
'************************************************************************
Dim xTableWidth

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PCの場合
		xTableWidth = 100
	Else
	'タブレットの場合
		xTableWidth = 98
	End If
%>

<%'●年月日時刻　yyyy年mm月dd日 ○曜日 hh時mm分ss秒%>
<div style="height:180px; clear:both;" class="TitleBackGroundGradation">

	<%'○時計表示[デジタル]%>
	<div class="DateTitleFont DateTitleBack" style="width:<%=xTableWidth%>%;">
		<span class="DateTitleDate DateTitleFont">
			<span id="title_year"></span>年
			<span id="title_month"></span>月
			<span id="title_date"></span>日
			<span id="title_day"></span>
		</span>
		<span nowrap class="DateTitleTime DateTitleFont">
			<span id="title_hour"></span>時
			<span id="title_minute"></span>分
			<span id="title_second"></span>秒
		</span>
	</div>
	<%'○従業員検索 or 従業員一覧%>
	<div class="left" id="tblJugyouinCode">
		<div style="padding:10px;">
			<%Call asMakeHtml_TimeRecorder_Jugyouin()%>
		</div>
	</div>
    <%'○従業員一覧を上下にスクロール(※iPadのみ)%>
    <%If apintJugyouinDisplayKbn = 1 And cfEqDeviceType(G_CON_DEVICE_IPAD) Then%>
        <% Call asMakeHtml_TimeRecorder_Scroll() %>
    <%End If%>
	<%'○出退勤ボタン%>
	<div class="left" style="width:auto;" id="divInputButton">
		<%Call asMakeHtml_TimeRecorder_InputButton()%>
	</div>

</div>


<%'●メッセージ表示%>
<div id="divMessage" style="height:15px; clear:both;"></div>

<%'●出退勤一覧%>
<div style="width:98%; clear:both;">
	<%Call asMakeHtml_TimeRecorder_InfoJugyouin()%>
</div>


<%'●hidden項目
	Call asMakeHtml_TimeRecorder_Hidden()
%>

<%
End Sub
%>

<%
Sub asMakeHtml_TimeRecorder_Scroll()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_TimeRecorder_Scroll()
'*  機能概要　: 従業員一覧のスクロールボタンHTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: 18.2.11 新規作成（No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745)） by 高木
'************************************************************************
%>

    <div class="left select-none" style="width:auto;padding-top:10px;">
        <div id="idSearchShainPrev" style="width:55px;height:80px;">
		    <img src="images/button_search_shain_prev.gif" id="imgSearchShainPrev" WIDTH="55" HEIGHT="80"
            ontouchstart="asShainListScrollStart(this.id);" ontouchend="asShainListScrollStop(this.id);" />
        </div>
        <div id="idSearchShainNext" style="width:55px;height:80px;">
            <img src="images/button_search_shain_next.gif" id="imgSearchShainNext" WIDTH="55" HEIGHT="80"
            ontouchstart="asShainListScrollStart(this.id);" ontouchend="asShainListScrollStop(this.id);" />
        </div>
    </div>


<%
End Sub
%>

<%
Sub asMakeHtml_TimeRecorder_Jugyouin()
'************************************************************************
'*  関数名      : Sub asMakeHtml_TimeRecorder_Jugyouin()
'*  機能概要    : タイムレコーダー画面 従業員検索・一覧HTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 17.9.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 吉村み
'*              : Rev 18.2.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 高木
'*              : Rev 21.12.16 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No1 by 吉村
'************************************************************************
Dim xIdx
Dim xFieldClass
%>

<%	If apintJugyouinDisplayKbn = 0 Then%>
		<table>
		<tr>
			<td>
				<table width="100%">
				<tr>
					<td class="cell_default cellTime_header cell_center">従業員コード</td>
				</tr>
				<tr>
					<td class="cell_default cellTime_field">
						<input type="text" class="txt_100per txtAlphabet" name="txtSearchJugyouin" id="idTxtSearchJugyouin" maxlength="8">
					</td>
				</tr>
				</table>
			</td>
			<td rowspan="2" valign="top">
				<img src="<%= G_CON_IMG_BTN_SUB_SEARCH %>" name="imgJugyouinSearch" id="idImgJugyouinSearch" class="img_button" onclick="asSearchJugyouin(document.frmMain.txtSearchJugyouin.value);">
			</td>
		</tr>
<%		If apintPassWordDisplayKbn = 1 Then%>
		<tr>
			<td>
				<table width="100%">
				<tr>
					<td class="cell_default cellTime_header_search cell_center">パスワード</td>
				</tr>
				<tr>
					<td class="cell_default cellTime_field">
						<input type="password" class="txt_100per txtAlphabet" name="txtSetPassWord" id="idTxtSetPassWord" maxlength="8">
					</td>
				</tr>
				<tr>
					<td class="cell_right">
						<label class="forLinkText" onclick="asOpenPassWordWindow_Jugyouin();">設定</label>
					</td>
				</tr>
				</table>
			</td>
		</tr>
<%		End If%>
		</table>
<%	Else%>

		<table width="320px">
		<tr>
			<td class="cell_default cellTime_header cell_center" width="30%">コード</td>
			<td class="cell_default cellTime_header cell_center" width="50%">氏名</td>
			<td class="cell_default cellTime_header cell_center" width="20%">区分</td>
		</tr>
		</table>
        <!-- ※従業員一覧の横幅調整時注意（iOSのﾊﾞｰｼﾞｮﾝによる対応でdivJugyouinListのwidthを指定している「$('#divJugyouinList').width」で検索） -->
		<div style="height:116px; width:<%= cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "337px", "320px") %>; overflow-y:auto;" id="divJugyouinList">
		<table width="320px">
<%		For xIdx = 0 To Ubound(apstrJugyouinIchiranData, 2)
			xFieldClass = "cellTime_field"
			If CStr(apstrJugyouinIchiranData(P_CON_J_ICHIRAN_JITENPO, xIdx)) = "1" Then
				xFieldClass = "cellTime_ouen"
			End If%>
		<tr class="pointer" id="trJugyouin_<%= apstrJugyouinIchiranData(P_CON_J_ICHIRAN_CODE, xIdx) %>">
			<td class="cell_short <%= xFieldClass %> cell_left forLinkText" width="30%">
				<a href="javascript:void(0);" onclick="asSearchJugyouin('<%= apstrJugyouinIchiranData(P_CON_J_ICHIRAN_CODE, xIdx) %>')"><%= apstrJugyouinIchiranData(P_CON_J_ICHIRAN_CODE, xIdx) %></a>
			</td>
			<td class="cell_short <%= xFieldClass %> cell_left forLinkText" width="50%">
				<a href="javascript:void(0);" onclick="asSearchJugyouin('<%= apstrJugyouinIchiranData(P_CON_J_ICHIRAN_CODE, xIdx) %>')"><%= apstrJugyouinIchiranData(P_CON_J_ICHIRAN_NAME, xIdx) %></a>
			</td>
			<td class="cell_short <%= xFieldClass %> cell_center forLinkText" width="20%">
				<a href="javascript:void(0);" onclick="asSearchJugyouin('<%= apstrJugyouinIchiranData(P_CON_J_ICHIRAN_CODE, xIdx) %>')"><%= apstrJugyouinIchiranData(P_CON_J_ICHIRAN_KUBUN_TXT, xIdx) %></a>
			</td>
		</tr>
<%		Next%>
		</table>
        <input type="hidden" id="hidJugyouinIchiranDataCnt" value="<%cwStr(Ubound(apstrJugyouinIchiranData, 2)+1)%>">
		<div id="divFlickableSpace" style="height:80px; display:none;"></div>
		</div>
		

<%	End If%>
<%
End Sub
%>

<%
Sub asMakeHtml_TimeRecorder_InfoJugyouin()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_TimeRecorder_InfoJugyouin()
'*  機能概要　: タイムレコーダー画面 従業員情報(出退勤一覧)HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xTableWidth
Dim xNyutenName
Dim xTaitenName

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PCの場合
		xTableWidth = 98
	Else
	'タブレットの場合
		xTableWidth = 95
	End If

	'入退店名称
	xNyutenName = "入店時間"
	xTaitenName = "退店時間"
	If CStr(apstrNyutenBtnName) <> "" Then
		xNyutenName = apstrNyutenBtnName
	End If
	If CStr(apstrTaitenBtnName) <> "" Then
		xTaitenName = apstrTaitenBtnName
	End If
%>
	<table id="tblInfoJugyouin" style="margin:5px 10px 5px 10px; width:<%=xTableWidth%>%;">
	<tr>
		<td class="cell_center defaultShortCell ShimeiColor" colspan="3">氏名</td>
		<td class="cell_center defaultShortCell ShukkinColor" nowrap>出勤時間</td>
		<td class="cell_center defaultShortCell NyuutenColor"><%=xNyutenName%></td>
		<td class="cell_center defaultShortCell RestTimeColor" nowrap>休憩1開始</td>
		<td class="cell_center defaultShortCell RestTimeColor" nowrap>休憩2開始</td>
		<td class="cell_center defaultShortCell RestTimeColor" nowrap>休憩3開始</td>
	</tr>
	<tr>
		<td class="cell_center defaultShortCell" colspan="3" id="tdName"></td>
		<td class="cell_center defaultShortCell" id="tdShukkin"></td>
		<td class="cell_center defaultShortCell" id="tdNyuten"></td>
		<td class="cell_center defaultShortCell" id="tdRestStart_1"></td>
		<td class="cell_center defaultShortCell" id="tdRestStart_2"></td>
		<td class="cell_center defaultShortCell" id="tdRestStart_3"></td>
	</tr>
	<tr>
		<td class="cell_center defaultShortCell CountColor"><%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_1, 0))%></td>
		<td class="cell_center defaultShortCell CountColor"><%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_2, 0))%></td>
		<td class="cell_center defaultShortCell CountColor"><%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_3, 0))%></td>
		<td class="cell_center defaultShortCell TaikinColor" nowrap>退勤時間</td>
		<td class="cell_center defaultShortCell TaitenColor"><%=xTaitenName%></td>
		<td class="cell_center defaultShortCell RestTimeColor" nowrap>休憩1終了</td>
		<td class="cell_center defaultShortCell RestTimeColor" nowrap>休憩2終了</td>
		<td class="cell_center defaultShortCell RestTimeColor" nowrap>休憩3終了</td>
	</tr>
	<tr>
		<td class="cell_center defaultShortCell" id="tdCount_1"></td>
		<td class="cell_center defaultShortCell" id="tdCount_2"></td>
		<td class="cell_center defaultShortCell" id="tdCount_3"></td>
		<td class="cell_center defaultShortCell" id="tdTaikin"></td>
		<td class="cell_center defaultShortCell" id="tdTaiten"></td>
		<td class="cell_center defaultShortCell" id="tdRestEnd_1"></td>
		<td class="cell_center defaultShortCell" id="tdRestEnd_2"></td>
		<td class="cell_center defaultShortCell" id="tdRestEnd_3"></td>
	</tr>
	</table>
<%
End Sub
%>

<%
Sub asMakeHtml_TimeRecorder_InputButton()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_TimeRecorder_InputButton()
'*  機能概要　: タイムレコーダー画面 出退勤ボタン作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xTableWidth
Dim xTableHeight
Dim xMargin

	'Margin
	If CStr(apintDisplaySizeFlg) <> "1" Then
		'通常
		xMargin = "margin:5px 10px 0px 10px;"
		If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
			xTableWidth = "width:98%;"
		Else
		'タブレットの場合
			xTableWidth = "width:95%;"
		End If
	Else
		'800×600
		xMargin = "margin:0px 5px 0px 5px;"
		xTableWidth = ""
		xTableHeight = "height:230px;"
	End If
%>


<%If CStr(apintDisplaySizeFlg) <> "1" Then
'★★ 通常画面サイズ ★★★★★★★★★★★%>
	<img src="images/button_back_gradation.gif" class="ButtonTableColorGradation" id="imgButtonBackGround" WIDTH="444" HEIGHT="76">
<%End If%>
	<table id="tblInputButton" style="<%=xMargin%> <%=xTableWidth%> position:absolute; <%=xTableHeight%>" class="cell_center">
	<tr>
		<td>
			<table style="margin-top:5px; margin-bottom:5px;" align="center">
<%If CStr(apintDisplaySizeFlg) <> "1" Then
'★★ 通常画面サイズ ★★★★★★★★★★★%>
			<tr>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("出勤")
					Call asMakeHtml_TimeRecorder_InputButtonParts("休憩開始")
					Call asMakeHtml_TimeRecorder_InputButtonParts("休憩終了")
					Call asMakeHtml_TimeRecorder_InputButtonParts("退勤")%>
				</td>
				<td class="cell_right" rowspan="3">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("確定")%>
				</td>
			</tr>
			<tr>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("入店")
					Call asMakeHtml_TimeRecorder_InputButtonParts("XX分休憩1")
					Call asMakeHtml_TimeRecorder_InputButtonParts("XX分休憩2")
					Call asMakeHtml_TimeRecorder_InputButtonParts("退店")%>
				</td>
			</tr>
			<tr>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("カウント1")
					Call asMakeHtml_TimeRecorder_InputButtonParts("カウント2")
					Call asMakeHtml_TimeRecorder_InputButtonParts("カウント3")%>
				</td>
			</tr>
<%Else
'★★ 800×600画面サイズ ★★★★★★★★★★★%>

			<tr id="idSample">
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("出勤")%>
				</td>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("休憩開始")%>
				</td>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("休憩終了")%>
				</td>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("退勤")%>
				</td>
			</tr>
			<tr>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("入店")%>
				</td>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("XX分休憩1")%>
				</td>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("XX分休憩2")%>
				</td>
				<td class="cell_center">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("退店")%>
				</td>
			</tr>
			<tr>
				<td class="cell_center" colspan="4">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("カウント1")%>
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("カウント2")%>
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("カウント3")%>
				</td>
			</tr>
			<tr>
				<td class="cell_center" colspan="4">
<%					Call asMakeHtml_TimeRecorder_InputButtonParts("確定")%>
				</td>
			</tr>
<%End If%>
			</table>
		</td>
	</tr>
	</table>
<%
End Sub
%>

<%
Sub asMakeHtml_TimeRecorder_InputButtonParts(vPartsName)
'************************************************************************
'*  関数名　　: Sub asMakeHtml_TimeRecorder_InputButtonParts()
'*  機能概要　: タイムレコーダー画面 出退勤ボタン作成(各ボタンの生成)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.8.2 新規作成 by 神田
'************************************************************************
Dim xNyutenName
Dim xTaitenName
Dim xRestClass_1
Dim xRestClass_2


	'入退店名称
	xNyutenName = "入店"
	xTaitenName = "退店"
	If CStr(apstrNyutenBtnName) <> "" Then
		xNyutenName = apstrNyutenBtnName
	End If
	If CStr(apstrTaitenBtnName) <> "" Then
		xTaitenName = apstrTaitenBtnName
	End If

	'休憩表示・非表示
	xRestClass_1 = "visible_hidden"
	xRestClass_2 = "visible_hidden"
	If CStr(apstrKintaiMasterData(P_CON_KINTAI_M_REST_1, 0)) <> "0" Then
		xRestClass_1 = ""
	End If
	If CStr(apstrKintaiMasterData(P_CON_KINTAI_M_REST_2, 0)) <> "0" Then
		xRestClass_2 = ""
	End If


	Select Case CStr(vPartsName)
		Case "出勤"%>
			<button class="InputButton Button_Disabled_Long" id="btnShukkin" title="出勤" onclick="asSetNowTime('tdShukkin', '<%= G_CON_TB_DAKOKU_KUBUN_SHUKKIN %>');" disabled>
				<font class="btntext">出勤</font>
			</button>
<%		Case "休憩開始"%>
			<button class="InputButton Button_Disabled_Short" id="btnRestStart" title="休憩開始" onclick="asSetNowTime('tdRestStart_1', '<%= G_CON_TB_DAKOKU_KUBUN_REST_START %>');" disabled>
				<font class="btntext" nowrap>休憩開始</font>
			</button>
<%		Case "休憩終了"%>
			<button class="InputButton Button_Disabled_Short" id="btnRestEnd" title="休憩終了" onclick="asSetNowTime('tdRestEnd_1', '<%= G_CON_TB_DAKOKU_KUBUN_REST_END %>');" disabled>
				<font class="btntext">休憩終了</font>
			</button>
<%		Case "退勤"%>
			<button class="InputButton Button_Disabled_Long" id="btnTaikin" title="退勤" onclick="asSetNowTime('tdTaikin', '<%= G_CON_TB_DAKOKU_KUBUN_TAIKIN %>');" disabled>
				<font class="btntext">退勤</font>
			</button>
<%		Case "入店"%>
			<button class="InputButton Button_Disabled_Long <%=afSetClassHidden(apblnNyutenBtnFlg, False)%>" id="btnNyuten" title="<%=xNyutenName%>" onclick="asSetNowTime('tdNyuten', '<%= G_CON_TB_DAKOKU_KUBUN_NYUTEN %>');" disabled>
				<font class="btntext"><%=xNyutenName%></font>
			</button>
<%		Case "XX分休憩1"%>
			<button class="InputButton Button_Disabled_Short <%=xRestClass_1%>" id="btnRestTime_1" title="<%=CInt(apstrKintaiMasterData(P_CON_KINTAI_M_REST_1, 0))%>分休憩" onclick="asSetRestTime(<%=CInt(apstrKintaiMasterData(P_CON_KINTAI_M_REST_1, 0))%>);" disabled>
				<font class="btntext"><%=CInt(apstrKintaiMasterData(P_CON_KINTAI_M_REST_1, 0))%>分休憩</font>
			</button>
<%		Case "XX分休憩2"%>
			<button class="InputButton Button_Disabled_Short <%=xRestClass_2%>" id="btnRestTime_2" title="<%=CInt(apstrKintaiMasterData(P_CON_KINTAI_M_REST_2, 0))%>分休憩" onclick="asSetRestTime(<%=CInt(apstrKintaiMasterData(P_CON_KINTAI_M_REST_2, 0))%>);" disabled>
				<font class="btntext"><%=CInt(apstrKintaiMasterData(P_CON_KINTAI_M_REST_2, 0))%>分休憩</font>
			</button>
<%		Case "退店"%>
			<button class="InputButton Button_Disabled_Long <%=afSetClassHidden(apblnTaitenBtnFlg, False)%>" id="btnTaiten" title="<%=xTaitenName%>" onclick="asSetNowTime('tdTaiten', '<%= G_CON_TB_DAKOKU_KUBUN_SHUTEN %>');" disabled>
				<font class="btntext"><%=xTaitenName%></font>
			</button>
<%		Case "カウント1"%>
			<button class="InputButton Button_Disabled_Count <%=afSetClassHidden(apblnCount1BtnFlg, False)%>" id="btnCount_1" title="<%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_1, 0))%>" onclick="asSetNowTime('tdCount_1', '<%= G_CON_TB_DAKOKU_KUBUN_COUNT1 %>');" disabled>
				<font class="btntext"><%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_1, 0))%></font>
			</button>
<%		Case "カウント2"%>
			<button class="InputButton Button_Disabled_Count <%=afSetClassHidden(apblnCount2BtnFlg, False)%>" id="btnCount_2" title="<%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_2, 0))%>" onclick="asSetNowTime('tdCount_2', '<%= G_CON_TB_DAKOKU_KUBUN_COUNT2 %>');" disabled>
				<font class="btntext"><%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_2, 0))%></font>
			</button>
<%		Case "カウント3"%>
			<button class="InputButton Button_Disabled_Count <%=afSetClassHidden(apblnCount3BtnFlg, False)%>" id="btnCount_3" title="<%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_3, 0))%>" onclick="asSetNowTime('tdCount_3', '<%= G_CON_TB_DAKOKU_KUBUN_COUNT3 %>');" disabled>
				<font class="btntext"><%=CStr(apstrKintaiMasterData(P_CON_KINTAI_M_COUNT_3, 0))%></font>
			</button>
<%		Case "確定"%>
			<button class="InputButton Button_Disabled_Kakutei" id="btnKakutei" title="確定" onclick="asDakokuKakutei();" disabled>
				<font class="btntext_Kakutei">確定</font>
			</button>
<%	End Select

End Sub
%>

<%
Sub asMakeHtml_TimeRecorder_Hidden()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_TimeRecorder_Hidden()
'*  機能概要　: タイムレコーダー画面 hidden項目HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*          　: Rev 14.5.9 日付切替区分対応 by 樋野
'*  　　      : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*            : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************
%>
	<%'基本情報%>
	<input type="hidden" name="hidCookieId" value="<%= apstrCookieId %>">	<%'クッキーID情報%>
	<input type="hidden" name="hidKigyoCode" value="<%= aplngKigyoCd %>">	<%'企業CD%>
	<input type="hidden" name="hidTenpoCode" value="<%= aplngTenpoCd %>">	<%'店舗CD%>
	<input type="hidden" name="hidUserId" value="<%= apstrUserId %>">		<%'ﾕｰｻﾞID%>
	<input type="hidden" name="hidToDay" value="<%= apstrToDay %>">			<%'本日日付%>
	<input type="hidden" name="hidZenjitu" value="<%= apstrZenjituToday %>"><%'前日日付%>
	<input type="hidden" name="hidTomorrow" value="<%= apstrTomorrowDate %>"><%'翌日日付%>
	<input type="hidden" name="hidChangeoverTime" value="<%= apstrChangeoverTime %>"><%'日付切替時間%>
	<input type="hidden" name="hidChangeoverKbn" value="<%= apstrChangeoverKbn %>"><%'日付切替区分%>
	<input type="hidden" name="hidJugyouinCode">	<%'従業員CD%>
	<input type="hidden" id="IDhidZenjituCheckFlg">	<%'前日判定ﾌﾗｸﾞ [0:本日 1:前日]%>
	<input type="hidden" id="IDhidDisplaySizeFlg" value="<%=apintDisplaySizeFlg%>"><%'WEB画面ｻｲｽﾞ区分[0:通常/1:800×600]%>
	<input type="hidden" id="hidKintaiDataConvert" value="0">	<%'勤怠データ移行ﾌﾗｸﾞ%>
	<input type="hidden" id="hidKintaiDataConverted" value="0">	<%'勤怠データ移行後ﾌﾗｸﾞ%>
	<%'サーバー日付%>
	<input type="hidden" id="IDhidServerNowTime" value="<%= apstrServerDate %>"><%'現時点のサーバー日付%>
	<%'ローカルサーバー日付の差分%>
	<input type="hidden" id="IDhidDeltaLocalServerTime">
	<%'打刻入力済み情報%>
	<input type="hidden" id="IDhidTdShukkin">		<%'出勤時刻%>
	<input type="hidden" id="IDhidTdNyuten">		<%'入店時刻%>
	<input type="hidden" id="IDhidTdRestStart_1">	<%'休憩1開始%>
	<input type="hidden" id="IDhidTdRestStart_2">	<%'休憩2開始%>
	<input type="hidden" id="IDhidTdRestStart_3">	<%'休憩3開始%>
	<input type="hidden" id="IDhidTdTaikin">		<%'退勤%>
	<input type="hidden" id="IDhidTdTaiten">		<%'退店%>
	<input type="hidden" id="IDhidTdRestEnd_1">		<%'休憩1終了%>
	<input type="hidden" id="IDhidTdRestEnd_2">		<%'休憩2終了%>
	<input type="hidden" id="IDhidTdRestEnd_3">		<%'休憩3終了%>
	<input type="hidden" id="IDhidTdCount_1">		<%'カウント1%>
	<input type="hidden" id="IDhidTdCount_2">		<%'カウント2%>
	<input type="hidden" id="IDhidTdCount_3">		<%'カウント3%>
	<input type="hidden" id="IDhidNowDakokuKubun">	<%'現在打刻している区分%>
	<%'打刻情報%>
	<input type="hidden" name="hidShukkinMarumeFun" id="IDhidShukkinMarumeFun">	<%'出勤まるめ分%>
<%'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta %>
    <input type="hidden" name="hidTaikinMarumeFun" id="IDhidTaikinMarumeFun">	<%'退勤まるめ分%>
<%'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end %>
	<input type="hidden" name="hidRestMarumeFun" id="IDhidRestMarumeFun">		<%'休憩まるめ分%>
	<input type="hidden" name="hidDakokuTime" id="IDhidDakokuTime">				<%'打刻日時%>
	<input type="hidden" name="hidDakokuKubun" id="IDhidDakokuKubun">			<%'打刻区分%>
	<input type="hidden" name="hidMarumeTime" id="IDhidMarumeTime">				<%'まるめ時刻%>
	<input type="hidden" name="hidCountNum" id="IDhidCountNum">					<%'ｶｳﾝﾄ数%>
	<%'入力チェック用%>
	<input type="hidden" id="IDhidCheckNyutenTime"><%'入店の打刻時間%>
	<%'GPSチェック用%>
	<input type="hidden" id="IDhidGPS_SupportFlg">	<%'GPSを使用しているかどうか[true or false]%>
	<input type="hidden" id="IDhidGPS_NowLatitude">	<%'現在の緯度%>
	<input type="hidden" id="IDhidGPS_NowLongitude"><%'現在の経度%>
	<input type="hidden" id="IDhidGPS_NowAccident">	<%'現在の誤差%>
	<%'GPS情報%>
	<input type="hidden" id="IDhidGPS_MasterLatitude" value="<%= apdblMasterLatitude %>">	<%'マスタの緯度%>
	<input type="hidden" id="IDhidGPS_MasterLongitude" value="<%= apdblMasterLongitude %>">	<%'マスタの経度%>
	<input type="hidden" id="IDhidGPS_MasterRange" value="<%= aplngMasterRange %>">			<%'マスタの許可範囲(半径○m)%>
<%
End Sub
%>

<%
Function afSetClassHidden(vValue, vCompare)
'************************************************************************
'*  関数名　　: Function afSetClassHidden()
'*  機能概要　: class="visible_hidden"の生成
'*  引数　　　: 無し
'*  戻り値　　: "" OR "visible_hidden"
'*  備考　　　: vValue = vCompare の場合、"visible_hidden"とする
'*  更新履歴　: Rev 12.8.2 新規作成 by 神田
'************************************************************************
Dim xReturn

	xReturn = ""
	If vValue = vCompare Then
		xReturn = "visible_hidden"
	End If

	afSetClassHidden = xReturn

End Function
%>