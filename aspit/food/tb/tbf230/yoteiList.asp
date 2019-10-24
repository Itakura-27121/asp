<!-- yoteiList.asp -->
<%
'************************************************************************
'*	ファイル名　: yoteiList.asp
'*  機能概要　　: 出勤予定者画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Function afGetData_yoteiList()
'************************************************************************
'*  関数名　　: Function afGetData_yoteiList()
'*  機能概要　: 出勤予定者一覧のデータ取得メイン処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xData()
Dim xCnt

	afGetData_yoteiList = False

	'①本日の出勤予定者データを取得
	Select Case cfGetShukkinYoteiList(aplngKigyoCd, aplngTenpoCd, apstrToDay, xCnt, xData)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select


	'②予定時間の基準時間を取得
	apstrYoteiListKijunHour = Right("0" & DatePart("h",now), 2)


	'③取得データを配列セット
	Call csSetYoteiListArray(xData, xCnt, 0, 1, 2, 3, 4, apstrYoteiListKijunHour, apstrYoteiListCnt, apstrYoteiListData)


	afGetData_yoteiList = True

End Function
%>

<%
Sub asMakeHtml_yoteiList()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_yoteiList()
'*  機能概要　: 出勤予定者一覧HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xRow
Dim xIdx
Dim xTableWidth
Dim xWidth
Dim xClass
Dim xHour
Dim xHidden
Dim xHourCount
Dim xHourValue
Dim xOuenText

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PCの場合
		xTableWidth = 100
	Else
	'タブレットの場合
		xTableWidth = 95
	End If

	'データが無い場合は、画面表示しない
	If apstrYoteiListCnt = 0 Then
		Exit Sub
	End If

	xWidth = 70/CInt(P_CON_HOUR_YOTEI_DISPLAY)
%>

<%'●出勤予定者タイトル%>
<div id="divYoteiListTitle">
	<img class="left" src="images/title_yoteiList.gif" width="304px" height="36px">
	<img class="right img_button Transparent" id="imgYoteiListTableSwitchOpen" src="<%= G_CON_IMG_ICON_TREE_OPEN %>"
	 alt="出勤予定者一覧を非表示にします" onclick="asSwitchYoteiListTableDisplay();">
	<img class="right img_button Transparent img_nodisp" id="imgYoteiListTableSwitchClose" src="<%= G_CON_IMG_ICON_TREE_CLOSE %>"
	 alt="出勤予定者一覧を表示します" onclick="asSwitchYoteiListTableDisplay();">
</div>

<%'●出勤予定者テーブル%>
<div style="padding:10px; width:<%=xTableWidth%>%; clear:both;" id="divYoteiListTable">

	<div class="left">
	<table id="tblYoteiListHeader" class="tbl_border" width="400px">
	<tr>
		<td class="cell_default cellTime_header cell_center" width="30%">氏名</td>
<%	For xIdx = 0 To 23
		'時間のセット
		xHour = CInt(apstrYoteiListKijunHour) + xIdx
		If xHour >= 24 Then
			xHour = xHour - 24
		End If
		
		'非表示セット
		xHidden = "nodisp"
		If xIdx < CInt(P_CON_HOUR_YOTEI_DISPLAY) Then
			xHidden = ""
		End If%>
		<td class="cell_default cellTime_header cell_center <%=xHidden%> tdHour_<%=Right("0" & xHour, 2)%>"><%= Right("0" & xHour, 2) %>時</td>
<%	Next%>
	</tr>
	</table>
	</div>

	<div id="divScrollYoteiList" class="left" style="overflow-y:auto;">
	<table id="tblScrollYoteiList" class="tbl_border" width="400px">
<%	For xRow = 0 To CInt(apstrYoteiListCnt)-1

		'氏名に(応援)とつけるかどうか
		xOuenText = ""
		If CStr(apstrYoteiListData(G_CON_YOTEI_LIST_OUEN, xRow)) = "1" Then
			xOuenText = "(応援)"
		End If%>
	<tr id="tdYoteiListRow_<%=xRow%>">
		<td class="cell_short cellTime_field cell_left" width="30%">
			<%= apstrYoteiListData(G_CON_YOTEI_LIST_NAME, xRow) %><font color="red"><%=xOuenText%></font>
		</td>
<%		xHourValue = ""
		xHourCount = 0
		For xIdx = 0 To (24 * 4 - 1)
			'時間のカウント
			xHourCount = xHourCount + 1

			'時間のセット
			xHour = CInt(apstrYoteiListKijunHour) + (xIdx \ 4)
			If xHour >= 24 Then
				xHour = xHour - 24
			End If
		
			'非表示セット
			xHidden = "nodisp"
			If xIdx < CInt(P_CON_HOUR_YOTEI_DISPLAY * 4) Then
				xHidden = ""
			End If

			'予定者の色変更
			xClass = "cellTime_field"
			If CStr(apstrYoteiListData(G_CON_YOTEI_LIST_LEFT + xIdx, xRow)) = "1" Then
				xClass = "YoteiCheckColor"
				xHourValue = "1"
			End If%>
		<td class="cell_short <%=xHidden%> cell_center <%=xClass%> tdHour_<%=Right("0" & xHour, 2)%>"></td>
<%			If xHourCount = 4 Then%>
			<input type="hidden" id="hidCellCheckFlg_<%=xRow%>_<%=Right("0" & xHour, 2)%>" value="<%= xHourValue %>">
<%				xHourValue = ""
				xHourCount = 0
			End If
		Next%>
	</tr>
<%	Next%>
	<input type="hidden" id="hidYoteiListCount" value="<%=CInt(apstrYoteiListCnt)-1%>">
	</table>
	</div>

</div>

<%
End Sub
%>