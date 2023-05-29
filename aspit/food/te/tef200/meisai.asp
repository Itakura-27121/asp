<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->

<!--#INCLUDE FILE="meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.9.5   新規作成 by 神田
'*  更新履歴　　　: Rev 12.12.13 曜日が不正(スマホのみ)のバグ修正 by 神田
'*                : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*            　　: Rev 23.5.26  V2A9-765 「非同期通信に失敗しました」という表示が出てシフト入力ができない（help-9547） by 松尾
'************************************************************************
%>

<%
Response.Buffer = TRUE

Response.Charset = "Shift_JIS"


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
	'エラー画面表示
		Call asMakeErrorHtml()
	End If


Sub asMain()

	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If


	apintErrCd = 0
	
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))
	'引継項目
	aplngKigyoCd  = CStr(Trim(Request("KigyoCode")))	'企業CD
	aplngShainCd  = CStr(Trim(Request("ShainCode")))	'社員CD
	apstrDateFrom = CStr(Trim(Request("SelDateFrom")))	'選択年月日From
	apstrDateTo   = CStr(Trim(Request("SelDateTo")))	'選択年月日To
	'明細引継項目
	apstrSessionId  = CStr(Trim(Request("hidSessionId")))
	apstrCreateDate = CStr(Trim(Request("hidCreateDate")))
	If apstrSessionId = "" Then
		apstrSessionId = Session.SessionID
	End If
	If apstrCreateDate = "" Then
		apstrCreateDate = cfSetDatetime()
	End If
	apstrWeekDateFrom = CStr(Trim(Request("hidWeekDateFrom")))	'そのページに表示する日付(From)
	apstrWeekDateTo   = CStr(Trim(Request("hidWeekDateTo")))	'そのページに表示する日付(To)


	'◆データ更新・取得
    '(検索条件の)表示用社員CDから社員CDを取得
    If Not cfGetNaibuShainCD(aplngKigyoCd, aplngShainCd, apstrNaibuShainCD) Then Exit Sub
   
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
		'検索実行
			'①氏名取得
			If Not afGetShainName() Then Exit Sub
			'②マスタデータを取得
			If Not afGetShiftMaster() Then Exit Sub
			'③ワークデータ作成
			If Not afMakeWorkTable() Then Exit Sub
			'④ワークデータの再更新
			If Not afUpdateWork_All() Then Exit Sub
			'⑤週データの作成
			Call asSetWeekSpan()

		Case P_CON_PHASE_MEISAI
		'明細画面表示
			'①ワークデータ取得
			If Not afGetWorkTable() Then Exit Sub
			'②配列のセットし直し
			Call asSetMeisaiDataArray()

		Case P_CON_PHASE_PAGEMOVE, P_CON_PHASE_TO_SHINSEI
		'画面遷移時
			'①マスタデータを取得
			If Not afGetShiftMaster() Then Exit Sub
			'②そのページのワークデータ更新
			If Not afUpdateWork_Page() Then Exit Sub
			'③ワークデータ取得
			If Not afGetWorkTable() Then Exit Sub
			'④配列のセットし直し
			Call asSetMeisaiDataArray()

		Case P_CON_PHASE_UPDATE
		'更新処理
			'①マスタデータを取得
			If Not afGetShiftMaster() Then Exit Sub
			'②そのページのワークデータ更新
			If Not afUpdateWork_Page() Then Exit Sub
            '【help-9547暫定対応】不正データ存在チェック
            If Not afSelectExistsErrorData() Then Exit Sub
			'③ワークを各テーブルに更新
			If Not afUpdateTableFromWork() Then Exit Sub
			apintErrCd = P_CON_ERR_KOUSHIN
			Exit Sub

	End Select



	'◆明細データ表示
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
		'検索実行
			Call asCreateHtml_Jouken()
			Call asJavaScript_Meisai_Jouken()

		Case P_CON_PHASE_MEISAI, P_CON_PHASE_PAGEMOVE, P_CON_PHASE_TO_SHINSEI
		'明細画面表示
			Call asMakeHtml_Meisai_Data()
			Call asJavaScript_Meisai_Meisai()

	End Select


End Sub
%>

<%
Function afUpdateWork_Page()
'************************************************************************
'*  関数名　　　: Function afUpdateWork_Page()
'*  機能概要　　: ページ遷移時のワーク更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xDateArray
Dim xTimeArray
Dim xKinmuArray
Dim xShkkinOKFlg
Dim objBASP
Dim xIdx
Dim xIndex

	afUpdateWork_Page = False


	'日付を配列へ
	xDateArray = CStr(Trim(Request("hidClickDate")))
	xDateArray = Split(xDateArray, ",")
	'時間を配列へ
	Set objBASP = Server.CreateObject("BASP21")
	xTimeArray = CStr(Trim(objBASP.Base64( Request("spnShinseiContent") , 5)))
	Set objBASP = Nothing
	If xTimeArray = "" Then
		xTimeArray = " "
	End If
	xTimeArray = Replace(xTimeArray,"お任せ"," ")
	xTimeArray = Split(xTimeArray, ",")	'←[hh:mm～hh:mm<br>hh:mm～hh:mm]表記
	'勤務区分を配列へ
	xKinmuArray = CStr(Trim(Request("hidKinmuKubun")))
	xKinmuArray = Split(xKinmuArray, ",")
	'出勤OKフラグを配列へ
	xShkkinOKFlg = CStr(Trim(Request("hidShukkinOKFlag")))
	xShkkinOKFlg = Split(xShkkinOKFlg, ",")

	'年月日ごとに更新処理
	For xIdx = 0 To Ubound(xDateArray)
		Dim xTimeFromToArray
		If CStr(Trim(xShkkinOKFlg(xIdx))) = "1" Then
			xTimeArray(xIdx) = apstrMStartTime & "～" & apstrMEndTime
		ElseIf CStr(Trim(xTimeArray(xIdx))) = "" Then
			xTimeArray(xIdx) = "99:99～99:99"
		End If
		xTimeFromToArray = Split(LCase(xTimeArray(xIdx)), "<br>")
		'登録する申請データ配列を作成
		Erase apstrUpdateData
		For xIndex = 0 To Ubound(xTimeFromToArray)
			ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,xIndex)
			apstrUpdateData(P_CON_UPDATE_KINMU ,xIndex)   = xKinmuArray(xIdx)
			apstrUpdateData(P_CON_UPDATE_SHUKKIN ,xIndex) = Left(xTimeFromToArray(xIndex),5)
			apstrUpdateData(P_CON_UPDATE_TAIKIN ,xIndex)  = Right(xTimeFromToArray(xIndex),5)
			apstrUpdateData(P_CON_UPDATE_FLAG ,xIndex)    = xShkkinOKFlg(xIdx)
		Next

		'登録処理
		If Not afUpdateWork_Shinsei(xDateArray(xIdx), False) Then Exit Function
	Next


	afUpdateWork_Page = True

End Function
%>

<%
Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_Jouken()
'*  機能概要　　: 検索条件HTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xIdx
%>
<form id="idfrmMeisaiJouken">

<br>

<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'★★★検索条件★★★%>
<div class="divMeisaiFrame" id="idDivMeisaiFrame">
<table>
	<tr>
		<td>氏名</td>
		<td>：&nbsp;&nbsp;</td>
		<td width="250px" nowrap>（<%= aplngShainCd %>）<%= apstrShainName %></td>
		<td>年月日</td>
		<td>：&nbsp;&nbsp;</td>
		<td nowrap><%= apstrDateFrom %>～<%= apstrDateTo %></td>
	</tr>
</table>
</div>

<br>
<%	End If%>

<table width="100%">
	<tr>
		<td width="100px" class="cell_left">
			<img src="images/SubPrevWeek.gif" class="img_button" id="btnPrevWeek" alt="前週" / WIDTH="62" HEIGHT="25">
		</td>
		<td width="auto" class="cell_left">
			<img src="images/SubNextWeek.gif" class="img_button" id="btnNextWeek" alt="翌週" / WIDTH="62" HEIGHT="25">
		</td>
<%	If apstrMCommentType = "1" Then%>
		<td width="200px" class="cell_right">
			<img src="images/SubCommentInput.gif" class="img_button" id="btnComment" alt="コメント入力" / WIDTH="96" HEIGHT="25">
		</td>
<%	End If%>
	</tr>
</table>

	<%'引継項目%>
	<input type="hidden" id="idhidSessionId" value="<%= apstrSessionId %>">
	<input type="hidden" id="idhidCreateDate" value="<%= apstrCreateDate %>">
	<%'週データ%>
<%	For xIdx = 0 To Ubound(apstrWeekData,2)%>
	<input type="hidden" id="idhidWeekFrom_<%=xIdx%>" value="<%= apstrWeekData(P_CON_WEEK_DATEFROM, xIdx) %>">
	<input type="hidden" id="idhidWeekTo_<%=xIdx%>" value="<%= apstrWeekData(P_CON_WEEK_DATETO, xIdx) %>">
<%	Next%>
	<input type="hidden" id="idhidWeekUbound" value="<%= Ubound(apstrWeekData,2) %>">
	<input type="hidden" id="idhidWeekPageNum" value="0">
	<input type="hidden" id="idhidWeekFrom" value="<%= apstrWeekData(P_CON_WEEK_DATEFROM, 0) %>">
	<input type="hidden" id="idhidWeekTo" value="<%= apstrWeekData(P_CON_WEEK_DATETO, 0) %>">
	<input type="hidden" id="idhidClickIndex">

</form>

<%
End Sub
%>

<%
Sub asMakeHtml_Meisai_Data()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Meisai_Data()
'*  機能概要　　: 明細HTML文作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5   新規作成 by 神田
'*  更新履歴　　: Rev 12.12.13 曜日が不正(スマホのみ)のバグ修正 by 神田
'************************************************************************
Dim xIdx
Dim xDafaultClass

	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット
		xDafaultClass = "tdDefault"
	Else
	'スマホ
		xDafaultClass = "tdDefault_Phone"
	End If
%>

<form name="frmMeisai" onsubmit="return false;">

<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット%>
<table width="700px">
<colgroup>
	<col width="50px" nowrap><%'任意%>
	<col width="50px" nowrap><%'出%>
	<col width="50px" nowrap><%'日付%>
	<col width="30px" nowrap><%'曜日%>
	<col width="auto" nowrap><%'申請時間%>
	<col width="50px" nowrap><%'休%>
</colgroup>
<%	Else
	'スマホ%>
<table width="100%">
<colgroup>
	<col width="10px" nowrap><%'任意%>
	<col width="10px" nowrap><%'出%>
	<col width="20px" nowrap><%'日付%>
	<col width="auto" nowrap><%'申請時間%>
	<col width="10px" nowrap><%'休%>
</colgroup>
<%	End If%>
	<tr>
		<td class="cell_header cell_center" nowrap>出勤</td>
		<td class="cell_header cell_center" nowrap>出</td>
		<td class="cell_header cell_center" nowrap>日付</td>
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット%>
		<td class="cell_header cell_center" nowrap>曜日</td>
<%	End If%>
		<td class="cell_header cell_center" nowrap>申請時間</td>
		<td class="cell_header cell_center" nowrap>休</td>
	</tr>

<%
Dim xTimeDataText
Dim xKinmuKubun
Dim xAutoSetTime
Dim xAutoSetKinmuShukkin
Dim xAutoSetKinmuRest
Dim xButtonFlag


	For xIdx = 0 To Ubound(apstrMeisaiData, 2)

		'●画面表示させる時間
		xTimeDataText = ""
		xKinmuKubun   = 2
		If CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_FLG, xIdx)) = "1" Then
			'申請ﾃﾞｰﾀ有
			If CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_SHUBETU, xIdx)) = "0" _
			   And _
			   CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_SHUKKIN, xIdx)) <> "" Then
				xTimeDataText = CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_DATA, xIdx))
			End If
			xKinmuKubun = CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_KINMU, xIdx))
		End If
		If CStr(apstrMeisaiData(P_CON_DATA_SHUKKIN_OK, xIdx)) = "1" Then
			'任意
			xTimeDataText = "お任せ"
		End If

		'●"出"ボタン押下時の自動セット用時間
		xAutoSetTime = ""
		xAutoSetKinmuShukkin = "0"
		xAutoSetKinmuRest    = "2"
		If CStr(apstrMeisaiData(P_CON_DATA_SHIFT_FLG, xIdx)) = "1" Then
			If CStr(apstrMeisaiData(P_CON_DATA_SHIFT_SHUBETU, xIdx)) = "0" Then
				'ｼﾌﾄﾃﾞｰﾀの設定時間
				xAutoSetTime = CStr(apstrMeisaiData(P_CON_DATA_SHIFT_DATA, xIdx))
				xAutoSetKinmuShukkin = CStr(apstrMeisaiData(P_CON_DATA_SHIFT_KINMU, xIdx))
			Else
				xAutoSetKinmuRest = CStr(apstrMeisaiData(P_CON_DATA_SHIFT_KINMU, xIdx))
			End If
		Else
			'ﾏｽﾀﾃﾞｰﾀの設定時間
			xAutoSetTime = CStr(apstrMeisaiData(P_CON_DATA_MASTER_DATA, xIdx))
		End If

		'●ボタン種類のセット
		If CStr(apstrMeisaiData(P_CON_DATA_SHUKKIN_OK, xIdx)) = "1" Then
			'出勤OKﾌﾗｸﾞの場合、"任意"
			xButtonFlag = P_CON_BTN_NINNI
		Else
			If CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_FLG, xIdx)) = "1" Then
			'申請ﾃﾞｰﾀ有
				If CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_SHUBETU, xIdx)) = "1" Then
					'休暇の場合→"休"
					xButtonFlag = P_CON_BTN_REST
				ElseIf Not afCheckTimeData(CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_DATA, xIdx)), CStr(xAutoSetTime)) Then
					'申請ﾃﾞｰﾀと自動ｾｯﾄﾃﾞｰﾀが異なる→"変"
					xButtonFlag = P_CON_BTN_HENKOU
				Else
					'申請ﾃﾞｰﾀと自動ｾｯﾄﾃﾞｰﾀが一致→"出"
					xButtonFlag = P_CON_BTN_SHUKKIN
				End If
			ElseIf CStr(apstrMeisaiData(P_CON_DATA_SHIFT_FLG, xIdx)) = "1" Then
				'ｼﾌﾄﾃﾞｰﾀ有
				If CStr(apstrMeisaiData(P_CON_DATA_SHIFT_SHUBETU, xIdx)) = "0" Then
					'出勤の場合→"出"
					xButtonFlag = P_CON_BTN_SHUKKIN
				Else
					'休暇の場合→"休"
					xButtonFlag = P_CON_BTN_REST
				End If
			Else
				'ﾏｽﾀﾃﾞｰﾀ
				If CStr(apstrMeisaiData(P_CON_DATA_MASTER_DATA, xIdx)) <> "" Then
					'時間ﾃﾞｰﾀ有→"出"
					xButtonFlag = P_CON_BTN_SHUKKIN
				Else
					'時間ﾃﾞｰﾀ無→"休"
					xButtonFlag = P_CON_BTN_REST
				End If
			End If
		End If
%>
	<tr id="trClass_<%=xIdx%>">
		<td class="<%=xDafaultClass%> cell_center" nowrap>
			<button class="btnButton" id="btnNinni_<%=xIdx%>" onclick="asSetButtonClick('<%=P_CON_BTN_NINNI%>','<%=xIdx%>')">
				<img id="imgNinni_<%=xIdx%>" src="<%= afGetButtonSRC(P_CON_BTN_NINNI, xButtonFlag) %>" alt="任意">
			</button>
		</td>
		<td class="<%=xDafaultClass%> cell_center" nowrap>
<%		If xAutoSetTime <> "" Then%>
			<button class="btnButton" id="btnShukkin_<%=xIdx%>" onclick="asSetButtonClick('<%=P_CON_BTN_SHUKKIN%>','<%=xIdx%>')">
				<img id="imgShukkin_<%=xIdx%>" src="<%= afGetButtonSRC(P_CON_BTN_SHUKKIN, xButtonFlag) %>" alt="出勤">
			</button>
<%		End If%>
		</td>
<%		If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'PC・タブレット%>
		<td class="<%=xDafaultClass%> cell_center" nowrap><%= Right(apstrMeisaiData(P_CON_DATA_DATE, xIdx), 5) %></td>
		<td class="<%=xDafaultClass%> cell_center" nowrap>
			<font class="colorWeekday<%= apstrMeisaiData(P_CON_DATA_WEEKDAY, xIdx) %>">
				<%= WeekDayName(WeekDay(apstrMeisaiData(P_CON_DATA_DATE, xIdx)), True) %>
			</font>
		</td>
<%		Else
		'スマホ%>
		<td class="<%=xDafaultClass%> cell_center" nowrap>
			<%= Right(apstrMeisaiData(P_CON_DATA_DATE, xIdx), 5) %>(<font class="colorWeekday<%= apstrMeisaiData(P_CON_DATA_WEEKDAY, xIdx) %>"><%= WeekDayName(WeekDay(apstrMeisaiData(P_CON_DATA_DATE, xIdx)), True) %></font>)
		</td>
<%		End If%>
		<td class="<%=xDafaultClass%> cell_left" nowrap>
			<table class="left" style="height:100%;">
				<tr><td valign="middle">
				<button class="btnButton" style id="btnHenkou_<%=xIdx%>" onclick="asSetButtonClick('<%=P_CON_BTN_HENKOU%>','<%=xIdx%>')">
					<img id="imgHenkou_<%=xIdx%>" src="<%= afGetButtonSRC(P_CON_BTN_HENKOU, xButtonFlag) %>" alt="変更">
				</button>
				</td></tr>
			</table>
			<table class="left" style="height:100%;">
				<tr><td valign="middle">
				<span id="idSpnShinseiContent_<%=xIdx%>" name="spnShinseiContent"><%= xTimeDataText %></span>
				</td></tr>
			</table>
		</td>
		<td class="<%=xDafaultClass%> cell_center" nowrap>
			<button class="btnButton" id="btnRest_<%=xIdx%>" onclick="asSetButtonClick('<%=P_CON_BTN_REST%>','<%=xIdx%>');">
				<img id="imgRest_<%=xIdx%>" src="<%= afGetButtonSRC(P_CON_BTN_REST, xButtonFlag) %>" alt="休暇">
			</button>
		</td>
	</tr>

	<%'各年月日のデータ%>
	<input type="hidden" id="idhidHanneiData_<%=xIdx%>" value="<%= xAutoSetTime %>">
	<input type="hidden" id="idhidHanneiKinmuKubunShukkin_<%=xIdx%>" value="<%= xAutoSetKinmuShukkin %>">
	<input type="hidden" id="idhidHanneiKinmuKubunRest_<%=xIdx%>"    value="<%= xAutoSetKinmuRest %>">
	<input type="hidden" id="idhidButtonFlag_<%=xIdx%>"    name="hidButtonFlag"    value="<%= xButtonFlag %>">
	<input type="hidden" id="idhidClickDate_<%=xIdx%>"     name="hidClickDate"     value="<%= apstrMeisaiData(P_CON_DATA_DATE, xIdx) %>">
	<input type="hidden" id="idhidKinmuKubun_<%=xIdx%>"    name="hidKinmuKubun"    value="<%= xKinmuKubun %>">
	<input type="hidden" id="idhidShukkinOKFlag_<%=xIdx%>" name="hidShukkinOKFlag" value="<%= apstrMeisaiData(P_CON_DATA_SHUKKIN_OK, xIdx) %>">
	<input type="hidden" id="idhidChangeEnabled_<%=xIdx%>" value="<%= apstrMeisaiData(P_CON_DATA_CHANGE_ENABLE, xIdx) %>">

<%	Next%>
</table>

	<input type="hidden" id="idhidMeisaiDataUbound" value="<%= Ubound(apstrMeisaiData, 2) %>">

</form>

<br>

<%
End Sub
%>

<%
Function afGetButtonSRC(vButtonValue, vFlagValue)
'************************************************************************
'*  関数名　　　: Function afGetButtonSRC()
'*  機能概要　　: 申請確認データのワーク取得
'*  引数　　　　: vButtonValue : ボタン種類
'*  　　　　　　: vFlagValue   : ボタンフラグ値
'*  戻り値　　　: ボタンのURL
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xReturn

	Select Case CStr(vButtonValue)
		Case P_CON_BTN_REST
			'休
			If CStr(vButtonValue) = CStr(vFlagValue) Then
				xReturn = P_CON_IMG_REST
			Else
				xReturn = P_CON_IMG_REST_DIS
			End If

		Case P_CON_BTN_SHUKKIN
			'出
			If CStr(vButtonValue) = CStr(vFlagValue) Then
				xReturn = P_CON_IMG_SHUKKIN
			Else
				xReturn = P_CON_IMG_SHUKKIN_DIS
			End If

		Case P_CON_BTN_NINNI
			'任意
			If CStr(vButtonValue) = CStr(vFlagValue) Then
				xReturn = P_CON_IMG_NINNI
			Else
				xReturn = P_CON_IMG_NINNI_DIS
			End If

		Case P_CON_BTN_HENKOU
			'変更
			If CStr(vButtonValue) = CStr(vFlagValue) Then
				xReturn = P_CON_IMG_HENKOU
			Else
				xReturn = P_CON_IMG_HENKOU_DIS
			End If
	End Select

	afGetButtonSRC = xReturn

End Function
%>

<%
Function afCheckTimeData(vTimeText1, vTimeText2)
'************************************************************************
'*  関数名　　　: Function afCheckTimeData()
'*  機能概要　　: 時間データの比較処理(<br>が入っている場合を対応)
'*  引数　　　　: vTimeText1 : 比較対象1
'*  　　　　　　: vTimeText2 : 比較対象2
'*  戻り値　　　: True:同じ / False:異なる
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xArray1
Dim xArray2
Dim xReturn
Dim xIdx1
Dim xIdx2
Dim xResult

	xReturn = False

	xArray1 = Split(vTimeText1, "<br>")
	xArray2 = Split(vTimeText2, "<br>")
	
	If Ubound(xArray1) <> Ubound(xArray2) Then
		'配列数が異なる場合は、データ異なる
		xReturn = False
	Else
		xResult = -1
		For xIdx1 = 0 To Ubound(xArray1)
			For xIdx2 = 0 To Ubound(xArray2)
				If xArray2(xIdx2) <> "" Then
					If xArray1(xIdx1) = xArray2(xIdx2) Then
						xResult = xResult + 1
						'一度チェックしたら使用できないようにする
						xArray2(xIdx2) = ""
						Exit For
					End If
				End If
			Next
		Next

		If Ubound(xArray1) = xResult Then
			xReturn = True
		End If
	End If


	afCheckTimeData = xReturn

End Function
%>