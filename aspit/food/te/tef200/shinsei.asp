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

<!--#INCLUDE FILE="shinsei_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: shift_shinsei.asp
'*  機能概要　　　: シフト変更申請設定画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'*                : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*            　　: Rev 23.5.26  V2A9-765 「非同期通信に失敗しました」という表示が出てシフト入力ができない（help-9547） by 松尾
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase


	'HTML作成
	Call asMakeHtml_ShinseiMain()
	'JavaScript作成
	Call asJavaScript_Shinsei()



Sub asMain()

Dim objBASP

	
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
	apstrClickDate  = CStr(Trim(Request("hidClickDate")))
	Set objBASP = Server.CreateObject("BASP21")
	apstrInputComment = CStr(Trim(objBASP.Base64( Request("TxtComment") , 5)))
	Set objBASP = Nothing

    '(検索条件の)表示用社員CDから社員CDを取得
    If Not cfGetNaibuShainCD(aplngKigyoCd, aplngShainCd, apstrNaibuShainCD) Then Exit Sub

	'マスタデータを取得
	If Not afGetShiftMaster() Then Exit Sub

	Select Case apstrPhase
		Case P_CON_PHASE_SHINSEI_INPUT
		'申請データ取得
			If Not afGetKinmuKubunList() Then Exit Sub
			If Not afGetWorkTable() Then Exit Sub

		Case P_CON_PHASE_COMMENT_INPUT
		'コメントデータ取得
			If Not afGetShinseiCommentFromWork() Then Exit Sub
			If Not afGetShinseiCommentFromTable() Then Exit Sub

		Case P_CON_PHASE_SHINSEI_UPDATE
		'申請データ更新処理
			Call asSetShinseiArray()
			If Not afUpdateWork_Shinsei(apstrClickDate, True) Then Exit Sub
			apintErrCd = P_CON_ERR_KOUSHIN

		Case P_CON_PHASE_COMMENT_UPDATE
		'コメントデータ更新処理
			If Not afUpdateWork_Comment() Then Exit Sub
			apintErrCd = P_CON_ERR_KOUSHIN
	End Select



End Sub
%>

<%
Sub asSetShinseiArray()
'************************************************************************
'*  関数名　　　: Sub asSetShinseiArray()
'*  機能概要　　: 申請入力データの配列作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim objBASP
Dim xKinmu
Dim xFlag
Dim xShukkin
Dim xTaikin
Dim xComment
Dim xIdx

	'勤務区分
	xKinmu = CStr(Trim(Request("SelKinmuKubun")))
	'コメント
	Set objBASP = Server.CreateObject("BASP21")
	xComment = CStr(Trim(objBASP.Base64( Request("SelComment") , 5)))
	Set objBASP = Nothing
	'出勤OKﾌﾗｸﾞ
	xFlag = CStr(Trim(Request("hidShukkinOK")))
	'出勤時間・退勤時間
	xShukkin = CStr(Trim(Request("SelShukkinCSV")))
	xTaikin  = CStr(Trim(Request("SelTaikinCSV")))

    '【help-9547暫定対応】調査用ログ出力
    If aplngKigyoCd = "345136" Or aplngKigyoCd = "26084028" Then
        Call csOutputLogTxt(-1, "【調査用】" & "出勤時間CSV：" & xShukkin & " 退勤時間CSV：" & xTaikin, "Error", "tef200_調査用")
    End If

	'配列化
	xShukkin = Split(xShukkin, ",")
	xTaikin  = Split(xTaikin, ",")

	'各データを登録用配列にセット
	Erase apstrUpdateData
	For xIdx = 0 To Ubound(xShukkin)
		ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,xIdx)
		apstrUpdateData(P_CON_UPDATE_KINMU ,xIdx)   = xKinmu
		apstrUpdateData(P_CON_UPDATE_SHUKKIN ,xIdx) = Trim(xShukkin(xIdx))
		apstrUpdateData(P_CON_UPDATE_TAIKIN ,xIdx)  = Trim(xTaikin(xIdx))
		apstrUpdateData(P_CON_UPDATE_COMMENT ,xIdx) = xComment
		apstrUpdateData(P_CON_UPDATE_FLAG ,xIdx)    = xFlag
	Next

End Sub
%>

<%
Sub asMakeHtml_ShinseiMain()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_ShinseiMain()
'*  機能概要　　: シフト変更申請設定画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xTitle

	xTitle = ""
	Select Case apstrPhase
		Case P_CON_PHASE_SHINSEI_INPUT, P_CON_PHASE_SHINSEI_UPDATE
			xTitle = "シフト申請設定"

		Case P_CON_PHASE_COMMENT_INPUT, P_CON_PHASE_COMMENT_UPDATE
			xTitle = "シフト変更コメント設定"

	End Select
%>
<form name="frmShinsei" onsubmit="return false;">

	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;"><%= xTitle %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>

	<br>

	<div id="divShinseiMeisai" style="margin:5px;">
<%	If apintErrCd <> 0 Then
	'エラー画面表示
		Call asMakeErrorHtml()
	Else
	'明細画面表示
		Select Case apstrPhase
			Case P_CON_PHASE_SHINSEI_INPUT
				Call asMakeHtml_Shinsei_Meisai()

			Case P_CON_PHASE_COMMENT_INPUT
				Call afMakeHtml_Comment_Meisai()

		End Select

		'Wait画像
		Call asMakeHtml_WaitSecond()

	End If%>
	</div>

	<%'入力チェックAjax用%>
	<div id="divShiftShinsei_Check"></div>

</form>

<%
End Sub
%>

<%
Sub asMakeHtml_Shinsei_Meisai()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Shinsei_Meisai()
'*  機能概要　　: シフト変更申請設定画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xWidth
Dim xStyle
Dim xDafaultKinmu	'初期表示の勤務区分
Dim xDafaultTime()	'初期表示の時間
Const CON_SHUKKIN = 0
Const CON_TAIKIN  = 1


	'●初期表示させる勤務区分・時間
	Call asMakeShinseiDefaultData(xDafaultKinmu, xDafaultTime)

	'●横幅
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xWidth = "80px"
		xStyle = "padding-top:5px; padding-bottom:5px;"
	Else
		'PC・タブレット
		xWidth = "140px"
		xStyle = ""
	End If
%>
<form name="frmShinsei" onsubmit="return false;">
	<div class="left" style="width:100%; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgSubReset" class="img_button img_right" alt="入力リセット">
	</div>

	<table class="tbl_border left" width="100%" id="idTblShiftSet">
	<colgroup>
		<col width="<%=xWidth%>" nowrap>
		<col width="auto" nowrap>
	</colgroup>
		<tr>
			<td class="cell_header cell_center" nowrap width="<%=xWidth%>">年月日</td>
			<td class="cell_field cell_center"><%= apstrClickDate %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center" nowrap>
				マスタ
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then Response.Write "<br>"%>
				設定情報
			</td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(P_CON_DATA_MASTER_DATA, 0) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center" nowrap>
				シフト
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then Response.Write "<br>"%>
				設定情報
			</td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(P_CON_DATA_SHIFT_DATA, 0) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center" nowrap>勤務区分</td>
			<td class="cell_field cell_left">
				<select id="idSelKinmuKubun">
				<%Call csMakeList(apstrKinmuKubunData ,0 ,1 ,xDafaultKinmu ,False , aplngKinmuKubunCnt)%>
				</select>
			</td>
		</tr>

		<tr>
			<td class="cell_header cell_center" rowspan="<%= Ubound(xDafaultTime, 2) + 1 %>" id="idTrShiftSet_TimeHeader" nowrap>
				出勤時間
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then Response.Write "<br>"%>
				～退勤時間
				<br>
				<img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" id="imgSubAddtion" alt="追加" class="img_button">
			</td>
<%	For xIdx = 0 To Ubound(xDafaultTime, 2)
		If xIdx <> 0 Then%>
		<tr name="trShiftSet_Time">
<%		End If%>
			<td class="cell_field cell_left tdSiftSet" style="<%=xStyle%>">
				<%Call asMakeHtml_HM("idSelShinseiShukkinHour_" & xIdx, "idSelShinseiShukkinMinute_" & xIdx, xDafaultTime(CON_SHUKKIN,xIdx))%>
			<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<br>
			<%Else%>
				<label>～</label>
			<%End If%>
				<%Call asMakeHtml_HM("idSelShinseiTaikinHour_" & xIdx, "idSelShinseiTaikinMinute_" & xIdx, xDafaultTime(CON_TAIKIN,xIdx))%>
			</td>
		</tr>
<%	Next%>
	</table>

<%	If apstrMCommentType <> "1" Then%>
	<table class="tbl_border left" width="100%">
	<colgroup>
		<col width="<%=xWidth%>" nowrap>
		<col width="auto" nowrap>
	</colgroup>
		<tr>
			<td class="cell_header cell_center" nowrap width="<%=xWidth%>">コメント</td>
			<td class="cell_field cell_center">
				<input type="text" class="txt_100per" maxlength="100" id="idSelShinseiComment" value="<%= apstrMeisaiData(P_CON_DATA_SHINSEI_RIYUU,0) %>">
			</td>
		</tr>
	</table>
<%	End If%>


	<%'ボタン%>
	<div style="width:95%; margin-top:10px; margin-bottom:5px;">
		<span class="left forMessage" style="text-align:left;"><br><br>申請内容を確定するには、<br>一覧画面で更新ボタンを押してください。</span>
		<img src="<%= G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" id="imgSubSave" class="img_right img_button">
	</div>


	<%'引継項目%>
	<input type="hidden" id="idhidShinseiClickDate"  value="<%= apstrClickDate %>">
	<input type="hidden" id="idhidShinseiShukkinCSV">
	<input type="hidden" id="idhidShinseiTaikinCSV">
	<input type="hidden" id="idhidShukkinOKFlag"     value="0"><%'※デフォルトは"0"%>
<%	For xIdx = 0 To Ubound(apstrKinmuKubunData, 2)%>
	<input type="hidden" name="hidSubKinmuKubun"   value="<%= apstrKinmuKubunData(0,xIdx) %>">
	<input type="hidden" name="hidSubKinmuShubetu" value="<%= apstrKinmuKubunData(2,xIdx) %>">
<%	Next%>
	<%'入力チェック用%>
	<input type="hidden" id="idhidChangeEnabled" value="<%= CStr(Trim(Request("hidChangeEnabled"))) %>">

</form>

<%
End Sub
%>

<%
Sub afMakeHtml_Comment_Meisai()
'************************************************************************
'*  関数名　　　: Sub afMakeHtml_Comment_Meisai()
'*  機能概要　　: シフト変更申請コメント設定画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xComment

%>
<form name="frmShinsei" onsubmit="return false;">
	<div class="left" style="width:100%; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgSubReset" class="img_button img_right" alt="入力リセット">
	</div>

	<table class="tbl_border" width="100%" style="margin-bottom:10px;">
	<colgroup>
		<col width="70px" nowrap>
		<col width="auto" nowrap>
	</colgroup>
		<tr>
			<td class="cell_header cell_center" nowrap>年月日</td>
			<td class="cell_field cell_left"><%= apstrDateFrom %>～<%= apstrDateTo %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">コメント</td>
			<td class="cell_field">
				<textarea id="idTxtShinseiComment" class="txtAreaClass" maxlength="200" style="width:100%; height:50px;"><%= apstrInputComment %></textarea>
			</td>
		</tr>
	</table>
<%	For xIdx = 0 To aplngCommentCnt -1
		xComment = apstrCommentData(P_CON_COMMENT_TEXT, xIdx)
		xComment = Replace(xComment, vbCrLf, "<br>")
		xComment = Replace(xComment, vbCr, "<br>")
		xComment = Replace(xComment, vbLf, "<br>")%>
	<table class="tbl_border" width="100%" style="margin-bottom:5px;">
	<colgroup>
		<col width="70px" nowrap>
		<col width="auto" nowrap>
	</colgroup>
		<tr>
			<td class="cell_header cell_center" nowrap>年月日</td>
			<td class="cell_field cell_left"><%= apstrCommentData(P_CON_COMMENT_FROM, xIdx) %>～<%= apstrCommentData(P_CON_COMMENT_TO, xIdx) %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center">コメント</td>
			<td class="cell_field"><%= xComment %></td>
		</tr>
	</table>
<%	Next%>

	<%'ボタン%>
	<div style="width:95%; margin-top:10px; margin-bottom:5px;">
		<span class="left forMessage" style="text-align:left;"><br><br>申請内容を確定するには、<br>一覧画面で更新ボタンを押してください。</span>
		<img src="<%= G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" id="imgSubCommentSave" class="img_right img_button">
	</div>
</form>

<%
End Sub
%>

<%
Sub asMakeHtml_HM(vHourIdName, vMinuteIdName, vDefault)
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_HM()
'*  機能概要　　: 時分HTML作成
'*  引数　　　　: vHourIdName   : 時間のID名
'*  　　　　　　: vMinuteIdName : 分のID名
'*  　　　　　　: vHourDefault  : 初期値[hh:mm]
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xIdx
%>
	<select id="<%= vHourIdName %>" class="selNum3" onchange="asAutoSetMinuteFromHour('<%= vHourIdName %>','<%= vMinuteIdName %>')">
		<option value="99" <%If Left(vDefault,2) = "99" Then Response.Write "selected"%>></option>
<%	For xIdx = 0 To 23%>
		<option value="<%= Right("0" & xIdx, 2) %>"
		 <%If Left(vDefault,2) = Right("0" & xIdx, 2) Then Response.Write "selected"%>><%= Right("0" & xIdx, 2) %></option>
<%	Next%>
	</select>
	<label>：</label>
	<select id="<%= vMinuteIdName %>" class="selNum3">
		<option value="99" <%If Right(vDefault,2) = "99" Then Response.Write "selected"%>></option>
		<option value="00" <%If Right(vDefault,2) = "00" Then Response.Write "selected"%>>00</option>
		<option value="15" <%If Right(vDefault,2) = "15" Then Response.Write "selected"%>>15</option>
		<option value="30" <%If Right(vDefault,2) = "30" Then Response.Write "selected"%>>30</option>
		<option value="45" <%If Right(vDefault,2) = "45" Then Response.Write "selected"%>>45</option>
	</select>
<%
End Sub
%>

<%
Sub asMakeHtml_WaitSecond()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_WaitSecond()
'*  機能概要　: Wait画像の作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>
<%'Wait画像%>
<div id="Ajax_divWait_Second" style="position:absolute; top: 50%; left: 45%; display:none;">
	<table>
	<tr>
		<td>
			<table class="tbl_radius tbl_border" align="center">
			<tr>
				<td style="padding:10px; background: white;">
					<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>