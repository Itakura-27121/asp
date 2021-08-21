<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="shiftSet_js.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名　: shiftSet.asp
'*  機能概要　　: シフト時間設定画面
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　　: Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*  更新履歴    : Rev 14.10.22 勤怠シフト改善3次 シフトパターン追加対応 by tamura
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim objBASP
Dim aplngRowNumber		'選択行
Dim apintKinmuKbn		'選択勤務区分
Dim apstrDay			'日付
Dim aplngShainCd		'社員CD
Dim apstrShainNm		'氏名
Dim aplngKigyoCd		'企業CD
Dim aplngTenpoCd		'店舗CD
Dim apstrTimeArray		'選択時間配列
Dim apstrShiftTime		'シフト開始時間
Dim apintShiftPatternCd 'シフトパターンCD

Dim aplngKinmuKubunCnt		'勤務区分取得件数
Dim apstrKinmuKubunData()	'勤務区分ﾃﾞｰﾀ
Dim apstrTimeData()			'選択時間配列

Dim apstrOtherKinmuKubun	'他店・他部署の勤務区分

	'メイン
	Call asMain()
	
	'DB接続解除
	Call cfCloseDatabase()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: シフト時間設定画面メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  更新履歴  : Rev 14.10.22 勤怠シフト改善3次 シフトパターン追加対応 by tamura
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSelTenpo
Dim xSelBusho

	'セッションチェック
	If Not cfSessionCheck_t Then Exit Sub

	'DB接続
	If Not(cfConnectDatabase()) Then
		aplngErrorCd = 99
		Exit Sub
	End If

	'Request値を取得
	Set objBASP = Server.CreateObject("BASP21")
	aplngRowNumber = Request("RowNumber")
	apintKinmuKbn  = Request("hidKinmuKubun")
	apstrDay       = Request("hidDay")
	aplngShainCd   = Request("hidSyaiCd")
	apstrShainNm   = objBASP.Base64( Request("hidSyainNm") , 5)
	aplngKigyoCd   = Request("hidKigyo")
	aplngTenpoCd   = Request("hidTenpo")
	apstrTimeArray = Split(Request("hidcel"),",")
	apstrShiftTime = Request("hidShiftTime")
	xSelTenpo      = CStr(Request("selTenpo"))
	xSelBusho      = CStr(Request("selBusyo"))
	apintShiftPatternCd = Request("hidShiftPatternCd")
	Set objBASP = Nothing

    If CStr(aplngShainCd) <> "" Then
    	aplngNaibuSyainCd = 0 
        '(検索条件の)表示用社員CDから社員CDを取得
        If Not cfGetNaibuShainCD(aplngKigyoCd, aplngShainCd, aplngNaibuSyainCd) Then 
        	Call asMakeHtml_Error(99)
        	Exit Sub 
        End if
        '内部用社員CD取得できなかった場合のチェック
        if clng(aplngNaibuSyainCd) = 0 then
        	Call asMakeHtml_Error(11)
        	Exit Sub
        end if
    End If

	'勤務区分ﾃﾞｰﾀを取得
	If Not afGetKinmuKubun(aplngKigyoCd, aplngNaibuSyainCd, apstrDay) Then Exit Sub

	'他店・他部署ﾃﾞｰﾀが存在するかチェック
	If Not afGetOtherData(aplngKigyoCd, aplngNaibuSyainCd, apstrDay, xSelTenpo, xSelBusho, apstrOtherKinmuKubun) Then Exit Sub

	'開始終了時間を取得
	Call asSetShiftTimeData()
	
	'画面作成HTML
	Call asMakeHtml_ShiftSet()

	'JavaScript作成
	Call asJavaScript_shiftSet()
	
End Sub
%>

<%
Function afGetKinmuKubun(vKigyoCd, vShainCd, vDate)
'************************************************************************
'*  関数名　　: Function afGetKinmuKubun() 
'*  機能概要　: 勤務区分データを取得
'*  引数　　　: vKigyoCd : 企業CD
'*  　　　　　: vShainCd : 社員CD
'*  　　　　　: vDate    : 年月日
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 12.9.14  全ての勤務区分を取得、所属店舗の店舗CDで取得するよう修正 by 神田
'************************************************************************
Dim xSql

	afGetKinmuKubun = False

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN 種別 = 0 "
	xSql = xSql & "             THEN 'I' + CONVERT(VARCHAR,区分) "	'出勤(IN)
	xSql = xSql & "             ELSE 'O' + CONVERT(VARCHAR,区分) "	'休暇(OUT)
	xSql = xSql & "         END AS 勤務区分 "
	xSql = xSql & "      , 名称 "
	xSql = xSql & "   FROM VM_勤怠基本勤務区分設定 "
	xSql = xSql & "  INNER JOIN M_社員 "
	xSql = xSql & "     ON VM_勤怠基本勤務区分設定.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.店舗CD = CASE WHEN 新店舗開始日 <= '" & CStr(vDate) & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "  WHERE VM_勤怠基本勤務区分設定.企業CD = " & CLng(vKigyoCd)
	xSql = xSql & "    AND M_社員.社員CD = " & CLng(vShainCd)
	xSql = xSql & "  ORDER BY 区分 "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngKinmuKubunCnt,apstrKinmuKubunData,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetKinmuKubun(shiftSet.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
	End Select

	afGetKinmuKubun = True

End Function
%>

<%
Sub asSetShiftTimeData
'************************************************************************
'*  関数名　　: Sub asSetShiftTimeData() 
'*  機能概要　: シフト時間開始・終了を取得
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xRow

	'時間をセット
	Call asSetTimeData(apstrTimeArray , apstrShiftTime , apstrTimeData)

	'最後に入力可能textboxを追加
	xRow = cfArrayCount(apstrTimeData,2)
	
	ReDim Preserve apstrTimeData(P_CON_TIME_MAX,xRow)
	apstrTimeData(P_CON_TIME_START,xRow) = ""					'出勤時間
	apstrTimeData(P_CON_TIME_END,xRow)   = ""					'退勤時間
	apstrTimeData(P_CON_TIME_OUEN,xRow)  = P_CON_FLG_JIBUSHO	'応援ﾌﾗｸﾞ

End Sub
%>

<%
Sub asMakeHtml_ShiftSet()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_ShiftSet()
'*  機能概要　: シフト時間設定画面の作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  更新履歴  : Rev 14.10.22 シフトパターン追加 by tamura
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xIdx
%>
<form name="frmShiftSet">

	<div class="common_search_div_title" style="width:350px;">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">シフト時間設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>

<div id="divShiftSetMeisai" style="width:350px;">
	<%'ボタン%>
	<table style="width:100%;margin-top:10px; margin-bottom:5px;">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button" />
		</td></tr>
	</table>

	<table class="tbl_border" id="idTblShiftSet">

		<tr>
			<td class="cell_header" width="90px;">年月日</td>
			<td class="cell_field" width="250px;"><%= apstrDay %>(<span class="colorWeekday<%= WeekDay(apstrDay) %>"><%= WeekDayName(WeekDay(apstrDay),True) %></span >)</td>
		</tr>
		<tr>
			<td class="cell_header">氏名</td>
			<td class="cell_field">(<%= aplngShainCd %>)<%= apstrShainNm %></td>
		</tr>
		<tr>
			<td class="cell_header">勤務区分</td>
			<td class="cell_field">
				<select name="selKinmuKubun" class="sel_100per" onchange="asChangeSelKinmuKubun();">
					<%Call csMakeList(apstrKinmuKubunData,0,1,apintKinmuKbn,False,aplngKinmuKubunCnt)%>
				</select>
			</td>
			<input type="hidden" name="hidDefaultKinmuKubun" value="<%= apintKinmuKbn %>">
		</tr>
		<tr>
			<td class="cell_header">シフトパターン</td>
			<td class="cell_field">
				<select id="selShiftPattern_JikanSettei" class="sel_100per" onchange="asChangeShiftPattern();">
				</select>
			</td>
			<input type="hidden" id="selShiftPattern_JikanSettei_InitValue"    value="<%=apintShiftPatternCd %>" />
			<input type="hidden" id="selShiftPattern_JikanSettei_InitFlag"     value="true" />
			<input type="hidden" id="selShiftPattern_JikanSettei_FlagNoSelect" value="1" />
		</tr>
		<tr>
			<td class="cell_header" rowspan="<%= Ubound(apstrTimeData,2) + 1 %>" id="idTrShiftSet_TimeHeader">
				シフト時間
				<br>
				<img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" id="imgSubAddtion" alt="追加" class="img_button" onclick="asAddShiftSetTimeText();">
			</td>
<%	For xIdx = 0 To Ubound(apstrTimeData,2)
		If xIdx <> 0 Then%>
		<tr name="trShiftSet_Time">
<%		End If%>
			<td class="cell_field cell_left">
				<span class="ShiftSet_TimeSpan">
<%		If CStr(apstrTimeData(P_CON_TIME_OUEN, xIdx)) = CStr(P_CON_FLG_JIBUSHO) Then
			'Text入力可能%>
				<input type="text" id="txtSetTimeS_<%=xIdx%>" name="txtSetTimeS_<%=xIdx%>" class="txtAlertClass" value="<%= apstrTimeData(P_CON_TIME_START, xIdx) %>"
				 onblur="cfValidateIsTime2(this, 15, 1);afChkStartEndtimeChange(0);" maxlength="5">
				～
				<input type="text" id="txtSetTimeE_<%=xIdx%>" name="txtSetTimeE_<%=xIdx%>" class="txtAlertClass" value="<%= apstrTimeData(P_CON_TIME_END, xIdx) %>"
				 onblur="cfValidateIsTime2(this, 15, 0);afChkStartEndtimeChange(1);" maxlength="5">
<%		Else
			'Text入力不可%>
				<label name="lblSetTimeS"><%= apstrTimeData(P_CON_TIME_START, xIdx) %></label>
				～
				<label name="lblSetTimeE"><%= apstrTimeData(P_CON_TIME_END, xIdx) %></label>
				<input type="hidden" name="hidLblSetTimeExistFlg" value="1">
<%		End If%>
				</span>
			</td>
		</tr>
<%	Next%>
		
	</table>

	<%'ボタン%>
	<div style="width:100%; margin-top:10px; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_SETTEI %>" alt="設定" class="img_right img_button" onclick="asSet_ShiftSetTime(<%= aplngRowNumber %>);">
	</div>

<%'hidden項目%>
	<%'シフト開始時間(勤怠基本マスタ)%>
	<input type="hidden" id="hidShiftStartTime" name="hidShiftStartTime"  value="<%= afTime(apstrShiftTime) %>">
	<input type="hidden" id="idhidOtherKinmuKubun" value="<%= apstrOtherKinmuKubun %>">
	
	<%'テキストorラベル表示のシフト開始終了時間%>
	<%Dim xEndTimeRow
	if Ubound(apstrTimeData,2) = 0 then
		xEndTimeRow = 0
	else
		xEndTimeRow = Ubound(apstrTimeData,2) -1
	end if
	%>
	<input type="hidden" id="hidShiftStartTimeMin_ShiftJikanSettei"  value="<%= apstrTimeData(P_CON_TIME_START, 0) %>">
	<input type="hidden" id="hidShiftEndTimeMax_ShiftJikanSettei"    value="<%= apstrTimeData(P_CON_TIME_END, xEndTimeRow)%>">
	<input type="hidden" id="hidChangeStartEndTime_ShiftJikanSettei">
	<input type="hidden" id="hidShiftPattern_JikanSettei"            value="<%=apintShiftPatternCd %>">
	<input type="hidden" id="hidMainSelSentakuRow_ShiftJikanSettei"  value="<%= aplngRowNumber %>">
</div>

<%
Call asMakeHtml_WaitSecond()
%>

</form>

<%
End Sub
%>