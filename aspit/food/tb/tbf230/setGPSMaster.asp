<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<!--#INCLUDE FILE="setGPSMaster_js.asp"-->
<%
'************************************************************************
'*	ファイル名　: setGPSMaster.asp
'*  機能概要　　: GPS範囲設定処理(Ajaxにて処理させる)
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
	'メイン
	Call asMain


Sub asMain()


	'エラーメッセージ初期化
	apstrErrorMsg = ""

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		apstrErrorMsg = MSG_ERR001
	Else
		'データ取得
		Call asMain_GPS()

		'DB接続解除
		Call cfCloseDatabase
	End If

	'画面作成
	Call asMakeHtml_GPS()

	'JavaScript作成
	Call asJavaScript_SetGPSMaster()

End Sub
%>

<%
Sub asMain_GPS()
'************************************************************************
'*  関数名　　: Sub asMain_GPS()
'*  機能概要　: GPS範囲設定メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************

	'引継ぎ項目を取得
	aplngKigyoCd = Request("hidKigyoCode")	'企業CD
	aplngTenpoCd = Request("hidTenpoCode")	'店舗CD
	apstrUserId  = Request("hidUserId")		'ﾕｰｻﾞID
	'GPS情報
	apdblNowLatitude  = Request("hidNowLatitude")	'現在の緯度
	apdblNowLongitude = Request("hidNowLongitude")	'現在の経度
	aplngNowAccident  = Request("hidNowAccident")	'現在の誤差
	apdblMasterLatitude  = Request("hidMasterLatitude")	'マスタの緯度
	apdblMasterLongitude = Request("hidMasterLongitude")'マスタの経度
	aplngMasterRange     = Request("hidMasterRange")	'マスタの許可範囲(半径○m)
	'入力情報
	aplngInputGPSRange    = Request("txtGPSRange")		'入力した許可範囲
	apstrInputGPSPassWord = Request("txtGpsPassWord")	'入力したパスワード

	'●現在の緯度・経度が取得できているか●
	If CStr(apdblNowLatitude) = "" Or CStr(apdblNowLongitude) = "" Then
		'緯度・経度どちらかが取得できない場合は、登録できない
		aplngErrorCd = P_CON_ERR_GPS_INFOMATION_NONE
		Exit Sub
	End If

	If CStr(CStr(Request("hidPhase"))) <> "" Then
	'●パスワードのチェック●
		Select Case afCheckGPSPassWord(aplngKigyoCd, aplngTenpoCd, apstrInputGPSPassWord)
			Case SQL_NG
			'DBｴﾗｰ
				aplngErrorCd = P_CON_ERR_DB_ERROR
				Exit Sub
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				aplngErrorCd = P_CON_ERR_PASSWORD_NONE
				Exit Sub
		End Select
	End If

	If CStr(CStr(Request("hidPhase"))) = "1" Then
	'●登録処理●
		If Not cfInsertGPSRangeSet(aplngKigyoCd, aplngTenpoCd, apdblNowLatitude, apdblNowLongitude, _
		                       aplngInputGPSRange, apstrInputGPSPassWord, apstrUserId) Then
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Sub
		End If

		'マスタの値再セット
		apdblMasterLatitude  = apdblNowLatitude		'マスタの緯度
		apdblMasterLongitude = apdblNowLongitude	'マスタの経度
		aplngMasterRange     = aplngInputGPSRange	'マスタの許可範囲(半径○m)

		'登録完了メッセージ
		aplngErrorCd = P_CON_ERR_KOUSHIN

	ElseIf CStr(CStr(Request("hidPhase"))) = "2" Then
	'●削除処理●
		If Not cfDeleteGPSRangeSet(aplngKigyoCd, aplngTenpoCd) Then
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Sub
		End If

		'マスタの値再セット
		apdblMasterLatitude  = ""	'マスタの緯度
		apdblMasterLongitude = ""	'マスタの経度
		aplngMasterRange     = ""	'マスタの許可範囲(半径○m)

		'削除完了メッセージ
		aplngErrorCd = P_CON_ERR_DELETE

	End If

End Sub
%>

<%
Sub asMakeHtml_GPS()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_GPS()
'*  機能概要　: GPS範囲設定画面HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xWidth

	xWidth = "width='80px'"
	If apdblMasterLatitude = "" Then
		xWidth = ""
	End If

	apstrConvertNowLat = afConvertLatLng(apdblNowLatitude)	'現在の緯度(99°99′99″表記)
	apstrConvertNowLng = afConvertLatLng(apdblNowLongitude)	'現在の経度(999°99′99″表記)
	apstrConvertMstLat = afConvertLatLng(apdblMasterLatitude)	'マスタの緯度(99°99′99″表記)
	apstrConvertMstLng = afConvertLatLng(apdblMasterLongitude)	'マスタの経度(999°99′99″表記)
%>

<%'●●タイトル部●●%>
<div class="common_search_div_title">
	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
	<div style="float:left;">GPS許可範囲設定</div>
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button" style="float:right;" onclick="cfClosePopup();">
	<div style="clear:both;">
	</div>
</div>

<form name="frmSubWinGPS">

<%If aplngErrorCd <> 0 And aplngErrorCd <> P_CON_ERR_PASSWORD_NONE Then
'●●メッセージ●●%>
<div class="positionClear" style="position:relative;">
	<div class="forMessage" style="position:absolute; top:80px; width:100%;"><%= asGetMessage_Error(aplngErrorCd) %></div>
</div>

<%Else
'●●登録内容●●%>
<div class="divSubWindowMeisai">
	<table width="100%">
	<tr>
		<td class="cellTime_header">緯度</td>
		<td class="cellTime_field">
			<table><tr>
			<td class="colorBlack" <%=xWidth%>><%=apstrConvertMstLat%></td>
			<td class="colorRed">現在：<%=apstrConvertNowLat%></td>
			</tr></table>
		</td>
	</tr>
	<tr>
		<td class="cellTime_header">経度</td>
		<td class="cellTime_field">
			<table><tr>
			<td class="colorBlack" <%=xWidth%>><%=apstrConvertMstLng%></td>
			<td class="colorRed">現在：<%=apstrConvertNowLng%></td>
			</tr></table>
		</td>
	</tr>
	<tr>
		<td class="cellTime_header">許可範囲</td>
		<td class="cellTime_field">
			半径<input class="txtNum8" type="textbox" name="txtGPSRange" maxlength="8" value="<%=aplngMasterRange%>">ｍ
			&nbsp;&nbsp;<font color="red">現在：誤差<%= aplngNowAccident %>ｍ</font>
		</td>
	</tr>
	<tr>
		<td class="cellTime_header_search pointer" onclick="asOpenPassWordWindow_GPS();">パスワード</td>
		<td class="cellTime_field">
			<input type="password" name="txtGpsPassWord" maxlength="8">
		</td>
	</tr>
	<tr>
		<td colspan="2">
<%	If aplngErrorCd <> 0 Then
	'●メッセージ●%>
			<span class="forMessage left"><%= asGetMessage_Error(aplngErrorCd) %></span>
<%	End If%>
			<br>
			<img src="<%=G_CON_IMG_BTN_SUB_SAVE%>"   id="imgSubGPS_Save"   class="img_button right" onclick="asSetGPS_Save();">
			<img src="<%=G_CON_IMG_BTN_SUB_DELETE%>" id="imgSubGPS_Delete" class="img_button right" onclick="asSetGPS_Delete();">
		</td>
	</tr>
	</table>
</div>

<%End If%>

	<input type="hidden" name="hidKigyoCode" value="<%= aplngKigyoCd %>">	<%'企業CD%>
	<input type="hidden" name="hidTenpoCode" value="<%= aplngTenpoCd %>">	<%'店舗CD%>
	<input type="hidden" name="hidUserId"    value="<%= apstrUserId %>">	<%'ﾕｰｻﾞCD%>
	<input type="hidden" name="hidGPSMasterLatitude"  value="<%= apdblMasterLatitude %>">	<%'マスタの緯度%>
	<input type="hidden" name="hidGPSMasterLongitude" value="<%= apdblMasterLongitude %>">	<%'マスタの経度%>
	<input type="hidden" name="hidGPSMasterRange"     value="<%= aplngMasterRange %>">		<%'マスタの許可範囲(半径○m)%>
	<input type="hidden" name="hidPhase"><%'実行フェーズ%>

</form>

<%
End Sub
%>

<%
Function afConvertLatLng(vValue)
'************************************************************************
'*  関数名　　: Function afConvertLatLng()
'*  機能概要　: 緯度・経度の度→○度○分○秒に変換
'*  引数　　　: 変換前の値
'*  戻り値　　: 変換後の値
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xTemp
Dim xDegree
Dim xMinute
Dim xSecond
Dim xReturn

	If CStr(vValue) = "" Then
		xReturn = ""
	Else
		xDegree = Fix(vValue)	'度
		xTemp   = (vValue - Fix(vValue))*60	'小数部分×60
		xMinute = Fix(xTemp)	'分
		xTemp   = (xTemp - Fix(xTemp))*60	'小数部分×60
		xSecond = Fix(xTemp)	'秒

		xReturn = xDegree & "°" & xMinute & "′" & xSecond & "″"
	End If

	afConvertLatLng = xReturn

End Function
%>