<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<!--#INCLUDE FILE="shukkinList_js.asp"-->
<%
'************************************************************************
'*	ファイル名　: shukkinList.asp
'*  機能概要　　: 出勤者画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*  　　　　　　: Rev 12.8.2 ボタン名称改善＆800×600サイズ対応 by 神田
'*  　　　　　　: Rev 14.5.9 日付切替区分対応 by 樋野
'************************************************************************
%>

<%
	'メイン
	Call asMain


Sub asMain()


	'エラーCD初期化
	aplngErrorCd = 0

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = P_CON_ERR_DB_ERROR
	Else
		'データ取得
		Call afGetData_shukkinList()

		'DB接続解除
		Call cfCloseDatabase
	End If

	If aplngErrorCd <> 0 Then
		Call asMakeHtmlError_SukkinList()
		Exit Sub
	End If

	'画面作成
	Call asMakeHtml_shukkinList()
	
	'JavaScript作成
	Call asJavaScript_shukkinList()

End Sub
%>

<%
Function afGetData_shukkinList()
'************************************************************************
'*  関数名　　: Function afGetData_shukkinList()
'*  機能概要　: 出勤者一覧のデータ取得メイン処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*  　　　　　: Rev 14.5.9 日付切替区分対応 by 樋野
'************************************************************************
Dim xData()
Dim xCnt
Dim xIdx
Dim xBackIdx_S
Dim xBackIdx_E
Dim xBackKubun
Dim xIdxArray()
Dim xIdxArrCnt

	afGetData_shukkinList = False

	aplngKigyoCd = Request("hidKigyoCode")
	aplngTenpoCd = Request("hidTenpoCode")
'	apstrToDay   = Request("hidToDay")
	'--------------------------------------------
	'----- 日付関連の取得 -----------------------
	'--------------------------------------------
	'0.サーバー日付を取得
	If Not csGetServerDate(apstrServerDate) Then
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If
	'1.勤怠マスタ取得用企業CDを取得
	If Not cfSetFcKigyoCode(aplngKigyoCd, aplngTenpoCd, apintFcKubun, aplngFcKigyoCd) Then
		'DBｴﾗｰ
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If
	'2.日付切替時間・日付切替区分を取得
	Select Case cfGetKintaiMaster_ChangeoverTime(aplngFcKigyoCd, xCnt, xIdxArray)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_KINTAI_MASTER_NON
			Exit Function
	End Select
	apstrChangeoverTime = xIdxArray(0,0)
	apstrChangeoverKbn  = Cstr(xIdxArray(1,0))
	'3.本日日付を取得
	Select Case  cfGetKintaiToday2(apstrChangeoverTime, apstrChangeoverKbn, apstrToDay)
	    Case SQL_NG         'DBｴﾗｰ
	        aplngErrorCd = P_CON_ERR_DB_ERROR
	        Exit Function
	End Select
	'4.翌日日付を取得
	apstrTomorrowDate = DateAdd("d", 1, apstrToDay)
	apstrTomorrowDate = Format(apstrTomorrowDate,"yyyy/mm/dd")
	'--------------------------------------------

	'●現在の出勤者データを取得 ※並べ替えも含む●●
	Select Case cfGetShukkinListByOrder(aplngKigyoCd, aplngTenpoCd, apstrToDay, "", apstrShukkinListData, apstrShukkinListCnt)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し

		Case SQL_SUCCESS

	End Select


	afGetData_shukkinList = True

End Function
%>

<%
Sub asMakeHtml_shukkinList()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_shukkinList()
'*  機能概要　: 出勤者一覧画面HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xClass
Dim xTableWidth
Dim xOuenText

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PCの場合
		xTableWidth = 100
	Else
	'タブレットの場合
		xTableWidth = 95
	End If
%>

<%'●出勤者タイトル%>
<div id="divShukkinListTitle">
	<img class="left"  src="images/title_shukkinList.gif" width="304px" height="36px">
	<img class="right img_button Transparent" id="imgShukkinListTableSwitchOpen" src="<%= G_CON_IMG_ICON_TREE_OPEN %>"
	 alt="出勤者一覧を非表示にします" onclick="asSwitchShukkinListTableDisplay();">
	<img class="right img_button Transparent img_nodisp" id="imgShukkinListTableSwitchClose" src="<%= G_CON_IMG_ICON_TREE_CLOSE %>"
	 alt="出勤者一覧を表示します" onclick="asSwitchShukkinListTableDisplay();">
</div>

<%'●出勤者テーブル%>
<div style="padding:10px; width:<%=xTableWidth%>%; clear:both;" id="divShukkinListTable">
	<%'項目説明テーブル%>
	<table id="tblShukkinListInfo" style="margin-bottom:5px;">
	<tr>
		<td class="cellTime_field"></td>	<td>勤務中&nbsp;&nbsp;</td>
		<td class="RestNowColor"></td>		<td>休憩中&nbsp;&nbsp;</td>
		<td class="TaikinErrorColor"></td>	<td>退勤/退店済 または 不明</td>
	</tr>
	</table>

	<%'データテーブル%>
	<div class="left">
	<table id="tblShukkinListHeader" width="400px">
	<tr>
		<td class="cell_default cellTime_header cell_center" width="33%">氏名</td>
		<td class="cell_default cellTime_header cell_center" width="15%">出勤</td>
		<td class="cell_default cellTime_header cell_center" width="15%">退勤</td>
		<td class="cell_default cellTime_header cell_center" width="21%">勤務状況</td>
		<td class="cell_default cellTime_header cell_center" width="16%">エラー</td>
	</tr>
	</table>
	</div>
	
	<div id="divScrollShukkinList" class="left" style="overflow-y:auto;">
	<table width="400px">
<%For xIdx = 0 To CInt(apstrShukkinListCnt) - 1

	If CStr(apstrShukkinListData(G_CON_SHUKKIN_LIST_INPUT_TENPO, xIdx)) = CStr(aplngTenpoCd) Then
	'入力店舗のデータのみ表示する

		Select Case CStr(apstrShukkinListData(G_CON_SHUKKIN_LIST_KUBUN, xIdx))
			Case "1"
				xClass = "RestNowColor"
			Case "2"
				xClass = "TaikinErrorColor"
			Case Else
				xClass = "cellTime_field"
		End Select
		
		'氏名に(応援)とつけるかどうか
		xOuenText = ""
		If CStr(apstrShukkinListData(G_CON_SHUKKIN_LIST_OUEN_KUBUN, xIdx)) = "1" Then
			xOuenText = "(応援)"
		End If%>
		<tr>
			<td class="cell_short cell_left   <%= xClass %>" width="33%"><%= apstrShukkinListData(G_CON_SHUKKIN_LIST_SHAIN_NAME, xIdx) %>
				<font color="red"><%=xOuenText%></font></td>
			<td class="cell_short cell_center <%= xClass %>" width="15%"><%= apstrShukkinListData(G_CON_SHUKKIN_LIST_NYUTEN, xIdx) %></td>
			<td class="cell_short cell_center <%= xClass %>" width="15%"><%= apstrShukkinListData(G_CON_SHUKKIN_LIST_TAITEN, xIdx) %></td>
			<td class="cell_short cell_center <%= xClass %>" width="21%"><%= apstrShukkinListData(G_CON_SHUKKIN_LIST_STATUS, xIdx) %></td>
			<td class="cell_short cell_center <%= xClass %>" width="16%">
<%		If CStr(apstrShukkinListData(G_CON_SHUKKIN_LIST_ERROR, xIdx)) = "1" Then%>
				<img src="<%= G_CON_IMG_ICON_CAUTION %>">
<%		End If%>
			</td>
		</tr>
<%	End If
Next%>
	</table>
	</div>
</div>

<div style="height:20px; clear:both;">
</div>
<%
End Sub
%>

<%
Sub asMakeHtmlError_SukkinList()
'************************************************************************
'*  関数名　　: Sub asMakeHtmlError_SukkinList()
'*  機能概要　: 出勤者一覧取得のエラー画面
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<span class="forMessage">
<%= asGetMessage_Error(aplngErrorCd) %>
</span>

<%
End Sub
%>
