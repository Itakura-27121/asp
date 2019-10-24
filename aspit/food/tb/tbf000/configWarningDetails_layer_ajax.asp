<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbf000/configWarningDetails.asp"-->
<!--#INCLUDE FILE="../tbf000/configWarningDetails_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : configWarningDetails_layer.asp
'*  機能概要    : レイヤヘッダーのajax処理
'*  備考        : 
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	'■変数宣言
	Dim apintPortal_FcMode			'FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
	Dim apstrPortal_SessionID		'-- ｾｯｼｮﾝID
   '-- 
	Dim objBASP
	Dim apintPatternCD                 'パターンCD
	Dim apintTourokuMethod            '通常登録/複写登録
	Dim apintSettingMethod            '設定条件(基本設定/年度設定)
	Dim apidSetteiYear                '設定条件(年度設定：年度)
	Dim apidCopyMotoYear              '複写元(年度)
	Dim apintNornalSetting            '表示内容(一般設定)
	Dim apintRyugakuSetting           '表示内容(留学生)
	Dim aparrShortSaveData_Nomal()    '明細にセットする配列(一般)
	Dim aparrShortSaveData_Ryugaku()  '明細にセットする配列(留学生)
	Dim apintTourokuFlg               '0:更新、1:新規登録、2:複写登録
	Dim apintStartMonth				  '開始月
	Dim apstrResultMsg
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	apintHenkeiWork     	= cfRequestToCInt("intHenkeiWork",0)
	apstrYearStartDate   	= cfRequestToCStr("strYearStartDate")
	apstrCreateDate	   		= cfRequestToCStr("strCreateDate")
	apintPatternCD	   		= cfRequestToCLng("intPatternCD",-1)
	apintTourokuMethod 		= cfRequestToCInt("intTourokuMethod",P_CON_NORMAL_TOUROKU)
	apintSettingMethod		= cfRequestToCInt("intSettingMethod",P_CON_KIHON_SETTING)
	apidSetteiYear	 		= cfRequestToCInt("idSetteiYear",0)
	apidCopyMotoYear	 	= cfRequestToCInt("idCopyMotoYear",0)
	apintNornalSetting		= cfRequestToCInt("intNornalSetting",0)
	apintRyugakuSetting	 	= cfRequestToCInt("intRyugakuSetting",0)
	apstrPortal_SessionID   = cfRequestToCStr("strPortal_SessionID")
	apintPortal_FcMode   	= cfRequestToCInt("intPortal_FcMode",0)
	apintWarningDetailsSelectFlg   	= cfRequestToCInt("intWarningDetailsSelectFlg",0)
On Error GoTo 0
	apstrResultMsg = ""
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------------
	'明細表示メイン処理
	'--------------------------------------------------------
	apintStartMonth = Cint(Left(apstrYearStartDate, 2))
	If Not(afMain_MeisaiDisp()) Then
		If apstrResultMsg = "" Then
			apstrResultMsg = MSG_ERR001
		End If
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apstrResultMsg = "" Then
		Call asCreateHtml_configWarningDetails_layer()

	Else
		Response.Clear()
		Call asCreateHtml_WorkTimeSearch_Error()
	End If



Function afMain_MeisaiDisp()
'************************************************************************
'*  関数名　　: Function afMain_MeisaiDisp() 
'*  機能概要　: 明細表示メイン処理
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	Dim xintSaveDataResult
	Dim xintKeep_SaveDataResult
	xintKeep_SaveDataResult = 0
	
	afMain_MeisaiDisp = False
	
	
	If apintNornalSetting = 1 Then
	'▼【表示内容：一般設定】
		'--------------------------------------------------------
		'明細表示データ取得
		'--------------------------------------------------------
		If Not(afGetMeisaiDispData(aparrShortSaveData_Nomal, 0, xintSaveDataResult)) Then
			Exit Function
		End If
		If xintSaveDataResult = SQL_DATA_NONE Then xintKeep_SaveDataResult = 1
	End If
	
	If apintRyugakuSetting = 1 Then
	'▼【表示内容：留学設定】
		'--------------------------------------------------------
		'明細表示データ取得
		'--------------------------------------------------------
		If Not(afGetMeisaiDispData(aparrShortSaveData_Ryugaku, 1, xintSaveDataResult)) Then
			Exit Function
		End If
		If xintSaveDataResult = SQL_DATA_NONE Then xintKeep_SaveDataResult = 2
	End If
	
	If Not(apintNornalSetting = 1 And apintRyugakuSetting = 1) And apintTourokuMethod = P_CON_COPY_TOUROKU And xintKeep_SaveDataResult <> 0 Then
	'一般設定と留学生設定両方同時に表示しない & 複写 & 初期値設定
		If xintKeep_SaveDataResult = 1 Then
			apstrResultMsg = P_CON_MSG_COPYMOTO_DATANONE_IPPAN
		Else
			apstrResultMsg = P_CON_MSG_COPYMOTO_DATANONE_RYUGAKU
		End If
		Exit Function
	End If
	
	afMain_MeisaiDisp = True
End Function


Function afGetMeisaiDispData(ByRef rarrShortSaveData, ByVal vRyugakuFlg, ByRef rintSaveDataResult)
'************************************************************************
'*  関数名　　: Function afGetMeisaiDispData() 
'*  機能概要　: 明細表示データ取得
'*  引数　　　: rarrShortSaveData：明細にセットする配列
'*  引数　　　: vRyugakuFlg：0:一般設定、1:留学設定
'*  引数　　　: rintSaveDataResult:SQL_DATA_NONE,SQL_SUCCESS
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	Dim xIdx
	Dim xIdx2
	
	afGetMeisaiDispData = False
	apintTourokuFlg = 0
	'--------------------------------------------------------
	'一時保存データ取得(一般)
	'--------------------------------------------------------
	If Not(afGetSaveData(rarrShortSaveData, rintSaveDataResult,vRyugakuFlg)) Then 
		Exit Function
	End If
		
	If rintSaveDataResult = SQL_DATA_NONE Then
	'▼一時保存データなし
		'--------------------------------------------------------
		'ワーク登録
		'--------------------------------------------------------
		If Not(afInsertWMMonthWorkTime(vRyugakuFlg)) Then 
			Exit Function
		End If
			
		'--------------------------------------------------------
		'一時保存データ取得(一般)
		'--------------------------------------------------------
		If Not(afGetSaveData(rarrShortSaveData, rintSaveDataResult,vRyugakuFlg)) Then 
			Exit Function
		End If
	
	Else
	'▼一時保存データあり

		'削除ﾌﾗｸﾞチェック
		If rarrShortSaveData(6,0) Then
			rintSaveDataResult = SQL_DATA_NONE
			
			If apintTourokuMethod = P_CON_COPY_TOUROKU Then
			'複写
				apstrResultMsg = P_CON_MSG_COPYMOTO_SHORT_DELETE
				Exit Function
			End If

		End If
	End If
		
	If rintSaveDataResult = SQL_DATA_NONE Then
		'新規登録処理
		apintTourokuFlg = 1
		Redim rarrShortSaveData(5,11)
		For xIdx = 0 To 11
			For xIdx2 = 0 To 5
				rarrShortSaveData(xIdx2, xIdx) = 0
			Next
		Next
	End If

	afGetMeisaiDispData = True
End Function



Function afGetSaveData(ByRef rarrShortSaveData, ByRef rintSaveDataResult, ByVal vRyugakuFlg)
'************************************************************************
'*  関数名　　: Function afGetSaveData() 
'*  機能概要　: 一時保存データ取得
'*  引数　　　: rarrShortSaveData：明細に表示する配列
'*            : rintSaveDataResult：検索結果
'*            : vRyugakuFlg：0:一般設定、1:留学設定
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql
Dim xResultCnt

	afGetSaveData = False
	
	xSql = xSql & ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   シフト_社員労働時間"
	xSql = xSql & "   , シフト_PA労働時間"
	xSql = xSql & "   , 勤怠_社員労働時間"
	xSql = xSql & "   , 勤怠_PA労働時間"
	xSql = xSql & "   , 労基限度_社員労働時間"
	xSql = xSql & "   , 労基限度_PA労働時間 "
	xSql = xSql & "   , 削除ﾌﾗｸﾞ "
	xSql = xSql & " FROM"
	xSql = xSql & "   WM_企業年変形月労働時間 "
	xSql = xSql & " WHERE"
	xSql = xSql & "   SESSIONID = " & Session.sessionid
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "   AND 企業CD = " &  Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "   AND 変形詳細ﾊﾟﾀｰﾝCD = " & apintPatternCD
	
	
	If apintSettingMethod = P_CON_KIHON_SETTING Then 
 		 apidSetteiYear = 0
 	End If
 	
  If apintTourokuMethod = P_CON_NORMAL_TOUROKU Then
  '◆通常登録時 
	xSql = xSql & "   AND 年度 = " & apidSetteiYear
  Else
  '◆複写登録時 
	  xSql = xSql & " AND 年度 = " & apidCopyMotoYear
  End If

  xSql = xSql & "     AND 留学生ﾌﾗｸﾞ = " & vRyugakuFlg 
  xSql = xSql & " ORDER BY 留学生ﾌﾗｸﾞ"
  xSql = xSql & "         ,CASE WHEN 月 < " & apintStartMonth & " THEN 月+12 ELSE 月 END "

	Select Case cfMkArraySearchData(xSql, xResultCnt, rarrShortSaveData, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSaveData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		Exit Function
	Case SQL_DATA_NONE
		rintSaveDataResult = SQL_DATA_NONE
	Case Else
		'データ取得
		rintSaveDataResult = SQL_SUCCESS
	End Select
	
	afGetSaveData = True
	
End Function

Function afInsertWMMonthWorkTime(ByVal vRyugakuFlg)
'************************************************************************
'*  関数名　　: Function afInsertWMMonthWorkTime() 
'*  機能概要　: ワーク作成
'*  引数　　　: vRyugakuFlg:0:一般設定、1:留学設定
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql
Dim xResultCnt

	afInsertWMMonthWorkTime = False
	
	xSql = xSql & ""
	xSql = xSql & " INSERT INTO WM_企業年変形月労働時間 "
	xSql = xSql & "        ( "
	xSql = xSql & " 		SESSIONID"
	xSql = xSql & " 		,作成日時"
	xSql = xSql & " 		,サーバー名"
	xSql = xSql & " 		,企業CD"
	xSql = xSql & " 		,変形詳細ﾊﾟﾀｰﾝCD"
	xSql = xSql & " 		,年度"
	xSql = xSql & " 		,月"
	xSql = xSql & " 		,留学生ﾌﾗｸﾞ"
	xSql = xSql & " 		,シフト_社員労働時間"
	xSql = xSql & " 		,シフト_PA労働時間"
	xSql = xSql & " 		,勤怠_社員労働時間"
	xSql = xSql & " 		,勤怠_PA労働時間"
	xSql = xSql & " 		,労基限度_社員労働時間"
	xSql = xSql & " 		,労基限度_PA労働時間"
	xSql = xSql & " 		,削除ﾌﾗｸﾞ"
	xSql = xSql & "         ) "
	xSql = xSql & " SELECT "
	xSql = xSql & " 	" & Session.sessionid
	xSql = xSql & " 	    , '" & apstrCreateDate & "'"
	xSql = xSql & " 		, '" & cfGetServerName() &"'"
	xSql = xSql & " 		,企業CD"
	xSql = xSql & " 		,変形詳細ﾊﾟﾀｰﾝCD"
	xSql = xSql & " 		,年度"
	xSql = xSql & " 		,月"
	xSql = xSql & " 		,留学生ﾌﾗｸﾞ"
	xSql = xSql & " 		,シフト_社員労働時間"
	xSql = xSql & " 		,シフト_PA労働時間"
	xSql = xSql & " 		,勤怠_社員労働時間"
	xSql = xSql & " 		,勤怠_PA労働時間"
	xSql = xSql & " 		,労基限度_社員労働時間"
	xSql = xSql & " 		,労基限度_PA労働時間"
	xSql = xSql & " 		,0"
	xSql = xSql & " FROM M_企業年変形月労働時間 "
	xSql = xSql & " WHERE"
	xSql = xSql & "       企業CD = " &  Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "   AND 変形詳細ﾊﾟﾀｰﾝCD = " & apintPatternCD
	
	If apintSettingMethod = P_CON_KIHON_SETTING Then 
 		 apidSetteiYear = 0
 	End If
 	
	If apintTourokuMethod = P_CON_NORMAL_TOUROKU Then
	'◆通常登録時 
		xSql = xSql & " AND 年度 = " & apidSetteiYear
	Else
	'◆複写登録時 
		xSql = xSql & " AND 年度 = " & apidCopyMotoYear
	End If
	xSql = xSql & "     AND 留学生ﾌﾗｸﾞ = " & vRyugakuFlg 

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentRegist.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPortal_SessionID)
		Exit Function
	End If
	
	afInsertWMMonthWorkTime = True
	
End Function
%>
		
<%
Sub asCreateHtml_configWarningDetails_layer()
'************************************************************************
'*  レイヤHTML
'************************************************************************
	Dim xStr
	Dim xIdx
	Dim xIdx2
	Dim xMaxlength
	Dim xValue1
	Dim xValue2
	Dim xCol1
	Dim xCol2
	Dim xMonth
%>
<%
'--------------------------------------------------
' 検索条件表示部
'--------------------------------------------------
%>
<form id="frmWorkTimeSearchMeisai">
	<table style="margin-top:5px;">
		<colgroup>
			<col width="20%">
			<col width="80%">
		</colgroup>
		<tr>
			<td class="cell_header">
				<%If apidSetteiYear = "0" Then%>
					基本設定
				<%Else%>
					<% = apidSetteiYear%>年度
				<%End If%>
			<td>
			<td>
				<%If apintWarningDetailsSelectFlg <> "1" Then%>
					<img class="img_button img_right" alt="入力リセット" src="<%=G_CON_IMG_BTN_SUB_RESET%>" name="imgResetWorkTimeSearchMeisai">
				<%Else%>
					&nbsp;
				<%End If%>
			<td>
		<tr>
	</table>
	<table class="tbl_radius tbl_border" style="margin-top:5px;width:750px;">
			<colgroup>
				<col width="16%">
				<col width="12%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
			</colgroup>
			<%
			If apintNornalSetting = 1 Then
			'************ 警告詳細設定（一般） ************
			%>
			<tr>
				<td class="cell_header cell_center" colspan="6">警告_シフト_一般</td>
				<td class="cell_header cell_center" colspan="4">警告_勤怠_一般</td>
				<td class="cell_header cell_center" colspan="4">労基限度_勤怠_一般</td>
			</tr>
			<%
			for xIdx = 0 to 11
				xMonth = apintStartMonth + xIdx
				If xMonth > 12 Then xMonth = xMonth - 12 End If%>
				<tr>
					<%If xIdx = 0 Then%>
					<td class="cell_header" rowspan="13">月／労働時間</td>
					<%End If%>
					<td class="cell_header"><%= xMonth %> 月</td>
						<td class="cell_header">社員</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Nomal(0, xIdx) %>
								<input type="hidden" name="txtSyainValue_Shift" id="txtSyainValue_Shift_<%= xIdx %>" value="<%= aparrShortSaveData_Nomal(0, xIdx) %>">
							<%Else%>
								<input type="text" name="txtSyainValue_Shift" id="txtSyainValue_Shift_<%= xIdx %>"
									class="txtNum4 txtValue" maxlength="3" value="<%= aparrShortSaveData_Nomal(0, xIdx) %>">
							<%End If%>
						</td>
						<td class="cell_header">ＰＡ</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Nomal(1, xIdx) %>
								<input type="hidden" name="txtPAValue_Shift" id="txtPAValue_Shift_<%= xIdx %>" value="<%= aparrShortSaveData_Nomal(1, xIdx) %>">
							<%Else%>
								<input type="text" name="txtPAValue_Shift" id="txtPAValue_Shift_<%= xIdx %>"
									class="txtNum4 txtValue" maxlength="3" value="<%= aparrShortSaveData_Nomal(1, xIdx) %>">
							<%End If%>
						</td>
						<td class="cell_header">社員</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Nomal(2, xIdx) %>
								<input type="hidden" name="txtSyainValue_Kintai" id="txtSyainValue_Kintai_<%= xIdx %>" value="<%= aparrShortSaveData_Nomal(2, xIdx) %>">
							<%Else%>
								<input type="text" name="txtSyainValue_Kintai" id="txtSyainValue_Kintai_<%= xIdx %>"
									class="txtNum4 txtValue" maxlength="3" value="<%= aparrShortSaveData_Nomal(2, xIdx) %>">
							<%End If%>
						</td>
						<td class="cell_header">ＰＡ</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Nomal(3, xIdx) %>
								<input type="hidden" name="txtPAValue_Kintai" id="txtPAValue_Kintai_<%= xIdx %>" value="<%= aparrShortSaveData_Nomal(3, xIdx) %>">
							<%Else%>
								<input type="text" name="txtPAValue_Kintai" id="txtPAValue_Kintai_<%= xIdx %>"
									class="txtNum4 txtValue" maxlength="3" value="<%= aparrShortSaveData_Nomal(3, xIdx) %>">
							<%End If%>
						</td>
						<td class="cell_header">社員</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Nomal(4, xIdx) %>
								<input type="hidden" name="txtSyainValue_Rouki" id="txtSyainValue_Rouki_<%= xIdx %>" value="<%= aparrShortSaveData_Nomal(4, xIdx) %>">
							<%Else%>
								<input type="text" name="txtSyainValue_Rouki" id="txtSyainValue_Rouki_<%= xIdx %>"
									class="txtNum4 txtValue" maxlength="3" value="<%= aparrShortSaveData_Nomal(4, xIdx) %>">
							<%End If%>
						</td>
						<td class="cell_header">ＰＡ</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Nomal(5, xIdx) %>
								<input type="hidden" name="txtPAValue_Rouki" id="txtPAValue_Rouki_<%= xIdx %>" value="<%= aparrShortSaveData_Nomal(5, xIdx) %>">
							<%Else%>
								<input type="text" name="txtPAValue_Rouki" id="txtPAValue_Rouki_<%= xIdx %>"
									class="txtNum4 txtValue" maxlength="3" value="<%= aparrShortSaveData_Nomal(5, xIdx) %>">
							<%End If%>
						</td>
				</tr>
			<%
			next
			%>
			<tr>
				<td class="cell_header">合計</td>
					<td class="cell_header">社員</td>
					<td class="cell_field cell_right" nowrap>
						<span id="txtSyainValue_Sum_Shift"></span></td>
					<td class="cell_header">ＰＡ</td>
					<td class="cell_field cell_right" nowrap>
						<span id="txtPAValue_Sum_Shift"></span></td>
					<td class="cell_header">社員</td>
					<td class="cell_field cell_right" nowrap>
						<span id="txtSyainValue_Sum_Kintai"></span></td>
					<td class="cell_header">ＰＡ</td>
					<td class="cell_field cell_right" nowrap>
						<span id="txtPAValue_Sum_Kintai"></span></td>
					<td class="cell_header">社員</td>
					<td class="cell_field cell_right" nowrap>
						<span id="txtSyainValue_Sum_Rouki"></span></td>
					<td class="cell_header">ＰＡ</td>
					<td class="cell_field cell_right" nowrap>
						<span id="txtPAValue_Sum_Rouki"></span></td>
			</tr>
			<%
			End If
			%>
	</table>
	<table class="tbl_radius tbl_border" style="width:750px;">
		<colgroup>
				<col width="16%">
				<col width="12%">
				<col width="24%">
				<col width="24%">
				<col width="24%">
			</colgroup>
			<%
			If apintRyugakuSetting = 1 Then
			'************ 警告詳細設定（留学生） ************
			%>
			<tr>
				<td class="cell_header cell_center" colspan="3">警告_シフト_留学生</td>
				<td class="cell_header cell_center">警告_勤怠_留学生</td>
				<td class="cell_header cell_center">労基限度_勤怠_留学生</td>
			</tr>
			<%
			for xIdx = 0 to  11
				xMonth = apintStartMonth + xIdx
				If xMonth > 12 Then xMonth = xMonth - 12 End If%>
				<tr>
					<%If xIdx = 0 Then%>
					<td class="cell_header" rowspan="13">月／労働時間</td>
					<%End If%>
					<td class="cell_header"><%= xMonth %>月</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Ryugaku(0, xIdx) %>
								<input type="hidden" name="txtRyugakuValue_Shift" id="txtRyugakuValue_Shift_<%= xIdx %>" value="<%= aparrShortSaveData_Ryugaku(0,xIdx) %>">
							<%Else%>
								<input type="text" name="txtRyugakuValue_Shift" id="txtRyugakuValue_Shift_<%= xIdx %>"
									class="txtNum5 txtValue" maxlength="3"  value="<%= aparrShortSaveData_Ryugaku(0,xIdx) %>">
							<%End If%>
						</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Ryugaku(2, xIdx) %>
								<input type="hidden" name="txtRyugakuValue_Kintai" id="txtRyugakuValue_Kintai_<%= xIdx %>" value="<%= aparrShortSaveData_Ryugaku(2,xIdx) %>">
							<%Else%>
								<input type="text" name="txtRyugakuValue_Kintai" id="txtRyugakuValue_Kintai_<%= xIdx %>"
									class="txtNum5 txtValue" maxlength="3"  value="<%= aparrShortSaveData_Ryugaku(2,xIdx) %>">
							<%End If%>
						</td>
						<td class="cell_field cell_right" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= aparrShortSaveData_Ryugaku(4, xIdx) %>
								<input type="hidden" name="txtRyugakuValue_Rouki" id="txtRyugakuValue_Rouki_<%= xIdx %>" value="<%= aparrShortSaveData_Ryugaku(4,xIdx) %>">
							<%Else%>
								<input type="text" name="txtRyugakuValue_Rouki" id="txtRyugakuValue_Rouki_<%= xIdx %>"
									class="txtNum5 txtValue" maxlength="3"  value="<%= aparrShortSaveData_Ryugaku(4,xIdx) %>">
							<%End If%>
						</td>
				</tr>
			<%
			next
			%>
			<tr>
				<td class="cell_header">合計</td>
				<td class="cell_field cell_right" nowrap>
					<span id="txtRyugakuValue_Sum_Shift"></span></td>
				<td class="cell_field cell_right" nowrap>
					<span id="txtRyugakuValue_Sum_Kintai"></span></td>
				<td class="cell_field cell_right" nowrap>
					<span id="txtRyugakuValue_Sum_Rouki"></span></td>
			</tr>
			<%End If%>
		</table>
		
		<table style="margin-top:5px;">
		<colgroup>
			<col width="80%">
			<col width="10%">
			<col width="10%">
		</colgroup>
		<tr>
			<td class="cell_left">
				※月・年間の労働時間の上限は、月／労働時間の設定内容が優先されます。
			</td>
			<td>
				<%If apintTourokuFlg = 0 And apintWarningDetailsSelectFlg <> "1" Then%>
					<img class="img_button img_right" alt="一時削除" name="imgShortDelete" src="<%=G_CON_IMG_BTN_SUB_TEMPDELETE%>">
				<%Else%>
					&nbsp;
				<%End If%>
			</td>
			<td>
				<%If apintWarningDetailsSelectFlg <> "1" Then%>
					<img class="img_button img_right" alt="一時保存" name="imgShortSave" src="<%=G_CON_IMG_BTN_SUB_TEMPSAVE%>">
				<%Else%>
					&nbsp;
				<%End If%>
			</td>
		<tr>
	</table>
	<input type="hidden" id="hidNornalSetting"  value="<%= apintNornalSetting%>">
	<input type="hidden" id="hidRyugakuSetting" value="<%= apintRyugakuSetting%>">
	<input type="hidden" id="hidSetteiYear"     value="<%= apidSetteiYear%>">
	<input type="hidden" id="hidStartMonth"     value="<%= apintStartMonth%>">
	<input type="hidden" id="hidstrResultMsg"	value="" />
</form>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateCheckJavascriptHtml_WorkTime
%>
<%
End Sub

Sub asCreateHtml_WorkTimeSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidstrResultMsg" value="<% = apstrResultMsg %>" />
<%	
End Sub
%>
