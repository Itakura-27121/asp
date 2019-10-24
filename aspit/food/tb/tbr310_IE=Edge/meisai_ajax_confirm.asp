<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbr310/const.asp"-->
<!--#INCLUDE FILE="../tbr310/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tbr310/common_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_confirm.asp
'*  機能概要    : 確認画面のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrTenpoCD				= apRequestDataMap.GetStr("idTenpoSelector")
	apstrTenpoName				= apRequestDataMap.GetStr("idTenpoSelect_Name")
	apintTenpoNum				= apRequestDataMap.GetInt("idTenpoSelect_Num", 0)
	apintKigyoCD				= apRequestDataMap.GetStr("idKigyoSelector")
	aplngJugyoinCD				= apRequestDataMap.GetStr("txtJyugyoin")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())	'←引数になければ、現在時刻をセット
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apDateHyojiKbn				= apRequestDataMap.GetInt("intDateHyojiKbn", 1)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_MeisaiSearch()

	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
		Exit Sub
	End If

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList_Confirm() Then
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub

Function afGetWorkDataList_Confirm()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Confirm
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList_Confirm = False	
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [SVB_研修者一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	xSql = xSql & " AND [研修完了ﾌﾗｸﾞ] = 1"
	xSql = xSql & " AND [表示区分] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(apDateHyojiKbn, 1, 0)	'表示区分, numeric(1, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList_Confirm(meisai_ajax_confirm.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	
	xParameterList.Clear()

	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"'0
	xSql = xSql & ",[企業名称L]"
	xSql = xSql & ",[企業名称R]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[社員CD]"'5
	xSql = xSql & ",[氏名]"
	xSql = xSql & ",CASE WHEN [社員区分] = 0 "
	xSql = xSql & "      THEN '社'"
	xSql = xSql & "      WHEN [社員区分] = 1 "
	xSql = xSql & "      THEN 'P' "
	xSql = xSql & "      ELSE 'A' "
	xSql = xSql & "      END 社員区分 "
	xSql = xSql & ",[入社日]"
	xSql = xSql & ",[研修期間区分]"
	xSql = xSql & ",[研修在籍期間月日区分]"'10

	xSql = xSql & ",CASE WHEN [研修期間区分] = 0 "
	xSql = xSql & "      THEN CASE WHEN [研修在籍期間月日区分] = 0 "
	xSql = xSql & "                THEN '在籍期間' + CONVERT(varchar,[研修期間]) + 'ヶ月' "
	xSql = xSql & "                ELSE '在籍期間' + CONVERT(varchar,[研修期間]) + '日' END "
	xSql = xSql & "      WHEN [研修期間区分] = 1 "
	xSql = xSql & "      THEN '勤務日数' + CONVERT(varchar,[研修期間]) + '日' "
	xSql = xSql & "      ELSE '勤務時間' + CONVERT(varchar,[研修期間]) + '時間' "
	xSql = xSql & "      END 研修期間 "

	xSql = xSql & ",CASE WHEN [研修完了日] <> '' THEN [研修完了日] ELSE '‐' END [研修完了日] "
	xSql = xSql & ",CASE WHEN [研修完了日実績値] <> '' "
	xSql = xSql & "      THEN  Round([研修完了日実績値],2) "
	xSql = xSql & "      ELSE 0 END 研修完了日実績値 "
	xSql = xSql & ",CASE WHEN [前回出勤日] <> '' THEN [前回出勤日] ELSE '‐' END [前回出勤日] "
	xSql = xSql & ",CASE WHEN [前回出勤日実績値] <> '' "
	xSql = xSql & "      THEN Round([前回出勤日実績値],2) "
	xSql = xSql & "      ELSE 0 END 前回出勤日実績値 "
	xSql = xSql & ",[出力日]"
	xSql = xSql & ",Round([出力時点実績値],2)  出力時点実績値 "
	xSql = xSql & ",[研修完了ﾌﾗｸﾞ]"
	xSql = xSql & ",[選択研修完了日]"
	xSql = xSql & ",[勤怠ｴﾗｰ]"'20
	xSql = xSql & ",[行番号]"
	xSql = xSql & " FROM [SVB_研修者一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ? "
	xSql = xSql & " AND [研修完了ﾌﾗｸﾞ] = 1 "
	xSql = xSql & " AND [表示区分] = ? "
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(apDateHyojiKbn, 1, 0)	'表示区分, numeric(1, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList_Confirm(meisai_ajax_confirm.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList_Confirm = True
	
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xIdx
	Dim xKeepTenpoCD		'店舗CDブレイク判断用店舗CD
	Const P_CON_TENPO_CD	= 3

Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<br>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
		<tr><td  class="cell_header cell_center" nowrap>
				研修完了処理対象人数
			</td>
			<td  class="cell_field cell_center" style="width:80px" nowrap>
				<% = aplngDataCount%>　人
			</td>
		</tr>
	</table>
	<br>
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	xKeepTenpoCD = 0
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			If xKeepTenpoCD <> CLng(aparrRecordTbl(P_CON_TENPO_CD, xIdx)) Then
				Call asCreateHtml_TenpoBreak_TableField(xIdx)
				xKeepTenpoCD = CLng(aparrRecordTbl(P_CON_TENPO_CD, xIdx))
			End If
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiConfirmResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="strSourceId"           value="" />
<%'表示件数セレクトの代わり↓%>
<input type="hidden" id="intMeisaiDisplayCount" value="<% = apintDisplayCount%>">
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
<colgroup>
	<col width="70px"><%'従業員CD%>
	<col width="150px"><%'氏名%>
	<col width="30px"><%'従区%>
	<col width="130px"><%'研修期間設定%>
	<col width="70px"><%'実績値%>
	<col width="120px"><%'研修完了日設定%>
	<col width="100px"><%'研修完了(想定)日%>
</colgroup>
<tr style="height:10px;">
	<td class="cell_header cell_center" nowrap>従業員<br>コード</td>
	<td class="cell_header cell_center" nowrap>氏名</td>
	<td class="cell_header cell_center" nowrap>従<br>区</td>
	<td class="cell_header cell_center" nowrap>研修期間設定</td>
	<td class="cell_header cell_center" nowrap>実績値</td>
	<td class="cell_header cell_center" nowrap>研修完了日設定</td>
	<td class="cell_header cell_center" nowrap>研修完了日<br>(想定日)</td>
</tr>
<%
End Sub

Sub asCreateHtml_TenpoBreak_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TenpoBreak_TableField()
'*  機能概要    : 店舗ブレイク時、表示
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Const P_CON_TENPO_CD	= 3
	Const P_CON_TENPO_NAME	= 4

%>
<tr>
	<td class="cell_break_level1 cell_left" colspan="7" nowrap>
		(<% = cfHtmlEncode(aparrRecordTbl(P_CON_TENPO_CD, vIdx)) %>)　　<% = cfHtmlEncode(aparrRecordTbl(P_CON_TENPO_NAME, vIdx)) %>
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Const P_CON_KIGYO_CD				= 0
	Const P_CON_KIGYO_NAMEL				= 1
	Const P_CON_KIGYO_NAMER				= 2
	Const P_CON_TENPO_CD				= 3
	Const P_CON_TENPO_NAME				= 4
	Const P_CON_SYAIN_CD				= 5
	Const P_CON_SYAIN_NAME				= 6
	Const P_CON_SYAIN_KBN				= 7
	Const P_CON_NYUSYA_DATE				= 8
	Const P_CON_KENSYUKIKAN_KBN			= 9
	Const P_CON_KENSYUZAISEKI_KBN		= 10
	Const P_CON_KENSYUKIKAN				= 11
	Const P_CON_KENSYUEND_DATE			= 12
	Const P_CON_KENSYUEND_JISEKI		= 13
	Const P_CON_ZENKAISYUKIN_DATE		= 14
	Const P_CON_ZENKAISYUKIN_JISEKI		= 15
	Const P_CON_SYUTURYOKU_DATE			= 16
	Const P_CON_SYUTURYOKU_JISEKI		= 17
	Const P_CON_KENSYUEND_FLG			= 18
	Const P_CON_SELECT_KENSYUEND_DATE	= 19
	Const P_CON_KINTAI_ERROR			= 20
	Const P_CON_ROWNUM					= 21
	
	Dim xJisekiTani			'実績値単位
	
	If Cint(aparrRecordTbl(P_CON_KENSYUKIKAN_KBN, vIdx)) = 0 Then
	'在籍期間
		If Cint(aparrRecordTbl(P_CON_KENSYUZAISEKI_KBN, vIdx)) = 0 Then
		'月
			xJisekiTani = "ヶ月"
		Else
		'日
			xJisekiTani = "日"
		End If
	ElseIf Cint(aparrRecordTbl(P_CON_KENSYUKIKAN_KBN, vIdx)) = 0 Then
	'勤怠日数
		xJisekiTani = "日"
	Else
	'勤怠時間
		xJisekiTani = "時間"
	End If

%>
<tr>
	<td class="cell_field cell_right" nowrap>
		<%'従業員コード%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_SYAIN_CD, vIdx)) %>
	</td>
	<td class="cell_field cell_left" nowrap>
		<%'氏名%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_SYAIN_NAME, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'従区%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_SYAIN_KBN, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'研修期間設定%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_KENSYUKIKAN, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'実績値%>
		<%If aparrRecordTbl(P_CON_KENSYUEND_JISEKI, vIdx) <> 0 Then%>
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_KENSYUEND_JISEKI, vIdx)) + xJisekiTani%>
		<%Else%>
			　
		<%End If%>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'研修完了日設定%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_SELECT_KENSYUEND_DATE, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'研修完了日%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_KENSYUEND_DATE, vIdx)) %>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<%'戻るボタンのため、保持%>
<input type="hidden" id="hidMeisaiConfirmResult" value="<% = apintResultCode %>" />
<input type="hidden" id="strWorkCreateDate"		 value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="hidCurrentPage"		 value="<% = apintCurrentPage %>" />
<input type="hidden" id="strSourceId"            value="" />
<%'表示件数セレクトの代わり↓%>
<input type="hidden" id="intMeisaiDisplayCount" value="<% = apintDisplayCount%>">
<%	
End Sub
%>
