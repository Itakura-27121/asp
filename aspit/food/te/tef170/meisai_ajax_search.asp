<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef170/const.asp"-->
<!--#INCLUDE FILE="../tef170/default_vbs.asp" -->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'*  　　　　    : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
	Dim apintResultCode
	Dim apintTenpoLogonFlg			'店舗ログオンかどうか
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintTenpoNum				'現在表示の店舗
	Dim apstrTenpoName				'現在表示の店舗名（店舗ログイン時使用）
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap
	Dim apstrTenpoList				'店舗INDEXリスト
	DIm apstrBushoList				'部署INDEXリスト
	Dim aparrRecordTbl_TenpoMei()	'店舗名配列
	Dim aplngRecordCnt_TenpoCnt		'店舗件数
    Dim aplngBushoKanriTani         '部署管理単位
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 初期化処理
	'--------------------------------------------------------
	apstrTenpoList				= ""
	apstrBushoList				= ""
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintResultCode 			= G_CON_RESULT_CODE_NG
	apstrKitenDay				= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apintFcMode					= apRequestDataMap.GetInt("idSelect_Common_Mode",0)
	If( apstrComType = CON_TENPO )Then		'店舗ログイン時
		apintTenpoNum				= aplngLogonTenpoCd
		apstrTenpoList				= aplngLogonTenpoCd
		apstrBushoList				= apRequestDataMap.GetStr("idBushoSelector")
		apintTenpoLogonFlg			= 1
	ElseIf( apstrSourceId = "" )Then		'検索実行時
		apintTenpoNum				= Split(apRequestDataMap.GetStr("idTenpoSelector"),",")(0)		'店舗リストの先頭のValue値
		apstrTenpoList				= apRequestDataMap.GetStr("idTenpoSelector")
		apstrBushoList				= apRequestDataMap.GetStr("idBushoSelector")
		apintTenpoLogonFlg			= 0
	Else									'再表示時
		apintTenpoNum				= apRequestDataMap.GetInt("idTenpoSelector2", 1)
		apstrTenpoList				= apRequestDataMap.GetStr("hidStrTenpoSelect")
		apstrBushoList				= apRequestDataMap.GetStr("hidStrBushoSelect")
		apintTenpoLogonFlg			= 0
	End If
	
	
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
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiSearch() Then
			Exit Sub
		End If
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WE_曜日別人員F] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xstrBushoList
	
	xstrBushoList = apstrBushoList
	
	afInsertWork_MeisaiSearch = False
	
	For xIdx = 1 to 7
		Set xParameterList = New ParameterList
		'SQL文
		xSql = ""
		xSql = xSql & "INSERT INTO [WE_曜日別人員F] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[サーバー名]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[店舗名称]"
		xSql = xSql & ",[部署CD]"
		xSql = xSql & ",[部署名称]"
		xSql = xSql & ",[曜日]"
		xSql = xSql & ",[時間]"
		xSql = xSql & ",[分]"
		xSql = xSql & ",[必要人数] "
		xSql = xSql & ",[平均売上金額] "
        xSql = xSql & ",[部署表示順] "

		xSql = xSql & ") "
		xSql = xSql & "SELECT"
		xSql = xSql & " ? AS [SESSIONID]"
		xSql = xSql & ",? AS [作成日時]"
		xSql = xSql & ",? AS [サーバー名]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
		xSql = xSql & ",TMP_店舗.[企業CD]"
		xSql = xSql & ",TMP_店舗.[店舗CD]"
		xSql = xSql & ",TMP_店舗.[店舗名称]"
		xSql = xSql & ",TB_部署.[部署CD]"
		xSql = xSql & ",[部署名称]"
		xSql = xSql & ", ? AS 曜日 "
		Call xParameterList.AddNumeric(xIdx, 1 , 0)			'曜日番号, Numeric(1,0)
		xSql = xSql & ",ISNULL([時間],99)"
		xSql = xSql & ",ISNULL([分],99)"
		xSql = xSql & ",ISNULL([必要人数],0) "
		xSql = xSql & ",ISNULL([平均売上金額],0) "
        xSql = xSql & ",CASE "
        xSql = xSql & "   WHEN VM_店舗別勤怠設定.部署管理単位 = 1 "
        xSql = xSql & "   THEN M_店舗部署設定.部署表示順 "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & " END "
		If( apstrComType = CON_TENPO )Then		'店舗ログイン時
			xSql = xSql & " FROM M_店舗 TMP_店舗 "
		Else
			xSql = xSql & " FROM (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId,apintTenpoKbn,apstrKitenDay,aplngLogonKigyoCd,apstrTenpoList,xParameterList) & ") TMP_店舗 "
		End If
		xSql = xSql & " LEFT JOIN M_部署 TB_部署 ON TMP_店舗.企業CD = TB_部署.企業CD "
		xSql = xSql & " LEFT JOIN E_曜日別時間別人員F WK_曜日別時間別人員 "
		xSql = xSql & " ON TMP_店舗.企業CD = WK_曜日別時間別人員.企業CD "
		xSql = xSql & "   AND TMP_店舗.店舗CD = WK_曜日別時間別人員.店舗CD "
		xSql = xSql & "   AND TB_部署.部署CD = WK_曜日別時間別人員.部署CD "
		xSql = xSql & "   AND WK_曜日別時間別人員.時間 = 99 "
		xSql = xSql & "   AND WK_曜日別時間別人員.分 = 99 "
		xSql = xSql & "   AND WK_曜日別時間別人員.曜日 = ? "
		Call xParameterList.AddNumeric(xIdx, 1 , 0)			'曜日番号, Numeric(1,0)
        
        xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 "
        xSql = xSql & " ON TMP_店舗.企業CD = VM_店舗別勤怠設定.企業CD "
        xSql = xSql & "   AND TMP_店舗.店舗CD = VM_店舗別勤怠設定.店舗CD "
        xSql = xSql & " LEFT JOIN M_店舗部署設定 "
        xSql = xSql & " ON TMP_店舗.企業CD = M_店舗部署設定.企業CD "
        xSql = xSql & "   AND TMP_店舗.店舗CD = M_店舗部署設定.店舗CD "
        xSql = xSql & "   AND TB_部署.部署CD = M_店舗部署設定.部署CD "
 

		xSql = xSql & " WHERE TMP_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
		
		If( apstrComType = CON_TENPO )Then		'店舗ログイン時
			xSql = xSql & " AND TMP_店舗.店舗CD = ? "
			Call xParameterList.AddNumeric(apintTenpoNum, 8, 0)		'店舗CD, numeric(8, 0)
		End If

		xSql = xSql & " AND ( "
        xSql = xSql & " CASE "
        xSql = xSql & "   WHEN VM_店舗別勤怠設定.部署管理単位 = 1 "
        xSql = xSql & "   THEN M_店舗部署設定.企業CD "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & " END "
        xSql = xSql & " ) IS NOT NULL "

		'部署の絞り込み
		If( Left(xstrBushoList,1) <> "0" )Then
			xSql = xSql & " AND TB_部署.部署CD IN ( " & xstrBushoList & ")"
		End If
		xSql = xSql & " AND TMP_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		
		Set xParameterList = Nothing
	Next
	
	afInsertWork_MeisaiSearch = True
	
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_search.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vRowNumber)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(1行(7レコード)単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xlngNinzu
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xlngBfrTenpoCd
	Dim xlngBusyoCd
	Dim xIdx
	
	afUpdateWork_Input_Sub = False
	
	For xIdx = 1 to 7  '1週間分
		'曜日をvIdxで判断
		xlngNinzu		= apRequestDataMap.GetLng("strNinzu" & xIdx & "_" & vRowNumber, 0)
		
		xlngBfrTenpoCd		= apRequestDataMap.GetLng("hidBeforeTenpoPageNum", 0)
		xlngBusyoCd			= apRequestDataMap.GetLng("BusyoCd_Row_" & vRowNumber, 0)
		
		Set xParameterList = New ParameterList
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WE_曜日別人員F] SET"
		xSql = xSql & " [必要人数] = ?"
		Call xParameterList.AddNumeric(xlngNinzu, 3, 0)	'必要人数, numeric(3, 0)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(xlngBfrTenpoCd, 8, 0)		'店舗CD, numeric(8, 0)
		xSql = xSql & " AND [曜日] = ? "
		Call xParameterList.AddNumeric(xIdx, 1, 0)				'曜日, numeric(1, 0)
		xSql = xSql & " AND [部署CD] = ? "
		Call xParameterList.AddNumeric(xlngBusyoCd, 8, 0)			'部署CD, numeric(8, 0)
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing
	Next
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文(明細用セレクト内リスト取得)
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & " FROM [WE_曜日別人員F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " ORDER BY [企業CD],[店舗CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt_TenpoCnt, aparrRecordTbl_TenpoMei, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		If( apstrSourceId = "" )Then		'検索実行時
			apintTenpoNum = aparrRecordTbl_TenpoMei(P_CON_IDX_TENPOCD,0)
			apstrTenpoName = aparrRecordTbl_TenpoMei(P_CON_IDX_TENPOMEI,0)
		End If
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " WE_曜日別人員F.[企業CD]"
	xSql = xSql & ",WE_曜日別人員F.[店舗CD]"
	xSql = xSql & ",WE_曜日別人員F.[店舗名称]"
	xSql = xSql & ",WE_曜日別人員F.[部署CD]"
	xSql = xSql & ",WE_曜日別人員F.[部署名称]"
	xSql = xSql & ",WE_曜日別人員F.[曜日]"
	xSql = xSql & ",WE_曜日別人員F.[時間]"
	xSql = xSql & ",WE_曜日別人員F.[分]"
	xSql = xSql & ",WE_曜日別人員F.[必要人数]"
	xSql = xSql & ",WE_曜日別人員F.[平均売上金額]"
	xSql = xSql & " FROM [WE_曜日別人員F] WITH(NOLOCK)"

	xSql = xSql & " WHERE WE_曜日別人員F.[SESSIONID] = ?"
	xSql = xSql & " AND WE_曜日別人員F.[作成日時] = ?"
	xSql = xSql & " AND WE_曜日別人員F.[店舗CD] = ? "
	xSql = xSql & " ORDER BY WE_曜日別人員F.企業CD,WE_曜日別人員F.店舗CD "

    xSql = xSql & " ,WE_曜日別人員F.部署表示順 "

    xSql = xSql & " ,WE_曜日別人員F.部署CD,WE_曜日別人員F.曜日 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(apintTenpoNum, 8, 0)		'店舗CD, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'*  　　　　    : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xBushoCnt			'部署のカウント
	Dim xTmpBushoCd			'部署CDのワーク
	Dim xRecordRowCnt		'何行出力したかのカウント
	
	'部署が何個あるかを調べる
	if( Left(apstrBushoList,1) <> "0" )Then
		xBushoCnt = UBound(Split(apstrBushoList, ","))
	Else
		xBushoCnt = -1
	End If
	
	'apintTenpoNumが０(選択なし)の場合は、先頭の店舗CDに設定
	If( Left(CStr(apintTenpoNum),1) = "0" )Then
		apintTenpoNum = CDbl(aparrRecordTbl_TenpoMei(P_CON_IDX_TENPOCD,0))
	End If

Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons" style="margin-top:10px">
	<table>
	<tr>
		<td width="200px">
			<div><table>
			<tr><td width="100px">
				<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前のページに戻る" title="前のページに戻る"
				 onclick="asReDisplay_MeisaiSearch(this);" />
			</td><td width="100px">
				<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
				 onclick="asReDisplay_MeisaiSearch(this);" />
			</td></tr>
			</table></div>
		</td>
	</tr>
	<tr>
		<td colspan="9">
			<div class="divDescriptionFrame" style="margin-top:0px;margin-bottom:10px;width:450px;">
				<table>
				<tr>
					<td width="120px">店舗名</td>
					<td class="cell_center" width="20px">：</td>
					<td width="215px">
					<%	If( apstrComType <> CON_TENPO )Then %>
						<select id="idTenpoSelector2" name="selTenpo" class="sel_100per" onchange="asReDisplay_MeisaiSearch(this);">
							<% Call csMakeTblList(aparrRecordTbl_TenpoMei,aplngRecordCnt_TenpoCnt,P_CON_IDX_TENPOCD,P_CON_IDX_TENPOMEI,apintTenpoNum) %>
						</select>
					<% Else %>
						<% = apstrTenpoName %>
					<% End If %>
					</td>
				</tr>
				<tr>
					<td width="120px">部署名</td>
					<td class="cell_center" width="20px">：</td>
					<td width="215px">
					<% If( xBushoCnt = -1 )Then %>
						選択無し
					<% ElseIf( xBushoCnt = 0 )Then %>
						<% = aparrRecordTbl(P_CON_IDX_BUSHOMEI,0) %>
					<% Else %>
						<% =  aparrRecordTbl(P_CON_IDX_BUSHOMEI,0) %>　　ほか<% = xBushoCnt %>件
					<% End If %>
					</td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		xIdx = 0
		xRecordRowCnt = 0
		Do Until (aplngRecordCnt <= xIdx )
			Call asCreateHtml_MeisaiSearch_TableField(xIdx,xRecordRowCnt)
			xRecordRowCnt = xRecordRowCnt + 1
			xIdx = xIdx + 7
		Loop
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = xRecordRowCnt %>" />
<input type="hidden" id="hidBeforeTenpoPageNum"		value="<% = apintTenpoNum %>" />
<input type="hidden" id="hidStrTenpoSelect"		value="<% = apstrTenpoList %>" />
<input type="hidden" id="hidStrBushoSelect"		value="<% = apstrBushoList %>" />
<input type="hidden" id="hidTenpoFlg"			value="<% = apintTenpoLogonFlg %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'*  　　　　    : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>
<tr>
	<td width="220px" class="cell_header cell_center" nowrap>部署名</td>
	<td width="60px" class="cell_header cell_center" nowrap>月</td>
	<td width="60px" class="cell_header cell_center" nowrap>火</td>
	<td width="60px" class="cell_header cell_center" nowrap>水</td>
	<td width="60px" class="cell_header cell_center" nowrap>木</td>
	<td width="60px" class="cell_header cell_center" nowrap>金</td>
	<td width="60px" class="cell_header cell_center" nowrap>土</td>
	<td width="60px" class="cell_header cell_center" nowrap>日</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx, ByVal xRecordRowCnt)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : 配列全体インデックス
'*				: 		xRecordRowCnt : 表示店舗内インデックス
'*  備考        : vidx:日   vIdx+1:月   ～～  vIdx+6：土
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
<tr>
	<td class="cell_field cell_center" nowrap>
		<% = aparrRecordTbl(P_CON_IDX_BUSHOMEI,vIdx) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strNinzu2_<% = xRecordRowCnt %>" class="txtNum3 JinninInput" maxlength="3"
		 value="<% = aparrRecordTbl(P_CON_IDX_NINZU,vIdx+1) %>" onblur="asjTxtItemOnBlur(this);"/>
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strNinzu3_<% = xRecordRowCnt %>" class="txtNum3 JinninInput" maxlength="3"
		 value="<% = aparrRecordTbl(P_CON_IDX_NINZU,vIdx+2) %>" onblur="asjTxtItemOnBlur(this);" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strNinzu4_<% = xRecordRowCnt %>" class="txtNum3 JinninInput" maxlength="3"
		 value="<% = aparrRecordTbl(P_CON_IDX_NINZU,vIdx+3) %>" onblur="asjTxtItemOnBlur(this);" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strNinzu5_<% = xRecordRowCnt %>" class="txtNum3 JinninInput" maxlength="3"
		 value="<% = aparrRecordTbl(P_CON_IDX_NINZU,vIdx+4) %>" onblur="asjTxtItemOnBlur(this);" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strNinzu6_<% = xRecordRowCnt %>" class="txtNum3 JinninInput" maxlength="3"
		 value="<% = aparrRecordTbl(P_CON_IDX_NINZU,vIdx+5) %>" onblur="asjTxtItemOnBlur(this);" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strNinzu7_<% = xRecordRowCnt %>" class="txtNum3 JinninInput" maxlength="3"
		 value="<% = aparrRecordTbl(P_CON_IDX_NINZU,vIdx+6) %>" onblur="asjTxtItemOnBlur(this);" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strNinzu1_<% = xRecordRowCnt %>" class="txtNum3 JinninInput" maxlength="3"
		 value="<% = aparrRecordTbl(P_CON_IDX_NINZU,vIdx) %>"   onblur="asjTxtItemOnBlur(this);"/>
	</td>
	<input type="hidden" id="BusyoCd_Row_<% = xRecordRowCnt %>" name="BusyoCd_Row_<% = xRecordRowCnt %>" value="<% = aparrRecordTbl(P_CON_IDX_BUSHOCD,vIdx) %>" />
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
