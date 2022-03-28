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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : hacchuKakuteiHistory_ajax_search.asp
'*  機能概要    : 発注確定履歴明細表示処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 複数店舗選択時、店舗毎にヘッダを出力 by 末永
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'*              : Rev 17.1.6    No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 22.3.18   No.318 レスポンス改善対応（s-1144） by 川上
'************************************************************************
	'■変数宣言
	Dim apblnFromKakutei
	Dim apstrCreateDate				'作成日時
	Dim apstrServerName				'サーバー名
	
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
	apstrLogName		= apRequestDataMap.GetStr("strLogName")
	apblnFromKakutei	= apRequestDataMap.GetBool("blnFromKakutei")
	apstrCreateDate		= apRequestDataMap.GetStr("strCreateDate")
	apstrServerName		= apRequestDataMap.GetStr("strServerName")
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":apblnFromKakutei=" & (apblnFromKakutei), apblnConst_DebugMode)
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_HacchuKakuteiHistory()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_HacchuKakuteiHistory()
	Case G_CON_RESULT_CODE_NO_DATA
		Response.Clear()
		Call asCreateHtml_HacchuKakuteiHistory_NoData()
	Case Else
		Response.Clear()
		Call asCreateHtml_HacchuKakuteiHistory_Error()
	End Select
	Set apRequestDataMap = Nothing


Sub asMain_HacchuKakuteiHistory()
'************************************************************************
'*  関数名      : Sub asMain_HacchuKakuteiHistory()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 複数店舗選択時、店舗毎にヘッダを出力 by 末永
'*              : Rev 17.1.6    No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xIdx
    Dim objBASP
    Dim xResultCode
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE WHEN [L_仕入先発注_発注手動確定].[ﾕｰｻﾞID] = ? THEN 0 ELSE 1 END AS 他ユーザフラグ"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[ﾕｰｻﾞID]"						'1
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[作成日時]"						'2
	xSql = xSql & ",CASE WHEN ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[宛先表示名称],'') = ''"
	xSql = xSql & " THEN [M_企業].[企業名称] + '　' + [M_店舗].[店舗名称]"
	xSql = xSql & " ELSE [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[宛先表示名称]"
	xSql = xSql & " END AS 納品先名称"											'3
	xSql = xSql & ",[M_仕入先].[仕入先名称]"									'4
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[納品日]"						'5
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[伝票番号]"						'6
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[確定行数]"						'7
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[送信方法区分]"					'8
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[処理ｽﾃｰﾀｽ]"					'9
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[発注元仕入先CD]"				'10
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[発注元受信伝票番号]"			'11
	xSql = xSql & " FROM [L_仕入先発注_発注手動確定] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業].[企業CD] = [L_仕入先発注_発注手動確定].[納品先企業CD]"
	xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗].[企業CD] = [L_仕入先発注_発注手動確定].[納品先企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = [L_仕入先発注_発注手動確定].[納品先店舗CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] WITH(NOLOCK)"
	xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [L_仕入先発注_発注手動確定].[発注先仕入先CD]"
	If apblnFromKakutei Then
		xSql = xSql & " WHERE [L_仕入先発注_発注手動確定].[SESSIONID] = ?"
		xSql = xSql & " AND [L_仕入先発注_発注手動確定].[作成日時] = ?"
		xSql = xSql & " AND [L_仕入先発注_発注手動確定].[サーバー名] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrCreateDate, 19)		'作成日時, varchar(19)
		Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(10)
	Else
		xSql = xSql & " WHERE [L_仕入先発注_発注手動確定].[作成日時] >= Replace(CONVERT(VARCHAR, DATEADD(hour, -24, GETDATE()), 120),'-','/')"
		xSql = xSql & " AND [L_仕入先発注_発注手動確定].[発注元仕入先CD] = ?"
		xSql = xSql & " AND [L_仕入先発注_発注手動確定].[発注元営業所CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 8, 0)	    '営業所CD:Numeric(8, 0)
	End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & " [L_仕入先発注_発注手動確定].[作成日時] DESC"
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[ﾕｰｻﾞID]"
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[サーバー名]"
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[納品先企業CD]"
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[納品先店舗CD]"
	xSql = xSql & ",[L_仕入先発注_発注手動確定].[確定実行順]"
	
    For xIdx = 0 To P_CON_MAX_RETRY_COUNT
		If xIdx > 0 Then
			'数秒待機してリトライ
			Set objBASP = Server.CreateObject("BASP21")
			objBASP.Sleep P_CON_RETRY_SLEEP_TIME
			Set objBASP = Nothing
			Call csOutputLogTxt(0, "asMain_HacchuKakuteiHistory(hacchuKakuteiHistory_ajax_search.asp):リトライ開始[" & xIdx & "]回目", "Error", apstrLogName)
		End If
	    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "asMain_HacchuKakuteiHistory(hacchuKakuteiHistory_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    	Select Case xResultCode
        Case SQL_SUCCESS
            Exit For
        
        Case SQL_DATA_NONE
            Erase aparrRecordTbl
			aplngRecordCnt = 0
			apintResultCode = G_CON_RESULT_CODE_NO_DATA
            Exit For

	    Case Else
		   If cfSystemRetryPossible(xResultCode) Then
                'リトライ数オーバーの場合 ⇒ 処理エラー終了
				If xIdx >= P_CON_MAX_RETRY_COUNT Then
					Call csOutputLogTxt(0, "asMain_HacchuKakuteiHistory(hacchuKakuteiHistory_ajax_search.asp):リトライ可能数オーバー", "Error", apstrLogName)
					apintResultCode = G_CON_RESULT_CODE_NG
					Exit For
				End If
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit For
            End If 
	    End Select 
	Next 

    Set xParameterList = Nothing
	
End Sub


Sub asCreateHtml_HacchuKakuteiHistory()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakuteiHistory()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 複数店舗選択時、店舗毎にヘッダを出力 by 末永
'************************************************************************
	Const IDX_USER_FLG			= 0
	Const IDX_USER_ID			= 1
	Const IDX_CREATE_DATE		= 2
	Const IDX_NOUHIN_SAKI		= 3
	Const IDX_STATUS			= 9
	Dim xRequireReload
	Dim xUserId
	Dim xCreateDate
	Dim xNouhinsaki
	Dim xIdx
	xRequireReload = 0
	If apblnFromKakutei Then
		For xIdx = 0 To aplngRecordCnt - 1
			If CInt(aparrRecordTbl(IDX_STATUS, xIdx)) <= 1 Then
				xRequireReload = 1
				Exit For
			End If
		Next
	End If
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<% If Not(apblnFromKakutei) Then %>
<div id="divPageButtons">
	<table style="width:800px">
		<tr>
			<td class="cell_left">
				表示対象　
				<select onchange="$('#divResult_HacchuKakuteiHistory tr.trOtherUser').toggle(this.value == '0');">
					<option value="0" selected>全ユーザ確定分</option>
					<option value="1">自ユーザ確定分のみ</option>
				</select>
			</td>
			<td class="cell_right">直近の24時間以内に確定された履歴のみを表示しています</td>
		</tr>
	</table>
</div>
<% End If %>
<% If aplngRecordCnt > 0 Then %>
<div id="divResult_HacchuKakuteiHistory" style="margin-top: 5px;">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	xUserId = ""
	xCreateDate = ""
	xNouhinsaki  = ""
	Call asCreateHtml_HacchuKakuteiHistory_TableHeader()
	For xIdx = 0 To aplngRecordCnt - 1
		If xUserId <> CStr(aparrRecordTbl(IDX_USER_ID, xIdx)) Or xCreateDate <> CStr(aparrRecordTbl(IDX_CREATE_DATE, xIdx)) Or xNouhinsaki <> CStr(aparrRecordTbl(IDX_NOUHIN_SAKI, xIdx)) Then
			Call asCreateHtml_HacchuKakuteiHistory_TableFieldBreak1(xIdx)
			xUserId = CStr(aparrRecordTbl(IDX_USER_ID, xIdx))
			xCreateDate = CStr(aparrRecordTbl(IDX_CREATE_DATE, xIdx))
			xNouhinsaki = CStr(aparrRecordTbl(IDX_NOUHIN_SAKI, xIdx))
		End If
		Call asCreateHtml_HacchuKakuteiHistory_TableField(xIdx)
	Next
	%>
	</table>
</div>
<% End If %>
<input type="hidden" id="hidMeisaiSearchResult" value="-1" />
<input type="hidden" id="hidHistoryResult"		value="0" />
<input type="hidden" id="hidCurrentTime"		value="<% = cfFormatDateTime(Now) %>" />
<input type="hidden" id="hidRequireReload"		value="<% = xRequireReload %>" />
<input type="hidden" id="strCreateDate"			value="<% = apstrCreateDate %>" />
<input type="hidden" id="strServerName"			value="<% = apstrServerName %>" />
<%
End Sub


Sub asCreateHtml_HacchuKakuteiHistory_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakuteiHistory_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
<colgroup>
	<col width="*" style="min-width:150px;"><%'仕入先名'%>
	<col width="70px"><%'納品日'%>
	<col width="135px"><%'伝票番号'%>
	<col width="135px"><%'発注元伝票番号'%>
	<col width="70px"><%'確定行数'%>
	<col width="70px"><%'送信方法'%>
	<col width="*" style="min-width:250px;"><%'確定処理結果'%>
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap>仕入先名</td>
	<td class="cell_header cell_center" nowrap>納品日</td>
	<td class="cell_header cell_center" nowrap>伝票番号</td>
	<td class="cell_header cell_center" nowrap>発注元伝票番号</td>
	<td class="cell_header cell_center" nowrap>確定行数</td>
	<td class="cell_header cell_center" nowrap>送信方法</td>
	<td class="cell_header cell_center" nowrap>確定処理結果</td>
</tr>
<%
End Sub

Sub asCreateHtml_HacchuKakuteiHistory_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakuteiHistory_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_USER_FLG			= 0
	Const IDX_SHIIRESAKI_NAME	= 4
	Const IDX_NOUHINBI			= 5
	Const IDX_DENPYO_NO			= 6
	Const IDX_KAKUTEI_NUM		= 7
	Const IDX_SEND_METHOD		= 8
	Const IDX_STATUS			= 9
	Const IDX_MOTO_SHIIRESAKI	= 10
	Const IDX_MOTO_DENPYO_NO	= 11
	Dim xDenpyoNo
	Dim xNouhinBi
	Dim xSendMethod
	xDenpyoNo = cfHtmlEncode(aparrRecordTbl(IDX_DENPYO_NO, vIdx))
	xNouhinBi = cfHtmlEncode(aparrRecordTbl(IDX_NOUHINBI, vIdx))
	xSendMethod = cfTryCInt(aparrRecordTbl(IDX_SEND_METHOD, vIdx), 0)
%>
<tr <% = cfIIf(CInt(aparrRecordTbl(IDX_USER_FLG, vIdx)) = 1, "class=""trOtherUser""", "") %>>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<% = Right(xNouhinBi, 5) %>
	</td>
	<td class="cell_field cell_left" nowrap>
		<% = xDenpyoNo %>
	</td>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_MOTO_DENPYO_NO, vIdx)) %>
	</td>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_KAKUTEI_NUM, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<% = afGetSendMethodName(aparrRecordTbl(IDX_SEND_METHOD, vIdx)) %>
	</td>
	<td class="cell_field cell_left" nowrap>
		<% = afGetStatusName(aparrRecordTbl(IDX_STATUS, vIdx)) %>
		<% If apblnFromKakutei And CInt(aparrRecordTbl(IDX_STATUS, vIdx)) = 99 And xSendMethod = P_CON_SEND_METHOD_CSVDL Then %>
			<span class="forLinkText" onclick="asExecute_DownLoad('<% = xDenpyoNo %>', '<% = xNouhinBi %>');">ダウンロード</span>
		<% End If %>
	</td>
</tr>
<%
End Sub

Function afGetStatusName(ByVal vintStatus)
'************************************************************************
'*  関数名      : Function afGetStatusName()
'*  機能概要    : 処理ｽﾃｰﾀｽの名称を返却する
'*  引数        : ByVal vintStatus : 処理ｽﾃｰﾀｽ
'*  戻り値      : 処理ｽﾃｰﾀｽの名称
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23  No.14_048 国分受発注４次 一部文言変更 by 藤本
'************************************************************************
On Error Resume Next
	afGetStatusName = ""
	Select Case CInt(vintStatus)
	Case 0
		afGetStatusName = "処理待機中"
	Case 1
		afGetStatusName = "<span class='blue'>処理中</span>"
	Case 80
		afGetStatusName = "<span class='red' style='line-height:17px'>定時の自動確定処理が起動したため手動確定をキャンセルしました。<br/>"
		afGetStatusName = afGetStatusName & "発注確定一覧から再度手動確定処理を実施して下さい。<br/>"
		afGetStatusName = afGetStatusName & "※発注確定一覧に表示されない場合は自動確定されているため再処理は不要です</span>"
	Case 81
		afGetStatusName = "<span class='red'>他ユーザにより発注データが更新されたため処理を行いませんでした</span>"
	Case 90
		afGetStatusName = "<span class='red'>確定処理実行前にエラーが発生しました</span>"
	Case 91
		afGetStatusName = "<span class='red'>確定処理実行中にエラーが発生しました</span>"
	Case 92
		afGetStatusName = "<span class='red'>発注書送信中にエラーが発生しました</span>"
	Case 99
		afGetStatusName = "<span class='blue'>確定処理を正常終了しました</span>"
	End Select
End Function

Sub asCreateHtml_HacchuKakuteiHistory_TableFieldBreak1(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakuteiHistory_TableFieldBreak1()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(実行日時でのキーブレーク時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_USER_FLG			= 0
	Const IDX_USER_ID			= 1
	Const IDX_CREATE_DATE		= 2
	Const IDX_NOUHIN_SAKI		= 3
	Dim xText
	xText = ""
	xText = xText & "実行ﾕｰｻﾞ：" & cfHtmlEncode(aparrRecordTbl(IDX_USER_ID, vIdx))
	xText = xText & "　実行日時：" & cfFormatDateTime_NenGatsuHi_HH_MM(CDate(aparrRecordTbl(IDX_CREATE_DATE, vIdx)))
	xText = xText & "　納品先：" & cfHtmlEncode(aparrRecordTbl(IDX_NOUHIN_SAKI, vIdx))
%>
<tr <% = cfIIf(CInt(aparrRecordTbl(IDX_USER_FLG, vIdx)) = 1, "class=""trOtherUser""", "") %>>
	<td class="cell_break_level1 cell_left" nowrap colspan="7"><% = xText %></td>
</tr>
<%
End Sub

Sub asCreateHtml_HacchuKakuteiHistory_NoData()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakuteiHistory_NoData()
'*  機能概要    : データ無しエラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<div style="width:900px; margin-top:50px; margin-bottom:50px;">
	<div class="forMessage" style="text-align:center;"><%= MSG_INF007 %></div>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="-1" />
<input type="hidden" id="hidHistoryResult"		value="<% = apintResultCode %>" />
<input type="hidden" id="hidCurrentTime"		value="<% = cfFormatDateTime(Now) %>" />
<input type="hidden" id="hidRequireReload"		value="0" />
<input type="hidden" id="strCreateDate"			value="<% = apstrCreateDate %>" />
<input type="hidden" id="strServerName"			value="<% = apstrServerName %>" />
<%
End Sub

Sub asCreateHtml_HacchuKakuteiHistory_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakuteiHistory_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult"	value="-1" />
<input type="hidden" id="hidHistoryResult"		value="<% = apintResultCode %>" />
<%	
End Sub
%>
