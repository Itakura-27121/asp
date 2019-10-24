<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Layer_PrintEstimate_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff220/default_Common.asp"-->
<!--#INCLUDE FILE="../sff220/default_Control.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->

<%
'************************************************************************
'*	ファイル名		: estimate_Layer_PrintEstimate_Ajax.asp
'*	機能概要		: 見積入力：見積書出力レイヤーAjax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■定数(asCreateEstimateLayer_ResultEstimate用)
Const P_CON_MODE_FATAL = 1
Const P_CON_MODE_ERROR = 2
Const P_CON_MODE_WAIT  = 3

'■変数宣言
Dim apintPrintMode				'処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)）
Dim apstrEstimateNo				'見積書番号
Dim apstrWkCreateDate			'ワーク作成日時
Dim apintTemplateId				'テンプレートID
Dim apstrPrintDateTime			'印刷用ワーク作成日時
Dim apstrFileName				'出力ファイル名
Dim apstrDownloadFileName		'ダウンロードファイル名
Dim apstrErrorFileName			'エラーファイル名
Dim apPrintEstimateListTbl()	'出力テンプレートリスト
Dim apPrintEstimateListCnt		'出力テンプレート件数
Dim iWhichRpt

	Call asEstimateLayer_PrintEstimateAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Layer_PrintEstimate_Ajax.asp)")

Sub asEstimateLayer_PrintEstimateAjaxMain()
'************************************************************************
'*	関数名			: Sub asEstimateLayer_PrintEstimateAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xblnFinished
	
	Call asOutputDebugModeLogMessage("asEstimateLayer_PrintEstimateAjaxMain(estimate_Layer_PrintEstimate_Ajax.asp)")
	
	Select Case cfTryCInt(Trim(CStr(Request("intExecType"))), 0)
	Case 1
		'出力処理(バッチの開始)
		If afPrintEstimate(xblnFinished) Then
			If xblnFinished Then
				'出力完了のHTMLを作成
				Call asCreateEstimateLayer_FinishedEstimate()
			Else
				'待ち合わせHTMLを作成
				Call asCreateEstimateLayer_ResultEstimate(P_CON_MODE_WAIT)
			End If
		Else
			'エラーHTMLを作成
			Call asCreateEstimateLayer_ResultEstimate(P_CON_MODE_ERROR)
		End If
	Case 2
		'出力判定処理
		If afWaitPrintEstimate(xblnFinished) Then
			If xblnFinished Then
				'出力完了のHTMLを作成
				Call asCreateEstimateLayer_FinishedEstimate()
			Else
				'待ち合わせHTMLを作成
				Call asCreateEstimateLayer_ResultEstimate(P_CON_MODE_WAIT)
			End If
		Else
			'エラーHTMLを作成
			Call asCreateEstimateLayer_ResultEstimate(P_CON_MODE_ERROR)
		End If
	Case Else
		'初期画面
		If afLoadPrintEstimateData() Then
			'HTMLを作成
			Call asCreateEstimateLayer_PrintEstimate()
		Else
			'致命的エラーのHTMLを作成
			Call asCreateEstimateLayer_ResultEstimate(P_CON_MODE_FATAL)
		End If
	End Select
	
End Sub

Function afLoadPrintEstimateData()
'************************************************************************
'*	関数名			: Function afLoadPrintEstimateData
'*	機能概要		: 見積書出力レイヤー用のデータ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	
	afLoadPrintEstimateData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Call asOutputDebugModeLogMessage("asEstimateLayer_PrintEstimateAjaxMain(estimate_Layer_PrintEstimate_Ajax.asp):Session-Error:" & err.Description)
		Exit Function
	End If
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadPrintEstimateData(estimate_Layer_PrintEstimate_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'出力フォーマットリスト取得処理
	If Not(afGetPrintEstimateList(apPrintEstimateListTbl, apPrintEstimateListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afLoadPrintEstimateData = True
	
End Function

Sub asCreateEstimateLayer_PrintEstimate()
'************************************************************************
'*	関数名			: Sub asCreateEstimateLayer_PrintEstimate
'*	機能概要		: HTML出力処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xIdx
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
%>
<div id="divPrintEstimateLayerMeisai_Message" class="nodisp">
	<table width="90%" height="50px">
	<tr>
		<td width="90%" height="50px" align="center" valign="middle">
			<span id="idPrintEstimateLayerMeisai_Message" class="forMessage">見積書出力中です。しばらくお待ちください。</span>
		</td>
	</tr>
	</table>
</div>
<div id="idPrintEstimateLayerMeisai_main">
	<table width="100%" height="80px;">
	<tr>
		<td class="cell_right" width="25%">
			出力フォーマット
		</td>
		<td class="cell_center" width="*">
			<select name="selTemplateId" id="estimate_Layer_PrintEstimate_Ajax_selTemplateId" style="width:100%;">
				<%	Call csMakeTblList(apPrintEstimateListTbl, apPrintEstimateListCnt, 0, 1, "") %>
			</select>
		</td>
		<td class="cell_left" width="25%">
			<img src="<%= G_CON_IMG_BTN_SUB_OUTPUT %>" alt="出力" class="img_button"
			 onclick="asjPrintEstimate_Start();">
		</td>
	</tr>
	</table>
</div>
<%'パラメータ%>
<input type="hidden" id="estimate_Layer_PrintEstimate_Ajax_Result" value="true" />
<input type="hidden" id="estimate_Layer_PrintEstimate_Ajax_PrintMode" value="<% = Request("intPrintMode") %>" />
<input type="hidden" id="estimate_Layer_PrintEstimate_Ajax_EstimateNo" value="<% = Request("strEstimateNo") %>" />
<input type="hidden" id="estimate_Layer_PrintEstimate_Ajax_WkCreateDate" value="<% = Request("hidWkCreateDate") %>" />
<%
End Sub

Function afPrintEstimate(ByRef rblnFinished)
'************************************************************************
'*	関数名			: Function afPrintEstimate
'*	機能概要		: 出力処理(バッチの開始)
'*	引数			: ByRef rblnFinished :終了判定結果(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: PDFは即座に終了。
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim xPrintFileName
	
	afPrintEstimate = False
	rblnFinished = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Call asOutputDebugModeLogMessage("asEstimateLayer_PrintEstimateAjaxMain(estimate_Layer_PrintEstimate_Ajax.asp):Session-Error:" & err.Description)
		Exit Function
	End If
	
	'POSTされた値を取得
	apintPrintMode		 = cfTryCInt(Trim(CStr(Request("intPrintMode"))), 0)
	apstrEstimateNo		 = cfNullToDefault(Trim(CStr(Request("strEstimateNo"))), "")
	apstrWkCreateDate	 = cfNullToDefault(Trim(CStr(Request("hidWkCreateDate"))), "")
	apintTemplateId		 = cfTryCInt(Trim(CStr(Request("intTemplateId"))), 0)
	
	Call asOutputDebugModeLogMessage("afPrintEstimate(estimate_Layer_PrintEstimate_Ajax.asp)" & vbCrLf & _
									":apintPrintMode=" & apintPrintMode & ",apstrEstimateNo=" & apstrEstimateNo & _
									",apstrWkCreateDate=" & apstrWkCreateDate & ",apintTemplateId=" & apintTemplateId)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadPrintEstimateData(estimate_Layer_PrintEstimate_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If

	'出力可能件数を判断
	Dim xCheckFlag
	Dim xSaiyoFlg
	xSaiyoFlg = False
	If Not afCheckDownloadMaxCount(apintPrintMode, apstrEstimateNo, apstrWkCreateDate, xSaiyoFlg, xCheckFlag) Then
		Call cfCloseDatabase
		Exit Function
	End If
	If Not xCheckFlag Then
		Call cfCloseDatabase
		Exit Function
	End If

	'出力処理（見積入力、見積検索(見積一覧)、見積検索(商品一覧)）
	If Not(afInsertWorkPrintEstimate(apintPrintMode, apstrEstimateNo, apstrWkCreateDate)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	apstrPrintDateTime = apstrCreateDate
	If Not(afGetPrintFileName(apintTemplateId, xPrintFileName)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	If Mid(xPrintFileName, InstrRev(xPrintFileName, ".") + 1) = "xml" Then
		'PDF出力
		If Not(afOutputPdf(xPrintFileName)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		If (apstrFileName <> "") Then
			'出力完了
			If cfEqDeviceType(G_CON_DEVICE_PC) And apintPrintMode <> 2 Then
				'PCで見積検索(商品一覧)以外の場合発行区分更新
				If Not(afUpdateHakkoKubun(apstrPrintDateTime)) Then
					Call cfCloseDatabase
					Exit Function
				End If
			End If
			rblnFinished = True
		Else
			'apstrMessage = "ReportServer() の実行に失敗しました。レポートを作成できません。<BR>詳細は、サーバーのアプリケーションイベントログを確認してください。"
			apstrMessage = "見積書の作成に失敗しました。"
			Call cfCloseDatabase
			Exit Function
		End If
	Else
		'Excel出力開始
		If Not(afKickCreateExcelExe()) Then
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	Call cfCloseDatabase
	
	afPrintEstimate = True
	
End Function

Function afKickCreateExcelExe()
'************************************************************************
'*	関数名			: Function afKickCreateExcelExe
'*	機能概要		: Excel出力処理実行(外部EXE起動)
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xstrKickDateTime			'キック日時
Dim xExe
Dim xWshShell
	
	afKickCreateExcelExe = False
	
	'ファイルパスを設定
	xstrKickDateTime  = Replace(Replace(Replace(apstrPrintDateTime, " ", ""), "/", ""), ":", "")
	apstrFileName      = apintTemplateId & "_" & xstrKickDateTime & "_" & apstrLogonUserId & ".xls"
	apstrErrorFileName = apintTemplateId & "_" & xstrKickDateTime & "_" & apstrLogonUserId & ".err"
	apstrDownloadFileName = apstrFileName
	
	'バッチ処理EXEを実行
	xExe = cfMakeJavaReportCommand("jp.co.toho.batchrep.sff220.Estimate" _
								 , "sff220Estimate" _
								 , "0" _
								 , apstrSessionId _
								 , apstrCreateDate _
								 , apintTemplateId _
								 , RPT_OUTPUT_PATH & "\" & apstrFileName _
								 , Null)
	
On Error Resume Next
	
	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afKickCreateExcelExe(estimate_Layer_PrintEstimate_Ajax.asp):" & err.Description & "【EXE】" & xExe
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afKickCreateExcelExe = True
	
End Function

Function afOutputPdf(vLayoutFileName)
'************************************************************************
'*	関数名			: Function afOutputPdf
'*	機能概要		: PDF出力処理
'*	引数			: vLayoutFileName : レイアウトファイル名
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xobjSvf		'帳票エンジン
	
	afOutputPdf = False
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = vLayoutFileName
	'データ抽出SQL
	xobjSvf.pSql = afGetSQL_PrintEstimatePdf()
	'出力形式(ページ,日付,時間)
'	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	xobjSvf.SetFormat "0", "0", "0"
	
	'帳票出力処理実行(追加接続用)
	apstrFileName = xobjSvf.Execute2nd()
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	If apblnDebugMode Then
		Call asOutputDebugModeLogMessage("afOutputPdf(estimate_Layer_PrintEstimate_Ajax.asp):" & err.Description & ":apstrFileName=" & apstrFileName & ",iWhichRpt=" & iWhichRpt)
	End If
	
	apstrDownloadFileName = "16_" & Replace(Replace(Replace(apstrPrintDateTime, " ", ""), "/", ""), ":", "") & "_" & apstrLogonUserId & ".pdf"
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	afOutputPdf = True
	
End Function

Function afWaitPrintEstimate(ByRef rblnFinished)
'************************************************************************
'*	関数名			: Function afWaitPrintEstimate
'*	機能概要		: 見積書出力完了判定処理
'*	引数			: ByRef rblnFinished :終了判定結果(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim xFileSystemObject
	
	afWaitPrintEstimate = False
	rblnFinished = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Call asOutputDebugModeLogMessage("asEstimateLayer_PrintEstimateAjaxMain(estimate_Layer_PrintEstimate_Ajax.asp):Session-Error:" & err.Description)
		Exit Function
	End If
	
	'POSTされた値を取得
	apintPrintMode		 = cfTryCInt(Trim(CStr(Request("intPrintMode"))), 0)
	apstrEstimateNo		 = cfNullToDefault(Trim(CStr(Request("strEstimateNo"))), "")
	apstrWkCreateDate	 = cfNullToDefault(Trim(CStr(Request("hidWkCreateDate"))), "")
	apintTemplateId		 = cfTryCInt(Trim(CStr(Request("intTemplateId"))), 0)
	apstrPrintDateTime	 = cfNullToDefault(Trim(CStr(Request("strPrintDateTime"))), "")
	apstrFileName		 = cfNullToDefault(Trim(CStr(Request("strFileName"))), "")
	apstrErrorFileName	 = cfNullToDefault(Trim(CStr(Request("strErrorFileName"))), "")
	apstrDownloadFileName = apstrFileName
	
	Call asOutputDebugModeLogMessage("afWaitPrintEstimate(estimate_Layer_PrintEstimate_Ajax.asp)" & vbCrLf & _
									":apintPrintMode=" & apintPrintMode & ",apstrEstimateNo=" & apstrEstimateNo & _
									",apstrWkCreateDate=" & apstrWkCreateDate & ",apintTemplateId=" & apintTemplateId & _
									",apstrFileName=" & apstrFileName & ",apstrErrorFileName=" & apstrErrorFileName)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadPrintEstimateData(estimate_Layer_PrintEstimate_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'処理終了確認
	Set xFileSystemObject = CreateObject("Scripting.FileSystemObject")
	If (xFileSystemObject.FileExists(RPT_OUTPUT_PATH & "\" & apstrFileName)) Then
		'正常終了
		If cfEqDeviceType(G_CON_DEVICE_PC) And apintPrintMode <> 2 Then
			'PCで見積検索(商品一覧)以外の場合発行区分更新
			If Not(afUpdateHakkoKubun(apstrPrintDateTime)) Then
				Call cfCloseDatabase
				Exit Function
			End If
		End If
		rblnFinished = True
	ElseIf (xFileSystemObject.FileExists(RPT_OUTPUT_PATH & "\" & apstrErrorFileName)) Then
		'エラー終了
		apstrMessage = MSG_ERR001
		apstrDetail = "afWaitPrintEstimate(estimate_Layer_PrintEstimate_Ajax.asp):見積書生成バッチでエラー発生(詳細はバッチログを参照)"
		Call asErrorLogTxt(apstrDetail)
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afWaitPrintEstimate = True
	
End Function


Sub asCreateEstimateLayer_FinishedEstimate()
'************************************************************************
'*	関数名			: Sub asCreateEstimateLayer_FinishedEstimate
'*	機能概要		: 出力完了のHTML出力処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_Result"" value=""true"" />"
	Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_Finished"" value=""true"" />"
%>
<form name="frmPrintEstimate" target="<% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "_self", "_blank") %>" method="POST" action="../sff220/file_download.asp">
	<input type="hidden" name="hidFileName" id="estimate_Layer_PrintEstimate_Ajax_Print_FileName" value="<% = apstrFileName %>">
	<input type="hidden" name="hidDownloadFileName" id="estimate_Layer_PrintEstimate_Ajax_Print_DownloadFileName" value="<% = apstrDownloadFileName %>">
</form>
<%
End Sub

Sub asCreateEstimateLayer_ResultEstimate(vintMode)
'************************************************************************
'*	関数名			: Sub asCreateEstimateLayer_ResultEstimate
'*	機能概要		: 結果HTML出力処理
'*	引数			: vintMode:P_CON_MODE_FATAL or P_CON_MODE_ERROR or P_CON_MODE_WAIT
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Select Case vintMode
	Case P_CON_MODE_FATAL
		'初期画面エラー
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_PrintEstimate_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	Case P_CON_MODE_ERROR
		'出力時or判定エラー
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_PrintEstimate_Ajax_Print_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	Case P_CON_MODE_WAIT
		'待ち合わせ要求
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_Result"" value=""true"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_Finished"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_TemplateId"" value=""" & apintTemplateId & """ />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_PrintDateTime"" value=""" & apstrPrintDateTime & """ />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_FileName"" value=""" & apstrFileName & """ />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintEstimate_Ajax_Print_ErrorFileName"" value=""" & apstrErrorFileName & """ />"
	End Select
End Sub
%>
