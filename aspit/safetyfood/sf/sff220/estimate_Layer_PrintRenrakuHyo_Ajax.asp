<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Layer_PrintRenrakuHyo_Ajax.asp -->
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
'*  ファイル名  : estimate_Layer_PrintRenrakuHyo_Ajax.asp
'*  機能概要    : 見積入力：連絡票出力レイヤーAjax処理のasp
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■定数(asCreateRenrakuHyoLayer_ResultRenrakuHyo用)
Const P_CON_MODE_FATAL = 1
Const P_CON_MODE_ERROR = 2
Const P_CON_MODE_WAIT  = 3
'■定数(テンプレートID)
Const apintTemplateId = 19

'■変数宣言
Dim apintPrintMode				'処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)、3:見積入力(連絡票絞り込みあり)）
Dim apstrEstimateNo				'見積書番号
Dim apstrWkCreateDate			'ワーク作成日時
Dim apstrFileName				'出力ファイル名
Dim apstrErrorFileName			'エラーファイル名

	Call asRenrakuHyoLayer_PrintRenrakuHyoAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Layer_PrintRenrakuHyo_Ajax.asp)")

Sub asRenrakuHyoLayer_PrintRenrakuHyoAjaxMain()
'************************************************************************
'*  関数名      : Sub asRenrakuHyoLayer_PrintRenrakuHyoAjaxMain
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xblnFinished
	
	Call asOutputDebugModeLogMessage("asRenrakuHyoLayer_PrintRenrakuHyoAjaxMain(estimate_Layer_PrintRenrakuHyo_Ajax.asp)")
	
	Select Case cfTryCInt(Trim(CStr(Request("intExecType"))), 0)
	Case 2
		'出力判定処理
		If afWaitPrintRenrakuHyo(xblnFinished) Then
			If xblnFinished Then
				'出力完了のHTMLを作成
				Call asCreateRenrakuHyoLayer_FinishedRenrakuHyo()
			Else
				'待ち合わせHTMLを作成
				Call asCreateRenrakuHyoLayer_ResultRenrakuHyo(P_CON_MODE_WAIT)
			End If
		Else
			'エラーHTMLを作成
			Call asCreateRenrakuHyoLayer_ResultRenrakuHyo(P_CON_MODE_ERROR)
		End If
	Case Else
		'出力処理(バッチの開始)
		If afPrintRenrakuHyo(xblnFinished) Then
			If xblnFinished Then
				'出力完了のHTMLを作成
				Call asCreateRenrakuHyoLayer_FinishedRenrakuHyo()
			Else
				'待ち合わせHTML(初回用)を作成
				Call asCreateRenrakuHyoLayer_PrintRenrakuHyo()
			End If
		Else
			'エラーHTMLを作成
			Call asCreateRenrakuHyoLayer_ResultRenrakuHyo(P_CON_MODE_FATAL)
		End If
	End Select
	
End Sub

Function afPrintRenrakuHyo(ByRef rblnFinished)
'************************************************************************
'*  関数名      : Function afPrintRenrakuHyo
'*  機能概要    : 出力処理(バッチの開始)
'*  引数        : ByRef rblnFinished :終了判定結果(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim xPrintFileName
	
	afPrintRenrakuHyo = False
	rblnFinished = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Call asOutputDebugModeLogMessage("asRenrakuHyoLayer_PrintRenrakuHyoAjaxMain(estimate_Layer_PrintRenrakuHyo_Ajax.asp):Session-Error:" & err.Description)
		Exit Function
	End If
	
	'POSTされた値を取得
	apintPrintMode		 = cfTryCInt(Trim(CStr(Request("intPrintMode"))), 0)
	apstrEstimateNo		 = cfNullToDefault(Trim(CStr(Request("strEstimateNo"))), "")
	apstrWkCreateDate	 = cfNullToDefault(Trim(CStr(Request("hidWkCreateDate"))), "")
	
	Call asOutputDebugModeLogMessage("afPrintRenrakuHyo(estimate_Layer_PrintRenrakuHyo_Ajax.asp)" & vbCrLf & _
									":apintPrintMode=" & apintPrintMode & ",apstrEstimateNo=" & apstrEstimateNo & _
									",apstrWkCreateDate=" & apstrWkCreateDate & ",apintTemplateId=" & apintTemplateId)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadPrintRenrakuHyoData(estimate_Layer_PrintRenrakuHyo_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If

	'出力可能件数を判断
	Dim xCheckFlag
	Dim xSaiyoFlg
	xSaiyoFlg = True
	If Not afCheckDownloadMaxCount(apintPrintMode, apstrEstimateNo, apstrWkCreateDate, xSaiyoFlg, xCheckFlag) Then
		Call cfCloseDatabase
		Exit Function
	End If
	If Not xCheckFlag Then
		Call cfCloseDatabase
		Exit Function
	End If

	'出力処理（見積入力、見積検索(見積一覧)、見積検索(商品一覧)）
	If Not(afInsertWorkPrintRenrakuHyo(apintPrintMode, apstrEstimateNo, apstrWkCreateDate)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	If Not(afGetPrintFileName(apintTemplateId, xPrintFileName)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	'Excel出力開始
	If Not(afKickCreateExcelExe()) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afPrintRenrakuHyo = True
	
End Function

Function afKickCreateExcelExe()
'************************************************************************
'*  関数名      : Function afKickCreateExcelExe
'*  機能概要    : Excel出力処理実行(外部EXE起動)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xstrKickDateTime			'キック日時
Dim xExe
Dim xWshShell
	
	afKickCreateExcelExe = False
	
	'ファイルパスを設定
	xstrKickDateTime  = Replace(Replace(Replace(apstrCreateDate, " ", ""), "/", ""), ":", "")
	apstrFileName      = apintTemplateId & "_" & xstrKickDateTime & "_" & apstrLogonUserId & ".xls"
	apstrErrorFileName = apintTemplateId & "_" & xstrKickDateTime & "_" & apstrLogonUserId & ".err"
	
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
		apstrDetail = "afKickCreateExcelExe(estimate_Layer_PrintRenrakuHyo_Ajax.asp):" & err.Description & "【EXE】" & xExe
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afKickCreateExcelExe = True
	
End Function

Function afWaitPrintRenrakuHyo(ByRef rblnFinished)
'************************************************************************
'*  関数名      : Function afWaitPrintRenrakuHyo
'*  機能概要    : 連絡票出力完了判定処理
'*  引数        : ByRef rblnFinished :終了判定結果(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xFileSystemObject
	
	afWaitPrintRenrakuHyo = False
	rblnFinished = False
	
	'POSTされた値を取得
	apintPrintMode		 = cfTryCInt(Trim(CStr(Request("intPrintMode"))), 0)
	apstrEstimateNo		 = cfNullToDefault(Trim(CStr(Request("strEstimateNo"))), "")
	apstrWkCreateDate	 = cfNullToDefault(Trim(CStr(Request("hidWkCreateDate"))), "")
	apstrFileName		 = cfNullToDefault(Trim(CStr(Request("strFileName"))), "")
	apstrErrorFileName	 = cfNullToDefault(Trim(CStr(Request("strErrorFileName"))), "")
	
	Call asOutputDebugModeLogMessage("afWaitPrintRenrakuHyo(estimate_Layer_PrintRenrakuHyo_Ajax.asp)" & vbCrLf & _
									":apintPrintMode=" & apintPrintMode & ",apstrEstimateNo=" & apstrEstimateNo & _
									",apstrWkCreateDate=" & apstrWkCreateDate & ",apintTemplateId=" & apintTemplateId & _
									",apstrFileName=" & apstrFileName & ",apstrErrorFileName=" & apstrErrorFileName)
	
	'処理終了確認
	Set xFileSystemObject = CreateObject("Scripting.FileSystemObject")
	If (xFileSystemObject.FileExists(RPT_OUTPUT_PATH & "\" & apstrFileName)) Then
		'正常終了
		rblnFinished = True
	ElseIf (xFileSystemObject.FileExists(RPT_OUTPUT_PATH & "\" & apstrErrorFileName)) Then
		'エラー終了
		apstrMessage = MSG_ERR001
		apstrDetail = "afWaitPrintRenrakuHyo(estimate_Layer_PrintRenrakuHyo_Ajax.asp):連絡票生成バッチでエラー発生(詳細はバッチログを参照)"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afWaitPrintRenrakuHyo = True
	
End Function


Sub asCreateRenrakuHyoLayer_FinishedRenrakuHyo()
'************************************************************************
'*  関数名      : Sub asCreateRenrakuHyoLayer_FinishedRenrakuHyo
'*  機能概要    : 出力完了のHTML出力処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Print_Result"" value=""true"" />"
	Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Print_Finished"" value=""true"" />"
%>
<form name="frmPrintRenrakuHyo" target="_self" method="POST" action="../sff220/file_download.asp">
	<input type="hidden" name="hidFileName" id="estimate_Layer_PrintRenrakuHyo_Ajax_Print_FileName" value="<% = apstrFileName %>">
	<input type="hidden" name="hidDownloadFileName" id="estimate_Layer_PrintRenrakuHyo_Ajax_Print_DownloadFileName" value="<% = apstrFileName %>">
</form>
<%
End Sub

Sub asCreateRenrakuHyoLayer_PrintRenrakuHyo()
'************************************************************************
'*  関数名      : Sub asCreateRenrakuHyoLayer_PrintRenrakuHyo
'*  機能概要    : 待ち合わせHTML(初回用)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xIdx
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
%>
<div id="divPrintRenrakuHyoLayerMeisai_Message">
	<table width="90%" height="50px">
	<tr>
		<td width="90%" height="50px" align="center" valign="middle">
			<span id="idPrintRenrakuHyoLayerMeisai_Message" class="forMessage">連絡票出力中です。しばらくお待ちください。</span>
		</td>
	</tr>
	</table>
</div>
<div id="idPrintRenrakuHyoLayerMeisai_main" class="nodisp"></div>
<%'パラメータ%>
<input type="hidden" id="estimate_Layer_PrintRenrakuHyo_Ajax_Result" value="true" />
<input type="hidden" id="estimate_Layer_PrintRenrakuHyo_Ajax_PrintMode" value="<% = Request("intPrintMode") %>" />
<input type="hidden" id="estimate_Layer_PrintRenrakuHyo_Ajax_EstimateNo" value="<% = Request("strEstimateNo") %>" />
<input type="hidden" id="estimate_Layer_PrintRenrakuHyo_Ajax_WkCreateDate" value="<% = Request("hidWkCreateDate") %>" />
<input type="hidden" id="estimate_Layer_PrintRenrakuHyo_Ajax_FileName" value="<% = apstrFileName %>" />
<input type="hidden" id="estimate_Layer_PrintRenrakuHyo_Ajax_ErrorFileName" value="<% = apstrErrorFileName %>" />
<%
End Sub

Sub asCreateRenrakuHyoLayer_ResultRenrakuHyo(vintMode)
'************************************************************************
'*  関数名      : Sub asCreateRenrakuHyoLayer_ResultRenrakuHyo
'*  機能概要    : 結果HTML出力処理
'*  引数        : vintMode:P_CON_MODE_FATAL or P_CON_MODE_ERROR or P_CON_MODE_WAIT
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Select Case vintMode
	Case P_CON_MODE_FATAL
		'初期画面エラー
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_PrintRenrakuHyo_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	Case P_CON_MODE_ERROR
		'判定エラー
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Print_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Print_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_PrintRenrakuHyo_Ajax_Print_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	Case P_CON_MODE_WAIT
		'待ち合わせ要求
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Print_Result"" value=""true"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_PrintRenrakuHyo_Ajax_Print_Finished"" value=""false"" />"
	End Select
End Sub
%>
