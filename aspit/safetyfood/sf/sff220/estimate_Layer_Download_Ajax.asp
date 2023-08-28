<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Layer_Download_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff220/default_Common.asp"-->
<!--#INCLUDE FILE="../sff220/default_Control.asp"-->

<!--#INCLUDE FILE="../sff230/common_sql.asp"-->
<!--#INCLUDE FILE="../sff230/jyoken/include.asp"-->
<!--#INCLUDE FILE="../sff230/common_vbs_sff230.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名  : estimate_Layer_Download_Ajax.asp
'*  機能概要    : 見積入力：ダウンロードレイヤーAjax処理のasp
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 12.11.6  修正 by 神田
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 項目選択追加対応 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■定数(asCreateDownloadLayer_ResultDownload用)
Const P_CON_MODE_FATAL = 1
Const P_CON_MODE_ERROR = 2
Const P_CON_MODE_WAIT  = 3

'■変数宣言
Dim apintPrintMode			'処理モード（0:見積入力、1:見積検索）
Dim apstrEstimateNo			'見積書番号
Dim apstrWkCreateDate		'ワーク作成日時
Dim apintTemplateId			'テンプレートID
Dim apstrFileName			'出力ファイル名
Dim apDownloadListTbl()		'出力テンプレートリスト
Dim apDownloadListCnt		'出力テンプレート件数

	Call asDownloadLayer_DownloadAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Layer_Download_Ajax.asp)")

Sub asDownloadLayer_DownloadAjaxMain()
'************************************************************************
'*  関数名      : Sub asDownloadLayer_DownloadAjaxMain
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xblnFinished
	
	Call asOutputDebugModeLogMessage("asDownloadLayer_DownloadAjaxMain(estimate_Layer_Download_Ajax.asp)")
	
	Select Case cfTryCInt(Trim(CStr(Request("intExecType"))), 0)
	Case 1
		'出力処理(バッチの開始)
		If afDownload() Then
			'待ち合わせHTMLを作成
			Call asCreateDownloadLayer_ResultDownload(P_CON_MODE_WAIT)
		Else
			'エラーHTMLを作成
			Call asCreateDownloadLayer_ResultDownload(P_CON_MODE_ERROR)
		End If
	Case 2
		'出力判定処理
		If afWaitDownload(xblnFinished) Then
			If xblnFinished Then
				'出力完了のHTMLを作成
				Call asCreateDownloadLayer_FinishedDownload()
			Else
				'待ち合わせHTMLを作成
				Call asCreateDownloadLayer_ResultDownload(P_CON_MODE_WAIT)
			End If
		Else
			'エラーHTMLを作成
			Call asCreateDownloadLayer_ResultDownload(P_CON_MODE_ERROR)
		End If
	Case Else
		'初期画面
		If afLoadDownloadData() Then
			'HTMLを作成
			Call asCreateDownloadLayer_Download()
		Else
			'致命的エラーのHTMLを作成
			Call asCreateDownloadLayer_ResultDownload(P_CON_MODE_FATAL)
		End If
	End Select
	
End Sub

Function afLoadDownloadData()
'************************************************************************
'*  関数名      : Function afLoadDownloadData
'*  機能概要    : ダウンロードレイヤー用のデータ取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	
	afLoadDownloadData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Call asOutputDebugModeLogMessage("asDownloadLayer_DownloadAjaxMain(estimate_Layer_Download_Ajax.asp):Session-Error:" & err.Description)
		Exit Function
	End If
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadDownloadData(estimate_Layer_Download_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'出力フォーマットリスト取得処理
	If Not(afGetDownloadList(apDownloadListTbl, apDownloadListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afLoadDownloadData = True
	
End Function

Sub asCreateDownloadLayer_Download()
'************************************************************************
'*  関数名      : Sub asCreateDownloadLayer_Download
'*  機能概要    : HTML出力処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 12.11.6  修正 by 神田
'************************************************************************
Dim xIdx
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
%>
<div id="divDownloadLayerMeisai_Message" class="nodisp">
	<table width="90%" height="50px">
	<tr>
		<td width="90%" height="50px" align="center" valign="middle">
			<span id="idDownloadLayerMeisai_Message" class="forMessage">少々お待ち下さい</span>
		</td>
	</tr>
	</table>
</div>
<div id="idDownloadLayerMeisai_main">
	<table width="100%" height="80px;">
	<tr>
		<td class="cell_right" width="25%">
			出力フォーマット
		</td>
		<td class="cell_center" width="*">
			<select name="selTemplateId" id="estimate_Layer_Download_Ajax_selTemplateId" style="width:100%;"
			 onchange="asjDownloadSelectOnChange(this.value);">
				<%	Call csMakeTblList(apDownloadListTbl, apDownloadListCnt, 0, 1, "") %>
			</select>
		</td>
		<td class="cell_left" width="25%">
			<img src="<%= G_CON_IMG_BTN_SUB_OUTPUT %>" alt="出力" class="img_button"
			 onclick="asjDownload_Start();">
		</td>
	</tr>
	<tr>
		<td colspan="3" class="cell_center">
			<div id="idDownloadSelectMessage" class="forMessage">採用情報が"採用"のデータのみ出力します</div>
		</td>
	</tr>
	</table>
	
</div>
<%'パラメータ%>
<input type="hidden" id="estimate_Layer_Download_Ajax_Result" value="true" />
<input type="hidden" id="estimate_Layer_Download_Ajax_PrintMode" value="<% = Request("intPrintMode") %>" />
<input type="hidden" id="estimate_Layer_Download_Ajax_EstimateNo" value="<% = Request("strEstimateNo") %>" />
<input type="hidden" id="estimate_Layer_Download_Ajax_WkCreateDate" value="<% = Request("hidWkCreateDate") %>" />
<%
End Sub

Function afDownload()
'************************************************************************
'*  関数名      : Function afDownload
'*  機能概要    : 出力処理(バッチの開始)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : PDFは即座に終了。
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 12.11.6  修正 by 神田
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim xPrintFileName
	
	afDownload = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Call asOutputDebugModeLogMessage("asDownloadLayer_DownloadAjaxMain(estimate_Layer_Download_Ajax.asp):Session-Error:" & err.Description)
		Exit Function
	End If
	
	'POSTされた値を取得
	apintPrintMode		 = cfTryCInt(Trim(CStr(Request("intPrintMode"))), 0)
	apstrEstimateNo		 = cfNullToDefault(Trim(CStr(Request("strEstimateNo"))), "")
	apstrWkCreateDate	 = cfNullToDefault(Trim(CStr(Request("hidWkCreateDate"))), "")
	apintTemplateId		 = cfTryCInt(Trim(CStr(Request("intTemplateId"))), 0)
	
	Call asOutputDebugModeLogMessage("afDownload(estimate_Layer_Download_Ajax.asp)" & vbCrLf & _
									":apintPrintMode=" & apintPrintMode & ",apstrEstimateNo=" & apstrEstimateNo & _
									",apstrWkCreateDate=" & apstrWkCreateDate & ",apintTemplateId=" & apintTemplateId)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadDownloadData(estimate_Layer_Download_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If apintPrintMode = 0 Then
		'見積入力の場合、ワーク作成処理
		If Not(afInsertWorkDownload(apstrEstimateNo)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		apstrWkCreateDate = apstrCreateDate
	ElseIf CStr(Request("hidWorkDeleteFlag")) = "1" Then
		'見積検索でダウンロードの場合、ワーク作成処理
		If Not (afCreateWorkDownLoad_MitumoriKensaku()) Then
			Call cfCloseDatabase
			Exit Function
		End If
	End If

	'出力可能件数を判断
	Dim xCheckFlag
	Dim xSaiyoFlg
	xSaiyoFlg = False
	If CStr(apintTemplateId) = "5" Then
		xSaiyoFlg = True
	End If
	If Not afCheckDownloadMaxCount(apintPrintMode, apstrEstimateNo, apstrWkCreateDate, xSaiyoFlg, xCheckFlag) Then
		Call cfCloseDatabase
		Exit Function
	End If
	If Not xCheckFlag Then
		Call cfCloseDatabase
		Exit Function
	End If

	Call cfCloseDatabase
	
	'もう一度DB接続をする
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadDownloadData(estimate_Layer_Download_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'CSV出力開始
	If Not(afKickCreateCsvExe()) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afDownload = True
	
End Function

Function afKickCreateCsvExe()
'************************************************************************
'*  関数名      : Function afKickCreateCsvExe
'*  機能概要    : CSV出力処理実行(外部EXE起動)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 枠のみ新規作成 by 吉村
'*              : Rev 12.11.6  修正 by 神田
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 項目選択追加対応 by 吉村
'************************************************************************
Dim xExe
Dim xWshShell
Dim xstrKijunDate
Dim xstrKaikeiTanni
Dim xstrKoumokuSentaku
Dim xstrJICode
	
	afKickCreateCsvExe = False
	
	xstrKijunDate = Replace(Left(apstrWkCreateDate,10), "/", "")	'基準日・[PUR_K見積書内部連絡連携レイアウト]、[PUR_Kアップロードレイアウト]では使われない
	xstrKaikeiTanni = "00"											'会計単位・[PUR_K見積書内部連絡連携レイアウト]、[PUR_Kアップロードレイアウト]では使われない
	xstrKoumokuSentaku = "0"										'選択項目ﾌﾗｸﾞ・見積入力からは固定値"0"
	xstrJICode = "0"												'JIｺｰﾄﾞ・見積入力からは固定値"0"
	
	'--------------------------------------------------
	' 処理状況ワークの準備
	'--------------------------------------------------
	'DELETE
	If Not afDeleteWKShoriJokyou(apstrSessionId, apstrWkCreateDate) Then
		Exit Function
	End If
	
	'INSERT
	If Not afInsertWKShoriJokyou(apstrSessionId, apstrWkCreateDate) Then
		Exit Function
	End If

	'--------------------------------------------------
	' EXE実行引数の設定
	'--------------------------------------------------
	xExe = ""
	'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
	xExe = xExe & SERVER_EXEPATH & "SFP050.exe"
	xExe = xExe & " """ & apstrSessionId & """"
	xExe = xExe & " """ & apstrWkCreateDate & """"
	xExe = xExe & " """ & apintTemplateId & """"
	xExe = xExe & " """ & Session("wk_ComCd") & """"
	xExe = xExe & " """ & xstrKijunDate & """"
	xExe = xExe & " """ & xstrKaikeiTanni & """"
	xExe = xExe & " """ & xstrKoumokuSentaku & """"
	xExe = xExe & " """ & apstrSSOLogonID & """"
	xExe = xExe & " """ & xstrJICode & """"
	
On Error Resume Next
	
	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afKickCreateCsvExe(estimate_Layer_Download_Ajax.asp):" & err.Description & "【EXE】" & xExe
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If

	afKickCreateCsvExe = True
	
End Function

Function afWaitDownload(ByRef rblnFinished)
'************************************************************************
'*  関数名      : Function afWaitDownload
'*  機能概要    : ダウンロード完了判定処理
'*  引数        : ByRef rblnFinished :終了判定結果(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 枠のみ新規作成 by 吉村
'*              : Rev 12.11.6  修正 by 神田
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim xFileSystemObject
	
	afWaitDownload = False
	rblnFinished = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Call asOutputDebugModeLogMessage("asDownloadLayer_DownloadAjaxMain(estimate_Layer_Download_Ajax.asp):Session-Error:" & err.Description)
		Exit Function
	End If
	
	'POSTされた値を取得
	apstrWkCreateDate = cfNullToDefault(Trim(CStr(Request("hidWkCreateDate"))), "")
	apintTemplateId   = cfTryCInt(Trim(CStr(Request("intTemplateId"))), 0)
	
	Call asOutputDebugModeLogMessage("afWaitDownload(estimate_Layer_Download_Ajax.asp)" & vbCrLf & _
									":apstrWkCreateDate=" & apstrWkCreateDate & ",apintTemplateId=" & apintTemplateId)
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadDownloadData(estimate_Layer_Download_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'--------------------------------------------------
	' 処理状況ワークのから処理率取得
	'--------------------------------------------------
	Dim xShoriRitu
	If Not afSelecctWKShoriJokyou(apstrSessionId, apstrWkCreateDate, xShoriRitu, apstrFileName) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------
	' 処理率から結果を判断
	'--------------------------------------------------
	Select Case CStr(xShoriRitu)
		'正常終了(エラーファイルの生成も含む)
		Case "100"
			'ファイルサイズチェック
			Dim objBASP
			Dim xFilePath
			If Right(apstrFileName, 1) = "\" Then
				xFilePath = RPT_OUTPUT_PATH & apstrFileName
			Else
				xFilePath = RPT_OUTPUT_PATH & "\" & apstrFileName
			End If
			Set objBASP = Server.CreateObject("BASP21")
			If objBASP.FileCheck(xFilePath) = 0 Then
				'ファイルサイズがゼロ
				apstrMessage = ""
				apstrMessage = apstrMessage & "対象データが存在しませんでした"
				Exit Function
			End If
			Set objBASP = Nothing

			rblnFinished = True

		'エラー
		Case "999"
			apstrMessage = MSG_ERR001
			Exit Function

		'処理途中
		Case Else
	End Select
	
	afWaitDownload = True
	
End Function


Sub asCreateDownloadLayer_FinishedDownload()
'************************************************************************
'*  関数名      : Sub asCreateDownloadLayer_FinishedDownload
'*  機能概要    : 出力完了のHTML出力処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 12.11.6  修正 by 神田
'************************************************************************
Dim xSysTime
Dim xWkTime
Dim xFileName
	
	'システム日付を取得
	xSysTime = cfSetDatetime()
	xSysTime = Replace(xSysTime,"/","")
	xSysTime = Replace(xSysTime," ","")
	xSysTime = Replace(xSysTime,":","")
	'ワーク作成日時を取得
	xWkTime = Replace(apstrFileName, Session.SessionID, "")	'SESSION情報除く
	xWkTime = Replace(xWkTime, ".csv", "")					'拡張子を除く
	xWkTime = Right(xWkTime, 14)							'ワーク作成日時[yyyymmddhhnnss]を取得
	'保存するファイル名を一意にするため、システム日付でセット
	xFileName = Replace(apstrFileName, xWkTime, xSysTime)
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_Result"" value=""true"" />"
	Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_Finished"" value=""true"" />"
%>
<form name="frmDownload" target="_self" method="POST" action="../sff220/file_download.asp">
	<input type="hidden" name="hidFileName" id="estimate_Layer_Download_Ajax_Print_FileName" value="<% = apstrFileName %>">
	<input type="hidden" name="hidDownloadFileName" value="<%= xFileName %>">
</form>
<%
End Sub

Sub asCreateDownloadLayer_ResultDownload(vintMode)
'************************************************************************
'*  関数名      : Sub asCreateDownloadLayer_ResultDownload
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
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_Download_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	Case P_CON_MODE_ERROR
		'出力時or判定エラー
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_Download_Ajax_Print_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	Case P_CON_MODE_WAIT
		'待ち合わせ要求
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_Result"" value=""true"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_Finished"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_TemplateId"" value=""" & apintTemplateId & """ />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Download_Ajax_Print_WkCreateDate"" value=""" & apstrWkCreateDate & """ />"
	End Select
End Sub
%>

<%
Function afCreateWorkDownLoad_MitumoriKensaku()
'************************************************************************
'*  関数名      : Function afCreateWorkDownLoad_MitumoriKensaku
'*  機能概要    : 見積検索画面の検索画面からのダウンロード処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.11.6  新規作成 by 神田
'************************************************************************
Dim xSql
Dim xSqlFrom
Dim xSqlCommon
Dim xTempCnt
Dim xTempTbl()
Dim xCount
Dim xstrSessionId
Dim xstrWorkDateTime
Dim xintMeisaiKubun
Dim xstrSearchTarget
Dim xstrOutputTanni
Dim xstrOutputOrder
Dim xstrOrderKubun
Dim xintJyokenId

	afCreateWorkDownLoad_MitumoriKensaku = False
	
	'----------------------------------------------
	' 値の引継項目の設定
	'----------------------------------------------
	xstrSessionId      = apstrSessionId
	xstrWorkDateTime   = apstrWkCreateDate
	xintMeisaiKubun    = CInt(Trim(CStr(Request("hidMeisaiKubun"))))
	xstrSearchTarget   = Trim(CStr(Request("hidSearchTarget")))
	xstrOutputTanni    = CInt(Trim(CStr(Request("hidOutputTanni"))))
	xstrOutputOrder    = CInt(Trim(CStr(Request("hidOutputOrder"))))
	xstrOrderKubun     = CStr(Trim(CStr(Request("hidOrderKubun"))))
	xintJyokenId       = CInt(Trim(CStr(Request("hidJyokenId"))))
	
	'----------------------------------------------
	' 入力された検索条件の登録処理を行う
	'   ※検索IDが0以上の場合のみ登録処理を行う
	'----------------------------------------------
	If xintJyokenId > 0 Then
		If Not afRegistWorkJyoken(xstrSessionId, xstrWorkDateTime, xintJyokenId)  Then
			'帳票作成開始時にエラーが発生しました。
			apstrMessage = MSG_ERR028
			apstrDetail = "afCreateWorkDownLoad_MitumoriKensaku(estimate_Layer_Download_Ajax.asp):検索条件登録失敗"
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		End If
	End If
	
	
	'----------------------------------------------
	' ワークデータ初期化
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WUR_K_見積検索結果"
	xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & xstrWorkDateTime & "'"
	'SQL実行
	objConn.execute xSql, xCount
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afCreateWorkDownLoad_MitumoriKensaku(estimate_Layer_Download_Ajax.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'----------------------------------------------
	' ワークデータ登録
	'----------------------------------------------
	xSql       = ""
	xSqlFrom   = ""
	xSqlCommon = ""
	If Not afCreateSql_InsertWorkTable(xstrSessionId, xstrWorkDateTime, xintMeisaiKubun, xstrSearchTarget, P_CON_MAX_DOWNLOAD_COUNT, _
	                                   xSql, xSqlFrom, xSqlCommon, 1) Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afCreateWorkDownLoad_MitumoriKensaku(estimate_Layer_Download_Ajax.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	'SQL実行
	objConn.execute xSql, xCount
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afCreateWorkDownLoad_MitumoriKensaku(estimate_Layer_Download_Ajax.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'ダウンロード可能件数をオーバーしている場合、エラー
	If xCount > P_CON_MAX_DOWNLOAD_COUNT Then
		apstrMessage = "出力可能数をオーバーしています"
		Exit Function
	End If
	
	'----------------------------------------------
	' 表示対象データのみ表示順を更新
	'----------------------------------------------
	xSql = afCreateSql_UpdateWorkTable(xstrSessionId, xstrWorkDateTime, xintMeisaiKubun, xstrOrderKubun, xstrOutputOrder, xstrOutputTanni)
	'SQL実行
	objConn.execute xSql, xCount
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afCreateWorkDownLoad_MitumoriKensaku(estimate_Layer_Download_Ajax.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'ダウンロード可能件数をオーバーしている場合、エラー
	If xCount > P_CON_MAX_DOWNLOAD_COUNT Then
		apstrMessage = "出力可能数をオーバーしています"
		Exit Function
	End If
	
	'件数ゼロの場合、エラー
	If xCount = 0 Then
		apstrMessage = MSG_INF007
		Exit Function
	End If
	
	
	afCreateWorkDownLoad_MitumoriKensaku = True
	
End Function
%>
