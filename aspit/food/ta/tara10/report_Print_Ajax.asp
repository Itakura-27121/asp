<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_Print_Ajax.asp -->
<%
Response.Charset = "Shift_JIS"
SESSION("PROCID") = Request("strSessionProcID")
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tara10/default_Common.asp"-->
<!--#INCLUDE FILE="../tara10/default_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_Print_Ajax.asp
'*	機能概要		: 週間管理報告書：帳票出力＆処理状況ASP
'*	備考			: 
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
Const P_CON_BATCH_PATH = "BatchFdb\batchReport.bat"
Dim apstrFileCreateDate	'作成日時（初回呼び出しで生成）
Dim apstrFilePath		'ファイルパス（初回呼び出しで生成）
Dim apstrKikanFrom		'対象期間FROM
Dim apstrKikanTo		'対象期間TO
Dim apintUriage			'表示条件（0:総売上(税込)、1:総売上(税抜)、2:純売上(税込)、3:純売上(税抜)）
Dim apintShuturyoku		'出力内容（0:店舗明細、1:総合計、2:店舗明細＋総合計）
Dim apintKingakuKbn		'金額表示区分（0:本部仕入金額、1:店舗仕入金額）
Dim apstrTenpo			'店舗INDEXリスト
Dim apintTemplateId		'テンプレートID（904:前年同日、905:前年同曜日）
Dim apintJinkenCount	'人件費表示区分COUNT
Dim apintJikantaiCount	'時間帯設定COUNT
Dim apcurProgress		'処理率

	
	Call asMain()

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	機能概要		: メイン処理。
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xblnStartBatch
Dim xblnExist
Dim xintReportType
Dim xstrPreProcedure
Dim xstrSelectProcedure
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'パラメータ取得
	apstrFileCreateDate	 = Trim(CStr(Request("strFileCreateDate")))
	apstrFilePath		 = Trim(CStr(Request("strFilePath")))
	apstrKikanFrom		 = Trim(CStr(Request("strKikanFrom")))
	apstrKikanTo		 = Trim(CStr(Request("strKikanTo")))
	apintUriage			 = cfTryCInt(Request("intUriage"), 2)
	apintShuturyoku		 = cfTryCInt(Request("intShuturyoku"), 2)
	apintKingakuKbn		 = cfTryCInt(Request("intKingakuKbn"), 0)
	apstrTenpo			 = Trim(CStr(Request("strTenpo")))
	apintTemplateId		 = 903 + cfTryCInt(Request("intDay"), 2)
	apintJinkenCount	 = cfTryCInt(Request("intJinkenCount"), 1)
	apintJikantaiCount	 = cfTryCInt(Request("intJikantaiCount"), 1)
	apcurProgress = 0
	xblnStartBatch = (apstrFileCreateDate = "")
	If apblnIsTenpo Then
		apstrTenpo = "0"
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apcurProgress = 300
		apstrMessage = MSG_ERR001
		apstrDetail = "asMain(report_Print_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Call asResponseResult()
		Exit Sub
	End If
	
	'初回処理
	If xblnStartBatch Then
		'レコード存在チェック
		If Not(afGetExistRecord(apstrKikanFrom, apstrKikanTo, apstrTenpo, xblnExist)) Then
			apcurProgress = 400
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
		If Not(xblnExist) Then
			'レコードなし
			apcurProgress = 900
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
		If apintShuturyoku > 0 Then
			'総合計出力判定処理
			If Not(afGetPrintableTotalRecord(apstrKikanFrom, apstrKikanTo, apstrTenpo, apintJinkenCount, apintJikantaiCount)) Then
				apcurProgress = 450
				Call cfCloseDatabase
				Call asResponseResult()
				Exit Sub
			End If
			If apintJinkenCount > 1 Or apintJikantaiCount > 1 Then
				'総合計出力不可
				If apintShuturyoku = 1 Then
					apcurProgress = 910
					Call cfCloseDatabase
					Call asResponseResult()
					Exit Sub
				Else
					'店舗明細＋総合計では出力できないため、店舗明細だけで出力
					apintShuturyoku = 0
				End If
			End If
		Else
			apintJinkenCount = 0
			apintJikantaiCount = 0
		End If
		'作成日時
		apstrFileCreateDate = cfSetDatetime()
		'WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ登録
		If Not(afInsertBatchParam(apstrFileCreateDate, apstrKikanFrom, apstrKikanTo, apintUriage, apintShuturyoku, apintKingakuKbn, apstrTenpo, apintTemplateId)) Then
			apcurProgress = 500
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
	End If
	
	'帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ情報取得
	If Not(afGetReportInfo(apintTemplateId, xintReportType, xstrPreProcedure, xstrSelectProcedure)) Then
		apcurProgress = 600
		Call cfCloseDatabase
		Call asResponseResult()
		Exit Sub
	End If
	
	If xblnStartBatch Then
		'ファイルパス
		apstrFilePath = Replace(RPT_OUTPUT_PATH,"\","\\")
		apstrFilePath = apstrFilePath & "\\" & apintTemplateId & "_" 
		apstrFilePath = apstrFilePath & Replace(Replace(Replace(apstrFileCreateDate, "/", ""), ":", ""), " ", "")
		apstrFilePath = apstrFilePath & apstrSessionId
		Select Case xintReportType
		Case 0
			apstrFilePath = apstrFilePath & ".xls"
		Case 1
			apstrFilePath = apstrFilePath & ".ods"
		End Select
	End If
	
	If xblnStartBatch Then
		'事前プロシージャ実行
		If Not afExecutePreProcedure(apstrFileCreateDate, xstrPreProcedure) Then
			apcurProgress = 640
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
	End If
	
	'帳票出力処理
	If xblnStartBatch Then
		'初回時のみ帳票作成バッチ起動
		If Not(afStartBatch(apstrSessionId, apstrFileCreateDate, apstrLogonUserId, apintTemplateId, apstrFilePath)) Then
			apcurProgress = 700
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
	End If
	'処理率取得(帳票作成バッチ完了チェック)
	If Not(afGetProgress(apstrFileCreateDate, apcurProgress)) Then
		apcurProgress = 800
		Call cfCloseDatabase
		Call asResponseResult()
		Exit Sub
	End If
	
	'終了処理
	Call cfCloseDatabase
	Call asResponseResult()
	
End Sub

Function afStartBatch(vstrSessionId, vstrFileCreateDate, vstrLogonUserId, vintTemplateId, vstrFilePath)
'************************************************************************
'*	関数名			: Function afStartBatch
'*	機能概要		: Java処理開始
'*	引数			: vstrSessionId      : SESSIONID
'*					: vstrFileCreateDate : 作成日時
'*					: vstrLogonUserId    : ユーザID
'*					: vintTemplateId     : 出力テンプレートID
'*					: vstrFilePath       : ﾌｧｲﾙﾊﾟｽ
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xExe
Dim wshShell		'オブジェクト
	
	afStartBatch = False
	
	'-----------------------------------------------
	' Javaプログラムの起動コマンドラインを作成
	'-----------------------------------------------
	xExe = SERVER_EXEPATH & SERVER_EXEPATH_FDB & P_CON_BATCH_PATH
	xExe = xExe & " " & vstrSessionId
	xExe = xExe & " " & Replace(vstrFileCreateDate, " ", "-")
	xExe = xExe & " " & vstrLogonUserId
	xExe = xExe & " " & SESSION("PROCID")
	xExe = xExe & " " & vintTemplateId
	xExe = xExe & " """ & vstrFilePath & """"
	Call asOutputDebugModeLogMessage("afStartBatch(report_Print_Ajax.asp):【Exe】" & xExe)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'exeの実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run xExe
	Set wshShell=Nothing
	
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました
		apstrMessage = MSG_ERR028
		apstrDetail = "afStartBatch(report_Print_Ajax.asp):" & err.Description & "【Exe】" & xExe
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afStartBatch = True
	
End Function

Sub asResponseResult()
'************************************************************************
'*	関数名			: Sub asResponseResult
'*	機能概要		: 終了処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim objFSO
Dim xFileName
	
	If apcurProgress = 100 Then
		Set objFSO = CreateObject("Scripting.FileSystemObject")
		If objFSO.FileExists(apstrFilePath) Then
			xFileName = Mid(apstrFilePath, InstrRev(apstrFilePath, "\") + 1)
			'正常に終了しました
			apstrMessage = MSG_INF015
			apstrMessage = apstrMessage & "<br>"
			If apintJinkenCount > 1 Then
				If apintJikantaiCount > 1 Then
					apstrMessage = apstrMessage & "人件費表示区分および時間帯設定の異なる店舗が混在しているため、総合計は出力できません"
					apstrMessage = apstrMessage & "<br>"
				Else
					apstrMessage = apstrMessage & "人件費表示区分の異なる店舗が混在しているため、総合計は出力できません"
					apstrMessage = apstrMessage & "<br>"
				End If
			Else
				If apintJikantaiCount > 1 Then
					apstrMessage = apstrMessage & "時間帯設定の異なる店舗が混在しているため、総合計は出力できません"
					apstrMessage = apstrMessage & "<br>"
				End If
			End If
			apstrMessage = apstrMessage & "<a href=""/temprdf/" & xFileName & """>" & xFileName & "</a>"
		Else
			'ファイルダウンロードに失敗しました
			apstrMessage = MSG_ERR022
		End If
		Set objFSO = Nothing
	Else
		If apstrMessage = "" And apcurProgress > 100 Then
			Select Case apcurProgress
			Case 900
				'検索ﾃﾞｰﾀはありませんでした
				apstrMessage = MSG_ERR024
			Case 910
				If apintJinkenCount > 1 Then
					If apintJikantaiCount > 1 Then
						apstrMessage = "人件費表示区分および時間帯設定の異なる店舗が混在しているため、総合計は出力できません"
					Else
						apstrMessage = "人件費表示区分の異なる店舗が混在しているため、総合計は出力できません"
					End If
				Else
					apstrMessage = "時間帯設定の異なる店舗が混在しているため、総合計は出力できません"
				End If
			Case 999
				'ﾃﾝﾌﾟﾚｰﾄ情報の取得に失敗しました
				apstrMessage = Replace(MSG_ERR025,"{0}","ﾃﾝﾌﾟﾚｰﾄ情報")
			Case 998
				'項目定義ﾌｧｲﾙの読み込みに失敗しました
				apstrMessage = Replace(MSG_ERR026,"{0}","項目定義ﾌｧｲﾙ")
			Case 997
				'ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙの読み込みに失敗しました
				apstrMessage = Replace(MSG_ERR026,"{0}","ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙ")
			Case 996
				'処理がタイムアウトになりました<br>時間をおいて再度実行してください
				apstrMessage = MSG_ERR001
			Case Else
				'帳票出力に失敗しました
				apstrMessage = MSG_ERR027 & fName
			End Select
		End If
	End If
%>
<div id="divResult">
	<%	Call asMake_MessageHtml(apstrMessage) %>
	<% If apblnDebugMode Then %>
	<ul>
		<li>apstrFileCreateDate=[<% = apstrFileCreateDate %>]</li>
		<li>apstrFilePath=[<% = apstrFilePath %>]</li>
		<li>apstrKikanFrom=[<% = apstrKikanFrom %>]</li>
		<li>apstrKikanTo=[<% = apstrKikanTo %>]</li>
		<li>apintUriage=[<% = apintUriage %>]</li>
		<li>apintShuturyoku=[<% = apintShuturyoku %>]</li>
		<li>apintKingakuKbn=[<% = apintKingakuKbn %>]</li>
		<li>apstrTenpo=[<% = apstrTenpo %>]</li>
		<li>apintTemplateId=[<% = apintTemplateId %>]</li>
		<li>apintJinkenCount=[<% = apintJinkenCount %>]</li>
		<li>apintJikantaiCount=[<% = apintJikantaiCount %>]</li>
		<li>apcurProgress=[<% = apcurProgress %>]</li>
	</ul>
	<% End If %>
	<input type="hidden" id="hidReportAjaxProgress" value="<% = apcurProgress %>" />
	<input type="hidden" id="hidReportAjaxJinkenCount" value="<% = apintJinkenCount %>" />
	<input type="hidden" id="hidReportAjaxJikantaiCount" value="<% = apintJikantaiCount %>" />
	<input type="hidden" id="hidReportAjaxFileCreateDate" value="<% = apstrFileCreateDate %>" />
	<input type="hidden" id="hidReportAjaxFilePath" value="<% = apstrFilePath %>" />
</div>
<%
End Sub
%>
