<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_pdfAjax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			        <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->	            <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../tbr100/default_Common.asp"-->
<!--#INCLUDE FILE="../tbr100/default_Control.asp"-->
<!--#INCLUDE FILE="../tbr100/report_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_pdfAjax.asp
'*	機能概要		: 勤怠集計表(部署)：帳票出力Ajax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 14.11.21 HTTP500エラー対応(include見直し) by 江崎
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim bHeaderAdded
Dim xPdfName
Dim iWhichRpt

	'帳票出力処理
	If afOutputReport(xPdfName) Then
		'HTMLを作成
		Call asCreateHtmlReportAjax(xPdfName)
	Else
		Call asCreateHtmlReportAjax_Error()
	End If
	
Function afOutputReport(ByRef rPdfName)
'************************************************************************
'*	関数名			: Function afOutputReport
'*	機能概要		: 勤怠一覧表帳票出力処理
'*	引数			: ByRef rPdfName :PDFファイル名
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xCurrentTime
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xstrServerName			'ｻｰﾊﾞｰ名
Dim xintKikanJyoken			'日付指定(0:月度指定、1:日付範囲指定)
Dim xstrKikanFrom			'対象期間(From)
Dim xstrKikanTo				'対象期間(To)
Dim xstrKigyo				'企業CD
Dim xstrTenpo				'店舗INDEXのリスト
Dim xintShowShainKbn		'従業員区分(0:社員、1:PA、9:全員)
Dim xintShainKbn			'社員区分(0:全て 1:社員 2:PA)
Dim xintTenpoPageBreakKbn	'店舗改頁区分(0:改頁なし、1:改頁あり)
Dim xstrHeitenKitenDay		'閉店起点日
Dim xSql
Dim xobjSvf		'帳票エンジン
	
	afOutputReport = False
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Exit Function
	End If
	
	'変数初期化
	xCurrentTime	= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	'POSTされた値を取得
	xstrSessionId			 = CStr(Trim(CStr(Request("strSessionId"))))
	xstrCreateDate			 = CStr(Trim(CStr(Request("strCreateDate"))))
	xstrServerName			 = CStr(Trim(CStr(Request("strServerName"))))
	xintKikanJyoken			 = CLng(Trim(CStr(Request("intKikanJyoken"))))
	xstrKikanFrom			 = CStr(Trim(CStr(Request("strKikanFrom"))))
	xstrKikanTo				 = CStr(Trim(CStr(Request("strKikanTo"))))
	xstrKigyo				 = CStr(Trim(CStr(Request("strKigyo"))))
	xstrTenpo				 = CStr(Trim(CStr(Request("strTenpo"))))
	xintShowShainKbn		 = CLng(Trim(CStr(Request("intShowShainKbn"))))
	xintTenpoPageBreakKbn	 = CLng(Trim(CStr(Request("intTenpoPageBreakKbn"))))
	xstrHeitenKitenDay		 = CStr(Trim(CStr(Request("strHeitenKitenDay"))))
	Call asOutputDebugModeLogMessage("afOutputReport(report_pdfAjax.asp)" & vbCrLf & _
									":xstrSessionId=" & xstrSessionId & vbCrLf & _
									",xstrCreateDate=" & xstrCreateDate & vbCrLf & _
									",xstrServerName=" & xstrServerName & vbCrLf & _
									",xintKikanJyoken=" & xintKikanJyoken & vbCrLf & _
									",xstrKikanFrom=" & xstrKikanFrom & vbCrLf & _
									",xstrKikanTo=" & xstrKikanTo & vbCrLf & _
									",xstrKigyo=" & xstrKigyo & vbCrLf & _
									",xstrTenpo=" & xstrTenpo & vbCrLf & _
									",xintShowShainKbn=" & xintShowShainKbn & vbCrLf & _
									",xintTenpoPageBreakKbn=" & xintTenpoPageBreakKbn & vbCrLf & _
									",xstrHeitenKitenDay=" & xstrHeitenKitenDay)
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afOutputReport(report_pdfAjax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, xCurrentTime)
	End If
	
	If xstrSessionId = "" Then
		xstrSessionId = apstrSessionId
		xstrCreateDate = apstrCreateDate
		xstrServerName = apstrServerName
		'社員区分をワーク格納用にコード変換
		Select Case xintShowShainKbn
		Case 0	'社員
			xintShainKbn = 1
		Case 1	'PA
			xintShainKbn = 2
		Case 9	'全員
			xintShainKbn = 0
		End Select
		
		'ワーク作成
		If Not(afInsertWorkLogic(xstrSessionId, xstrCreateDate, xstrServerName, xintKikanJyoken, xstrKikanFrom, xstrKikanTo, xstrHeitenKitenDay, xstrKigyo, xstrTenpo, xintShainKbn)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		xstrTenpo = "0"
	End If
	
	'ワーク抽出ＳＱＬ構築とデータの存在チェック
	If Not(afGetReportSelectSql(xstrSessionId, xstrCreateDate, xstrServerName, xstrTenpo, xintTenpoPageBreakKbn, xSql)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tbr100.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	rPdfName = xobjSvf.Execute()
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	If apblnDegugMode Then
		Call asOutputDebugModeLogMessage("afOutputReport(report_pdfAjax.asp):" & err.Description & ":rPdfName=" & rPdfName & ",iWhichRpt=" & iWhichRpt)
	End If
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xCurrentTime)
	End If
	
	Call cfCloseDatabase
	
	afOutputReport = True
	
End Function

Sub asCreateHtmlReportAjax(vPdfName)
'************************************************************************
'*	関数名			: Sub asCreateHtmlReportAjax
'*	機能概要		: 結果HTMLの作成
'*	引数			: vPdfName:PDFファイル名
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
	If (vPdfName <> "") Then
%>
<script language="javascript">
<!--
	var jOption
	jOption = ''
	jOption = jOption +  'width = 900'
	jOption = jOption + ',height = 600'
	jOption = jOption + ',left = 50'
	jOption = jOption + ',top = 50'
	jOption = jOption + ',menubar = no'
	jOption = jOption + ',toolbar = no'
	jOption = jOption + ',location = no'
	jOption = jOption + ',status = no'
	jOption = jOption + ',resizable = yes'
	jOption = jOption + ',scrollbars = no'
	SubPdfWin = window.open('../tbr100/pop_pdf.asp?hidPdfName=<%=vPdfName%>&hidType=1','',jOption)
//-->
</script>
<%
	Else
		'出力エラー
%>
<script language="javascript">
<!--
	asjToggleSearchLayer(2);
	$("#divWrapMeisai").show();
	$("#divReport").show("");
//-->
</script>
<%
		Call SendRunReportError()
	End If
End Sub

Sub asCreateHtmlReportAjax_Error()
'************************************************************************
'*	関数名			: Sub asCreateHtmlReportAjax_Error
'*	機能概要		: エラーメッセージ表示HTMLの作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
<script language="javascript">
<!--
	asjToggleSearchLayer(2);
	$("#divWrapMeisai").show();
	$("#divReport").show("");
//-->
</script>
<%
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
End Sub
%>
