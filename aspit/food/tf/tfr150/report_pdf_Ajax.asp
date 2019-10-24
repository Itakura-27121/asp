<!-- report_pdf_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Common.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Control.asp"-->
<!--#INCLUDE FILE="../tfr150/report_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_pdf_Ajax.asp
'*	機能概要		: 小口現金支出一覧表：検索処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
'■変数宣言
Dim bHeaderAdded	'SVF利用時必須
Dim iWhichRpt		'SVF利用時必須

	Call asReportPdfAjaxMain()
	Call asOutputDebugModeLogMessage("End(report_pdf_Ajax.asp)")

Sub asReportPdfAjaxMain()
'************************************************************************
'*	関数名			: Sub asReportPdfAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Dim xPdfName
	
	Call asOutputDebugModeLogMessage("asReportPdfAjaxMain(report_pdf_Ajax.asp)")
	'データ取得処理
	If afCreatePdfData(xPdfName) Then
		'HTMLを作成
		Call asCreateHtmlReportAjax(xPdfName)
	Else
		Call asCreateHtmlReportAjax_Error()
	End If
	
End Sub

Function afCreatePdfData(rPdfName)
'************************************************************************
'*	関数名			: Function afCreatePdfData
'*	機能概要		: 帳票出力用のデータ作成処理
'*	引数			: ByRef rPdfName :PDFファイル名
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xCurrentTime
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xintKikanJyoken			'対象期間(0:単日指定/1:範囲指定)
Dim xstrKikanFrom			'対象期間FROM
Dim xstrKikanTo				'対象期間TO
Dim xstrKigyo				'企業CD
Dim xstrTenpo				'店舗INDEX
Dim xstrKamoku				'科目CD
Dim xintMeisaiShutsuryoku	'明細出力(0:無/1:有)
Dim xintShutsuryokuNaiyou	'出力内容(1:店舗明細/2:総合計/3:店舗明細＋総合計)
Dim xSql
Dim xobjSvf		'帳票エンジン
	
	afCreatePdfData = False
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Exit Function
	End If
	
	'変数初期化
	xCurrentTime	= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	'POSTされた値を取得
	xstrSessionId			 = CStr(Trim(CStr(Request("strSessionId"))))
	xstrCreateDate			 = CStr(Trim(CStr(Request("strCreateDate"))))
	xintKikanJyoken			 = cfTryCInt(Trim(CStr(Request("intKikanJyoken"))),1)
	xstrKikanFrom			 = Trim(CStr(Request("strKikanFrom")))
	xstrKikanTo				 = Trim(CStr(Request("strKikanTo")))
	xstrKigyo				 = Trim(CStr(Request("strKigyo")))
	xstrTenpo				 = Trim(CStr(Request("strTenpo")))
	xstrKamoku				 = Trim(CStr(Request("strKamoku")))
	xintMeisaiShutsuryoku	 = cfTryCInt(Trim(CStr(Request("intMeisaiShutsuryoku"))), 1)
	xintShutsuryokuNaiyou	 = cfTryCInt(Trim(CStr(Request("intShutsuryokuNaiyou"))), 3)
	'未選択チェック
	Call asCheckNoSelect(xstrTenpo)
	Call asCheckNoSelect(xstrKamoku)
	
	Call asOutputDebugModeLogMessage("afCreatePdfData(report_pdf_Ajax.asp)" & vbCrLf & _
									":xintKikanJyoken=" & xintKikanJyoken & ",xstrKikanFrom=" & xstrKikanFrom & ",xstrKikanTo=" & xstrKikanTo & _
									",xstrKigyo=" & xstrKigyo & ",xstrTenpo=" & xstrTenpo & ",xstrKamoku=" & xstrKamoku & _
									",xintMeisaiShutsuryoku=" & xintMeisaiShutsuryoku & ",xintShutsuryokuNaiyou=" & xintShutsuryokuNaiyou)
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afCreatePdfData(report_pdf_Ajax.asp):" & err.Description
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
		
		objConn.BeginTrans
		
		'帳票用ワークの作成処理
		Call asOutputDebugModeLogMessage("ワーク作成：afCreatePdfData(report_pdf_Ajax.asp)")
		If Not(afInsertWorkData(apstrSessionId, apstrCreateDate, xintKikanJyoken, xstrKikanFrom, xstrKikanTo, xstrKigyo, xstrTenpo, xstrKamoku, xintMeisaiShutsuryoku, xintShutsuryokuNaiyou)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		objConn.CommitTrans
		
		xstrTenpo = "0"
	End If
	
	'ワーク抽出ＳＱＬ構築とデータの存在チェック
	If Not(afGetReportSelectSql(xstrSessionId, xstrCreateDate, xstrTenpo, xintShutsuryokuNaiyou, xSql)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tfr150.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	rPdfName = xobjSvf.Execute()
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	If apblnDebugMode Then
		Call asOutputDebugModeLogMessage("afCreatePdfData(report_pdf_Ajax.asp):" & err.Description & ":rPdfName=" & rPdfName & ",iWhichRpt=" & iWhichRpt)
	End If
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xCurrentTime)
	End If
	
	Call cfCloseDatabase
	
	afCreatePdfData = True
	
End Function

Sub asCreateHtmlReportAjax(vPdfName)
'************************************************************************
'*	関数名			: Sub asCreateHtmlReportAjax
'*	機能概要		: 結果HTMLの作成
'*	引数			: vPdfName:PDFファイル名
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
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
	SubPdfWin = window.open('../tfr150/pop_pdf.asp?hidPdfName=<%=vPdfName%>&hidType=1','',jOption)
//-->
</script>
<%
	Else
		'出力エラー
%>
<script language="javascript">
<!--
	asjToggleSearchLayer(2);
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
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
<script language="javascript">
<!--
	asjToggleSearchLayer(2);
	$("#divReport").show("");
//-->
</script>
<%
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
End Sub
%>
