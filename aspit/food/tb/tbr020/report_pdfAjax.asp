<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_pdfAjax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<!--#INCLUDE FILE="../../common/format.asp"-->			<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->	    <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tbr020/default_Common.asp"-->
<!--#INCLUDE FILE="../tbr020/default_Control.asp"-->
<!--#INCLUDE FILE="../tbr020/report_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_pdfAjax.asp
'*	機能概要		: 勤怠一覧表：帳票出力Ajax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*  　　　　　      : Rev 14.11.17 HTTP500エラー対応(include見直し) by 江崎
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 16.3.25  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim apintReportType		'帳票タイプ(1:日別、2:従業員別)
Dim bHeaderAdded
Dim xPdfName
Dim iWhichRpt
Dim apintLinkMotoPROCID		'リンク元PROCID

    'アクセスログの出力
    Call csWriteAccessLog("勤怠一覧表（帳票）")

	'帳票出力処理
	If afOutputReport(xPdfName) Then
		'HTMLを作成
		Call asCreateHtmlReportAjax(xPdfName)
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("勤怠一覧表（帳票）")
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
'*  更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xCurrentTime
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xintSearchJyoken		'検索条件(0:日別、1:従業員別(月度)、2:従業員別(範囲指定)、3:警告者(月度))
Dim xstrKikanFrom			'対象期間(From)
Dim xstrKikanTo				'対象期間(To)
Dim xstrKigyo				'企業CD
Dim xstrTenpo				'店舗INDEXのリスト
Dim xstrBusho				'部署CDのリスト
Dim xintKanriKbnType		'管理区分条件(0:OR、1:AND)
Dim xstrKanriKbn			'管理区分のリスト(OR用)
Dim xstrKanriKbn1			'管理区分1(AND用)
Dim xstrKanriKbn2			'管理区分2(AND用)
Dim xstrKanriKbn3			'管理区分3(AND用)
Dim xintHyojiShozoku		'表示所属(0:現所属、1:入力実績)
Dim xblnOutTaniBusho		'出力単位・部署(0:False、1:True)
Dim xblnOutTaniKanriKbn		'出力単位・管理区分(0:False、1:True)
Dim xintShowShainKbn		'従業員区分(0:社員、1:PA、9:全員)
Dim xintDakokuSaiHyoji		'打刻差異表示(0:しない、1:する)
Dim xintDakokuNashiHyoji	'自動生成データ/打刻なしデータを含む(0:False、1:True)
Dim xstrJyugyoin			'社員CD
Dim xstrHeitenKitenDay		'閉店起点日
Dim xblnJissekiZeroHyoji    '実績「0」表示ﾌﾗｸﾞ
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
	xintSearchJyoken		 = CLng(Trim(CStr(Request("intSearchJyoken"))))
	xstrKikanFrom			 = CStr(Trim(CStr(Request("strKikanFrom"))))
	xstrKikanTo				 = CStr(Trim(CStr(Request("strKikanTo"))))
	xstrKigyo				 = CStr(Trim(CStr(Request("strKigyo"))))
	xstrTenpo				 = CStr(Trim(CStr(Request("strTenpo"))))
	xstrBusho				 = CStr(Trim(CStr(Request("strBusho"))))
	xintKanriKbnType		 = CLng(Trim(CStr(Request("intKanriKbnType"))))
	xstrKanriKbn			 = CStr(Trim(CStr(Request("strKanriKbn"))))
	xstrKanriKbn1			 = CStr(Trim(CStr(Request("strKanriKbn1"))))
	xstrKanriKbn2			 = CStr(Trim(CStr(Request("strKanriKbn2"))))
	xstrKanriKbn3			 = CStr(Trim(CStr(Request("strKanriKbn3"))))
	xintHyojiShozoku		 = CStr(Trim(CStr(Request("intHyojiShozoku"))))
	xblnOutTaniBusho		 = (CLng(Trim(CStr(Request("intOutTaniBusho")))) = 1)
	xblnOutTaniKanriKbn		 = (CLng(Trim(CStr(Request("intOutTaniKanriKbn")))) = 1)
	xintShowShainKbn		 = CLng(Trim(CStr(Request("intShowShainKbn"))))
	xintDakokuSaiHyoji		 = CLng(Trim(CStr(Request("intDakokuSaiHyoji"))))
	xintDakokuNashiHyoji	 = CLng(Trim(CStr(Request("intDakokuNashiHyoji"))))
	xstrJyugyoin			 = cfNullToDefault(CStr(Trim(CStr(Request("strJyugyoin")))), "")
	xstrHeitenKitenDay		 = CStr(Trim(CStr(Request("strHeitenKitenDay"))))
	apintReportType			 = cfIIf(xintSearchJyoken = 0, 1, 2)
	apintLinkMotoPROCID		 = cfNullToDefault(CStr(Trim(CStr(Request("intLinkMotoPROCID")))), "")
    xblnJissekiZeroHyoji     = (cfNullToZero(CStr(Request("intJissekiZeroHyoji")))=1)
	
	Call asOutputDebugModeLogMessage("afOutputReport(report_pdfAjax.asp)" & vbCrLf & _
									":apintReportType=" & apintReportType & vbCrLf & _
									",xstrSessionId=" & xstrSessionId & vbCrLf & _
									",xstrCreateDate=" & xstrCreateDate & vbCrLf & _
									",xintSearchJyoken=" & xintSearchJyoken & vbCrLf & _
									",xstrKikanFrom=" & xstrKikanFrom & vbCrLf & _
									",xstrKikanTo=" & xstrKikanTo & vbCrLf & _
									",xstrKigyo=" & xstrKigyo & vbCrLf & _
									",xstrTenpo=" & xstrTenpo & vbCrLf & _
									",xstrBusho=" & xstrBusho & vbCrLf & _
									",xintKanriKbnType=" & xintKanriKbnType & vbCrLf & _
									",xstrKanriKbn=" & xstrKanriKbn & vbCrLf & _
									",xstrKanriKbn1=" & xstrKanriKbn1 & vbCrLf & _
									",xstrKanriKbn2=" & xstrKanriKbn2 & vbCrLf & _
									",xstrKanriKbn3=" & xstrKanriKbn3 & vbCrLf & _
									",xintHyojiShozoku=" & xintHyojiShozoku & vbCrLf & _
									",xblnOutTaniBusho=" & xblnOutTaniBusho & vbCrLf & _
									",xblnOutTaniKanriKbn=" & xblnOutTaniKanriKbn & vbCrLf & _
									",xintShowShainKbn=" & xintShowShainKbn & vbCrLf & _
									",xintDakokuSaiHyoji=" & xintDakokuSaiHyoji & vbCrLf & _
									",xintDakokuNashiHyoji=" & xintDakokuNashiHyoji & vbCrLf & _
									",xstrJyugyoin=" & xstrJyugyoin & vbCrLf & _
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
		'ワーク作成
		xstrSessionId = apstrSessionId
		xstrCreateDate = apstrCreateDate
		Select Case xintSearchJyoken
		Case 0
			If Not(afInsertWorkLogic_Day(xstrSessionId, xstrCreateDate, xstrKikanFrom, xstrKigyo, xstrTenpo, xstrBusho, _
					xintKanriKbnType, xstrKanriKbn, xstrKanriKbn1, xstrKanriKbn2, xstrKanriKbn3, xstrJyugyoin, xintShowShainKbn, xintDakokuSaiHyoji, xblnOutTaniBusho, xblnOutTaniKanriKbn)) Then
				Call cfCloseDatabase
				Exit Function
			End If
		Case 1, 2
			If Not(afInsertWorkLogic_Jyugyoin(xstrSessionId, xstrCreateDate, (xintSearchJyoken = 1), xstrKikanFrom, xstrKikanTo, xstrHeitenKitenDay, _
					xstrKigyo, xstrTenpo, xstrBusho, xintHyojiShozoku, _
					xintKanriKbnType, xstrKanriKbn, xstrKanriKbn1, xstrKanriKbn2, xstrKanriKbn3, _
					xstrJyugyoin, xintShowShainKbn, xintDakokuSaiHyoji)) Then
				Call cfCloseDatabase
				Exit Function
			End If
		Case 3
			If Not(afInsertWorkLogic_Warning(xstrSessionId, xstrCreateDate, False, xstrKikanFrom, xstrKikanTo, xstrHeitenKitenDay, _
					xstrKigyo, xstrTenpo, xstrBusho, xintHyojiShozoku, _
					xintKanriKbnType, xstrKanriKbn, xstrKanriKbn1, xstrKanriKbn2, xstrKanriKbn3, _
					xstrJyugyoin, xintShowShainKbn, xintDakokuSaiHyoji)) Then
				Call cfCloseDatabase
				Exit Function
			End If
		End Select
	End If
	
	'ワーク抽出ＳＱＬ構築とデータの存在チェック
	If apintReportType = 1 Then
		If Not(afGetReportSelectSql_Day(xstrSessionId, xstrCreateDate, xintDakokuSaiHyoji, xintDakokuNashiHyoji, xblnOutTaniBusho, xblnOutTaniKanriKbn, _
			xstrTenpo, xstrBusho, xSql)) Then
			Call cfCloseDatabase
			Exit Function
		End If
	Else
		If Not(afGetReportSelectSql_Jyugyoin(xstrSessionId, xstrCreateDate, xintDakokuSaiHyoji, xintDakokuNashiHyoji, Not(xintSearchJyoken = 2 or xintSearchJyoken = 3), _
			xstrTenpo, xstrBusho, xstrJyugyoin, xSql)) Then
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tbr020_" & apintReportType & ".xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	If apintReportType = 1 Then
		If (xblnOutTaniBusho) Then
			xobjSvf.AddItemAssign "部署表示区分", "1"
		Else
			xobjSvf.AddItemAssign "部署表示区分", "0"
		End If
		If (xblnOutTaniKanriKbn) Then
			xobjSvf.AddItemAssign "管理区分表示区分", "1"
		Else
			xobjSvf.AddItemAssign "管理区分表示区分", "0"
		End If
	End If

    If (xblnJissekiZeroHyoji) Then
		xobjSvf.AddItemAssign "実績0表示", "1"
    Else
		xobjSvf.AddItemAssign "実績0表示", "0"
    End If
	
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
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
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
	SubPdfWin = window.open('../tbr020/pop_pdf.asp?hidPdfName=<%=vPdfName%>&hidType=1','',jOption)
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
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*    				: Rev 14.9.4   研修者一覧対応 by 安田
'************************************************************************
%>
<script language="javascript">
<!--
	asjToggleSearchLayer(2);
	$("#divWrapMeisai").show();
	$("#divReport").show("");
//-->
</script>
<%	If apintLinkMotoPROCID = "TBR310" Then
		Select Case apstrMessage
		Case MSG_ERR001 'エラー発生
			Response.Clear()
			Response.Write(G_CON_RESULT_CODE_NG)
			Response.End
		Case MSG_INF007  '検索結果無し
			Response.Clear()
			Response.Write(G_CON_RESULT_CODE_NO_DATA)
			Response.End
		End Select
	Else
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
	End If
End Sub
%>
