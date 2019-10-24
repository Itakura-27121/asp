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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_Print_Ajax.asp
'*	機能概要		: 売上詳細分析：帳票出力処理ASP
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
Dim bHeaderAdded		'帳票出力用共通必須必要変数
Dim iWhichRpt			'帳票出力用共通必須必要変数
Dim apstrTouGatsudo		'対象月度
Dim apstrZenGatsudo		'前年月度
Dim apintUriage			'表示条件（0:総売上(税込)、1:総売上(税抜)、2:純売上(税込)、3:純売上(税抜)）
Dim apstrTenpo			'店舗INDEXリスト
Dim apintShuturyoku		'出力内容（0:店舗明細、1:総合計、2:店舗明細＋総合計）
Dim apstrExWkCreateDate	'対象日ワーク作成日付
Dim apstrZennenDayList	'前年除外日リスト
Dim apstrTounenDayList	'当年除外日リスト
Dim apstrWorkCreateDate	'ワーク作成日付
Dim apstrKigyoTenpoCd	'企業店舗CD（全データ印刷時は""）

	Call asMain()

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	機能概要		: メイン処理。
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xKigyoInfoCnt
Dim xKigyoInfoTbl()
Dim xblnWorkUniticate
Dim xintKessanDay
Dim xintGatsudoFlg
Dim xlngKigyoCd
Dim xstrZennenF
Dim xstrZennenT
Dim xstrTounenF
Dim xstrTounenT
Dim xintShuturyoku
Dim xIdx
Dim xobjSvf			'帳票エンジン
Dim xPdfName
Dim xSql
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'パラメータ取得
	apstrTouGatsudo		 = Trim(CStr(Request("strTouGatsudo")))
	apstrZenGatsudo		 = Trim(CStr(Request("strZenGatsudo")))
	apintUriage			 = cfTryCInt(Request("intUriage"), 2)
	apstrTenpo			 = Trim(CStr(Request("strTenpo")))
	apintShuturyoku		 = cfTryCInt(Request("intShuturyoku"), 2)
	apstrExWkCreateDate	 = Trim(CStr(Request("strExWkCreateDate")))
	apstrZennenDayList	 = Trim(CStr(Request("strZennenDayList")))
	apstrTounenDayList	 = Trim(CStr(Request("strTounenDayList")))
	apstrWorkCreateDate	 = Trim(CStr(Request("strWorkCreateDate")))
	apstrKigyoTenpoCd	 = Trim(CStr(Request("strWorkKigyoTenpoCd")))
	If apblnIsTenpo Then
		apstrTenpo = "0"
	End If
	Call asOutputDebugModeLogMessage("asMain(report_Print_Ajax.asp):apstrTouGatsudo=[" & apstrTouGatsudo & "], apintUriage=[" & apintUriage & "], apstrTenpo=[" & apstrTenpo & "], apintShuturyoku=[" & apintShuturyoku & "]")
	Call asOutputDebugModeLogMessage("asMain(report_Print_Ajax.asp):apstrZennenDayList=[" & apstrZennenDayList & "]")
	Call asOutputDebugModeLogMessage("asMain(report_Print_Ajax.asp):apstrTounenDayList=[" & apstrTounenDayList & "]")
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asMain(report_Print_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Call asResponseResultError()
		Exit Sub
	End If
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrCreateDate)
	End If
	
	If apstrWorkCreateDate = "" Then
		'プレビュー押下時はワーク作成
		apstrWorkCreateDate = apstrCreateDate
		If apstrExWkCreateDate = "" Then
			'日付情報ワーク作成
			apstrExWkCreateDate = apstrWorkCreateDate
			'企業マスタの情報を取得
			If Not(afGetKigyoInfoTbl(apstrTenpo, xKigyoInfoTbl, xKigyoInfoCnt)) Then
				Call asResponseResultError()
				Exit Sub
			End If
			xblnWorkUniticate = (xKigyoInfoCnt = 1)
			
			For xIdx = 0 To UBound(xKigyoInfoTbl, 2)
				xintKessanDay = CInt(xKigyoInfoTbl(0,xIdx))
				xintGatsudoFlg = CInt(xKigyoInfoTbl(1,xIdx))
				xlngKigyoCd = cfIIf(xblnWorkUniticate, 0, CLng(xKigyoInfoTbl(2,xIdx)))
				
				Call csGetGetudoDate(apstrZenGatsudo, xintKessanDay, xintGatsudoFlg, xstrZennenF, xstrZennenT)
				Call csGetGetudoDate(apstrTouGatsudo, xintKessanDay, xintGatsudoFlg, xstrTounenF, xstrTounenT)
				
				'前年の情報を登録
				If Not(afInsertDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 0, xstrZennenF, xstrZennenT, apintUriage, apstrTenpo)) Then
					Call asResponseResultError()
					Exit Sub
				End If
				'当年の情報を登録
				If Not(afInsertDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 1, xstrTounenF, xstrTounenT, apintUriage, apstrTenpo)) Then
					Call asResponseResultError()
					Exit Sub
				End If
			Next
		Else
			xblnWorkUniticate = True
			xlngKigyoCd = 0
			'除外日のフラグ更新
			If apstrZennenDayList <> "" Then
				If Not(afUpdateZeroDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 0, apstrZennenDayList)) Then
					Call asResponseResultError()
					Exit Sub
				End If
			End If
			If apstrTounenDayList <> "" Then
				If Not(afUpdateZeroDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 1, apstrTounenDayList)) Then
					Call asResponseResultError()
					Exit Sub
				End If
			End If
		End If
		
		'総合計出力判定処理
		xintShuturyoku = apintShuturyoku
		If xintShuturyoku > 0 Then
			If xblnWorkUniticate Then
				If Not(afGetPrintableTotalRecord(apstrTenpo, xintShuturyoku)) Then
					Call asResponseResultError()
					Call cfCloseDatabase
					Exit Sub
				End If
			Else
				'総合計出力不可
				xintShuturyoku = xintShuturyoku - 2
			End If
		End If
		If xintShuturyoku < 0 Then
			apstrMessage = "対象期間、または出力時間区分(精算時間/オーダー時間)、または時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。"
			Call asResponseResultError()
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'ワークにINSERT
		If Not(afInsertWorkLogic(apstrWorkCreateDate, apstrExWkCreateDate, apstrTouGatsudo, apintUriage, apstrTenpo, xintShuturyoku, apstrZennenDayList, apstrTounenDayList)) Then
			Call cfCloseDatabase
			Call asResponseResultError()
			Exit Sub
		End If
	End If
	
	'ワーク抽出ＳＱＬ構築とデータの存在チェック
	If Not(afGetReportSelectSql(apstrWorkCreateDate, apstrKigyoTenpoCd, xSql)) Then
		Call cfCloseDatabase
		Call asResponseResultError()
		Exit Sub
	End If
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tara20.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	xobjSvf.AddItemAssign "表示条件", apintUriage
	xobjSvf.AddItemAssign "表示条件メッセージ", "（*）の項目は、「" & afGetUriageName(apintUriage) & "」を表示しております。"
	
	xPdfName = xobjSvf.Execute()
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'結果HTML作成処理
	If xPdfName = "" Then
		apstrMessage = ""
		Call asResponseResultError()
		Call asOutputDebugModeLogMessage("asMain(report_Print_Ajax.asp):" & err.Description & ":iWhichRpt=" & iWhichRpt)
	Else
		Call asResponseResult(xPdfName)
		Call asOutputDebugModeLogMessage("asMain(report_Print_Ajax.asp):" & err.Description & ":xPdfName=" & xPdfName & ",iWhichRpt=" & iWhichRpt)
	End If
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrCreateDate)
	End If
	
	'DB接続の終了
	Call cfCloseDatabase
	
End Sub

Sub asResponseResult(vPdfName)
'************************************************************************
'*	関数名			: Sub asResponseResult
'*	機能概要		: 結果HTML作成処理
'*	引数			: vPdfName : PDFファイル名
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
<div>
	<input type="hidden" id="hidPrintAjax_PdfName" value="<% = vPdfName %>" />
</div>
<%
End Sub

Sub asResponseResultError()
'************************************************************************
'*	関数名			: Sub asResponseResultError
'*	機能概要		: 異常終了処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
<div style="width: 600px;">
<%
	If apstrMessage = "" Then
		'エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<BR>詳細は、サーバーのアプリケーションイベントログを確認してください。
		Call SendRunReportError()
	Else
		Call asMake_MessageHtml_Height(apstrMessage, "50px")
	End If
%>
	<input type="hidden" id="hidPrintAjax_PdfName" value="" />
</div>
<%
End Sub
%>
