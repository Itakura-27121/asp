<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_Search_Ajax.asp -->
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->		
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Control.asp"-->
<!--#INCLUDE FILE="../tara20/report_ViewMeisai.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_Search_Ajax.asp
'*	機能概要		: 売上詳細分析：検索処理ASP
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
'引継パラメータ
Dim apstrTouGatsudo		'対象月度
Dim apstrZenGatsudo		'前年月度
Dim apintUriage			'表示条件（0:総売上(税込)、1:総売上(税抜)、2:純売上(税込)、3:純売上(税抜)）
Dim apstrTenpo			'店舗INDEXリスト
Dim apintShuturyoku		'出力内容（0:店舗明細、1:総合計、2:店舗明細＋総合計）
Dim apstrExWkCreateDate	'対象日ワーク作成日付
Dim apstrZennenDayList	'前年除外日リスト
Dim apstrTounenDayList	'当年除外日リスト
'画面用変数
Dim apstrWorkCreateDate		'ワーク作成日付
Dim apDataListTbl()			'表示データリスト
Dim apDataListCnt			'表示データ件数
Dim apTenpoNameTbl()		'店舗名SELECT用データリスト
Dim apTenpoNameCnt			'店舗名SELECT用データ件数
Dim apstrKigyoTenpoCd		'店舗名SELECT初期選択値
Dim apstrUriageName			'表示条件名称
Dim apstrTouGatsudoName		'対象月度名称
Dim apstrZenGatsudoName		'前年月度名称
Dim apstrZenExcludeName		'前年除外日名称
Dim apstrTouExcludeName		'当年除外日名称
Dim apblnWorkUniticate		'対象期間統一状況

	Call asMain()

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xKigyoInfoCnt
Dim xKigyoInfoTbl()
Dim xintKessanDay
Dim xintGatsudoFlg
Dim xlngKigyoCd
Dim xstrZennenF
Dim xstrZennenT
Dim xstrTounenF
Dim xstrTounenT
Dim xintShuturyoku
Dim xIdx
	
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
	If apblnIsTenpo Then
		apstrTenpo = "0"
	End If
	apstrWorkCreateDate = apstrCreateDate
	apstrZenExcludeName = afGetExcludeName(apstrZennenDayList,99)
	apstrTouExcludeName = afGetExcludeName(apstrTounenDayList,99)
	apstrUriageName = afGetUriageName(apintUriage)
	Call asOutputDebugModeLogMessage("asMain(report_Search_Ajax.asp):apstrTouGatsudo=[" & apstrTouGatsudo & "], apintUriage=[" & apintUriage & "], apstrTenpo=[" & apstrTenpo & "], apintShuturyoku=[" & apintShuturyoku & "]")
	Call asOutputDebugModeLogMessage("asMain(report_Search_Ajax.asp):apstrZennenDayList=[" & apstrZennenDayList & "]")
	Call asOutputDebugModeLogMessage("asMain(report_Search_Ajax.asp):apstrTounenDayList=[" & apstrTounenDayList & "]")
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asMain(report_Search_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Call asResponseResultError()
		Exit Sub
	End If
	
	If apstrExWkCreateDate = "" Then
		'日付情報ワーク作成
		apstrExWkCreateDate = apstrWorkCreateDate
		'企業マスタの情報を取得
		If Not(afGetKessanDayGatsudoFlg(apstrTenpo, xKigyoInfoTbl, xKigyoInfoCnt)) Then
			Call asResponseResultError()
			Call cfCloseDatabase
			Exit Sub
		End If
		If xKigyoInfoCnt = 1 Then
			apblnWorkUniticate = True
		Else
			If Not(afGetKigyoInfoTbl(apstrTenpo, xKigyoInfoTbl, xKigyoInfoCnt)) Then
				Call asResponseResultError()
				Call cfCloseDatabase
				Exit Sub
			End If
			apblnWorkUniticate = False
		End If
		
		'対象日ワークデータ作成
		For xIdx = 0 To UBound(xKigyoInfoTbl, 2)
			xintKessanDay = CInt(xKigyoInfoTbl(0,xIdx))
			xintGatsudoFlg = CInt(xKigyoInfoTbl(1,xIdx))
			If apblnWorkUniticate Then
				xlngKigyoCd = 0
			Else
				xlngKigyoCd = CLng(xKigyoInfoTbl(2,xIdx))
			End If
			
			Call csGetGetudoDate(apstrZenGatsudo, xintKessanDay, xintGatsudoFlg, xstrZennenF, xstrZennenT)
			Call csGetGetudoDate(apstrTouGatsudo, xintKessanDay, xintGatsudoFlg, xstrTounenF, xstrTounenT)
			
			'前年の情報を登録
			If Not(afInsertDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 0, xstrZennenF, xstrZennenT, apintUriage, apstrTenpo)) Then
				Call asResponseResultError()
				Call cfCloseDatabase
				Exit Sub
			End If
			'当年の情報を登録
			If Not(afInsertDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 1, xstrTounenF, xstrTounenT, apintUriage, apstrTenpo)) Then
				Call asResponseResultError()
				Call cfCloseDatabase
				Exit Sub
			End If
		Next
	Else
		apblnWorkUniticate = True
		xlngKigyoCd = 0
		'除外日のフラグ更新
		If apstrZennenDayList <> "" Then
			If Not(afUpdateZeroDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 0, apstrZennenDayList)) Then
				Call asResponseResultError()
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
		If apstrTounenDayList <> "" Then
			If Not(afUpdateZeroDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 1, apstrTounenDayList)) Then
				Call asResponseResultError()
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
	End If
	
	'総合計出力判定処理
	xintShuturyoku = apintShuturyoku
	If xintShuturyoku > 0 Then
		If apblnWorkUniticate Then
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
	
	'ワークにINSERT
	If xintShuturyoku > -1 Then
		If Not(afInsertWorkLogic(apstrWorkCreateDate, apstrExWkCreateDate, apstrTouGatsudo, apintUriage, apstrTenpo, xintShuturyoku, apstrZennenDayList, apstrTounenDayList)) Then
			Call asResponseResultError()
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	'店舗SELECTデータの取得
	If Not(afGetTenpoNameList(apstrWorkCreateDate, apintShuturyoku, apTenpoNameTbl, apTenpoNameCnt)) Then
		Call asResponseResultError()
		Call cfCloseDatabase
		Exit Sub
	End If
	apstrKigyoTenpoCd = apTenpoNameTbl(0, 0)
	If apblnWorkUniticate Then
		xlngKigyoCd = 0
	Else
		xlngKigyoCd = CLng(Left(apstrKigyoTenpoCd ,9))
	End If
	
	'対象月度名称/前年月度名称の取得
	If Not(afGetGatsudoName(apstrExWkCreateDate, xlngKigyoCd, 0, apstrZenGatsudo, apstrZenGatsudoName)) Then
		Call asResponseResultError()
		Call cfCloseDatabase
		Exit Sub
	End If
	If Not(afGetGatsudoName(apstrExWkCreateDate, xlngKigyoCd, 1, apstrTouGatsudo, apstrTouGatsudoName)) Then
		Call asResponseResultError()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'表示データのSELECT
	If Not(afGetMeisaiDataList(apstrWorkCreateDate, apstrKigyoTenpoCd, apDataListTbl, apDataListCnt)) Then
		Call asResponseResultError()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'終了処理
	Call cfCloseDatabase
	Call asCreateMeisaiHtml()
	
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
	Call asMake_MessageHtml_Height(apstrMessage, "50px")
%>
	<input type="hidden" id="hidExcludeSettingAjax_Result" value="1" />
</div>
<%
End Sub
%>
