<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_Meisai_Ajax.asp -->
<%
Response.Charset = "Shift_JIS"
SESSION("PROCID") = Request("strSessionProcID")
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Control.asp"-->
<!--#INCLUDE FILE="../tara20/report_ViewMeisai.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_Meisai_Ajax.asp
'*	機能概要		: 売上詳細分析：検索処理ASP
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
'引継パラメータ
Dim apstrWorkCreateDate	'ワーク作成日付
Dim apstrKigyoTenpoCd	'企業店舗CD
Dim apstrExWkCreateDate	'対象日ワーク作成日付
Dim apblnWorkUniticate	'対象期間統一状況
Dim apstrTouGatsudo		'対象月度
Dim apstrZenGatsudo		'前年月度
'画面用変数
Dim apDataListTbl()		'表示データリスト
Dim apDataListCnt		'表示データ件数
Dim apstrTouGatsudoName	'対象月度名称
Dim apstrZenGatsudoName	'前年月度名称
Dim apstrUriageName		'表示条件名称

	Call asMain()

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xlngKigyoCd
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'パラメータ取得
	apstrWorkCreateDate	 = Trim(CStr(Request("strWorkCreateDate")))
	apstrKigyoTenpoCd	 = Trim(CStr(Request("strWorkKigyoTenpoCd")))
	apstrExWkCreateDate	 = Trim(CStr(Request("strWorkExWkCreateDate")))
	apblnWorkUniticate	 = CBool(Trim(CStr(Request("blnWorkUniticate"))))
	apstrTouGatsudo		 = Trim(CStr(Request("strWorkTouGatsudo")))
	apstrZenGatsudo		 = Trim(CStr(Request("strWorkZenGatsudo")))
	apstrUriageName		 = afGetUriageName(cfTryCInt(Request("intWorkUriage"), 2))
	xlngKigyoCd = CLng(Left(apstrKigyoTenpoCd ,9))
	Call asOutputDebugModeLogMessage("asMain(report_Meisai_Ajax.asp):apstrWorkCreateDate=[" & apstrWorkCreateDate & "], apstrKigyoTenpoCd=[" & apstrKigyoTenpoCd & "], apstrExWkCreateDate=[" & apstrExWkCreateDate & "], apblnWorkUniticate=[" & apblnWorkUniticate & "], apstrTouGatsudo=[" & apstrTouGatsudo & "], apstrZenGatsudo=[" & apstrZenGatsudo & "]")
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asMain(report_Meisai_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Call asResponseResultError()
		Exit Sub
	End If
	
	If apblnWorkUniticate Then
		apstrZenGatsudoName = ""
		apstrTouGatsudoName = ""
	Else
		'対象月度名称/前年月度名称の取得
		If Not(afGetGatsudoName(apstrExWkCreateDate, xlngKigyoCd, 0, apstrZenGatsudo, apstrZenGatsudoName)) Then
			Call asResponseResultError()
			Exit Sub
		End If
		If Not(afGetGatsudoName(apstrExWkCreateDate, xlngKigyoCd, 1, apstrTouGatsudo, apstrTouGatsudoName)) Then
			Call asResponseResultError()
			Exit Sub
		End If
	End If
	
	'表示データのSELECT
	If Not(afGetMeisaiDataList(apstrWorkCreateDate, apstrKigyoTenpoCd, apDataListTbl, apDataListCnt)) Then
		Call asResponseResultError()
		Exit Sub
	End If
	
	'終了処理
	Call cfCloseDatabase
	Call asCreateMeisaiDetailHtml()
	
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
