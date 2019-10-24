<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Layer_InputMeisai_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../sff220/default_Common.asp"-->
<!--#INCLUDE FILE="../sff220/default_Control.asp"-->
<!--#INCLUDE FILE="../sff220/estimate_View_Editable.asp"-->
<!--#INCLUDE FILE="../sff220/estimate_View_ReadOnly.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->

<%
'************************************************************************
'*  ファイル名  : estimate_Layer_InputMeisai_Ajax.asp
'*  機能概要    : 見積入力：明細情報入力レイヤーAjax処理のasp
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■変数宣言
Dim apblnIsEditable			'更新モード（新規作成時・更新時にTrue）
Dim apintMeisaiKey			'明細行番号
Dim apMeisaiDataCnt			'明細データ数
Dim apMeisaiDataTbl()		'明細データリスト

	Call asEstimateInputMeisaiAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Layer_InputMeisai_Ajax.asp)")

Sub asEstimateInputMeisaiAjaxMain()
'************************************************************************
'*  関数名      : Sub asEstimateInputMeisaiAjaxMain
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asEstimateInputMeisaiAjaxMain(estimate_Layer_InputMeisai_Ajax.asp)")
	
	If cfTryCInt(Trim(CStr(Request("intEditType"))), 0) = 1 Then
		'ワークデータ一時保存処理
		If afSaveWorkMeisaiData() Then
			Response.Clear()
			Response.ContentType = "text/html"
			Response.Charset = "Shift_JIS"
			
			Response.Write "<input type=""hidden"" id=""estimate_InputMeisai_Ajax_Save_Result"" value=""true"" />"
		Else
			Response.Clear()
			Response.ContentType = "text/html"
			Response.Charset = "Shift_JIS"
			
			Response.Write "<input type=""hidden"" id=""estimate_InputMeisai_Ajax_Save_Result"" value=""false"" />"
			Response.Write "<input type=""hidden"" id=""estimate_InputMeisai_Ajax_Save_Message"" value=""" & apstrMessage & """ />"
			Response.Write "<textarea id=""estimate_InputMeisai_Ajax_Save_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
		End If
	Else
		'データ取得処理
		If afLoadWorkInputMeisaiData() Then
			'HTMLを作成
			Response.Clear()
			Response.ContentType = "text/html"
			Response.Charset = "Shift_JIS"
			
			If apblnIsEditable Then
				Call asCreateEstimate_Editable_InputMeisai()
			Else
				Call asCreateEstimate_ReadOnly_InputMeisai()
			End IF
		Else
			Response.Clear()
			Response.ContentType = "text/html"
			Response.Charset = "Shift_JIS"
			
			Response.Write "<input type=""hidden"" id=""estimate_InputMeisai_Ajax_Result"" value=""false"" />"
			Response.Write "<input type=""hidden"" id=""estimate_InputMeisai_Ajax_Message"" value=""" & apstrMessage & """ />"
			Response.Write "<textarea id=""estimate_InputMeisai_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
		End If
	End If
	
End Sub

Function afLoadWorkInputMeisaiData()
'************************************************************************
'*  関数名      : Function afLoadWorkInputMeisaiData
'*  機能概要    : 画面の明細入力データ取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrEstimateNo			'見積書番号
	
	afLoadWorkInputMeisaiData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Exit Function
	End If
	
	'POSTされた値を取得
	xstrSessionId			 = Trim(CStr(Request("strSessionId")))
	xstrCreateDate			 = Trim(CStr(Request("strCreateDate")))
	xstrShiiresakiCd		 = Trim(CStr(Request("strShiiresakiCd")))
	xstrEstimateNo			 = Trim(CStr(Request("strEstimateNo")))
	apblnIsEditable			 = (cfNullToDefault(Trim(CStr(Request("blnIsEditable"))), "") = "True")
	apintMeisaiKey			 = cfTryCInt(Trim(CStr(Request("intMeisaiKey"))), 0)
	Call asOutputDebugModeLogMessage("afLoadWorkInputMeisaiData(estimate_Layer_InputMeisai_Ajax.asp)" & vbCrLf & _
									":nocache=" & Request("nocache") & vbCrLf & _
									":xstrSessionId=" & xstrSessionId & ",xstrCreateDate=" & xstrCreateDate & _
									",xstrShiiresakiCd=" & xstrShiiresakiCd & ",xstrEstimateNo=" & xstrEstimateNo & vbCrLf & _
									",apblnIsEditable=" & apblnIsEditable & ",apintMeisaiKey=" & apintMeisaiKey)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadWorkInputMeisaiData(estimate_Layer_InputMeisai_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'ワーク明細データの取得処理
	If Not(afGetWorkMeisaiData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, apintMeisaiKey, apMeisaiDataTbl, apMeisaiDataCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afLoadWorkInputMeisaiData = True
	
End Function

Function afSaveWorkMeisaiData()
'************************************************************************
'*  関数名      : Function afSaveWorkMeisaiData
'*  機能概要    : ワークデータ一時保存処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim objBASP
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrEstimateNo			'見積書番号
Dim xintMeisaiDispNo		'表示行番号
Dim xstrUpdateValues(48)
Dim xstrUpdateHeaderValues(19)
Dim xIdx
	
	afSaveWorkMeisaiData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xstrSessionId			 = Trim(CStr(Request("strSessionId")))
	xstrCreateDate			 = Trim(CStr(Request("strCreateDate")))
	xstrShiiresakiCd		 = Trim(CStr(Request("strShiiresakiCd")))
	xstrEstimateNo			 = Trim(CStr(Request("strEstimateNo")))
	apintMeisaiKey			 = cfTryCInt(Trim(CStr(Request("intMeisaiKey"))), 0)
	For xIdx = 0 To 48
		Select Case xIdx
		Case 5,6,7,8,9,11,12,13,18,19,20,21,22,23,24,25,26,27,28,29,30,31,32,33,34,35,42,44,46
			'numeric
			xstrUpdateValues(xIdx)	 = cfNullToDefault(Trim(CStr(Request("strUpdateValues_" & xIdx))), "NULL")
		Case 3,4,10,15,17,36,37,38,39,40,41,43,45,47
			'varcharで変換アリの項目
			xstrUpdateValues(xIdx)	 = objBASP.Base64(Trim(CStr(Request("strUpdateValues_" & xIdx))), 5)
		Case Else
			xstrUpdateValues(xIdx)	 = Trim(CStr(Request("strUpdateValues_" & xIdx)))
		End Select
	Next
	For xIdx = 1 To 19
		Select Case xIdx
		Case 2,19
		'numeric
			xstrUpdateHeaderValues(xIdx)	 = cfNullToDefault(Trim(CStr(Request("strUpdateHeaderValues_" & xIdx))), "NULL")
		Case 3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18
		'varcharで変換アリの項目
			xstrUpdateHeaderValues(xIdx)	 = objBASP.Base64(Trim(CStr(Request("strUpdateHeaderValues_" & xIdx))), 5)
		Case Else
			xstrUpdateHeaderValues(xIdx)	 = Trim(CStr(Request("strUpdateHeaderValues_" & xIdx)))
		End Select
	Next
	
	Set objBASP = Nothing
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afSaveWorkMeisaiData(estimate_Layer_InputMeisai_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	objConn.BeginTrans
	
	'ワークテーブル（ヘッダ）更新(編集フラグ→1)
	If Not(afUpdateWorkHeaderData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, xstrUpdateHeaderValues, 1)) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Function
	End If
	
	If apintMeisaiKey = 0 Then
		'ワーク明細データの登録処理
		If Not(afGetNewMeisaiKey(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, apintMeisaiKey, xintMeisaiDispNo)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		If Not(afInsertWorkMeisaiData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, apintMeisaiKey, xstrUpdateValues, xintMeisaiDispNo)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
	Else
		'ワーク明細データの更新処理
		If Not(afUpdateWorkMeisaiData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, apintMeisaiKey, xstrUpdateValues)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	objConn.CommitTrans
	
	Call cfCloseDatabase
	
	afSaveWorkMeisaiData = True
	
End Function
%>
