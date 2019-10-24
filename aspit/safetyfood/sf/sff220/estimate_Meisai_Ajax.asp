<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Meisai_Ajax.asp -->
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
'*	ファイル名		: estimate_Meisai_Ajax.asp
'*	機能概要		: 見積入力：画面の明細リストデータAjax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■変数宣言
Dim apblnIsEditable				'更新モード（新規作成時・更新時にTrue）
Dim apintEditType				'0:ページ遷移、1:行を↑に、2:行を↓に、3:行削除
Dim apMeisaiListPageHoukou		'明細リスト検索方向
Dim apMeisaiListRcdNumber		'明細リストデータレコード位置
Dim apMeisaiListRcdCount		'明細リストデータ数
Dim apMeisaiListDataTbl()		'明細リストデータリスト
Dim apMeisaiListSearchResult	'明細リストデータ検索結果

	Call asEstimateMeisaiAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Meisai_Ajax.asp)")

Sub asEstimateMeisaiAjaxMain()
'************************************************************************
'*	関数名			: Sub asEstimateMeisaiAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asEstimateMeisaiAjaxMain(estimate_Meisai_Ajax.asp)")
	'データ取得処理
	If afLoadWorkMeisaiData() Then
		'HTMLを作成
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		If apblnIsEditable Then
			Call asCreateEstimate_Editable_MeisaiList()
		Else
			Call asCreateEstimate_ReadOnly_MeisaiList()
		End IF
	Else
		If apintEditType > 0 And apstrMessage = MSG_ERR001 Then
			If apintEditType = 3 Then
				apstrMessage = "明細削除時にエラーが発生しました"
			Else
				apstrMessage = "明細行変更時にエラーが発生しました"
			End If
		End If
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Response.Write "<input type=""hidden"" id=""estimate_Meisai_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Meisai_Ajax_EditType"" value=""" & apintEditType & """ />"
		Response.Write "<input type=""hidden"" id=""estimate_Meisai_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Meisai_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	End If
	
End Sub

Function afLoadWorkMeisaiData()
'************************************************************************
'*	関数名			: Function afLoadWorkMeisaiData
'*	機能概要		: 画面の明細リストデータ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim objBASP
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrEstimateNo			'見積書番号
Dim xintMeisaiKey			'明細行番号
Dim xintMeisaiKeyUp			'明細行番号（↑）
Dim xintMeisaiKeyDown		'明細行番号（↓）
Dim xintMeisaiDispNo		'表示行番号
Dim xintMeisaiDispNoUp		'表示行番号（↑）
Dim xintMeisaiDispNoDown	'表示行番号（↓）
Dim xMeisaiDataCnt
Dim xMeisaiDataTbl()
Dim xstrUpdateHeaderValues(19)
Dim xIdx
	
	afLoadWorkMeisaiData = False
	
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
	apintEditType			 = cfTryCInt(Trim(CStr(Request("intEditType"))), 0)
	xintMeisaiKey			 = cfTryCInt(Trim(CStr(Request("intMeisaiKey"))), 0)
	apMeisaiListPageHoukou   = cfTryCInt(Trim(CStr(Request("intPageHoukou"))), 0)
	apMeisaiListRcdNumber    = cfTryCLng(Trim(CStr(Request("lngRcdNumber"))), 0)
	If apintEditType > 0 Then
		
		Set objBASP = Server.CreateObject("BASP21")
		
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
		
	End If
	Call asOutputDebugModeLogMessage("afLoadWorkMeisaiData(estimate_Meisai_Ajax.asp)" & vbCrLf & _
									":nocache=" & Request("nocache") & vbCrLf & _
									":xstrSessionId=" & xstrSessionId & ",xstrCreateDate=" & xstrCreateDate & _
									",xstrShiiresakiCd=" & xstrShiiresakiCd & ",xstrEstimateNo=" & xstrEstimateNo & vbCrLf & _
									",apblnIsEditable=" & apblnIsEditable & ",apintEditType=" & apintEditType & ",xintMeisaiKey=" & xintMeisaiKey & vbCrLf & _
									",apMeisaiListPageHoukou=" & apMeisaiListPageHoukou & ",apMeisaiListRcdNumber=" & apMeisaiListRcdNumber)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadWorkMeisaiData(estimate_Meisai_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If apintEditType > 0 Then
		
		objConn.BeginTrans
		
		'ワークテーブル（ヘッダ）更新(編集フラグ→1)
		If Not(afUpdateWorkHeaderData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, xstrUpdateHeaderValues, 1)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'編集処理
		Select Case apintEditType
		Case 1,2
			If Not(afGetWorkMeisaiData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, xintMeisaiKey, xMeisaiDataTbl, xMeisaiDataCnt)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
			xintMeisaiDispNo = CInt(xMeisaiDataTbl(49, 0))
			If apintEditType = 1 Then
				'行を↑に
				xintMeisaiKeyUp = xintMeisaiKey
				xintMeisaiDispNoUp = (xintMeisaiDispNo - 1)
				xintMeisaiDispNoDown = xintMeisaiDispNo
				If Not(afGetWorkMeisaiKeyByMeisaiDispNo(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, (xintMeisaiDispNo - 1), xintMeisaiKeyDown)) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					Exit Function
				End If
			Else
				'行を↓に
				xintMeisaiKeyDown = xintMeisaiKey
				xintMeisaiDispNoDown = (xintMeisaiDispNo + 1)
				xintMeisaiDispNoUp = xintMeisaiDispNo
				If Not(afGetWorkMeisaiKeyByMeisaiDispNo(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, (xintMeisaiDispNo + 1), xintMeisaiKeyUp)) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					Exit Function
				End If
			End IF
			'表示行番号更新（↑）
			If Not(afUpdateWorkMeisaiDispNo(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, xintMeisaiKeyUp, xintMeisaiDispNoUp)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
			'表示行番号更新（↓）
			If Not(afUpdateWorkMeisaiDispNo(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, xintMeisaiKeyDown, xintMeisaiDispNoDown)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
		Case 3 '行削除
			If Not(afDeleteWorkMeisaiData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, xintMeisaiKey)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
			'表示行番号ソート
			If Not(afUpdateWorkMeisai_SortMeisaiDispNo(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
		End Select
		
		objConn.CommitTrans
		
	End If
	
	'ワーク明細概要リストデータの取得処理
	If Not(afGetWorkMeisaiInfoList(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, _
		apMeisaiListPageHoukou, P_CON_PAGE_MAX, apMeisaiListRcdNumber, apMeisaiListRcdCount, apMeisaiListDataTbl, apMeisaiListSearchResult)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afLoadWorkMeisaiData = True
	
End Function
%>
