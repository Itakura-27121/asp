<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Default_Ajax.asp -->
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
'*  ファイル名  : estimate_Default_Ajax.asp
'*  機能概要    : 見積入力：画面のメインデータAjax処理のasp
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
'■変数宣言
Dim apintTransitFlag		'遷移元フラグ(0:システムポータル、2:業務用商品検索画面から見積作成、3:見積検索から見積選択)
Dim apstrEstimateNo			'処理対象見積書番号
Dim apstrWkCreateDate		'ワーク作成日時
Dim apblnIsNew				'新規モード（新規作成時にTrue）
Dim apblnIsEditable			'更新モード（新規作成時・更新時にTrue）
Dim apstrLastSessionId		'前回編集セッションID
Dim apstrLastCreateDate		'前回編集作成日時
Dim apHeaderDataListCnt			'ヘッダデータ数
Dim apHeaderDataListTbl()		'ヘッダデータリスト
Dim apMeisaiListPageHoukou		'明細リスト検索方向
Dim apMeisaiListRcdNumber		'明細リストデータレコード位置
Dim apMeisaiListRcdCount		'明細リストデータ数
Dim apMeisaiListDataTbl()		'明細リストデータリスト
Dim apMeisaiListSearchResult	'明細リストデータ検索結果
Dim apKaikeiTaniListCnt			'会計単位データ数
Dim apKaikeiTaniListTbl()		'会計単位データリスト

	Call asEstimateAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Default_Ajax.asp)")

Sub asEstimateAjaxMain()
'************************************************************************
'*  関数名      : Sub asEstimateAjaxMain
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asEstimateAjaxMain(estimate_Default_Ajax.asp)")
	'データ取得処理
	If afLoadWorkData() Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		'HTMLを作成
		If apblnIsEditable Then
			Call asCreateEstimate_Editable_Header()
		Else
			Call asCreateEstimate_ReadOnly_Header()
		End IF
	Else
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Response.Write "<input type=""hidden"" id=""estimate_Default_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Default_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<input type=""hidden"" id=""estimate_Default_Ajax_TransitFlag"" value=""" & apintTransitFlag & """ />"
		Response.Write "<textarea id=""estimate_Default_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	End If
	
End Sub

Function afLoadWorkData()
'************************************************************************
'*  関数名      : Function afLoadWorkData
'*  機能概要    : 画面のメインデータ取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加（内容変更フラグ追加） by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim objBASP
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrEstimateNo			'見積書番号
Dim xblnIsUpdate
Dim xstrUpdateHeaderValues(19)
Dim xIdx
	
	afLoadWorkData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apintTransitFlag		 = cfTryCInt(Trim(CStr(Request("intTransitFlag"))), 0)
	apstrEstimateNo			 = cfNullToDefault(Trim(CStr(Request("strDefaultEstimateNo"))), "")
	apstrWkCreateDate		 = cfNullToDefault(Trim(CStr(Request("strDefaultWkCreateDate"))), "")
	apstrLastSessionId		 = cfNullToDefault(Trim(CStr(Request("strDefaultLastSessionId"))), "")
	apstrLastCreateDate		 = cfNullToDefault(Trim(CStr(Request("strDefaultLastCreateDate"))), "")
	apblnIsEditable			 = (cfNullToDefault(Trim(CStr(Request("blnIsEditable"))), "") = "True")
	xstrSessionId			 = Trim(CStr(Request("strSessionId")))
	xstrCreateDate			 = Trim(CStr(Request("strCreateDate")))
	xstrShiiresakiCd		 = Trim(CStr(Request("strShiiresakiCd")))
	xstrEstimateNo			 = Trim(CStr(Request("strEstimateNo")))
	xblnIsUpdate = False
	If (apintTransitFlag = 1 And apblnIsEditable) Or apintTransitFlag = 9 Then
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
	End If
	
	Set objBASP = Nothing
	
	Call asOutputDebugModeLogMessage("afLoadWorkData(estimate_Default_Ajax.asp)" & vbCrLf & _
									":nocache=" & Request("nocache") & vbCrLf & _
									":apintTransitFlag=" & apintTransitFlag & ",apstrEstimateNo=" & apstrEstimateNo & ",apstrWkCreateDate=" & apstrWkCreateDate & _
									",apstrLastSessionId=" & apstrLastSessionId & ",apstrLastCreateDate=" & apstrLastCreateDate & ",apblnIsEditable=" & apblnIsEditable & vbCrLf & _
									",xstrSessionId=" & xstrSessionId & ",xstrCreateDate=" & xstrCreateDate & _
									",xstrShiiresakiCd=" & xstrShiiresakiCd & ",xstrEstimateNo=" & xstrEstimateNo)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadWorkData(estimate_Default_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	objConn.BeginTrans
	
	'ワークテーブル（ヘッダ）更新(編集フラグ→0)
	If (apintTransitFlag = 1 And apblnIsEditable) Or apintTransitFlag = 9 Then
		Call asOutputDebugModeLogMessage("ワークヘッダデータの更新：afLoadWorkData(estimate_Default_Ajax.asp)")
		If Not(afUpdateWorkHeaderData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, xstrUpdateHeaderValues, 0)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	objConn.CommitTrans
	
	objConn.BeginTrans
	
	'更新処理or削除処理のときだけ実テーブル更新
	Select Case apintTransitFlag
	Case 8	'削除
		If Not(afUpdateDeleteFlg(xstrShiiresakiCd, xstrEstimateNo)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		'"削除が終了しました。"
		apstrMessage = MSG_INF002
	Case 9	'更新
		If xstrEstimateNo = P_CON_NEW Then
			'新見積書番号の取得
			If Not(afGetNewEstimateNo(xstrShiiresakiCd, apstrEstimateNo)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
		Else
			apstrEstimateNo = xstrEstimateNo
			xblnIsUpdate = True
		End If
		Call asOutputDebugModeLogMessage("更新処理（ワークTo実テーブル）：afLoadWorkData(estimate_Default_Ajax.asp)")
		If Not(afUpdateByWorkData(xstrSessionId, xstrCreateDate, xstrShiiresakiCd, xstrEstimateNo, apstrEstimateNo)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		'"登録が終了しました。" or "更新が終了しました。"
		apstrMessage = cfIIf(xstrEstimateNo = P_CON_NEW, MSG_INF001, MSG_INF003)
	End Select
	
	'表示用ワークの作成処理
	Select Case apintTransitFlag
	Case 0,8	'新規 or 削除時
		apblnIsNew = True
		apblnIsEditable = True
		apstrEstimateNo = P_CON_NEW
		If apstrLastSessionId = "" Or apstrLastCreateDate = "" Then
			Call asOutputDebugModeLogMessage("ワーク作成：afLoadWorkData(estimate_Default_Ajax.asp)")
			If Not(afInsertWorkHeader_ByUserInfo("")) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
		Else
			Call asOutputDebugModeLogMessage("ワークToワーク更新：afLoadWorkData(estimate_Default_Ajax.asp)")
			If Not(afUpdateWorkKey_ByWork(apstrLastSessionId, apstrLastCreateDate, apstrEstimateNo, False)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Function
			End If
		End If
	Case 2	'業務用商品検索画面から見積作成
		apblnIsNew = True
		apblnIsEditable = True
		apstrEstimateNo = P_CON_NEW
		Call asOutputDebugModeLogMessage("検索結果ワークからワーク作成：afLoadWorkData(estimate_Default_Ajax.asp)")
		If Not(afInsertWork_ByShohinWork(apstrWkCreateDate)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
	Case 3	'見積検索から見積選択
		'更新モード or 閲覧モード
		apblnIsNew = False
		If Not(afCheckEditable(apstrEstimateNo, apblnIsEditable)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		Call asOutputDebugModeLogMessage("引き継ぎ見積書番号からワーク作成：afLoadWorkData(estimate_Default_Ajax.asp)")
		If Not(afInsertWork_ByEstimateNo(apstrEstimateNo)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
	Case Else	'複写登録時 or 更新時
		apblnIsNew = (apintTransitFlag = 1)
		apblnIsEditable = True
		apstrEstimateNo = cfIIf(apintTransitFlag = 1, P_CON_NEW, apstrEstimateNo)
		Call asOutputDebugModeLogMessage("ワークToワーク更新：afLoadWorkData(estimate_Default_Ajax.asp)")
		If Not(afUpdateWorkKey_ByWork(xstrSessionId, xstrCreateDate, apstrEstimateNo, (apintTransitFlag = 1))) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
	End Select
	
	objConn.CommitTrans
	
	'ワークヘッダデータの取得処理
	If Not(afGetWorkHeaderData(apstrSessionId, apstrCreateDate, apstrShiiresakiCd, apstrEstimateNo, apHeaderDataListTbl, apHeaderDataListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	'ワーク明細概要リストデータの取得処理
	apMeisaiListPageHoukou = 0
	apMeisaiListRcdNumber = 0
	If Not(afGetWorkMeisaiInfoList(apstrSessionId, apstrCreateDate, apstrShiiresakiCd, apstrEstimateNo, _
		apMeisaiListPageHoukou, P_CON_PAGE_MAX, apMeisaiListRcdNumber, apMeisaiListRcdCount, apMeisaiListDataTbl, apMeisaiListSearchResult)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	If xblnIsUpdate Then
		'更新時：連絡票絞り込み出力有無判定
		Call asOutputDebugModeLogMessage("afGetExistLimitedPutput：xstrSessionId＝" & xstrSessionId)
		Call asOutputDebugModeLogMessage("afGetExistLimitedPutput：xstrCreateDate＝" & xstrCreateDate)
		Call asOutputDebugModeLogMessage("afGetExistLimitedPutput：xstrShiiresakiCd＝" & xstrShiiresakiCd)
		Call asOutputDebugModeLogMessage("afGetExistLimitedPutput：xstrEstimateNo＝" & xstrEstimateNo)
		Call asOutputDebugModeLogMessage("afGetExistLimitedPutput：apblnExistLimitedPutput＝" & apblnExistLimitedPutput)
		If Not(afGetExistLimitedPutput(apstrSessionId, apstrCreateDate, apstrShiiresakiCd, apstrEstimateNo, apblnExistLimitedPutput)) Then
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	'会計単位データリストの取得処理
	Call asOutputDebugModeLogMessage("会計単位データリストの取得処理：Session(""KokubuGroupType"")＝" & Session("KokubuGroupType"))
	If Not(afGetKaikeiTaniList(apstrShiiresakiCd, apKaikeiTaniListTbl, apKaikeiTaniListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afLoadWorkData = True
	
End Function
%>
