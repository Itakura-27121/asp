<!-- meisai_workupdate.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: meisai_workupdate.asp
'*  機能概要	: 明細画面の更新処理を実行（ワークテーブル）
'*  備考		:
'*  更新履歴　　: Rev 12.11.7 新規作成　by 井上
'*  　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************

Function afUpdate_WorkTable()
'************************************************************************
'*  関数名　　: Function afUpdate_WorkTable
'*  機能概要　: WM_食材管理設定の更新処理
'*  引数　　　: 
'*  戻り値　　: True:正常時、False:異常時
'*  備考　　　: 
'*  更新履歴　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xIdx
Dim xRecCnt

	afUpdate_WorkTable = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 0 To apintUpdateDataCnt - 1
		xStr = "UPDATE WM_食材管理設定 SET "
		xStr = xStr & "  発注支援計算方法 = " & apstrUpdateData(1, xIdx)
		xStr = xStr & ", 発注定量   = " & apstrUpdateData(2, xIdx)
		xStr = xStr & ", 定量日数   = " & apstrUpdateData(3, xIdx)
		xStr = xStr & ", 発注点     = " & apstrUpdateData(4, xIdx)
		xStr = xStr & ", 適正在庫数 = " & apstrUpdateData(5, xIdx)
		xStr = xStr & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xStr = xStr & "   AND 作成日時 = '" & apstrSearchTime & "'"
        xStr = xStr & "   AND 企業食材CD = '" & apstrUpdateData(0, xIdx) & "'"
		'WM_食材管理設定を更新
		objConn.EXECUTE xStr, xRecCnt
		If err<>0 Then
			'DBエラー発生時
			Call csOutputLogTxt(err.number, "afInsert_WorkTable(meisai_workupdate.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			Exit Function
		End If
	Next
	
	afUpdate_WorkTable = True
	
End Function
%>
