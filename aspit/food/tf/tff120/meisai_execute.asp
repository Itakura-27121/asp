<!-- Rev 12.12.19 meisai_execute.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: meisai_execute.asp
'*  機能概要	: 明細画面の更新処理を実行
'*  備考		:
'*  更新履歴　　: Rev 12.12.19 新規作成　by 井上
'*	           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
'■変数宣言
Dim apstrUpdateKigyoCd
Dim apstrUpdateTenpoCsv
Dim apstrUpdateNyukinbi
Dim apintUpdateTenpoCnt

Dim apstrUpdateData()
Dim apintUpdateIdx


function afUpdate
'************************************************************************
'*  関数名　　: function afUpdate() 
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成　by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
Dim xIdx

	afUpdate = False

	'更新情報取得
	apstrUpdateKigyoCd = Trim(cstr(cfNullToDefault(Request("hidKigyoCd"),"")))
	apstrUpdateTenpoCsv = Trim(cstr(cfNullToDefault(Request("hidTenpoCdCsv"),"")))
	apstrUpdateNyukinbi = Trim(cstr(cfNullToDefault(Request("hidNyukinbi"),"")))
	apintUpdateTenpoCnt = cint(cfNullToZero(Request("hidTenpoCnt")))

	If apintUpdateTenpoCnt <> 0 Then
		Redim apstrUpdateData(2, apintUpdateTenpoCnt - 1)
		for xIdx = 0 to apintUpdateTenpoCnt - 1
			apstrUpdateData(0, xIdx) = cint(cfNullToZero(Request("hidTenpoCd_" & xIdx)))
			If Trim(cstr(cfNullToDefault(Request("hidNyukin_" & xIdx),""))) = "" Then
				apstrUpdateData(1, xIdx) = 0
			Else
				apstrUpdateData(1, xIdx) = ccur(cfNullToZero(Request("hidNyukin_" & xIdx)))
			End If
			apstrUpdateData(2, xIdx) = cfNullToZero(Request("hidKigyoCd_" & xIdx))
		next
	end if

	'締チェック
	If Not(afShimeCheck()) Then
		Exit Function
	End If

	objConn.BeginTrans

	'店舗ごとに更新処理
	apintUpdateIdx = 0
	Do until apintUpdateIdx > apintUpdateTenpoCnt - 1

		if Not(afUpdateData()) then
			objConn.RollbackTrans
			apIntDefault_ErrCd = 99
			Exit Function
		end If
		
		apintUpdateIdx = apintUpdateIdx + 1

	Loop

	objConn.CommitTrans

	afUpdate = True

end function

Function afShimeCheck()
'************************************************************************
'*	関数名			: Function afShimeCheck
'*	機能概要		: 締チェック
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.19  新規作成 by 井上
'*                 : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
Dim xintTempCnt
Dim xarrTempTbl()
Dim xStr

	afShimeCheck = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT"
	xStr = xStr & "       締年月日 AS 最小締年月日"
	xStr = xStr & "  FROM"
	xStr = xStr & "    (SELECT"
	xStr = xStr & "            M_店舗.企業CD"
	xStr = xStr & "           ,M_店舗.店舗CD"
	xStr = xStr & "           ,ISNULL(小口現金締TBL.締年月日,'0000/00/00') AS 締年月日"
	xStr = xStr & "       FROM M_店舗 WITH(NOLOCK)"
	xStr = xSql & "       INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrNyukinbi, apstrSelKigyoCd, apstrSelTenpocsv)
	xStr = xSql & "            ) WK_選択店舗"
	xStr = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD"
	xStr = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	xStr = xStr & "       LEFT JOIN"
	xStr = xStr & "         (SELECT"
	xStr = xStr & "                 企業CD"
	xStr = xStr & "                ,店舗CD"
	xStr = xStr & "                ,ISNULL(MAX(締年月日),'0000/00/00') AS 締年月日"
	xStr = xStr & "            FROM F_小口現金締F WITH(NOLOCK)"
	If apstrUpdateKigyoCd <> 0 Then
		xStr = xStr & "           WHERE 企業CD = " & apstrUpdateKigyoCd
	End If
	xStr = xStr & "           GROUP BY 企業CD,店舗CD"
	xStr = xStr & "         ) 小口現金締TBL"
	xStr = xStr & "         ON M_店舗.企業CD = 小口現金締TBL.企業CD"
	xStr = xStr & "        AND M_店舗.店舗CD = 小口現金締TBL.店舗CD"
	xStr = xStr & "      WHERE 1 = 1 " 
	If apstrUpdateKigyoCd <> 0 Then
		xStr = xStr & "        AND M_店舗.企業CD = " & apstrUpdateKigyoCd
	End If
		xStr = xStr & "        AND M_店舗.店舗CD IN (" & apstrUpdateTenpoCsv & ")"
	xStr = xStr & "    ) WK_TBL"
	xStr = xStr & " WHERE 締年月日 >= '" & apstrUpdateNyukinbi & "'"

	Select Case cfMkArraySearchData(xStr, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afShimeCheck(meisai_execute.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			apIntDefault_ErrCd = 99
			Exit Function
		Case SQL_SUCCESS
			apIntDefault_ErrCd = 5
			Exit Function
	End Select

	afShimeCheck = True
	
End Function

Function afUpdateData()
'************************************************************************
'*	関数名			: Function afUpdateData
'*	機能概要		: F_小口現金入金Fの更新処理
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.19  新規作成 by 井上
'*                 : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
Dim xRecCnt
Dim xErrNo
Dim xErrMsg
Dim xintTempCnt
Dim xarrTempTbl()
Dim xStr

	afUpdateData = False

'エラー時も次のステップへ進む
On Error Resume Next
	
	'----------------------------------------------
	'　データ存在有無チェック
	'----------------------------------------------	
	'SQL文
	xStr = "SELECT 年月日 FROM F_小口現金入金F"
	xStr = xStr & " WHERE 企業CD = " & apstrUpdateData(2, apintUpdateIdx)
	xStr = xStr & "   AND 店舗CD = " & apstrUpdateData(0, apintUpdateIdx)
	xStr = xStr & "   AND 年月日 = '" & apstrUpdateNyukinbi & "'"
	
	Select Case cfMkArraySearchData(xStr, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateData(meisai_execute.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			apIntDefault_ErrCd = 99
			Exit Function
		Case SQL_SUCCESS

			'データが存在する場合、更新処理
			xStr = "UPDATE F_小口現金入金F SET "
			xStr = xStr & " 金額 = " & apstrUpdateData(1, apintUpdateIdx)
			xStr = xStr & ",ﾕｰｻﾞID = '" & apstrLogonUserId & "'"
			xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "'"
			xStr = xStr & " WHERE 企業CD = " & apstrUpdateData(2, apintUpdateIdx)
			xStr = xStr & "   AND 店舗CD = " & apstrUpdateData(0, apintUpdateIdx)
			xStr = xStr & "   AND 年月日 = '" & apstrUpdateNyukinbi & "'"
						
		Case SQL_DATA_NONE

			'今回入金額が0の場合は登録対象外
			If apstrUpdateData(1, apintUpdateIdx) = 0 Then
				afUpdateData = True
				Exit Function
			End If

			'データが存在しない場合、登録処理
			xStr = "INSERT INTO F_小口現金入金F"
			xStr = xStr & " (企業CD"
			xStr = xStr & ",店舗CD"
			xStr = xStr & ",年月日"
			xStr = xStr & ",金額"
			xStr = xStr & ",ﾕｰｻﾞID"
			xStr = xStr & ",更新日付"
			xStr = xStr & ") VALUES ("
			xStr = xStr & " " & apstrUpdateData(2, apintUpdateIdx)
			xStr = xStr & "," & apstrUpdateData(0, apintUpdateIdx)
			xStr = xStr & ",'" & apstrUpdateNyukinbi & "'"
			xStr = xStr & "," & apstrUpdateData(1, apintUpdateIdx)
			xStr = xStr & ",'" & apstrLogonUserId & "'"
			xStr = xStr & ",'" & cfSetDatetime() & "'"
			xStr = xStr & ")"

	End Select

	objConn.EXECUTE xStr, xRecCnt

	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afUpdateData(meisai_execute.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)

	afUpdateData = True
	
End Function
%>