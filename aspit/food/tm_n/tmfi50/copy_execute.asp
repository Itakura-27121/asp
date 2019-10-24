<%@ Language=VBScript %>
<% Option Explicit %>
<!-- copy_execute.asp -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : copy_execute.asp
'*  機能概要    : 複写登録の実行処理
'*  備考        :
'*  更新履歴    : Rev 12.11.7 新規作成 by 井上
'*              : Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrSessionID				    'SESSIONID
Dim apstrSysDate				    'システム日

Dim apstrLogonKigyoCd			    '企業CD
Dim apstrLogonId                    'ﾛｸﾞｲﾝﾕｰｻﾞID

Dim apintExe_CopyMotoSetteiTani     '複写元設定単位
Dim apstrExe_CopyMotoGyotai         '複写元業態名
Dim apintExe_CopyMotoTenpo          '複写元店舗名
Dim apintExe_CopySakiSetteiTani     '複写先設定単位
Dim apstrExe_CopySakiTarget         '複写先CD(文字列)
Dim apintExe_CopySakiCd             '複写先CD
Dim apintExe_DataCnt                '複写先件数

Dim apintIdx

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: ﾒｲﾝ処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.11.7  新規作成 by 井上
'************************************************************************

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
		
	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	apstrLogonKigyoCd	= Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apstrLogonId        = Session("LOGONID")                   'ﾛｸﾞｲﾝﾕｰｻﾞID
	
	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
    apintExe_CopyMotoSetteiTani      = CInt(Trim(CStr(Request("CopyMotoSetteiTani"))))     '複写元設定単位
    apstrExe_CopyMotoGyotai          = Trim(CStr(Request("CopyMotoGyotai")))               '複写元業態名
    apintExe_CopyMotoTenpo           = CInt(Trim(CStr(Request("CopyMotoTenpo"))))          '複写元店舗名
    apintExe_CopySakiSetteiTani      = CInt(Trim(CStr(Request("CopySakiSetteiTani"))))     '複写先設定単位
	
	apstrExe_CopySakiTarget = Trim(CStr(Request("CopyTarget")))
	apintExe_CopySakiCd     = Split(apstrExe_CopySakiTarget, ",")
    apintExe_DataCnt        = UBound(apintExe_CopySakiCd)                               '複写先件数
    
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If Not(cfConnectDatabase) Then
		Call asMakehtml(MSG_ERR001)
		Response.End()
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	For apintIdx = 0 To apintExe_DataCnt
	
		'該当データを履歴テーブルに登録する
		If Not(afFukusyaInsert_RirekiTable()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asMakehtml(MSG_ERR001)
			Response.End()
			Exit Sub
		End If

		'該当データをM_食材管理設定に登録する
		If Not(afFukusyaInsertData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asMakehtml(MSG_ERR001)
			Response.End()
			Exit Sub
		End If
    Next

	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
	Call asMakehtml("複写登録が完了しました")
	
End Sub

Function afFukusyaInsert_RirekiTable()
'************************************************************************
'*  関数名　　: Function afFukusyaInsert_RirekiTable
'*  機能概要　: M_履歴_食材管理設定への登録処理(複写登録時)
'*  引数　　　: 
'*  戻り値　　: True:正常時、False:異常時
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xRecCnt
Dim xErrNo
Dim xErrMsg
Dim xStr

	afFukusyaInsert_RirekiTable = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO M_履歴_食材管理設定 "
	xStr = xStr & " ( 変更日付 "
	xStr = xStr & " , 企業CD "
	xStr = xStr & " , 業態CD "
	xStr = xStr & " , 店舗CD "
	xStr = xStr & " , 部門CD "
	xStr = xStr & " , 企業食材CD "
	xStr = xStr & " , 発注支援計算方法 "
	xStr = xStr & " , 発注定量 "
	xStr = xStr & " , 定量日数 "
	xStr = xStr & " , 発注点 "
	xStr = xStr & " , 適正在庫数 "
	xStr = xStr & " , ﾕｰｻﾞID "
	xStr = xStr & " , 更新日付 ) "
	xStr = xStr & "SELECT"
	xStr = xStr & "   '" & cfSetDatetime() & "'"
	xStr = xStr & " , M_食材管理設定.企業CD"
	xStr = xStr & " , M_食材管理設定.業態CD"
	xStr = xStr & " , M_食材管理設定.店舗CD"
	xStr = xStr & " , M_食材管理設定.部門CD"
	xStr = xStr & " , M_食材管理設定.企業食材CD"
	xStr = xStr & " , M_食材管理設定.発注支援計算方法"
	xStr = xStr & " , M_食材管理設定.発注定量"
	xStr = xStr & " , M_食材管理設定.定量日数"
	xStr = xStr & " , M_食材管理設定.発注点"
	xStr = xStr & " , M_食材管理設定.適正在庫数"
	xStr = xStr & " , M_食材管理設定.ﾕｰｻﾞID"
	xStr = xStr & " , M_食材管理設定.更新日付"
	xStr = xStr & "  FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & " WHERE M_食材管理設定.企業CD = " & apstrLogonKigyoCd
	Select Case apintExe_CopySakiSetteiTani
	Case 2
		xStr = xStr & " AND M_食材管理設定.業態CD = " & apintExe_CopySakiCd(apintIdx)
		xStr = xStr & " AND M_食材管理設定.店舗CD = 0"
	Case 3
		xStr = xStr & " AND M_食材管理設定.業態CD = 0"
		xStr = xStr & " AND M_食材管理設定.店舗CD = " & apintExe_CopySakiCd(apintIdx)
	End Select

	'M_履歴_食材管理設定に登録
	objConn.EXECUTE xStr, xRecCnt

	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afFukusyaInsert_RirekiTable(copy_execute.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afFukusyaInsert_RirekiTable = True
	
End Function

Function afFukusyaInsertData()
'************************************************************************
'*  関数名      : Function afFukusyaInsertData
'*  機能概要    : M_食材管理設定の登録処理(複写登録時)
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.11.7  新規作成 by 井上
'*              : Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************
Dim xRecCnt
Dim xErrNo
Dim xErrMsg
Dim xStr

	afFukusyaInsertData = False

'エラー時も次のステップへ進む
On Error Resume Next

		
	'----------------------------------------------
	'　削除処理
	'----------------------------------------------	
	'SQL文
	xStr = "DELETE M_食材管理設定"
	xStr = xStr & " WHERE M_食材管理設定.企業CD = " & apstrLogonKigyoCd
	Select Case apintExe_CopySakiSetteiTani 
	Case 2
		xStr = xStr & " AND M_食材管理設定.業態CD = " & apintExe_CopySakiCd(apintIdx)
		xStr = xStr & " AND M_食材管理設定.店舗CD = 0"
	Case 3
		xStr = xStr & " AND M_食材管理設定.業態CD = 0"
		xStr = xStr & " AND M_食材管理設定.店舗CD = " & apintExe_CopySakiCd(apintIdx)
	End Select
	
	'M_食材管理設定から該当データを削除
	objConn.EXECUTE xStr, xRecCnt

	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afFukusyaInsertData(copy_execute.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)


	'----------------------------------------------
	'　登録処理
	'----------------------------------------------	
	'SQL文
	xStr = "INSERT INTO M_食材管理設定 "
	xStr = xStr & " ( 企業CD "
	xStr = xStr & " , 業態CD "
	xStr = xStr & " , 店舗CD "
	xStr = xStr & " , 部門CD "
	xStr = xStr & " , 企業食材CD "
	xStr = xStr & " , 発注支援計算方法 "
	xStr = xStr & " , 発注定量 "
	xStr = xStr & " , 定量日数 "
	xStr = xStr & " , 発注点 "
	xStr = xStr & " , 適正在庫数 "
	xStr = xStr & " , ﾕｰｻﾞID "
	xStr = xStr & " , 更新日付 ) "
	xStr = xStr & "SELECT "
	xStr = xStr & " M_食材管理設定.企業CD"
	Select Case apintExe_CopySakiSetteiTani
	Case 2
		xStr = xStr & "," & apintExe_CopySakiCd(apintIdx)
		xStr = xStr & ",0"
	Case 3
		xStr = xStr & ",0"
		xStr = xStr & "," & apintExe_CopySakiCd(apintIdx)
	End Select
	xStr = xStr & " , M_食材管理設定.部門CD"
	xStr = xStr & " , M_食材管理設定.企業食材CD"
	xStr = xStr & " , M_食材管理設定.発注支援計算方法"
	xStr = xStr & " , M_食材管理設定.発注定量"
	xStr = xStr & " , M_食材管理設定.定量日数"
	xStr = xStr & " , M_食材管理設定.発注点"
	xStr = xStr & " , M_食材管理設定.適正在庫数"
	xStr = xStr & " , '" & apstrLogonId & "'"
	xStr = xStr & " , '" & cfSetDatetime() & "'"
	xStr = xStr & "  FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & " WHERE M_食材管理設定.企業CD = " & apstrLogonKigyoCd
	Select Case apintExe_CopyMotoSetteiTani
	Case 1
		xStr = xStr & "   AND M_食材管理設定.業態CD = 0"
		xStr = xStr & "   AND M_食材管理設定.店舗CD = 0"
	Case 2
		xStr = xStr & "   AND M_食材管理設定.業態CD = " & CInt(Right(apstrExe_CopyMotoGyotai,4))
		xStr = xStr & "   AND M_食材管理設定.店舗CD = 0"
	Case 3
		xStr = xStr & "   AND M_食材管理設定.業態CD = 0"
		xStr = xStr & "   AND EXISTS"
		xStr = xStr & "       (SELECT 'X'"
		xStr = xStr & "          FROM MT_店舗選択表示 WITH(NOLOCK)"
		xStr = xStr & "         WHERE MT_店舗選択表示.表示企業CD = " & apstrLogonKigyoCd
		xStr = xStr & "           AND MT_店舗選択表示.表示店舗CD = M_食材管理設定.店舗CD"
		xStr = xStr & "           AND MT_店舗選択表示.表示順 = " & apintExe_CopyMotoTenpo
		xStr = xStr & "       )"
	End Select
	'使用食材チェック部分ここから
	Select Case apintExe_CopySakiSetteiTani
	Case 2
		xStr = xStr & "   AND EXISTS "
		xStr = xStr & "      (SELECT 'X' "
		xStr = xStr & "         FROM "
		xStr = xStr & "        (SELECT"
		xStr = xStr & "                VM_企業業態食材WK.企業CD"
		xStr = xStr & "              , VM_企業業態食材WK.業態CD"
		xStr = xStr & "              , VM_企業業態食材WK.企業食材CD"
		xStr = xStr & "              , VM_企業業態食材WK.新仕入先開始日"
		xStr = xStr & "              , M_業者企業食材.取扱開始日"
		xStr = xStr & "              , " & cfGetMinVarchar2("VM_企業業態食材WK.取扱終了日_発注仕入", "M_業者企業食材.取扱終了日", "'9999/99/99'") & " AS 取扱終了日"
		xStr = xStr & "              , 新M_業者企業食材.取扱開始日 AS 新取扱開始日"
		xStr = xStr & "              , " & cfGetMinVarchar2("VM_企業業態食材WK.取扱終了日_発注仕入", "新M_業者企業食材.取扱終了日", "'9999/99/99'") & " AS 新取扱終了日"
		xStr = xStr & "           FROM M_業者企業食材 新M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "          RIGHT JOIN M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "          RIGHT JOIN"
		xStr = xStr & "               (SELECT"
		xStr = xStr & "                       M_企業.企業CD,M_企業.企業名称"
		xStr = xStr & "                     , M_業態.業態CD"
		xStr = xStr & "                     , M_企業食材.企業食材CD"
		xStr = xStr & "                     , M_企業食材.新仕入先開始日"
		xStr = xStr & "                     , M_企業食材.旧食材ID"
		xStr = xStr & "                     , M_企業食材.新食材ID"
		xStr = xStr & "                     , CASE WHEN M_企業食材.半製品区分=1 AND ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入,'')='' "
		xStr = xStr & "                            THEN NULL "
		xStr = xStr & "                            ELSE ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') "
		xStr = xStr & "                       END 取扱終了日_発注仕入"
		xStr = xStr & "                  FROM M_企業 WITH(NOLOCK)"
		xStr = xStr & "                 INNER JOIN M_企業食材 WITH(NOLOCK)"
		xStr = xStr & "                    ON M_企業.企業CD = M_企業食材.企業CD"
		xStr = xStr & "                 INNER JOIN M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "                    ON M_企業食材.企業CD = M_業者企業食材.企業CD"
		xStr = xStr & "                   AND CASE WHEN 新仕入先開始日 <= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
		xStr = xStr & "                            THEN M_企業食材.新食材ID"
		xStr = xStr & "                            ELSE M_企業食材.旧食材ID"
		xStr = xStr & "                       END = M_業者企業食材.食材ID"
		xStr = xStr & "                   AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD"
		xStr = xStr & "                 INNER JOIN M_業態 WITH(NOLOCK)"
		xStr = xStr & "                    ON M_業態.企業CD = M_企業.企業CD"
		xStr = xStr & "                  LEFT JOIN (SELECT * FROM M_使用食材選択 WITH(NOLOCK) WHERE 区分=0) WK_業者使用食材"
		xStr = xStr & "                    ON M_企業食材.企業CD = WK_業者使用食材.企業CD"
		xStr = xStr & "                   AND M_業態.業態CD = WK_業者使用食材.KeyCD"
		xStr = xStr & "                   AND M_企業食材.企業食材CD = WK_業者使用食材.企業食材CD"
		xStr = xStr & "                  LEFT JOIN M_業態別食材終了日設定 WITH(NOLOCK)"
		xStr = xStr & "                    ON M_業態別食材終了日設定.企業CD = M_業態.企業CD"
		xStr = xStr & "                   AND M_業態別食材終了日設定.業態CD = M_業態.業態CD"
		xStr = xStr & "                   AND M_業態別食材終了日設定.企業食材CD = M_企業食材.企業食材CD"
		xStr = xStr & "                 WHERE WK_業者使用食材.企業食材CD IS NULL"
		xStr = xStr & "               ) AS VM_企業業態食材WK"
		xStr = xStr & "             ON M_業者企業食材.食材ID = VM_企業業態食材WK.旧食材ID"
		xStr = xStr & "            AND M_業者企業食材.企業CD = VM_企業業態食材WK.企業CD"
		xStr = xStr & "             ON 新M_業者企業食材.食材ID = VM_企業業態食材WK.新食材ID" 
		xStr = xStr & "            AND 新M_業者企業食材.企業CD = VM_企業業態食材WK.企業CD"
		xStr = xStr & "          WHERE ( (M_業者企業食材.業者食材CD IS NOT NULL AND M_業者企業食材.業者食材CD <> '')"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  (M_業者企業食材.業者食材名称 IS NOT NULL AND M_業者企業食材.業者食材名称 <> '')"
		xStr = xStr & "                )"
		xStr = xStr & "             OR ( (新M_業者企業食材.業者食材CD IS NOT NULL AND 新M_業者企業食材.業者食材CD <> '')"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  (新M_業者企業食材.業者食材名称 IS NOT NULL AND 新M_業者企業食材.業者食材名称 <> '')"
		xStr = xStr & "                )"
		xStr = xStr & "        ) WK_TBL"
		xStr = xStr & "        WHERE WK_TBL.企業CD = " & apstrLogonKigyoCd
		xStr = xStr & "          AND WK_TBL.業態CD = " & apintExe_CopySakiCd(apintIdx)
		xStr = xStr & "          AND M_食材管理設定.企業食材CD = WK_TBL.企業食材CD"
		xStr = xStr & "          AND ( ( WK_TBL.新仕入先開始日 <= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.新取扱開始日 <= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.新取扱終了日 >= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                )"
		xStr = xStr & "                OR"
		xStr = xStr & "                ( WK_TBL.新仕入先開始日 > '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.取扱開始日 <= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.取扱終了日 >= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                )"
		xStr = xStr & "              )"
		xStr = xStr & "      )"
	Case 3
		xStr = xStr & "   AND EXISTS"
		xStr = xStr & "      (SELECT 'X' "
		xStr = xStr & "         FROM "
		xStr = xStr & "        (SELECT "
		xStr = xStr & "                VM_企業店舗食材WK.企業CD"
		xStr = xStr & "              , VM_企業店舗食材WK.店舗CD"
		xStr = xStr & "              , CONVERT(varchar, VM_企業店舗食材WK.企業食材CD) AS 企業食材CD"
		xStr = xStr & "              , VM_企業店舗食材WK.新仕入先開始日"
		xStr = xStr & "              , M_業者企業食材.取扱開始日"
		xStr = xStr & "              , " & cfGetMinVarchar3("VM_企業店舗食材WK.取扱終了日_発注仕入", "M_業者企業食材.取扱終了日", "M_業者企業食材.取引終了日", "'9999/99/99'") & " AS 取扱終了日"
		xStr = xStr & "              , 新M_業者企業食材.取扱開始日 新取扱開始日"
		xStr = xStr & "              , " & cfGetMinVarchar3("VM_企業店舗食材WK.取扱終了日_発注仕入", "新M_業者企業食材.取扱終了日", "新M_業者企業食材.取引終了日", "'9999/99/99'") & " AS 新取扱終了日"
		xStr = xStr & "           FROM "
		xStr = xStr & "               (SELECT VM_企業店舗食材TMP.* "
		xStr = xStr & "                  FROM "
		xStr = xStr & "                      (SELECT M_店舗.企業CD"
		xStr = xStr & "                            , M_店舗.店舗CD"
		xStr = xStr & "                            , M_企業食材.企業食材CD"
		xStr = xStr & "                            , M_店舗.業態CD"
		xStr = xStr & "                            , M_企業食材.半製品区分"
		xStr = xStr & "                            , CASE"
		xStr = xStr & "                                  WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.新仕入先開始日"
		xStr = xStr & "                                  WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.新仕入先開始日 IS NOT NULL THEN M_食材地区単価.新仕入先開始日"
		xStr = xStr & "                                  ELSE M_企業食材.新仕入先開始日"
		xStr = xStr & "                              END 新仕入先開始日"
		xStr = xStr & "                            , CASE"
		xStr = xStr & "                                  WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.旧食材ID"
		xStr = xStr & "                                  WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.旧食材ID IS NOT NULL THEN M_食材地区単価.旧食材ID"
		xStr = xStr & "                                  ELSE M_企業食材.旧食材ID"
		xStr = xStr & "                              END 旧食材ID"
		xStr = xStr & "                            , CASE"
		xStr = xStr & "                                  WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.新食材ID"
		xStr = xStr & "                                  WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.新食材ID IS NOT NULL THEN M_食材地区単価.新食材ID"
		xStr = xStr & "                                  ELSE M_企業食材.新食材ID"
		xStr = xStr & "                              END 新食材ID"
		xStr = xStr & "                            , CASE WHEN M_企業食材.配送区分=1 THEN ISNULL(M_配送店舗設定.配送部門CD,0) ELSE M_企業食材.配送部門CD END 配送部門CD"
		xStr = xStr & "                            , CASE WHEN M_企業食材.半製品区分=1 AND ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入,'')='' AND ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入,'')='' "
		xStr = xStr & "                                   THEN NULL "
		xStr = xStr & "                                   ELSE " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_業態別食材終了日設定.取扱終了日_発注仕入", "'9999/99/99'")
		xStr = xStr & "                              END 取扱終了日_発注仕入"
		xStr = xStr & "                         FROM M_店舗 WITH(NOLOCK)"
		xStr = xStr & "                        INNER JOIN M_企業食材 WITH(NOLOCK)"
		xStr = xStr & "                           ON M_店舗.企業CD = M_企業食材.企業CD "
		xStr = xStr & "                         LEFT JOIN M_食材地区単価 WITH(NOLOCK)"
		xStr = xStr & "                           ON M_店舗.企業CD = M_食材地区単価.企業CD "
		xStr = xStr & "                          AND M_店舗.地区CD = M_食材地区単価.地区CD "
		xStr = xStr & "                          AND M_企業食材.企業食材CD = M_食材地区単価.企業食材CD"
		xStr = xStr & "                         LEFT JOIN M_食材店舗単価 WITH(NOLOCK)"
		xStr = xStr & "                           ON M_店舗.企業CD = M_食材店舗単価.企業CD "
		xStr = xStr & "                          AND M_店舗.店舗CD = M_食材店舗単価.店舗CD "
		xStr = xStr & "                          AND M_企業食材.企業食材CD = M_食材店舗単価.企業食材CD"
		xStr = xStr & "                         LEFT JOIN M_配送店舗設定 WITH(NOLOCK)"
		xStr = xStr & "                           ON M_店舗.企業CD = M_配送店舗設定.企業CD "
		xStr = xStr & "                          AND M_店舗.店舗CD = M_配送店舗設定.店舗CD "
		xStr = xStr & "                        INNER JOIN M_企業"
		xStr = xStr & "                           ON M_店舗.企業CD = M_企業.企業CD"
		xStr = xStr & "                         LEFT JOIN M_店舗別食材終了日設定 WITH(NOLOCK)"
		xStr = xStr & "                           ON M_店舗.企業CD = M_店舗別食材終了日設定.企業CD"
		xStr = xStr & "                          AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD"
		xStr = xStr & "                          AND M_企業食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD"
		xStr = xStr & "                         LEFT JOIN M_業態別食材終了日設定 WITH(NOLOCK)"
		xStr = xStr & "                           ON M_業態別食材終了日設定.企業CD = M_店舗.企業CD"
		xStr = xStr & "                          AND M_業態別食材終了日設定.業態CD = M_店舗.業態CD"
		xStr = xStr & "                          AND M_業態別食材終了日設定.企業食材CD = M_企業食材.企業食材CD"
		xStr = xStr & "                      ) AS VM_企業店舗食材TMP"
		xStr = xStr & "                  LEFT JOIN (SELECT * FROM M_使用食材選択 WITH(NOLOCK) WHERE 区分=0) WK_業態食材"
		xStr = xStr & "                    ON VM_企業店舗食材TMP.企業CD = WK_業態食材.企業CD"
		xStr = xStr & "                   AND VM_企業店舗食材TMP.業態CD = WK_業態食材.KeyCD"
		xStr = xStr & "                   AND VM_企業店舗食材TMP.企業食材CD = WK_業態食材.企業食材CD"
		xStr = xStr & "                  LEFT JOIN (SELECT * FROM M_使用食材選択 WITH(NOLOCK) WHERE 区分=1) WK_店舗食材"
		xStr = xStr & "                    ON VM_企業店舗食材TMP.企業CD = WK_店舗食材.企業CD"
		xStr = xStr & "                   AND VM_企業店舗食材TMP.店舗CD = WK_店舗食材.KeyCD"
		xStr = xStr & "                   AND VM_企業店舗食材TMP.企業食材CD = WK_店舗食材.企業食材CD"
		xStr = xStr & "                 WHERE WK_業態食材.企業食材CD IS NULL"
		xStr = xStr & "                   AND WK_店舗食材.企業食材CD IS NULL"
		xStr = xStr & "               ) AS VM_企業店舗食材WK"
		xStr = xStr & "           LEFT JOIN "
		xStr = xStr & "               (SELECT M_業者企業食材.*,M_店舗仕入先選択.店舗CD, ISNULL(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日"
		xStr = xStr & "                  FROM M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "                 INNER JOIN M_店舗仕入先選択 WITH(NOLOCK)"
		xStr = xStr & "                    ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD"
		xStr = xStr & "                   AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD"
		xStr = xStr & "               ) M_業者企業食材"
		xStr = xStr & "             ON M_業者企業食材.食材ID = VM_企業店舗食材WK.旧食材ID "
		xStr = xStr & "            AND M_業者企業食材.企業CD = VM_企業店舗食材WK.企業CD"
		xStr = xStr & "            AND M_業者企業食材.店舗CD = CASE WHEN VM_企業店舗食材WK.配送部門CD<>0 THEN VM_企業店舗食材WK.配送部門CD ELSE VM_企業店舗食材WK.店舗CD END"
		xStr = xStr & "           LEFT JOIN"
		xStr = xStr & "               (SELECT M_業者企業食材.*,M_店舗仕入先選択.店舗CD, ISNULL(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日"
		xStr = xStr & "                  FROM M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "                 INNER JOIN M_店舗仕入先選択 WITH(NOLOCK)"
		xStr = xStr & "                    ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
		xStr = xStr & "                   AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD"
		xStr = xStr & "               ) 新M_業者企業食材"
		xStr = xStr & "             ON 新M_業者企業食材.食材ID = VM_企業店舗食材WK.新食材ID"
		xStr = xStr & "            AND 新M_業者企業食材.企業CD = VM_企業店舗食材WK.企業CD"
		xStr = xStr & "            AND 新M_業者企業食材.店舗CD = CASE WHEN VM_企業店舗食材WK.配送部門CD<>0 THEN VM_企業店舗食材WK.配送部門CD ELSE VM_企業店舗食材WK.店舗CD END"
		xStr = xStr & "            AND ISNULL(VM_企業店舗食材WK.新食材ID,0)<>0"
		xStr = xStr & "          WHERE VM_企業店舗食材WK.半製品区分 = 0"
		xStr = xStr & "            AND NOT(M_業者企業食材.業者CD IS NULL AND 新M_業者企業食材.業者CD IS NULL) "
		xStr = xStr & "        ) WK_TBL"
		xStr = xStr & "        WHERE WK_TBL.企業CD = " & apstrLogonKigyoCd
		xStr = xStr & "          AND WK_TBL.店舗CD = " & apintExe_CopySakiCd(apintIdx)
		xStr = xStr & "          AND M_食材管理設定.企業食材CD = WK_TBL.企業食材CD"
		xStr = xStr & "          AND ( ( WK_TBL.新仕入先開始日 <= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.新取扱開始日 <= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.新取扱終了日 >= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                )"
		xStr = xStr & "                OR"
		xStr = xStr & "                ( WK_TBL.新仕入先開始日 > '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.取扱開始日 <= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                  AND"
		xStr = xStr & "                  WK_TBL.取扱終了日 >= '" & Left(cfSetDatetime(),10) & "'"
		xStr = xStr & "                )"
		xStr = xStr & "              )"
		xStr = xStr & "      )"
	End Select
	'使用食材チェック部分ここまで

	'M_食材管理設定に該当データを登録
	objConn.EXECUTE xStr, xRecCnt

	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afFukusyaInsertData(copy_execute.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)

	afFukusyaInsertData = True
	
End Function

Sub asMakehtml(vMessage)
'************************************************************************
'*	関数名			: Sub asMakehtml
'*	機能概要		: Html作成
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 12.11.7  新規作成 by 井上
'************************************************************************
%>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
<%
End Sub
%>
