<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouencount.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　　: shiftdata.asp
'*  機能概要　　　: ｼﾌﾄﾃﾞｰﾀ反映処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.12.20 新規作成 by 西野
'*  　　　　　　  : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim apSessionId			'ﾜｰｸ作成SESSIONID
Dim apCreateDate        'ﾜｰｸ作成作成日時
Dim apKigyoCd           '企業CD
Dim apTenpoCd           '店舗CD
Dim aprdoKensaku        '検索条件  
Dim apRowIndex          '行数
Dim apShifFlg           'ｼﾌﾄ反映ﾌﾗｸﾞ(0:ｼﾌﾄ反映 1:ｼﾌﾄ上書反映)
Dim apSyainCd()         '社員CD
Dim apYMD()             '年月日
Dim apKinmuKbn()        '勤務区分
Dim apShiftDataTbl()    'ｼﾌﾄ反映ﾃﾞｰﾀ
Dim apShiftDataCnt      'ｼﾌﾄ反映ﾃﾞｰﾀ数
Dim apSyainTenpoCd      '社員店舗CD

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

    Call csCollectOperationLog("ｼﾌﾄﾃﾞｰﾀ反映処理")
	'ﾒｲﾝ処理
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名　　　  : Sub asMain()
'*  機能概要　　  : ﾒｲﾝ処理
'*	引数		  : 無し
'*  戻り値　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.20 新規作成 by 西野
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx

	'POSTされた値を取得
	apSessionId			= Trim(CStr(Request("SessionId")))
	apCreateDate	    = Trim(CStr(Request("CreateDate")))
	apRowIndex			= Clng(Trim(CStr(Request("RowIndex"))))
	apShifFlg    		= Clng(Trim(CStr(Request("ShifFlg"))))
	apKigyoCd    		= Clng(Trim(CStr(Request("KigyoCd"))))
	apTenpoCd    		= Clng(Trim(CStr(Request("TenpoCd"))))
	aprdoKensaku    	= CLng(Trim(CStr(Request("rdoKensaku"))))
	apSyainTenpoCd    	= CLng(Trim(CStr(Session("wk_BrcCD"))))
	Redim apSyainCd(apRowIndex -1)
	Redim apYMD(apRowIndex -1)
	Redim apKinmuKbn(apRowIndex -1)
	For xIdx = 0 To apRowIndex -1
		apSyainCd(xIdx)  = CStr(Request("SyainCd" & xIdx))
		apYMD     (xIdx) = CStr(Request("YMD" & xIdx))
		apKinmuKbn(xIdx) = CStr(Request("KinmuKbn" & xIdx))
	Next
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If
	
	'応援ﾃﾞｰﾀｼﾌﾄ反映済初期化
    If Not afUpdateShiftOuenData Then
		Exit Sub
    End If
	
	'応援ﾃﾞｰﾀ登録
    If Not afInsertShiftOuenData Then
		Exit Sub
    End If
	
	'勤怠ﾃﾞｰﾀ取得
    If Not afGetShiftKintaiData Then
		Exit Sub
    End If
    
	'勤怠ﾃﾞｰﾀ自店交通費更新
    If Not afUpdateShiftKintaiData Then
		Exit Sub
    End If

    Call cfCloseDatabase

	Call asReturnHtml()

End Sub

Function afUpdateShiftOuenData()
'************************************************************************
'*  関数名　　　  : Function afUpdateShiftOuenData()
'*  機能概要　　  : 応援ﾃﾞｰﾀｼﾌﾄ反映済初期化
'*	引数		  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.20 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt
	
	afUpdateShiftOuenData = False
	
	xSql = ""
	xSql = xSql & " UPDATE WB_勤怠データ更新F "
	xSql = xSql & "    SET ｼﾌﾄ反映済 = 0 "
	xSql = xSql & "  WHERE SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "    AND 作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "    AND 応援ﾌﾗｸﾞ= 1 "
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afDeleteOuenData(shiftdata.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    Exit Function
        Else
		    Exit Function
        End If
    End Select
	
	afUpdateShiftOuenData = True
	
End Function

Function afInsertShiftOuenData()
'************************************************************************
'*  関数名　　　  : Function afInsertShiftOuenData()
'*  機能概要　　  : ｼﾌﾄ応援ﾃﾞｰﾀ登録処理
'*	引数		  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.20 新規作成 by 西野
'*                : Rev 15.6.8   応援交通費対応 by 田中
'*	              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xIdx
Dim xCnt
Dim xResultCnt
Dim xResultCode
	
	afInsertShiftOuenData = False
	
	For xIdx = 0 To apRowIndex -1
	    
	    'ｼﾌﾄ反映であれば画面の勤務区分が公休ﾃﾞｰﾀのものを対象とし、ｼﾌﾄ上書反映であれば全て対象
	    If (apShifFlg = 0 And Left(apKinmuKbn(xIdx),1) = "2") Or apShifFlg = 1 Then
	
			'応援ﾃﾞｰﾀの削除処理を実行
			xSql = ""
			xSql = xSql & " DELETE WB_勤怠ﾃﾞｰﾀ更新F  "
			xSql = xSql & " FROM  ( "
			xSql = xSql & " 	SELECT "
			xSql = xSql & " 		勤怠ﾃﾞｰﾀ.企業CD, "
			xSql = xSql & " 		勤怠ﾃﾞｰﾀ.社員CD, "
			xSql = xSql & " 		勤怠ﾃﾞｰﾀ.年月日 "
			'===勤怠(応援可/ｼﾌﾄ可/入力制御無しのﾃﾞｰﾀ)=================================
			xSql = xSql & " 	FROM (SELECT 企業CD,社員CD,年月日 "
			xSql = xSql & " 			FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
			xSql = xSql & " 		   WHERE SESSIONID = '"   & apSessionId & "' "
			xSql = xSql & " 			 AND 作成日時    = '" & apCreateDate & "' "
			xSql = xSql & " 			 AND 企業CD      = "  & apKigyoCd 
			xSql = xSql & " 			 AND 社員CD      = "  & apSyainCd(xIdx)
			xSql = xSql & " 			 AND 年月日      = '" & apYMD(xIdx) & "' "
			xSql = xSql & " 			 AND 応援ﾌﾗｸﾞ    = 0 "
			xSql = xSql & " 			 AND 応援区分    = 1 "
			xSql = xSql & " 			 AND ｼﾌﾄ反映ﾌﾗｸﾞ = 1 "
			xSql = xSql & " 			 AND NOT (勤怠締集計 = 1 OR 勤怠締企業 = 1 OR 勤怠締店舗 = 1 OR "
			xSql = xSql & " 			          WEB修正区分 = 2 OR (社員区分=0 AND WEB修正区分 = 1) OR (勤怠ﾁｪｯｸ区分 > 0 AND 店舗確認済 = 1) OR "
			xSql = xSql & " 					 (CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗 = 0 THEN 勤怠ｺﾝﾄﾛｰﾙ企業 ELSE 勤怠ｺﾝﾄﾛｰﾙ店舗 END ) = 2 ) "
			xSql = xSql & " 			 GROUP BY 企業CD,社員CD,年月日 "
			xSql = xSql & " 		  )勤怠ﾃﾞｰﾀ "
			'===応援(応援登録が存在するﾃﾞｰﾀ)==========================================
			xSql = xSql & " LEFT JOIN ( "
			xSql = xSql & " 		  SELECT 企業CD,社員CD,年月日 "
			xSql = xSql & " 			 FROM B_応援F WITH(NOLOCK)"
			xSql = xSql & " 			WHERE 企業CD = " & apKigyoCd
			xSql = xSql & " 			  AND 社員CD    = "  & apSyainCd(xIdx)
			xSql = xSql & " 			  AND 年月日    = '" & apYMD(xIdx) & "' "
			xSql = xSql & " 		    GROUP BY 企業CD,社員CD,年月日 "
			xSql = xSql & " 		   )応援ﾃﾞｰﾀ "
			xSql = xSql & " 		ON 勤怠ﾃﾞｰﾀ.企業CD = 応援ﾃﾞｰﾀ.企業CD "
			xSql = xSql & " 	   AND 勤怠ﾃﾞｰﾀ.社員CD = 応援ﾃﾞｰﾀ.社員CD "
			xSql = xSql & " 	   AND 勤怠ﾃﾞｰﾀ.年月日 = 応援ﾃﾞｰﾀ.年月日 "
			'===ｼﾌﾄ(ｼﾌﾄ登録が存在するﾃﾞｰﾀ)============================================
			xSql = xSql & " 	LEFT JOIN ( "
			xSql = xSql & " 			  SELECT 企業CD,社員CD,年月日  "
			xSql = xSql & " 				 FROM E_応援F WITH(NOLOCK)"
			xSql = xSql & " 				WHERE 企業CD      = "  & apKigyoCd
			xSql = xSql & " 			      AND 社員CD      = "  & apSyainCd(xIdx)
			xSql = xSql & " 			      AND 年月日      = '" & apYMD(xIdx) & "' "
			xSql = xSql & " 				GROUP BY 企業CD,社員CD,年月日 "
			xSql = xSql & " 			   )ｼﾌﾄﾃﾞｰﾀ "
			xSql = xSql & " 			ON 勤怠ﾃﾞｰﾀ.企業CD = ｼﾌﾄﾃﾞｰﾀ.企業CD "
			xSql = xSql & " 		   AND 勤怠ﾃﾞｰﾀ.社員CD = ｼﾌﾄﾃﾞｰﾀ.社員CD "
			xSql = xSql & " 		   AND 勤怠ﾃﾞｰﾀ.年月日 = ｼﾌﾄﾃﾞｰﾀ.年月日 "
			xSql = xSql & " 	WHERE "
			xSql = xSql & " 		  勤怠ﾃﾞｰﾀ.企業CD IS NOT NULL "
			If apShifFlg = 0 Then
			xSql = xSql & " 	  AND 応援ﾃﾞｰﾀ.企業CD IS NOT NULL "
			End If
			xSql = xSql & " 	  AND ｼﾌﾄﾃﾞｰﾀ.企業CD IS NOT NULL "
			xSql = xSql & " 	)削除対象 "
			'==WHERE句================================================================
			xSql = xSql & " WHERE SESSIONID = '" & apSessionId & "' "
			xSql = xSql & "   AND 作成日時 = '" & apCreateDate & "' "
			xSql = xSql & "   AND 応援ﾌﾗｸﾞ = 1 "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 削除対象.企業CD "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 削除対象.社員CD "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 削除対象.年月日 "
	
            xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsertShiftOuenData(shiftdata.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
                Else
                End If
		        Exit Function
            End Select
    
			xSql = ""
			xSql = xSql & " INSERT INTO WB_勤怠ﾃﾞｰﾀ更新F "
			xSql = xSql & "		( "	
			xSql = xSql & "      SESSIONID, "
			xSql = xSql & "      作成日時, "
			xSql = xSql & "      対象ﾌﾗｸﾞ, "
			xSql = xSql & "      応援ﾌﾗｸﾞ, "
			xSql = xSql & "      企業CD, "
			xSql = xSql & "      社員CD, "
			xSql = xSql & "      年月日, "
			xSql = xSql & "      出勤時間, "
			xSql = xSql & "      退勤時間, "
			xSql = xSql & "      応援先店舗CD, "
			xSql = xSql & "      応援先部署CD, "
			xSql = xSql & "      応援先業態CD, "
			xSql = xSql & "      応援先FCｵｰﾅｰ企業CD, "
			xSql = xSql & "      応援交通費, "
			xSql = xSql & "      交通費支払元, "
			xSql = xSql & "      交通費区分, "
			xSql = xSql & "      社員交通費, "
			xSql = xSql & "      自店交通費, "
			xSql = xSql & "      交通費加算区分, "
			xSql = xSql & "      修正ﾌﾗｸﾞ, "
			xSql = xSql & "      ｼﾌﾄ反映済, "
			xSql = xSql & "      ﾕｰｻﾞID "
			xSql = xSql & "		) "
			xSql = xSql & "  SELECT   "
			xSql = xSql & "      '" & apSessionId & "' AS SESSIONID,  "
			xSql = xSql & "      '" & apCreateDate & "' AS 作成日時,  "
			xSql = xSql & "      1 AS 対象ﾌﾗｸﾞ,  "
			xSql = xSql & "      1 AS 応援ﾌﾗｸﾞ,  "
			xSql = xSql & "      勤怠ﾃﾞｰﾀ.企業CD,  "
			xSql = xSql & "      勤怠ﾃﾞｰﾀ.社員CD,  "
			xSql = xSql & "      ｼﾌﾄﾃﾞｰﾀ.年月日 ,  "
			xSql = xSql & "      ｼﾌﾄﾃﾞｰﾀ.応援開始時間 AS 出勤時間,  "
			xSql = xSql & "      ｼﾌﾄﾃﾞｰﾀ.応援終了時間 AS 退勤時間,  "
			xSql = xSql & "      ｼﾌﾄﾃﾞｰﾀ.店舗CD AS 応援先店舗CD,  "
			xSql = xSql & "      ｼﾌﾄﾃﾞｰﾀ.部署CD AS 応援先部署CD,  "
			xSql = xSql & "      M_店舗.業態CD, "
			xSql = xSql & "      M_店舗.FCｵｰﾅｰ企業CD, "
			xSql = xSql & "      ISNULL(VM_従業員別応援先店舗.応援交通費, 0) AS 応援交通費,  "
			xSql = xSql & "      (CASE WHEN 勤怠ﾃﾞｰﾀ.店舗CD = VM_従業員別応援先店舗.応援先店舗CD THEN 0 ELSE VM_従業員別応援先店舗.交通費支払元 END) AS 交通費支払元,  "
			xSql = xSql & "      勤怠ﾃﾞｰﾀ.交通費区分 AS 交通費区分,  "
			xSql = xSql & "      勤怠ﾃﾞｰﾀ.社員交通費 AS 社員交通費,  "
			xSql = xSql & "      勤怠ﾃﾞｰﾀ.自店交通費 AS 自店交通費,  "
			xSql = xSql & "      勤怠ﾃﾞｰﾀ.交通費加算区分 AS 交通費加算区分,  "
			xSql = xSql & "      勤怠ﾃﾞｰﾀ.修正ﾌﾗｸﾞ AS 修正ﾌﾗｸﾞ,  "
			xSql = xSql & "      1 AS ｼﾌﾄ反映済, "
			xSql = xSql & "      '" & Session("LOGONID") & "' AS ﾕｰｻﾞID "
			'===勤怠(応援可/ｼﾌﾄ可/入力制御無しのﾃﾞｰﾀ)=================================
			xSql = xSql & "    FROM (SELECT 企業CD,社員CD,年月日,氏名,社員区分,出勤時間まるめ,休憩時間まるめ,交通費区分,社員交通費,自店交通費,交通費加算区分,修正ﾌﾗｸﾞ,店舗CD "
			xSql = xSql & " 		   FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
			xSql = xSql & " 		  WHERE SESSIONID   = '" & apSessionId & "' "
			xSql = xSql & " 		    AND 作成日時    = '" & apCreateDate & "' "
			xSql = xSql & " 		    AND 企業CD      = "  & apKigyoCd 
	        xSql = xSql & " 			AND 社員CD      = "  & apSyainCd(xIdx)
	        xSql = xSql & " 			AND 年月日      = '" & apYMD(xIdx) & "' "
			xSql = xSql & " 		    AND 応援ﾌﾗｸﾞ    = 0 "
			xSql = xSql & " 		    AND 応援区分    = 1 "
			xSql = xSql & " 		    AND ｼﾌﾄ反映ﾌﾗｸﾞ = 1 "
			xSql = xSql & " 		    AND NOT (勤怠締集計 = 1 OR 勤怠締企業 = 1 OR 勤怠締店舗 = 1 OR (勤怠ﾁｪｯｸ区分 > 0 AND 店舗確認済 = 1) OR "
			xSql = xSql & " 			         WEB修正区分 = 2 OR (社員区分=0 AND WEB修正区分 = 1) OR"
			xSql = xSql & " 				    (CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗 = 0 THEN 勤怠ｺﾝﾄﾛｰﾙ企業 ELSE 勤怠ｺﾝﾄﾛｰﾙ店舗 END ) = 2 ) "
			xSql = xSql & " 		 )勤怠ﾃﾞｰﾀ "
			'===応援(応援登録が存在するﾃﾞｰﾀ)==========================================
			xSql = xSql & " LEFT JOIN ( "
			xSql = xSql & " 		  SELECT 企業CD,社員CD,年月日 "
			xSql = xSql & " 			 FROM B_応援F WITH(NOLOCK)"
			xSql = xSql & " 			WHERE 企業CD = " & apKigyoCd
	        xSql = xSql & " 			  AND 社員CD    = "  & apSyainCd(xIdx)
	        xSql = xSql & " 			  AND 年月日    = '" & apYMD(xIdx) & "' "
			xSql = xSql & " 		    GROUP BY 企業CD,社員CD,年月日 "
			xSql = xSql & " 		   )応援ﾃﾞｰﾀ "
			xSql = xSql & " 		ON 勤怠ﾃﾞｰﾀ.企業CD = 応援ﾃﾞｰﾀ.企業CD "
			xSql = xSql & " 	   AND 勤怠ﾃﾞｰﾀ.社員CD = 応援ﾃﾞｰﾀ.社員CD "
			xSql = xSql & " 	   AND 勤怠ﾃﾞｰﾀ.年月日 = 応援ﾃﾞｰﾀ.年月日 "
			'===ｼﾌﾄ(ｼﾌﾄ応援が存在するﾃﾞｰﾀ)============================================
			xSql = xSql & " LEFT JOIN ( "
			xSql = xSql & " 		  SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,応援開始時間,応援終了時間 "
			xSql = xSql & " 			 FROM E_応援F WITH(NOLOCK)"
			xSql = xSql & " 			WHERE 企業CD = " & apKigyoCd
			xSql = xSql & " 			  AND 企業CD    = "  & apKigyoCd 
	        xSql = xSql & " 			  AND 社員CD    = "  & apSyainCd(xIdx)
	        xSql = xSql & " 			  AND 年月日    = '" & apYMD(xIdx) & "' "
			xSql = xSql & " 		   )ｼﾌﾄﾃﾞｰﾀ "
			xSql = xSql & " 		ON 勤怠ﾃﾞｰﾀ.企業CD = ｼﾌﾄﾃﾞｰﾀ.企業CD "
			xSql = xSql & " 	   AND 勤怠ﾃﾞｰﾀ.社員CD = ｼﾌﾄﾃﾞｰﾀ.社員CD "
			xSql = xSql & " 	   AND 勤怠ﾃﾞｰﾀ.年月日 = ｼﾌﾄﾃﾞｰﾀ.年月日 "
			'===M_店舗(ｼﾌﾄ登録の店舗情報)============================================
			xSql = xSql & " LEFT JOIN ( "
			xSql = xSql & " 		  SELECT 企業CD,店舗CD,業態CD,FCｵｰﾅｰ企業CD "
			xSql = xSql & " 			 FROM M_店舗 WITH(NOLOCK)"
			xSql = xSql & " 			WHERE 企業CD = " & apKigyoCd
			xSql = xSql & " 		   )M_店舗 "
			xSql = xSql & " 	    ON ｼﾌﾄﾃﾞｰﾀ.企業CD = M_店舗.企業CD "
			xSql = xSql & " 	   AND ｼﾌﾄﾃﾞｰﾀ.店舗CD = M_店舗.店舗CD "
			'===VM_従業員別応援先店舗(応援交通費、交通費支払元情報)===================
			xSql = xSql & " LEFT JOIN VM_従業員別応援先店舗 WITH(NOLOCK)"
			xSql = xSql & " 	    ON VM_従業員別応援先店舗.企業CD = ｼﾌﾄﾃﾞｰﾀ.企業CD "
			xSql = xSql & " 	   AND VM_従業員別応援先店舗.社員CD = ｼﾌﾄﾃﾞｰﾀ.社員CD "
			xSql = xSql & " 	   AND VM_従業員別応援先店舗.応援先店舗CD = ｼﾌﾄﾃﾞｰﾀ.店舗CD "
			'==WHERE句================================================================
			xSql = xSql & " WHERE "
			xSql = xSql & " 	  勤怠ﾃﾞｰﾀ.企業CD IS NOT NULL "
			If apShifFlg = 0 Then
			xSql = xSql & "   AND 応援ﾃﾞｰﾀ.企業CD IS NULL "
			End If
			xSql = xSql & "   AND ｼﾌﾄﾃﾞｰﾀ.企業CD  IS NOT NULL "	   
	        
            xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsertShiftOuenData(shiftdata.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
                Else
                End If
 		        Exit Function
           End Select
		
		End If
	
	Next
	
	afInsertShiftOuenData = True
	
End Function

Function afGetShiftKintaiData()
'************************************************************************
'*  関数名　　　  : Function afGetShiftKintaiData()
'*  機能概要　　  : ｼﾌﾄ勤怠ﾃﾞｰﾀ取得処理
'*	引数		  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.20 新規作成 by 西野
'*                : Rev 15.6.8   応援交通費対応 by 田中
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode
	
	afGetShiftKintaiData = False
		
	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "      (CASE WHEN E_勤怠F.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠ｼﾌﾄﾃﾞｰﾀ有, "
	xSql = xSql & "      E_勤怠F.勤務区分, "
	xSql = xSql & "      M_勤怠基本勤務区分設定.種別, "
	xSql = xSql & "      E_勤怠F.出勤時間, "
	xSql = xSql & "      E_勤怠F.退勤時間, "
	xSql = xSql & "      E_勤怠F.休憩1開始時間, "
	xSql = xSql & "      E_勤怠F.休憩1終了時間, "
	xSql = xSql & "      E_勤怠F.休憩2開始時間, "
	xSql = xSql & "      E_勤怠F.休憩2終了時間, "
	xSql = xSql & "      E_勤怠F.休憩3開始時間, "
	xSql = xSql & "      E_勤怠F.休憩3終了時間, "
	xSql = xSql & " 	(CASE WHEN 応援ｼﾌﾄﾃﾞｰﾀ.企業CD IS NULL THEN 0 ELSE 1 END) AS 応援ｼﾌﾄﾃﾞｰﾀ有, "
	If apTenpoCd > 0 Then
	xSql = xSql & "     CASE WHEN 応援区分 = 0 THEN 0 WHEN WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = " & apTenpoCd & " THEN 0 ELSE 1 END AS 応援者, " 
	Else
	xSql = xSql & "     0 AS 応援者, "
	End If
	xSql = xSql & "      WB_勤怠ﾃﾞｰﾀ更新F.交通費加算区分, "
	xSql = xSql & "      ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.自店交通費, 0) 自店交通費, "
	xSql = xSql & "      ｿｰﾄ社員M.交通費 AS 社員交通費, "
	xSql = xSql & "      ｿｰﾄ社員M.ｿｰﾄ社員CD AS 社員CD "
	xSql = xSql & " FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN E_勤怠F WITH(NOLOCK)"
	xSql = xSql & "        ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = E_勤怠F.企業CD "
	xSql = xSql & "       AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = E_勤怠F.社員CD "
	xSql = xSql & "       AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = E_勤怠F.年月日 "
	'===M_勤怠基本勤務区分設定(種別を取得する為JOIN)===========================
	xSql = xSql & " LEFT JOIN M_勤怠基本勤務区分設定 WITH(NOLOCK)"
	xSql = xSql & "        ON (M_勤怠基本勤務区分設定.企業CD = 0 "
	xSql = xSql & "        OR  M_勤怠基本勤務区分設定.企業CD = "
	xSql = xSql & "            (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.FC店舗設定 = 0 THEN WB_勤怠ﾃﾞｰﾀ更新F.企業CD ELSE WB_勤怠ﾃﾞｰﾀ更新F.FCｵｰﾅｰ企業CD END )) "
	xSql = xSql & "       AND  E_勤怠F.勤務区分 = M_勤怠基本勤務区分設定.区分 "
	'===ｼﾌﾄ反映した応援ﾃﾞｰﾀの有無を取得========================================
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "           SELECT 企業CD,社員CD,年月日 "
	xSql = xSql & "              FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & "             WHERE SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "               AND 作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "               AND 応援ﾌﾗｸﾞ = 1 "
	xSql = xSql & "               AND ｼﾌﾄ反映済 = 1 "
	xSql = xSql & "             GROUP BY 企業CD,社員CD,年月日 "
	xSql = xSql & "            )応援ｼﾌﾄﾃﾞｰﾀ  "
	xSql = xSql & "        ON  WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 応援ｼﾌﾄﾃﾞｰﾀ.企業CD "
	xSql = xSql & "       AND  WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 応援ｼﾌﾄﾃﾞｰﾀ.社員CD "
	xSql = xSql & "       AND  WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 応援ｼﾌﾄﾃﾞｰﾀ.年月日 "
	'==ｿｰﾄ順用==================================================================
	xSql = xSql & "      LEFT JOIN (SELECT 企業CD,社員CD AS ｿｰﾄ社員CD,ｶﾅ氏名, 交通費 "
	xSql = xSql & " 			      FROM M_社員 WITH(NOLOCK)"	
	xSql = xSql & " 			     WHERE 企業CD = " & apKigyoCd
	xSql = xSql & " 			    )ｿｰﾄ社員M "
	xSql = xSql & " 		   ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = ｿｰﾄ社員M.企業CD "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD  = ｿｰﾄ社員M.ｿｰﾄ社員CD "
	'==WHERE句================================================================
	xSql = xSql & " WHERE SESSIONID = '" & apSessionId &"' "
	xSql = xSql & "   AND 作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "   AND 応援ﾌﾗｸﾞ = 0 "
	'==ｿｰﾄ順==================================================================
	If aprdoKensaku = 0 Then
	    If apTenpoCd > 0 Then
		xSql = xSql & " ORDER BY 応援者 DESC,WB_勤怠ﾃﾞｰﾀ更新F.社員区分,WB_勤怠ﾃﾞｰﾀ更新F.店舗CD,WB_勤怠ﾃﾞｰﾀ更新F.部署CD,WB_勤怠ﾃﾞｰﾀ更新F.社員CD,ｶﾅ氏名 "
		Else
		xSql = xSql & " ORDER BY WB_勤怠ﾃﾞｰﾀ更新F.社員区分,WB_勤怠ﾃﾞｰﾀ更新F.店舗CD,WB_勤怠ﾃﾞｰﾀ更新F.部署CD,ｶﾅ氏名 "
		End If
	Else
		xSql = xSql & " ORDER BY WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
	End If
	
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apShiftDataCnt, apShiftDataTbl, "afGetShiftKintaiData(shiftdata.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Exit Function
    End Select
	
	afGetShiftKintaiData = True
	
End Function

Function afUpdateShiftKintaiData()
'************************************************************************
'*  関数名　　　  : Function afUpdateShiftKintaiData()
'*  機能概要　　  : ｼﾌﾄ勤怠ﾃﾞｰﾀ自店交通費更新処理
'*	引数		  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql                    'SQL文
Dim xCnt                    '自店交通費更新件数
Dim xIdxMei                 '明細件数Index
Dim xIdxMeiSort             '明細順SORTIndex
Dim xIdxJitaten             '自他店舗判定Index
Dim xJitenKotuhi            '自店交通費
Dim xJitenKintaiTbl()       '勤怠データ
Dim xJitenKintaiCnt         '勤怠データ件数
Dim xJitenOuenTbl()         '応援データ
Dim xJitenOuenCnt           '応援データ件数
Dim xKasanKubun             '交通費加算区分
Dim xResultCode
	
	afUpdateShiftKintaiData = False

	For xIdxMei = 0 To apRowIndex -1
	    
	    'ｼﾌﾄ反映であれば画面の勤務区分が公休ﾃﾞｰﾀのものを対象とし、ｼﾌﾄ上書反映であれば全て対象
	    If (apShifFlg = 0 And Left(apKinmuKbn(xIdxMei),1) = "2") Or apShifFlg = 1 Then

            '該当データをソートして比較
            For xIdxMeiSort = 0 To apShiftDataCnt - 1
                If CStr(apShiftDataTbl(16, xIdxMeiSort)) = apSyainCd(xIdxMei) Then
                    xKasanKubun = apShiftDataTbl(13, xIdxMeiSort)
                End If
            Next 

            '交通費加算区分判定
            If xKasanKubun = "1" Then
                '交通費加算区分=加算する(1)ならば更新対象外
            Else
                '他店への応援ﾃﾞｰﾀ有且つ自店交通費>0ならば、自店交通費=0
                If apShiftDataTbl(11, xIdxMei) = "1" Then
                    '従業員毎に所属店舗CDを取得
	                xSql = ""
	                xSql = xSql & " SELECT  "
	                xSql = xSql & "      WB_勤怠ﾃﾞｰﾀ更新F.店舗CD "
                	xSql = xSql & " FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	                xSql = xSql & " WHERE SESSIONID = '" & apSessionId &"' "
	                xSql = xSql & "   AND 作成日時 = '" & apCreateDate & "' "
	                xSql = xSql & "   AND 企業CD = '" & apKigyoCd & "' "
    	            xSql = xSql & "   AND 社員CD = "  & apSyainCd(xIdxMei)
    	            xSql = xSql & "   AND 年月日 = '" & apYMD(xIdxMei) & "' "
	                xSql = xSql & "   AND 応援ﾌﾗｸﾞ = 0 "

                    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xJitenKintaiCnt, xJitenKintaiTbl, "afGetShiftKintaiData(shiftdata.asp)", SESSION("PROCID"), False)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                    Case SQL_DATA_NONE
                    Case Else
                        'SQL_NG
                        If cfSystemRetryPossible(xResultCode) Then
                        Else
                        End If
                        Exit Function
                    End Select

                    '応援データの応援先店舗CDを取得
	                xSql = ""
	                xSql = xSql & " SELECT  "
	                xSql = xSql & "      WB_勤怠ﾃﾞｰﾀ更新F.応援先店舗CD "
                	xSql = xSql & " FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	                xSql = xSql & " WHERE SESSIONID = '" & apSessionId &"' "
	                xSql = xSql & "   AND 作成日時 = '" & apCreateDate & "' "
	                xSql = xSql & "   AND 企業CD = '" & apKigyoCd & "' "
    	            xSql = xSql & "   AND 社員CD = "  & apSyainCd(xIdxMei)
    	            xSql = xSql & "   AND 年月日 = '" & apYMD(xIdxMei) & "' "
	                xSql = xSql & "   AND 対象ﾌﾗｸﾞ = 1 "
	                xSql = xSql & "   AND 応援ﾌﾗｸﾞ = 1 "

                    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xJitenOuenCnt, xJitenOuenTbl, "afGetShiftKintaiData(shiftdata.asp)", SESSION("PROCID"), False)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                    Case SQL_DATA_NONE
                    Case Else
                        'SQL_NG
                        If cfSystemRetryPossible(xResultCode) Then
                        Else
                        End If
                        Exit Function
                    End Select

                    '所属店舗CDと応援データの応援先店舗CDを比較して、違えば他店として0を設定
                    xJitenKotuhi = apShiftDataTbl(15, xIdxMei)
                    For xIdxJitaten = 0 to xJitenOuenCnt - 1
                        If CStr(xJitenKintaiTbl(0, 0)) <> CStr(xJitenOuenTbl(0, xIdxJitaten)) Then
                            xJitenKotuhi = 0
                            Exit For
                        End If
                    Next
                Else
                    xJitenKotuhi = apShiftDataTbl(15, xIdxMei)
                End If

	            xSql = ""
	            xSql = xSql & " UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
	            xSql = xSql & " SET "
	            xSql = xSql & "      対象ﾌﾗｸﾞ = 1 "
	            xSql = xSql & "     ,自店交通費 = " & xJitenKotuhi
		        xSql = xSql & " WHERE SESSIONID   = '" & apSessionId & "' "
		        xSql = xSql & "   AND 作成日時    = '" & apCreateDate & "' "
		        xSql = xSql & "   AND 企業CD      = "  & apKigyoCd 
	            xSql = xSql & "   AND 社員CD      = "  & apSyainCd(xIdxMei)
	            xSql = xSql & "   AND 年月日      = '" & apYMD(xIdxMei) & "' "
		        xSql = xSql & "   AND 応援ﾌﾗｸﾞ    = 0 "
		        xSql = xSql & "   AND NOT (勤怠締集計 = 1 OR 勤怠締企業 = 1 OR 勤怠締店舗 = 1 OR (勤怠ﾁｪｯｸ区分 > 0 AND 店舗確認済 = 1) OR "
		        xSql = xSql & "          WEB修正区分 = 2 OR (社員区分=0 AND WEB修正区分 = 1) OR"
		        xSql = xSql & " 	    (CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗 = 0 THEN 勤怠ｺﾝﾄﾛｰﾙ企業 ELSE 勤怠ｺﾝﾄﾛｰﾙ店舗 END ) = 2 ) "

                xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateShiftKintaiData(shiftdata.asp)", SESSION("PROCID"), False)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
                    Else
                    End If
                    Exit Function
                End Select

    		End If

		End If

	Next

	afUpdateShiftKintaiData = True
	
End Function

Sub asReturnHtml()
'************************************************************************
'*  関数名　　　  : Sub asReturnHtml()
'*  機能概要　　  : 応援数引渡処理
'*	引数		  : 無し
'*  戻り値　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'************************************************************************
Dim xIdx
%>
<form name="frmReturn">
	<%For xIdx = 0 To apRowIndex -1 %>
		<input type="hidden" id="hidKintaiCnt<%=xIdx%>" value="<%=apShiftDataTbl(0,xIdx)%>" />
		<input type="hidden" id="hidKinmuKbn<%=xIdx%>"  value="<%=apShiftDataTbl(1,xIdx)%><%=apShiftDataTbl(2,xIdx)%>" />
		<input type="hidden" id="hidSyukkin<%=xIdx%>"   value="<%=apShiftDataTbl(3,xIdx)%>" />
		<input type="hidden" id="hidTaikin<%=xIdx%>"    value="<%=apShiftDataTbl(4,xIdx)%>" />
		<input type="hidden" id="hidRest1S_<%=xIdx%>"   value="<%=apShiftDataTbl(5,xIdx)%>" />
		<input type="hidden" id="hidRest1E_<%=xIdx%>"   value="<%=apShiftDataTbl(6,xIdx)%>" />
		<input type="hidden" id="hidRest2S_<%=xIdx%>"   value="<%=apShiftDataTbl(7,xIdx)%>" />
		<input type="hidden" id="hidRest2E_<%=xIdx%>"   value="<%=apShiftDataTbl(8,xIdx)%>" />
		<input type="hidden" id="hidRest3S_<%=xIdx%>"   value="<%=apShiftDataTbl(9,xIdx)%>" />
		<input type="hidden" id="hidRest3E_<%=xIdx%>"   value="<%=apShiftDataTbl(10,xIdx)%>" />
		<input type="hidden" id="hidShiftCnt<%=xIdx%>"  value="<%=apShiftDataTbl(11,xIdx)%>" />
    <%Next%>
</form>
<%
End Sub
%>