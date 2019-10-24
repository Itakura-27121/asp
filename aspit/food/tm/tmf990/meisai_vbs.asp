<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrMessage				'メッセージ変数
    Dim apintOutputType
    Dim apstrOutputTypeSelectKigyoCsv
	
	'■変数宣言(ajax処理用)
	Dim apstrCreateDate				'作成日時
	Dim apstrSessionId              'セッションID
	Dim apstrFileName				'ファイル名
	Dim apstrPathName				'パス名

	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
	
	'--------------------------------------------------
	'【tmf990】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'業態マスタ存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 3
	    Exit Sub
	End If
	
	'店舗マスタ存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 2
	    Exit Sub
	End If

	'M_ﾒﾆｭｰﾀﾞｳﾝﾛｰﾄﾞ設定の存在チェック
	If Not afSelectDataDispOutputTypeKigyoList() Then
	    Exit Sub
	End If
	
End Sub


Function afSelectDataDispOutputTypeKigyoList()
'************************************************************************
'*	関数名			: Function afSelectDataDispOutputTypeKigyoList
'*	機能概要		: M_ﾒﾆｭｰﾀﾞｳﾝﾛｰﾄﾞ設定が存在する企業をカンマ区切りで変数に保持
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempArr()
    Dim xIdx

	afSelectDataDispOutputTypeKigyoList = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT 表示企業CD "
    xSql = xSql & "FROM " & cfGetTargetMasterTableName_Param(apintFcMode)
    xSql = xSql & "  INNER JOIN M_ﾒﾆｭｰﾀﾞｳﾝﾛｰﾄﾞ設定 "
    xSql = xSql & "    ON M_ﾒﾆｭｰﾀﾞｳﾝﾛｰﾄﾞ設定.企業CD = 表示企業CD "
    xSql = xSql & "WHERE ﾛｸﾞｵﾝ企業CD = ? "
    xSql = xSql & "GROUP BY 表示企業CD "

    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "afGetOutputType(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS        
        apstrOutputTypeSelectKigyoCsv = ""
        For xIdx = 0 to UBound(xTempArr,2)
            If xIdx > 0 Then
                apstrOutputTypeSelectKigyoCsv = apstrOutputTypeSelectKigyoCsv & "," 
            End If
            apstrOutputTypeSelectKigyoCsv = apstrOutputTypeSelectKigyoCsv & xTempArr(0,xIdx)
        Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing
	    
    afSelectDataDispOutputTypeKigyoList = True
    
End Function


%>