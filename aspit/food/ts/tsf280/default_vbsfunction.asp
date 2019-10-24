<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.4   新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 by 江崎
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.4.4   新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 在庫ｺﾝﾄﾛｰﾙﾏｽﾀの存在ﾁｪｯｸ⇒締年月ﾁｪｯｸに変更 by 江崎
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_KIGYO_SHIIRESAKI_MASTER_NONE
        '"企業仕入先マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業仕入先")
    Case P_CON_RESULT_CODE_KAMOKU_MASTER_NONE
        '"科目マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "科目")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_ZAIKO_SIME_NONE
        xMessage = "在庫基本マスタの締年月が設定されていません。"
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function


Function afIsDefaultPatternCheck()
'************************************************************************
'*  関数名		: Function afIsDefaultPatternCheck()
'*  機能概要	: 標準パターンかどうかのチェック処理
'*  引数		: 無し
'*  戻り値		: True:存在しない False:存在する
'*  備考		: 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xSql
    Dim xDBResult
	Dim xParameterList

    afIsDefaultPatternCheck = False

    Set xParameterList = New ParameterList
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " [企業CD]"
    xSql = xSql & " FROM [M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)


	'SQL実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afIsDefaultPatternCheck(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apIsDefaultPattern = False
    Case SQL_DATA_NONE
        apIsDefaultPattern = True
    Case Else   
        'SQL_NG
        apIsDefaultPattern = True
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        afIsDefaultPatternCheck = False
        Exit Function
    End Select
		
    Set xParameterList = Nothing
    afIsDefaultPatternCheck = True

End Function
%>
