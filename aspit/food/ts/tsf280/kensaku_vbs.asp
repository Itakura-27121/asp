<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.4   新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 by 江崎
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.4   新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 在庫ｺﾝﾄﾛｰﾙﾏｽﾀの存在ﾁｪｯｸ⇒締年月ﾁｪｯｸに変更 by 江崎
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    Call csMonitorLog("Kensaku_vbs.asp", "asInitialize_Kensaku:BEGIN")
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    
    
	'--------------------------------------------------
	'【tsf050】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit Sub
    End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
		aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
		Exit Sub
	End If

    '仕入先リストの存在チェック
    If Not afIsExistShiiresakiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        Exit Sub
    End If

	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, agblnDebugMode) Then
		aplngErrorCode = P_CON_RESULT_CODE_KAMOKU_MASTER_NONE
		Exit Sub
	End If

    '在庫ｺﾝﾄﾛｰﾙﾏｽﾀチェック
	If Not afIsExistZaikoMaster() Then
	    Exit Sub
	End If	

    '標準ﾊﾟﾀｰﾝﾌﾗｸﾞ取得
    If Not afIsDefaultPatternCheck() Then
        Exit Sub
    End If
    Call csMonitorLog("Kensaku_vbs.asp", "asInitialize_Kensaku:END" & vbCrLf)

End Sub

Function afIsExistZaikoMaster()
'************************************************************************
'*  関数名		: Function afIsExistZaikoList()
'*  機能概要	: 在庫基本マスタの存在チェック(締年月)
'*  引数		: 無し
'*  戻り値		: True:存在しない False:存在する
'*  備考		: 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 在庫ｺﾝﾄﾛｰﾙﾏｽﾀの存在ﾁｪｯｸ⇒締年月ﾁｪｯｸに変更 by 江崎
'************************************************************************
	Dim xSql
    Dim xDBResult
	Dim xParameterList
	afIsExistZaikoMaster = False
	
	Set xParameterList = New ParameterList
	xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    xSql = xSql & "   AND ([M_在庫ｺﾝﾄﾛｰﾙ].[締年月] IS NULL OR [M_在庫ｺﾝﾄﾛｰﾙ].[締年月] = '')"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)

	'SQL実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afIsExistZaikoMaster(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
	    aplngErrorCode = P_CON_RESULT_CODE_ZAIKO_SIME_NONE
        afIsExistZaikoMaster = False
    Case SQL_DATA_NONE
        afIsExistZaikoMaster = True
    Case Else   
        'SQL_NG
        afIsExistZaikoMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If

    End Select
	Set xParameterList = Nothing

End Function

Function afIsExistShiiresakiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistShiiresakiList_Param_3
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode                 : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd         : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId          : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay             : 基点日(IN)
'*              : ByVal vblnLogFlg               : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    Dim xDBResult
	
	afIsExistShiiresakiList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT "
	xSql = xSql & " [M_企業仕入先].*"
	xSql = xSql & " FROM [M_企業仕入先]"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
	xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & ")"

	'自動検品が有効な仕入先は仕入伝票を作らせないためのオプション
	xSql = xSql & " AND [M_店舗仕入先選択].[自動検品区分] <> 1"
	xSql = xSql & ")"

    xSql = xSql & " AND ([M_企業仕入先].[新規伝票登録制御区分] = 0 OR [M_企業仕入先].[新規伝票登録制御区分] = 1)"


	'SQL実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afIsExistShiiresakiList_Param(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
	    afIsExistShiiresakiList_Param = True
    Case SQL_DATA_NONE
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_SHIIRESAKI_MASTER_NONE
    Case Else   
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If

    End Select
	Set xParameterList = Nothing
	
End Function
%>
