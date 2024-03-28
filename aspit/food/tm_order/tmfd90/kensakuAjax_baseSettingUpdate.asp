<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_baseSettingUpdate.asp
'*  機能概要    : 基本設定更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.1.17   V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'*              : Rev 24.02.21  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------

    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strBaseSettingWorkCreateDate")
    apstrShiireName             = apRequestDataMap.GetStr("idShiireName")
    apstrShiireRyakusho         = apRequestDataMap.GetStr("idShiireRyakusho")
    apstrShiireZipCode          = apRequestDataMap.GetStr("idZipCode")
    apstrShiireAddress1         = apRequestDataMap.GetStr("idAddress1")
    apstrShiireAddress2         = apRequestDataMap.GetStr("idAddress2")
    apstrShiireTel              = apRequestDataMap.GetStr("idTel")
    apstrShiireFax              = apRequestDataMap.GetStr("idFax")
    aplngShiireBankCode         = apRequestDataMap.GetCur("idBank_Base", P_CON_BANK_SELECT_NON)
    aplngShiireBankBranchCode   = apRequestDataMap.GetCur("idBankBranch_Base", P_CON_BANK_BRANCH_SELECT_NON)
    aplngShiireYokinType        = apRequestDataMap.GetCur("intYokinType", P_CON_DATA_VALUE_YOKIN_TYPE_NON)
    apstrShiireKouzaNumber      = apRequestDataMap.GetStr("idKouzaNumber")
    apstrShiireKouzaName        = apRequestDataMap.GetStr("idKouzaName")
    apblnEigyoshoInfoTempUpdateFlg = apRequestDataMap.GetBool("lngEigyoshoInfoTempUpdateFlg")
    apstrSeikyusyoHakkouZigyosyaNo = apRequestDataMap.GetStr("idSeikyusyoHakkouZigyosyaNo")
    apintDaihyoTaxRateKubun = apRequestDataMap.GetCur("intDaihyoTaxRateKubun", P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN)
    aplngZigyosyaKubun = apRequestDataMap.GetLng("idZigyosyaKubun_Base", P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON)
    aplngTaxSanteiKubun = apRequestDataMap.GetLng("intTaxSanteiKubun", P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL)
    apstrDateZigyosyaNo = apRequestDataMap.GetStr("dateZigyosyaNo")
    aplngZigyosyaKubunNew = apRequestDataMap.GetLng("idZigyosyaKubun_BaseNew", P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON)
    aplngTaxSanteiKubunNew = apRequestDataMap.GetLng("intTaxSanteiKubunNew", P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL)
    apstrDateZigyosyaStart = apRequestDataMap.GetStr("dateZigyosyaStart")
    
    IF aplngShiireBankCode = 0 Then
        aplngShiireBankBranchCode   = "0"
        aplngShiireYokinType        = P_CON_DATA_VALUE_YOKIN_TYPE_NON
        apstrShiireKouzaNumber      = ""
        apstrShiireKouzaName        = ""
    End if
        
    IF aplngZigyosyaKubun = 2 OR aplngZigyosyaKubun = 0 Then
        '事業者区分が未設定,免税事業者の場合
        aplngTaxSanteiKubun   = P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL
    End if

    IF aplngZigyosyaKubunNew = 2 OR aplngZigyosyaKubunNew = 0 Then
        '新事業者区分が未設定,免税事業者の場合
        aplngTaxSanteiKubunNew   = P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL
    End if

    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("明細更新")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
	    'PM_請求システム連携_請求階層1プロシージャ実行
        If Not(afProcedureSeikyuKaiso1()) then
            exit sub
	    End If
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
    End If
    
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 他ユーザにより更新が行われていないかをチェック
    '--------------------------------------------------------
    If Not afValidate_Exist_UpdateOtherUser() Then
        '他ユーザーの更新 or エラー
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' M_仕入先の更新
    '--------------------------------------------------------
    If Not afUpdateShiiresaki() Then
        Exit Function
    End If
    
    If apblnEigyoshoInfoTempUpdateFlg = true Then
        '--------------------------------------------------------
        ' M_仕入先営業所の更新
        '--------------------------------------------------------
        If Not afUpdateShiiresakiEigyosho() Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' M_仕入先営業所_振込先情報の削除
        '--------------------------------------------------------
        If Not afDeleteShiiresakiEigyoshoInfo() Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' M_仕入先営業所_振込先情報の登録
        '--------------------------------------------------------
        If Not afInsertShiiresakiEigyoshoInfo() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    ' M_ユーザの更新
    '--------------------------------------------------------
    If Not afUpdateUser_Kigyo() Then
        Exit Function
    End If
    If Not afUpdateUser_Tenpo() Then
        Exit Function
    End If
    

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : True:更新なし(OK)、False:更新ありor何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM M_仕入先 WITH(NOLOCK) "
    xSql = xSql & " WHERE M_仕入先.仕入先CD = ?"
    xSql = xSql & " AND M_仕入先.更新日付 >= ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '更新日付, varchar(19)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '他ユーザー更新済み
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_UpdateOtherUser = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateShiiresaki()
'************************************************************************
'*  関数名      : Function afUpdateShiiresaki
'*  機能概要    : M_仕入先テーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateShiiresaki = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE M_仕入先 SET"
    xSql = xSql & " 仕入先名称 = ?"
    Call xParameterList.AddVarchar(apstrShiireName, 50)                 '仕入先名称, varchar(50)
    xSql = xSql & ",仕入先略称 = ?"
    Call xParameterList.AddVarchar(apstrShiireRyakusho, 50)             '仕入先略称, varchar(50)
    xSql = xSql & ",所在地郵便番号 = ?"
    Call xParameterList.AddVarchar(apstrShiireZipCode, 50)              '所在地郵便番号, varchar(8)
    xSql = xSql & ",所在地1 = ?"
    Call xParameterList.AddVarchar(apstrShiireAddress1, 50)             '所在地1, varchar(50)
    xSql = xSql & ",所在地2 = ?"
    Call xParameterList.AddVarchar(apstrShiireAddress2, 50)             '所在地2, varchar(50)
    xSql = xSql & ",電話番号 = ?"
    Call xParameterList.AddVarchar(apstrShiireTel, 50)                  '電話番号, varchar(13)
    xSql = xSql & ",FAX番号 = ?"
    Call xParameterList.AddVarchar(apstrShiireFax, 50)                  'FAX番号, varchar(13)
    xSql = xSql & ",取引銀行CD = ?"
    Call xParameterList.AddNumeric(aplngShiireBankCode, 4, 0)           '取引銀行CD, numeric(4, 0)
    xSql = xSql & ",取引銀行支店CD = ?"
    Call xParameterList.AddNumeric(aplngShiireBankBranchCode, 4, 0)     '取引銀行支店CD, numeric(4, 0)
    xSql = xSql & ",預金種別 = ?"
    Call xParameterList.AddNumeric(aplngShiireYokinType, 1, 0)          '預金種別, numeric(1, 0)
    xSql = xSql & ",口座番号 = ?"
    Call xParameterList.AddVarchar(apstrShiireKouzaNumber, 13)          '口座番号, varchar(13)
    xSql = xSql & ",口座名 = ?"
    Call xParameterList.AddVarchar(apstrShiireKouzaName, 50)            '口座名, varchar(50)
    If apstrSeikyusyoHakkouZigyosyaNo <> "" Then
        xSql = xSql & ",適格請求書発行事業者登録番号 = '" & INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO & apstrSeikyusyoHakkouZigyosyaNo & "'"
    Else
        xSql = xSql & ",適格請求書発行事業者登録番号 = ''"
    End If                                                              '適格請求書発行事業者登録番号, varchar(14)
    xSql = xSql & ",消費税率区分 = ?"
    Call xParameterList.AddNumeric(apintDaihyoTaxRateKubun, 1, 0)       '消費税率区分, numeric(1, 0) 
    xSql = xSql & ",事業者区分 = ?"
    Call xParameterList.AddNumeric(aplngZigyosyaKubun , 1, 0)           '事業者区分, numeric(1, 0)
    xSql = xSql & ",税額算定区分 = ?"
    Call xParameterList.AddNumeric(aplngTaxSanteiKubun , 1, 0)          '税額算定区分, numeric(1, 0)
    xSql = xSql & ",事業者登録番号出力適用日 = ?"
    Call xParameterList.AddVarchar(apstrDateZigyosyaNo, 10)             '事業者登録番号出力適用日, varchar(10)
    xSql = xSql & ",新事業者区分 = ?"
    Call xParameterList.AddNumeric(aplngZigyosyaKubunNew , 1, 0)        '新事業者区分, numeric(1, 0)
    xSql = xSql & ",新税額算定区分 = ?"
    Call xParameterList.AddNumeric(aplngTaxSanteiKubunNew , 1, 0)       '新税額算定区分, numeric(1, 0)
    xSql = xSql & ",新事業者区分開始日 = ?"
    If apstrDateZigyosyaStart = "" Then
        apstrDateZigyosyaStart = "9999/99/99"
    End If
    Call xParameterList.AddVarchar(apstrDateZigyosyaStart, 10)          '新事業者区分開始日, varchar(10)
    xSql = xSql & ",ﾕｰｻﾞID = ?"
    Call xParameterList.AddVarchar(Session("LogonID"), 8)               'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & ",更新日付 = ?"
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)                 '更新日付, varchar(19)
    xSql = xSql & " WHERE "
    xSql = xSql & "     仕入先CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)         '仕入先CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateShiiresaki(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afUpdateShiiresaki = True
    
End Function

function afProcedureSeikyuKaiso1()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKaiso1()
'*  機能概要    : プロシージャ実行して(aspitdbext2019.aspit_seikyu.dbo.M_請求階層1)データ更新
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 24.1.17   V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'************************************************************************
	Dim xSql
	Dim apstrDetail

    afProcedureSeikyuKaiso1 = false

    On Error Resume Next

    'プロシージャを実行
    xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求階層1] "
	xSql = xSql & " @numUserKbn=2"
	xSql = xSql & ",@numKaisou1Cd=" &aplngLogonShiiresakiCd 
    xSql = xSql & ",@numInsertFlg=0"

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
		apstrDetail = "afProcedureSeikyuKaiso1(meisai.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
        Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求階層1]の再実行が必要です。【SQL】："& xSql)
		aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If

    afProcedureSeikyuKaiso1 = true

End function

Function afUpdateShiiresakiEigyosho()
'************************************************************************
'*  関数名      : Function afUpdateShiiresakiEigyosho
'*  機能概要    : M_仕入先営業所テーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateShiiresakiEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE M_仕入先営業所 SET"
    xSql = xSql & " M_仕入先営業所.営業所名称 = WM_取引設定_営業所情報_一時保存.営業所名称 "
    xSql = xSql & ",M_仕入先営業所.営業所略称 = WM_取引設定_営業所情報_一時保存.営業所略称 "
    xSql = xSql & ",M_仕入先営業所.所在地郵便番号 = WM_取引設定_営業所情報_一時保存.所在地郵便番号 "
    xSql = xSql & ",M_仕入先営業所.所在地1 = WM_取引設定_営業所情報_一時保存.所在地1 "
    xSql = xSql & ",M_仕入先営業所.所在地2 = WM_取引設定_営業所情報_一時保存.所在地2 "
    xSql = xSql & ",M_仕入先営業所.電話番号 = WM_取引設定_営業所情報_一時保存.電話番号 "
    xSql = xSql & ",M_仕入先営業所.FAX番号 = WM_取引設定_営業所情報_一時保存.FAX番号 "
    xSql = xSql & ",M_仕入先営業所.ﾕｰｻﾞID = ? "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    xSql = xSql & ",M_仕入先営業所.更新日付 = ? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM M_仕入先営業所 "
    xSql = xSql & "INNER JOIN WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & "ON "
    xSql = xSql & "M_仕入先営業所.営業所CD = WM_取引設定_営業所情報_一時保存.営業所CD "
    xSql = xSql & "AND M_仕入先営業所.仕入先CD = WM_取引設定_営業所情報_一時保存.仕入先CD "
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.企業CD = 0 "
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & "WHERE "
    xSql = xSql & "M_仕入先営業所.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateShiiresakiEigyosho(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afUpdateShiiresakiEigyosho = True
    
End Function

Function afDeleteShiiresakiEigyoshoInfo()
'************************************************************************
'*  関数名      : Function afDeleteShiiresakiEigyoshoInfo
'*  機能概要    : M_仕入先営業所_振込先情報テーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteShiiresakiEigyoshoInfo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM M_仕入先営業所_振込先情報 "
    xSql = xSql & " WHERE 営業所CD IN ( "
    xSql = xSql & "     SELECT 営業所CD "
    xSql = xSql & "     FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & "     WHERE WM_取引設定_営業所情報_一時保存.企業CD = 0 "
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " ) "
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteShiiresakiEigyoshoInfo(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afDeleteShiiresakiEigyoshoInfo = True
    
End Function

Function afInsertShiiresakiEigyoshoInfo()
'************************************************************************
'*  関数名      : Function afInsertShiiresakiEigyoshoInfo
'*  機能概要    : M_仕入先営業所_振込先情報テーブルの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertShiiresakiEigyoshoInfo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_仕入先営業所_振込先情報 ("
    xSql = xSql & "      仕入先CD "
    xSql = xSql & "     ,営業所CD "
    xSql = xSql & "     ,取引銀行CD "
    xSql = xSql & "     ,取引銀行支店CD "
    xSql = xSql & "     ,預金種別 "
    xSql = xSql & "     ,口座番号 "
    xSql = xSql & "     ,口座名 "
    xSql = xSql & "     ,ﾕｰｻﾞID "
    xSql = xSql & "     ,更新日付 "
    xSql = xSql & " )  "
    xSql = xSql & " SELECT "
    xSql = xSql & "     ? AS 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.営業所CD AS 営業所CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.取引銀行CD AS 取引銀行CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.取引銀行支店CD AS 取引銀行支店CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.預金種別 AS 預金種別 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.口座番号 AS 口座番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.口座名 AS 口座名 "
    xSql = xSql & "     ,? AS ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)           'ﾕｰｻﾞID
    xSql = xSql & "     ,? AS 更新日付 "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '更新日付
    xSql = xSql & " FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & " WHERE WM_取引設定_営業所情報_一時保存.企業CD = 0 "
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.取引銀行CD <> 0 "
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertShiiresakiEigyoshoInfo(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afInsertShiiresakiEigyoshoInfo = True
    
End Function

Function afUpdateUser_Kigyo()
'************************************************************************
'*  関数名      : Function afUpdateUser_Kigyo
'*  機能概要    : M_ユーザテーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateUser_Kigyo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE M_ユーザ SET"
    xSql = xSql & " 企業名称 = ?"
    Call xParameterList.AddVarchar(apstrShiireName, 50)             '仕入先名称, varchar(50)
    xSql = xSql & " ,更新日付 = ?  "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '更新日付
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND 利用者区分 = 2"
    xSql = xSql & " AND 企業名称 <> ?"
    Call xParameterList.AddVarchar(apstrShiireName, 50)             '仕入先名称, varchar(50)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateUser_Kigyo(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afUpdateUser_Kigyo = True
    
End Function

Function afUpdateUser_Tenpo()
'************************************************************************
'*  関数名      : Function afUpdateUser_Tenpo
'*  機能概要    : M_ユーザテーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateUser_Tenpo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE M_ユーザ SET"
    xSql = xSql & "  M_ユーザ.店舗名称 = WM_取引設定_営業所情報_一時保存.営業所名称 "
    xSql = xSql & " ,M_ユーザ.更新日付 = ? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '更新日付
    xSql = xSql & "FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_ユーザ.企業CD = WM_取引設定_営業所情報_一時保存.仕入先CD "
    xSql = xSql & "AND M_ユーザ.店舗CD = WM_取引設定_営業所情報_一時保存.営業所CD "
    xSql = xSql & "AND M_ユーザ.利用者区分 = 2 "
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.企業CD = 0 "
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & "AND WM_取引設定_営業所情報_一時保存.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "AND M_ユーザ.店舗名称 <> WM_取引設定_営業所情報_一時保存.営業所名称 "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateUser_Tenpo(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afUpdateUser_Tenpo = True
    
End Function

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case Else
        'エラーメッセージ
        xMessage = afGetMessage(aplngResultCode)
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
