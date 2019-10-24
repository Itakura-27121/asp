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
'*  ファイル名  : kensakuAjax_eigyoshoInfoSettingUpdate.asp
'*  機能概要    : 営業所情報設定の一時更新時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strEigyoshoInfoSettingWorkCreateDate")
    aplngSelectedKigyoCode      = apRequestDataMap.GetStr("hidEigyoshoInfoSettingSelectedKigyoCide")
    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("営業所情報設定の一時更新")
    
    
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
    
    '表示されている画面のワークを更新
    If Not afUpdateWork_Input() Then
        Exit Sub
    End If

    '一時保存データ事前削除
    If Not afDeleteTempSave_EigyoshoInfoSetting() Then
        Exit Sub
    End If

    'ワークから一時保存へ登録
    If Not afInsertTempSave() Then
        Exit Sub
    End If
    
End Sub
    Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngEigyoshoInfoSettingRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_eigyoshoInfoSettingUpdate.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afUpdateWork_Input = True
    
End Function

Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xlngEigyoshoCode
    Dim xstrEigyoshoName
    Dim xstrEigyoshoRyakusho
    Dim xstrEigyoshoZipCode
    Dim xstrEigyoshoAddress1
    Dim xstrEigyoshoAddress2
    Dim xstrEigyoshoTel
    Dim xstrEigyoshoFax
    Dim xlngEigyoshoBankCode
    Dim xlngEigyoshoBankBranchCode
    Dim xlngEigyoshoYokinType
    Dim xstrEigyoshoKouzaNumber
    Dim xstrEigyoshoKouzaName
    Dim xlngEigyoshoUpdateFlg
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngEigyoshoCode            = apRequestDataMap.GetLng("idEigyoshoCode_" & vIdx, 0)
    xstrEigyoshoName            = apRequestDataMap.GetStr("idEigyoshoName_" & vIdx)
    xstrEigyoshoRyakusho        = apRequestDataMap.GetStr("idEigyoshoRyakusho_" & vIdx)
    xstrEigyoshoZipCode         = apRequestDataMap.GetStr("idEigyoshoZipCode_" & vIdx)
    xstrEigyoshoAddress1        = apRequestDataMap.GetStr("idEigyoshoAddress1_" & vIdx)
    xstrEigyoshoAddress2        = apRequestDataMap.GetStr("idEigyoshoAddress2_" & vIdx)
    xstrEigyoshoTel             = apRequestDataMap.GetStr("idEigyoshoTel_" & vIdx)
    xstrEigyoshoFax             = apRequestDataMap.GetStr("idEigyoshoFax_" & vIdx)
    xlngEigyoshoBankCode        = apRequestDataMap.GetLng("idEigyoshoBankCode_" & vIdx, 0)
    xlngEigyoshoBankBranchCode  = apRequestDataMap.GetLng("idEigyoshoBankBranchCode_" & vIdx, 0)
    xlngEigyoshoYokinType       = apRequestDataMap.GetLng("intEigyoshoYokinType_" & vIdx, 9)
    xstrEigyoshoKouzaNumber     = apRequestDataMap.GetStr("idEigyoshoKouzaNumber_" & vIdx)
    xstrEigyoshoKouzaName       = apRequestDataMap.GetStr("idEigyoshoKouzaName_" & vIdx)
    If aplngSelectedKigyoCode = 0 Then
        xlngEigyoshoUpdateFlg   = 1
    Else
        xlngEigyoshoUpdateFlg   = apRequestDataMap.GetLng("idEigyoshoInfoUpdateFlg_" & vIdx, 0)
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_取引設定_営業所情報 SET"
    xSql = xSql & " 営業所名称 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoName, 50)                '営業所名称, varchar(50)
    xSql = xSql & ",営業所略称 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoRyakusho, 50)            '営業所略称, varchar(50)
    xSql = xSql & ",所在地郵便番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoZipCode, 8)              '所在地郵便番号,varchar(8)
    xSql = xSql & ",所在地1 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoAddress1, 50)            '所在地1, varchar(50)
    xSql = xSql & ",所在地2 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoAddress2, 50)            '所在地2, varchar(50)
    xSql = xSql & ",電話番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoTel, 13)                 '削除フラグ, varchar(13)
    xSql = xSql & ",FAX番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoFax, 13)                 'FAX番号, varchar(13)
    xSql = xSql & ",取引銀行CD = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoBankCode, 4, 0)          '取引銀行CD, numeric(4, 0)
    xSql = xSql & ",取引銀行支店CD = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoBankBranchCode, 4, 0)    '取引銀行支店CD, numeric(4, 0)
    xSql = xSql & ",預金種別 = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoYokinType, 1, 0)         '預金種別, numeric(1, 0)
    xSql = xSql & ",口座番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoKouzaNumber, 7)          '口座番号, varchar(7)
    xSql = xSql & ",口座名 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoKouzaName, 50)           '口座名, varchar(50)
    xSql = xSql & ",更新対象ﾌﾗｸﾞ = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoUpdateFlg, 1, 0)         '更新対象ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " WHERE SESSIONID = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    xSql = xSql & " AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '作成日時, varchar(19)
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)                 'サーバー名, varchar(20)
    xSql = xSql & " AND 仕入先CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)         '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND 営業所CD = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoCode, 8,0)               '営業所CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_eigyoshoInfoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteTempSave_EigyoshoInfoSetting()
'************************************************************************
'*  関数名      : Function afDeleteTempSave_EigyoshoInfoSetting
'*  機能概要    : 一時保存データ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTempSave_EigyoshoInfoSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 <= ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 営業所CD IN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             営業所CD "
    xSql = xSql & "         FROM "
    xSql = xSql & "             WM_取引設定_営業所情報 "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             SESSIONID = ?"
    xSql = xSql & "         AND 作成日時 = ?"
    xSql = xSql & "         AND サーバー名 = ?"
    xSql = xSql & "         AND 仕入先CD = ?"
    xSql = xSql & "         AND 企業CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "     )"
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTempSave_EigyoshoInfoSetting(kensakuAjax_eigyoshoInfoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTempSave_EigyoshoInfoSetting = True
    Case Else
        'SQL_NG
        afDeleteTempSave_EigyoshoInfoSetting = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertTempSave()
'************************************************************************
'*  関数名      : Function afInsertTempSave
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertTempSave = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & " ( "
    xSql = xSql & "      SESSIONID "
    xSql = xSql & "     ,作成日時 "
    xSql = xSql & "     ,サーバー名 "
    xSql = xSql & "     ,仕入先CD "
    xSql = xSql & "     ,企業CD "
    xSql = xSql & "     ,営業所CD "
    xSql = xSql & "     ,営業所名称 "
    xSql = xSql & "     ,営業所略称 "
    xSql = xSql & "     ,所在地郵便番号 "
    xSql = xSql & "     ,所在地1 "
    xSql = xSql & "     ,所在地2 "
    xSql = xSql & "     ,電話番号 "
    xSql = xSql & "     ,FAX番号 "
    xSql = xSql & "     ,取引銀行CD "
    xSql = xSql & "     ,取引銀行支店CD "
    xSql = xSql & "     ,預金種別 "
    xSql = xSql & "     ,口座番号 "
    xSql = xSql & "     ,口座名 "
    xSql = xSql & "     ,営業所名称_ﾏｽﾀ "
    xSql = xSql & "     ,営業所略称_ﾏｽﾀ "
    xSql = xSql & "     ,所在地郵便番号_ﾏｽﾀ "
    xSql = xSql & "     ,所在地1_ﾏｽﾀ "
    xSql = xSql & "     ,所在地2_ﾏｽﾀ "
    xSql = xSql & "     ,電話番号_ﾏｽﾀ "
    xSql = xSql & "     ,FAX番号_ﾏｽﾀ "
    xSql = xSql & "     ,取引銀行CD_ﾏｽﾀ "
    xSql = xSql & "     ,取引銀行名_ﾏｽﾀ "
    xSql = xSql & "     ,取引銀行支店CD_ﾏｽﾀ "
    xSql = xSql & "     ,取引銀行支店名_ﾏｽﾀ "
    xSql = xSql & "     ,預金種別_ﾏｽﾀ "
    xSql = xSql & "     ,預金種別名_ﾏｽﾀ "
    xSql = xSql & "     ,口座番号_ﾏｽﾀ "
    xSql = xSql & "     ,口座名_ﾏｽﾀ "
    xSql = xSql & "     ,更新対象ﾌﾗｸﾞ "
    xSql = xSql & "     ,行番号 "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT"
    xSql = xSql & "      WM_取引設定_営業所情報.SESSIONID "
    xSql = xSql & "     ,WM_取引設定_営業所情報.作成日時 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.サーバー名 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.仕入先CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報.企業CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報.営業所CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報.営業所名称 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.営業所略称 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.所在地郵便番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.所在地1 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.所在地2 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.電話番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.FAX番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.取引銀行CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報.取引銀行支店CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報.預金種別 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.口座番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.口座名 "
    xSql = xSql & "     ,WM_取引設定_営業所情報.営業所名称_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.営業所略称_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.所在地郵便番号_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.所在地1_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.所在地2_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.電話番号_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.FAX番号_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.取引銀行CD_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.取引銀行名_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.取引銀行支店CD_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.取引銀行支店名_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.預金種別_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.預金種別名_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.口座番号_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.口座名_ﾏｽﾀ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.更新対象ﾌﾗｸﾞ "
    xSql = xSql & "     ,WM_取引設定_営業所情報.行番号 "
    xSql = xSql & " FROM "
    xSql = xSql & "     WM_取引設定_営業所情報 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     WM_取引設定_営業所情報.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_営業所情報.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_営業所情報.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    xSql = xSql & " AND WM_取引設定_営業所情報.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    xSql = xSql & " AND WM_取引設定_営業所情報.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTempSave(kensakuAjax_eigyoshoInfoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertTempSave = True
    Case Else
        'SQL_NG
        afInsertTempSave = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"一時保存を行いました。"
        If aplngSelectedKigyoCode = 0 Then
            xMessage =         "<p>一時保存を行いました。</p>" + "<p>閉じるボタン押下後の基本設定画面の「設定」を押下すると設定完了となります。</p>"
        Else
            xMessage =         "<p>一時保存を行いました。</p>" + "<p>閉じるボタン押下後の取引設定画面の「更新」を押下すると更新完了となります。</p>"
        End if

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
