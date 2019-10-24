<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../tmf400/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_checkChangeTaxDenpyo.asp
'*  機能概要    : 消費税計算方法切替月度変更時の計算方法変更対象伝票が存在するかどうかのチェック処理Ajax
'*  備考        : 
'*  更新履歴    : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
Dim aplngDenpyoExistsFlg      '消費税計算方法切替月度変更時の計算方法変更対象伝票の存在フラグ
Dim apstrTaxKeisanHouhouKirikaeGatsudo_Before  '消費税計算方法切替月度 変更前の値
Dim apstrTaxKeisanHouhouKirikaeGatsudo_After   '消費税計算方法切替月度 変更後の値
Dim aplngTaxKeisanHouhouKubun_Before           '消費税計算方法区分 変更前の値
Dim aplngTaxKeisanHouhouKubun_After            '消費税計算方法区分 変更後の値
Dim aplngShimeDay                              '締日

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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    aplngShiiresakiCode  = apRequestDataMap.GetLng("lngShiiresakiCode" , 0)
    apstrTaxKeisanHouhouKirikaeGatsudo_Before = apRequestDataMap.GetStrNullToDefault("selTaxKeisanHouhouKirikaeGatsudo_Before","")
    apstrTaxKeisanHouhouKirikaeGatsudo_After  = apRequestDataMap.GetStrNullToDefault("selTaxKeisanHouhouKirikaeGatsudo_After" ,"")
    aplngTaxKeisanHouhouKubun_Before          = apRequestDataMap.GetLng("lngTaxKeisanHouhouKubun_Before", G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX)
    aplngTaxKeisanHouhouKubun_After           = apRequestDataMap.GetLng("lngTaxKeisanHouhouKubun_After" , G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX)
    aplngShimeDay                             = apRequestDataMap.GetLng("selShimebiList", 99)
    apintResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("食材承認ルート一括更新処理")    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase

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
'*  備考        : 月度フラグは固定で1、決算日に関しては画面項目の"締日"を使用する
'*  更新履歴    : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
Dim xTemp
Dim xGatsudo
Dim xMaxGatsudoDate
Dim xMinGatsudoDate
    
    '変更前と変更後の切替月度のうち小さい方の月度に関して月度開始日を求める
    If apstrTaxKeisanHouhouKirikaeGatsudo_Before > apstrTaxKeisanHouhouKirikaeGatsudo_After Then
    	xGatsudo = apstrTaxKeisanHouhouKirikaeGatsudo_After
    Else
    	xGatsudo = apstrTaxKeisanHouhouKirikaeGatsudo_Before
    End If
    
    '月度開始日を取得
    Call csGetGetudoDate(xGatsudo, aplngShimeDay, 1, xMinGatsudoDate, xTemp)
    
    If aplngTaxKeisanHouhouKubun_Before = aplngTaxKeisanHouhouKubun_After Then
        '変更前と変更後の切替月度のうち大きい方の月度に関してその月度未満(-1月)の月度終了日を求める
        If apstrTaxKeisanHouhouKirikaeGatsudo_Before > apstrTaxKeisanHouhouKirikaeGatsudo_After Then
    	    xGatsudo = apstrTaxKeisanHouhouKirikaeGatsudo_Before
        Else
    	    xGatsudo = apstrTaxKeisanHouhouKirikaeGatsudo_After
        End If
        xGatsudo = LEFT(DateAdd("m", -1, xGatsudo), 7)
    
        '月度終了日を取得
        Call csGetGetudoDate(xGatsudo, aplngShimeDay, 1, xTemp, xMaxGatsudoDate)
    Else
        '消費税計算方法区分自体が変わった場合、変更最小月度開始日以降の全ての伝票の計算方法が変わる事になるため、月度終了日を指定しない
        xMaxGatsudoDate = "9999/99/99"
    End If
    
    '伝票の存在チェックを行う
    If Not afGetDenpyoExistFlg(aplngLogonKigyoCd , aplngShiiresakiCode , xMinGatsudoDate , xMaxGatsudoDate , aplngDenpyoExistsFlg) Then
        Exit Sub
    End If
        
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

End Sub


Function afGetDenpyoExistFlg(ByVal vKigyoCode , ByVal vShiiresakiCode , ByVal vDateFrom , ByVal vDateTo , ByRef vExistFlgResult)
'************************************************************************
'*  関数名      : Function afGetDenpyoExistFlg()
'*  機能概要    : 指定期間内に伝票が存在するかどうかを調べる
'*  引数        : vKigyoCode      : 企業CD
'*              : vShiiresakiCode : 仕入先CD
'*              : vDateFrom       : 指定範囲From(yyyy/MM/dd)
'*              : vDateTo         : 指定範囲To(yyyy/MM/dd)
'*              : vExistFlgResult : 存在フラグ (ByRef)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetDenpyoExistFlg = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & " FROM [S_入出荷予定伝票HF] WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD           = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)      '企業CD  , numeric(8, 0)
    xSql = xSql & "   AND 仕入先CD         = ? "
    Call xParameterList.AddNumeric(vShiiresakiCode, 8, 0) '仕入先CD, numeric(8, 0)
    xSql = xSql & "   AND 精算仕入日 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(vDateFrom, 10)  '指定範囲From, varchar(10)
    Call xParameterList.AddVarchar(vDateTo  , 10)  '指定範囲To  , varchar(10)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetDenpyoExistFlg(kensakuAjax_checkChangeTaxDenpyo.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        vExistFlgResult = 1
    Case SQL_DATA_NONE
        vExistFlgResult = 0
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetDenpyoExistFlg = True

End Function


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write afGetMessage(apintResultCode) %>"
,"lngDenpyoExistsFlg" : <% cwStr(aplngDenpyoExistsFlg) %>
}
<%
End Sub
%>
