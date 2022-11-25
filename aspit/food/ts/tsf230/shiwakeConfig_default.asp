<!-- shiwakeConfig_default.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../tsf230/shiwakeConfig_View.asp"-->
<!--#INCLUDE FILE="../tsf230/shiwakeConfig_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : shiwakeConfig_default.asp
'*  機能概要    : 会計連携ダウンロード：売上・小口現金仕訳設定
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
    apintSubTitleNo = 2
    apintDefault_FcMode = CInt(Right(Session("PROCID") ,1))
    apintTenpoKbn = G_CON_TENPO_KBN_TENPO_HAISOU
    'apblnDegugMode = True
    
    'DB接続
    If Not(cfConnectDatabase) Then
        apstrMessage = MSG_ERR001
        'エラーログ
        apstrDetail = "(shiwakeConfig_default.asp):" & err.Description
        Call asErrorLogTxt(apstrDetail)
    End If
    
    'サブタイトルの取得
    apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, apintSubTitleNo, P_CON_LOG_NAME, apblnDegugMode)
    '閉店起点日の取得
    Call asGetKitenDay()
    '店舗一覧をワークに登録
    Call cfCheckSelectBoxMaster_Param(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), apblnDegugMode)
    
    '小口現金科目マスタの存在チェック
    Call afIsExistsKoguchiKamoku()
    
    Call cfCloseDatabase
    
    'HTMLを作成
    Call asCreateShiwakeConfigHtml()

Sub asGetKitenDay()
'************************************************************************
'*  関数名      : Sub asGetKitenDay
'*  機能概要    : 閉店起点日の取得処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xintKessanDay   '決算日
    Dim xintGetudoFlg   '月度ﾌﾗｸﾞ
    Dim xintGetsudo
    Dim xTemp
    
    apstrDefault_KitenDay = ""
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WITH(NOLOCK) WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)         '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKitenDay(shiwakeConfig_default.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKitenDay(shiwakeConfig_default.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
        xintKessanDay = CInt(xTempTbl(0,0))
        xintGetudoFlg = CInt(xTempTbl(1,0))
        '基点日の算出
        Call csGetGetudo(cfSetDatetime(), xintKessanDay ,xintGetudoFlg, xintGetsudo)
        Call csGetGetudoDate(xintGetsudo, xintKessanDay, xintGetudoFlg, apstrDefault_KitenDay, xTemp)
    End Select
    Set xParameterList = Nothing
    
End Sub


Function afIsExistsKoguchiKamoku()
'************************************************************************
'*  関数名      : Function afIsExistsKoguchiKamoku
'*  機能概要    : 小口現金科目マスタの存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT * FROM [M_小口現金科目] WITH(NOLOCK) WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業CD:Numeric(8, 0)
    
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsExistsKoguchiKamoku(shiwakeConfig_default.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
        apstrMessage = ""
    Case SQL_DATA_NONE
        '成功（データあり）
        apstrMessage = Replace(MSG_INF005, "{0}", "小口現金科目")
    Case Else
        'DBエラー
        apstrMessage = MSG_ERR001
    End Select
    Set xParameterList = Nothing
    
    afIsExistsKoguchiKamoku = True
End Function
%>
