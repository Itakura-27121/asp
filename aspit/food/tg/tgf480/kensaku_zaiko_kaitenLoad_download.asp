<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/vbs_vbscript_zaikoshokai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 「在庫回転期間」ダウンロード処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************    

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If

    Call csCollectOperationLog("ダウンロード(在庫回転期間)")
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("intFcMode", 0)
    apstrSelKigyoName           = apRequestDataMap.GetStr("selKigyoName")
    aplngSelKigyoCd             = apRequestDataMap.GetLng("idKigyoSelector",0)
    apintKijunTenpo             = apRequestDataMap.GetInt("idTenpoSelector",0)
    apintKijunBumon             = apRequestDataMap.GetInt("idBumonSelector",0)
    apstrKijunTenpoName         = apRequestDataMap.GetStr("hidSelTenpoName")
    apstrKijunBumonName         = apRequestDataMap.GetStr("hidSelBumonName")
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = Replace(apRequestDataMap.GetStr("strShokuzaiCode"),vbLf,",")
    apintShokuzaiCodeMethod     = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    apdateKijun                 = apRequestDataMap.GetStr("hidKijunDate")
    apstrKijunGatsudoFirstDate  = apRequestDataMap.GetStr("hidKijunFrom")
    apintTargetDateKbn          = apRequestDataMap.GetInt("rdoDateMode", 1)
    apdateTargetDateFrom        = apRequestDataMap.GetStr("hidTargetDateFrom")
    apdateTargetDateTo          = apRequestDataMap.GetStr("hidTargetDateTo")

    apstrSelShokuzaiBunrui      = apRequestDataMap.GetStrNullToDefault("idDaiChuBunruiSelector","0")
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrZaikoKanriKikanFrom    = cfFormatDateYMD(apRequestDataMap.GetStr("hidZaikoKanriKikanFrom"))
    apstrZaikoKanriKikanTo      = cfFormatDateYMD(apRequestDataMap.GetStr("hidZaikoKanriKikanTo"))
    apintHanseihinKbn           = apRequestDataMap.GetInt("rdoHanSeihinKubun", P_CON_HANSEIHIN_KBN_ALL)
    apstrShimeNengetsu          = apRequestDataMap.GetStr("hidZaikoShimeNengetsu")
    apstrTargetTenpoBumonList   = apRequestDataMap.GetStr("strTenpoBumonList")
    apintChkSaveTenpoBumon      = apRequestDataMap.GetInt("chkSaveKanrenTenpoBumon", 0)
    apintKeihiKamokuKbn         = apRequestDataMap.GetInt("hidKeihiKamokuKbn", 0)
    apintChkKetaFlg             = apRequestDataMap.GetInt("chkKetaFlg", 0)
    If apRequestDataMap.GetInt("hidSenniFlg", 0) = 1 Then
        apintKijunTenpo = apRequestDataMap.GetInt("hidKijunTenpo",0)
        apintKijunBumon = apRequestDataMap.GetInt("hidKijunBumon",0)
    End If

    
    '--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apintShoriMode              = P_CON_SHORI_MODE_ZAIKOKAITEN
    apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
    apstrShimeMatsubi           = FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu) - 1)
    apstrShimeNextNengetsu      = Left(FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu)),7)

    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If Not asMain_Download() Then
        If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
           apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateHtml_Download()
    Set apRequestDataMap = Nothing
    
Function asMain_Download()
'************************************************************************
'*  関数名      : Function asMain_Download()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
    
    asMain_Download = False
    
    '--------------------------------------------------------
    ' G_在庫照会対象店舗部門Fに登録
    '--------------------------------------------------------
    If apintChkSaveTenpoBumon = 1 Then
        If Not afInsertWork_TargetTenpoBumon() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    ' ワークテーブル内のデータ事前削除
    '--------------------------------------------------------
    If Not afDeleteWork_MeisaiSearch() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 検索結果を全てワークテーブルに登録
    '--------------------------------------------------------
    If Not afInsertWork_MeisaiSearch() Then
        Exit Function
    End If
    
    If apintShokuzaiCnt = 0 Or apintTenpoBumonCnt = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 指定期間フォーマット
    '--------------------------------------------------------
    apstrShiteiKikan =  afFormatShiteiKikan(apintTargetDateKbn, apdateTargetDateFrom, apdateTargetDateTo)

    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
    asMain_Download = True
    
End Function

Sub asCreateHtml_Download()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Download()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    %>
    <input type="hidden" id="hidDownloadResult"           name="hidDownloadResult"           value="<% cwStr(apintResultCode) %>" />
    <input type="hidden" id="hidDown_strLogName"          name="hidDown_strLogName"          value="<%=apstrLogName %>">
    <input type="hidden" id="hidDown_intKijunKigyo"       name="hidDown_intKijunKigyo"       value="<%=aplngSelKigyoCd %>">
    <input type="hidden" id="hidDown_intKijunTenpo"       name="hidDown_intKijunTenpo"       value="<%=apintKijunTenpo %>">
    <input type="hidden" id="hidDown_intKijunBumon"       name="hidDown_intKijunBumon"       value="<%=apintKijunBumon %>">
    <input type="hidden" id="hidDown_strWorkCreateDate"   name="hidDown_strWorkCreateDate"   value="<%=apstrWorkCreateDate %>">
    <input type="hidden" id="hidDown_strTargetDate"       name="hidDown_strTargetDate"       value="<%=apstrShiteiKikan %>">    <%'指定期間'%>
    <input type="hidden" id="hidDown_dateKijun"           name="hidDown_dateKijun"           value="<%=apdateKijun %>">          <%'基準日'%>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
<%
End Sub
%>