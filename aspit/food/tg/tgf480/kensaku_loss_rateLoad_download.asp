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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/vbs_vbscript_zaikoshokai.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku_loss_rateLoad_download.asp
'*  機能概要    :「ロス率」ダウンロード処理のajax処理
'*  備考        : ダウンロードは、表示桁数の制御は行わない
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    '検索画面での指定条件
    Dim apintShukeiFlg          '集計ﾌﾗｸﾞ
    Dim apintHyojijun           '表示順 
    Dim apintSortMode           'ソート順 昇順or降順

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If

    Call csCollectOperationLog("ダウンロード(ロス率)")

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("intFcMode", 0)
    apstrSelKigyoName           = apRequestDataMap.GetStr("selKigyoName")
    apintMeisaiGyoKbn           = apRequestDataMap.GetInt("intMeisaiGyoKbn", P_CON_KBN_MEISAI_GYO_TENPOBUMON)
    apintMeisaiValueKbn         = apRequestDataMap.GetInt("intMeisaiValueKbn", 1)
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = apRequestDataMap.GetStr("strShokuzaiCode")
    apintShokuzaiCodeMethod     = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    apintTargetDateKbn          = apRequestDataMap.GetInt("rdoDateMode", 1)
    apdateTargetDateFrom        = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateFrom"))
    apdateTargetDateTo          = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateTo"))
    apintLossRateKbn            = apRequestDataMap.GetInt("selLossRateKbn",0)
    aplngLossRate               = apRequestDataMap.GetLng("lngLossRate",null)
    apintLossRateBorderKbn      = apRequestDataMap.GetInt("selLossRateBorderKbn",0)
    apintMinusLossRateFlg       = apRequestDataMap.GetInt("chkMinusLossRateFlg", 1)
    apstrSelShokuzaiBunrui      = apRequestDataMap.GetStrNullToDefault("idDaiChuBunruiSelector","0")
    aplngSelKigyoCd             = apRequestDataMap.GetLng("idKigyoSelector", aplngLogonKigyoCd)
    apstrSelChiku               = apRequestDataMap.GetStrNullToDefault("idChikuSelector","0")
    apstrSelGyotai              = apRequestDataMap.GetStrNullToDefault("idGyotaiSelector","0")
    apstrSelTenpo               = apRequestDataMap.GetStrNullToDefault("idTenpoSelector", "0")
    apstrSelBumon               = apRequestDataMap.GetStrNullToDefault("idBumonSelector", "0")    
    apintLossKbn                = apRequestDataMap.GetInt("rdoLossKubun", 0)
    apintHanseihinKbn           = apRequestDataMap.GetInt("rdoHanSeihinKubun", P_CON_HANSEIHIN_KBN_ALL)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintShukeiFlg              = apRequestDataMap.GetInt("intShukeiFlg", 0)
    apintHyojijun               = apRequestDataMap.GetInt("intHyojijun", 0)
    apintSortMode               = apRequestDataMap.GetInt("intSortMode", 0)
    apstrKigyoShokuzaiCd        = apRequestDataMap.GetStr("strKigyoShokuzaiCd")
    apintTenpoCd                = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBumonCd                = apRequestDataMap.GetInt("intBumonCd", 0)
    apstrShimeNengetsu          = apRequestDataMap.GetStr("hidZaikoShimeNengetsu")
    
    '--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apstrPdfName             = ""
    apstrKitenDay            = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintShoriMode           = P_CON_SHORI_MODE_LOSSRATE
    apintResultCode          = G_CON_RESULT_CODE_SUCCESSFUL
    apstrShimeMatsubi        = FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu) - 1)
    apstrShimeNextNengetsu   = Left(FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu)),7)
    apblnValueMoney          = (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND)
    apblnValueAmount         = (apintMeisaiValueKbn =P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND)

   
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
    Dim xSql
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    asMain_Download = False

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
    
    If apstrKigyoShokuzaiCd = "" And apintTenpoCd = 0 Then    
        '--------------------------------------------------------
        ' ワーク件数から集計データかどうかを判断
        '--------------------------------------------------------
        If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
            If apintTenpoBumonCnt = 1 Then
                apintShukeiFlg = 0
            Else
                apintShukeiFlg = 1
            End If
        Else
            If apintShokuzaiCnt = 1 Then
                apintShukeiFlg = 0
            Else
                apintShukeiFlg = 1
            End If
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    Select Case apintMeisaiGyoKbn
    Case P_CON_KBN_MEISAI_GYO_SHOKUZAI
        '対象店舗情報取得処理
        If Not afGetWorkData_TenpoInfo() Then
            Exit Function
        End If
    Case P_CON_KBN_MEISAI_GYO_TENPOBUMON
        '対象食材情報取得処理
        If Not afGetWorkData_ShokuzaiInfo() Then
            Exit Function
        End If
    End Select


    '--------------------------------------------------------
    ' 直接編集項目取得
    '--------------------------------------------------------
    '【指定期間取得】
    apstrShiteiKikan =  afFormatShiteiKikan(apintTargetDateKbn, apdateTargetDateFrom, apdateTargetDateTo)
    
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
        If apintShukeiFlg = 1 Then
            apstrTargetHeaderName = apstrTargetTenpoName & "（" & apstrTargetBumonName & "）他" & apintTargetTenpoCnt - 1  & "店舗部門"
        Else
            apstrTargetHeaderName = apstrTargetTenpoName & "（" & apstrTargetBumonName & "）"
        End If
    Else
  '【明細行区分:店舗部門明細】
        If apintShukeiFlg = 1 Then
            apstrTargetHeaderName = apstrTargetShokuzaiName & "他" & apintTargetShokuzaiCnt - 1  & "食材"
        Else
            apstrTargetHeaderName = apstrTargetShokuzaiName
        End If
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
    <input type="hidden" id="hidDownloadResult"            name="hidDownloadResult"            value="<% cwStr(apintResultCode) %>" />
    <input type="hidden" id="hidDown_strLogName"           name="hidDown_strLogName"           value="<%=apstrLogName %>">
    <input type="hidden" id="hidDown_intMeisaiGyoKbn"      name="hidDown_intMeisaiGyoKbn"      value="<%=apintMeisaiGyoKbn %>">
    <input type="hidden" id="hidDown_intMeisaiValueKbn"    name="hidDown_intMeisaiValueKbn"    value="<%=apintMeisaiValueKbn %>">
    <input type="hidden" id="hidDown_intShukeiFlg"         name="hidDown_intShukeiFlg"         value="<%=apintShukeiFlg %>">
    <input type="hidden" id="hidDown_intTenpoCd"           name="hidDown_intTenpoCd"           value="<%=apintTenpoCd %>">
    <input type="hidden" id="hidDown_intBumonCd"           name="hidDown_intBumonCd"           value="<%=apintBumonCd %>">
    <input type="hidden" id="hidDown_strKigyoShokuzaiCd"   name="hidDown_strKigyoShokuzaiCd"   value="<%=apstrKigyoShokuzaiCd %>">
    <input type="hidden" id="hidDown_intHyojijun"          name="hidDown_intHyojijun"          value="<%=apintHyojijun %>">
    <input type="hidden" id="hidDown_strWorkCreateDate"    name="hidDown_strWorkCreateDate"    value="<%=apstrWorkCreateDate %>">
    <input type="hidden" id="hidDown_intLossRateKbn"       name="hidDown_intLossRateKbn"       value="<%=apintLossRateKbn %>">
    <input type="hidden" id="hidDown_intLossRate"          name="hidDown_intLossRate"          value="<%=aplngLossRate %>">
    <input type="hidden" id="hidDown_intLossRateBorderKbn" name="hidDown_intLossRateBorderKbn" value="<%=apintLossRateBorderKbn %>">
    <input type="hidden" id="hidDown_intMinusLossRateFlg"  name="hidDown_intMinusLossRateFlg"  value="<%=apintMinusLossRateFlg %>">
    <input type="hidden" id="hidDown_intSortMode"          name="hidDown_intSortMode"          value="<%=apintSortMode %>">
    <input type="hidden" id="hidDown_strTargetHeaderName"  name="hidDown_strTargetHeaderName"  value="<%=apstrTargetHeaderName %>">  <%'対象ヘッダー項目名'%>
    <input type="hidden" id="hidDown_strTargetDate"        name="hidDown_strTargetDate"        value="<%=apstrShiteiKikan %>">       <%'指定期間'%>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
<%
End Sub
%>