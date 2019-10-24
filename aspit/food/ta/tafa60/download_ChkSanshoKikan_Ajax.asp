<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Common.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Control.asp"-->
<!--#INCLUDE FILE="../tafa60/common_vbscript.asp"-->

<%
'************************************************************************
'*  ファイル名  : download_ChkSanshoKikan_Ajax
'*  機能概要    : 参照期間チェック
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim aplngResultCode             '結果コード
Dim apintPatternCd              'ﾊﾟﾀｰﾝCD
Dim apRequestDataMap

Dim aplngKigyoCode
Dim apstrTenpoCodeCsv
Dim apstrGyotaiCodeCsv
Dim apstrChikuCodeCsv
Dim apstrBunsekiGroupCodeCsv

Dim aplngTaishoKikanShiteiMethod
Dim aplngTaishoKikanShiteiRange
Dim apstrTaishoKikanFrom

Dim aparrKigyoCd()              '企業ｺｰﾄﾞ
Dim apstrTaishoDateFrom_WeekFirstDate
Dim apstrDLViewName

Dim apstrSanshoNendo        '参照年度
Dim apstrSanshoGatudo       '参照月度
Dim apstrSanshoShu          '参照週
Dim apstrSanshoDay          '参照日付
Dim apstrSanshoSysDate      '参照年度と比較するためのSYS年度

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
   		Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName             = apRequestDataMap.GetStr("strLogName")
    apintFcMode              = apRequestDataMap.GetLng("idSelect_Common_Mode", 0)
    apintPatternCd           = apRequestDataMap.GetLng("selDLPattern", 0)
    Select Case apintFcMode
    Case G_CON_FC_MODE_NORMAL
        aplngKigyoCode        = apstrLogonKigyoCd
    Case G_CON_FC_MODE_SEE
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SER
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SVR
        aplngKigyoCode        = 0
    End Select
    apstrTenpoCodeCsv        = apRequestDataMap.GetStr("idTenpoSelector")
    apstrGyotaiCodeCsv       = apRequestDataMap.GetStr("idGyotaiSelector")
    apstrChikuCodeCsv        = apRequestDataMap.GetStr("idChikuSelector")
    apstrBunsekiGroupCodeCsv = apRequestDataMap.GetStr("idBunsekiSelector")
    aplngTaishoKikanShiteiMethod = apRequestDataMap.GetLng("rdoDateJyoken", P_CON_DATEKIKAN_DATEKUBUN_DATE)
    aplngTaishoKikanShiteiRange  = apRequestDataMap.GetLng("rdoDateKikan", P_CON_DATEKIKAN_TANJITSU)
    apstrDLViewName          = apRequestDataMap.GetStr("hidDLViewName_" & apintPatternCd)
    apstrTaishoDateFrom_WeekFirstDate = apRequestDataMap.GetStr("hidTaishoDateFrom_WeekFirstDate")

    apstrMessage = ""
    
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
        apstrMessage = MSG_ERR001
    End If
    
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        apstrMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        apstrMessage = MSG_ERR057
    End Select

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************

    '--------------------------------------------------
    ' 参照期間チェック
    '--------------------------------------------------
    If Not afChkSanshoKikan() Then
        Exit Sub
    End If
    
End Sub

Function afChkSanshoKikan()
'************************************************************************
'*  関数名      : Function afChkTenpoDateCntControl
'*  機能概要    : 店舗日付件数制御値より対象店舗数が多いかどうかをチェックする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
Dim xstrTaishoKikanTo
Dim xintResult

    afChkSanshoKikan = False

    '--------------------------------------------------
    ' 対象期間From / to (対象日数)の取得
    '--------------------------------------------------
    If Not afGetTaishoKikanFromAndTo(aplngTaishoKikanShiteiMethod,aplngTaishoKikanShiteiRange,apstrTaishoKikanFrom,xstrTaishoKikanTo) Then
        apstrMessage = MSG_ERR001
        Exit Function
    End If

	'----------------------------------------------
	' 参照期間対象ﾁｪｯｸ(管理者以外)
	'----------------------------------------------
    If Trim(Session("ComType")) <> CON_ASPIT Then
        '参照日付を取得する企業を検索
        xintResult = afGetSanshoKigyo(aparrKigyoCd)

        If xintResult = SQL_NG Then
            apstrMessage = MSG_ERR001
            Exit Function
        Else
            If xintResult = SQL_DATA_NONE Then
                '選択した地区・業態・店舗の組み合わせが存在しない場合は、ログイン企業で参照期間を取得する
                Redim aparrKigyoCd(0, 0)
                aparrKigyoCd(0, 0) = apstrLogonKigyoCd
            End If
            xintResult = afCompareSanshoKikan(aparrKigyoCd, apstrDLViewName, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoShu, apstrSanshoDay, apstrSanshoSysDate)
            Select Case xintResult
            Case SQL_SUCCESS
                If Not (afValidateTaishoKikan) Then
		            apstrMessage = "参照期間外です。<br>年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、週・日：" & apstrSanshoDay & "以降のデータが参照可能です。"
                    Exit Function
                End If
            Case SQL_DATA_NONE
            Case SQL_NG
                apstrMessage = MSG_ERR001
                Exit Function
            End Select
        End If

    End If

    afChkSanshoKikan = True
End Function

Function afValidateTaishoKikan()
'************************************************************************
'*  関数名　　: Function afValidateTaishoKikan() 
'*  機能概要　: 参照期間対象チェック
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim xintKessanDay		                '決算日
Dim xintKessanM                         '決算月
Dim xintGatsudoFlg		                '月度ﾌﾗｸﾞ
Dim xintNendoFlg		                '年度ﾌﾗｸﾞ
Dim xintGetudoFlg                       '月度ﾌﾗｸﾞ
Dim xintShoyobi                         '週初曜日
Dim xstrShonichi                        '週初日
Dim xstrGatsudo                         '対象月度
Dim xstrTaishoDateFrom_WeekLastDate     '対象週の最終日

    afValidateTaishoKikan = False

	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(xintKessanDay, xintGatsudoFlg, xintKessanM, xintNendoFlg, xstrShonichi, xintShoyobi)) Then
		Exit Function
	End If

    '対象日付の最小値を取得
    Select Case aplngTaishoKikanShiteiMethod
	'月度指定
	Case P_CON_DATEKIKAN_DATEKUBUN_GATSUDO
	    '対象日Fromの月度を取得
	    Call csGetGetudo(apstrTaishoKikanFrom, xintKessanDay, xintGatsudoFlg, xstrGatsudo)
        If Left(xstrGatsudo, 7) < Left(apstrSanshoGatudo, 7) Then
            Exit Function
        End If
	'週指定
	Case P_CON_DATEKIKAN_DATEKUBUN_WEEK
        If Cstr(apstrTaishoDateFrom_WeekFirstDate) < Cstr(apstrSanshoDay) Then
            Exit Function
        End If
	'日指定
	Case P_CON_DATEKIKAN_DATEKUBUN_DATE
        If apstrTaishoKikanFrom < Cstr(apstrSanshoDay) Then
            Exit Function
        End If
    End Select

    afValidateTaishoKikan = True

End Function    
%>
