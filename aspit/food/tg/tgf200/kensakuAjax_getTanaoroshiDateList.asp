<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf200/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_getTanaoroshiDateList.asp
'*  機能概要    : [M_在庫ｺﾝﾄﾛｰﾙ]情報及び棚卸カレンダー情報取得のajax処理
'*  備考        : 店舗名セレクト変更時に呼び出される
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName    = apRequestDataMap.GetStr("strLogName")
    aplngKigyo      = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpo      = apRequestDataMap.GetInt("intTenpo", 0)
    apintBumon      = apRequestDataMap.GetInt("intBumon", 0)
    apintFcMode     = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL  '※失敗が含まれる場合NGに変更
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_GetTanaoroshiDateList()
    
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call asCreateJSON_GetTanaoroshiDateList()
    
    Set apRequestDataMap = Nothing
    
Sub asMain_GetTanaoroshiDateList()
'************************************************************************
'*  関数名      : Sub asMain_GetTanaoroshiDateList()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************
    Dim xTemp
    Set apobjZaikoCtl = Nothing
    Set apobjHacchuControl = Nothing
    aplngTanaCalendarCnt = 0
    Erase aparrTanaCalendarTbl
    
    '[M_在庫ｺﾝﾄﾛｰﾙ]情報を取得
    If Not afGetZaikoCtl(aplngKigyo, apobjZaikoCtl) Then
        Exit Sub
    End If
    If aplngKigyo = 0 Then
        aplngKigyo = apobjZaikoCtl.lngKigyo
    End If
    
    '[M_発注ｺﾝﾄﾛｰﾙ]情報を取得
    If Not afGetHacchuControl(aplngKigyo, apobjHacchuControl) Then
        Exit Sub
    End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(aplngKigyo, apintKessanDay, apintGatsudoFlg)) Then
        Exit Sub
    End If
    
    '店舗INDEX→店舗CD
    apintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyo, apintTenpo, apblnConst_DebugMode)
    '棚卸カレンダー情報を取得
    If Not(afGetTanaoroshiCalendarInfo(aplngKigyo, apintTenpoCd, apobjZaikoCtl, aplngTanaCalendarCnt, aparrTanaCalendarTbl)) Then
        Exit Sub
    End If
    
    '発注分類使用期間を取得
    Call csGetGetudoDate(apobjZaikoCtl.strShimeYM, apintKessanDay, apintGatsudoFlg, apdateHacchuBunruiUseDateFrom, xTemp)
    Call csGetGetudoDate(apobjZaikoCtl.strShimeYMNext2, apintKessanDay, apintGatsudoFlg, xTemp, apdateHacchuBunruiUseDateTo)
    
End Sub

Sub asCreateJSON_GetTanaoroshiDateList()
'************************************************************************
'*  関数名      : Sub asCreateJSON_GetTanaoroshiDateList()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************
    Response.Write "{" & afWrapStr("intResultCode") & ":" & afWrapVal(apintResultCode)
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Response.Write "," & afWrapStr("intKessanDay") & ":" & afWrapVal(apintKessanDay)
        Response.Write "," & afWrapStr("intGatsudoFlg") & ":" & afWrapVal(apintGatsudoFlg)
        Response.Write "," & afWrapStr("objZaikoCtl") & ":" & apobjZaikoCtl.stringifyJSON()
        Response.Write "," & afWrapStr("arrTanaCalendar") & ":" & afStringifyJSON_TanaoroshiCalendarInfo()
        Response.Write "," & afWrapStr("lngHacchuBunrui_UseDateFrom") & ":" & afWrapStr(apdateHacchuBunruiUseDateFrom)
        Response.Write "," & afWrapStr("lngHacchuBunrui_UseDateTo") & ":" & afWrapStr(apdateHacchuBunruiUseDateTo)
        Response.Write "," & afWrapStr("lngHacchuBunrui_FlagNoSelect") & ":" & afWrapVal(afGetHacchuBunrui_FlagNoSelect())
        Response.Write "," & afWrapStr("lngHacchuBunrui_EnableNotIncluded") & ":" & afWrapVal(afGetHacchuBunrui_EnableNotIncluded())
        Response.Write "," & afWrapStr("lngHacchuBunrui_EnableIncludedAny") & ":" & afWrapVal(afGetHacchuBunrui_EnableIncludedAny())
        Response.Write "," & afWrapStr("intHacchuBunruiBindBumonKubun") & ":" & afWrapVal(apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon)
    End If
    Response.Write "}"
End Sub
%>
