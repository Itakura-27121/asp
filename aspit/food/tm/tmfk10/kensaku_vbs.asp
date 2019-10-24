<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apdateSearchDateFrom        = ""
    apdateSearchDateTo          = ""
    apdateRangeDateFrom         = cfFormatDateYMD(Now)
    aplngRangeDateDays          = cfGetDaysInMonth(Now) 'システム日の月末日付'
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    
    Call csCollectOperationLog("検索画面初期表示")

    If (afGetInitialInformations() = false) Then
        Exit Sub
    End If
    
End Sub


Function afGetInitialInformations()
'************************************************************************
'*  関数名      : afGetInitialInformations()
'*  機能概要    : 画面初期値に必要な値の取得関数を呼ぶ親処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    '企業セレクトBOX
    If (afGetUsableKigyo() = false) Then
        Exit Function
    End If

    aplngKigyoCd = csLoadCookie("selectedKigyoCd", 0)

    Call csOutputLogDebug("afGetInitialInformations(kensaku_vbs.asp)", "aplngKigyoCd=" & aplngKigyoCd, agblnDebugMode)

    '店舗取得
    If (afGetSearchTenpo() = false) Then
        Exit Function
    End If

    'POSメーカー
    If (afGetUsableMaker() = false) Then
        Exit Function
    End If

    'フォーマット（POS種別）
    If (afGetUsableFormat() = false) Then
        Exit Function
    End If

    '経路
    If (afGetUsableKeiro_PosTypeFree() = false) Then
        Exit Function
    End If

    '店舗リスト用存在チェック
    If Not(cfIsExistTenpo_tmfk10_List_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, agblnDebugMode)) Then
        Exit Function
    End If
    
End Function
     
%>
